using System.Globalization;
using System.Text;

namespace GridHawk.Models;

/// <summary>An error value like #DIV/0!, shown in the cell the way Excel shows it.</summary>
public sealed record CalcError(string Code, string Reason)
{
    public static CalcError Div0 => new("#DIV/0!", "Divided by zero or an empty cell");
    public static CalcError Value(string why) => new("#VALUE!", why);
    public static CalcError Name(string what) => new("#NAME?", $"Unknown name or function: {what}");
    public static CalcError Ref(string what) => new("#REF!", $"Invalid reference: {what}");
    public static CalcError NA => new("#N/A", "No value available");
    public static CalcError Cycle => new("#CYCLE!", "Circular reference: the formula refers to its own cell");
    public override string ToString() => Code;
}

/// <summary>Cell values from a range, kept in rows for functions like SUM and COUNTIF.</summary>
internal sealed class RangeValues(List<object?> values, int rows, int cols)
{
    public List<object?> Items { get; } = values;
    public int Rows { get; } = rows;
    public int Cols { get; } = cols;
}

/// <summary>
/// Works out cell values for one workbook. Supports numbers, text, TRUE/FALSE, dates (typed as 2026-11-03), references
/// (A1, $A$1, A1:C5, Sheet2!A1, 'Fuel Log'!A1:A9), + - * / ^ &amp; %, comparisons and the functions listed in
/// <see cref="Functions"/>. Results are cached; the samples never change, so the cache never needs clearing.
/// </summary>
public sealed class Calc(Workbook workbook)
{
    public static readonly string[] Functions =
    [
        "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "SUMIF", "AVERAGEIF", "PRODUCT", "MEDIAN",
        "ROUND", "ROUNDUP", "ROUNDDOWN", "ABS", "INT", "MOD", "SQRT", "POWER", "IF", "IFERROR", "AND", "OR", "NOT",
        "CONCAT", "CONCATENATE", "LEN", "UPPER", "LOWER", "TRIM", "LEFT", "RIGHT", "TEXT",
    ];

    private readonly Dictionary<(Sheet, CellRef), object?> _cache = [];
    private readonly HashSet<(Sheet, CellRef)> _working = [];

    public object? Value(Sheet sheet, CellRef cell)
    {
        var key = (sheet, cell);
        if (_cache.TryGetValue(key, out var cached)) return cached;
        var c = sheet[cell];
        if (c == null || c.IsEmpty) return null;
        if (!c.IsFormula) return _cache[key] = Literal(c.Input);
        if (!_working.Add(key)) return CalcError.Cycle;
        object? result;
        try { result = new Parser(this, sheet, c.Input[1..]).Run(); }
        catch (FormulaException ex) { result = ex.Error; }
        finally { _working.Remove(key); }
        if (result is RangeValues rv) result = rv.Items.Count == 1 ? rv.Items[0] ?? 0.0 : CalcError.Value("A range can't be shown in one cell");
        if (result == null) result = 0.0; // =A1 where A1 is empty shows 0, like Excel
        return _cache[key] = result;
    }

    /// <summary>What a typed value means: a number, TRUE/FALSE, a date (as an Excel date number) or text.</summary>
    public static object? Literal(string input)
    {
        string s = input.Trim();
        if (s.Length == 0) return null;
        if (s[0] == '\'') return input[(input.IndexOf('\'') + 1)..]; // leading apostrophe: always text
        if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double d)) return d;
        if (s.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
        if (s.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
        if (DateTime.TryParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)) return date.ToOADate();
        return input;
    }

    internal Sheet SheetNamed(string name) => workbook.Sheet(name) ?? throw new FormulaException(CalcError.Ref(name + "!"));

    // ===== Parser: evaluates while it reads (recursive descent) =====

    private sealed class Parser(Calc calc, Sheet sheet, string text)
    {
        private int _pos;

        public object? Run()
        {
            var v = Comparison();
            Skip();
            if (_pos < text.Length) throw new FormulaException(CalcError.Name(text[_pos..]));
            return v;
        }

        private void Skip() { while (_pos < text.Length && char.IsWhiteSpace(text[_pos])) _pos++; }

        private bool Eat(string token)
        {
            Skip();
            if (string.CompareOrdinal(text, _pos, token, 0, token.Length) != 0) return false;
            _pos += token.Length;
            return true;
        }

        private char Peek() { Skip(); return _pos < text.Length ? text[_pos] : '\0'; }

        private object? Comparison()
        {
            var left = Concat();
            while (true)
            {
                string? op = Eat("<>") ? "<>" : Eat("<=") ? "<=" : Eat(">=") ? ">=" : Eat("=") ? "=" : Eat("<") ? "<" : Eat(">") ? ">" : null;
                if (op == null) return left;
                var right = Concat();
                left = Compare(Scalar(left), Scalar(right), op);
            }
        }

        private object? Concat()
        {
            var left = Additive();
            while (Eat("&"))
            {
                var right = Additive();
                var a = Scalar(left); var b = Scalar(right);
                if (a is CalcError) { left = a; continue; }
                if (b is CalcError) { left = b; continue; }
                left = Values.AsText(a) + Values.AsText(b);
            }
            return left;
        }

        private object? Additive()
        {
            var left = Term();
            while (true)
            {
                if (Eat("+")) left = Arith(left, Term(), (a, b) => a + b);
                else if (Eat("-")) left = Arith(left, Term(), (a, b) => a - b);
                else return left;
            }
        }

        private object? Term()
        {
            var left = Power();
            while (true)
            {
                if (Eat("*")) left = Arith(left, Power(), (a, b) => a * b);
                else if (Eat("/")) left = Arith(left, Power(), (a, b) => b == 0 ? double.NaN : a / b, divide: true);
                else return left;
            }
        }

        private object? Power()
        {
            var left = Unary();
            while (Eat("^")) left = Arith(left, Unary(), Math.Pow);
            return left;
        }

        private object? Unary()
        {
            if (Eat("-")) return Arith(0.0, Unary(), (a, b) => a - b);
            if (Eat("+")) return Unary();
            var v = Primary();
            while (Eat("%")) v = Arith(v, 100.0, (a, b) => a / b);
            return v;
        }

        private static object? Arith(object? left, object? right, Func<double, double, double> op, bool divide = false)
        {
            var a = Values.ToNumber(Scalar(left));
            if (a is CalcError) return a;
            var b = Values.ToNumber(Scalar(right));
            if (b is CalcError) return b;
            if (divide && (double)b! == 0) return CalcError.Div0;
            double r = op((double)a!, (double)b!);
            return double.IsNaN(r) || double.IsInfinity(r) ? CalcError.Value("The result isn't a number") : r;
        }

        private static object? Compare(object? a, object? b, string op)
        {
            if (a is CalcError) return a;
            if (b is CalcError) return b;
            int c = Values.Compare(a, b);
            return op switch
            {
                "=" => c == 0,
                "<>" => c != 0,
                "<" => c < 0,
                ">" => c > 0,
                "<=" => c <= 0,
                _ => c >= 0,
            };
        }

        /// <summary>A single value: a one-cell range becomes its value, a bigger range is an error.</summary>
        private static object? Scalar(object? v) => v is RangeValues r
            ? r.Items.Count == 1 ? r.Items[0] : CalcError.Value("A range was used where one value was expected")
            : v;

        private object? Primary()
        {
            char ch = Peek();
            if (ch == '(')
            {
                _pos++;
                var v = Comparison();
                if (!Eat(")")) throw new FormulaException(CalcError.Name("missing )"));
                return v;
            }
            if (ch == '"') return StringLiteral();
            if (char.IsAsciiDigit(ch) || ch == '.') return NumberLiteral();
            if (ch == '\'') return Reference(QuotedSheetName());
            if (char.IsAsciiLetter(ch) || ch == '$' || ch == '_')
            {
                int start = _pos;
                while (_pos < text.Length && (char.IsAsciiLetterOrDigit(text[_pos]) || text[_pos] is '$' or '_' or '.')) _pos++;
                string word = text[start.._pos];
                Skip();
                if (_pos < text.Length && text[_pos] == '!') { _pos++; return Reference(word); }
                if (_pos < text.Length && text[_pos] == '(') { _pos++; return Function(word.ToUpperInvariant()); }
                if (word.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
                if (word.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
                _pos = start;
                return Reference(null);
            }
            throw new FormulaException(CalcError.Name(ch == '\0' ? "end of formula" : ch.ToString()));
        }

        private string StringLiteral()
        {
            _pos++; // opening quote
            var sb = new StringBuilder();
            while (_pos < text.Length)
            {
                if (text[_pos] == '"')
                {
                    if (_pos + 1 < text.Length && text[_pos + 1] == '"') { sb.Append('"'); _pos += 2; continue; }
                    _pos++;
                    return sb.ToString();
                }
                sb.Append(text[_pos++]);
            }
            throw new FormulaException(CalcError.Name("missing closing quote"));
        }

        private double NumberLiteral()
        {
            int start = _pos;
            while (_pos < text.Length && (char.IsAsciiDigit(text[_pos]) || text[_pos] == '.')) _pos++;
            if (_pos < text.Length && (text[_pos] is 'e' or 'E'))
            {
                _pos++;
                if (_pos < text.Length && (text[_pos] is '+' or '-')) _pos++;
                while (_pos < text.Length && char.IsAsciiDigit(text[_pos])) _pos++;
            }
            return double.Parse(text[start.._pos], NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        private string QuotedSheetName()
        {
            _pos++; // opening '
            int start = _pos;
            while (_pos < text.Length && text[_pos] != '\'') _pos++;
            string name = text[start.._pos];
            _pos++; // closing '
            if (!Eat("!")) throw new FormulaException(CalcError.Ref("'" + name + "'"));
            return name;
        }

        /// <summary>Reads A1 or A1:B9 (after an optional sheet name) and returns the values.</summary>
        private object? Reference(string? sheetName)
        {
            var target = sheetName == null ? sheet : calc.SheetNamed(sheetName);
            Skip();
            string first = ReadCellWord();
            if (!CellRef.TryParse(first, out var a)) throw new FormulaException(CalcError.Name(first));
            if (_pos < text.Length && text[_pos] == ':')
            {
                _pos++;
                string second = ReadCellWord();
                if (!CellRef.TryParse(second, out var b)) throw new FormulaException(CalcError.Ref(first + ":" + second));
                var range = new CellRange(a, b);
                return new RangeValues(range.Cells.Select(c => calc.Value(target, c)).ToList(), range.RowCount, range.ColCount);
            }
            return new RangeValues([calc.Value(target, a)], 1, 1);
        }

        private string ReadCellWord()
        {
            int start = _pos;
            while (_pos < text.Length && (char.IsAsciiLetterOrDigit(text[_pos]) || text[_pos] == '$')) _pos++;
            return text[start.._pos];
        }

        private object? Function(string name)
        {
            var args = new List<object?>();
            if (!Eat(")"))
            {
                do args.Add(Comparison()); while (Eat(","));
                if (!Eat(")")) throw new FormulaException(CalcError.Name($"{name}( is missing )"));
            }
            return Fn.Call(name, args);
        }
    }

    // ===== Functions =====

    private static class Fn
    {
        public static object? Call(string name, List<object?> args)
        {
            switch (name)
            {
                case "SUM": return Numbers(args, out var e1) is { } n1 ? n1.Sum() : e1;
                case "PRODUCT": return Numbers(args, out var e2) is { } n2 ? n2.Aggregate(1.0, (acc, item) => acc * item) : e2;
                case "AVERAGE": return Numbers(args, out var e3) is { } n3 ? n3.Count == 0 ? CalcError.Div0 : n3.Average() : e3;
                case "MIN": return Numbers(args, out var e4) is { } n4 ? n4.Count == 0 ? 0.0 : n4.Min() : e4;
                case "MAX": return Numbers(args, out var e5) is { } n5 ? n5.Count == 0 ? 0.0 : n5.Max() : e5;
                case "MEDIAN":
                    if (Numbers(args, out var e6) is not { } n6) return e6;
                    if (n6.Count == 0) return CalcError.NA;
                    n6.Sort();
                    return n6.Count % 2 == 1 ? n6[n6.Count / 2] : (n6[n6.Count / 2 - 1] + n6[n6.Count / 2]) / 2;
                case "COUNT": return (double)Flatten(args).Count(v => v is double);
                case "COUNTA": return (double)Flatten(args).Count(v => v != null && !(v is string s && s.Length == 0));
                case "COUNTBLANK": return (double)Flatten(args).Count(v => v == null || v is string { Length: 0 });
                case "COUNTIF":
                    Need(name, args, 2, 2);
                    return (double)Flatten([args[0]]).Count(v => Criteria.Matches(v, One(args[1])));
                case "SUMIF":
                case "AVERAGEIF":
                {
                    Need(name, args, 2, 3);
                    var test = Flatten([args[0]]);
                    var sum = args.Count == 3 ? Flatten([args[2]]) : test;
                    if (sum.Count != test.Count) return CalcError.Value($"{name}: the ranges must be the same size");
                    var crit = One(args[1]);
                    var picked = new List<double>();
                    for (int i = 0; i < test.Count; i++)
                        if (Criteria.Matches(test[i], crit) && sum[i] is double d) picked.Add(d);
                    return name == "SUMIF" ? picked.Sum() : picked.Count == 0 ? CalcError.Div0 : picked.Average();
                }
                case "ROUND":
                case "ROUNDUP":
                case "ROUNDDOWN":
                {
                    Need(name, args, 1, 2);
                    if (Num(args[0]) is not double x) return Num(args[0]);
                    int digits = 0;
                    if (args.Count == 2) { if (Num(args[1]) is double dg) digits = (int)dg; else return Num(args[1]); }
                    // Decimal arithmetic so 2.345 rounds to 2.35 like Excel (in binary it's 2.34499999…).
                    if (digits is >= 0 and <= 15 && Math.Abs(x) < 1e15)
                    {
                        decimal m = (decimal)x, df = (decimal)Math.Pow(10, digits);
                        decimal r = name switch
                        {
                            "ROUND" => Math.Round(m, digits, MidpointRounding.AwayFromZero),
                            "ROUNDUP" => (m < 0 ? Math.Floor(m * df) : Math.Ceiling(m * df)) / df,
                            _ => Math.Truncate(m * df) / df,
                        };
                        return (double)r;
                    }
                    double f = Math.Pow(10, digits);
                    return name switch
                    {
                        "ROUND" => Math.Round(x * f, MidpointRounding.AwayFromZero) / f,
                        "ROUNDUP" => (x < 0 ? Math.Floor(x * f) : Math.Ceiling(x * f)) / f,
                        _ => Math.Truncate(x * f) / f,
                    };
                }
                case "ABS": Need(name, args, 1, 1); return Num(args[0]) is double ab ? Math.Abs(ab) : Num(args[0]);
                case "INT": Need(name, args, 1, 1); return Num(args[0]) is double iv ? Math.Floor(iv) : Num(args[0]);
                case "SQRT":
                    Need(name, args, 1, 1);
                    return Num(args[0]) is double q ? q < 0 ? CalcError.Value("SQRT of a negative number") : Math.Sqrt(q) : Num(args[0]);
                case "MOD":
                    Need(name, args, 2, 2);
                    if (Num(args[0]) is not double m1) return Num(args[0]);
                    if (Num(args[1]) is not double m2) return Num(args[1]);
                    return m2 == 0 ? CalcError.Div0 : m1 - m2 * Math.Floor(m1 / m2);
                case "POWER":
                    Need(name, args, 2, 2);
                    if (Num(args[0]) is not double p1) return Num(args[0]);
                    if (Num(args[1]) is not double p2) return Num(args[1]);
                    return Math.Pow(p1, p2);
                case "IF":
                {
                    Need(name, args, 2, 3);
                    var cond = Values.ToBool(One(args[0]));
                    if (cond is CalcError) return cond;
                    return (bool)cond! ? One(args[1]) ?? 0.0 : args.Count == 3 ? One(args[2]) ?? 0.0 : false;
                }
                case "IFERROR": Need(name, args, 2, 2); return One(args[0]) is CalcError ? One(args[1]) : One(args[0]);
                case "AND":
                case "OR":
                {
                    var flags = new List<bool>();
                    foreach (var v in Flatten(args))
                    {
                        if (v == null || v is string) continue;
                        var b = Values.ToBool(v);
                        if (b is CalcError) return b;
                        flags.Add((bool)b!);
                    }
                    if (flags.Count == 0) return CalcError.Value($"{name} needs at least one TRUE/FALSE value");
                    return name == "AND" ? flags.All(x => x) : flags.Any(x => x);
                }
                case "NOT":
                {
                    Need(name, args, 1, 1);
                    var b = Values.ToBool(One(args[0]));
                    return b is CalcError ? b : !(bool)b!;
                }
                case "CONCAT":
                case "CONCATENATE":
                {
                    var sb = new StringBuilder();
                    foreach (var v in Flatten(args)) { if (v is CalcError) return v; sb.Append(Values.AsText(v)); }
                    return sb.ToString();
                }
                case "LEN": Need(name, args, 1, 1); return One(args[0]) is CalcError ce ? ce : (double)Values.AsText(One(args[0])).Length;
                case "UPPER": Need(name, args, 1, 1); return One(args[0]) is CalcError cu ? cu : Values.AsText(One(args[0])).ToUpperInvariant();
                case "LOWER": Need(name, args, 1, 1); return One(args[0]) is CalcError cl ? cl : Values.AsText(One(args[0])).ToLowerInvariant();
                case "TRIM": Need(name, args, 1, 1); return One(args[0]) is CalcError ct ? ct : string.Join(' ', Values.AsText(One(args[0])).Split(' ', StringSplitOptions.RemoveEmptyEntries));
                case "LEFT":
                case "RIGHT":
                {
                    Need(name, args, 1, 2);
                    if (One(args[0]) is CalcError cs) return cs;
                    string s = Values.AsText(One(args[0]));
                    int n = 1;
                    if (args.Count == 2) { if (Num(args[1]) is double k) n = Math.Max(0, (int)k); else return Num(args[1]); }
                    n = Math.Min(n, s.Length);
                    return name == "LEFT" ? s[..n] : s[^n..];
                }
                case "TEXT":
                {
                    Need(name, args, 2, 2);
                    if (Num(args[0]) is not double tv) return Num(args[0]);
                    string fmt = Values.AsText(One(args[1]));
                    try { return tv.ToString(fmt.Replace("\"", ""), CultureInfo.CurrentCulture); }
                    catch (FormatException) { return CalcError.Value("TEXT: unknown format"); }
                }
                default:
                    return CalcError.Name(name);
            }
        }

        private static void Need(string name, List<object?> args, int min, int max)
        {
            if (args.Count < min || args.Count > max)
                throw new FormulaException(CalcError.Value(min == max ? $"{name} needs {min} argument(s)" : $"{name} needs {min} to {max} arguments"));
        }

        private static object? One(object? v) => v is RangeValues r ? r.Items.Count == 1 ? r.Items[0] : CalcError.Value("A range was used where one value was expected") : v;

        private static object? Num(object? v) => Values.ToNumber(One(v));

        private static List<object?> Flatten(List<object?> args)
        {
            var list = new List<object?>();
            foreach (var a in args)
                if (a is RangeValues r) list.AddRange(r.Items); else list.Add(a);
            return list;
        }

        /// <summary>The numbers in the arguments, like Excel: numbers typed into the function count, text in ranges is skipped.</summary>
        private static List<double>? Numbers(List<object?> args, out CalcError? error)
        {
            error = null;
            var list = new List<double>();
            foreach (var a in args)
            {
                if (a is RangeValues r)
                {
                    foreach (var v in r.Items)
                    {
                        if (v is CalcError e) { error = e; return null; }
                        if (v is double d) list.Add(d);
                    }
                }
                else
                {
                    if (a is CalcError e) { error = e; return null; }
                    var n = Values.ToNumber(a);
                    if (n is CalcError ne) { error = ne; return null; }
                    if (n is double d) list.Add(d);
                }
            }
            return list;
        }
    }

    /// <summary>COUNTIF/SUMIF criteria: a value, or a value with a comparison like "&gt;=90", "&lt;&gt;Done" or "&lt;0".</summary>
    private static class Criteria
    {
        public static bool Matches(object? value, object? criteria)
        {
            if (criteria is double d) return value is double v && v == d;
            if (criteria is bool b) return value is bool vb && vb == b;
            string c = Values.AsText(criteria);
            string op = "=";
            foreach (var o in new[] { "<>", "<=", ">=", "=", "<", ">" })
                if (c.StartsWith(o, StringComparison.Ordinal)) { op = o; c = c[o.Length..]; break; }
            object? target = Literal(c);
            if (target is string ts && value is string vs && op is "=" or "<>")
            {
                bool eq = ts.Contains('*')
                    ? System.Text.RegularExpressions.Regex.IsMatch(vs, "^" + System.Text.RegularExpressions.Regex.Escape(ts).Replace("\\*", ".*") + "$", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                    : string.Equals(vs, ts, StringComparison.CurrentCultureIgnoreCase);
                return op == "=" ? eq : !eq;
            }
            if (value == null) return op == "<>" ? target != null : target == null || (target is string s0 && s0.Length == 0);
            if (target is double && value is not double) return op == "<>";
            int cmp = Values.Compare(value, target);
            return op switch
            {
                "=" => cmp == 0,
                "<>" => cmp != 0,
                "<" => cmp < 0,
                ">" => cmp > 0,
                "<=" => cmp <= 0,
                _ => cmp >= 0,
            };
        }
    }
}

internal sealed class FormulaException(CalcError error) : Exception(error.Reason)
{
    public CalcError Error { get; } = error;
}

/// <summary>Turning values into text and comparing them.</summary>
public static class Values
{
    private static readonly CultureInfo Us = CultureInfo.GetCultureInfo("en-US");

    public static object? ToNumber(object? v) => v switch
    {
        null => 0.0,
        double d => d,
        bool b => b ? 1.0 : 0.0,
        CalcError e => e,
        string s when s.Length == 0 => 0.0,
        string s when double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double d) => d,
        _ => CalcError.Value($"\"{v}\" isn't a number"),
    };

    public static object? ToBool(object? v) => v switch
    {
        null => false,
        bool b => b,
        double d => d != 0,
        CalcError e => e,
        string s when s.Equals("TRUE", StringComparison.OrdinalIgnoreCase) => true,
        string s when s.Equals("FALSE", StringComparison.OrdinalIgnoreCase) => false,
        _ => CalcError.Value($"\"{v}\" isn't TRUE or FALSE"),
    };

    public static string AsText(object? v) => v switch
    {
        null => "",
        double d => General(d),
        bool b => b ? "TRUE" : "FALSE",
        CalcError e => e.Code,
        _ => v.ToString() ?? "",
    };

    /// <summary>Excel's order: numbers &lt; text &lt; TRUE/FALSE; text compares without case. Empty counts as 0 or "".</summary>
    public static int Compare(object? a, object? b)
    {
        static int Rank(object? v) => v switch { double => 0, string => 1, bool => 2, _ => 3 };
        if (a == null) a = b is string ? "" : b is bool ? false : 0.0;
        if (b == null) b = a is string ? "" : a is bool ? false : 0.0;
        int ra = Rank(a), rb = Rank(b);
        if (ra != rb) return ra.CompareTo(rb);
        return a switch
        {
            double x => x.CompareTo((double)b!),
            string s => string.Compare(s, (string)b!, StringComparison.CurrentCultureIgnoreCase),
            bool x => x.CompareTo((bool)b!),
            _ => 0,
        };
    }

    /// <summary>Up to 10 significant digits without trailing zeros, like Excel's General format.</summary>
    public static string General(double d)
    {
        if (d == Math.Floor(d) && Math.Abs(d) < 1e11) return d.ToString("0", Us);
        if (Math.Abs(d) >= 1e11 || Math.Abs(d) < 1e-9) return d.ToString("0.#####E+00", Us);
        return Math.Round(d, Math.Max(0, 9 - (int)Math.Floor(Math.Log10(Math.Abs(d))))).ToString("0.##########", Us);
    }

    /// <summary>A value as shown in a cell with the given number format.</summary>
    public static string Show(object? value, NumFmt format)
    {
        if (value is not double d) return AsText(value);
        return format switch
        {
            NumFmt.Number => d.ToString("#,##0.00", Us),
            NumFmt.Integer => d.ToString("#,##0", Us),
            NumFmt.Decimal1 => d.ToString("#,##0.0", Us),
            NumFmt.Currency => d < 0 ? "-" + (-d).ToString("$#,##0.00", Us) : d.ToString("$#,##0.00", Us),
            NumFmt.Percent => d.ToString("0%", Us),
            NumFmt.Percent1 => d.ToString("0.0%", Us),
            NumFmt.Date => d >= -657434 && d <= 2958465 ? DateTime.FromOADate(d).ToString("M/d/yyyy", Us) : "#######",
            _ => General(d),
        };
    }

    /// <summary>Short axis labels: 1.2K, 3.4M, $950.</summary>
    public static string Short(double d, NumFmt format)
    {
        string prefix = format == NumFmt.Currency ? "$" : "";
        if (format is NumFmt.Percent or NumFmt.Percent1) return d.ToString("0%", Us);
        double a = Math.Abs(d);
        string s = a >= 1_000_000 ? (a / 1_000_000).ToString("0.#", Us) + "M" : a >= 10_000 ? (a / 1000).ToString("0.#", Us) + "K" : a.ToString(a < 10 && a != Math.Floor(a) ? "0.#" : "#,##0", Us);
        return (d < 0 ? "-" : "") + prefix + s;
    }
}
