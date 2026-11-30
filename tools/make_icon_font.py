"""Builds GridHawk's icon fonts from Microsoft's Fluent UI System Icons (MIT) and writes the matching C# constants.

Each icon gets a private-use code point; the app refers to icons by name through the Ic class (Models/Ic.cs),
e.g. Text="{x:Static m:Ic.Home}" in XAML or Ic.Home in code.

    python tools/make_icon_font.py <path to fluentui-system-icons/fonts>

Output: src/GridHawk.Desktop/Assets/Fonts/GridHawkIcons-{Regular,Filled}.ttf and src/GridHawk.Desktop/Models/Ic.cs
"""
import json, sys
from fontTools import subset
from fontTools.ttLib import TTFont
from fontTools.ttLib.tables._c_m_a_p import cmap_format_4

# C# name -> Fluent icon name. Code points are assigned in this order from U+E000, so only ever append.
ICONS = [
    ('Home', 'home'), ('Table', 'table'), ('Grid', 'grid'), ('Workbook', 'document_table'), ('Sheet', 'table_simple'),
    ('ChartColumn', 'data_bar_vertical'), ('ChartBar', 'data_bar_horizontal'), ('ChartLine', 'data_line'), ('ChartPie', 'data_pie'), ('ChartArea', 'data_area'),
    ('ChartScatter', 'data_scatter'), ('Charts', 'chart_multiple'), ('Trending', 'data_trending'), ('Histogram', 'data_histogram'), ('Bold', 'text_bold'),
    ('Italic', 'text_italic'), ('Underline', 'text_underline'), ('Strike', 'text_strikethrough'), ('AlignLeft', 'text_align_left'), ('AlignCenter', 'text_align_center'),
    ('AlignRight', 'text_align_right'), ('Wrap', 'text_wrap'), ('Merge', 'table_cells_merge'), ('Borders', 'border_all'), ('Fill', 'paint_bucket'),
    ('TextColor', 'text_color'), ('Font', 'text_font'), ('FontSize', 'text_font_size'), ('Currency', 'currency_dollar_euro'), ('Money', 'money'),
    ('Number', 'number_symbol'), ('NumberFormat', 'text_number_format'), ('Percent', 'text_percent'), ('DecimalMore', 'decimal_arrow_right'), ('DecimalLess', 'decimal_arrow_left'),
    ('Function', 'math_formula'), ('Math', 'math_symbols'), ('Calculator', 'calculator'), ('AutoSum', 'autosum'), ('FreezeRow', 'table_freeze_row'),
    ('FreezeColumn', 'table_freeze_column'), ('Freeze', 'table_freeze_column_and_row'), ('RowAdd', 'table_insert_row'), ('ColumnAdd', 'table_insert_column'), ('RowDelete', 'table_delete_row'),
    ('ColumnDelete', 'table_delete_column'), ('Filter', 'filter'), ('FilterOff', 'filter_dismiss'), ('Sort', 'arrow_sort'), ('SortAsc', 'text_sort_ascending'),
    ('SortDesc', 'text_sort_descending'), ('Search', 'search'), ('Settings', 'settings'), ('Sun', 'weather_sunny'), ('Moon', 'weather_moon'),
    ('Add', 'add'), ('Check', 'checkmark'), ('Dismiss', 'dismiss'), ('Info', 'info'), ('Warning', 'warning'),
    ('Lock', 'lock_closed'), ('Sparkle', 'sparkle'), ('Cloud', 'cloud'), ('Print', 'print'), ('Share', 'share'),
    ('Save', 'save'), ('Copy', 'copy'), ('Cut', 'cut'), ('Paste', 'clipboard_paste'), ('Undo', 'arrow_undo'),
    ('Redo', 'arrow_redo'), ('PanelLeft', 'panel_left'), ('PanelRight', 'panel_right'), ('Document', 'document_text'), ('Apps', 'apps'),
    ('Sync', 'arrow_sync'), ('Mail', 'mail'), ('Import', 'arrow_import'), ('Export', 'arrow_export'), ('FolderOpen', 'folder_open'),
    ('Folder', 'folder'), ('Star', 'star'), ('ChevronUp', 'chevron_up'), ('ChevronDown', 'chevron_down'), ('ChevronLeft', 'chevron_left'),
    ('ChevronRight', 'chevron_right'), ('More', 'more_horizontal'), ('Comment', 'comment'), ('People', 'people'), ('Person', 'person'),
    ('Calendar', 'calendar_ltr'), ('History', 'history'), ('Clock', 'clock'), ('Tag', 'tag'), ('Eye', 'eye'),
    ('Edit', 'edit'), ('Help', 'question_circle'), ('Code', 'code'), ('Macro', 'flash'), ('Protect', 'shield_lock'),
    ('ZoomIn', 'zoom_in'), ('ZoomOut', 'zoom_out'), ('TableEdit', 'table_edit'), ('Lightning', 'table_lightning'), ('TableAdd', 'table_add'),
    ('TableSettings', 'table_settings'), ('Treemap', 'data_treemap'), ('Funnel', 'data_funnel'), ('Waterfall', 'data_waterfall'), ('Shapes', 'shapes'),
    ('Image', 'image'), ('Link', 'link'), ('DocAdd', 'document_add'), ('Globe', 'globe'), ('Beaker', 'beaker'),
    ('Verified', 'shield_checkmark'), ('Branch', 'branch'), ('IndentMore', 'text_indent_increase'), ('IndentLess', 'text_indent_decrease'), ('Highlight', 'highlight'),
    ('Brush', 'paint_brush'), ('Color', 'color'), ('TableSearch', 'table_search'), ('Maximize', 'arrow_maximize'), ('Download', 'arrow_download'),
    ('Upload', 'arrow_upload'), ('Pivot', 'table_switch'), ('Stack', 'table_stack_below'), ('Column', 'text_column_one'), ('Cube', 'cube'),
    ('CalendarMonth', 'calendar_month'), ('Styles', 'style_guide'), ('Ideas', 'design_ideas'), ('ResizeColumn', 'table_resize_column'), ('ResizeRow', 'table_resize_row'),
    ('Lightbulb', 'lightbulb'), ('Page', 'document_one_page'), ('Pin', 'pin'), ('Target', 'target'), ('Receipt', 'receipt'),
    ('Wallet', 'wallet'), ('Savings', 'savings'), ('Car', 'vehicle_car'), ('Fuel', 'gas_pump'), ('School', 'hat_graduation'),
    ('Book', 'book'), ('TaskList', 'task_list_ltr'), ('DataUsage', 'data_usage'), ('Proofing', 'text_proofing_tools'), ('Translate', 'translate'),
    ('Braces', 'braces'), ('TextField', 'text_field'), ('CellEdit', 'table_cell_edit'), ('Layer', 'layer'), ('NumberRow', 'number_row'),
    ('GridDots', 'grid_dots'), ('Uppercase', 'text_case_uppercase'), ('TextBox', 'textbox'), ('Organization', 'organization'), ('Database', 'database'),
]
CP = {name: 0xE000 + i for i, (name, _) in enumerate(ICONS)}


def build(src_dir, style, family, out_dir):
    names = json.load(open(f'{src_dir}/FluentSystemIcons-{style}.json'))
    font = TTFont(f'{src_dir}/FluentSystemIcons-{style}.ttf')
    cmap = font.getBestCmap()
    chosen = {}
    for name, fluent in ICONS:
        for size in (20, 24, 16, 28):
            key = f'ic_fluent_{fluent}_{size}_{style.lower()}'
            if key in names:
                chosen[CP[name]] = cmap[names[key]]
                break
        else:
            sys.exit(f'missing icon: {fluent} ({style})')
    opts = subset.Options()
    opts.glyph_names = True
    opts.notdef_outline = True
    opts.name_IDs = ['*']
    opts.layout_features = []
    sub = subset.Subsetter(opts)
    sub.populate(glyphs=sorted(set(chosen.values())))
    sub.subset(font)
    table = cmap_format_4(4)
    table.platformID, table.platEncID, table.language = 3, 1, 0
    table.cmap = chosen
    font['cmap'].tables = [table]
    for rec in font['name'].names:
        if rec.nameID in (1, 4, 16):
            rec.string = family
        elif rec.nameID == 6:
            rec.string = family.replace(' ', '')
        elif rec.nameID in (2, 17):
            rec.string = 'Regular'
    out = f'{out_dir}/GridHawkIcons-{style}.ttf'
    font.save(out)
    print(out, len(chosen), 'icons')


def write_constants(path):
    lines = [
        '// Generated by tools/make_icon_font.py. Do not edit by hand; add icons there and re-run it.',
        'namespace GridHawk.Models;',
        '',
        '/// <summary>Icon glyphs in the GridHawk icon fonts (Fluent UI System Icons). XAML: {x:Static m:Ic.Home}.</summary>',
        'public static class Ic',
        '{',
    ]
    for name, fluent in ICONS:
        lines.append(f'    public const string {name} = "\\u{CP[name]:04X}"; // {fluent}')
    lines.append('}')
    open(path, 'w', newline='\n').write('\n'.join(lines) + '\n')
    print(path)


if __name__ == '__main__':
    src = sys.argv[1]
    out = 'src/GridHawk.Desktop/Assets/Fonts'
    build(src, 'Regular', 'GridHawk Icons', out)
    build(src, 'Filled', 'GridHawk Icons Filled', out)
    write_constants('src/GridHawk.Desktop/Models/Ic.cs')
