"""Expand the supplied R&R seed layout to the actual DCL characteristic count.

The 50 existing characteristics are a *template seed*, not a report limit.
No statistical estimator is changed. The 90 study + 10 extra observation rows
are deliberately fixed. Uses the same openpyxl dependency as rrmain.
"""
from copy import copy
import re
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
SEED_CHARACTERISTICS = 50
FIRST_COL = 6
MAX_CHARACTERISTICS = 16384 - FIRST_COL + 1
MEASUREMENT = 'FICHIER DE MESU'
GRAPH = 'GRAPHIQUES MSA'
RECAP = 'RECAPITULAT'
VALEO = 'CAPA VALEO'
QS = 'CAPA QS9000'


def check_count(n):
    if not 1 <= n <= MAX_CHARACTERISTICS:
        raise ValueError(f'Characteristic count {n} outside Excel column capacity (1..{MAX_CHARACTERISTICS}).')

def copy_cell(source, destination, value):
    destination.value = value
    destination.data_type = source.data_type
    destination._style = copy(source._style)
    if source.comment is not None:
        destination.comment = copy(source.comment)


def clone_row_dimension(ws, source, destination):
    if source in ws.row_dimensions:
        d = copy(ws.row_dimensions[source]); d.index = destination
        ws.row_dimensions[destination] = d

def shifted_formula(formula, sheet, index):
    """Replicate characteristic #1 into #index+1, with sheet-specific strides.
    A normal Excel copy-down would incorrectly shift references to the other
    legacy calculation sheet and to the horizontal measurement sheet. Translate
    each A1 range operand according to its *referenced* sheet instead.
    """
    strides = {VALEO: (40*index, 0), QS: (20*index, 0),
               MEASUREMENT: (0, index), RECAP: (index if sheet == RECAP else 0, 0)}
    tokens = Tokenizer(formula).items
    for token in tokens:
        if token.type != 'OPERAND' or token.subtype != 'RANGE':
            continue
        value = token.value
        if '!' in value:
            prefix, address = value.rsplit('!', 1)
            target = prefix.strip("'")
            if target not in strides:
                raise ValueError(f'Unsupported reference in legacy seed: {value}')
            rd, cd = strides[target]
            # Source measurement references are deliberately absolute in VALEO.
            if target == MEASUREMENT:
                def replace_ref(m):
                    return m[1] + get_column_letter(FIRST_COL + index) + m[3] + m[4]
                address = re.sub(r'(\$?)(F)(\$?)([0-9]+)', replace_ref, address)
            else:
                address = Translator.translate_range(address, rd, cd)
            token.value = prefix + '!' + address
        else:
            rd, cd = strides[sheet]
            token.value = Translator.translate_range(value, rd, cd)
    return '=' + ''.join(token.value for token in tokens)

def legacy_resize(ws, n, stride, title_col):
    old = SEED_CHARACTERISTICS
    if n > old:
        seeds = [c for c in ws._cells.values() if c.row <= stride]
        for i in range(old, n):
            for source in seeds:
                v = source.value
                if source.data_type == 'f':
                    v = shifted_formula(v, ws.title, i)
                elif source.row == 1 and source.column == title_col:
                    v = re.sub(r'\d+', str(i+1), str(v), count=1)
                copy_cell(source, ws.cell(source.row + stride*i, source.column), v)
            for row in range(1, stride+1):
                clone_row_dimension(ws, row, row+stride*i)
    elif n < old:
        for key in list(ws._cells):
            if key[0] > n*stride:
                del ws._cells[key]
        for row in list(ws.row_dimensions):
            if row > n*stride:
                del ws.row_dimensions[row]

def recap_resize(ws, n):
    old_last = 7 + SEED_CHARACTERISTICS
    last = 7 + n
    # Preserve the original sign-off block, moving it immediately after data.
    last_styles = [copy(ws.cell(old_last, c)._style) for c in range(1,14)]
    interior_styles = [copy(ws.cell(old_last-1, c)._style) for c in range(1,14)]
    footer_dims = [(r,copy(dim)) for r,dim in ws.row_dimensions.items() if r>old_last]
    last_dim = copy(ws.row_dimensions[old_last])
    footer = [(c.row, c.column, c.value, c.data_type, copy(c._style))
              for c in ws._cells.values() if c.row > old_last and c.column <= 13]
    for key in list(ws._cells):
        if key[0] > old_last and key[1] <= 13:
            del ws._cells[key]
    for r in list(ws.row_dimensions):
        if r>old_last: del ws.row_dimensions[r]
    if n > SEED_CHARACTERISTICS:
        for c,style in enumerate(interior_styles,1): ws.cell(old_last,c)._style = copy(style)
        clone_row_dimension(ws, old_last-1, old_last)
        for i in range(SEED_CHARACTERISTICS, n):
            for col in range(1,14):
                src = ws.cell(8,col); v = src.value
                if src.data_type == 'f':
                    v = shifted_formula(v, RECAP, i)
                elif col == 13:
                    v = i+1
                dst = ws.cell(8+i,col)
                copy_cell(src, dst, v)
                dst._style = copy(interior_styles[col-1])
            clone_row_dimension(ws, 9, 8+i)
    elif n < SEED_CHARACTERISTICS:
        for key in list(ws._cells):
            if last < key[0] <= old_last and key[1] <= 13:
                del ws._cells[key]
    if n < SEED_CHARACTERISTICS:
        for r in list(ws.row_dimensions):
            if r>last: del ws.row_dimensions[r]
    for c,style in enumerate(last_styles,1): ws.cell(last,c)._style = style
    last_dim.index = last; ws.row_dimensions[last] = last_dim
    for row,dim in footer_dims:
        dim.index = row+last-old_last; ws.row_dimensions[dim.index] = dim
    for row,col,v,typ,style in footer:
        dst = ws.cell(row + last-old_last,col)
        dst.value = v; dst.data_type = typ; dst._style = style


def resize_result_formatting(wb, n):
    """Resize the bounded conditional-format ranges in the R&R BASE templates.

    Keep every rule's origin, formula, priority and differential style intact.
    Full-width (XFD) and chart rules already cover the required results.
    Both the original split recap rules and the newer combined ranges work.
    """
    check_count(n)
    last_col = get_column_letter(FIRST_COL + n - 1)
    last_recap = 7 + n
    ranges = {
        MEASUREMENT: {'F5:BC104': f'F5:{last_col}104'},
        RECAP: {
            'K8:K57': f'K8:K{last_recap}',
            'L8:L57': f'L8:L{last_recap}',
            'K9:K57': f'K9:K{last_recap}' if n > 1 else None,
            'L9:L57': f'L9:L{last_recap}' if n > 1 else None,
        },
        VALEO: {
            'D30:D1990': f'D30:D{40*(n-1)+30}',
            'F30:F1990': f'F30:F{40*(n-1)+30}',
        },
        QS: {'I7:I987': f'I7:I{20*(n-1)+7}'},
    }
    for sheet, mapping in ranges.items():
        cf = wb[sheet].conditional_formatting
        # Work from a snapshot: changing a dictionary key's sqref in place
        # would invalidate its hash. Preserve rule order and original styles.
        original = list(cf._cf_rules.items())
        cf._cf_rules.clear()
        for key, rules in original:
            addr = str(key.sqref)
            target = mapping.get(addr, addr)
            if target is None:
                continue
            if target != addr:
                key = copy(key)
                key.sqref = target
            cf._cf_rules.setdefault(key, []).extend(rules)


def configure_selector(graph, n):
    """Unbounded numeric prefix, one selector, one set of chart source tables."""
    lastrow = 4+n
    lastcol = get_column_letter(FIRST_COL+n-1)
    oldcol = get_column_letter(FIRST_COL+SEED_CHARACTERISTICS-1)
    for cell in list(graph._cells.values()):
        if cell.data_type == 'f' and cell.column != 18:
            # All original horizontal INDEX ranges end in the seed's last col.
            cell.value = re.sub(r'(\$F\$[0-9]+:\$)'+oldcol+r'(\$[0-9]+)',
                                lambda m: m[1]+lastcol+m[2], cell.value)
    for key in list(graph._cells):
        if key[1] in (18,19) and key[0]>lastrow:
            del graph._cells[key]
    hungarian = graph['A3'].value == 'Jellemző'
    empty = '(üres)' if hungarian else '(empty)'
    for i in range(n):
        col = get_column_letter(FIRST_COL+i); row = 5+i
        for c in (18,19):
            if row>54:
                graph.cell(row,c)._style = copy(graph.cell(54,c)._style)
        ref = f"'{MEASUREMENT}'!{col}1"
        graph.cell(row,18, f'="{i+1:02d} | "&IF({ref}="","{empty}",{ref})')
        graph.cell(row,19,i+1)
    graph['S1'] = "RR dynamic layout | " + str(n) + " characteristics"
    graph['S2'] = f'=IFERROR(MATCH(VALUE(LEFT(B3,FIND(" | ",B3)-1)),$S$5:$S${lastrow},0),1)'
    found = False
    for validation in graph.data_validations.dataValidation:
        if str(validation.sqref)=='B3' and validation.type=='list':
            validation.formula1 = f'$R$5:$R${lastrow}'
            found = True
    if not found: raise ValueError('Missing characteristic dropdown validation.')

def resize_workbook(wb, n):
    check_count(n)
    ws = wb[MEASUREMENT]
    end = FIRST_COL+n-1
    seed_end = FIRST_COL+SEED_CHARACTERISTICS-1
    # Drop the source template's unrelated width groups beyond BC to avoid
    # overlapping <col min/max> ranges when allocating new columns.
    for key, dim in list(ws.column_dimensions.items()):
        if dim.min and dim.min > seed_end:
            del ws.column_dimensions[key]
        elif dim.max and dim.max > seed_end:
            dim.max = seed_end
    if end > seed_end:
        seed = [c for c in ws._cells.values() if c.column == seed_end]
        for col in range(seed_end+1,end+1):
            for src in seed:
                dst = ws.cell(src.row,col); v = src.value
                if src.data_type=='f':
                    v = Translator(v, origin=src.coordinate).translate_formula(dst.coordinate)
                copy_cell(src,dst,v)
            # Use a readable width for newly allocated data columns.
            letter = get_column_letter(col)
            ws.column_dimensions[letter].width = 13
    else:
        for key in list(ws._cells):
            if key[1]>end:
                del ws._cells[key]
    legacy_resize(wb[VALEO],n,40,3)
    legacy_resize(wb[QS],n,20,1)
    recap_resize(wb[RECAP],n)
    resize_result_formatting(wb,n)
    configure_selector(wb[GRAPH],n)
