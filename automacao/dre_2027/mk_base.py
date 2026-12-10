# Reconstrói o contexto de mk2.py (CO, vals, used, L e estilos) a partir da DRE 2027 anterior (aba "Receita 2027"),
# cujos valores vêm das DFs (não dependem da alíquota nem do redutor). Ajustar PREV ao arquivo da rodada anterior.
import openpyxl, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
PREV = os.environ.get('DRE_PREV', '/mnt/user-data/uploads/05 - Reforma Tributaria_Crescento - Claude/DRE_2027_Receita_por_Empresa_v5.xlsx')
_KEYS = ['graos', 'mobi', 'leste', 'mercosul', 'norte', 'sul', 'mcp01', 'welfare', 'rota', 'lote6']
_ws = openpyxl.load_workbook(PREV)['Receita 2027']
_names = []
for _c in range(2, 40):
    _v = _ws.cell(4, _c).value
    if _v is None or str(_v).startswith('Total'): break
    _names.append(_v)
CO = list(zip(_KEYS, _names)); assert len(CO) == 10, CO
vals = {}; used = []
_r = 5
while _ws.cell(_r, 1).value is not None:
    _c = _ws.cell(_r, 1).value
    _lvl = int((_ws.cell(_r, 1).alignment.indent or 0) // 2)
    _f = _ws.cell(_r, 1).fill
    _b = bool(_f and _f.fgColor and str(_f.fgColor.rgb).endswith('EAF1FB'))
    used.append((_c, _lvl, _b))
    for _j, (_k, _n) in enumerate(CO):
        _v = _ws.cell(_r, 2 + _j).value
        if isinstance(_v, (int, float)): vals[(_c, _k)] = _v
    _r += 1
