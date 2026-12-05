from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

wb = Workbook()

# ---------- 统一视觉规范 ----------
FONT_NAME = "PingFang SC"

def fnt(size=10, bold=False, color="1F2937", italic=False):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic)

FILL_NAVY   = PatternFill("solid", fgColor="1B365D")  # 深海蓝表头
FILL_SEC    = PatternFill("solid", fgColor="E8EEF5")  # 浅蓝分区条
FILL_INPUT  = PatternFill("solid", fgColor="FFF8DC")  # 柔和奶黄可编辑格
FILL_ZEBRA  = PatternFill("solid", fgColor="F8FAFC")  # 隔行浅灰蓝
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")
FILL_TOTAL  = PatternFill("solid", fgColor="E6F4EA")  # 柔和薄荷绿合计行
FILL_KPI    = PatternFill("solid", fgColor="F0F6FC")  # 顶部指标卡底色
FILL_TAG_OK = PatternFill("solid", fgColor="E6F4EA")
FILL_TAG_ES = PatternFill("solid", fgColor="FEF3C7")

THIN_GRAY   = Side(style="thin", color="D5DCE4")
MED_NAVY    = Side(style="medium", color="1B365D")
DOUBLE_NAVY = Side(style="double", color="1B365D")

BORDER_CELL  = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_HEAD  = Border(left=THIN_GRAY, right=THIN_GRAY, top=MED_NAVY, bottom=MED_NAVY)
BORDER_TOTAL = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=DOUBLE_NAVY)
BORDER_CARD  = Border(left=THIN_GRAY, right=THIN_GRAY, top=MED_NAVY, bottom=THIN_GRAY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")

FMT_YUAN = '#,##0.00'
FMT_INT  = '#,##0'
FMT_DEC1 = '0.0'
FMT_DEC2 = '0.00'
FMT_PCT  = '0.0%'


def style_range(ws, r, c1, c2, fill=None, border=BORDER_CELL):
    for c in range(c1, c2 + 1):
        cell = ws.cell(r, c)
        if fill:
            cell.fill = fill
        if border:
            cell.border = border


def setup_sheet(ws, title, subtitle, max_col):
    ws.views.sheetView[0].showGridLines = False
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = fnt(16, bold=True, color="1B365D")
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c2 = ws.cell(2, 1, subtitle)
    c2.font = fnt(9.5, italic=True, color="64748B")
    c2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 20
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ==============================================================================
# 工作表 1：变动成本测算
# ==============================================================================
ws = wb.active
ws.title = "变动成本测算"
setup_sheet(
    ws,
    "海春暖院民宿｜单间夜变动成本测算表（2026年）",
    "使用说明：淡黄色单元格为可修改参数（蓝字=估算值，黑字=实际口径）；其余白色/绿色单元格均为公式自动联动。",
    11,
)

# ---------- 顶部核心指标卡（第 4–5 行） ----------
ws.row_dimensions[3].height = 8
ws.row_dimensions[4].height = 20
ws.row_dimensions[5].height = 30
# 稍后填入引用总计行的公式，这里先占位布局
kpi_specs = [
    (1, 2, "每间夜变动成本合计"),
    (3, 4, "变动成本占均价比例"),
    (5, 6, "每间夜边际贡献（毛利）"),
    (7, 8, "2026 年推算间夜数"),
    (9, 11, "2026 年估算变动成本总额"),
]
for c1, c2, label in kpi_specs:
    ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
    ws.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
    lc = ws.cell(4, c1, label)
    lc.font = fnt(9.5, bold=True, color="475569")
    lc.alignment = ALIGN_C
    style_range(ws, 4, c1, c2, fill=FILL_KPI, border=Border(left=THIN_GRAY, right=THIN_GRAY, top=MED_NAVY))
    style_range(ws, 5, c1, c2, fill=FILL_KPI, border=Border(left=THIN_GRAY, right=THIN_GRAY, bottom=THIN_GRAY))

ws.row_dimensions[6].height = 10

# ---------- 一、基础参数（第 7–18 行，左右两栏排布更紧凑） ----------
ws.merge_cells("A7:K7")
ws["A7"] = "一、基础经营与分摊参数"
ws["A7"].font = fnt(11, bold=True, color="1B365D")
ws["A7"].alignment = ALIGN_L
style_range(ws, 7, 1, 11, fill=FILL_SEC, border=BORDER_CELL)
ws.row_dimensions[7].height = 24

# 左栏参数（A=名称, B=数值, C-E=说明）  右栏参数（F-G=名称, H=数值, I-K=说明）
left_params = [
    ("2026 年总收入（元）", 311372.81, FMT_YUAN, False, "记账系统 2026 年营业收入"),
    ("平均房价（元/间夜）", 700, FMT_YUAN, False, "按 700 元均价测算"),
    ("2026 年推算间夜数", "=B8/B9", FMT_DEC1, None, "自动计算 = 总收入 ÷ 平均房价（约 445 间夜）"),
    ("平均每间入住人数", 2.0, FMT_DEC1, True, "eBooking 无人数汇总，按 2 人/间估算"),
    ("平均连住晚数", 1.2, FMT_DEC2, False, "携程后台实测平均 1.2 天（80% 客人连住 1 天）"),
]
right_params = [
    ("2026 年电费合计（元）", 15070.73, FMT_YUAN, False, "2026 记账明细账（约 1–10 月用电）"),
    ("2026 年水费合计（元）", 3744.94, FMT_YUAN, False, "2026 记账明细账"),
    ("布草每趟运费（元）", 40, FMT_YUAN, False, "每趟 40 元，可洗 9 套"),
    ("每趟运送布草套数", 9, FMT_INT, False, "一间房换一次算 1 套"),
    ("开业累计营收（洗护分摊用）", 540000, FMT_YUAN, False, "用于 ACCA/儿童洗护摊销（÷700 均价 ≈ 771 间夜）"),
]

for i in range(5):
    r = 8 + i
    ws.row_dimensions[r].height = 22
    # 左栏
    lbl, val, fmt, is_est, note = left_params[i]
    ws.cell(r, 1, lbl).font = fnt(10, bold=(is_est is None))
    ws.cell(r, 1).alignment = ALIGN_L
    vc = ws.cell(r, 2, val)
    vc.number_format = fmt
    vc.alignment = ALIGN_R
    if is_est is None:
        vc.font = fnt(10, bold=True, color="1B365D")
        vc.fill = FILL_TOTAL
    else:
        vc.font = fnt(10, color=("2563EB" if is_est else "111827"))
        vc.fill = FILL_INPUT
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    nc = ws.cell(r, 3, note)
    nc.font = fnt(9, color="64748B")
    nc.alignment = ALIGN_L
    style_range(ws, r, 1, 5, fill=None, border=BORDER_CELL)
    if is_est is None:
        ws.cell(r, 2).fill = FILL_TOTAL
    else:
        ws.cell(r, 2).fill = FILL_INPUT

    # 右栏
    lbl2, val2, fmt2, is_est2, note2 = right_params[i]
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    ws.cell(r, 6, lbl2).font = fnt(10)
    ws.cell(r, 6).alignment = ALIGN_L
    vc2 = ws.cell(r, 8, val2)
    vc2.number_format = fmt2
    vc2.alignment = ALIGN_R
    vc2.font = fnt(10, color=("2563EB" if is_est2 else "111827"))
    ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
    nc2 = ws.cell(r, 9, note2)
    nc2.font = fnt(9, color="64748B")
    nc2.alignment = ALIGN_L
    style_range(ws, r, 6, 11, fill=None, border=BORDER_CELL)
    vc2.fill = FILL_INPUT

# 参数单元格坐标
C_REV26   = "$B$8"
C_ADR     = "$B$9"
C_N26     = "$B$10"
C_PPL     = "$B$11"
C_STAY    = "$B$12"
C_ELEC    = "$H$8"
C_WATER   = "$H$9"
C_SHIP    = "$H$10"
C_SETS    = "$H$11"
C_REVCUM  = "$H$12"

ws.row_dimensions[13].height = 10

# ---------- 二、变动成本明细 ----------
sec_row = 14
ws.merge_cells(f"A{sec_row}:K{sec_row}")
ws.cell(sec_row, 1, "二、单间夜变动成本明细（按「单价 × 数量 × 折算系数」自动折算到每间夜）").font = fnt(11, bold=True, color="1B365D")
ws.cell(sec_row, 1).alignment = ALIGN_L
style_range(ws, sec_row, 1, 11, fill=FILL_SEC, border=BORDER_CELL)
ws.row_dimensions[sec_row].height = 24

hr = 15
headers = ["类别", "项目名称", "来源", "单价（元）", "数量", "计费口径", "单次金额", "折算系数", "每间夜成本", "占比", "说明与依据"]
ws.row_dimensions[hr].height = 26
for j, h in enumerate(headers, 1):
    c = ws.cell(hr, j, h)
    c.fill = FILL_NAVY
    c.font = fnt(10, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C
    c.border = BORDER_HEAD

CATS = ["水电", "早餐", "观光车票", "布草洗涤+运费", "一次性耗材", "洗护用品", "迷你吧", "矿泉水", "伴手礼"]

# (类别, 项目, 来源标签, 单价/公式, 数量, 口径, 说明)
items = [
    ("洗护用品", "ACCA KAPPA 洗护（沐浴、洗发、护发、洗手液）", "实采", f"=(62+48+38+24)*21/({C_REVCUM}/{C_ADR})", 1, "每间夜", "已用 172 瓶 × 21 元 ÷ 累计推算间夜（54万÷700）"),
    ("洗护用品", "儿童洗护（戴可思）", "实采", f"=4000/({C_REVCUM}/{C_ADR})", 1, "每间夜", "共采购 4,000 元已用完 ÷ 累计推算间夜"),
    ("一次性耗材", "牙具（亚朵火焰毛 + SUNSTAR 牙膏）", "实采", 1.10, 2, "每次入住", "采购单 2025.05.23：1.10 元/套，每间 2 套"),
    ("一次性耗材", "拖鞋（珊瑚绒，印 logo）", "实采", 2.70, 2, "每次入住", "采购单：2.70 元/双，每间灰白共 2 双"),
    ("一次性耗材", "梳子", "实采", 0.43, 1, "每次入住", "采购单：0.43 元/个，每间 1 个"),
    ("一次性耗材", "护理包（棉片、棉签、指甲锉、头绳）", "实采", 0.45, 1, "每次入住", "采购单：0.45 元/个，每间 1 个"),
    ("一次性耗材", "浴帽", "实采", 0.26, 1, "每次入住", "采购单：0.26 元/个，每间 1 个"),
    ("一次性耗材", "剃须刀（按需提供）", "实采", 0.65, 0.2, "每次入住", "单价 0.65 元；按约 20% 入住领用摊销"),
    ("一次性耗材", "儿童拖鞋（按需提供）", "实采", 2.85, 0.1, "每次入住", "单价 2.85 元；按约 10% 入住领用摊销"),
    ("一次性耗材", "一次性马桶垫（德佑）", "实采", 1.00, 1, "每次入住", "天猫实付 99.8 元/100 片 ≈ 1.00 元/片"),
    ("一次性耗材", "75 度酒精湿巾（德佑，单片装）", "实采", 0.27, 1, "每次入住", "天猫实付 54.12 元/200 片 ≈ 0.27 元/片"),
    ("一次性耗材", "一次性热水壶内胆", "实采", 1.50, 1, "每次入住", "1.50 元/个"),
    ("一次性耗材", "纸巾（卷纸、抽纸）", "实采", 2.00, 1, "每次入住", "每间 2.00 元"),
    ("一次性耗材", "垃圾袋", "估算", 0.20, 3, "每次入住", "估算值，金额极小"),
    ("矿泉水", "矿泉水", "实采", 1.50, 4, "每间夜", "1.50 元/瓶，每间每晚 4 瓶"),
    ("迷你吧", "迷你吧（饮料、零食、茶包）", "实采", 9.00, 1, "每次入住", "9.00 元/间"),
    ("布草洗涤+运费", "床单洗涤", "实采", 3.20, 1, "每次入住", "洗涤厂 2026-11 账单：3.20 元/条"),
    ("布草洗涤+运费", "被套洗涤", "实采", 3.80, 1, "每次入住", "洗涤厂账单：3.80 元/条"),
    ("布草洗涤+运费", "枕套洗涤", "实采", 2.00, 2.35, "每次入住", "账单 2.00 元/个；11 月 113 个÷48 套 ≈ 2.35"),
    ("布草洗涤+运费", "布草运费（摊到每套）", "实采", f"={C_SHIP}/{C_SETS}", 1, "每次入住", "一趟 40 元 ÷ 9 套，自动联动上方参数；毛巾/浴巾/地巾自洗，水电已含在总水电中"),
    ("观光车票", "码头观光车票", "实采", 10.00, 1, "每人每次", "10 元/人（2 人一间即 20 元）"),
    ("伴手礼", "离店伴手礼（小鱼干、月饼等）", "实采", 6.00, 1, "每次入住", "6.00 元/间"),
    ("早餐", "早餐食材", "实采", 10.00, 1, "每人每晚", "10 元/人（只算食材）"),
    ("水电", "电费（2026 年分摊）", "实采", f"={C_ELEC}/{C_N26}", 1, "每间夜", "2026 年电费 15,070.73 ÷ 推算间夜数"),
    ("水电", "水费（2026 年分摊）", "实采", f"={C_WATER}/{C_N26}", 1, "每间夜", "2026 年水费 3,744.94 ÷ 推算间夜数"),
]

first = hr + 1
last = first + len(items) - 1
total_row = last + 1

dv = DataValidation(type="list", formula1='"每间夜,每次入住,每人每晚,每人每次"', allow_blank=False)
ws.add_data_validation(dv)

for i, (cat, name, src, price, qty, basis, note) in enumerate(items):
    r = first + i
    ws.row_dimensions[r].height = 21
    row_fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
    style_range(ws, r, 1, 11, fill=row_fill, border=BORDER_CELL)

    c_cat = ws.cell(r, 1, cat)
    c_cat.font = fnt(9.5, bold=True, color="334155")
    c_cat.alignment = ALIGN_C

    c_name = ws.cell(r, 2, name)
    c_name.font = fnt(9.5)
    c_name.alignment = ALIGN_L

    c_src = ws.cell(r, 3, src)
    c_src.font = fnt(8.5, bold=True, color=("166534" if src == "实采" else "92400E"))
    c_src.fill = FILL_TAG_OK if src == "实采" else FILL_TAG_ES
    c_src.alignment = ALIGN_C

    is_formula = isinstance(price, str) and price.startswith("=")
    c_p = ws.cell(r, 4, price)
    c_p.number_format = FMT_YUAN
    c_p.alignment = ALIGN_R
    if not is_formula:
        c_p.fill = FILL_INPUT
        c_p.font = fnt(9.5, color=("2563EB" if src == "估算" else "111827"))
    else:
        c_p.font = fnt(9.5, color="1B365D")

    c_q = ws.cell(r, 5, qty)
    c_q.fill = FILL_INPUT
    c_q.font = fnt(9.5, color="111827")
    c_q.alignment = ALIGN_R
    c_q.number_format = '0.##'

    c_b = ws.cell(r, 6, basis)
    c_b.fill = FILL_INPUT
    c_b.font = fnt(9.5)
    c_b.alignment = ALIGN_C
    dv.add(c_b)

    c_amt = ws.cell(r, 7, f"=D{r}*E{r}")
    c_amt.number_format = FMT_YUAN
    c_amt.font = fnt(9.5)
    c_amt.alignment = ALIGN_R

    c_coef = ws.cell(r, 8, f'=IF(F{r}="每间夜",1,IF(F{r}="每次入住",1/{C_STAY},IF(F{r}="每人每晚",{C_PPL},IF(F{r}="每人每次",{C_PPL}/{C_STAY},0))))')
    c_coef.number_format = FMT_DEC2
    c_coef.font = fnt(9.5, color="64748B")
    c_coef.alignment = ALIGN_R

    c_vn = ws.cell(r, 9, f"=G{r}*H{r}")
    c_vn.number_format = FMT_YUAN
    c_vn.font = fnt(9.5, bold=True, color="111827")
    c_vn.alignment = ALIGN_R

    c_pct = ws.cell(r, 10, f"=IF($I${total_row}=0,0,I{r}/$I${total_row})")
    c_pct.number_format = FMT_PCT
    c_pct.font = fnt(9.5, color="475569")
    c_pct.alignment = ALIGN_R

    c_note = ws.cell(r, 11, note)
    c_note.font = fnt(9, color="64748B")
    c_note.alignment = ALIGN_L

# 合计行
ws.row_dimensions[total_row].height = 26
style_range(ws, total_row, 1, 11, fill=FILL_TOTAL, border=BORDER_TOTAL)
ws.cell(total_row, 1, "合计").font = fnt(10.5, bold=True, color="14532D")
ws.cell(total_row, 1).alignment = ALIGN_C
ws.cell(total_row, 2, "每间夜变动成本合计").font = fnt(10.5, bold=True, color="14532D")
ws.cell(total_row, 2).alignment = ALIGN_L
c_tot = ws.cell(total_row, 9, f"=SUM(I{first}:I{last})")
c_tot.number_format = FMT_YUAN
c_tot.font = fnt(11, bold=True, color="14532D")
c_tot.alignment = ALIGN_R
c_totp = ws.cell(total_row, 10, f"=SUM(J{first}:J{last})")
c_totp.number_format = FMT_PCT
c_totp.font = fnt(10, bold=True, color="14532D")
c_totp.alignment = ALIGN_R
ws.cell(total_row, 11, "占 700 元均价比例见上方指标卡；扣除后剩余用来覆盖房租、工资、折旧等固定成本").font = fnt(9, color="166534")
ws.cell(total_row, 11).alignment = ALIGN_L

# 回填顶部 5 张 KPI 卡
kpi_values = [
    (1, f"=I{total_row}", '"¥"#,##0.00', "1B365D"),
    (3, f"=IF({C_ADR}=0,0,I{total_row}/{C_ADR})", FMT_PCT, "B45309"),
    (5, f"={C_ADR}-I{total_row}", '"¥"#,##0.00', "15803D"),
    (7, f"={C_N26}", '#,##0.0" 间夜"', "1B365D"),
    (9, f"=I{total_row}*{C_N26}", '"¥"#,##0', "1B365D"),
]
for col_s, formula, num_fmt, clr in kpi_values:
    c = ws.cell(5, col_s, formula)
    c.font = fnt(15, bold=True, color=clr)
    c.number_format = num_fmt
    c.alignment = ALIGN_C

# ---------- 三、九大类汇总表 + 横向条形图 ----------
cr = total_row + 2
ws.row_dimensions[cr - 1].height = 12
ws.merge_cells(f"A{cr}:K{cr}")
ws.cell(cr, 1, "三、按大类汇总（含 2026 全年估算支出）").font = fnt(11, bold=True, color="1B365D")
ws.cell(cr, 1).alignment = ALIGN_L
style_range(ws, cr, 1, 11, fill=FILL_SEC, border=BORDER_CELL)
ws.row_dimensions[cr].height = 24

chr_r = cr + 1
ws.row_dimensions[chr_r].height = 24
cat_headers = [(1, "成本大类"), (2, "每间夜成本（元）"), (3, "占变动成本比例"), (4, "占均价比例"), (5, "2026 年估算总额（元）")]
for col_i, h in cat_headers:
    c = ws.cell(chr_r, col_i, h)
    c.fill = FILL_NAVY
    c.font = fnt(9.5, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C
    c.border = BORDER_HEAD

cat_start = chr_r + 1
for i, cat in enumerate(CATS):
    rr = cat_start + i
    ws.row_dimensions[rr].height = 21
    rfill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
    style_range(ws, rr, 1, 5, fill=rfill, border=BORDER_CELL)
    ws.cell(rr, 1, cat).font = fnt(9.5, bold=True)
    ws.cell(rr, 1).alignment = ALIGN_L

    c2 = ws.cell(rr, 2, f'=SUMIF($A${first}:$A${last},A{rr},$I${first}:$I${last})')
    c2.number_format = FMT_YUAN; c2.font = fnt(9.5, bold=True); c2.alignment = ALIGN_R

    c3 = ws.cell(rr, 3, f"=IF($I${total_row}=0,0,B{rr}/$I${total_row})")
    c3.number_format = FMT_PCT; c3.font = fnt(9.5); c3.alignment = ALIGN_R

    c4 = ws.cell(rr, 4, f"=IF({C_ADR}=0,0,B{rr}/{C_ADR})")
    c4.number_format = FMT_PCT; c4.font = fnt(9.5, color="64748B"); c4.alignment = ALIGN_R

    c5 = ws.cell(rr, 5, f"=B{rr}*{C_N26}")
    c5.number_format = '#,##0'; c5.font = fnt(9.5); c5.alignment = ALIGN_R

cat_end = cat_start + len(CATS) - 1
cat_tot = cat_end + 1
ws.row_dimensions[cat_tot].height = 24
style_range(ws, cat_tot, 1, 5, fill=FILL_TOTAL, border=BORDER_TOTAL)
ws.cell(cat_tot, 1, "合计").font = fnt(10, bold=True, color="14532D")
ws.cell(cat_tot, 1).alignment = ALIGN_L
ws.cell(cat_tot, 2, f"=SUM(B{cat_start}:B{cat_end})").number_format = FMT_YUAN
ws.cell(cat_tot, 3, f"=SUM(C{cat_start}:C{cat_end})").number_format = FMT_PCT
ws.cell(cat_tot, 4, f"=SUM(D{cat_start}:D{cat_end})").number_format = FMT_PCT
ws.cell(cat_tot, 5, f"=SUM(E{cat_start}:E{cat_end})").number_format = '#,##0'
for j in range(2, 6):
    ws.cell(cat_tot, j).font = fnt(10, bold=True, color="14532D")
    ws.cell(cat_tot, j).alignment = ALIGN_R

# 条形图放在右侧 F–K 列
chart = BarChart()
chart.type = "bar"
chart.style = 10
chart.title = "各成本大类每间夜金额（元）"
chart.legend = None
data_ref = Reference(ws, min_col=2, min_row=chr_r, max_row=cat_end)
cats_ref = Reference(ws, min_col=1, min_row=cat_start, max_row=cat_end)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.series[0].graphicalProperties.solidFill = "2B5B84"
chart.width = 16
chart.height = 7.2
ws.add_chart(chart, f"G{chr_r}")

# ---------- 辅助汇总区（供淡旺季对比表引用） ----------
br = cat_tot + 2
ws.row_dimensions[br].height = 18
ws.cell(br, 1, "【公式引用区·勿删】按计费口径汇总单次金额").font = fnt(8.5, italic=True, color="94A3B8")
BASIS = {}
for i, b in enumerate(["每间夜", "每次入住", "每人每晚", "每人每次"]):
    rr = br + 1 + i
    ws.row_dimensions[rr].height = 18
    ws.cell(rr, 1, b).font = fnt(8.5, color="94A3B8")
    c = ws.cell(rr, 2, f'=SUMIF($F${first}:$F${last},A{rr},$G${first}:$G${last})')
    c.number_format = FMT_YUAN; c.font = fnt(8.5, color="94A3B8"); c.alignment = ALIGN_R
    BASIS[b] = f"'变动成本测算'!$B${rr}"

col_widths_1 = [16, 36, 7, 12, 8, 11, 12, 10, 14, 9, 44]
for idx, w in enumerate(col_widths_1, 1):
    ws.column_dimensions[get_column_letter(idx)].width = w
ws.freeze_panes = f"C{first}"


# ==============================================================================
# 工作表 2：淡旺季对比
# ==============================================================================
s = wb.create_sheet("淡旺季对比")
setup_sheet(
    s,
    "海春暖院民宿｜淡旺季单间夜变动成本与毛利对比",
    "各项单价沿用「变动成本测算」表，这里按不同季节调整均价、入住人数和连住晚数（黄色格可修改）。",
    5,
)
s.row_dimensions[3].height = 10
s.row_dimensions[4].height = 26

s_headers = ["测算指标", "旺季（7/8月）", "全年均价（基准）", "平季（5/6/9/10月）", "淡季（4/11月）"]
for j, h in enumerate(s_headers, 1):
    c = s.cell(4, j, h)
    c.fill = FILL_NAVY; c.font = fnt(10, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C; c.border = BORDER_HEAD

s_inputs = [
    ("平均到手房价（元/间夜）", [677.58, f"='变动成本测算'!{C_ADR}", 637.69, 612.15], FMT_YUAN),
    ("平均每间入住人数（估算）", [2.0, f"='变动成本测算'!{C_PPL}", 2.0, 2.0], FMT_DEC1),
    ("平均连住晚数（携程实测）", [1.24, f"='变动成本测算'!{C_STAY}", 1.21, 1.05], FMT_DEC2),
]
for i, (label, vals, fmt) in enumerate(s_inputs):
    rr = 5 + i
    s.row_dimensions[rr].height = 24
    s.cell(rr, 1, label).font = fnt(10, bold=True)
    s.cell(rr, 1).alignment = ALIGN_L
    s.cell(rr, 1).border = BORDER_CELL
    for j, v in enumerate(vals):
        c = s.cell(rr, 2 + j, v)
        is_f = isinstance(v, str) and v.startswith("=")
        c.fill = FILL_ZEBRA if is_f else FILL_INPUT
        c.font = fnt(10, bold=is_f, color=("1B365D" if is_f else "2563EB"))
        c.number_format = fmt
        c.alignment = ALIGN_R
        c.border = BORDER_CELL

s_outputs = [
    ("每间夜变动成本（元）", FMT_YUAN, False),
    ("变动成本占房价比例", FMT_PCT, False),
    ("每间夜边际贡献（元）", FMT_YUAN, True),
    ("边际贡献率", FMT_PCT, True),
]
for k, (label, fmt, is_hi) in enumerate(s_outputs):
    rr = 9 + k
    s.row_dimensions[rr].height = 25
    fill = FILL_TOTAL if is_hi else FILL_WHITE
    bdr = BORDER_TOTAL if k == len(s_outputs) - 1 else BORDER_CELL
    c1 = s.cell(rr, 1, label)
    c1.font = fnt(10, bold=True, color=("14532D" if is_hi else "1F2937"))
    c1.alignment = ALIGN_L; c1.fill = fill; c1.border = bdr

for j, col in enumerate("BCDE"):
    adr, ppl, n = f"{col}5", f"{col}6", f"{col}7"
    v_formula = (
        f"={BASIS['每间夜']}+{BASIS['每次入住']}/{n}"
        f"+{BASIS['每人每晚']}*{ppl}+{BASIS['每人每次']}*{ppl}/{n}"
    )
    formulas = [
        v_formula,
        f"=IF({adr}=0,0,{col}9/{adr})",
        f"={adr}-{col}9",
        f"=IF({adr}=0,0,{col}11/{adr})",
    ]
    for k, f in enumerate(formulas):
        rr = 9 + k
        is_hi = s_outputs[k][2]
        fill = FILL_TOTAL if is_hi else FILL_WHITE
        bdr = BORDER_TOTAL if k == len(s_outputs) - 1 else BORDER_CELL
        c = s.cell(rr, 2 + j, f)
        c.number_format = s_outputs[k][1]
        c.font = fnt(10.5, bold=True, color=("14532D" if is_hi else "1B365D"))
        c.alignment = ALIGN_R; c.fill = fill; c.border = bdr

for idx, w in enumerate([24, 20, 20, 18, 18], 1):
    s.column_dimensions[get_column_letter(idx)].width = w


# ==============================================================================
# 工作表 3：2026年携程后台财务数据
# ==============================================================================
e = wb.create_sheet("2026年携程后台财务数据")
setup_sheet(
    e,
    "2026 年携程 eBooking 后台分月经营与财务结算数据",
    "数据来源：携程 eBooking（经营报告 + 财务结算·预付对账 + 收款记录），含携程/去哪儿/同程，按离店日期归属月份，统计截至 2026-12-04。",
    12,
)
e.row_dimensions[3].height = 10

e_headers = [
    "月份", "离店间夜\n(经营报告)", "结算间夜\n(预付对账)", "销售额\n(元)",
    "订单结算金额\n(元)", "补偿/赔款\n调整(元)", "实际到手金额\n(元)",
    "销售额与结算\n差额(元)", "均卖价 ADR\n(元)", "均到手价\n(元)",
    "在店出租率", "备注"
]
e.row_dimensions[4].height = 30
for j, h in enumerate(e_headers, 1):
    c = e.cell(4, j, h)
    c.fill = FILL_NAVY; c.font = fnt(9.5, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C; c.border = BORDER_HEAD

ebk_rows = [
    ("2026-01", 1, 1, 571.35, 543.19, 0.00, 0.0556, "不含跨年周 2025-12-31 赔款 -162.96 元"),
    ("2026-02", 5, 5, 4344.96, 3775.07, 0.00, 0.0758, ""),
    ("2026-03", 4, 4, 2870.68, 2696.20, 0.00, 0.0269, ""),
    ("2026-04", 12, 12, 9353.32, 8766.35, -47.54, 0.0667, "含 202604 补偿费用 -47.54 元"),
    ("2026-05", 45, 45, 35042.81, 32063.89, 0.00, 0.2419, ""),
    ("2026-06", 23, 23, 14554.69, 13566.78, 0.00, 0.1333, ""),
    ("2026-07", 47, 49, 31573.89, 30780.24, 0.00, 0.2634, "经营报告离店 47 间夜 vs 预付对账 49 间夜"),
    ("2026-08", 55, 55, 42565.07, 39688.31, 0.00, 0.2849, ""),
    ("2026-09", 56, 56, 29868.86, 28314.38, -300.67, 0.3500, "含 202609 补偿费用 -300.67 元"),
    ("2026-10", 47, 47, 37612.15, 35400.33, 0.00, 0.2258, ""),
    ("2026-11", 11, 11, 6007.62, 5360.61, 0.00, 0.0500, ""),
    ("2026-12（截至12-04）", 0, 0, 0.00, 0.00, 0.00, 0.0000, "12-01 至 12-29 季节性闭店"),
]

for i, (m, dep, sett, gmv, ord_s, adj, occ, note) in enumerate(ebk_rows):
    rr = 5 + i
    e.row_dimensions[rr].height = 22
    rfill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
    style_range(e, rr, 1, 12, fill=rfill, border=BORDER_CELL)

    e.cell(rr, 1, m).font = fnt(9.5, bold=True); e.cell(rr, 1).alignment = ALIGN_C
    e.cell(rr, 2, dep).number_format = FMT_INT; e.cell(rr, 2).font = fnt(9.5); e.cell(rr, 2).alignment = ALIGN_R
    e.cell(rr, 3, sett).number_format = FMT_INT; e.cell(rr, 3).font = fnt(9.5); e.cell(rr, 3).alignment = ALIGN_R
    e.cell(rr, 4, gmv).number_format = FMT_YUAN; e.cell(rr, 4).font = fnt(9.5); e.cell(rr, 4).alignment = ALIGN_R
    e.cell(rr, 5, ord_s).number_format = FMT_YUAN; e.cell(rr, 5).font = fnt(9.5); e.cell(rr, 5).alignment = ALIGN_R
    e.cell(rr, 6, adj).number_format = FMT_YUAN; e.cell(rr, 6).font = fnt(9.5, color=("DC2626" if adj < 0 else "64748B")); e.cell(rr, 6).alignment = ALIGN_R
    e.cell(rr, 7, f"=E{rr}+F{rr}").number_format = FMT_YUAN; e.cell(rr, 7).font = fnt(9.5, bold=True, color="1B365D"); e.cell(rr, 7).alignment = ALIGN_R
    e.cell(rr, 8, f"=D{rr}-E{rr}").number_format = FMT_YUAN; e.cell(rr, 8).font = fnt(9.5, color="64748B"); e.cell(rr, 8).alignment = ALIGN_R
    e.cell(rr, 9, f"=IF(B{rr}=0,0,D{rr}/B{rr})").number_format = FMT_YUAN; e.cell(rr, 9).font = fnt(9.5); e.cell(rr, 9).alignment = ALIGN_R
    e.cell(rr, 10, f"=IF(C{rr}=0,0,G{rr}/C{rr})").number_format = FMT_YUAN; e.cell(rr, 10).font = fnt(9.5); e.cell(rr, 10).alignment = ALIGN_R
    e.cell(rr, 11, occ).number_format = FMT_PCT; e.cell(rr, 11).font = fnt(9.5); e.cell(rr, 11).alignment = ALIGN_R
    e.cell(rr, 12, note).font = fnt(9, color="64748B"); e.cell(rr, 12).alignment = ALIGN_L

tr = 17
e.row_dimensions[tr].height = 26
style_range(e, tr, 1, 12, fill=FILL_TOTAL, border=BORDER_TOTAL)
e.cell(tr, 1, "全年合计").font = fnt(10, bold=True, color="14532D"); e.cell(tr, 1).alignment = ALIGN_C
for ci, fmt in [(2, FMT_INT), (3, FMT_INT), (4, FMT_YUAN), (5, FMT_YUAN), (6, FMT_YUAN), (7, FMT_YUAN), (8, FMT_YUAN)]:
    col_l = get_column_letter(ci)
    c = e.cell(tr, ci, f"=SUM({col_l}5:{col_l}16)")
    c.number_format = fmt; c.font = fnt(10, bold=True, color="14532D"); c.alignment = ALIGN_R
e.cell(tr, 9, f"=IF(B{tr}=0,0,D{tr}/B{tr})").number_format = FMT_YUAN
e.cell(tr, 9).font = fnt(10, bold=True, color="14532D"); e.cell(tr, 9).alignment = ALIGN_R
e.cell(tr, 10, f"=IF(C{tr}=0,0,G{tr}/C{tr})").number_format = FMT_YUAN
e.cell(tr, 10).font = fnt(10, bold=True, color="14532D"); e.cell(tr, 10).alignment = ALIGN_R
e.cell(tr, 11, "—").font = fnt(10, bold=True, color="14532D"); e.cell(tr, 11).alignment = ALIGN_C
e.cell(tr, 12, "含跨年周 25-12-31 赔款 -162.96 元时，银行实收 200,444.18 元").font = fnt(9, color="166534"); e.cell(tr, 12).alignment = ALIGN_L

# ---------- 全渠道营收对照区（第 19–25 行） ----------
e.row_dimensions[18].height = 12
e.merge_cells("A19:E19")
e.cell(19, 1, "二、2026 年全渠道营收与携程渠道占比对照").font = fnt(10.5, bold=True, color="1B365D")
e.cell(19, 1).alignment = ALIGN_L
style_range(e, 19, 1, 5, fill=FILL_SEC, border=BORDER_CELL)
e.row_dimensions[19].height = 24

cmp_rows = [
    ("2026 年总营收（记账系统）", f"='变动成本测算'!{C_REV26}", FMT_YUAN, "100.0%", "来自「变动成本测算」表总收入"),
    ("携程系实际到手金额（eBooking）", "=G17", FMT_YUAN, "=B21/B20", "含携程、去哪儿、同程旅行"),
    ("非携程渠道营收（推算差额）", "=B20-B21", FMT_YUAN, "=B22/B20", "微信直客、美团、老客复购等"),
    ("携程待开技术服务费发票总额", 8277.00, FMT_YUAN, "=B23/D17", "底价预付模式；仅作税票参考，含跨年首周 73.23"),
]
for idx_c, (lbl, val, fmt, pct_f, note) in enumerate(cmp_rows):
    rr = 20 + idx_c
    e.row_dimensions[rr].height = 22
    style_range(e, rr, 1, 5, fill=(FILL_ZEBRA if idx_c % 2 == 1 else FILL_WHITE), border=BORDER_CELL)
    e.cell(rr, 1, lbl).font = fnt(9.5, bold=(idx_c < 2)); e.cell(rr, 1).alignment = ALIGN_L
    c_v = e.cell(rr, 2, val); c_v.number_format = fmt; c_v.font = fnt(9.5, bold=(idx_c < 2)); c_v.alignment = ALIGN_R
    c_p = e.cell(rr, 3, pct_f if pct_f.startswith("=") else 1.0)
    c_p.number_format = FMT_PCT; c_p.font = fnt(9.5, color="475569"); c_p.alignment = ALIGN_R
    e.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
    e.cell(rr, 4, note).font = fnt(9, color="64748B"); e.cell(rr, 4).alignment = ALIGN_L

# 柱状图：2026 年携程分月实际到手金额
echart = BarChart()
echart.type = "col"
echart.style = 10
echart.title = "2026 年携程系分月实际到手金额（元）"
echart.legend = None
edata = Reference(e, min_col=7, min_row=4, max_row=16)
ecats = Reference(e, min_col=1, min_row=5, max_row=16)
echart.add_data(edata, titles_from_data=True)
echart.set_categories(ecats)
echart.series[0].graphicalProperties.solidFill = "1B365D"
echart.width = 18
echart.height = 7.5
e.add_chart(echart, "G19")

col_widths_3 = [18, 12, 12, 13, 14, 12, 14, 14, 12, 12, 12, 36]
for idx, w in enumerate(col_widths_3, 1):
    e.column_dimensions[get_column_letter(idx)].width = w
e.freeze_panes = "B5"


# ==============================================================================
# 工作表 4：2027年50万年度预算
# ==============================================================================
b = wb.create_sheet("2027年50万年度预算")
setup_sheet(
    b,
    "海春暖院民宿｜2027 年 50 万到手营收年度预算表",
    "口径：50 万为实际到手净收入（已扣 OTA 佣金）；运营费用已剔除 2026 年一次性历史工程款（2.6 万）与绿化（0.6 万）。黄色单元格可调。",
    7,
)
b.row_dimensions[3].height = 8

# 顶部 4 张核心预算 KPI 卡（第 4–5 行）
b.row_dimensions[4].height = 20
b.row_dimensions[5].height = 30
bkpi = [
    (1, 2, "2027 目标到手营收", "=B8", '"¥"#,##0', "1B365D"),
    (3, 3, "目标销售间夜", "=B10", '#,##0" 间夜"', "1B365D"),
    (4, 5, "预计经营净利润（未含折旧）", "=B37", '"¥"#,##0', "15803D"),
    (6, 7, "全年保本营收 / 间夜", "=B39", '"¥"#,##0', "B45309"),
]
for c1, c2, lbl, fml, fmt, clr in bkpi:
    if c2 > c1:
        b.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        b.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
    lc = b.cell(4, c1, lbl); lc.font = fnt(9.5, bold=True, color="475569"); lc.alignment = ALIGN_C
    vc = b.cell(5, c1, fml); vc.font = fnt(15, bold=True, color=clr); vc.number_format = fmt; vc.alignment = ALIGN_C
    style_range(b, 4, c1, c2, fill=FILL_KPI, border=Border(left=THIN_GRAY, right=THIN_GRAY, top=MED_NAVY))
    style_range(b, 5, c1, c2, fill=FILL_KPI, border=Border(left=THIN_GRAY, right=THIN_GRAY, bottom=THIN_GRAY))

b.row_dimensions[6].height = 10

# 一、核心预算假设（第 7–10 行）
b.merge_cells("A7:G7")
b.cell(7, 1, "一、2027 年核心目标假设").font = fnt(11, bold=True, color="1B365D"); b.cell(7, 1).alignment = ALIGN_L
style_range(b, 7, 1, 7, fill=FILL_SEC, border=BORDER_CELL)
b.row_dimensions[7].height = 24

b_assump = [
    ("2027 年目标到手营收（元）", 500000, FMT_YUAN, True, "净到手口径（已扣携程底价佣金）"),
    ("2027 年目标平均房价（元/间夜）", 700, FMT_YUAN, True, "与 2026 均价持平；若提价到 750 元只需卖 667 间夜"),
    ("2027 年目标销售间夜数", "=B8/B9", FMT_DEC1, False, "自动计算 = 目标营收 ÷ 目标均价（约 714 间夜）"),
]
for i, (lbl, val, fmt, is_inp, note) in enumerate(b_assump):
    rr = 8 + i
    b.row_dimensions[rr].height = 22
    b.cell(rr, 1, lbl).font = fnt(10, bold=(not is_inp)); b.cell(rr, 1).alignment = ALIGN_L
    vc = b.cell(rr, 2, val); vc.number_format = fmt; vc.alignment = ALIGN_R
    vc.font = fnt(10, bold=(not is_inp), color=("1B365D" if not is_inp else "111827"))
    b.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    b.cell(rr, 3, note).font = fnt(9, color="64748B"); b.cell(rr, 3).alignment = ALIGN_L
    style_range(b, rr, 1, 7, fill=None, border=BORDER_CELL)
    vc.fill = FILL_INPUT if is_inp else FILL_TOTAL

b.row_dimensions[11].height = 10

# 二、变动成本预算（第 12–23 行）
b.merge_cells("A12:G12")
b.cell(12, 1, "二、2027 年客房变动成本预算（联动第一页实采单价，水电按固定底耗 + 增量摊薄）").font = fnt(11, bold=True, color="1B365D")
b.cell(12, 1).alignment = ALIGN_L
style_range(b, 12, 1, 7, fill=FILL_SEC, border=BORDER_CELL)
b.row_dimensions[12].height = 24

bh = ["成本项目", "2027 年度预算(元)", "占营收比例", "单间夜成本(元)", "2026 估算参考(元)", "管控方式", "说明"]
b.row_dimensions[13].height = 25
for j, h in enumerate(bh, 1):
    c = b.cell(13, j, h); c.fill = FILL_NAVY; c.font = fnt(9.5, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C; c.border = BORDER_HEAD

# 引用第一页九大类汇总表（cat_start..cat_end，CATS 顺序：水电,早餐,观光车票,布草洗涤+运费,一次性耗材,洗护用品,迷你吧,矿泉水,伴手礼）
var_b_rows = [
    ("水电费（固定底耗 6,000 + 增量 28.8/间夜）", "=6000+28.8*$B$10", 18816, "看单间夜红线", "间夜放大后单位水电从 42.3 元摊薄至约 37.2 元"),
    ("早餐食材", f"='变动成本测算'!B{cat_start+1}*$B$10", 8896, "看单间夜红线", "10 元/人 × 2 人"),
    ("观光车票", f"='变动成本测算'!B{cat_start+2}*$B$10", 6843, "看单间夜红线", "10 元/人 × 2 人 ÷ 1.3 晚"),
    ("布草洗涤 + 运费", f"='变动成本测算'!B{cat_start+3}*$B$10", 5524, "看单间夜红线", "床单/被套/枕套送洗 + 40元/9套运费；毛巾自洗"),
    ("一次性耗材", f"='变动成本测算'!B{cat_start+4}*$B$10", 4970, "看单间夜红线", "按实采单价"),
    ("洗护用品（ACCA + 儿童洗护）", f"='变动成本测算'!B{cat_start+5}*$B$10", 4389, "看单间夜红线", "儿童洗护若改按需提供可再省 2–3 千"),
    ("迷你吧", f"='变动成本测算'!B{cat_start+6}*$B$10", 3080, "看单间夜红线", "9 元/间 ÷ 1.3 晚"),
    ("矿泉水", f"='变动成本测算'!B{cat_start+7}*$B$10", 2669, "看单间夜红线", "1.5 元 × 4 瓶"),
    ("伴手礼", f"='变动成本测算'!B{cat_start+8}*$B$10", 2053, "看单间夜红线", "6 元/间 ÷ 1.3 晚"),
]
vb_start = 14
for i, (name, fml, ref26, ctrl, note) in enumerate(var_b_rows):
    rr = vb_start + i
    b.row_dimensions[rr].height = 21
    style_range(b, rr, 1, 7, fill=(FILL_ZEBRA if i % 2 == 1 else FILL_WHITE), border=BORDER_CELL)
    b.cell(rr, 1, name).font = fnt(9.5); b.cell(rr, 1).alignment = ALIGN_L
    c2 = b.cell(rr, 2, fml); c2.number_format = '#,##0'; c2.font = fnt(9.5, bold=True); c2.alignment = ALIGN_R
    c3 = b.cell(rr, 3, f"=IF($B$8=0,0,B{rr}/$B$8)"); c3.number_format = FMT_PCT; c3.font = fnt(9.5); c3.alignment = ALIGN_R
    c4 = b.cell(rr, 4, f"=IF($B$10=0,0,B{rr}/$B$10)"); c4.number_format = FMT_YUAN; c4.font = fnt(9.5, color="1B365D"); c4.alignment = ALIGN_R
    c5 = b.cell(rr, 5, ref26); c5.number_format = '#,##0'; c5.font = fnt(9.5, color="64748B"); c5.alignment = ALIGN_R
    b.cell(rr, 6, ctrl).font = fnt(9, color="475569"); b.cell(rr, 6).alignment = ALIGN_C
    b.cell(rr, 7, note).font = fnt(9, color="64748B"); b.cell(rr, 7).alignment = ALIGN_L

vb_tot = vb_start + len(var_b_rows)  # row 23
b.row_dimensions[vb_tot].height = 24
style_range(b, vb_tot, 1, 7, fill=FILL_TOTAL, border=BORDER_TOTAL)
b.cell(vb_tot, 1, "变动成本小计").font = fnt(10, bold=True, color="14532D"); b.cell(vb_tot, 1).alignment = ALIGN_L
b.cell(vb_tot, 2, f"=SUM(B{vb_start}:B{vb_tot-1})").number_format = '#,##0'
b.cell(vb_tot, 3, f"=B{vb_tot}/$B$8").number_format = FMT_PCT
b.cell(vb_tot, 4, f"=B{vb_tot}/$B$10").number_format = FMT_YUAN
b.cell(vb_tot, 5, f"=SUM(E{vb_start}:E{vb_tot-1})").number_format = '#,##0'
for j in range(2, 6):
    b.cell(vb_tot, j).font = fnt(10, bold=True, color="14532D"); b.cell(vb_tot, j).alignment = ALIGN_R
b.cell(vb_tot, 6, "≤ 125 元/间夜").font = fnt(9.5, bold=True, color="14532D"); b.cell(vb_tot, 6).alignment = ALIGN_C
b.cell(vb_tot, 7, "随间夜量浮动，重点盯单间夜不超 125 元").font = fnt(9, color="166534"); b.cell(vb_tot, 7).alignment = ALIGN_L

b.row_dimensions[24].height = 10

# 三、固定与运营费用预算（第 25–35 行）
b.merge_cells("A25:G25")
b.cell(25, 1, "三、2027 年固定与运营费用预算（已剔除 2026 年历史工程款 2.6 万 + 绿化 0.6 万）").font = fnt(11, bold=True, color="1B365D")
b.cell(25, 1).alignment = ALIGN_L
style_range(b, 25, 1, 7, fill=FILL_SEC, border=BORDER_CELL)
b.row_dimensions[25].height = 24

fb_start = 26
fixed_b_rows = [
    ("人工成本（工资 + 福利 + 旺季提成/兼职）", 115000, 102446, "年度总额上限", "比去年多留 1.26 万给旺季提成/兼职，淡季控排班"),
    ("房租", 26000, 25500, "合同固定", "按实际合同年租核对填写"),
    ("日常维保与消杀（无工程款、无绿化）", 10000, 43557, "年度总额上限", "去年含 2.6 万工程款 + 0.6 万绿化，今年回归常态小修"),
    ("低值易耗与小件补货（布草/器皿/工具）", 12000, 21315, "年度总额上限", "以补损为主，不再大规模新购"),
    ("家电家具更新预备金", 6000, 12814, "年度总额上限", "海岛高盐防腐，留小额替换"),
    ("营销推广与渠道运营（小红书/老客维护）", 12000, 0, "按转化投放", "冲 50 万需主动获客，占营收 2.4%"),
    ("办公杂费（服务费/交通/通讯/电视会员等）", 13000, 14000, "年度总额上限", "略低于去年"),
    ("不可预见预备金（台风/设备突发维修）", 8000, 6036, "应急专款", "不发生则直接转为净利润"),
]
for i, (name, bud, ref26, ctrl, note) in enumerate(fixed_b_rows):
    rr = fb_start + i
    b.row_dimensions[rr].height = 21
    style_range(b, rr, 1, 7, fill=(FILL_ZEBRA if i % 2 == 1 else FILL_WHITE), border=BORDER_CELL)
    b.cell(rr, 1, name).font = fnt(9.5); b.cell(rr, 1).alignment = ALIGN_L
    c2 = b.cell(rr, 2, bud); c2.number_format = '#,##0'; c2.font = fnt(9.5, bold=True); c2.fill = FILL_INPUT; c2.alignment = ALIGN_R
    c3 = b.cell(rr, 3, f"=IF($B$8=0,0,B{rr}/$B$8)"); c3.number_format = FMT_PCT; c3.font = fnt(9.5); c3.alignment = ALIGN_R
    c4 = b.cell(rr, 4, f"=IF($B$10=0,0,B{rr}/$B$10)"); c4.number_format = FMT_YUAN; c4.font = fnt(9.5, color="64748B"); c4.alignment = ALIGN_R
    c5 = b.cell(rr, 5, ref26); c5.number_format = '#,##0'; c5.font = fnt(9.5, color="64748B"); c5.alignment = ALIGN_R
    b.cell(rr, 6, ctrl).font = fnt(9, color="475569"); b.cell(rr, 6).alignment = ALIGN_C
    b.cell(rr, 7, note).font = fnt(9, color="64748B"); b.cell(rr, 7).alignment = ALIGN_L

fb_tot = fb_start + len(fixed_b_rows)  # row 34
b.row_dimensions[fb_tot].height = 24
style_range(b, fb_tot, 1, 7, fill=FILL_TOTAL, border=BORDER_TOTAL)
b.cell(fb_tot, 1, "固定与运营费用小计").font = fnt(10, bold=True, color="14532D"); b.cell(fb_tot, 1).alignment = ALIGN_L
b.cell(fb_tot, 2, f"=SUM(B{fb_start}:B{fb_tot-1})").number_format = '#,##0'
b.cell(fb_tot, 3, f"=B{fb_tot}/$B$8").number_format = FMT_PCT
b.cell(fb_tot, 4, f"=B{fb_tot}/$B$10").number_format = FMT_YUAN
b.cell(fb_tot, 5, f"=SUM(E{fb_start}:E{fb_tot-1})").number_format = '#,##0'
for j in range(2, 6):
    b.cell(fb_tot, j).font = fnt(10, bold=True, color="14532D"); b.cell(fb_tot, j).alignment = ALIGN_R
b.cell(fb_tot, 6, "≤ 20.5 万/年").font = fnt(9.5, bold=True, color="14532D"); b.cell(fb_tot, 6).alignment = ALIGN_C
b.cell(fb_tot, 7, "比 2026 年少 2.37 万，占比从 72.5% 降至 40.4%").font = fnt(9, color="166534"); b.cell(fb_tot, 7).alignment = ALIGN_L

# 四、年度损益与保本点汇总（第 36–40 行）
b.row_dimensions[35].height = 10
sum_b_rows = [
    ("2027 年总成本预算（变动 + 固定）", f"=B{vb_tot}+B{fb_tot}", f"=B36/$B$8", f"=B36/$B$10", "单间夜全成本约 406 元（不含装修折旧）", False),
    ("预计经营现金净利润（未含装修折旧）", f"=$B$8-B36", f"=B37/$B$8", f"=B37/$B$10", "若需算真净利，再减去年度装修折旧即可", True),
    ("全年保本销售间夜数", f"=B{fb_tot}/($B$9-D{vb_tot})", "", "", "卖出超过此间夜数后，每多卖 1 间夜净赚约 576 元", False),
    ("全年保本营业收入（元）", f"=B38*$B$9", f"=B39/$B$8", "", "达到目标营收的约 49% 即可保本", False),
]
for idx_s, (lbl, f_amt, f_pct, f_unit, note, hi) in enumerate(sum_b_rows):
    rr = 36 + idx_s
    b.row_dimensions[rr].height = 24
    fill = FILL_TOTAL if hi else FILL_KPI
    bdr = BORDER_TOTAL if hi else BORDER_CELL
    style_range(b, rr, 1, 7, fill=fill, border=bdr)
    b.cell(rr, 1, lbl).font = fnt(10, bold=True, color=("14532D" if hi else "1B365D")); b.cell(rr, 1).alignment = ALIGN_L
    c2 = b.cell(rr, 2, f_amt)
    c2.number_format = '#,##0.0" 间夜"' if "间夜数" in lbl else '#,##0'
    c2.font = fnt(10.5, bold=True, color=("14532D" if hi else "1B365D")); c2.alignment = ALIGN_R
    if f_pct:
        c3 = b.cell(rr, 3, f_pct); c3.number_format = FMT_PCT; c3.font = fnt(10, bold=True); c3.alignment = ALIGN_R
    if f_unit:
        c4 = b.cell(rr, 4, f_unit); c4.number_format = FMT_YUAN; c4.font = fnt(10, bold=True); c4.alignment = ALIGN_R
    b.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=7)
    b.cell(rr, 5, note).font = fnt(9, color="475569"); b.cell(rr, 5).alignment = ALIGN_L

col_widths_4 = [34, 16, 12, 14, 16, 15, 42]
for idx, w in enumerate(col_widths_4, 1):
    b.column_dimensions[get_column_letter(idx)].width = w


# ==============================================================================
# 工作表 5：房价×营收情景对比（600/650/700/750 × 40万/45万/50万）
# ==============================================================================
m = wb.create_sheet("房价×营收情景对比")
setup_sheet(
    m,
    "海春暖院民宿｜2027 年「平均房价 × 年营收」12 情景详细对比分析",
    "测算基础：6 间房（全年可售 2,190 间夜 / 营业 11 个月 2,004 间夜）；固定及运营费用联动「2027年50万年度预算」表（20.2 万）；纯变动 8 项联动第一页（86.38 元/间夜）+ 水电底耗 6,000 + 水电增量 28.8 元/间夜。",
    13,
)
m.row_dimensions[3].height = 10

mh = [
    "年营收目标\n(到手)", "平均房价\n(元/间夜)", "需售间夜数", "全年综合\n出租率",
    "营业11个月\n出租率", "旺季5个月\n估出租率", "变动成本\n总额(元)", "单间夜变动\n成本(元)",
    "全年总成本\n(元)", "单间夜全成本\n(元)", "预计经营净利\n(元)", "经营净利率",
    "保本间夜 /\n保本营收"
]
m.row_dimensions[4].height = 30
for j, h in enumerate(mh, 1):
    c = m.cell(4, j, h)
    c.fill = FILL_NAVY; c.font = fnt(9.5, bold=True, color="FFFFFF")
    c.alignment = ALIGN_C; c.border = BORDER_HEAD

# 辅助参数引用：纯变动8项单间夜合计 = SUM('变动成本测算'!B{cat_start+1}:B{cat_start+8})
pure_v_ref = f"SUM('变动成本测算'!$B${cat_start+1}:$B${cat_start+8})"
fix_ref = f"'2027年50万年度预算'!$B${fb_tot}"

row_idx = 5
for r_i, rev_t in enumerate([400000, 450000, 500000]):
    for a_i, adr_t in enumerate([600, 650, 700, 750]):
        rr = row_idx
        m.row_dimensions[rr].height = 23
        is_target = (rev_t == 500000 and adr_t == 700)
        rfill = FILL_TOTAL if is_target else (FILL_ZEBRA if r_i % 2 == 1 else FILL_WHITE)
        style_range(m, rr, 1, 13, fill=rfill, border=BORDER_CELL)

        c1 = m.cell(rr, 1, rev_t); c1.number_format = '#,##0'; c1.font = fnt(9.5, bold=True); c1.alignment = ALIGN_R
        c2 = m.cell(rr, 2, adr_t); c2.number_format = '#,##0'; c2.font = fnt(9.5, bold=True, color="1B365D"); c2.alignment = ALIGN_R
        c3 = m.cell(rr, 3, f"=A{rr}/B{rr}"); c3.number_format = FMT_DEC1; c3.font = fnt(9.5); c3.alignment = ALIGN_R
        c4 = m.cell(rr, 4, f"=C{rr}/2190"); c4.number_format = FMT_PCT; c4.font = fnt(9.5); c4.alignment = ALIGN_R
        c5 = m.cell(rr, 5, f"=C{rr}/2004"); c5.number_format = FMT_PCT; c5.font = fnt(9.5); c5.alignment = ALIGN_R
        c6 = m.cell(rr, 6, f"=C{rr}*0.78/924"); c6.number_format = FMT_PCT; c6.font = fnt(9.5, color="B45309"); c6.alignment = ALIGN_R
        c7 = m.cell(rr, 7, f"=6000+({pure_v_ref}+28.8)*C{rr}"); c7.number_format = '#,##0'; c7.font = fnt(9.5); c7.alignment = ALIGN_R
        c8 = m.cell(rr, 8, f"=G{rr}/C{rr}"); c8.number_format = FMT_YUAN; c8.font = fnt(9.5, color="64748B"); c8.alignment = ALIGN_R
        c9 = m.cell(rr, 9, f"=G{rr}+{fix_ref}"); c9.number_format = '#,##0'; c9.font = fnt(9.5); c9.alignment = ALIGN_R
        c10 = m.cell(rr, 10, f"=I{rr}/C{rr}"); c10.number_format = FMT_YUAN; c10.font = fnt(9.5, color="64748B"); c10.alignment = ALIGN_R
        c11 = m.cell(rr, 11, f"=A{rr}-I{rr}"); c11.number_format = '#,##0'; c11.font = fnt(10, bold=True, color="15803D"); c11.alignment = ALIGN_R
        c12 = m.cell(rr, 12, f"=K{rr}/A{rr}"); c12.number_format = FMT_PCT; c12.font = fnt(9.5, bold=True, color="15803D"); c12.alignment = ALIGN_R
        c13 = m.cell(rr, 13, f'=TEXT(({fix_ref}+6000)/(B{rr}-({pure_v_ref}+28.8)),"0")&"间 / "&TEXT((({fix_ref}+6000)/(B{rr}-({pure_v_ref}+28.8)))*B{rr}/10000,"0.0")&"万"')
        c13.font = fnt(9, color="475569"); c13.alignment = ALIGN_C
        row_idx += 1

# 底部核心结论提示
m.row_dimensions[18].height = 24
m.merge_cells("A18:M18")
m.cell(18, 1, "核心结论：① 同样做到 50 万，750 均价比 600 均价少卖 167 间夜（少接待约 333 人次），净利反而多赚 1.92 万元（21.52 万 vs 19.60 万）；② 「45 万 @ 750 均价」比「40 万 @ 600 均价」少卖 67 间夜，却多赚 5.77 万元；③ 旺季 5 个月（5/7/8/9/10 月）按占全年 78% 间夜推算。").font = fnt(9.5, bold=True, color="1B365D")
m.cell(18, 1).alignment = ALIGN_L
style_range(m, 18, 1, 13, fill=FILL_SEC, border=BORDER_CELL)

col_widths_5 = [13, 11, 11, 11, 11, 12, 13, 12, 13, 12, 14, 11, 16]
for idx, w in enumerate(col_widths_5, 1):
    m.column_dimensions[get_column_letter(idx)].width = w
m.freeze_panes = "C5"

out = "/Users/duanqiyuan/Public/.gemini/antigravity/scratch/haichun-cost/海春暖院_变动成本测算表.xlsx"
wb.save(out)
print("Saved:", out)

# ---------- 用 Python 独立复算并打印全部核对结果 ----------
rev26, adr, ppl, stay = 311372.81, 700.0, 2.0, 1.2
n26 = rev26 / adr
ncum = 540000.0 / adr
coef_map = {"每间夜": 1.0, "每次入住": 1.0 / stay, "每人每晚": ppl, "每人每次": ppl / stay}

def eval_price(p):
    if not isinstance(p, str):
        return float(p)
    expr = (
        p[1:]
        .replace(C_REVCUM, "540000.0")
        .replace(C_ADR, str(adr))
        .replace(C_SHIP, "40.0")
        .replace(C_SETS, "9.0")
        .replace(C_ELEC, "15070.73")
        .replace(C_WATER, "3744.94")
        .replace(C_N26, str(n26))
    )
    return float(eval(expr))

cat_totals = {}
for cat, name, src, price, qty, basis, note in items:
    v = eval_price(price) * qty * coef_map[basis]
    cat_totals[cat] = cat_totals.get(cat, 0.0) + v

total_v = sum(cat_totals.values())
print(f"2026推算间夜: {n26:.2f}, 累计推算间夜: {ncum:.2f}")
for cat in CATS:
    v = cat_totals[cat]
    print(f"  {cat:<10} {v:6.2f} 元/间夜  占变动 {v/total_v:5.1%}  占均价 {v/adr:4.1%}  全年 {v*n26:8.0f} 元")
print(f"合计: {total_v:.2f} 元/间夜, 占均价 {total_v/adr:.1%}, 边际贡献 {adr-total_v:.2f} 元, 全年变动成本 {total_v*n26:,.0f} 元")
