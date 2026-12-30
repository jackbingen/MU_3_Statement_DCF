"""Micron (MU) 3-statement model + DCF.

Builds MU_3_Statement_DCF.xlsx with live Excel formulas, and recomputes the DCF
independently in Python as a cross-check. Requires: openpyxl.
Run: python mu_model.py
"""
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "MU_3_Statement_DCF.xlsx"
HY, FY = ["FY2024A", "FY2025A", "FY2026A"], [f"FY{y}E" for y in range(2027, 2034)]
HC, FC = list("BCD"), list("EFGHIJK")
ALL = HC + FC
SC = ["Bull", "Base", "Bear"]

# ---------------- Reported financials ($mm). Order: FY24, FY25, FY26 ----------------
H = dict(
    rev=[25111, 37378, 133188], cogs=[19498, 22505, 25684], rd=[3430, 3798, 5650],
    sga=[1129, 1205, 1947], oth=[-250, 100, 567], ii=[529, 496, 1084], ie=[562, 477, 106],
    nonop=[-31, -135, -647], tax=[451, 1124, 14761], eqinc=[-11, 9, 59], shares=[1118, 1125, 1143],
    cash=[7041, 9642, 38364], inv_sec=[2111, 2294, 35089], ar=[6615, 9265, 36197],
    inv=[8875, 8355, 10372], oca=[776, 914, 1067], ppe=[39749, 46590, 63310],
    gw=[1150, 1150, 1150], onca=[3099, 4588, 10339],
    ap=[7299, 9649, 22605], cdebt=[431, 560, 491], ocl=[1518, 1245, 4386],
    ltdebt=[12966, 14017, 4688], ugi=[550, 1018, 786], ccl=[0, 142, 12895], oncl=[1521, 2002, 11659],
    stock=[12240, 13466, 15102], re=[40877, 48583, 131851], tsy=[-7852, -7852, -8502], aoci=[-134, -32, -73],
    cf_ni=[778, 8539, 84969], cf_da=[7780, 8352, 9503], cf_sbc=[833, 972, 1333],
    cf_ar=[-3581, -1776, -25206], cf_inv=[-488, 520, -2017], cf_ap=[1915, 862, 8707],
    cf_ocl=[989, -272, 3141], cf_oncl=[0, 381, 9633], cf_oth=[281, -53, -388],
    cx=[-8386, -15857, -30712], gov=[315, 2005, 3316], sec=[-205, -192, -32883], inv_oth=[-33, -43, -1362],
    dep=[0, 0, 12747], debt=[-898, -189, -10043], bb=[-300, -340, -1777], div=[-513, -522, -610],
    fin_oth=[-131, 201, 313], fx=[40, 6, 81], beg_cash=[8656, 7052, 9646],
)

# ---------------- Forecast assumptions, FY27-FY33 ----------------
A = {  # key: (label, format, {scenario: values})
 "rev": ("Revenue ($mm)", "n", {"Bull": [282000,360000,370000,345000,375000,405000,435000],
          "Base": [272000,300000,255000,215000,230000,250000,265000],
          "Bear": [255000,220000,140000,112000,125000,135000,145000]}),
 "gm": ("Gross margin", "p", {"Bull": [.87,.85,.78,.70,.68,.67,.66], "Base": [.86,.81,.68,.53,.52,.53,.53],
         "Bear": [.84,.70,.42,.32,.36,.38,.38]}),
 "opex": ("Operating expenses ($mm)", "n", {"Bull": [11000,14000,16000,17000,18000,19500,21000],
           "Base": [10500,12500,13000,13000,14000,15000,16000], "Bear": [10000,11000,9500,9000,9000,9500,10000]}),
 "capex": ("Net capex, % revenue", "p", {"Bull": [.18,.20,.23,.27,.27,.27,.27],
            "Base": [.18,.22,.29,.32,.30,.29,.28], "Bear": [.19,.28,.36,.31,.29,.28,.28]}),
 "dep": ("Customer deposits, net ($mm)", "n", {"Bull": [32000,10000,0,-5000,-5000,-8000,-8000],
          "Base": [28000,4000,-6000,-10000,-8000,-4000,-4000], "Bear": [18000,-3000,-7000,-8000,-6000,-2000,-1000]}),
}
C = {  # common to all scenarios
 "tax": ("Tax rate", "p", [.155]*7), "rd_mix": ("R&D share of opex", "p", [.75]*7),
 "yld": ("Yield on opening cash + investments", "p", [.04]*7),
 "da": ("D&A, % opening PP&E", "p", [.19]*7),
 "dso": ("Receivable days", "d", [65]*7), "dio": ("Inventory days (on COGS)", "d", [125]*7),
 "apr": ("Payables + accruals, % revenue", "p", [.10]*7),
 "ocar": ("Other current assets, % revenue", "p", [.015]*7),
 "oclr": ("Other current liabilities, % revenue", "p", [.022]*7),
 "sbc": ("Stock-based compensation ($mm)", "n", [1900,2200,2400,2500,2700,2900,3100]),
 "doncl": ("Change in other noncurrent liabilities ($mm)", "n", [4958,0,0,0,0,0,0]),
 "gain": ("Non-cash investment gain ($mm)", "n", [1537,0,0,0,0,0,0]),
 "repay": ("Debt repayment ($mm)", "n", [457,0,0,0,0,0,0]),
 "bbpct": ("Buybacks, % of CFO less capex (FY28+)", "p", [0,.6,.6,.6,.6,.6,.6]),
 "dps": ("Dividend per share ($)", "c", [.60,.69,.79,.91,1.05,1.21,1.39]),
}
T = {  # terminal / single values per scenario
 "tgm": ("Terminal (mid-cycle) gross margin", "p", [.65,.52,.38]),
 "topex": ("Terminal opex, % revenue", "p", [.05,.06,.07]),
 "g": ("Terminal growth", "p", [.035,.03,.025]),
 "ronic": ("Return on new invested capital", "p", [.25,.20,.15]),
 "bb27": ("FY27 buybacks ($mm)", "n", [50000,45000,35000]),
}
M = [  # market and bridge inputs: key, label, value, format, source
 ("price","Share price, 30 Dec 2026 close ($)",699.06,"c","Yahoo Finance historical prices"),
 ("shares","Diluted shares (mm)",1120,"n","FQ2-27 GAAP guidance, ~1.12bn"),
 ("rf","Risk-free rate (10Y UST)",.0509,"p","Trading Economics / Investing.com, 30 Dec 2026"),
 ("erp","Equity risk premium",.045,"p","Analyst assumption"),
 ("beta","Beta (normalized)",1.60,"x","Assumption; observed ~2.46 (stockanalysis.com), see Sensitivity"),
 ("kd","Pre-tax cost of debt",.060,"p","Analyst assumption"),
 ("cashsec","Cash + marketable investments, 3 Dec 2026",119133,"n","FQ1-27 balance sheet"),
 ("debtm","Total debt, 3 Dec 2026",4744,"n","FQ1-27 balance sheet"),
 ("deps","Customer deposits (debt-like), 3 Dec 2026",26551,"n","FQ1-27 noncurrent customer contract liabilities"),
 ("bbq","Buybacks since 3 Dec 2026",19000,"n","FQ1-27 deck: ~$19bn quarter to date"),
 ("q1cfo","FQ1-27 operating cash flow",48248,"n","FQ1-27 cash flow statement"),
 ("q1cx","FQ1-27 net capex",11733,"n","FQ1-27 release"),
 ("q1int","FQ1-27 interest income",1064,"n","FQ1-27 income statement"),
 ("q1sbc","FQ1-27 stock-based compensation",461,"n","FQ1-27 cash flow statement"),
]
TIMES = [0.375] + [1.25 + i for i in range(6)]  # years from 3 Dec 2026, mid-period
TV_T = TIMES[-1]

# ---------------- Independent Python DCF (cross-check) ----------------
def python_dcf(s):
    m = {k: v for k, _, v, _, _ in M}
    i = SC.index(s)
    t = {k: v[2][i] for k, v in T.items()}
    ke = m["rf"] + m["beta"] * m["erp"]
    e, d = m["price"] * m["shares"], m["debtm"]
    w = ke * e / (e + d) + m["kd"] * (1 - C["tax"][2][0]) * d / (e + d)
    ppe, ar, inv, oca, ap, ocl = [H[k][2] for k in ("ppe","ar","inv","oca","ap","ocl")]
    flows = []
    for y in range(7):
        rev, gm = A["rev"][2][s][y], A["gm"][2][s][y]
        cogs = rev * (1 - gm)
        ebit = rev - cogs - A["opex"][2][s][y]
        da, cx = ppe * C["da"][2][y], rev * A["capex"][2][s][y]
        n = [rev*C["dso"][2][y]/365, cogs*C["dio"][2][y]/365, rev*C["ocar"][2][y],
             rev*C["apr"][2][y], rev*C["oclr"][2][y]]
        dnwc = (n[0]-ar) + (n[1]-inv) + (n[2]-oca) - (n[3]-ap) - (n[4]-ocl) - C["doncl"][2][y]
        flows.append(ebit*(1-C["tax"][2][y]) + da - cx - dnwc)
        ar, inv, oca, ap, ocl = n
        ppe += cx - da
    flows[0] -= m["q1cfo"] - m["q1cx"] - m["q1int"]*(1-C["tax"][2][0]) - m["q1sbc"]
    pv = sum(f / (1+w)**tt for f, tt in zip(flows, TIMES))
    nopat = A["rev"][2][s][-1]*(1+t["g"])*(t["tgm"]-t["topex"])*(1-C["tax"][2][-1])
    pvtv = nopat*(1-t["g"]/t["ronic"])/(w-t["g"]) / (1+w)**TV_T
    eq = pv + pvtv + m["cashsec"] - m["debtm"] - m["deps"] - m["bbq"]
    return dict(price=eq/m["shares"], wacc=w, pv=pv, pvtv=pvtv, ev=pv+pvtv, equity=eq)

# ---------------- Workbook ----------------
FMT = {"n": '#,##0;(#,##0);"-"', "p": '0.0%;(0.0%);"-"', "d": '0', "c": '$#,##0.00', "x": '0.00x'}
BLUE, BLACK, GREEN = Font("Arial",10,color="0000FF"), Font("Arial",10), Font("Arial",10,color="008000")
BOLD = Font("Arial",10,bold=True)
HDR_F, HDR = Font("Arial",10,bold=True,color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
SEC = PatternFill("solid", fgColor="D9E1F2")
YEL = PatternFill("solid", fgColor="FFFF00")
TOP = Border(top=Side(style="thin"))

def put(ws, ref, v, fmt=None, font=None, fill=None):
    c = ws[ref]
    c.value = v
    if font is None:
        if isinstance(v, str) and v.startswith("="):
            font = GREEN if "!" in v else BLACK
        else:
            font = BLUE if isinstance(v, (int, float)) else BLACK
    c.font = font
    if fmt: c.number_format = FMT[fmt]
    if fill: c.fill = fill
    return c

def header(ws, row, title, cols=None, labels=None):
    for col in "ABCDEFGHIJK":
        ws[f"{col}{row}"].fill = HDR
        ws[f"{col}{row}"].font = HDR_F
    ws[f"A{row}"] = title
    for col, l in zip(cols or [], labels or []):
        ws[f"{col}{row}"] = l
        ws[f"{col}{row}"].alignment = Alignment(horizontal="right")

def setup(ws, a=48, w=13):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = a
    for col in "BCDEFGHIJKL": ws.column_dimensions[col].width = w

wb = Workbook()
S = wb.active; S.title = "Summary"
AS, IS, BS, CF, D, SN, N = [wb.create_sheet(n) for n in
    ("Assumptions","Income Statement","Balance Sheet","Cash Flow","DCF","Sensitivity","Notes and Sources")]
for ws in wb: setup(ws)

# ----- Assumptions -----
AS["A1"] = "Assumptions"; AS["A1"].font = Font("Arial",14,bold=True)
put(AS,"A2","Blue = input. Yellow = key lever. Change the scenario in B3.")
put(AS,"A3","Scenario (1 Bull, 2 Base, 3 Bear)", font=BOLD)
put(AS,"B3",2, fill=YEL)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", showErrorMessage=True)
AS.add_data_validation(dv); dv.add("B3")
r, a = 5, {}
for key,(label,fmt,vals) in A.items():
    header(AS, r, label, FC, FY); r += 1
    for s in SC:
        put(AS,f"A{r}",s)
        for c,v in zip(FC, vals[s]): put(AS,f"{c}{r}",v,fmt)
        r += 1
    put(AS,f"A{r}","Live", font=BOLD)
    for c in FC: put(AS,f"{c}{r}",f"=CHOOSE($B$3,{c}{r-3},{c}{r-2},{c}{r-1})",fmt, fill=SEC)
    a[key] = r; r += 2
header(AS, r, "Operating and financing drivers", FC, FY); r += 1
for key,(label,fmt,vals) in C.items():
    put(AS,f"A{r}",label)
    for c,v in zip(FC, vals): put(AS,f"{c}{r}",v,fmt)
    a[key] = r; r += 1
r += 1; header(AS, r, "Terminal and scenario values", list("BCDE"), SC+["Live"]); r += 1
for key,(label,fmt,vals) in T.items():
    put(AS,f"A{r}",label)
    for c,v in zip("BCD", vals): put(AS,f"{c}{r}",v,fmt, fill=YEL)
    put(AS,f"E{r}",f"=CHOOSE($B$3,B{r},C{r},D{r})",fmt, fill=SEC)
    a[key] = f"Assumptions!$E${r}"; r += 1
r += 1; header(AS, r, "Market data and valuation bridge", list("BC"), ["Value","Source"]); r += 1
m = {}
for key,label,v,fmt,src in M:
    put(AS,f"A{r}",label); put(AS,f"B{r}",v,fmt, fill=YEL if key in ("price","beta","erp") else None)
    put(AS,f"C{r}",src); m[key] = f"Assumptions!$B${r}"; r += 1
AS.freeze_panes = "B5"

def x(key, c): return f"Assumptions!{c}{a[key]}"

# ----- Statement helpers -----
def build(ws, title, spec):
    """spec rows: (key, label, hist, forecast, style). hist/forecast: list, callable(col, prev) or None."""
    rows, r = {}, 3
    for key,label,*_ in spec:
        rows[key] = r; r += 1
    ws["A1"] = f"Micron Technology: {title} ($mm, fiscal years ending about 1 Sep)"
    ws["A1"].font = Font("Arial",14,bold=True)
    header(ws, 2, "", ALL, HY+FY)
    return rows

def fill(ws, rows, spec):
    for key,label,hist,fc,style in spec:
        r = rows[key]
        if style == "sec": header(ws, r, label); continue
        fmt = style if style in FMT else "n"
        put(ws,f"A{r}",label, font=BOLD if style == "tot" else BLACK)
        for i,c in enumerate(ALL):
            src = hist if i < 3 else fc
            if src is None: continue
            prev = ALL[i-1] if i else None
            v = src[i] if isinstance(src, list) else src(c, prev)
            if v is None: continue
            cell = put(ws,f"{c}{r}",v,fmt)
            if style == "tot": cell.border = TOP; cell.font = Font("Arial",10,bold=True,color=cell.font.color)
    ws.freeze_panes = "B3"

def keys(*ks): return [(k,"",None,None,None) for k in ks]
i_ = build(IS,"Income Statement", keys("rev","growth","cogs","gp","gm","rd","sga","oth","ebit","em","ii","ie","nonop","pbt","tax","etr","eqinc","ni","shares","eps","da","ebitda"))
b = build(BS,"Balance Sheet", keys("s1","cash","inv_sec","ar","inv","oca","ppe","gw","onca","ta","s2","ap","cdebt","ocl","ltdebt","ugi","ccl","oncl","tl","s3","stock","re","tsy","aoci","te","tle","chk"))
f = build(CF,"Cash Flow Statement", keys("s1","ni","da","sbc","gain","ar","inv","oca","ap","ocl","oncl","oth","cfo","s2","cx","gov","sec","inv_oth","cfi","s3","dep","debt","bb","div","fin_oth","cff","fx","net","beg","end","fcf","chk"))

def I(k,c): return f"'Income Statement'!{c}{i_[k]}"
def B(k,c): return f"'Balance Sheet'!{c}{b[k]}"
def K(k,c): return f"'Cash Flow'!{c}{f[k]}"
def row(k, c): return f"{c}{k}"

ni_ = lambda k: (lambda c,p: f"={c}{i_[k[0]]}-{c}{i_[k[1]]}")
is_spec = [
 ("rev","Revenue",H["rev"],lambda c,p:f"={x('rev',c)}","tot"),
 ("growth","  Growth",lambda c,p:f"={c}{i_['rev']}/{p}{i_['rev']}-1" if p else None,lambda c,p:f"={c}{i_['rev']}/{p}{i_['rev']}-1","p"),
 ("cogs","Cost of goods sold",H["cogs"],lambda c,p:f"={c}{i_['rev']}*(1-{x('gm',c)})","n"),
 ("gp","Gross profit",ni_(("rev","cogs")),ni_(("rev","cogs")),"tot"),
 ("gm","  Gross margin",lambda c,p:f"={c}{i_['gp']}/{c}{i_['rev']}",lambda c,p:f"={c}{i_['gp']}/{c}{i_['rev']}","p"),
 ("rd","Research and development",H["rd"],lambda c,p:f"={x('opex',c)}*{x('rd_mix',c)}","n"),
 ("sga","SG&A",H["sga"],lambda c,p:f"={x('opex',c)}*(1-{x('rd_mix',c)})","n"),
 ("oth","Other operating (income) expense",H["oth"],[0]*10,"n"),
 ("ebit","Operating income (EBIT)",lambda c,p:f"={c}{i_['gp']}-SUM({c}{i_['rd']}:{c}{i_['oth']})",lambda c,p:f"={c}{i_['gp']}-SUM({c}{i_['rd']}:{c}{i_['oth']})","tot"),
 ("em","  Operating margin",lambda c,p:f"={c}{i_['ebit']}/{c}{i_['rev']}",lambda c,p:f"={c}{i_['ebit']}/{c}{i_['rev']}","p"),
 ("ii","Interest income",H["ii"],lambda c,p:f"=({B('cash',p)}+{B('inv_sec',p)})*{x('yld',c)}","n"),
 ("ie","Interest expense",H["ie"],[0]*10,"n"),
 ("nonop","Other non-operating income",H["nonop"],lambda c,p:f"={x('gain',c)}","n"),
 ("pbt","Pre-tax income",lambda c,p:f"={c}{i_['ebit']}+{c}{i_['ii']}-{c}{i_['ie']}+{c}{i_['nonop']}",lambda c,p:f"={c}{i_['ebit']}+{c}{i_['ii']}-{c}{i_['ie']}+{c}{i_['nonop']}","tot"),
 ("tax","Income tax",H["tax"],lambda c,p:f"=MAX(0,{c}{i_['pbt']}*{x('tax',c)})","n"),
 ("etr","  Effective tax rate",lambda c,p:f"={c}{i_['tax']}/{c}{i_['pbt']}",lambda c,p:f"={c}{i_['tax']}/{c}{i_['pbt']}","p"),
 ("eqinc","Equity-method income",H["eqinc"],[0]*10,"n"),
 ("ni","Net income",lambda c,p:f"={c}{i_['pbt']}-{c}{i_['tax']}+{c}{i_['eqinc']}",lambda c,p:f"={c}{i_['pbt']}-{c}{i_['tax']}+{c}{i_['eqinc']}","tot"),
 ("shares","Diluted shares (mm)",H["shares"],lambda c,p:"=1130" if c=="E" else f"={p}{i_['shares']}+{K('bb',c)}/{m['price']}","n"),
 ("eps","Diluted EPS ($)",lambda c,p:f"={c}{i_['ni']}/{c}{i_['shares']}",lambda c,p:f"={c}{i_['ni']}/{c}{i_['shares']}","c"),
 ("da","Memo: D&A",H["cf_da"],lambda c,p:f"={B('ppe',p)}*{x('da',c)}","n"),
 ("ebitda","Memo: EBITDA",lambda c,p:f"={c}{i_['ebit']}+{c}{i_['da']}",lambda c,p:f"={c}{i_['ebit']}+{c}{i_['da']}","n"),
]
same = lambda fn: (fn, fn)
def tot(ws_rows, first, last): return lambda c,p: f"=SUM({c}{ws_rows[first]}:{c}{ws_rows[last]})"
prior = lambda k: (lambda c,p: f"={p}{b[k]}")
bs_spec = [
 ("s1","Assets",None,None,"sec"),
 ("cash","Cash and equivalents",H["cash"],lambda c,p:f"={K('end',c)}","n"),
 ("inv_sec","Marketable investments (ST + LT)",H["inv_sec"],prior("inv_sec"),"n"),
 ("ar","Receivables",H["ar"],lambda c,p:f"={I('rev',c)}*{x('dso',c)}/365","n"),
 ("inv","Inventories",H["inv"],lambda c,p:f"={I('cogs',c)}*{x('dio',c)}/365","n"),
 ("oca","Other current assets",H["oca"],lambda c,p:f"={I('rev',c)}*{x('ocar',c)}","n"),
 ("ppe","Property, plant and equipment",H["ppe"],lambda c,p:f"={p}{b['ppe']}-{K('cx',c)}-{I('da',c)}","n"),
 ("gw","Goodwill",H["gw"],prior("gw"),"n"),
 ("onca","Other noncurrent assets",H["onca"],lambda c,p:f"={p}{b['onca']}+{x('gain',c)}","n"),
 ("ta","Total assets",tot(b,"cash","onca"),tot(b,"cash","onca"),"tot"),
 ("s2","Liabilities",None,None,"sec"),
 ("ap","Accounts payable and accruals",H["ap"],lambda c,p:f"={I('rev',c)}*{x('apr',c)}","n"),
 ("cdebt","Current debt",H["cdebt"],prior("cdebt"),"n"),
 ("ocl","Other current liabilities",H["ocl"],lambda c,p:f"={I('rev',c)}*{x('oclr',c)}","n"),
 ("ltdebt","Long-term debt",H["ltdebt"],lambda c,p:f"={p}{b['ltdebt']}+{K('debt',c)}","n"),
 ("ugi","Unearned government incentives",H["ugi"],prior("ugi"),"n"),
 ("ccl","Noncurrent customer contract liabilities",H["ccl"],lambda c,p:f"={p}{b['ccl']}+{K('dep',c)}","n"),
 ("oncl","Other noncurrent liabilities",H["oncl"],lambda c,p:f"={p}{b['oncl']}+{x('doncl',c)}","n"),
 ("tl","Total liabilities",tot(b,"ap","oncl"),tot(b,"ap","oncl"),"tot"),
 ("s3","Equity",None,None,"sec"),
 ("stock","Common stock + additional capital",H["stock"],lambda c,p:f"={p}{b['stock']}+{K('sbc',c)}","n"),
 ("re","Retained earnings",H["re"],lambda c,p:f"={p}{b['re']}+{I('ni',c)}+{K('div',c)}","n"),
 ("tsy","Treasury stock",H["tsy"],lambda c,p:f"={p}{b['tsy']}+{K('bb',c)}","n"),
 ("aoci","Accumulated OCI",H["aoci"],prior("aoci"),"n"),
 ("te","Total equity",tot(b,"stock","aoci"),tot(b,"stock","aoci"),"tot"),
 ("tle","Total liabilities and equity",lambda c,p:f"={c}{b['tl']}+{c}{b['te']}",lambda c,p:f"={c}{b['tl']}+{c}{b['te']}","tot"),
 ("chk","Balance check (should be -)",lambda c,p:f"=ROUND({c}{b['ta']}-{c}{b['tle']},2)",lambda c,p:f"=ROUND({c}{b['ta']}-{c}{b['tle']},2)","n"),
]
delta = lambda k, sign: (lambda c,p: f"={'-(' if sign<0 else '('}{B(k,c)}-{B(k,p)})")
cf_spec = [
 ("s1","Operating activities",None,None,"sec"),
 ("ni","Net income",H["cf_ni"],lambda c,p:f"={I('ni',c)}","n"),
 ("da","Depreciation and amortization",H["cf_da"],lambda c,p:f"={I('da',c)}","n"),
 ("sbc","Stock-based compensation",H["cf_sbc"],lambda c,p:f"={x('sbc',c)}","n"),
 ("gain","Non-cash investment (gain)",[0]*3,lambda c,p:f"=-{x('gain',c)}","n"),
 ("ar","Receivables",H["cf_ar"],delta("ar",-1),"n"),
 ("inv","Inventories",H["cf_inv"],delta("inv",-1),"n"),
 ("oca","Other current assets",None,delta("oca",-1),"n"),
 ("ap","Accounts payable and accruals",H["cf_ap"],delta("ap",1),"n"),
 ("ocl","Other current liabilities",H["cf_ocl"],delta("ocl",1),"n"),
 ("oncl","Other noncurrent liabilities",H["cf_oncl"],lambda c,p:f"={x('doncl',c)}","n"),
 ("oth","Other",H["cf_oth"],[0]*10,"n"),
 ("cfo","Cash flow from operations",tot(f,"ni","oth"),tot(f,"ni","oth"),"tot"),
 ("s2","Investing activities",None,None,"sec"),
 ("cx","Capital expenditures (forecast: net of incentives)",H["cx"],lambda c,p:f"=-{I('rev',c)}*{x('capex',c)}","n"),
 ("gov","Government incentive proceeds",H["gov"],[0]*10,"n"),
 ("sec","Securities, net",H["sec"],[0]*10,"n"),
 ("inv_oth","Other investing",H["inv_oth"],[0]*10,"n"),
 ("cfi","Cash flow from investing",tot(f,"cx","inv_oth"),tot(f,"cx","inv_oth"),"tot"),
 ("s3","Financing activities",None,None,"sec"),
 ("dep","Customer contract deposits, net",H["dep"],lambda c,p:f"={x('dep',c)}","n"),
 ("debt","Debt issued (repaid)",H["debt"],lambda c,p:f"=-{x('repay',c)}","n"),
 ("bb","Share repurchases incl. withholding",H["bb"],lambda c,p:f"=-{a['bb27']}" if c=="E" else f"=-MAX(0,{c}{f['cfo']}+{c}{f['cx']})*{x('bbpct',c)}","n"),
 ("div","Dividends",H["div"],lambda c,p:f"=-{x('dps',c)}*{I('shares',c)}","n"),
 ("fin_oth","Other financing",H["fin_oth"],[0]*10,"n"),
 ("cff","Cash flow from financing",tot(f,"dep","fin_oth"),tot(f,"dep","fin_oth"),"tot"),
 ("fx","FX effect",H["fx"],[0]*10,"n"),
 ("net","Net change in cash",lambda c,p:f"={c}{f['cfo']}+{c}{f['cfi']}+{c}{f['cff']}+{c}{f['fx']}",lambda c,p:f"={c}{f['cfo']}+{c}{f['cfi']}+{c}{f['cff']}+{c}{f['fx']}","tot"),
 ("beg","Opening cash (historicals include restricted cash)",H["beg_cash"],lambda c,p:f"={B('cash',p)}","n"),
 ("end","Closing cash",lambda c,p:f"={c}{f['beg']}+{c}{f['net']}",lambda c,p:f"={c}{f['beg']}+{c}{f['net']}","tot"),
 ("fcf","Memo: CFO less net capex",lambda c,p:f"={c}{f['cfo']}+{c}{f['cx']}+{c}{f['gov']}",lambda c,p:f"={c}{f['cfo']}+{c}{f['cx']}","n"),
 ("chk","Cash check vs reported / balance sheet (should be -)",
   lambda c,p:f"={c}{f['end']}-{[7052,9646,38391]['BCD'.index(c)]}",lambda c,p:f"={c}{f['end']}-{B('cash',c)}","n"),
]
fill(IS,i_,is_spec); fill(BS,b,bs_spec); fill(CF,f,cf_spec)

# ----- DCF -----
D["A1"] = "Discounted Cash Flow (unlevered, $mm)"; D["A1"].font = Font("Arial",14,bold=True)
header(D,3,"Cost of capital")
def line(r,label,formula,fmt,bold=False):
    put(D,f"A{r}",label, font=BOLD if bold else BLACK); put(D,f"B{r}",formula,fmt)
line(4,"Cost of equity (CAPM)",f"={m['rf']}+{m['beta']}*{m['erp']}","p")
line(5,"After-tax cost of debt",f"={m['kd']}*(1-Assumptions!E{a['tax']})","p")
line(6,"Equity weight (market value)",f"={m['price']}*{m['shares']}/({m['price']}*{m['shares']}+{m['debtm']})","p")
line(7,"WACC","=B4*B6+B5*(1-B6)","p",True)
header(D,9,"Free cash flow",FC,FY)
rows = [(10,"Revenue",lambda c:f"={I('rev',c)}","n"),(11,"EBIT",lambda c:f"={I('ebit',c)}","n"),
 (12,"Less: tax on EBIT",lambda c:f"=-MAX(0,{c}11*{x('tax',c)})","n"),(13,"Plus: D&A",lambda c:f"={I('da',c)}","n"),
 (14,"Less: net capex",lambda c:f"={K('cx',c)}","n"),
 (15,"Less: working capital and other operating items",lambda c:f"=SUM('Cash Flow'!{c}{f['ar']}:{c}{f['oncl']})","n"),
 (16,"Unlevered FCF, full year (SBC treated as a cost)",lambda c:f"=SUM({c}11:{c}15)","n"),
 (17,"Less: FQ1-27 already in opening balance sheet",lambda c:f"=-({m['q1cfo']}-{m['q1cx']}-{m['q1int']}*(1-{x('tax',c)})-{m['q1sbc']})" if c=="E" else "=0","n"),
 (18,"FCF to discount",lambda c:f"={c}16+{c}17","n")]
for r,label,fn,fmt in rows:
    put(D,f"A{r}",label, font=BOLD if r in (16,18) else BLACK)
    for c in FC: put(D,f"{c}{r}",fn(c),fmt)
put(D,"A19","Discount period (years from 3 Dec 2026)")
for c,t in zip(FC,TIMES): put(D,f"{c}19",t); D[f"{c}19"].number_format = "0.000"
put(D,"A20","Present value")
for c in FC: put(D,f"{c}20",f"={c}18/(1+$B$7)^{c}19","n")
header(D,22,"Terminal value (value-driver formula on mid-cycle margin)")
line(23,"Terminal revenue (FY2033 x (1+g))",f"=K10*(1+{a['g']})","n")
line(24,"Normalized EBIT margin",f"={a['tgm']}-{a['topex']}","p")
line(25,"NOPAT",f"=B23*B24*(1-Assumptions!K{a['tax']})","n")
line(26,"Reinvestment rate (g / RONIC)",f"={a['g']}/{a['ronic']}","p")
line(27,"Terminal value",f"=B25*(1-B26)/(B7-{a['g']})","n")
line(28,"PV of terminal value","=B27/(1+B7)^K19","n")
header(D,30,"Equity bridge")
line(31,"PV of forecast FCF","=SUM(E20:K20)","n")
line(32,"PV of terminal value","=B28","n")
line(33,"Enterprise value","=B31+B32","n",True)
line(34,"Plus: cash and marketable investments",f"={m['cashsec']}","n")
line(35,"Less: debt",f"=-{m['debtm']}","n")
line(36,"Less: customer deposits",f"=-{m['deps']}","n")
line(37,"Less: buybacks after 3 Dec",f"=-{m['bbq']}","n")
line(38,"Equity value","=SUM(B33:B37)","n",True)
line(39,"Diluted shares (mm)",f"={m['shares']}","n")
line(40,"Implied value per share ($)","=B38/B39","c",True)
line(41,"Current share price ($)",f"={m['price']}","c")
line(42,"Upside (downside)","=B40/B41-1","p",True)
line(43,"Terminal value as % of enterprise value","=B32/B33","p")
header(D,45,"Reverse DCF: what the current price requires")
line(46,"Implied mid-cycle gross margin",f"=(B41*B39-SUM(B34:B37)-B31)*(1+B7)^K19*(B7-{a['g']})/(B23*(1-Assumptions!K{a['tax']})*(1-B26))+{a['topex']}","p",True)

# ----- Sensitivity -----
SN["A1"] = "Sensitivity: value per share ($), live scenario"; SN["A1"].font = Font("Arial",14,bold=True)
def price(w, g, gm):
    return (f"=(SUMPRODUCT(DCF!$E$18:$K$18,1/(1+{w})^DCF!$E$19:$K$19)"
            f"+DCF!$K$10*(1+{g})*({gm}-{a['topex']})*(1-Assumptions!$K${a['tax']})*(1-{g}/{a['ronic']})/({w}-{g})/(1+{w})^DCF!$K$19"
            f"+SUM(DCF!$B$34:$B$37))/DCF!$B$39")
def grid(top, title, cvals, cfmt, mode):
    header(SN, top, title)
    for j,v in enumerate(cvals): put(SN,f"{'BCDEF'[j]}{top+1}",v,cfmt, fill=SEC)
    for k,dw in enumerate([-.02,-.01,0,.01,.02]):
        rr = top+2+k
        put(SN,f"A{rr}",f"=DCF!$B$7+({dw})","p", fill=SEC)
        for j in range(5):
            col = "BCDEF"[j]
            g = f"{col}${top+1}" if mode == "g" else a["g"]
            gm = f"{col}${top+1}" if mode == "gm" else a["tgm"]
            put(SN,f"{col}{rr}",price(f"$A{rr}",g,gm),"c")
grid(3,"WACC (down) x terminal growth (across)",[.02,.025,.03,.035,.04],"p","g")
grid(11,"WACC (down) x mid-cycle gross margin (across)",[.35,.45,.52,.60,.70],"p","gm")
header(SN,19,"Beta (across)")
for col,bt in zip("BCDEF",[1.2,1.4,1.6,2.0,2.46]):
    put(SN,f"{col}20",bt,"x", fill=SEC)
    w = f"(({m['rf']}+{col}20*{m['erp']})*DCF!$B$6+DCF!$B$5*(1-DCF!$B$6))"
    put(SN,f"{col}21",price(w,a["g"],a["tgm"]),"c")
put(SN,"A21","Value per share ($)")

# ----- Summary -----
S["A1"] = "Micron Technology (MU): 3-Statement Model and DCF"; S["A1"].font = Font("Arial",16,bold=True)
put(S,"A2","Prices and filings as of 30 December 2026. $mm except per share. Not investment advice.")
header(S,4,"Live scenario")
put(S,"A5","Scenario"); put(S,"B5",'=CHOOSE(Assumptions!B3,"Bull","Base","Bear")')
for r,(label,ref,fmt) in enumerate([("Implied value per share","=DCF!B40","c"),("Share price","=DCF!B41","c"),
    ("Upside (downside)","=DCF!B42","p"),("WACC","=DCF!B7","p"),("Enterprise value","=DCF!B33","n"),
    ("Terminal value % of EV","=DCF!B43","p"),("Market-implied mid-cycle gross margin","=DCF!B46","p")],6):
    put(S,f"A{r}",label); put(S,f"B{r}",ref,fmt)
res = {s: python_dcf(s) for s in SC}
header(S,14,"Scenario comparison (snapshot from Python)",list("BCD"),SC)
put(S,"A15","Value per share ($)"); put(S,"A16","Upside (downside)"); put(S,"A17","Probability weight")
for col,s,wt in zip("BCD",SC,[.25,.50,.25]):
    put(S,f"{col}15",round(res[s]["price"],2),"c")
    put(S,f"{col}16",f"={col}15/{m['price']}-1","p")
    put(S,f"{col}17",wt,"p", fill=YEL)
put(S,"A18","Probability-weighted value ($)", font=BOLD); put(S,"B18","=SUMPRODUCT(B15:D15,B17:D17)","c")
put(S,"A19","Row 15 is fixed: rerun mu_model.py after changing inputs. Everything else recalculates in Excel.")
header(S,21,"Forecast highlights",FC,FY)
for r,(label,fn,fmt) in enumerate([("Revenue",lambda c:f"={I('rev',c)}","n"),("Gross margin",lambda c:f"={I('gm',c)}","p"),
    ("Net income",lambda c:f"={I('ni',c)}","n"),("Diluted EPS ($)",lambda c:f"={I('eps',c)}","c"),
    ("Unlevered FCF",lambda c:f"=DCF!{c}16","n"),("Closing cash",lambda c:f"={B('cash',c)}","n")],22):
    put(S,f"A{r}",label)
    for c in FC: put(S,f"{c}{r}",fn(c),fmt)
ch = BarChart(); ch.title = "Revenue and unlevered FCF ($mm)"; ch.width, ch.height = 24, 8
for r in (22,26):
    ch.add_data(Reference(S,min_col=5,max_col=11,min_row=r), from_rows=True)
from openpyxl.chart.series import SeriesLabel
for s_, name in zip(ch.series, ["Revenue","Unlevered FCF"]): s_.tx = SeriesLabel(v=name)
ch.set_categories(Reference(S,min_col=5,max_col=11,min_row=21))
ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.number_format = '#,##0'
S.add_chart(ch,"A29")

# ----- Notes -----
N.column_dimensions["A"].width = 130
notes = [
 "METHOD",
 "Historicals: FY2024-FY2026 reported GAAP statements, with some lines combined.",
 "Forecast: FY2027-FY2033, long enough to include a memory down-cycle and recovery. Scenario figures are the model author's judgment, not company guidance or consensus.",
 "FY2027 reference points: Q1 actual revenue $63.6bn; Q2 guide $68.0bn +/- $1.5bn, ~87% gross margin, ~15.5% tax rate; net capex in Q2 similar to Q1.",
 "Terminal value uses a normalized mid-cycle margin rather than the current peak margin, with reinvestment = g / RONIC.",
 "Valuation bridge is dated 3 Dec 2026 and compared with the 30 Dec price; the 27-day difference is ignored.",
 "SIMPLIFICATIONS",
 "Marketable investments held flat; surplus cash accumulates in cash. Opening forecast balance sheet is 3 Sep 2026.",
 "Interest income uses opening balances (avoids circular references). Interest expense assumed nil.",
 "FY2027 shares set at 1,130mm; later years fall with buybacks at today's price (likely optimistic if the price rises).",
 "Only noncurrent customer deposits are modeled and deducted. Equity investments are not added to the bridge.",
 "SOURCES",
 "FY2024: https://www.sec.gov/Archives/edgar/data/723125/000072312524000023/a2024q4ex991-pressrelease.htm",
 "FY2025-FY2026: https://www.sec.gov/Archives/edgar/data/723125/000072312526000018/a2026q4ex991-pressrelease.htm",
 "FQ1-27: https://www.sec.gov/Archives/edgar/data/0000723125/000072312526000042/a2027q1ex991-pressrelease.htm",
 "FQ1-27 earnings deck: https://s25.q4cdn.com/621799436/files/doc_financials/2027/q1/Q1-27-Earnings-Deck.pdf",
 "Share price: https://finance.yahoo.com/quote/MU/history/",
 "10-year Treasury: https://tradingeconomics.com/united-states/government-bond-yield",
 "Observed beta: https://stockanalysis.com/stocks/mu/",
]
for r,t in enumerate(notes,1):
    put(N,f"A{r}",t, font=BOLD if t.isupper() else BLACK); N[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")

for ws in wb:
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)

for s in SC:
    v = res[s]
    print(f"{s}: ${v['price']:,.0f}/share | WACC {v['wacc']:.2%} | EV ${v['ev']/1000:,.0f}bn | TV {v['pvtv']/v['ev']:.0%}")
