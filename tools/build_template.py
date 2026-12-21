import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

out = sys.argv[1]
mode = sys.argv[2]  # template or test
F = "Arial"
def font(**k): return Font(name=F, **k)
BLUE = font(color="0000FF"); BOLD = font(bold=True); NORM = font()
GREEN = font(color="008000")
YEL = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="1F4E78"); HF = font(bold=True, color="FFFFFF")
SEC = PatternFill("solid", fgColor="DDEBF7")
thin = Side(style="thin", color="BFBFBF"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
RP = '"Rp "#,##0;-"Rp "#,##0;"-"'
PCT = '0.0%;-0.0%;"-"'
N_ROWS = 50; R0 = 6; R1 = R0 + N_ROWS - 1

wb = Workbook()
# ---------------- Panduan
g = wb.active; g.title = "Panduan"
lines = [
 ("Template Gaji Trainer — Memo KPI Trainer Sampit Big, Desember 2026", font(bold=True, size=14)),
 ("Sumber aturan: Memo No. 02/Memo/Head Office Dept-WIT/XII/2026 (11 Desember 2026).", NORM),
 ("", NORM),
 ("Cara pakai (untuk tim Finance area):", BOLD),
 ("1. Cek sheet 'Target Area': target tiap area dan trainer yang memegangnya. Target trainer = jumlah target area yang dipegang.", NORM),
 ("2. Isi sheet 'Input Data' (sel kuning, teks biru), satu baris per trainer. Kolom target (hijau) terisi otomatis.", NORM),
 ("3. Sheet 'Rincian Gaji' menghitung otomatis insentif, reward, denda, dan gaji bersih.", NORM),
 ("4. Sheet 'Ringkasan' menampilkan total, jumlah trainer per tingkat pencapaian, dan grafik.", NORM),
 ("5. Kalau memo bulan berikutnya berubah, cukup ganti angka di sheet 'Aturan KPI'.", NORM),
 ("", NORM),
 ("Catatan data (dari memo):", BOLD),
 ("• Sell-out yang diisi harus data terverifikasi. Sold out sistem tidak termasuk pencapaian.", NORM),
 ("• Tipe discontinue tidak termasuk insentif.", NORM),
 ("", NORM),
 ("Tafsiran aturan yang masih perlu dikonfirmasi (lihat juga kolom Keterangan di 'Aturan KPI'):", BOLD),
 ("• Pengali berlaku untuk total insentif sell-out: ≥100% x1; 90–99% x persentase pencapaian; 80–89% x0,7; di bawah 80% x0,5.", NORM),
 ("• Insentif IoT Rp 5.000/unit x1 (≥90%) atau x0,5 (80–89%); di bawah 80% insentif IoT 0 dan denda Rp 100.000.", NORM),
 ("• RENO17 S tidak ada di tabel insentif per unit memo revisi, jadi tarifnya 0; unitnya tetap masuk pencapaian all type dan dipakai untuk reward.", NORM),
 ("• Target sell-out RENO17 S sama dengan target PO RENO17 S. Reward RENO17 S dan PO ditarik penuh kalau PO pick up belum 100% per 10 Januari 2027.", NORM),
 ("• Reward HT = Rp 1.000.000 × poin penilaian HT.", NORM),
]
for i,(t,f) in enumerate(lines,1):
    c = g.cell(row=i, column=1, value=t); c.font = f
g.column_dimensions["A"].width = 120

# ---------------- Aturan KPI
a = wb.create_sheet("Aturan KPI")
a["A1"] = "Aturan KPI — ubah angka di kolom B kalau memo berubah"; a["A1"].font = font(bold=True, size=13)
for col,w in zip("ABC",(42,18,80)): a.column_dimensions[col].width = w
ref = {}
def sec(r, t):
    a.cell(row=r, column=1, value=t).font = BOLD
    for c in range(1,4): a.cell(row=r, column=c).fill = SEC
def par(r, key, label, val, fmt, note=""):
    a.cell(row=r, column=1, value=label).font = NORM
    c = a.cell(row=r, column=2, value=val); c.font = BLUE; c.fill = YEL; c.number_format = fmt; c.border = BOX
    a.cell(row=r, column=3, value=note).font = font(italic=True, color="595959")
    ref[key] = f"'Aturan KPI'!$B${r}"
sec(3, "Gaji pokok")
par(4, "pokok", "Basic salary", 4000000, RP, "Memo: Rp 4.000.000")
sec(6, "Insentif sell-out per unit (tidak termasuk tipe discontinue)")
types = [("3JT DOWN",1000),("4JT UP",2000),("RENO16 S & A7 PRO S",8000),("RENO17 S",0),("FIND SERIES",20000)]
for i,(t,v) in enumerate(types):
    par(7+i, "t"+str(i), t, v, RP, "Tidak ada di tabel insentif memo revisi; unit tetap dihitung ke pencapaian all type. Perlu konfirmasi." if t=="RENO17 S" else "")
sec(13, "Pengali insentif sell-out (pencapaian all type)")
par(14, "th0", "Batas pencapaian penuh", 1.0, PCT, "Memo: capai 100% x1")
par(15, "m0", "Pengali pencapaian ≥ 100%", 1, "0.00", "")
par(16, "th1", "Batas pencapaian 90%", 0.9, PCT, "Memo: capai 90%–99% x persentase pencapaian (contoh 95% → x0,95)")
par(17, "th2", "Batas pencapaian 80%", 0.8, PCT, "")
par(18, "m2", "Pengali pencapaian 80–89%", 0.7, "0.00", "Memo: capai 80–89% x0,7")
par(19, "m3", "Pengali pencapaian < 80%", 0.5, "0.00", "Memo: under 80% x0,5")
par(20, "d_so", "Denda sell-out di bawah 80%", 0, RP, "Memo revisi tidak menyebut denda sell-out (denda < 80% ada di IoT).")
sec(22, "Insentif IoT (batas pencapaian sama: 90% dan 80%)")
par(23, "iot", "Insentif IoT per unit", 5000, RP, "Memo: Rp 5.000/unit")
par(24, "iot_m1", "Pengali IoT pencapaian ≥ 90%", 1, "0.00", "Memo tertulis 'x 1%'; ditafsirkan x1.")
par(25, "iot_m2", "Pengali IoT pencapaian 80–89%", 0.5, "0.00", "Memo tertulis 'x 0.5%'; ditafsirkan x0,5.")
par(26, "d_iot", "Denda IoT di bawah 80%", 100000, RP, "Memo: under 80% denda Rp 100.000 (insentif IoT 0)")
sec(28, "Reward")
par(29, "r_r17", "Reward sell-out RENO17 S capai 100%", 2000000, RP, "Memo: Rp 2.000.000")
par(30, "r_po", "Reward Pre Order RENO17 S capai 100%", 1000000, RP, "Memo: Rp 1.000.000. Ditarik penuh kalau PO pick up belum 100% per 10 Jan 2027.")
par(31, "r_ht", "Reward penilaian HT per poin", 1000000, RP, "Memo: Rp 1.000.000 x poin penilaian HT")
sec(33, "Punishment / denda")
par(34, "p_pc", "PC di bawah 10 unit (per PC)", 50000, RP, "Memo: 50k/PC")
par(35, "p_rs", "PC resign (per PC)", 30000, RP, "Memo: 30k/PC")
par(36, "p_vs", "Visit harian < 3 toko (per hari)", 50000, RP, "Memo: 50k, ditafsirkan per hari yang tidak tercapai")
par(37, "p_cv", "Toko coverage tidak 100% (per toko)", 50000, RP, "Memo: coverage toko wajib 100% (Okt–Des), 50k/toko")

# ---------------- Target Area
ta = wb.create_sheet("Target Area")
ta["A1"] = "Target per area — target trainer = jumlah target area yang dipegang"; ta["A1"].font = font(bold=True, size=13)
ta["A2"] = "Sumber: dashboard ranking Sampit Big, Desember 2026 (dari Nikha). Ubah kalau target atau pembagian area berubah."
ta["A2"].font = font(italic=True, color="595959")
th = ["Area","Trainer","Target Sell-out All Type","Target RENO17 S (sell-out = PO)","Target IoT","Jumlah PC"]
for i,(h,w) in enumerate(zip(th,[20,20,16,18,12,11]),1):
    c = ta.cell(row=4, column=i, value=h); c.font = HF; c.fill = HEAD; c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ta.column_dimensions["ABCDEF"[i-1]].width = w
ta.row_dimensions[4].height = 44
AREAS = [("Pangkalanbun 1","Elsa Permata Sari",400,18,35,11),("Pangkalanbun 2","Elsa Permata Sari",220,13,35,8),
 ("Lamandau","Elsa Permata Sari",430,13,40,14),("Kasongan","Istihanah",440,13,60,6),("PKY 1","Istihanah",535,40,60,16),
 ("PKY 2","Istihanah",325,18,45,10),("Puruk Cahu","Ronny Chandra",210,13,30,6),("Muara Teweh","Ronny Chandra",335,13,35,13),
 ("Gunung Mas","Ronny Chandra",260,13,35,7),("Sampit Kota 1","Non-Trainer",625,26,75,17)]
TA0, TA1 = 5, 24
for r in range(TA0, TA1+1):
    for c in range(1,7):
        cell = ta.cell(row=r, column=c); cell.font = BLUE; cell.fill = YEL; cell.border = BOX
        if c >= 3: cell.number_format = "#,##0"
for i,row in enumerate(AREAS):
    for j,v in enumerate(row): ta.cell(row=TA0+i, column=1+j, value=v)
ta.freeze_panes = "A5"
def tsum(col, r): return f"=SUMIF('Target Area'!$B${TA0}:$B${TA1},$B{r},'Target Area'!${col}${TA0}:${col}${TA1})"
TRAINERS = [("Elsa Permata Sari","Pangkalanbun 1, Pangkalanbun 2, Lamandau"),("Istihanah","Kasongan, PKY 1, PKY 2"),("Ronny Chandra","Puruk Cahu, Muara Teweh, Gunung Mas")]

# ---------------- Input Data
d = wb.create_sheet("Input Data")
d["A1"] = "Input Data Trainer — isi hanya sel kuning (teks biru)"; d["A1"].font = font(bold=True, size=13)
d["A2"] = "Satu baris per trainer. Baris yang Nama-nya kosong diabaikan. Isi angka unit terverifikasi (tanpa sold out sistem, tanpa tipe discontinue)."
d["A2"].font = font(italic=True, color="595959")
d["A3"] = "Nama trainer sudah terisi. Isi unit aktual dan data reward/denda." if mode=="template" else "File uji dengan data dummy (bukan data asli)."
d["A3"].font = font(italic=True, color="C00000")
heads = ["No","Nama Trainer","Area dipegang (info)","Target Sell-out All Type (otomatis)",
 "Unit 3JT DOWN","Unit 4JT UP","Unit RENO16 S & A7 PRO S","Unit RENO17 S","Unit FIND SERIES",
 "Unit IOT","Target IoT (otomatis)","Target RENO17 S = PO (otomatis)",
 "Unit PO RENO17 S","PO Pick Up 100% per 10 Jan 2027? (Ya/Tidak)",
 "Poin Penilaian HT","Jumlah PC < 10 unit","Jumlah PC resign","Hari visit < 3 toko","Toko coverage tidak 100%"]
widths = [5,24,14,16,11,11,11,11,11,10,13,13,15,17,12,12,11,12,13]
from openpyxl.utils import get_column_letter as L
for i,(h,w) in enumerate(zip(heads,widths),1):
    c = d.cell(row=5, column=i, value=h); c.font = HF; c.fill = HEAD
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center"); c.border = BOX
    d.column_dimensions[L(i)].width = w
d.row_dimensions[5].height = 58
for r in range(R0, R1+1):
    d.cell(row=r, column=1, value=r-R0+1).font = NORM
    for c in range(2, 20):
        cell = d.cell(row=r, column=c); cell.font = BLUE; cell.fill = YEL; cell.border = BOX
        if c == 15: cell.number_format = "0.00"
        elif c >= 4 and c != 14: cell.number_format = "#,##0"
        if c in (4,11,12):
            cell.value = tsum({4:"C",11:"E",12:"D"}[c], r); cell.font = GREEN; cell.fill = PatternFill(fill_type=None)
dv = DataValidation(type="list", formula1='"Ya,Tidak"', allow_blank=True)
d.add_data_validation(dv); dv.add(f"N{R0}:N{R1}")
dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
d.add_data_validation(dvn); dvn.add(f"E{R0}:J{R1}"); dvn.add(f"M{R0}:M{R1}"); dvn.add(f"O{R0}:S{R1}")
d.freeze_panes = "C6"
sample = [(n,a) + (None,)*13 for n,a in TRAINERS]
if mode == "test":
    U = {"Elsa Permata Sari":(380,330,90,40,110, 90,40,"Ya",0.8, 1,0,2,1),   # 950/1050=90.5% x1; IoT 82% x0.5; R17 40<44 no; PO 40<44 no
         "Istihanah":(450,400,120,60,110, 150,75,"Ya",0.9, 0,1,0,0),          # 1140/1300=87.7% x0.5; IoT 91% x1; R17 60>=71? no; PO 75>=71 yes
         "Ronny Chandra":(250,200,60,45,50, 60,45,"Tidak",1.0, 2,0,3,2)}       # 605/805=75.2% <80; IoT 60%; R17 45>=39 but pickup Tidak
    sample = [(n,a) + U[n] for n,a in TRAINERS]
COLS = [2,3,5,6,7,8,9,10,13,14,15,16,17,18,19]
for i,row in enumerate(sample):
    for c,v in zip(COLS,row):
        d.cell(row=R0+i, column=c, value=v)

# ---------------- Rincian Gaji
s = wb.create_sheet("Rincian Gaji")
s["A1"] = "Rincian Gaji Trainer — dihitung otomatis, jangan diubah"; s["A1"].font = font(bold=True, size=13)
s["A2"] = "Semua angka ditarik dari 'Input Data' dan 'Aturan KPI'."; s["A2"].font = font(italic=True, color="595959")
sh = ["Nama Trainer","Target All Type","Total Unit Sell-out","Pencapaian All Type","Insentif Sell-out Dasar","Pengali",
 "Insentif Sell-out","Pencapaian IOT","Insentif IOT","Reward RENO17 S","Reward Pre Order","Reward HT",
 "Gaji Pokok","Total Pendapatan","Denda Sell-out < 80%","Denda IoT < 80%","Denda Punishment","Total Potongan","GAJI BERSIH"]
sw = [24,14,12,12,16,9,16,12,14,16,16,16,16,18,16,12,16,16,18]
for i,(h,w) in enumerate(zip(sh,sw),1):
    c = s.cell(row=5, column=i, value=h); c.font = HF; c.fill = HEAD; c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    s.column_dimensions[L(i)].width = w
s.row_dimensions[5].height = 44
I = "'Input Data'!"
for r in range(R0, R1+1):
    nm = f"{I}$B{r}"
    blank = f'{nm}=""'
    f = {}
    f["A"] = f'=IF({blank},"",{nm})'
    f["B"] = f'=IF({blank},"",{I}D{r})'
    f["C"] = f'=IF({blank},"",SUM({I}E{r}:I{r}))'
    f["D"] = f'=IF({blank},"",IF(N({I}D{r})>0,C{r}/{I}D{r},0))'
    f["E"] = f'=IF({blank},"",' + "+".join(f"N({I}{col}{r})*{ref['t'+str(k)]}" for k,col in enumerate("EFGHI")) + ")"
    f["F"] = f'=IF({blank},"",IF(D{r}>={ref["th0"]},{ref["m0"]},IF(D{r}>={ref["th1"]},D{r},IF(D{r}>={ref["th2"]},{ref["m2"]},{ref["m3"]}))))'
    f["G"] = f'=IF({blank},"",E{r}*F{r})'
    f["H"] = f'=IF({blank},"",IF(N({I}K{r})>0,N({I}J{r})/{I}K{r},D{r}))'
    f["I"] = f'=IF({blank},"",N({I}J{r})*{ref["iot"]}*IF(H{r}>={ref["th1"]},{ref["iot_m1"]},IF(H{r}>={ref["th2"]},{ref["iot_m2"]},0)))'
    po_ok = f'{I}N{r}<>"Tidak"'
    f["J"] = f'=IF({blank},"",IF(AND(N({I}L{r})>0,N({I}H{r})>=N({I}L{r}),{po_ok}),{ref["r_r17"]},0))'
    f["K"] = f'=IF({blank},"",IF(AND(N({I}L{r})>0,N({I}M{r})>=N({I}L{r}),{po_ok}),{ref["r_po"]},0))'
    f["L"] = f'=IF({blank},"",N({I}O{r})*{ref["r_ht"]})'
    f["M"] = f'=IF({blank},"",{ref["pokok"]})'
    f["N"] = f'=IF({blank},"",M{r}+G{r}+I{r}+J{r}+K{r}+L{r})'
    f["O"] = f'=IF({blank},"",IF(D{r}<{ref["th2"]},{ref["d_so"]},0))'
    f["P"] = f'=IF({blank},"",IF(H{r}<{ref["th2"]},{ref["d_iot"]},0))'
    f["Q"] = f'=IF({blank},"",N({I}P{r})*{ref["p_pc"]}+N({I}Q{r})*{ref["p_rs"]}+N({I}R{r})*{ref["p_vs"]}+N({I}S{r})*{ref["p_cv"]})'
    f["R"] = f'=IF({blank},"",O{r}+P{r}+Q{r})'
    f["S"] = f'=IF({blank},"",N{r}-R{r})'
    for col,formula in f.items():
        c = s[f"{col}{r}"]; c.value = formula; c.border = BOX
        c.font = font(bold=True) if col=="S" else NORM
        if col in "DH": c.number_format = PCT
        elif col == "F": c.number_format = "0.00"
        elif col in "BC": c.number_format = "#,##0"
        elif col != "A": c.number_format = RP
        if col == "S": c.fill = PatternFill("solid", fgColor="E2EFDA")
tr = R1 + 1
s[f"A{tr}"] = "TOTAL"; s[f"A{tr}"].font = BOLD
for col in "CEGIJKLMNOPQRS":
    c = s[f"{col}{tr}"]; c.value = f"=SUM({col}{R0}:{col}{R1})"; c.font = BOLD
    c.number_format = "#,##0" if col=="C" else RP; c.border = BOX; c.fill = SEC
s.freeze_panes = "B6"

# ---------------- Ringkasan
k = wb.create_sheet("Ringkasan")
k["A1"] = "Ringkasan Gaji Trainer — Desember 2026"; k["A1"].font = font(bold=True, size=14)
k.column_dimensions["A"].width = 38; k.column_dimensions["B"].width = 20
RG = "'Rincian Gaji'!"
items = [
 ("Jumlah trainer", f'=COUNTIF({I}B{R0}:B{R1},"?*")', "0"),
 ("Total gaji bersih", f"={RG}S{tr}", RP),
 ("Rata-rata gaji bersih", f'=IF(B3>0,B4/B3,0)', RP),
 ("Total gaji pokok", f"={RG}M{tr}", RP),
 ("Total insentif (sell-out + IOT)", f"={RG}G{tr}+{RG}I{tr}", RP),
 ("Total reward (RENO17 S + PO + HT)", f"={RG}J{tr}+{RG}K{tr}+{RG}L{tr}", RP),
 ("Total potongan / denda", f"={RG}R{tr}", RP),
 ("", None, None),
 ("Trainer pencapaian ≥ 100% (x1)", f'=COUNTIFS({RG}A{R0}:A{R1},"?*",{RG}D{R0}:D{R1},">="&{ref["th0"]})', "0"),
 ("Trainer pencapaian 90–99% (x pencapaian)", f'=COUNTIFS({RG}A{R0}:A{R1},"?*",{RG}D{R0}:D{R1},">="&{ref["th1"]},{RG}D{R0}:D{R1},"<"&{ref["th0"]})', "0"),
 ("Trainer pencapaian 80–89% (x0,7)", f'=COUNTIFS({RG}A{R0}:A{R1},"?*",{RG}D{R0}:D{R1},">="&{ref["th2"]},{RG}D{R0}:D{R1},"<"&{ref["th1"]})', "0"),
 ("Trainer pencapaian < 80% (x0,5)", f'=COUNTIFS({RG}A{R0}:A{R1},"?*",{RG}D{R0}:D{R1},"<"&{ref["th2"]})', "0"),
]
for i,(lab,fm,nf) in enumerate(items, 3):
    k.cell(row=i, column=1, value=lab).font = NORM
    if fm:
        c = k.cell(row=i, column=2, value=fm); c.number_format = nf; c.font = BOLD; c.border = BOX
ch = BarChart(); ch.type = "bar"; ch.title = "Gaji bersih per trainer"
ch.y_axis.title = "Rupiah"; ch.height = 9; ch.width = 18
n_chart = 3
data = Reference(s, min_col=19, min_row=5, max_row=R0+n_chart-1)
cats = Reference(s, min_col=1, min_row=R0, max_row=R0+n_chart-1)
ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
ch.roundedCorners = False; ch.legend = None
ch.title.overlay = False; ch.y_axis.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
k.add_chart(ch, "D3")
k["A17"] = "Grafik menampilkan baris yang terisi; perluas rentangnya kalau trainer bertambah. Dashboard web membaca semua baris."
k["A17"].font = font(italic=True, color="595959")
wb.active = wb.sheetnames.index("Input Data")
wb.save(out)
