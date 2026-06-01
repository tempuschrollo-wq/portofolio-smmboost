from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName


BASE_DIR = Path(r"C:\Users\rakidpc\Documents\Codex\social media boost demo")
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_FILE = OUTPUT_DIR / "premium_ops_google_sheets_template.xlsx"


wb = Workbook()
default = wb.active
wb.remove(default)

sheet_names = [
    "DASHBOARD",
    "MASTER_STOK",
    "PENJUALAN",
    "REKAP_MINGGUAN",
    "REKAP_BULANAN",
    "AUDIT_STOK",
    "SETTING",
    "LOG_AKTIVITAS",
]
ws = {name: wb.create_sheet(name) for name in sheet_names}


dark_fill = PatternFill("solid", fgColor="111111")
gold_fill = PatternFill("solid", fgColor="D4A24F")
soft_gold_fill = PatternFill("solid", fgColor="2A241A")
sub_fill = PatternFill("solid", fgColor="1B1B1B")
warn_fill = PatternFill("solid", fgColor="5C2A2A")
green_fill = PatternFill("solid", fgColor="1E4620")
yellow_fill = PatternFill("solid", fgColor="6D5A1E")
blue_fill = PatternFill("solid", fgColor="1F3454")
purple_fill = PatternFill("solid", fgColor="4A2E63")
thin_gold = Side(style="thin", color="7A6233")
border = Border(left=thin_gold, right=thin_gold, top=thin_gold, bottom=thin_gold)

title_font = Font(name="Calibri", size=18, bold=True, color="F6E7C5")
header_font = Font(name="Calibri", size=11, bold=True, color="F6E7C5")
cell_font = Font(name="Calibri", size=10, color="F1E7D2")
muted_font = Font(name="Calibri", size=10, color="B9AB8F")
kpi_value_font = Font(name="Calibri", size=20, bold=True, color="FFFFFF")
kpi_label_font = Font(name="Calibri", size=9, bold=True, color="D4A24F")


def style_headers(sheet, header_row=1):
    for cell in sheet[header_row]:
        if cell.value:
            cell.fill = dark_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"


def style_body(sheet, start_row=2):
    for row in sheet.iter_rows(min_row=start_row, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column):
        for cell in row:
            cell.font = cell_font
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)


def set_widths(sheet, widths):
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width


def add_named_range(name, formula):
    wb.defined_names[name] = DefinedName(name, attr_text=formula)


# SETTING
setting = ws["SETTING"]
setting["A1"] = "Produk"
setting["B1"] = "Kategori"
setting["C1"] = "Status_Stok"
setting["D1"] = "Status_Pembayaran"
setting["E1"] = "Metode_Pembayaran"
setting["F1"] = "PIC"
setting["G1"] = "Sumber_Order"
setting["H1"] = "Durasi_Paket"
setting["I1"] = "Jumlah_Hari"
setting["J1"] = "Tipe_Penjualan"
setting["K1"] = "Nama_Reseller"
setting["L1"] = "Produk_Default"
setting["M1"] = "Durasi_Default"
setting["N1"] = "Harga_Modal_Default"
setting["O1"] = "Harga_Jual_Default"

produk = ["Netflix", "Disney+", "Spotify", "YouTube Premium", "Canva", "ChatGPT", "CapCut", "Viu", "Prime Video"]
kategori = ["Private", "Sharing", "1P1U", "Family", "Slot", "Bundle"]
status_stok = ["Ready", "Reserved", "Sold", "In Use", "Expired", "Hold"]
status_bayar = ["Paid", "Pending", "Cancelled", "Refunded"]
metode_bayar = ["Transfer BCA", "QRIS", "Dana", "OVO", "GOPAY", "ShopeePay", "Cash"]
pic_list = ["Mowen", "Admin 1", "Admin 2"]
sumber_order = ["WhatsApp", "Telegram", "Instagram", "X", "Website", "Repeat Customer", "Reseller Chat"]
durasi_map = [("3D", 3), ("5D", 5), ("7D", 7), ("14D", 14), ("30D", 30), ("60D", 60), ("90D", 90)]
tipe_penjualan = ["Direct", "Reseller"]
reseller_names = ["Reseller A", "Reseller B", "Reseller C"]
default_prices = [
    ("Netflix", "30D", 35000, 50000),
    ("Spotify", "30D", 12000, 20000),
    ("YouTube Premium", "30D", 18000, 30000),
    ("Canva", "30D", 20000, 35000),
    ("ChatGPT", "30D", 70000, 120000),
]

for i, value in enumerate(produk, start=2):
    setting[f"A{i}"] = value
for i, value in enumerate(kategori, start=2):
    setting[f"B{i}"] = value
for i, value in enumerate(status_stok, start=2):
    setting[f"C{i}"] = value
for i, value in enumerate(status_bayar, start=2):
    setting[f"D{i}"] = value
for i, value in enumerate(metode_bayar, start=2):
    setting[f"E{i}"] = value
for i, value in enumerate(pic_list, start=2):
    setting[f"F{i}"] = value
for i, value in enumerate(sumber_order, start=2):
    setting[f"G{i}"] = value
for i, pair in enumerate(durasi_map, start=2):
    setting[f"H{i}"] = pair[0]
    setting[f"I{i}"] = pair[1]
for i, value in enumerate(tipe_penjualan, start=2):
    setting[f"J{i}"] = value
for i, value in enumerate(reseller_names, start=2):
    setting[f"K{i}"] = value
for i, row in enumerate(default_prices, start=2):
    for j, val in enumerate(row, start=12):
        setting.cell(i, j).value = val

style_headers(setting)
style_body(setting)
set_widths(setting, {
    "A": 18, "B": 16, "C": 16, "D": 18, "E": 20, "F": 14, "G": 18,
    "H": 14, "I": 12, "J": 16, "K": 18, "L": 18, "M": 14, "N": 18, "O": 18
})

add_named_range("ProdukList", "'SETTING'!$A$2:$A$50")
add_named_range("KategoriList", "'SETTING'!$B$2:$B$50")
add_named_range("StatusStokList", "'SETTING'!$C$2:$C$50")
add_named_range("StatusBayarList", "'SETTING'!$D$2:$D$50")
add_named_range("MetodeBayarList", "'SETTING'!$E$2:$E$50")
add_named_range("PICList", "'SETTING'!$F$2:$F$50")
add_named_range("SumberOrderList", "'SETTING'!$G$2:$G$50")
add_named_range("DurasiList", "'SETTING'!$H$2:$H$50")
add_named_range("TipePenjualanList", "'SETTING'!$J$2:$J$50")
add_named_range("NamaResellerList", "'SETTING'!$K$2:$K$50")


# MASTER_STOK
master = ws["MASTER_STOK"]
master_headers = [
    "ID_Stok", "Produk", "Kategori", "Email_Akun", "Password_Akun", "Profil_Slot",
    "Durasi_Paket", "Tanggal_Masuk", "Harga_Modal", "Harga_Jual_Default", "Status",
    "Tanggal_Terjual", "Tanggal_Mulai_Aktif", "Tanggal_Expired", "Kode_Akun", "PIC",
    "Catatan", "Status_Audit", "Kelengkapan_Data", "Reserved_Hari", "Expired_Calc"
]
master.append(master_headers)
for r in range(2, 402):
    master[f"R{r}"] = f'=IF(A{r}="","",IF(AND(IF(N{r}<>"",N{r},U{r})<>"",IF(N{r}<>"",N{r},U{r})<TODAY(),K{r}<>"Sold",K{r}<>"Expired"),"Should Expire",K{r}))'
    master[f"S{r}"] = f'=IF(A{r}="","",IF(OR(B{r}="",D{r}="",G{r}="",H{r}="",I{r}="",K{r}=""),"Tidak Lengkap","OK"))'
    master[f"T{r}"] = f'=IF(AND(K{r}="Reserved",H{r}<>""),TODAY()-H{r},"")'
    master[f"U{r}"] = f'=IF(M{r}="","",IFERROR(M{r}+VLOOKUP(G{r},SETTING!H:I,2,FALSE),""))'

style_headers(master)
style_body(master)
master.freeze_panes = "A2"
master.auto_filter.ref = "A1:U401"
master.column_dimensions["R"].hidden = True
master.column_dimensions["S"].hidden = True
master.column_dimensions["T"].hidden = True
master.column_dimensions["U"].hidden = True
set_widths(master, {
    "A": 18, "B": 18, "C": 16, "D": 28, "E": 22, "F": 14, "G": 14, "H": 16,
    "I": 14, "J": 16, "K": 14, "L": 16, "M": 16, "N": 16, "O": 14, "P": 14,
    "Q": 24, "R": 16, "S": 18, "T": 14, "U": 16
})


# PENJUALAN
sales = ws["PENJUALAN"]
sales_headers = [
    "ID_Transaksi", "Tanggal_Transaksi", "Tipe_Penjualan", "Nama_Reseller", "Nama_Pembeli",
    "Produk", "ID_Stok", "Email_Akun", "Durasi_Paket", "Harga_Jual", "Harga_Modal", "Profit",
    "Metode_Pembayaran", "Status_Pembayaran", "PIC", "Sumber_Order", "Catatan",
    "Minggu_Key", "Bulan_Key", "Validasi_Stok", "Validasi_Tipe"
]
sales.append(sales_headers)
for r in range(2, 1002):
    sales[f"F{r}"] = f'=IF(G{r}="","",IFERROR(INDEX(MASTER_STOK!B:B,MATCH(G{r},MASTER_STOK!A:A,0)),""))'
    sales[f"H{r}"] = f'=IF(G{r}="","",IFERROR(INDEX(MASTER_STOK!D:D,MATCH(G{r},MASTER_STOK!A:A,0)),""))'
    sales[f"I{r}"] = f'=IF(G{r}="","",IFERROR(INDEX(MASTER_STOK!G:G,MATCH(G{r},MASTER_STOK!A:A,0)),""))'
    sales[f"K{r}"] = f'=IF(G{r}="","",IFERROR(INDEX(MASTER_STOK!I:I,MATCH(G{r},MASTER_STOK!A:A,0)),""))'
    sales[f"L{r}"] = f'=IF(OR(J{r}="",K{r}=""),"",J{r}-K{r})'
    sales[f"R{r}"] = f'=IF(B{r}="","",B{r}-WEEKDAY(B{r},2)+1)'
    sales[f"S{r}"] = f'=IF(B{r}="","",TEXT(B{r},"yyyy-mm"))'
    sales[f"T{r}"] = f'=IF(G{r}="","",IF(COUNTIF(MASTER_STOK!A:A,G{r})=0,"ID Stok Tidak Ditemukan","OK"))'
    sales[f"U{r}"] = f'=IF(C{r}="","",IF(C{r}="Direct",IF(D{r}<>"","Direct tidak boleh pakai Nama_Reseller","OK"),IF(C{r}="Reseller",IF(D{r}="","Nama_Reseller wajib diisi","OK"),"Tipe_Penjualan tidak valid")))'

style_headers(sales)
style_body(sales)
sales.freeze_panes = "A2"
sales.auto_filter.ref = "A1:U1001"
for col in ("R", "S", "T", "U"):
    sales.column_dimensions[col].hidden = True
set_widths(sales, {
    "A": 20, "B": 18, "C": 16, "D": 18, "E": 20, "F": 18, "G": 18, "H": 28,
    "I": 14, "J": 14, "K": 14, "L": 14, "M": 18, "N": 18, "O": 14, "P": 16,
    "Q": 24
})


# REKAP_MINGGUAN
weekly = ws["REKAP_MINGGUAN"]
weekly_headers = [
    "Minggu_Mulai", "Minggu_Label", "Total_Transaksi", "Total_Omzet", "Total_Profit",
    "Jumlah_Akun_Terjual", "Produk_Paling_Laris", "Average_Order_Value",
    "Transaksi_Direct", "Omzet_Direct", "Profit_Direct",
    "Transaksi_Reseller", "Omzet_Reseller", "Profit_Reseller",
    "Reseller_Paling_Aktif", "Reseller_Omzet_Terbesar"
]
weekly.append(weekly_headers)
weekly["A2"] = '=QUERY({PENJUALAN!R2:R,PENJUALAN!A2:A,PENJUALAN!J2:J,PENJUALAN!L2:L},"select Col1,count(Col2),sum(Col3),sum(Col4) where Col1 is not null group by Col1 label Col1 \'Minggu_Mulai\', count(Col2) \'Total_Transaksi\', sum(Col3) \'Total_Omzet\', sum(Col4) \'Total_Profit\'",0)'
for r in range(2, 202):
    weekly[f"B{r}"] = f'=IF(A{r}="","",TEXT(A{r},"dd mmm yyyy"))'
    weekly[f"F{r}"] = f'=IF(A{r}="","",COUNTIF(PENJUALAN!R:R,A{r}))'
    weekly[f"G{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!R$2:R,PENJUALAN!F$2:F}},PENJUALAN!R$2:R=A{r}),"select Col2,count(Col2) group by Col2 order by count(Col2) desc limit 1",0),1,1),""))'
    weekly[f"H{r}"] = f'=IF(OR(C{r}="",D{r}=""),"",D{r}/C{r})'
    weekly[f"I{r}"] = f'=IF(A{r}="","",COUNTIFS(PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    weekly[f"J{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!J:J,PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    weekly[f"K{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!L:L,PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    weekly[f"L{r}"] = f'=IF(A{r}="","",COUNTIFS(PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    weekly[f"M{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!J:J,PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    weekly[f"N{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!L:L,PENJUALAN!R:R,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    weekly[f"O{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!R$2:R,PENJUALAN!D$2:D,PENJUALAN!C$2:C,PENJUALAN!N$2:N}},PENJUALAN!R$2:R=A{r},PENJUALAN!C$2:C="Reseller",PENJUALAN!N$2:N="Paid",PENJUALAN!D$2:D<>""),"select Col2,count(Col2) group by Col2 order by count(Col2) desc limit 1",0),1,1),""))'
    weekly[f"P{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!R$2:R,PENJUALAN!D$2:D,PENJUALAN!J$2:J,PENJUALAN!C$2:C,PENJUALAN!N$2:N}},PENJUALAN!R$2:R=A{r},PENJUALAN!C$2:C="Reseller",PENJUALAN!N$2:N="Paid",PENJUALAN!D$2:D<>""),"select Col2,sum(Col3) group by Col2 order by sum(Col3) desc limit 1",0),1,1),""))'
style_headers(weekly)
style_body(weekly)
set_widths(weekly, {get_column_letter(i): 18 for i in range(1, 17)})


# REKAP_BULANAN
monthly = ws["REKAP_BULANAN"]
monthly_headers = [
    "Bulan_Key", "Bulan_Label", "Total_Transaksi", "Total_Omzet", "Total_Profit",
    "Jumlah_Akun_Terjual", "Produk_Paling_Laris", "Average_Order_Value",
    "Transaksi_Direct", "Omzet_Direct", "Profit_Direct",
    "Transaksi_Reseller", "Omzet_Reseller", "Profit_Reseller",
    "Reseller_Paling_Aktif", "Reseller_Omzet_Terbesar"
]
monthly.append(monthly_headers)
monthly["A2"] = '=QUERY({PENJUALAN!S2:S,PENJUALAN!A2:A,PENJUALAN!J2:J,PENJUALAN!L2:L},"select Col1,count(Col2),sum(Col3),sum(Col4) where Col1 is not null group by Col1 label Col1 \'Bulan_Key\', count(Col2) \'Total_Transaksi\', sum(Col3) \'Total_Omzet\', sum(Col4) \'Total_Profit\'",0)'
for r in range(2, 202):
    monthly[f"B{r}"] = f'=IF(A{r}="","",TEXT(DATE(LEFT(A{r},4),RIGHT(A{r},2),1),"mmmm yyyy"))'
    monthly[f"F{r}"] = f'=IF(A{r}="","",COUNTIF(PENJUALAN!S:S,A{r}))'
    monthly[f"G{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!S$2:S,PENJUALAN!F$2:F}},PENJUALAN!S$2:S=A{r}),"select Col2,count(Col2) group by Col2 order by count(Col2) desc limit 1",0),1,1),""))'
    monthly[f"H{r}"] = f'=IF(OR(C{r}="",D{r}=""),"",D{r}/C{r})'
    monthly[f"I{r}"] = f'=IF(A{r}="","",COUNTIFS(PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    monthly[f"J{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!J:J,PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    monthly[f"K{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!L:L,PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid"))'
    monthly[f"L{r}"] = f'=IF(A{r}="","",COUNTIFS(PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    monthly[f"M{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!J:J,PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    monthly[f"N{r}"] = f'=IF(A{r}="","",SUMIFS(PENJUALAN!L:L,PENJUALAN!S:S,A{r},PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid"))'
    monthly[f"O{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!S$2:S,PENJUALAN!D$2:D,PENJUALAN!C$2:C,PENJUALAN!N$2:N}},PENJUALAN!S$2:S=A{r},PENJUALAN!C$2:C="Reseller",PENJUALAN!N$2:N="Paid",PENJUALAN!D$2:D<>""),"select Col2,count(Col2) group by Col2 order by count(Col2) desc limit 1",0),1,1),""))'
    monthly[f"P{r}"] = f'=IF(A{r}="","",IFERROR(INDEX(QUERY(FILTER({{PENJUALAN!S$2:S,PENJUALAN!D$2:D,PENJUALAN!J$2:J,PENJUALAN!C$2:C,PENJUALAN!N$2:N}},PENJUALAN!S$2:S=A{r},PENJUALAN!C$2:C="Reseller",PENJUALAN!N$2:N="Paid",PENJUALAN!D$2:D<>""),"select Col2,sum(Col3) group by Col2 order by sum(Col3) desc limit 1",0),1,1),""))'
style_headers(monthly)
style_body(monthly)
set_widths(monthly, {get_column_letter(i): 18 for i in range(1, 17)})


# AUDIT_STOK
audit = ws["AUDIT_STOK"]
audit["A1"] = "AUDIT STOK & TRANSAKSI"
audit["A1"].font = title_font
audit["A1"].fill = dark_fill
audit["A1"].alignment = Alignment(horizontal="left")

audit_blocks = [
    ("A3", "Akun Expired", '=FILTER(MASTER_STOK!A2:Q,MASTER_STOK!K2:K="Expired")'),
    ("A18", "Ready tapi Expired Lewat", '=FILTER(MASTER_STOK!A2:Q,(MASTER_STOK!K2:K="Ready")*(IF(MASTER_STOK!N2:N<>"",MASTER_STOK!N2:N,MASTER_STOK!U2:U)<TODAY()))'),
    ("A33", "Sold tapi Tidak Punya Transaksi", '=FILTER(MASTER_STOK!A2:Q,(MASTER_STOK!K2:K="Sold")*(COUNTIF(PENJUALAN!G:G,MASTER_STOK!A2:A)=0))'),
    ("A48", "Transaksi ID Stok Tidak Ditemukan", '=FILTER(PENJUALAN!A2:U,PENJUALAN!T2:T="ID Stok Tidak Ditemukan")'),
    ("A63", "Email Duplikat", '=QUERY(MASTER_STOK!D2:D,"select D,count(D) where D is not null group by D having count(D)>1 label count(D) \'Jumlah\'",0)'),
    ("F3", "Stok Data Tidak Lengkap", '=FILTER(MASTER_STOK!A2:Q,MASTER_STOK!S2:S="Tidak Lengkap")'),
    ("F18", "Transaksi Harga Kosong", '=FILTER(PENJUALAN!A2:U,(PENJUALAN!J2:J="")+(PENJUALAN!K2:K=""))'),
    ("F33", "Profit Negatif", '=FILTER(PENJUALAN!A2:U,PENJUALAN!L2:L<0)'),
    ("F48", "Reserved Terlalu Lama", '=FILTER(MASTER_STOK!A2:Q,(MASTER_STOK!K2:K="Reserved")*(MASTER_STOK!T2:T>3))'),
    ("F63", "Reseller Tanpa Nama", '=FILTER(PENJUALAN!A2:U,(PENJUALAN!C2:C="Reseller")*(PENJUALAN!D2:D=""))'),
    ("F78", "Direct Dengan Nama Reseller", '=FILTER(PENJUALAN!A2:U,(PENJUALAN!C2:C="Direct")*(PENJUALAN!D2:D<>""))'),
]

for cell_ref, title, formula in audit_blocks:
    cell = audit[cell_ref]
    cell.value = title
    cell.fill = gold_fill
    cell.font = Font(name="Calibri", size=11, bold=True, color="111111")
    cell.border = border
    data_row = audit[cell_ref].row + 1
    audit[f"{get_column_letter(audit[cell_ref].column)}{data_row}"] = formula

audit["K3"] = "Ringkasan Warning"
audit["K3"].fill = gold_fill
audit["K3"].font = Font(name="Calibri", size=11, bold=True, color="111111")
summary_items = [
    ("K4", "Expired", '=COUNTIF(MASTER_STOK!K:K,"Expired")'),
    ("K5", "Ready tapi expired", '=COUNTIFS(MASTER_STOK!K:K,"Ready",MASTER_STOK!N:N,"<"&TODAY())'),
    ("K6", "Transaksi mismatch stok", '=COUNTIF(PENJUALAN!T:T,"ID Stok Tidak Ditemukan")'),
    ("K7", "Duplikasi email", '=COUNTA(AUDIT_STOK!A64:A200)'),
    ("K8", "Stok tidak lengkap", '=COUNTIF(MASTER_STOK!S:S,"Tidak Lengkap")'),
    ("K9", "Profit negatif", '=COUNTIF(PENJUALAN!L:L,"<0")'),
    ("K10", "Reseller tanpa nama", '=COUNTIFS(PENJUALAN!C:C,"Reseller",PENJUALAN!D:D,"")'),
]
for label_cell, label, formula in summary_items:
    audit[label_cell] = label
    audit[label_cell].fill = sub_fill
    audit[label_cell].font = header_font
    audit[f"L{audit[label_cell].row}"] = formula

set_widths(audit, {"A": 18, "B": 14, "C": 14, "D": 14, "E": 14, "F": 18, "G": 14, "H": 14, "I": 14, "J": 14, "K": 22, "L": 14})


# LOG
log = ws["LOG_AKTIVITAS"]
log_headers = ["Timestamp", "Aksi", "Sheet", "Baris", "ID_Referensi", "Editor", "Keterangan"]
log.append(log_headers)
style_headers(log)
style_body(log)
set_widths(log, {"A": 22, "B": 24, "C": 18, "D": 10, "E": 20, "F": 24, "G": 42})


# DASHBOARD
dash = ws["DASHBOARD"]
dash["A1"] = "PREMIUM OPS DASHBOARD"
dash["A1"].font = title_font
dash["A1"].fill = dark_fill
dash["A2"] = "Google Sheets operational template for premium account sales"
dash["A2"].font = muted_font

kpis = [
    ("A4", "Omzet Bulan Ini", '=SUMIFS(PENJUALAN!J:J,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!N:N,"Paid")'),
    ("C4", "Profit Bulan Ini", '=SUMIFS(PENJUALAN!L:L,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!N:N,"Paid")'),
    ("E4", "Transaksi Bulan Ini", '=COUNTIFS(PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!N:N,"Paid")'),
    ("G4", "Akun Sold Bulan Ini", '=COUNTIFS(PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"))'),
    ("I4", "Ready Stock", '=COUNTIF(MASTER_STOK!K:K,"Ready")'),
    ("K4", "Expired Stock", '=COUNTIF(MASTER_STOK!K:K,"Expired")'),
    ("A8", "Omzet Direct", '=SUMIFS(PENJUALAN!J:J,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid")'),
    ("C8", "Omzet Reseller", '=SUMIFS(PENJUALAN!J:J,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid")'),
    ("E8", "Profit Direct", '=SUMIFS(PENJUALAN!L:L,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid")'),
    ("G8", "Profit Reseller", '=SUMIFS(PENJUALAN!L:L,PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid")'),
    ("I8", "Transaksi Direct", '=COUNTIFS(PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Direct",PENJUALAN!N:N,"Paid")'),
    ("K8", "Transaksi Reseller", '=COUNTIFS(PENJUALAN!S:S,TEXT(TODAY(),"yyyy-mm"),PENJUALAN!C:C,"Reseller",PENJUALAN!N:N,"Paid")'),
]

for cell_ref, label, formula in kpis:
    row = dash[cell_ref].row
    col = dash[cell_ref].column
    dash.cell(row, col).value = label
    dash.cell(row, col).font = kpi_label_font
    dash.cell(row, col).fill = soft_gold_fill
    dash.cell(row, col).border = border
    dash.cell(row + 1, col).value = formula
    dash.cell(row + 1, col).font = kpi_value_font
    dash.cell(row + 1, col).fill = sub_fill
    dash.cell(row + 1, col).border = border

dash["A13"] = "Produk Paling Laris Bulan Ini"
dash["B13"] = '=IFERROR(INDEX(QUERY(FILTER(PENJUALAN!F2:F,PENJUALAN!S2:S=TEXT(TODAY(),"yyyy-mm")),"select Col1,count(Col1) group by Col1 order by count(Col1) desc limit 1",0),1,1),"Belum ada")'
dash["D13"] = "Produk Paling Laris Minggu Ini"
dash["E13"] = '=IFERROR(INDEX(QUERY(FILTER(PENJUALAN!F2:F,PENJUALAN!R2:R=(TODAY()-WEEKDAY(TODAY(),2)+1)),"select Col1,count(Col1) group by Col1 order by count(Col1) desc limit 1",0),1,1),"Belum ada")'
dash["G13"] = "Reseller Paling Aktif"
dash["H13"] = '=IFERROR(INDEX(QUERY(FILTER({PENJUALAN!D2:D,PENJUALAN!S2:S,PENJUALAN!N2:N,PENJUALAN!C2:C},PENJUALAN!D2:D<>"",PENJUALAN!S2:S=TEXT(TODAY(),"yyyy-mm"),PENJUALAN!N2:N="Paid",PENJUALAN!C2:C="Reseller"),"select Col1,count(Col1) group by Col1 order by count(Col1) desc limit 1",0),1,1),"Belum ada")'
dash["J13"] = "Reseller Omzet Terbesar"
dash["K13"] = '=IFERROR(INDEX(QUERY(FILTER({PENJUALAN!D2:D,PENJUALAN!J2:J,PENJUALAN!S2:S,PENJUALAN!N2:N,PENJUALAN!C2:C},PENJUALAN!D2:D<>"",PENJUALAN!S2:S=TEXT(TODAY(),"yyyy-mm"),PENJUALAN!N2:N="Paid",PENJUALAN!C2:C="Reseller"),"select Col1,sum(Col2) group by Col1 order by sum(Col2) desc limit 1",0),1,1),"Belum ada")'

for row in range(13, 15):
    for col in (1, 2, 4, 5, 7, 8, 10, 11):
        dash.cell(row, col).border = border
        dash.cell(row, col).fill = sub_fill if row == 14 else soft_gold_fill
        dash.cell(row, col).font = header_font if row == 13 else cell_font

dash["A17"] = "Ringkasan Audit"
dash["A18"] = "Expired"
dash["B18"] = '=COUNTIF(MASTER_STOK!K:K,"Expired")'
dash["A19"] = "Mismatch Stok"
dash["B19"] = '=COUNTIF(PENJUALAN!T:T,"ID Stok Tidak Ditemukan")'
dash["A20"] = "Email Duplikat"
dash["B20"] = '=COUNTA(AUDIT_STOK!A64:A200)'
dash["A21"] = "Profit Negatif"
dash["B21"] = '=COUNTIF(PENJUALAN!L:L,"<0")'

dash["D17"] = "Stok Aktif per Produk"
dash["D18"] = '=QUERY(MASTER_STOK!B2:K,"select B,count(B) where K=\'Ready\' or K=\'Reserved\' or K=\'In Use\' group by B label count(B) \'Stok Aktif\'",0)'

for cell in ("A17", "D17"):
    dash[cell].fill = gold_fill
    dash[cell].font = Font(name="Calibri", size=11, bold=True, color="111111")
    dash[cell].border = border

set_widths(dash, {
    "A": 22, "B": 18, "C": 22, "D": 22, "E": 22, "F": 18,
    "G": 22, "H": 18, "I": 22, "J": 22, "K": 22, "L": 18
})

# Charts
weekly_chart = BarChart()
weekly_chart.title = "Omzet Mingguan"
weekly_chart.y_axis.title = "Omzet"
weekly_chart.x_axis.title = "Minggu"
data = Reference(weekly, min_col=4, min_row=1, max_row=12)
cats = Reference(weekly, min_col=2, min_row=2, max_row=12)
weekly_chart.add_data(data, titles_from_data=True)
weekly_chart.set_categories(cats)
weekly_chart.height = 7
weekly_chart.width = 12
dash.add_chart(weekly_chart, "A24")

monthly_chart = LineChart()
monthly_chart.title = "Omzet Bulanan"
monthly_chart.y_axis.title = "Omzet"
monthly_chart.x_axis.title = "Bulan"
data2 = Reference(monthly, min_col=4, min_row=1, max_row=12)
cats2 = Reference(monthly, min_col=2, min_row=2, max_row=12)
monthly_chart.add_data(data2, titles_from_data=True)
monthly_chart.set_categories(cats2)
monthly_chart.height = 7
monthly_chart.width = 12
dash.add_chart(monthly_chart, "G24")


# Data validations
def add_list_validation(sheet, cell_range, formula):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    sheet.add_data_validation(dv)
    dv.add(cell_range)


add_list_validation(master, "B2:B401", "=ProdukList")
add_list_validation(master, "C2:C401", "=KategoriList")
add_list_validation(master, "G2:G401", "=DurasiList")
add_list_validation(master, "K2:K401", "=StatusStokList")
add_list_validation(master, "P2:P401", "=PICList")

add_list_validation(sales, "C2:C1001", "=TipePenjualanList")
add_list_validation(sales, "D2:D1001", "=NamaResellerList")
add_list_validation(sales, "F2:F1001", "=ProdukList")
add_list_validation(sales, "I2:I1001", "=DurasiList")
add_list_validation(sales, "M2:M1001", "=MetodeBayarList")
add_list_validation(sales, "N2:N1001", "=StatusBayarList")
add_list_validation(sales, "O2:O1001", "=PICList")
add_list_validation(sales, "P2:P1001", "=SumberOrderList")


# Conditional formatting
master.conditional_formatting.add("K2:K401", FormulaRule(formula=['K2="Ready"'], fill=green_fill))
master.conditional_formatting.add("K2:K401", FormulaRule(formula=['K2="Reserved"'], fill=yellow_fill))
master.conditional_formatting.add("K2:K401", FormulaRule(formula=['K2="Sold"'], fill=blue_fill))
master.conditional_formatting.add("K2:K401", FormulaRule(formula=['K2="In Use"'], fill=purple_fill))
master.conditional_formatting.add("K2:K401", FormulaRule(formula=['K2="Expired"'], fill=warn_fill))
master.conditional_formatting.add("S2:S401", FormulaRule(formula=['S2="Tidak Lengkap"'], fill=warn_fill))
master.conditional_formatting.add("D2:D401", FormulaRule(formula=['COUNTIF($D:$D,$D2)>1'], fill=yellow_fill))

sales.conditional_formatting.add("N2:N1001", FormulaRule(formula=['N2="Paid"'], fill=green_fill))
sales.conditional_formatting.add("N2:N1001", FormulaRule(formula=['N2="Pending"'], fill=yellow_fill))
sales.conditional_formatting.add("N2:N1001", FormulaRule(formula=['N2="Cancelled"'], fill=warn_fill))
sales.conditional_formatting.add("L2:L1001", CellIsRule(operator="lessThan", formula=["0"], fill=warn_fill))
sales.conditional_formatting.add("U2:U1001", FormulaRule(formula=['U2<>"OK"'], fill=warn_fill))
sales.conditional_formatting.add("C2:C1001", FormulaRule(formula=['C2="Direct"'], fill=blue_fill))
sales.conditional_formatting.add("C2:C1001", FormulaRule(formula=['C2="Reseller"'], fill=yellow_fill))


# General dark background
for sheet in wb.worksheets:
    for row in sheet.iter_rows():
        for cell in row:
            if cell.row > 1 and cell.column <= sheet.max_column and cell.fill == PatternFill():
                cell.fill = sub_fill
                cell.font = cell_font


wb.save(OUT_FILE)
print(str(OUT_FILE))
