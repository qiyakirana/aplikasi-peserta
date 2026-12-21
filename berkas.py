"""Template peserta, pembacaan file peserta, dan pembacaan Excel Monitoring."""
import io, re
from datetime import date, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from aturan import REGION, baca_pn, baca_region, kunci, rapikan

KOLOM = ["PN", "Nama", "Region", "Uker", "Orgeh"]
MAKS = 1000


def aman(v):
    """Teks yang diawali tanda rumus tidak boleh jadi rumus di Excel."""
    s = rapikan(v)
    return re.sub(r"^[=+\-@]+", "", s)


def template():
    w = Workbook(); s = w.active; s.title = "Peserta"; s.append(KOLOM)
    for c, lebar in zip("ABCDE", (14, 32, 26, 34, 34)):
        s.column_dimensions[c].width = lebar
        h = s[f"{c}1"]; h.font = Font(bold=True, color="FFFFFF"); h.fill = PatternFill("solid", fgColor="0857C3")
        h.alignment = Alignment(vertical="center")
    s.row_dimensions[1].height = 24; s.freeze_panes = "A2"
    for i in range(2, MAKS + 2): s.cell(i, 1).number_format = "@"
    r = w.create_sheet("Daftar Region")
    for x in REGION: r.append([x])
    r.column_dimensions["A"].width = 28
    d = DataValidation(type="list", formula1=f"='Daftar Region'!$A$1:$A${len(REGION)}", allow_blank=True, showErrorMessage=True,
                       errorTitle="Region", error="Pilih region dari daftar.")
    s.add_data_validation(d); d.add(f"C2:C{MAKS+1}")
    p = w.create_sheet("Petunjuk"); p.column_dimensions["A"].width = 95
    for x in ("Isi satu baris untuk satu peserta di sheet Peserta. Jangan ubah judul kolom.",
              "PN: 8 digit, tanpa spasi. Contoh: 00012345.",
              "Region: pilih dari daftar. Pekerja di luar Region 01–18 pilih 'Kantor Pusat / Lainnya'.",
              "Uker dan Orgeh: salin persis dari data kepegawaian. Beda ejaan akan dianggap beda.",
              f"Maksimal {MAKS} peserta per file."): p.append([x])
    b = io.BytesIO(); w.save(b); return b.getvalue()


def baca_peserta(f):
    """Mengembalikan (daftar valid, [masalah])."""
    try: w = load_workbook(f, read_only=True, data_only=True)
    except Exception: raise ValueError("File tidak bisa dibaca. Pastikan formatnya .xlsx dari template.")
    s = w["Peserta"] if "Peserta" in w.sheetnames else w.worksheets[0]
    baris = s.iter_rows(values_only=True); judul = [kunci(x) for x in next(baris, ())]
    kurang = [k for k in KOLOM if kunci(k) not in judul]
    if kurang: raise ValueError("Kolom tidak ditemukan: " + ", ".join(kurang) + ". Pakai template dari aplikasi.")
    ix = [judul.index(kunci(k)) for k in KOLOM]; ok, salah = [], []
    for n, r in enumerate(baris, 2):
        v = [r[i] if i < len(r) else None for i in ix]
        if not any(rapikan(x) for x in v): continue
        if len(ok) + len(salah) >= MAKS: raise ValueError(f"Maksimal {MAKS} peserta per file.")
        pn, reg = baca_pn(v[0]), baca_region(v[2]); nama, uker, orgeh = (aman(x)[:200] for x in (v[1], v[3], v[4]))
        m = [t for t, b in (("PN harus angka, maksimal 8 digit", not pn), ("Nama kosong", not nama),
             ("Region tidak dikenali", not reg), ("Uker kosong", not uker), ("Orgeh kosong", not orgeh)) if b]
        if m: salah.append({"Baris": n, "PN": rapikan(v[0]), "Nama": nama, "Yang perlu diperbaiki": ", ".join(m)})
        else: ok.append(dict(pn=pn, nama=nama, region=reg, uker=uker, orgeh=orgeh))
    return ok, salah


def _tgl(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    m = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", rapikan(v))
    try: return date(int(m[3]), int(m[2]), int(m[1])) if m else None
    except ValueError: return None


def baca_monitoring(f):
    """Baca sheet Input_<Academy> dari Excel Monitoring. Mengembalikan (program, dilewati)."""
    try: w = load_workbook(f, read_only=True, data_only=True)
    except Exception: raise ValueError("File tidak bisa dibaca. Pastikan formatnya .xlsx.")
    sheet = [n for n in w.sheetnames if re.fullmatch(r"input_[a-z]{3}", n.strip().lower())]
    if not sheet: raise ValueError("Sheet Input_<Academy> tidak ditemukan. Pakai Excel Monitoring Learning Calendar.")
    ok, lewat = [], []
    for n in sheet:
        kol = None
        for r in w[n].iter_rows(values_only=True):
            if kol is None:
                j = [kunci(x) for x in r]
                if "nama pendidikan" in j and "tgl mulai" in j: kol = {k: i for i, k in reversed(list(enumerate(j)))}
                continue
            g = lambda k: r[kol[k]] if k in kol and kol[k] < len(r) else None
            nama = aman(g("nama pendidikan"))
            if not nama: continue
            a, b = _tgl(g("tgl mulai")), _tgl(g("tgl selesai"))
            if not a or (b and b < a): lewat.append({"ID": rapikan(g("id")), "Pendidikan": nama, "Tanggal di Excel": rapikan(g("tgl mulai")) or "kosong"}); continue
            pic = aman(g("lio pic")); lok = aman(g("tempat"))
            ok.append(dict(kode=rapikan(g("id"))[:40], nama=nama[:400], academy=n.strip()[-3:].upper(), mulai=a, selesai=b or a, lokasi=lok[:300], pic=pic[:200]))
    if not ok: raise ValueError("Tidak ada program dengan tanggal lengkap di file ini.")
    return ok, lewat


def excel(rows, nama="Data"):
    w = Workbook(); s = w.active; s.title = nama
    if rows:
        s.append(list(rows[0]))
        for r in rows: s.append([x if isinstance(x, (int, date)) else aman(x) for x in r.values()])
        for c in s[1]: c.font = Font(bold=True)
        for c in s.columns: s.column_dimensions[c[0].column_letter].width = min(50, max(len(str(x.value or "")) for x in c) + 2)
        s.freeze_panes = "A2"; s.auto_filter.ref = s.dimensions
    b = io.BytesIO(); w.save(b); return b.getvalue()
