"""Template peserta, pembacaan file peserta, dan pembacaan Excel Monitoring."""
import io, re
from datetime import date, datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from aturan import REGION, baca_pn, baca_region, kunci, rapikan

# judul di Excel -> nama data. Urutannya sama dengan sheet Detail Peserta; Orgeh dipakai untuk aturan satu tim.
KOLOM = {"Kelompok": "kelompok", "Peran": "peran", "Nama": "nama", "PN": "pn", "Asal": "asal", "Regional": "region",
         "Unit Kerja": "uker", "Corporate Title": "corporate_title", "JG/PG": "jgpg", "JK": "jk", "Status Kota": "status_kota", "Orgeh": "orgeh"}
WAJIB = ("Nama", "PN", "Regional", "Unit Kerja")
MAKS = 1000


def aman(v):
    """Teks yang diawali tanda rumus tidak boleh jadi rumus di Excel."""
    s = rapikan(v)
    return re.sub(r"^[=+\-@]+", "", s)


def lembar_peserta(rows, judul, petunjuk=False):
    w = Workbook(); s = w.active; s.title = "Peserta"
    f = lambda **k: Font(name="Aptos Narrow", size=11, **k)
    s.merge_cells("A1:M1"); s["A1"] = "DETAIL PESERTA"; s["A1"].font = Font(name="Aptos Narrow", size=14, bold=True, color="FFFFFF")
    s["A1"].fill = PatternFill("solid", fgColor="0857C3"); s["A1"].alignment = Alignment(horizontal="center", vertical="center")
    s.merge_cells("A2:M2"); s["A2"] = aman(judul); s["A2"].font = f(bold=True, color="0857C3"); s["A2"].fill = PatternFill("solid", fgColor="E3F4FB")
    s.row_dimensions[1].height = 26; s.row_dimensions[2].height = 18; s.row_dimensions[4].height = 20
    for i, (h, l) in enumerate(zip(["No", *KOLOM], (6, 11, 34, 28, 13, 18, 28, 30, 24, 14, 7, 14, 30)), 1):
        c = s.cell(4, i, h); c.font = f(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="307FE2")
        c.alignment = Alignment(horizontal="center", vertical="center"); s.column_dimensions[c.column_letter].width = l
    s.freeze_panes = "E5"
    for n, r in enumerate(rows, 1):
        for i, v in enumerate([n, *(aman(r.get(x)) for x in KOLOM.values())], 1): s.cell(n + 4, i, v).font = f()
    if petunjuk:
        for n in range(1, MAKS + 1): s.cell(n + 4, 1, n).font = f(color="7F7F7F"); s.cell(n + 4, 5).number_format = "@"
        r = w.create_sheet("Daftar Region")
        for x in REGION: r.append([x])
        r.column_dimensions["A"].width = 28; akhir = MAKS + 4
        for kol, rumus, keras in (("G", f"='Daftar Region'!$A$1:$A${len(REGION)}", False), ("K", '"L,P"', True), ("L", '"Dalam Kota,Luar Kota"', True)):
            d = DataValidation(type="list", formula1=rumus, allow_blank=True, showErrorMessage=keras, errorTitle="Pilih dari daftar", error="Pilih salah satu isi daftar.")
            s.add_data_validation(d); d.add(f"{kol}5:{kol}{akhir}")
        p = w.create_sheet("Petunjuk"); p.column_dimensions["A"].width = 105
        for x in ("Isi mulai baris 5 di sheet Peserta, satu baris satu peserta. Jangan ubah judul kolom.",
                  "Wajib diisi: Nama, PN, Regional, Unit Kerja. Kolom lain dipakai untuk dashboard.",
                  "PN: angka saja, maksimal 8 digit. Nol di depan boleh tidak ditulis.",
                  "Regional: pilih dari daftar. Di luar Region 01-18 boleh diketik, misalnya Audit Intern.",
                  "JK: L atau P. Status Kota: Dalam Kota atau Luar Kota.",
                  "Orgeh: dipakai untuk mengecek dua orang dari tim yang sama. Kalau kosong, aplikasi memakai unit kerja dan peran, lalu meminta konfirmasi.",
                  f"Maksimal {MAKS} peserta per file."): p.append([x])
    b = io.BytesIO(); w.save(b); return b.getvalue()


def template(judul="Nama pendidikan"):
    return lembar_peserta([], judul, petunjuk=True)


def buka(f):
    """Cari semua sheet yang punya judul kolom peserta. Mengembalikan {nama sheet: (baris judul, posisi kolom)}."""
    try: w = load_workbook(f, read_only=True, data_only=True)
    except Exception: raise ValueError("File tidak bisa dibaca. Pastikan formatnya .xlsx dari template.")
    ketemu, kurang = {}, None
    for s in w.worksheets:
        for n, r in enumerate(s.iter_rows(max_row=15, values_only=True), 1):
            j = [kunci(x) for x in r]
            if "pn" in j and "nama" in j:
                x = [k for k in WAJIB if kunci(k) not in j]
                if x: kurang = x
                else: ketemu[s.title] = (n, {d: j.index(kunci(k)) for k, d in KOLOM.items() if kunci(k) in j})
                break
    if not ketemu:
        raise ValueError("Kolom tidak ditemukan: " + ", ".join(kurang or WAJIB) + ". Pakai template dari aplikasi.")
    return w, ketemu


def baca_peserta(f, sheet=None):
    """Mengembalikan (daftar valid, [masalah])."""
    w, ada = buka(f); sheet = sheet or next(iter(ada)); n0, ix = ada[sheet]; ok, salah = [], []
    for n, r in enumerate(w[sheet].iter_rows(min_row=n0 + 1, values_only=True), n0 + 1):
        v = {k: r[i] if i < len(r) else None for k, i in ix.items()}
        if not any(rapikan(x) for x in v.values()): continue
        if len(ok) + len(salah) >= MAKS: raise ValueError(f"Maksimal {MAKS} peserta per file.")
        d = {x: aman(v.get(x))[:200] for x in KOLOM.values()}; d, m = rapikan_peserta({**d, "pn": v.get("pn"), "region": v.get("region")})
        if m: salah.append({"Baris": n, "PN": rapikan(v.get("pn")), "Nama": d["nama"], "Yang perlu diperbaiki": ", ".join(m)})
        else: ok.append(d)
    return ok, salah


def rapikan_peserta(d):
    """Dipakai untuk upload dan input manual. Mengembalikan (data rapi, [masalah])."""
    d = {**d, "pn": baca_pn(d.get("pn")), "region": aman(baca_region(d.get("region"))) or None}
    jk = {"l": "L", "p": "P", "laki laki": "L", "laki": "L", "perempuan": "P", "": ""}.get(kunci(d.get("jk")))
    kota = {"dalam kota": "Dalam Kota", "luar kota": "Luar Kota", "": ""}.get(kunci(d.get("status_kota")))
    m = [t for t, b in (("PN harus angka, maksimal 8 digit", not d["pn"]), ("Nama kosong", not d["nama"]),
         ("Regional kosong atau nomornya salah", not d["region"]), ("Unit Kerja kosong", not d["uker"]),
         ("JK harus L atau P", jk is None), ("Status Kota harus Dalam Kota atau Luar Kota", kota is None)) if b]
    return {**d, "jk": jk, "status_kota": kota}, m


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
