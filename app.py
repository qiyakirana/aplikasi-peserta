import os
from datetime import date, timedelta
import pandas as pd
import streamlit as st
import berkas, data
import tampilan as tp
from aturan import AMAN, DITOLAK, KONFIRMASI, REGION, cek_daftar

st.set_page_config(page_title="Input Peserta Pendidikan", layout="wide")
try:  # cadangan bila .streamlit/config.toml tidak ikut ter-upload
    from streamlit import config
    if config.get_option("theme.primaryColor") != tp.TUA:
        for k, v in tp.TEMA.items(): config.set_option(f"theme.{k}", v)
        st.rerun()
except (ImportError, RuntimeError): pass
st.html(tp.CSS)
DI_AZURE = bool(os.getenv("WEBSITE_SITE_NAME"))
ADMIN = {x.strip().lower() for x in os.getenv("ADMIN_EMAIL", "").split(",") if x.strip()}


@st.cache_resource
def mulai(versi):
    data.siapkan(); return versi


def pengguna():
    if DI_AZURE:  # diisi oleh login Microsoft di App Service, tidak bisa diketik pengguna
        email = st.context.headers.get("X-MS-CLIENT-PRINCIPAL-NAME", "").strip().lower()
        # tanpa Authentication, header ini bisa dipalsukan, jadi aplikasi sengaja dikunci
        if not email or os.getenv("WEBSITE_AUTH_ENABLED", "").lower() != "true":
            st.error("Login Microsoft belum aktif. Nyalakan Authentication di App Service dulu."); st.stop()
        return email, email in ADMIN
    st.sidebar.warning("Mode percobaan. Pakai data karangan saja.")
    nama = st.sidebar.text_input("Nama penginput", "Penguji").strip()
    if not nama: st.info("Isi nama penginput dulu."); st.stop()
    return nama, True


def tabel(rows, **k):
    df = pd.DataFrame(rows)
    st.dataframe(df.style.map(lambda x: tp.STATUS.get(x, ""), subset=["Status"]) if "Status" in df else df, hide_index=True, width="stretch",
                 column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in ("Mulai", "Selesai", "Tanggal") if c in df}
                 | ({"Keterangan": st.column_config.TextColumn(width="large")} if "Keterangan" in df else {}), **k)


def label(p):
    return f"{p['nama']} · {p['mulai']:%d/%m/%Y}–{p['selesai']:%d/%m/%Y} · {p['academy']} ({p['kode']})"


def hal_dashboard():
    prog, semua = data.semua_program(), data.semua_peserta()
    ada = {r["program_id"] for r in semua}
    st.html(tp.banner("Dashboard Peserta Pendidikan", "BRI Corporate University",
                      (("Total peserta", len(semua)), ("Pendidikan berisi peserta", len(ada)), ("Input terakhir", f"{x[8:10]}/{x[5:7]}/{x[:4]} {x[11:]}" if (x := max((r["input_pada"] for r in semua), default="")) else "–"))))
    a, b, c, d = st.columns([3, 2, 2, 3])
    fp = a.multiselect("Pendidikan", [p["id"] for p in prog if p["id"] in ada], format_func={p["id"]: p["nama"] for p in prog}.get, placeholder="Semua pendidikan")
    fr = b.multiselect("Regional", sorted({r["region"] for r in semua}), placeholder="Semua regional")
    fk = c.selectbox("Status Kota", ["Semua", "Dalam Kota", "Luar Kota"])
    q = d.text_input("Cari nama, PN, unit kerja, atau peran").lower().strip()
    rows = [r for r in semua if (not fp or r["program_id"] in fp) and (not fr or r["region"] in fr) and (fk == "Semua" or r["status_kota"] == fk)
            and q in " ".join(str(r[x] or "") for x in ("nama", "pn", "uker", "peran", "program")).lower()]
    hit = lambda k, v: sum(r[k] == v for r in rows)
    st.html(tp.kpi((("Total Peserta", len(rows)), ("Pendidikan", len({r["program_id"] for r in rows})), ("Dalam Kota", hit("status_kota", "Dalam Kota")),
                    ("Luar Kota", hit("status_kota", "Luar Kota")), ("Laki-laki", hit("jk", "L")), ("Perempuan", hit("jk", "P")))))

    st.subheader("Kalender Pendidikan")
    jml = {}
    for r in rows: jml[r["program_id"]] = jml.get(r["program_id"], 0) + 1
    saring = bool(fp or fr or q or fk != "Semua")
    tampil = [p for p in prog if p["id"] in jml] if saring else prog
    ini = date.today().replace(day=1)
    bln = sorted({ini} | {date(y, m, 1) for p in tampil for y in range(p["mulai"].year, p["selesai"].year + 1) for m in range(1, 13)
                          if p["mulai"].replace(day=1) <= date(y, m, 1) <= p["selesai"]})
    awal = min([p["mulai"].replace(day=1) for p in tampil if p["id"] in jml and p["selesai"] >= date.today()], default=ini)
    x, y = st.columns([2, 5])
    b = x.selectbox("Bulan", bln, index=bln.index(awal), format_func=lambda t: f"{tp.BULAN[t.month - 1]} {t.year}")
    y.caption("Angka dalam kurung adalah jumlah peserta yang sudah diinput." + (" Hanya menampilkan pendidikan sesuai filter." if saring else ""))
    st.html(tp.kalender(b.year, b.month, tampil, jml))

    st.subheader("Komposisi Peserta")
    if not rows: st.info("Belum ada peserta yang cocok." if semua else "Belum ada peserta. Input dulu di halaman Input peserta."); return
    st.html("<div class='gh'>" + "".join(tp.batang(j, [r[k] for r in rows]) for j, k in (("Peserta per Regional", "region"), ("Peserta per Peran", "peran"),
            ("Peserta per Corporate Title", "corporate_title"), ("Peserta per JG/PG", "jgpg"), ("Peserta per Kelompok", "kelompok"), ("Peserta per Asal", "asal"))) + "</div>")

    st.subheader("Daftar Peserta")
    tabel([{"No": i, **{j: r[k] or "" for j, k in berkas.KOLOM.items() if k != "orgeh"}, "Pendidikan": r["program"]} for i, r in enumerate(rows, 1)])
    st.download_button("Download Excel", berkas.lembar_peserta(rows, "Dashboard Peserta, sesuai filter"), "Daftar Peserta.xlsx")


def hal_peserta():
    st.html(tp.banner("Input peserta", "Upload template atau ketik satu per satu"))
    prog = data.semua_program()
    if not prog: st.info("Belum ada pendidikan. Upload Excel Monitoring di halaman Pendidikan dulu."); return
    if st.session_state.get("pesan"): st.success(st.session_state.pop("pesan"))
    lama = st.checkbox("Tampilkan pendidikan yang sudah selesai", help="Untuk mengisi riwayat peserta 30 hari terakhir.")
    pilih = {p["id"]: p for p in prog if lama or p["selesai"] >= date.today()}
    if not pilih: st.info("Tidak ada pendidikan yang akan datang."); return
    pid = st.selectbox("Pendidikan", list(pilih), format_func=lambda i: label(pilih[i]))
    v = st.session_state.setdefault("versi", 0)
    t1, t2 = st.tabs(["Upload template", "Ketik satu peserta"])
    calon, salah = [], []
    with t1:
        st.download_button("Download template", berkas.template(pilih[pid]["nama"]), "Template Peserta.xlsx")
        f = st.file_uploader("Template yang sudah diisi (.xlsx)", type="xlsx", key=f"f{v}")
        if f:
            try:
                sh = list(berkas.buka(f)[1])
                pilihan = st.selectbox("Sheet peserta", sh, key=f"s{v}") if len(sh) > 1 else sh[0]
                calon, salah = berkas.baca_peserta(f, pilihan)
            except ValueError as e: st.error(str(e)); return
    with t2, st.form(f"satu{v}"):
        a, b, c = st.columns(3)
        d = {"pn": a.text_input("PN *"), "nama": b.text_input("Nama *"), "jk": c.selectbox("JK", ["", "L", "P"]),
             "region": a.selectbox("Regional *", REGION, index=None, accept_new_options=True, placeholder="Pilih atau ketik"),
             "uker": b.text_input("Unit Kerja *"), "orgeh": c.text_input("Orgeh", help="Untuk mengecek dua orang dari tim yang sama."),
             "kelompok": a.text_input("Kelompok"), "peran": b.text_input("Peran"), "asal": c.text_input("Asal"),
             "corporate_title": a.text_input("Corporate Title"), "jgpg": b.text_input("JG/PG"), "status_kota": c.selectbox("Status Kota", ["", "Dalam Kota", "Luar Kota"])}
        if st.form_submit_button("Cek peserta"):
            d, m = berkas.rapikan_peserta({k: x if k in ("pn", "region") else berkas.aman(x)[:200] for k, x in d.items()})
            if m: st.error("Perbaiki dulu: " + ", ".join(m) + ".")
            else: st.session_state["satu"] = (v, d)
    if not f and st.session_state.get("satu", (None,))[0] == v: calon = [st.session_state["satu"][1]]
    if salah: st.warning(f"{len(salah)} baris belum bisa dicek. Perbaiki di file lalu upload lagi."); tabel(salah)
    if not calon: return

    hasil = cek_daftar(calon, pilih[pid], data.semua_peserta())
    n = {s: sum(h["status"] == s for h in hasil) for s in (AMAN, KONFIRMASI, DITOLAK)}
    st.subheader("Hasil pengecekan")
    for k, s in zip(st.columns(3), n): k.metric(s, n[s])
    tabel([{"Status": h["status"], "PN": h["pn"], "Nama": h["nama"], "Keterangan": "; ".join(h["alasan"]) or "–",
            "Regional": h["region"], "Unit Kerja": h["uker"], "Peran": h["peran"], "Orgeh": h["orgeh"]} for h in hasil])
    setuju = {}
    if n[KONFIRMASI]:
        st.markdown("**Perlu konfirmasi.** Centang dan tulis alasannya kalau tetap mau dimasukkan.")
        semua = ""
        if n[KONFIRMASI] > 1 and st.checkbox(f"Konfirmasi semua ({n[KONFIRMASI]} peserta) dengan alasan yang sama", key=f"ks{v}-{pid}"):
            semua = st.text_input("Alasan untuk semua", key=f"as{v}-{pid}")
            setuju = {h["pn"]: semua for h in hasil if h["status"] == KONFIRMASI}
        for i, h in enumerate(hasil):
            if h["status"] == KONFIRMASI and h["pn"] not in setuju:
                a, b = st.columns([2, 3]); ok = a.checkbox(f"{h['pn']} · {h['nama']}", key=f"k{v}-{pid}-{h['pn']}-{i}")
                al = b.text_input("Alasan", key=f"a{v}-{pid}-{h['pn']}-{i}", placeholder="Alasan tetap diikutkan", label_visibility="collapsed")
                if ok: setuju[h["pn"]] = al
    if any(not a.strip() for a in setuju.values()): st.warning("Tulis alasan untuk setiap peserta yang dicentang."); return
    jml = n[AMAN] + len(setuju)
    if not jml: st.info("Belum ada peserta yang bisa disimpan."); return
    if st.button(f"Simpan {jml} peserta", type="primary"):
        akhir = data.simpan_peserta(pid, calon, setuju, SIAPA)
        m = sum(h["masuk"] for h in akhir); st.session_state["pesan"] = f"{m} peserta tersimpan, {len(akhir)-m} tidak dimasukkan. Lihat halaman Hasil dan warning."
        st.session_state["versi"] += 1; st.session_state.pop("satu", None); st.rerun()


def hal_ruangan():
    st.html(tp.banner("Booking ruangan", "Satu ruangan, satu kegiatan per hari"))
    with st.form("b", clear_on_submit=False):
        ada = sorted({b["ruangan"] for b in data.semua_booking()})
        r = st.selectbox("Ruangan", ada, index=None, accept_new_options=True, key="ruangan", placeholder="Pilih, atau ketik nama ruangan baru")
        a, b = st.columns(2); d1 = a.date_input("Tanggal mulai", format="DD/MM/YYYY"); d2 = b.date_input("Tanggal selesai", format="DD/MM/YYYY")
        k = st.text_input("Keperluan", placeholder="Nama pendidikan atau kegiatan")
        if st.form_submit_button("Cek dan booking", type="primary"):
            r, k = berkas.aman(r), berkas.aman(k)
            if not r or not k: st.error("Isi ruangan dan keperluan.")
            elif d2 < d1 or (d2 - d1).days > 120: st.error("Periksa tanggalnya. Selesai tidak boleh sebelum mulai, dan maksimal 120 hari.")
            else:
                x = data.simpan_booking(r[:200], [d1 + timedelta(i) for i in range((d2 - d1).days + 1)], k[:400], SIAPA)
                if x: st.error(f"{r} sudah dibooking: " + "; ".join(f"{y['tanggal']:%d/%m/%Y} untuk {y['keperluan']} ({y['input_oleh']})" for y in x))
                else: st.success(f"{r} berhasil dibooking.")
    rows = data.semua_booking()
    if rows:
        tabel([{"Ruangan": x["ruangan"], "Tanggal": x["tanggal"], "Keperluan": x["keperluan"], "Input oleh": x["input_oleh"]} for x in rows])
        batal("booking", {x["id"]: f"{x['ruangan']} · {x['tanggal']:%d/%m/%Y} · {x['keperluan']}" for x in rows if IS_ADMIN or x["input_oleh"] == SIAPA})


def batal(jenis, opsi):
    if not opsi: return
    with st.expander("Hapus data"):
        i = st.selectbox("Data yang dihapus", list(opsi), format_func=opsi.get, index=None, key=f"h{jenis}", placeholder="Pilih data")
        if i and st.button("Hapus permanen", key=f"hb{jenis}"): data.hapus(jenis, i, SIAPA, IS_ADMIN); st.rerun()


def hal_hasil():
    st.html(tp.banner("Hasil dan warning", "Semua input dari semua orang"))
    rows = data.audit(data.semua_peserta())
    n = {s: sum(r["status"] == s for r in rows) for s in (AMAN, KONFIRMASI, DITOLAK)}
    for k, (j, x) in zip(st.columns(4), (("Peserta", len(rows)), ("Aman", n[AMAN]), ("Jeda ≤ 30 hari", n[KONFIRMASI]), ("Bentrok", n[DITOLAK]))): k.metric(j, x)
    if n[DITOLAK]: st.error("Ada peserta tersimpan yang sekarang bentrok, biasanya karena jadwal pendidikan berubah. Lihat status merah di tabel.")
    t1, t2 = st.tabs(["Peserta", "Riwayat warning"])
    with t1:
        if not rows: st.info("Belum ada peserta.")
        else:
            nama = {DITOLAK: "Bentrok", KONFIRMASI: "Jeda ≤ 30 hari"}
            a, b, c = st.columns([3, 2, 2]); q = a.text_input("Cari PN, nama, unit kerja, atau pendidikan").lower()
            s = b.multiselect("Status", [AMAN, KONFIRMASI, DITOLAK], format_func=lambda x: nama.get(x, x)); g = c.multiselect("Regional", sorted({r["region"] for r in rows}))
            t = [r for r in rows if (not s or r["status"] in s) and (not g or r["region"] in g) and
                 q in " ".join((r["pn"], r["nama"], r["uker"], r["orgeh"], r["program"])).lower()]
            out = [{"Status": nama.get(r["status"], r["status"]), "PN": r["pn"], "Nama": r["nama"], "Pendidikan": r["program"], "Mulai": r["mulai"], "Selesai": r["selesai"],
                    "Keterangan": "; ".join(r["alasan"]) or "–", "Alasan konfirmasi": r["alasan_konfirmasi"] or "", "Regional": r["region"], "Unit Kerja": r["uker"],
                    "Peran": r["peran"] or "", "Orgeh": r["orgeh"], "Input oleh": r["input_oleh"], "Waktu input": r["input_pada"]} for r in t]
            if out:
                tabel(out)
                st.download_button("Download Excel", berkas.excel(out, "Peserta"), "Hasil Peserta.xlsx")
            else: st.info("Tidak ada yang cocok dengan filter.")
            batal("peserta", {r["id"]: f"{r['pn']} · {r['nama']} · {r['program']}" for r in t if IS_ADMIN or r["input_oleh"] == SIAPA})
    with t2:
        c = data.semua_catatan()
        if c: tabel([{"Waktu": x["pada"], "Oleh": x["oleh"], "Status": x["jenis"], "Keterangan": x["isi"]} for x in c])
        else: st.info("Belum ada riwayat.")


def hal_program():
    st.html(tp.banner("Pendidikan", "Daftar dari Excel Monitoring"))
    if IS_ADMIN:
        f = st.file_uploader("Excel Monitoring Learning Calendar (.xlsx)", type="xlsx")
        if f and st.button("Perbarui daftar pendidikan", type="primary"):
            try:
                with st.spinner("Membaca Excel…"): d, lewat = berkas.baca_monitoring(f)
                baru, ubah, hilang = data.simpan_program(d, SIAPA)
                st.success(f"{len(d)} pendidikan terbaca: {baru} baru, {ubah} berubah.")
                if lewat: st.warning(f"{len(lewat)} pendidikan dilewati karena tanggalnya belum lengkap."); tabel(lewat)
                if hilang: st.warning(f"{len(hilang)} pendidikan lama tidak ada di file ini. Datanya tetap disimpan: " + "; ".join(hilang[:20]))
            except ValueError as e: st.error(str(e))
    p = data.semua_program()
    if p: tabel([{"ID": x["kode"], "Pendidikan": x["nama"], "Academy": x["academy"], "Mulai": x["mulai"], "Selesai": x["selesai"], "Lokasi": x["lokasi"], "PIC": x["pic"]} for x in p])
    else: st.info("Belum ada pendidikan." + ("" if IS_ADMIN else " Minta admin upload Excel Monitoring."))


mulai(2)
SIAPA, IS_ADMIN = pengguna()
st.sidebar.caption(f"Masuk sebagai {SIAPA}" + (" (admin)" if IS_ADMIN and DI_AZURE else ""))
st.navigation([st.Page(hal_dashboard, title="Dashboard", default=True), st.Page(hal_peserta, title="Input peserta"), st.Page(hal_ruangan, title="Booking ruangan"),
               st.Page(hal_hasil, title="Hasil dan warning"), st.Page(hal_program, title="Pendidikan")]).run()
