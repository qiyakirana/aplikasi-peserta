import os
from datetime import date, timedelta
import pandas as pd
import streamlit as st
import berkas, data
from aturan import AMAN, DITOLAK, KONFIRMASI, REGION, baca_pn, cek_daftar

st.set_page_config(page_title="Input Peserta Pendidikan", layout="wide")
DI_AZURE = bool(os.getenv("WEBSITE_SITE_NAME"))
ADMIN = {x.strip().lower() for x in os.getenv("ADMIN_EMAIL", "").split(",") if x.strip()}


@st.cache_resource
def mulai():
    data.siapkan(); return True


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


def warna(s):
    return {AMAN: "background-color:#DDF3E4;color:#14532D", KONFIRMASI: "background-color:#FFF0C7;color:#6B4300",
            DITOLAK: "background-color:#FBDDDA;color:#7F1D1D",
            "Jeda ≤ 30 hari": "background-color:#FFF0C7;color:#6B4300", "Bentrok": "background-color:#FBDDDA;color:#7F1D1D"}.get(s, "")


def tabel(rows, **k):
    df = pd.DataFrame(rows)
    st.dataframe(df.style.map(warna, subset=["Status"]) if "Status" in df else df, hide_index=True, width="stretch",
                 column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in ("Mulai", "Selesai", "Tanggal") if c in df}, **k)


def label(p):
    return f"{p['nama']} · {p['mulai']:%d/%m/%Y}–{p['selesai']:%d/%m/%Y} · {p['academy']} ({p['kode']})"


def hal_peserta():
    st.title("Input peserta")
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
        st.download_button("Download template", berkas.template(), "Template Peserta.xlsx")
        f = st.file_uploader("Template yang sudah diisi (.xlsx)", type="xlsx", key=f"f{v}")
        if f:
            try: calon, salah = berkas.baca_peserta(f)
            except ValueError as e: st.error(str(e)); return
    with t2, st.form(f"satu{v}"):
        a, b = st.columns(2)
        pn, nama = a.text_input("PN"), b.text_input("Nama"); reg = a.selectbox("Region", REGION, index=None, placeholder="Pilih region")
        uker, orgeh = b.text_input("Uker"), a.text_input("Orgeh")
        if st.form_submit_button("Cek peserta"):
            x = baca_pn(pn)
            if not x: st.error("PN harus angka, maksimal 8 digit.")
            elif not all((nama.strip(), reg, uker.strip(), orgeh.strip())): st.error("Lengkapi nama, region, uker, dan orgeh.")
            else: st.session_state["satu"] = (v, dict(pn=x, nama=berkas.aman(nama), region=reg, uker=berkas.aman(uker), orgeh=berkas.aman(orgeh)))
    if not f and st.session_state.get("satu", (None,))[0] == v: calon = [st.session_state["satu"][1]]
    if salah: st.warning(f"{len(salah)} baris belum bisa dicek. Perbaiki di file lalu upload lagi."); tabel(salah)
    if not calon: return

    hasil = cek_daftar(calon, pilih[pid], data.semua_peserta())
    n = {s: sum(h["status"] == s for h in hasil) for s in (AMAN, KONFIRMASI, DITOLAK)}
    st.subheader("Hasil pengecekan")
    for k, s in zip(st.columns(3), n): k.metric(s, n[s])
    tabel([{"Status": h["status"], "PN": h["pn"], "Nama": h["nama"], "Keterangan": "; ".join(h["alasan"]) or "–",
            "Region": h["region"], "Uker": h["uker"], "Orgeh": h["orgeh"]} for h in hasil])
    setuju = {}
    if n[KONFIRMASI]:
        st.markdown("**Perlu konfirmasi.** Centang dan tulis alasannya kalau tetap mau dimasukkan.")
        for i, h in enumerate(hasil):
            if h["status"] == KONFIRMASI:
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
    st.title("Booking ruangan")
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
    st.title("Hasil dan warning")
    rows = data.audit(data.semua_peserta())
    n = {s: sum(r["status"] == s for r in rows) for s in (AMAN, KONFIRMASI, DITOLAK)}
    for k, (j, x) in zip(st.columns(4), (("Peserta", len(rows)), ("Aman", n[AMAN]), ("Jeda ≤ 30 hari", n[KONFIRMASI]), ("Bentrok", n[DITOLAK]))): k.metric(j, x)
    if n[DITOLAK]: st.error("Ada peserta tersimpan yang sekarang bentrok, biasanya karena jadwal pendidikan berubah. Lihat status merah di tabel.")
    t1, t2 = st.tabs(["Peserta", "Riwayat warning"])
    with t1:
        if not rows: st.info("Belum ada peserta.")
        else:
            nama = {DITOLAK: "Bentrok", KONFIRMASI: "Jeda ≤ 30 hari"}
            a, b, c = st.columns([3, 2, 2]); q = a.text_input("Cari PN, nama, uker, atau pendidikan").lower()
            s = b.multiselect("Status", [AMAN, KONFIRMASI, DITOLAK], format_func=lambda x: nama.get(x, x)); g = c.multiselect("Region", REGION)
            t = [r for r in rows if (not s or r["status"] in s) and (not g or r["region"] in g) and
                 q in " ".join((r["pn"], r["nama"], r["uker"], r["orgeh"], r["program"])).lower()]
            out = [{"Status": nama.get(r["status"], r["status"]), "PN": r["pn"], "Nama": r["nama"], "Pendidikan": r["program"], "Mulai": r["mulai"], "Selesai": r["selesai"],
                    "Keterangan": "; ".join(r["alasan"]) or "–", "Alasan konfirmasi": r["alasan_konfirmasi"] or "", "Region": r["region"], "Uker": r["uker"],
                    "Orgeh": r["orgeh"], "Input oleh": r["input_oleh"], "Waktu input": r["input_pada"]} for r in t]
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
    st.title("Pendidikan")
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


mulai()
SIAPA, IS_ADMIN = pengguna()
st.sidebar.caption(f"Masuk sebagai {SIAPA}" + (" (admin)" if IS_ADMIN and DI_AZURE else ""))
st.navigation([st.Page(hal_peserta, title="Input peserta", default=True), st.Page(hal_ruangan, title="Booking ruangan"),
               st.Page(hal_hasil, title="Hasil dan warning"), st.Page(hal_program, title="Pendidikan")]).run()
