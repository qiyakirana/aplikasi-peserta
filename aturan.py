"""Aturan pengecekan peserta. Ubah angka/saklar di bagian ini kalau kebijakan berubah."""
import re
from datetime import date

JEDA_HARI = 30                 # selesai pendidikan dalam 30 hari terakhir -> perlu konfirmasi
REGION_BERATURAN = range(1, 19)  # aturan uker + tim berlaku untuk Region 01-18

KOTA = ["Medan", "Pekanbaru", "Padang", "Palembang", "Bandar Lampung", "Jakarta 1", "Jakarta 2", "Jakarta 3",
        "Bandung", "Semarang", "Yogyakarta", "Surabaya", "Malang", "Banjarmasin", "Makassar", "Manado", "Denpasar", "Jayapura"]
REGION = [f"Region {i:02d} {k}" for i, k in enumerate(KOTA, 1)]

SATU_FILE = "__file__"
AMAN, KONFIRMASI, DITOLAK = "Aman", "Perlu konfirmasi", "Ditolak"


def rapikan(v):
    return re.sub(r"\s+", " ", "" if v is None else str(v)).strip()


def kunci(v):
    """Kunci pembanding: huruf kecil, tanpa tanda baca."""
    return re.sub(r"[^a-z0-9]+", " ", rapikan(v).lower()).strip()


def baca_pn(v):
    """PN jadi 8 digit. Nol di depan yang hilang di Excel dikembalikan. None bila tidak valid."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = rapikan(v)
    return s.zfill(8) if re.fullmatch(r"\d{1,8}", s) and int(s) > 0 else None


def baca_region(v):
    """Nama region baku. Selain Region 01-18 (mis. Audit Intern) dipakai apa adanya. None bila kosong/nomornya salah."""
    k = kunci(v)
    m = re.match(r"^(?:ro|region|regional|regional office)?\s*0*(\d{1,2})(?!\d)", k)
    if m:
        return REGION[int(m[1]) - 1] if 1 <= int(m[1]) <= 18 else None
    k = re.sub(r"^(ro|regional office|regional|region)\s+", "", k)
    for nama, kota in zip(REGION, KOTA):
        if k == kota.lower(): return nama
    return rapikan(v)[:60] or None


def nomor_region(region):
    m = re.match(r"^Region (\d{2})\b", region or "")
    return int(m[1]) if m else None


def bertabrakan(a, b):
    return a["mulai"] <= b["selesai"] and b["mulai"] <= a["selesai"]


def tgl(d: date):
    return f"{d:%d/%m/%Y}"


def cek_peserta(calon, program, terdaftar):
    """calon: dict pn, nama, region, uker, orgeh. terdaftar: peserta lain, tiap baris memuat
    data program (program_id, program, mulai, selesai) dan input_oleh.
    Mengembalikan (status, [alasan])."""
    tolak, konfirmasi = [], []
    for t in terdaftar:
        siapa = t.get("input_oleh")
        oleh = "" if not siapa else " (baris lain di file ini)" if siapa == SATU_FILE else f" (diinput {siapa})"
        if t["pn"] == calon["pn"]:
            if t["program_id"] == program["id"]:
                tolak.append(f"PN sudah terdaftar di pendidikan ini{oleh}")
                continue
            if bertabrakan(t, program):
                tolak.append(f"Bentrok dengan {t['program']}, {tgl(t['mulai'])}–{tgl(t['selesai'])}{oleh}")
                continue
            sesudah = (program["mulai"] - t["selesai"]).days
            sebelum = (t["mulai"] - program["selesai"]).days
            if 0 < sesudah <= JEDA_HARI:
                konfirmasi.append(f"Baru selesai {t['program']} {sesudah} hari sebelumnya{oleh}")
            elif 0 < sebelum <= JEDA_HARI:
                konfirmasi.append(f"Sudah terdaftar di {t['program']}, mulai {sebelum} hari sesudahnya{oleh}")
        elif (t["program_id"] == program["id"]
              and nomor_region(calon["region"]) in REGION_BERATURAN
              and calon["region"] == t["region"]
              and kunci(calon["uker"]) == kunci(t["uker"])):
            if kunci(calon["orgeh"]) and kunci(t["orgeh"]):
                if kunci(calon["orgeh"]) == kunci(t["orgeh"]):
                    tolak.append(f"Satu unit kerja dan tim dengan {t['nama']} (PN {t['pn']}){oleh}")
            elif kunci(calon.get("peran")) and kunci(calon.get("peran")) == kunci(t.get("peran")):
                konfirmasi.append(f"Mungkin satu tim dengan {t['nama']} (PN {t['pn']}): unit kerja dan peran sama, orgeh belum diisi{oleh}")
    return (DITOLAK if tolak else KONFIRMASI if konfirmasi else AMAN), tolak + konfirmasi


def cek_daftar(daftar, program, terdaftar):
    """Cek satu file sekaligus. Baris yang lolos ikut dibandingkan dengan baris sesudahnya."""
    kumpul, hasil = list(terdaftar), []
    for c in daftar:
        status, alasan = cek_peserta(c, program, kumpul)
        hasil.append({**c, "status": status, "alasan": alasan})
        if status != DITOLAK:
            kumpul.append({**c, "program_id": program["id"], "program": program["nama"],
                           "mulai": program["mulai"], "selesai": program["selesai"],
                           "input_oleh": SATU_FILE})
    return hasil
