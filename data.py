"""Penyimpanan: PostgreSQL di Azure (DATABASE_URL), SQLite untuk percobaan di laptop."""
import os
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
import sqlalchemy as sa
from aturan import AMAN, DITOLAK, KONFIRMASI, cek_daftar, cek_peserta, kunci

WIB = timezone(timedelta(hours=7))
URL = os.getenv("DATABASE_URL", "sqlite:///percobaan.db")
for awal in ("postgres://", "postgresql://"):
    if URL.startswith(awal):
        URL = "postgresql+psycopg://" + URL[len(awal):]
SQLITE = URL.startswith("sqlite")

meta = sa.MetaData()
program = sa.Table("program", meta,
    sa.Column("id", sa.Integer, primary_key=True), sa.Column("kode", sa.String(40)),
    sa.Column("nama", sa.String(400), nullable=False), sa.Column("academy", sa.String(20)),
    sa.Column("mulai", sa.Date, nullable=False), sa.Column("selesai", sa.Date, nullable=False),
    sa.Column("lokasi", sa.String(300)), sa.Column("pic", sa.String(200)))
peserta = sa.Table("peserta", meta,
    sa.Column("id", sa.Integer, primary_key=True),
    sa.Column("program_id", sa.ForeignKey("program.id"), nullable=False),
    sa.Column("pn", sa.String(8), nullable=False, index=True), sa.Column("nama", sa.String(200), nullable=False),
    sa.Column("region", sa.String(60), nullable=False), sa.Column("uker", sa.String(200), nullable=False),
    sa.Column("orgeh", sa.String(200), nullable=False), sa.Column("alasan_konfirmasi", sa.String(500)),
    sa.Column("input_oleh", sa.String(200), nullable=False), sa.Column("input_pada", sa.String(20), nullable=False),
    sa.UniqueConstraint("program_id", "pn"))
booking = sa.Table("booking", meta,
    sa.Column("id", sa.Integer, primary_key=True), sa.Column("ruangan", sa.String(200), nullable=False),
    sa.Column("kunci_ruangan", sa.String(200), nullable=False), sa.Column("tanggal", sa.Date, nullable=False),
    sa.Column("keperluan", sa.String(400), nullable=False),
    sa.Column("input_oleh", sa.String(200), nullable=False), sa.Column("input_pada", sa.String(20), nullable=False),
    sa.UniqueConstraint("kunci_ruangan", "tanggal"))
catatan = sa.Table("catatan", meta,
    sa.Column("id", sa.Integer, primary_key=True), sa.Column("pada", sa.String(20)),
    sa.Column("oleh", sa.String(200)), sa.Column("jenis", sa.String(40)), sa.Column("isi", sa.Text))

engine = sa.create_engine(URL, pool_pre_ping=not SQLITE, connect_args={"timeout": 30} if SQLITE else {})
if SQLITE:
    @sa.event.listens_for(engine, "connect")
    def _c(k, _): k.isolation_level = None
    @sa.event.listens_for(engine, "begin")
    def _b(k): k.exec_driver_sql("BEGIN IMMEDIATE")


def siapkan():
    with tulis() as k:
        meta.create_all(k)


@contextmanager
def tulis():
    """Satu penulis dalam satu waktu, supaya dua orang tidak lolos cek bersamaan."""
    with engine.begin() as k:
        if not SQLITE:
            k.execute(sa.text("SELECT pg_advisory_xact_lock(820120)"))
        yield k


def sekarang():
    return datetime.now(WIB).strftime("%Y-%m-%d %H:%M")


def _catat(k, oleh, jenis, isi):
    k.execute(catatan.insert().values(pada=sekarang(), oleh=oleh, jenis=jenis, isi=isi))


def baca(q):
    with engine.connect() as k:
        return [dict(r) for r in k.execute(q).mappings()]


Q_PESERTA = (sa.select(peserta, program.c.nama.label("program"), program.c.mulai, program.c.selesai)
             .join(program, program.c.id == peserta.c.program_id).order_by(peserta.c.id))

def semua_program(): return baca(sa.select(program).order_by(program.c.mulai, program.c.nama))
def semua_peserta(): return baca(Q_PESERTA)
def semua_booking(): return baca(sa.select(booking).order_by(booking.c.tanggal, booking.c.ruangan))
def semua_catatan(): return baca(sa.select(catatan).order_by(catatan.c.id.desc()).limit(500))


def simpan_program(daftar, oleh):
    """Nomor ID di Excel bisa bergeser, jadi program dicocokkan lewat nama, bukan ID saja."""
    baru = ubah = 0
    with tulis() as k:
        lama = [dict(r) for r in k.execute(sa.select(program)).mappings()]
        terpakai = set()
        for uji in ("sama persis", "ID dan nama"):
            for d in daftar:
                if d.get("_id"): continue
                for l in lama:
                    if l["id"] in terpakai or kunci(l["nama"]) != kunci(d["nama"]) or l["academy"] != d["academy"]: continue
                    if (l["mulai"] == d["mulai"] and (l["kode"] == d["kode"] or not any(
                            x is not d and kunci(x["nama"]) == kunci(d["nama"]) and x["mulai"] == d["mulai"] for x in daftar))
                            if uji == "sama persis" else l["kode"] == d["kode"]):
                        d["_id"] = l["id"]; terpakai.add(l["id"]); break
        peta = {l["id"]: l for l in lama}
        for d in daftar:
            isi = {x: d[x] for x in ("kode", "nama", "academy", "mulai", "selesai", "lokasi", "pic")}
            if d.get("_id"):
                if any(peta[d["_id"]][x] != isi[x] for x in isi):
                    k.execute(program.update().where(program.c.id == d["_id"]).values(**isi)); ubah += 1
            else:
                k.execute(program.insert().values(**isi)); baru += 1
        hilang = [l["nama"] for l in lama if l["id"] not in terpakai]
        _catat(k, oleh, "Program", f"{baru} baru, {ubah} berubah, {len(hilang)} tidak ada di file")
    return baru, ubah, hilang


def simpan_peserta(program_id, daftar, konfirmasi, oleh):
    """Cek ulang di dalam kunci. konfirmasi: {pn: alasan}. Mengembalikan hasil akhir per baris."""
    with tulis() as k:
        p = dict(k.execute(sa.select(program).where(program.c.id == program_id)).mappings().one())
        hasil, kumpul = [], [dict(r) for r in k.execute(Q_PESERTA).mappings()]
        for c in daftar:
            status, alasan = cek_peserta(c, p, kumpul)
            alasan_ok = (konfirmasi.get(c["pn"]) or "").strip()
            masuk = status == AMAN or (status == KONFIRMASI and bool(alasan_ok))
            teks = f"{c['pn']} {c['nama']} → {p['nama']}: {'; '.join(alasan)}"
            if masuk:
                k.execute(peserta.insert().values(program_id=program_id, pn=c["pn"], nama=c["nama"], region=c["region"],
                    uker=c["uker"], orgeh=c["orgeh"], alasan_konfirmasi=alasan_ok[:500] if status == KONFIRMASI else None,
                    input_oleh=oleh, input_pada=sekarang()))
                kumpul.append({**c, "program_id": program_id, "program": p["nama"], "mulai": p["mulai"],
                               "selesai": p["selesai"], "input_oleh": oleh})
                if status == KONFIRMASI: _catat(k, oleh, "Dikonfirmasi", f"{teks}. Alasan: {alasan_ok}")
            else:
                _catat(k, oleh, status, teks)
            hasil.append({**c, "status": status, "alasan": alasan, "masuk": masuk})
    return hasil


def simpan_booking(ruangan, tanggal_list, keperluan, oleh):
    """Semua tanggal masuk, atau tidak sama sekali. Mengembalikan daftar yang bentrok."""
    with tulis() as k:
        b = [dict(r) for r in k.execute(sa.select(booking).where(booking.c.kunci_ruangan == kunci(ruangan),
             booking.c.tanggal.in_(tanggal_list))).mappings()]
        if b:
            _catat(k, oleh, DITOLAK, f"Booking {ruangan} untuk {keperluan}: sudah dipakai " +
                   ", ".join(f"{x['tanggal']:%d/%m/%Y} ({x['keperluan']})" for x in b))
        else:
            k.execute(booking.insert(), [dict(ruangan=ruangan, kunci_ruangan=kunci(ruangan), tanggal=t,
                      keperluan=keperluan, input_oleh=oleh, input_pada=sekarang()) for t in tanggal_list])
    return b


def hapus(tabel, id_, oleh, admin):
    t = {"peserta": peserta, "booking": booking}[tabel]
    with tulis() as k:
        r = k.execute(sa.select(t).where(t.c.id == id_)).mappings().first()
        if not r or not (admin or r["input_oleh"] == oleh): return False
        k.execute(t.delete().where(t.c.id == id_))
        _catat(k, oleh, "Dihapus", f"{tabel}: " + (f"{r['pn']} {r['nama']}" if tabel == "peserta" else f"{r['ruangan']} {r['tanggal']:%d/%m/%Y}"))
    return True


def audit(rows):
    """Cek semua peserta terdaftar. Berguna bila jadwal program berubah sesudah peserta masuk."""
    pn, prog, out = {}, {}, []
    for r in rows:
        pn.setdefault(r["pn"], []).append(r); prog.setdefault(r["program_id"], []).append(r)
    for r in rows:
        lain = {x["id"]: x for x in pn[r["pn"]] + prog[r["program_id"]] if x["id"] != r["id"]}
        s, a = cek_peserta(r, {"id": r["program_id"], "nama": r["program"], "mulai": r["mulai"], "selesai": r["selesai"]}, list(lain.values()))
        out.append({**r, "status": s, "alasan": a})
    return out
