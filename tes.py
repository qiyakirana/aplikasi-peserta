import io, os, threading, glob, sys
from datetime import date, timedelta
import openpyxl, sqlalchemy as sa
os.environ["DATABASE_URL"]=os.getenv("TES_DATABASE_URL","sqlite:///tes.db")  # tidak pernah memakai DATABASE_URL asli
import data, berkas
from aturan import *
data.meta.drop_all(data.engine); data.siapkan()
P=lambda k,n,a,b:dict(kode=k,nama=n,academy='LEA',mulai=date(*a),selesai=date(*b),lokasi='',pic='')
prog=[P('1','A',(2027,1,11),(2027,1,13)),P('2','B',(2027,1,13),(2027,1,14)),P('3','C',(2027,2,12),(2027,2,12)),P('4','D',(2027,2,13),(2027,2,13)),P('5','E',(2026,12,1),(2026,12,2))]
data.simpan_program([dict(x) for x in prog],'x'); I={p['nama']:p['id'] for p in data.semua_program()}
c=lambda pn,u='KC X',o='Tim 1',r='07 Jakarta 2':dict(pn=pn,nama='N'+pn,region=r,uker=u,orgeh=o)
S=lambda g,l,k={}:[(h['status'],h['masuk']) for h in data.simpan_peserta(I[g],l,k,'a')]
assert S('A',[c('00000001')])==[(AMAN,True)]
assert S('B',[c('00000001')])==[(DITOLAK,False)]            # beririsan tgl 13
assert S('A',[c('00000001')])==[(DITOLAK,False)]            # dobel
assert S('C',[c('00000001')])==[(KONFIRMASI,False)]         # tepat 30 hari
assert S('D',[c('00000001')])==[(AMAN,True)]                # 31 hari
assert S('C',[c('00000001')])[0][0]==KONFIRMASI and S('C',[c('00000001')],{'00000001':'wajib'})==[(KONFIRMASI,True)]
assert S('A',[c('00000002','kc  x.','TIM 1')])==[(DITOLAK,False)]  # uker+tim sama
assert S('A',[c('00000003',o='Tim 2'),c('00000004',o='Tim 2')])==[(AMAN,True),(DITOLAK,False)]  # dalam satu file
assert S('A',[c('00000005',r=REGION[-1],o='Z'),c('00000006',r=REGION[-1],o='Z')])==[(AMAN,True)]*2
assert S('B',[c('00000007')])==[(AMAN,True)]                # tim sama, pendidikan beda
assert S('E',[c('00000001')])[0][0]==AMAN                   # 40 hari
assert baca_pn(162526)=='00162526' and baca_pn(162526.0)=='00162526' and baca_pn('12a') is None and baca_pn('123456789') is None
assert baca_region('RO 7 Jakarta 2')=='07 Jakarta 2' and baca_region('Region 18')=='18 Jayapura' and baca_region('19 X') is None and baca_region('Region 01 Medan')=='01 Medan'
D=[date(2027,1,11),date(2027,1,12)]
assert not data.simpan_booking('R. Hybrid 60',D,'x','a') and len(data.simpan_booking('r hybrid 60',D[1:]+[date(2027,1,13)],'y','b'))==1 and len(data.semua_booking())==2
assert not data.hapus('booking',data.semua_booking()[0]['id'],'b',False)
# jadwal berubah -> audit; ID bergeser -> tetap program yang sama
q=[dict(x) for x in prog]; q[0]['kode'],q[1]['kode']='2','1'; q[3].update(mulai=date(2027,2,12),selesai=date(2027,2,12))
print('ubah',data.simpan_program(q,'x')); assert {p['nama']:p['id'] for p in data.semua_program()}==I
assert sum(r['status']==DITOLAK for r in data.audit(data.semua_peserta()))==2
# 12 orang serentak, tim sama -> hanya satu yang masuk
R=[];ts=[threading.Thread(target=lambda i=i:R.append(S('E',[c(f'{100+i:08d}',o='Serentak')])[0][1])) for i in range(12)]
[t.start() for t in ts];[t.join() for t in ts]; assert sum(R)==1,R
# template bolak-balik
w=openpyxl.load_workbook(io.BytesIO(berkas.template())); s=w['Peserta']
for r in ([162526,'=1+1','07 Jakarta 2','KC','T'],['abc','','zz','',''],['00000009','Ani','Kantor Pusat / Lainnya','X','Y']): s.append(r) if False else None
for i,r in enumerate(([162526,'=Budi','07 Jakarta 2','KC','T'],['abc','','zz','',''],['00000009','Ani','Kantor Pusat / Lainnya','X','Y']),2):
    for j,v in enumerate(r,1): s.cell(i,j,v).data_type = 's' if isinstance(v,str) else 'n'
b=io.BytesIO(); w.save(b); b.seek(0); ok,sl=berkas.baca_peserta(b); print(ok,sl); assert len(ok)==2 and len(sl)==1
print('SEMUA LOLOS',data.URL.split(':')[0])
