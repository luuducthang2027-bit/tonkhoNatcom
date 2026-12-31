# Ghép tab "Kiểm kê kho chi nhánh" (src/kiemke.js) vào src/tpl2.html và index.html. Chạy sau ghep_phieu.py; chạy lại nhiều lần được.
import os,shutil
root=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
js=open(root+'/src/kiemke.js',encoding='utf8').read().rstrip()
A,B='/*KIEMKE-BAT-DAU*/','/*KIEMKE-KET-THUC*/'
def one(t,a,b):
    if b in t: return t
    assert t.count(a)==1,(t.count(a),a[:80]); return t.replace(a,b)
for f in ('src/tpl2.html','index.html'):
    t=open(root+'/'+f,encoding='utf8').read()
    t=one(t,"kho nhận chưa xác nhận'],['ds',","kho nhận chưa xác nhận'],['kk','Kiểm kê kho chi nhánh','Đếm thực tế kho kỹ thuật NEW, NOC, ROT, Broken, Tool so với sổ sách'],['ds',")
    t=one(t,'<section class="pg" id="p-dd"></section>','<section class="pg" id="p-dd"></section><section class="pg" id="p-kk"></section>')
    # đang ở tab kiểm kê thì tải phiên hoặc nhận quyền admin không đẩy về Tổng quan
    t=one(t,"if(pdOn())pdDraw();else go('tq');['sv'","if(pdOn())pdDraw();else if(kkOn())kkDraw();else go('tq');['sv'")
    t=one(t,"mkMenu();if(pdOn())go('dd');else if(!v)","mkMenu();if(pdOn())go('dd');else if(kkOn())go('kk');else if(!v)")
    if A in t: t=t[:t.index(A)]+A+'\n'+js+'\n'+B+t[t.index(B)+len(B):]
    else:
        k='/*PHIEU-KET-THUC*/'; assert t.count(k)==1; t=t.replace(k,k+'\n'+A+'\n'+js+'\n'+B)
    open(root+'/'+f,'w',encoding='utf8').write(t)
for o in ('docs/index.html','dist/Ton_kho_cac_chi_nhanh.html'): shutil.copyfile(root+'/index.html',root+'/'+o)
print('xong')
