# Ghép tab "Phiếu đi đường" (src/phieu.js) vào src/tpl2.html và index.html. Chạy lại nhiều lần được.
import re,sys,shutil,os
root=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
js=open(root+'/src/phieu.js',encoding='utf8').read().rstrip()
A,B='/*PHIEU-BAT-DAU*/','/*PHIEU-KET-THUC*/'
def one(t,a,b):
    if b in t: return t
    assert t.count(a)==1,(t.count(a),a[:80]); return t.replace(a,b)
for f in ('src/tpl2.html','index.html'):
    t=open(root+'/'+f,encoding='utf8').read()
    t=one(t,"['Kiểm soát',[['ds',","['Kiểm soát',[['dd','Phiếu đi đường','Hàng đã xuất kho, bên nhận chưa xác nhận: tồn gì, ngày nào, từ đâu đi đâu (ai cũng xem được)'],['ds',")
    t=one(t,'<section class="pg" id="p-ds"></section>','<section class="pg" id="p-dd"></section><section class="pg" id="p-ds"></section>')
    t=one(t,"function go(id){if(!ADM","function go(id){if(window.NOLOG&&id!=='dd'){pdNeed();return}if(!ADM")
    # phiên hết hạn: đang xem Phiếu đi đường thì không che màn hình
    t=one(t,"if(window.QLTS)QLTS.need({admin:()=>$('#adm').click()});throw","window.NOLOG=true;if(!pdOn()||grApi.ask)pdNeed();throw")
    t=one(t,"$('#con').checked=!!cfg.con;draw();go('tq');['sv'","$('#con').checked=!!cfg.con;draw();if(pdOn())pdDraw();else go('tq');['sv'")
    t=one(t,"mkMenu();if(!v)go('tq');else if(nav)go('nap');","mkMenu();if(pdOn())go('dd');else if(!v)go('tq');else if(nav)go('nap');pdDraw();")
    t=one(t,"$('#adm').onclick=async()=>{if(ADM){setAdm(false);return}try{const r=await gr('whoami');","$('#adm').onclick=async()=>{if(ADM){setAdm(false);return}grApi.ask=1;setTimeout(()=>{grApi.ask=0},15000);try{const r=await gr('whoami');")
    t=one(t,"if(GS)(async()=>{try{const r=await gr('whoami')","if(GS&&!window.NOLOG)(async()=>{try{const r=await gr('whoami')")
    t=one(t,"\n cloudList().then(L=>{if(L.length){cl('Có '","\n if(!window.NOLOG)cloudList().then(L=>{if(L.length){cl('Có '")
    t=one(t,"function draw(){const AK=","function draw(){if(window.PDRDY&&PDT==='i')pdDraw();const AK=")
    # ngôn ngữ mặc định: tiếng Anh; ai đã tự chọn ngôn ngữ thì giữ nguyên
    t=one(t,"localStorage.getItem('nt-lang')||'vi'}catch(e){return'vi'}","localStorage.getItem('nt-lang')||'en'}catch(e){return'en'}")
    if A in t: t=t[:t.index(A)]+A+'\n'+js+'\n'+B+t[t.index(B)+len(B):]
    else:
        k="const admOn=nav=>{"; assert t.count(k)==1; t=t.replace(k,A+'\n'+js+'\n'+B+'\n'+k)
    open(root+'/'+f,'w',encoding='utf8').write(t)
for o in ('docs/index.html','dist/Ton_kho_cac_chi_nhanh.html'): shutil.copyfile(root+'/index.html',root+'/'+o)
print('xong')
