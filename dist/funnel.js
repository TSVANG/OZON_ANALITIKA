(()=>{
const labels={shows:'Показы всего',search:'Показы в поиске и каталоге',visits:'Посещения карточки товара',ctr:'Конверсия из поиска и каталога в карточку',cart:'Добавления в корзину всего',cardCart:'Добавления из карточки в корзину',cardRate:'Конверсия из карточки в корзину',orders:'Заказано товаров',orderRate:'Конверсия из корзины в заказ',bought:'Выкуплено товаров',buyRate:'Конверсия из заказа в выкуп'};
const clean=x=>String(x??'').toLowerCase().replace(/ё/g,'е').replace(/\s+/g,' ').trim();
function parse(bytes){
 const w=XLSX.read(bytes,{type:'array',nodim:true}),sheet=w.SheetNames.find(n=>clean(n)==='по товарам');
 if(!sheet)throw Error('Выберите отчёт за период с листом «По товарам».');
 const rows=XLSX.utils.sheet_to_json(w.Sheets[sheet],{header:1,blankrows:true});
 const h=rows.findIndex(r=>r.some(x=>clean(x)==='sku')&&r.some(x=>clean(x)==='артикул'));
 if(h<0)throw Error('Отсутствуют колонки SKU и Артикул.');
 const names=rows[h].map(clean),sku=names.indexOf('sku'),article=names.indexOf('артикул'),schema=names.indexOf('схема работы');
 const header=[rows[h],rows[h+1]||[]].map(r=>Array.from(r,clean));
 const cols=Object.fromEntries(Object.entries(labels).map(([k,v])=>[k,Math.max(...header.map(r=>r.indexOf(clean(v))))]));
 const missing=Object.keys(cols).filter(k=>cols[k]<0);
 if(missing.length)throw Error('Выгрузите набор «Все показатели». Не найдены: '+missing.map(k=>labels[k]).join(', '));
 const products=[];
 for(const r of rows.slice(h+1)){
   if(!/^\d+$/.test(String(r[sku]??'')))continue;
   const p={sku:String(r[sku]),article:String(r[article]||r[sku]),name:String(r[0]||''),scheme:r[schema]||''};
   for(const [k,i] of Object.entries(cols)){
     const raw=r[i],s=String(raw??'').trim();
     if(!s||/^[—–-]$/.test(s)){p[k]=null;continue}
     const n=Number(s.replace(/\s/g,'').replace(',','.').replace('%',''));if(!Number.isFinite(n)||n<0)throw Error('Некорректный показатель '+labels[k]+' у SKU '+p.sku);
     p[k]=s.includes('%')?n/100:n;
   }products.push(p);
 }
 if(!products.length)throw Error('В отчёте нет строк товаров.');
 return {products,period:rows.slice(0,h).flat().find(x=>/^период/i.test(String(x)))||''};
}
const get=id=>document.getElementById(id),node=(tag,text)=>{const e=document.createElement(tag);if(text!=null)e.textContent=text;return e};
const num=v=>v==null?'—':v.toLocaleString('ru-RU'),pct=v=>v==null?'—':(100*v).toLocaleString('ru-RU',{maximumFractionDigits:2})+'%';
let report,version=0;
function draw(){
 const p=report.products[Number(get('f-products').value)];if(!p)return;
 const out=get('f-chart');out.replaceChildren(node('small','SKU '+p.sku+' · '+p.scheme),node('h3',p.article),node('p',p.name));
 const stages=[
 ['Показы',p.shows,'Из них в поиске и каталоге: '+num(p.search),''],
 ['Переходы в карточку',p.visits,'CTR поиска и каталога',pct(p.ctr)],
 ['Добавления в корзину',p.cart,'Из карточки: '+num(p.cardCart)+' · конверсия из карточки',pct(p.cardRate)],
 ['Заказано товаров',p.orders,'Переход из корзины в заказ',pct(p.orderRate)],
 ['Выкуплено товаров',p.bought,'Переход из заказа в выкуп',pct(p.buyRate)]];
 for(const [i,[title,value,note,rate]] of stages.entries()){
  const section=node('div');section.className='f-stage';section.style.setProperty('--accent',['#267e83','#23736f','#326b54','#447d42','#5b8035'][i]);
  const head=node('div');head.append(node('b',title),node('strong',num(value)));section.append(head);
  const bar=node('div');bar.className='f-bar';const fill=node('i');fill.style.width=(p.shows>0&&value!=null?Math.min(100,value/p.shows*100):0)+'%';bar.append(fill);section.append(bar,node('small',note+(rate?' · '+rate:'')));out.append(section);
 }
}
get('f-products').onchange=draw;
get('f-file').onchange=async e=>{const file=e.target.files[0];if(!file)return;const id=++version;e.target.value='';
 try{const bytes=await file.arrayBuffer();if(id!==version)return;report=parse(bytes);
 const list=get('f-products');list.replaceChildren(...report.products.map((p,i)=>{const o=node('option',p.article+' · '+p.sku+(p.scheme?' · '+p.scheme:''));o.value=i;return o}));list.selectedIndex=0;
 get('f-status').textContent=report.period+' · '+report.products.length+' строк товаров';get('f-layout').hidden=false;draw();
 }catch(error){get('f-layout').hidden=true;get('f-status').textContent=error.message}};
})();
