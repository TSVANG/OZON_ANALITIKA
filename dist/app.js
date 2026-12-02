const byId=id=>document.getElementById(id);
const rub=n=>new Intl.NumberFormat('ru-RU',{style:'currency',currency:'RUB'}).format(n);
const costs=new Map(reference.products);
const key='ozon-accruals:costs:v1';
try{for(const [a,v] of JSON.parse(localStorage.getItem(key)||'[]')) if(v===null||Number.isFinite(v)&&v>=0) costs.set(a,v)}catch{}
let current=null,view='unit',generation=0;
const el=(tag,text)=>{const node=document.createElement(tag);if(text!=null)node.textContent=text;return node};
function totals(){
  if(!current)return;
  for(const [id,value] of Object.entries(calculate(current,costs))){ const metric=byId(id);metric.textContent=rub(value);metric.dataset.tone=value<0?'negative':value>0?'positive':''; }
  const missing=[...current.products].filter(([a,p])=>p.sold!==p.returned&&costs.get(a)==null).length;
  const extra=[...current.groups.keys()].filter(g=>!reference.groups.includes(g));
  byId('hint').textContent=[missing?'Без себестоимости: '+missing+' арт. Прибыль учитывает их по 0 ₽.':'',extra.length?'Дополнительные группы Ozon включены: '+extra.join(', ')+'.':''].filter(Boolean).join(' ');
}
function render(){
  document.querySelectorAll('nav button').forEach(b=>b.setAttribute('aria-pressed',String(view===b.dataset.view)));
  const mono = view==='mono';
  byId('mono').hidden = !mono;
  if (mono) {
    for (const id of ['unit-tools','cost-tools','funnel','hint','grid']) byId(id).hidden=true;
    return;
  }
  const funnel=view==='funnel';
  byId('cost-tools').hidden=view!=='products';
  byId('funnel').hidden=!funnel;byId('hint').hidden=funnel;byId('grid').hidden=funnel;
  if(funnel){byId('unit-tools').hidden=true;return}
  const unitView=view==='unit'||view==='compare';
  byId('unit-tools').hidden=!current||!unitView;
  if(unitView){if(current){totals();drawUnits()}else{byId('grid').replaceChildren(el('p','Загрузите отчёт по начислениям, чтобы увидеть расчёт по товарам.'))}return}
  const grid=byId('grid');grid.replaceChildren();const table=el('table'),head=table.createTHead().insertRow();
  const titles=view==='products'?['Артикул','Продажи, шт.','Возвраты, шт.','Итого, шт.','Себест., ₽/шт.','Итого себест.']: [view==='groups'?'Группа услуг':'Тип начисления','Сумма, ₽'];
  titles.forEach(t=>head.append(el('th',t)));grid.append(table);
  if(!current){const p=el('p','После загрузки отчёта здесь появятся '+({products:'продажи и возвраты по артикулам',groups:'суммы по группам услуг',types:'суммы по типам начислений'}[view])+'.');p.className='empty';grid.append(p);return}
  const body=table.createTBody();
  for(const [name,data] of current[view]){
    const row=body.insertRow();row.insertCell().textContent=name;
    if(view!=='products'){row.insertCell().textContent=rub(data/100);continue}
    const net=data.sold-data.returned;
    [data.sold,data.returned,net].forEach(v=>row.insertCell().textContent=v);
    const input=el('input');input.type='number';input.min='0';input.step='0.01';input.placeholder='Не задана';input.setAttribute('aria-label','Себестоимость '+name);input.value=costs.get(name)??'';
    row.insertCell().append(input);const result=row.insertCell();result.textContent=rub(net*(costs.get(name)??0));
    input.oninput=()=>{if(!input.validity.valid){input.reportValidity();return}
      costs.set(name,input.value===''?null:Number(input.value));result.textContent=rub(net*(costs.get(name)??0));totals();
      try{localStorage.setItem(key,JSON.stringify([...costs]))}catch{byId('status').textContent='Цены действуют в этом окне. Сохранение в браузере недоступно.'}};
  }
  totals();
}
async function upload(file){
  if(!file)return;const id=++generation;
  const status=byId('status');status.className='';status.textContent='Читаем '+file.name+'…';
  try{
    if(!/\.xlsx$/i.test(file.name)) throw Error('Выберите файл .xlsx.');
    const bytes=await file.arrayBuffer();if(id!==generation)return;
    const book=readOzonWorkbook(bytes);
    if(window.isFunnelWorkbook(book)){
      view='funnel';render();
      const loaded=await window.addFunnelWorkbook(book,file.name);
      if(id===generation)status.textContent=loaded?'Отчёт добавлен во вкладку «Воронка продаж».':'Подробности загрузки показаны во вкладке «Воронка продаж».';
      return;
    }
    const fingerprint=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),n=>n.toString(16).padStart(2,'0')).join('');if(id!==generation)return;current=readReport(bytes,book);current.fingerprint=fingerprint;if(view==='funnel'||view==='mono')view='unit';byId('period').textContent=current.period;
    status.textContent=file.name+' · '+current.count.toLocaleString('ru-RU')+' операций';render();
  }catch(e){if(id!==generation)return;status.className='error';status.textContent='Отчёт не загружен. '+e.message}
}
byId('file').onchange=e=>{upload(e.target.files[0]);e.target.value=''};
const drop=byId('drop');drop.ondragover=e=>{e.preventDefault();drop.classList.add('drag')};drop.ondragleave=()=>drop.classList.remove('drag');drop.ondrop=e=>{e.preventDefault();drop.classList.remove('drag');upload(e.dataTransfer.files[0])};
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{view=b.dataset.view;render()});
render();
