const ledgerUi={month:'',report:null,data:new Map(),maps:new Map(),running:false};
function saveUnitData(){
  try{localStorage.setItem('ozon-unit:'+current.fingerprint,JSON.stringify({api:[...ledgerUi.data],maps:[...ledgerUi.maps]}))}catch{}
}
function setupUnits(){
  if(ledgerUi.report!==current){ledgerUi.report=current;ledgerUi.data.clear();ledgerUi.maps.clear();try{const saved=JSON.parse(localStorage.getItem('ozon-unit:'+current.fingerprint)||'{}');ledgerUi.data=new Map(saved.api||[]);ledgerUi.maps=new Map(saved.maps||[])}catch{}
    const months=[...new Set(current.ledger.map(r=>r.month))].sort().reverse();ledgerUi.month=months[0];
    byId('unit-month').replaceChildren(...months.map(m=>{const o=el('option',m||'Дата не указана');o.value=m;return o}));
    byId('sync-status').textContent='';}
}
function unitData(){
  const m=ledgerUi.month;
  return units(current,m,costs,ledgerUi.data.get(m),ledgerUi.maps.get(m));
}
function drawUnits(){
  setupUnits();const model=unitData(),grid=byId('grid');grid.replaceChildren();
  const reconcile=el('p','Прибыль за месяц '+rub(model.target/100)+' · Расхождение с формулой эталона '+rub(model.delta/100)+'.');grid.append(reconcile);
  const api=ledgerUi.data.get(ledgerUi.month);
  const fmt=c=>rub(c/100);
  const table=el('table'),head=table.createTHead().insertRow();
  const cols=view==='unit'?['Артикул','Продано нетто','Оборот после возвратов','Реклама всего','Из неё расчётно','ДРР','Общие начисления¹','Себестоимость','Налог','Прибыль','Прибыль / шт.']:['Тип / кампания','ID','По Excel','По API','API − Excel','SKU-отчёт API','Распределение','Назначить товар'];
  cols.forEach(x=>head.append(el('th',x)));const body=table.createTBody();grid.append(table);
  const add=(r,v)=>{r.insertCell().textContent=v};
  if(view==='unit'){
    for(const p of model.products.sort((a,b)=>b.turn-a.turn)){
      const row=body.insertRow(),missing=p.net!==0&&costs.get(p.a)==null;
      [p.a||'Остаток магазина',p.net,fmt(p.turn),fmt(p.ads),fmt(p.estimatedAds),p.turn>0?(100*p.ads/p.turn).toLocaleString('ru-RU',{maximumFractionDigits:2})+'%':'—',fmt(p.shared),fmt(p.cost)+(missing?' *':''),fmt(p.tax),fmt(p.profit)+(missing?' *':''),p.net>0?fmt(p.profit/p.net):'—'].forEach(x=>add(row,x));
    }
    grid.append(el('p','¹ Общие начисления без артикула распределены по доле положительного оборота. Подписка Premium входит в общие расходы. ДРР = реклама / оборот товара после возвратов, включая баллы за скидки и программы партнёров. * Введите себестоимость на вкладке «Товары».'));
  }else{
    const campaigns=model.campaigns,excel=campaigns.reduce((n,c)=>n+c.finance,0),apiSum=Object.values(api?.campaigns||{}).reduce((n,c)=>n+(c.control||0),0);
    reconcile.textContent='Реклама Excel '+fmt(excel)+(api?' · Performance '+fmt(apiSum)+' · Разница '+fmt(apiSum-excel):' · Сверка с Performance ещё не выполнена');
    for(const c of campaigns.sort((a,b)=>b.finance-a.finance)){
      const r=body.insertRow();[c.type+(c.title?' · '+c.title:''),c.id||'—',fmt(c.finance),c.api==null?'—':fmt(c.api),c.api==null?'—':fmt(c.api-c.finance),c.detail==null?'—':fmt(c.detail),c.method].forEach(v=>add(r,v));
      const cell=r.insertCell();if(!c.anonymous)continue;
      const sel=el('select');sel.setAttribute('aria-label','Артикул для '+c.type+' '+c.id);
      const opts=['',...model.products.map(p=>p.a).filter(Boolean)];for(const a of opts){const o=el('option',a||'Автоматически');o.value=a;sel.append(o)}
      sel.value=ledgerUi.maps.get(ledgerUi.month)?.[c.key]||'';
      sel.onchange=()=>{const map=ledgerUi.maps.get(ledgerUi.month)||Object.create(null);map[c.key]=sel.value;ledgerUi.maps.set(ledgerUi.month,map);saveUnitData();drawUnits()};cell.append(sel)
    }
    if(api)grid.append(el('p','Период Performance: '+api.from+' — '+api.to+'. При разнице проверьте дату расхода и дату списания, корректировки кампании и наличие строк без SKU. Пустое значение API означает отсутствие сопоставленной записи.'));
    grid.append(el('p','Excel задаёт сумму месячного списания. Совпавший SKU-отчёт подтверждает расход по товару. При расхождении используются доли SKU из API. Если состава кампании нет, используется доля оборота. Известную однотоварную кампанию можно назначить вручную.'));
  }
}
byId('unit-month').onchange=e=>{ledgerUi.month=e.target.value;drawUnits()};
byId('sync').onclick=async()=>{
  if(!current||ledgerUi.running)return;
  if(location.protocol==='file:'){byId('sync-status').textContent='Для API откройте опубликованный сайт или запустите «Запустить сайт.cmd» из папки проекта.';return}
  ledgerUi.running=true;const report=current,month=ledgerUi.month,button=byId('sync');button.disabled=true;
  const progress=msg=>{if(current===report)byId('sync-status').textContent=msg};
  let received=false;
  try{const dates=reportDates(current.period,month);
    const opts={...dates,client:byId('perf-id').value.trim(),secret:byId('perf-secret').value.trim(),monthly:unitData().campaigns,progress,partial:v=>{if(current!==report)return;received=true;ledgerUi.data.set(month,v);saveUnitData();if(view==='unit'||view==='compare')drawUnits()}};
    byId('perf-secret').value='';progress('Получаем сводку кампаний за '+month+'…');const result=await syncPerformance(opts);
    progress('Сверка за '+month+' завершена. '+result.notes.join(' '));
  }catch(e){progress(e.message+(received?' Полученная часть статистики доступна в таблице.':' Этот запрос не загрузил статистику.'))}finally{ledgerUi.running=false;button.disabled=false}
};



if (location.hostname.endsWith('.github.io')) {
  const panel = byId('sync').closest('details');
  const note = el('p', 'Для сверки рекламы нужен отдельный ключ Performance API. Откройте версию со сверкой, загрузите туда Excel с начислениями и выберите «Сверка рекламы». ');
  const link = el('a', 'Открыть версию со сверкой рекламы');
  link.href = 'https://ozon-accruals-desk-29.handyniche5.chatgpt.site/';
  note.append(link);
  panel.replaceWith(note);
}
