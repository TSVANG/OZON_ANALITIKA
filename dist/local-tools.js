(() => {
const formatDate = day => day.split('-').reverse().join('.');
const money = cents => rub(cents/100);
const nextDay = day => new Date(Date.parse(day+'T00:00:00Z')+86400000).toISOString().slice(0,10);
const validDay = day => /^\d{4}-\d{2}-\d{2}$/.test(day) && Number.isFinite(Date.parse(day+'T00:00:00Z')) && new Date(day+'T00:00:00Z').toISOString().slice(0,10)===day;
const formatRange = (from,to)=>formatDate(from)+' – '+formatDate(to);

function reportBounds(report) {
  const values = [...String(report.period).matchAll(/\d{2}\.\d{2}\.\d{4}/g)].map(match=>accrualDay(match[0]));
  const [from,to] = values;
  if (values.length!==2 || !validDay(from) || !validDay(to) || from>to) {
    throw Error('В заголовке Excel не найден точный период. Скачайте исходный отчёт Ozon за период.');
  }
  return {from,to};
}

function covered(ranges,from,to) {
  let day=from;
  for (const range of [...ranges].sort((a,b)=>a.from.localeCompare(b.from))) {
    if (range.to<day) continue;
    if (range.from>day) return false;
    if (range.to>=to) return true;
    day=nextDay(range.to);
  }
  return false;
}

function fromLedger(rows) {
  const groups=new Map(reference.groups.map(name=>[name,0]));
  const types=new Map(reference.types.map(name=>[name,0])), products=new Map();
  for (const row of rows) {
    groups.set(row.g,(groups.get(row.g)||0)+row.amount);
    types.set(row.t,(types.get(row.t)||0)+row.amount);
    if (!row.a) continue;
    const product=products.get(row.a)||{sold:0,returned:0};
    const movement=accrualMovement(row.t);
    if (movement==='sale') product.sold+=row.q;
    if (movement==='return') product.returned+=row.q;
    products.set(row.a,product);
  }
  return {groups,types,products};
}

let monoFiles=[], importing=false, activeBounds=null;
const from=byId('mono-start'), to=byId('mono-end'), status=byId('mono-status'), list=byId('mono-list');
async function loadFiles(files) {
  if(importing || !files.length)return;
  importing=true;
  const startGeneration = generation;
  const errors=[];
  let added=0;
  try {
    for(const file of files) {
      status.textContent='Читаем '+file.name+'…';
      try {
        if(!/\.xlsx$/i.test(file.name)) throw Error('Нужен файл .xlsx.');
        const bytes=await file.arrayBuffer();
        const rawHash=await crypto.subtle.digest('SHA-256',bytes);
        const id=Array.from(new Uint8Array(rawHash),v=>v.toString(16).padStart(2,'0')).join('');
        if(monoFiles.some(file=>file.id===id)) throw Error('Этот файл уже добавлен.');
        const report=readReport(bytes);
        const dates=reportBounds(report);
        if(report.ledger.some(row=>!validDay(row.day)||row.day<dates.from||row.day>dates.to)) {
          throw Error('Есть начисления с датой вне периода файла или без даты.');
        }
        const crossing=monoFiles.find(other=>dates.from<=other.to && dates.to>=other.from);
        if(crossing) throw Error('Период пересекается с «'+crossing.name+'». Уберите один файл, чтобы избежать двойного счёта.');
        monoFiles.push({id,name:file.name,ledger:report.ledger,...dates});
        added++;
      } catch(error) {
        errors.push(file.name+' — '+error.message);
      }
    }
    if(added) {
      refreshList();
      if (startGeneration === generation && view === 'mono') showPeriod();
    }
    status.textContent=['Добавлено файлов: '+added+'.',...errors].join('\n');
  } finally {importing=false}
}

function refreshList() {
  list.replaceChildren();
  monoFiles.sort((a,b)=>a.from.localeCompare(b.from));
  for (const file of monoFiles) {
    const item=el('li');
    const caption=el('span',formatRange(file.from,file.to)+' · '+number(file.ledger.length)+' операций · '+file.name);
    const remove=el('button','Убрать');
    remove.type='button';
    remove.setAttribute('aria-label','Убрать '+file.name);
    remove.onclick=()=>{
      if(importing)return;
      monoFiles=monoFiles.filter(other=>other.id!==file.id);
      status.textContent='';
      refreshList();
      showPeriod();
    };
    item.append(caption,remove);
    list.append(item);
  }
  byId('mono-range').hidden=!monoFiles.length;
  if(!monoFiles.length)return;
  from.min=to.min=monoFiles[0].from;
  from.max=to.max=monoFiles.at(-1).to;
  from.value=from.min;
  to.value=to.max;
}

const number=value=>value.toLocaleString('ru-RU');
function showPeriod() {
  const target=byId('mono-summary'), coverage=byId('mono-coverage');
  if(!monoFiles.length) {
    target.replaceChildren();
    coverage.textContent='';
    if(current?.mode==='mono'){
      generation++;
      current=null;
      for(const id of ['profit','accrued','tax','cogs','period','hint'])byId(id).textContent=id==='period'||id==='hint'?'':'—';
    }
    activeBounds=null;
    return;
  }
  status.textContent='';
  if (!validDay(from.value) || !validDay(to.value) || from.value>to.value) {
    status.textContent='Укажите начальную и конечную дату в правильном порядке.';
    return;
  }
  generation++;
  const dates={from:from.value,to:to.value};
  const rows=monoFiles.flatMap(file=>file.ledger.filter(row=>row.day>=dates.from && row.day<=dates.to));
  const period='Период: '+formatRange(dates.from,dates.to);
  const ranges=monoFiles.map(file=>({from:file.from,to:file.to}));
  const fingerprint='mono:'+monoFiles.map(file=>file.id).join(':')+':'+dates.from+':'+dates.to;
  current={...fromLedger(rows),ledger:rows,count:rows.length,period,fingerprint,mode:'mono',ranges};
  activeBounds=dates;
  byId('period').textContent=period;
  totals();
  byId('status').className='';
  byId('status').textContent='Моноотчёт · '+number(rows.length)+' операций';
  coverage.textContent=covered(ranges,dates.from,dates.to)
    ? 'Выгрузки покрывают весь выбранный диапазон.'
    : 'В выбранном диапазоне есть дни без выгрузок. Итог рассчитан по загруженным файлам.';
  drawMonthly();
  render();
}

function drawMonthly() {
  const target=byId('mono-summary');
  if (!activeBounds || current?.mode!=='mono') return;
  target.replaceChildren();
  const ledgerByMonth=new Map();
  for(const row of current.ledger) {
    if(!ledgerByMonth.has(row.month)) ledgerByMonth.set(row.month,[]);
    ledgerByMonth.get(row.month).push(row);
  }
  if(!ledgerByMonth.size){
    target.append(el('p','В выбранном диапазоне нет загруженных операций.'));
    return;
  }
  setupUnits();
  const model=periodUnits(current,costs,ledgerUi.data,ledgerUi.maps);
  const table=el('table'),head=table.createTHead().insertRow(),body=table.createTBody();
  const monthlyValues=(title,count,row)=>[title,number(count),money(row.turn),money(row.ads),money(row.accrued),money(row.cost),money(row.tax),money(row.profit)];
  const appendRow=(section,values)=>{const row=section.insertRow();for(const value of values)row.insertCell().textContent=value;return row};
  for(const label of ['Месяц','Операции','Оборот','Реклама','Начислено','Себестоимость','Налог','Прибыль'])head.append(el('th',label));
  for(const [month,rows] of [...ledgerByMonth].sort(([a],[b])=>a.localeCompare(b))){
    appendRow(body,monthlyValues(month,rows.length,model.byMonth.get(month)));
  }
  appendRow(table.createTFoot(),monthlyValues('Итого за период',current.count,model.total));
  const wrap=el('div');wrap.className='table-scroll';wrap.append(table);
  target.append(el('h3','Итоги по месяцам'),wrap);
  if(model.rounding)target.append(el('p','В общем итоге налог округлён за весь выбранный диапазон.'));
  const productTable=el('table'),productHead=productTable.createTHead().insertRow(),productBody=productTable.createTBody();
  for(const label of ['Артикул','Продано нетто','Оборот','Реклама','Оценка рекламы','ДРР','Общие начисления','Начислено','Себестоимость','Налог','Прибыль','Прибыль / шт.'])productHead.append(el('th',label));
  const productValues=(title,row)=> {
    const drr=row.turn>0?(row.ads/row.turn*100).toLocaleString('ru-RU',{maximumFractionDigits:2})+'%':'—';
    const mark=row.missingCost?' *':'';
    return [title,number(row.net),money(row.turn),money(row.ads),money(row.estimatedAds),drr,money(row.shared),money(row.accrued),money(row.cost)+mark,money(row.tax),money(row.profit)+mark,row.net>0?money(row.profit/row.net)+mark:'—'];
  };
  for(const item of model.items)appendRow(productBody,productValues(item.a||'Остаток магазина',item));
  appendRow(productTable.createTFoot(),productValues('Итого за период',{...model.total,missingCost:model.items.some(item=>item.missingCost)}));
  const productWrap=el('div');productWrap.className='table-scroll';productWrap.append(productTable);
  target.append(el('h3','Юнит-экономика за выбранный период'),productWrap);
  target.append(el('p','Строки по товарам складываются из помесячных расчётов. ДРР за весь период рассчитан по сумме расходов и оборота. * Для товара не заполнена себестоимость.'));
}

byId('mono-files').onchange=event=>{
  const files=[...event.target.files];
  event.target.value='';
  loadFiles(files);
};
const drop=byId('mono-files').closest('label');
drop.ondragover=event=>{event.preventDefault();drop.classList.add('drag')};
drop.ondragleave=()=>drop.classList.remove('drag');
drop.ondrop=event=>{event.preventDefault();drop.classList.remove('drag');loadFiles([...event.dataTransfer.files])};
byId('mono-range').onsubmit=event=>{event.preventDefault();showPeriod()};
document.querySelector('[data-view="mono"]').addEventListener('click',()=>{
  if(monoFiles.length && current?.mode!=='mono')showPeriod();
  else drawMonthly();
});

window.hasAccrualCoverage = covered;

if(location.hostname!=='127.0.0.1'){
  byId('seller-connect').hidden=true;
  const panel=byId('sync').closest('details');
  const info=el('p','Seller API и Performance API доступны при локальном запуске. Здесь можно загрузить Excel и использовать «Моноотчёт». ');
  const link=el('a','Скачать приложение для Windows');
  link.href='https://github.com/TSVANG/OZON_ANALITIKA/archive/refs/heads/main.zip';
  info.append(link);
  panel.replaceWith(info);
  return;
}
async function request(payload) {
  const response=await fetch('/performance',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
  const data=await response.json().catch(()=>({}));
  if(!response.ok)throw Error(data.error||'Не удалось получить ответ от Ozon (HTTP '+response.status+').');
  return data;
}
byId('seller-connect').hidden=true;
byId('local-connections').hidden=false;

function connectionUi(kind) {
  const form=byId('local-'+kind), button=form.querySelector('button'), disconnect=byId('local-'+kind+'-forget');
  const field=byId('local-'+kind+'-secret'), client=byId('local-'+kind+'-id'), result=byId('local-'+kind+'-status');
  const setState=connected=>{
    disconnect.disabled=!connected;
    result.textContent=connected?'Подключено на время локального запуска.':'Ожидает подключения.';
  };
  setState(false);
  form.onsubmit=async event=>{
    event.preventDefault();
    const secret=field.value.trim();
    field.value='';
    button.disabled=disconnect.disabled=true;
    result.textContent='Проверяем доступ в Ozon…';
    try {
      const data=await request({op:'local-connect',kind,client:client.value.trim(),secret});
      setState(data.connected);
      if(kind==='seller' && data.total!=null)result.textContent+=' Товаров в каталоге: '+data.total+'.';
      if(kind==='performance')result.textContent+=' Теперь можно открыть «Сверка рекламы» и нажать «Сверить рекламу».';
    } catch(error) {
      const state=await request({op:'local-status'}).catch(()=>({}));
      setState(Boolean(state[kind]));
      result.textContent=error.message+(state[kind]?' Предыдущее подключение действует.':'');
    } finally {button.disabled=false}
  };
  disconnect.onclick=async()=>{
    try{await request({op:'local-forget',kind});setState(false)}catch(error){result.textContent=error.message}
  };
  return setState;
}
const seller=connectionUi('seller'),performance=connectionUi('performance');
request({op:'local-status'}).then(state=>{seller(state.seller);performance(state.performance)}).catch(()=>{});
byId('finance-check').onsubmit=async event=>{
  event.preventDefault();
  const date=byId('finance-check-day').value,result=byId('finance-check-status'),button=event.target.querySelector('button');
  if(!current){result.textContent='Сначала загрузите Excel с начислениями.';return}
  let range;
  try{range=reportBounds(current)}catch(error){result.textContent=error.message;return}
  if(date<range.from||date>range.to || !covered(current.ranges||[range],date,date)) {
    result.textContent='За эту дату нет загруженного финансового отчёта. Выберите день из Excel.';
    return;
  }
  const excel=current.ledger.filter(row=>row.day===date).reduce((sum,row)=>sum+row.amount,0);
  button.disabled=true;
  result.textContent='Запрашиваем итог начислений за '+formatDate(date)+'…';
  try {
    const api=await request({op:'local-finance-day',date});
    result.textContent='Excel '+money(excel)+' · Seller API '+money(api.total)+' · Разница '+money(api.total-excel)+'. Сопоставлены суммы дня.';
  } catch(error){result.textContent=error.message} finally{button.disabled=false}
};
})();
