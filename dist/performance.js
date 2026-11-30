const sleepApi=ms=>new Promise(resolve=>setTimeout(resolve,ms));
const amountCents=v=>{if(v==null||String(v).trim()==='')throw Error('В статистике Ozon пропущен расход.');const n=Number(String(v).replace(/\s/g,'').replace(',','.'));if(!Number.isFinite(n))throw Error('Не удалось прочитать сумму Performance.');return Math.round(n*100)};
function reportDates(period,month){
  const matches=[...String(period).matchAll(/(\d\d)\.(\d\d)\.(\d{4})/g)].map(m=>m[3]+'-'+m[2]+'-'+m[1]);
  if(matches.length!==2)throw Error('В заголовке XLSX нужен период отчёта.');
  const end=new Date(Date.UTC(+month.slice(0,4),+month.slice(5),0)).toISOString().slice(0,10);
  const from=matches[0]>month+'-01'?matches[0]:month+'-01',to=matches[1]<end?matches[1]:end;
  if(from>to)throw Error('Месяц вне периода отчёта.');return {from,to};
}
function cpcDetail(r){
  if(!Array.isArray(r?.rows)||r.totals?.moneySpent==null)throw Error('Неизвестный формат отчёта CPC.');
  const skus=Object.create(null);for(const x of r.rows){if(x.sku==null||!String(x.sku).trim())continue;skus[x.sku]=(skus[x.sku]||0)+amountCents(x.moneySpent)}
  return {skus,detail:amountCents(r.totals.moneySpent)};
}
function cpoDetail(buffer){
  let bytes=new Uint8Array(buffer);
  if(bytes[0]===80&&bytes[1]===75){const files=fflate.unzipSync(bytes),names=Object.keys(files).filter(n=>n.toLowerCase().endsWith('.csv'));if(names.length!==1)throw Error('Нет однозначного CSV по товарам.');bytes=files[names[0]]}
  let csv=new TextDecoder().decode(bytes);if(csv.includes('�'))csv=new TextDecoder('windows-1251').decode(bytes);
  const book=XLSX.read(csv,{type:'string',raw:true,FS:';'});const rows=XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1});
  const norm=s=>String(s||'').toLowerCase().trim().replace(/ё/g,'е');
  const hi=rows.findIndex(r=>r.some(s=>norm(s)==='sku'));if(hi<0)throw Error('Отчёт CPO не содержит SKU.');
  const h=rows[hi].map(norm),si=h.indexOf('sku'),ai=h.findIndex(s=>/^расход(?:$|[,\s])/u.test(s)&&!/клик|cpc/i.test(s));
  if(ai<0)throw Error('В отчёте CPO нет расхода по заказам.');
  const skus=Object.create(null);let sum=0,control=null;
  for(const r of rows.slice(hi+1)){if(!r.some(v=>v!=null&&v!==''))continue;
    if(r.some(s=>/^(всего|итого)\s*:?$/i.test(String(s).trim()))){control=amountCents(r[ai]);continue}
    const n=amountCents(r[ai]);sum+=n;if(/^\d+$/.test(String(r[si])))skus[r[si]]=(skus[r[si]]||0)+n}
  return {skus,detail:control??sum};
}
async function syncPerformance(options){
  const {from,to,client,secret,monthly,progress}=options;
  let token,steps=0;
  async function call(op,params={},binary=false){
    if(steps++)await sleepApi(1200);
    const response=await fetch('/performance',{method:'POST',headers:{'Content-Type':'application/json',...(token?{'x-performance-token':token}:{})},body:JSON.stringify({op,from,to,...params})});
    if(op==='token' && response.status===401){
      throw Error('Ozon отклонил рекламные доступы (401). Введите Client ID и Client Secret из раздела Performance API. Ключ Seller API здесь не подходит.');
    }
    if(!response.ok){const msg=await response.json().catch(()=>({}));throw Error((msg.error||'Ошибка связи с сайтом.')+(response.status===429?' Пауза Ozon: '+(response.headers.get('Retry-After')||60)+' с.':''))}
    return binary?response.arrayBuffer():response.json();
  }
  token=(await call('token',{client,secret})).access_token;if(!token)throw Error('Performance не выдал токен.');
  const daily=await call('daily'),catalog=await call('campaigns');
  if(!Array.isArray(daily.rows)||!Array.isArray(catalog.list))throw Error('Неизвестный формат сводки Performance.');
  const meta=new Map(catalog.list.map(c=>[String(c.id),c])),campaigns=Object.create(null),seen=new Set(),notes=[];
  for(const r of daily.rows){const id=String(r.id),key=id+'|'+r.date;if(r.date<from||r.date>to||seen.has(key))throw Error('Даты или дубли в дневной сводке Ozon.');seen.add(key);
    const c=campaigns[id]??={title:meta.get(id)?.title||r.title||'',control:0};c.control+=amountCents(r.moneySpent)}
  const ids=[...new Set(monthly.filter(c=>c.type==='Оплата за клик'&&/^\d+$/.test(c.id)).map(c=>c.id))];
  const jobs=[];for(let i=0;i<ids.length;i+=10)jobs.push({op:'cpc',ids:ids.slice(i,i+10)});
  for(const kind of [['selected','SEARCH_PROMO'],['all','ALL_SKU_PROMO']]){
    const eligible=monthly.filter(c=>/оплатой за заказ/i.test(c.type)&&meta.get(c.id)?.advObjectType===kind[1]);
    if(eligible.length===1)jobs.push({op:kind[0],ids:[eligible[0].id]});
  }
  const result={from,to,campaigns,notes};options.partial(result);
  for(let j=0;j<jobs.length;j++){
    const job=jobs[j],cacheKey=JSON.stringify([client,from,to,job.op,job.ids]);
    let saved;try{saved=JSON.parse(sessionStorage.getItem('ozon-jobs:'+cacheKey))}catch{}
    let uuid=saved?.uuid;
    if(!uuid){if(j)await sleepApi(60000);progress('Запрос детализации '+(j+1)+' из '+jobs.length);
      const res=await call(job.op,{ids:job.ids});uuid=res.UUID;if(!uuid)throw Error('Ozon не подтвердил создание отчёта.');sessionStorage.setItem('ozon-jobs:'+cacheKey,JSON.stringify({uuid}));}
    progress('Ожидаем отчёт Ozon '+(j+1)+' из '+jobs.length+'…');
    let ready=false;
    for(let poll=0;poll<12;poll++){await sleepApi(poll?15000:5000);const state=await call('status',{uuid});
      if(state.state==='OK'){ready=true;break}if(state.state==='ERROR'){sessionStorage.removeItem('ozon-jobs:'+cacheKey);throw Error('Ozon сообщил об ошибке формирования отчёта.')}}
    if(!ready)throw Error('Отчёт ещё формируется. Повторная сверка продолжит проверку того же номера.');
    const data=await call('report',{uuid},job.op!=='cpc');
    for(const id of job.ids){try{const detail=job.op==='cpc'?cpcDetail(data[id]?.report):cpoDetail(data);
      Object.assign(campaigns[id]??={title:meta.get(id)?.title||'',control:null},detail)
    }catch(e){notes.push(id+' · '+e.message)}}
    options.partial(result);
  }
  return result;
}

