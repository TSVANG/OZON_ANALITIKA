function kopecks(value){return Math.round(value*100)}
function distribute(amount,weights,add){
  if(!amount)return;
  const entries=[...weights].filter(([,w])=>w>0), total=entries.reduce((n,[,w])=>n+w,0);
  if(!total){add('',amount);return}
  const parts=entries.map(([k,w])=>{const x=Math.abs(amount)*w/total;return {k,v:Math.floor(x),rem:x%1}});
  let remaining=Math.abs(amount)-parts.reduce((n,p)=>n+p.v,0);
  parts.sort((a,b)=>b.rem-a.rem||a.k.localeCompare(b.k));for(const p of parts)add(p.k,Math.sign(amount)*(p.v+(remaining-->0?1:0)));
}
function units(report,month,costs,api,mapping){
  const rows=report.ledger.filter(x=>x.month===month), products=new Map(), skuMap=new Map(),campaigns=new Map();
  function item(a){if(!products.has(a))products.set(a,{a,turn:0,net:0,accrued:0,ads:0,estimatedAds:0,shared:0,cost:0,tax:0,profit:0});return products.get(a)}
  let referenceCents=0,common=0;
  for(const x of rows){
    if(x.a&&x.sku){const old=skuMap.get(x.sku);skuMap.set(x.sku,old===undefined||old===x.a?x.a:null)}
    const p=item(x.a);
    const movement=accrualMovement(x.t);
    if(movement==='sale')p.net+=x.q;
    if(movement==='return')p.net-=x.q;
    referenceCents+=x.amount;
    if(['Продажи','Возвраты'].includes(x.g))p.turn+=x.amount;
    if(isAdvertisingAccrual(x.g,x.t)){
      const key=x.t+'|'+x.id,c=campaigns.get(key)||{key,id:x.id,type:x.t,finance:0,anonymous:0,direct:0};
      c.finance-=x.amount;
      if(x.a){p.ads-=x.amount;p.accrued+=x.amount;c.direct-=x.amount}else c.anonymous-=x.amount;
      campaigns.set(key,c);
    }else if(x.a)p.accrued+=x.amount;else common+=x.amount;
  }
  const weights=new Map([...products].filter(([a])=>a).map(([a,p])=>[a,Math.max(0,p.turn)]));
  const used=new Set();
  for(const c of campaigns.values()){
    const record=api?.campaigns?.[c.id];
    // An ID reused by distinct billing types cannot identify one finance pool.
    const unique=[...campaigns.values()].filter(k=>k.id===c.id).length===1;
    const rec=unique?record:null;
    if(rec)used.add(c.id);
    c.api=rec?.control??null;c.detail=rec?.detail??null;c.title=rec?.title||'';
    const skuSpend=Object.entries(rec?.skus||{}),sum=skuSpend.reduce((v,[,s])=>v+s,0);
    const matched=skuSpend.length&&sum>0&&skuSpend.every(([sku,s])=>skuMap.get(sku)&&s>=0)&&sum===rec.detail;
    const apply=(a,n,est)=>{const p=item(a);p.ads+=n;p.accrued-=n;if(est)p.estimatedAds+=n};
    if(!c.anonymous){c.method='Артикул в Excel';continue}
    if(mapping?.[c.key]&&weights.has(mapping[c.key])){apply(mapping[c.key],c.anonymous,true);c.method='Назначено вручную'}
    else if(matched&&!c.direct){
      const exact=sum===c.anonymous&&rec.control===sum;
      distribute(c.anonymous,skuSpend, (sku,n)=>apply(skuMap.get(sku),n,!exact));
      c.method=exact?'Сверено по SKU':'По долям SKU в API';
    }else {distribute(c.anonymous,weights,(a,n)=>apply(a,n,true));c.method='По обороту товаров'}
  }
  for(const [id,rec] of Object.entries(api?.campaigns||{}))if(!used.has(id)&&rec.control)campaigns.set('api|'+id,{key:'api|'+id,id,title:rec.title,type:'Только в API',finance:0,api:rec.control,detail:rec.detail,method:'Вне начислений XLSX'});
  distribute(common,weights,(a,n)=>{const p=item(a);p.shared+=n;p.accrued+=n});
  for(const p of products.values()){p.cost=kopecks(p.net*(costs.get(p.a)??0));p.tax=Math.round(p.accrued*0.06);p.profit=p.accrued-p.cost-p.tax}
  const active=[...products.values()].filter(p=>p.a||p.accrued||p.turn||p.net||p.ads);
  const taxTarget=Math.round(referenceCents*.06),delta=taxTarget-active.reduce((n,p)=>n+p.tax,0);
  if(active.length){const biggest=active.reduce((a,b)=>Math.abs(a.accrued)>=Math.abs(b.accrued)?a:b);biggest.tax+=delta;biggest.profit-=delta}
  const target=referenceCents-taxTarget-active.reduce((n,p)=>n+p.cost,0);
  return {products:active,campaigns:[...campaigns.values()],target,delta:active.reduce((n,p)=>n+p.profit,0)-target,common}
}

const periodUnitFields=['net','turn','accrued','ads','estimatedAds','shared','cost','tax','profit'];
function periodUnits(report,costs,apiByMonth,mappingByMonth) {
  const months=[...new Set(report.ledger.map(row=>row.month))].sort();
  const products=new Map(), byMonth=new Map();
  const empty=()=>Object.fromEntries(periodUnitFields.map(field=>[field,0]));
  const add=(to,from)=>{for(const field of periodUnitFields)to[field]+=from[field]};
  for(const month of months){
    const result=units(report,month,costs,apiByMonth?.get(month),mappingByMonth?.get(month));
    const monthly=empty();
    for(const row of result.products){
      if(!products.has(row.a))products.set(row.a,{a:row.a,...empty()});
      const product=products.get(row.a);
      add(product,row);
      add(monthly,row);
      if(row.net!==0&&row.a&&costs.get(row.a)==null)product.missingCost=true;
    }
    byMonth.set(month,monthly);
  }
  const total=empty();
  const items=[...products.values()].sort((a,b)=>b.turn-a.turn||a.a.localeCompare(b.a));
  for(const row of items)add(total,row);
  const rounding=Math.round(total.accrued*.06)-total.tax;
  if(items.length&&rounding){
    items[0].tax+=rounding;
    items[0].profit-=rounding;
    total.tax+=rounding;
    total.profit-=rounding;
  }
  return {items,total,byMonth,rounding};
}
