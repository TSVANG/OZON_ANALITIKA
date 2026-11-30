const base='https://api-performance.ozon.ru/api/client';
const json=(value,status=200,headers={})=>Response.json(value,{status,headers:{'Cache-Control':'no-store',...headers}});
export async function api(request,env={}){
  if(request.method!=='POST'||request.headers.get('origin')!==new URL(request.url).origin||request.headers.get('content-type')?.split(';')[0]!=='application/json')return json({error:'Запрос разрешён только из приложения.'},403);
  const {op,client,secret,from,to,ids,uuid}=await request.json();
  if(op==='seller-check'){
    if(typeof client!=='string'||!/^\d{1,20}$/.test(client)||typeof secret!=='string'||!secret||secret.length>512)return json({error:'Введите Client ID и API-ключ Seller.'},400);
    const response=await fetch('https://api-seller.ozon.ru/v3/product/list',{
      method:'POST',redirect:'error',headers:{'Client-Id':client,'Api-Key':secret,'Content-Type':'application/json'},
      body:JSON.stringify({filter:{visibility:'ALL'},limit:1,last_id:''})
    });
    if(!response.ok)return json({error:'Seller API вернул HTTP '+response.status+'. Проверьте ключ и доступ к каталогу.'},response.status);
    const data=await response.json();
    return json({total:data.result?.total??null});
  }
  let endpoint,body;
  if(op==='token'){if(!(client||env.OZON_CLIENT_ID)||!(secret||env.OZON_CLIENT_SECRET))return json({error:'Введите Client ID и Client Secret из Ozon Performance.'},400);
    endpoint='/token';body={client_id:client||env.OZON_CLIENT_ID,client_secret:secret||env.OZON_CLIENT_SECRET,grant_type:'client_credentials'};
  }else if(op==='status'||op==='report'){
    if(!/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(uuid))return json({error:'Некорректный номер отчёта.'},400);
    endpoint=op==='status'?'/statistics/'+uuid:'/statistics/report?UUID='+uuid;
  }else{
    if(!/^\d{4}-\d{2}-\d{2}$/.test(from)||!/^\d{4}-\d{2}-\d{2}$/.test(to)||from.slice(0,7)!==to.slice(0,7)||from>to)return json({error:'Выберите один месяц.'},400);
    const query=new URLSearchParams({dateFrom:from,dateTo:to});
    if(op==='daily')endpoint='/statistics/daily/json?'+query;
    else if(op==='campaigns')endpoint='/campaign';
    else if(op==='cpc'&&Array.isArray(ids)&&ids.length&&ids.length<=10&&ids.every(id=>/^\d+$/.test(id))){endpoint='/statistics/json';body={campaigns:ids,dateFrom:from,dateTo:to,groupBy:'DATE'}}
    else if(op==='selected'){endpoint='/statistic/products/generate';body={from:from+'T00:00:00+03:00',to:to+'T23:59:59.999+03:00'}}
    else if(op==='all'){endpoint='/statistics/all_sku_promo/products/generate?'+new URLSearchParams({'timeBounds.from':from+'T00:00:00+03:00','timeBounds.to':to+'T23:59:59.999+03:00'})}
    else return json({error:'Неизвестная операция.'},400)
  }
  const headers={'Content-Type':'application/json'};if(op!=='token'){const token=request.headers.get('x-performance-token');if(!token)return json({error:'Требуется вход в Performance.'},401);headers.Authorization='Bearer '+token}
  const upstream=await fetch(base+endpoint,{method:body?'POST':'GET',headers,body:body?JSON.stringify(body):undefined,redirect:'error'});
  if(!upstream.ok)return json({error:'Ozon Performance вернул HTTP '+upstream.status+'.'},upstream.status,{'Retry-After':upstream.headers.get('retry-after')||'60'});
  if(op==='token'){const t=await upstream.json();return json({access_token:t.access_token})}
  return new Response(upstream.body,{headers:{'Content-Type':upstream.headers.get('content-type')||'application/octet-stream','Cache-Control':'no-store'}});
}

