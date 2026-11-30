(()=>{
const seller=byId('seller-connect'), form=byId('seller-form');
const direct=location.hostname==='tsvang.github.io';
const server=location.protocol!=='file:';
form.hidden=!server;
if(!server)byId('seller-status').textContent='Для проверки Seller API откройте серверную версию или запустите «Запустить сайт.cmd» на компьютере.';
form.onsubmit=async e=>{
  e.preventDefault();
  const button=form.querySelector('button'), status=byId('seller-status'), field=byId('seller-key');
  const client=byId('seller-id').value.trim(), secret=field.value.trim();
  if(!/^\d{1,20}$/.test(client)||!secret||secret.length>512){status.textContent='Введите числовой Client ID и API-ключ Seller.';return}
  field.value='';button.disabled=true;status.textContent='Проверяем доступ к каталогу Ozon…';
  try{
    const response=await (direct
      ? fetch('https://api-seller.ozon.ru/v3/product/list',{
          method:'POST',credentials:'omit',redirect:'error',cache:'no-store',
          headers:{'Client-Id':client,'Api-Key':secret,'Content-Type':'application/json'},
          body:JSON.stringify({filter:{visibility:'ALL'},limit:1,last_id:''})
        })
      : fetch('/performance',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({op:'seller-check',client,secret})}));
    if(!response.ok)throw Error('Seller API вернул HTTP '+response.status+'. Проверьте Client ID и права ключа.');
    const result=await response.json();
    if(direct&&!Array.isArray(result.result?.items))throw Error('Не удалось подтвердить доступ к каталогу.');
    const total=direct?result.result.total:result.total;
    status.textContent=total==null?'Seller API подключается.':'Seller API подключается. Товаров в каталоге: ' +total+'.';
  }catch(err){status.textContent=err instanceof TypeError?'Не удалось связаться с Seller API. Проверьте соединение и повторите запрос.':err.message}finally{button.disabled=false}
};

const sheetHeaders=['SKU','Артикул','Себестоимость, ₽/шт.'];
function catalog(){
 const items=new Map();
 const add=(sku,article)=>{
   if(!sku||!article)return;
   const articles=items.get(sku)||new Set();
   articles.add(article);items.set(sku,articles);
 };
 for(const r of current?.ledger||[])add(r.sku.trim(),r.a);
 for(const r of window.funnelProducts())add(r.sku,r.article);
 return items;
}
byId('cost-template').onclick=()=>{
 const items=catalog();
 if(!items.size){byId('cost-status').textContent='Сначала загрузите отчёт по начислениям или воронке с данными по SKU.';return}
 const rows=[sheetHeaders];
 for(const [sku,articles] of items)for(const a of articles)rows.push([sku,a,costs.get(a)??null]);
 const book=XLSX.utils.book_new(),sheet=XLSX.utils.aoa_to_sheet(rows);
 sheet['!cols']=[{wch:18},{wch:25},{wch:24}];
 XLSX.utils.book_append_sheet(book,sheet,'Себестоимость');
 XLSX.writeFile(book,'Ozon-себестоимость.xlsx');
};
byId('cost-file').onchange=async e=>{
 const file=e.target.files[0];e.target.value='';if(!file)return;
 const status=byId('cost-status');
 try{
   const book=XLSX.read(await file.arrayBuffer(),{type:'array',nodim:true});
   const sheet=book.Sheets['Себестоимость'];
   if(!sheet)throw Error('Нужен лист «Себестоимость» из шаблона.');
   const rows=XLSX.utils.sheet_to_json(sheet,{header:1,blankrows:true});
   if(!sheetHeaders.every((name,i)=>String(rows[0]?.[i]??'').trim()===name))throw Error('Сохраните заголовки столбцов из шаблона.');
   const items=catalog(),updates=new Map();
   for(const [i,row] of rows.slice(1).entries()){
     const [skuRaw,aRaw,costRaw]=row,n=String(costRaw??'').trim().replace(/\s/g,'').replace(',','.');
     if(!n)continue;
     const sku=String(skuRaw??'').trim(),a=String(aRaw??'').trim();
     if(!items.get(sku)?.has(a))throw Error('Строка '+(i+2)+'. SKU и артикул отсутствуют в загруженных отчётах.');
     const cost=Number(n);
     if(!/^\d+(?:\.\d{1,2})?$/.test(n)||!Number.isSafeInteger(Math.round(cost*100)))throw Error('Строка '+(i+2)+'. Укажите цену от 0 с точностью до копеек.');
     if(updates.has(a)&&updates.get(a)!==cost)throw Error('Для артикула '+a+' указаны разные цены. Задайте одну цену для его SKU.');
     updates.set(a,cost);
   }
   if(!updates.size)throw Error('В файле нет заполненных цен.');
   for(const [a,cost] of updates)costs.set(a,cost);
   let saved=true;try{localStorage.setItem(key,JSON.stringify([...costs]))}catch{saved=false}
   status.textContent='Обновлено артикулов: '+updates.size+'.'+(saved?' Цены сохранены в браузере.':' Цены действуют в этом окне.');
   render();
 }catch(err){status.textContent=err.message}
};
})();


