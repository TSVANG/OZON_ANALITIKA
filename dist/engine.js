function accrualDay(value) {
  const pad = number => String(number).padStart(2,'0');
  if (typeof value === 'number') {
    const date = XLSX.SSF.parse_date_code(value);
    return date ? date.y+'-'+pad(date.m)+'-'+pad(date.d) : '';
  }
  const text = String(value??'').trim();
  const parts = text.match(/^(\d{2})[./](\d{2})[./](\d{4}|\d{2})\b/);
  if (parts) return (parts[3].length===2?'20':'')+parts[3]+'-'+parts[2]+'-'+parts[1];
  return text.match(/^\d{4}-\d{2}-\d{2}\b/)?.[0]||'';
}

function readOzonWorkbook(bytes) {
  // Some Ozon exports encode Cyrillic as XML character references in string cells.
  // Normalize non-ASCII references before SheetJS decodes the workbook.
  const entries = fflate.unzipSync(new Uint8Array(bytes));
  for (const path of Object.keys(entries)) {
    if (!/^xl\/(worksheets\/[^/]+|sharedStrings)\.xml$/.test(path)) continue;
    const xml = fflate.strFromU8(entries[path]);
    entries[path] = fflate.strToU8(xml.replace(/&#(x[\da-f]+|\d+);/gi,(match, digits)=>{
      const cp = digits[0].toLowerCase()==='x' ? parseInt(digits.slice(1),16) : Number(digits);
      return cp>=128 && cp<=0x10ffff ? String.fromCodePoint(cp) : match;
    }));
  }
  return XLSX.read(fflate.zipSync(entries,{level:0}),{type:'array',nodim:true});
}

function accrualMovement(type) {
  const label=String(type).trim().toLowerCase();
  if (label==='выручка' || label==='сумма реализации') return 'sale';
  if (label==='возврат выручки' || label==='возврат суммы реализации') return 'return';
  return '';
}

const marketplacePromoTypes = new Set([
  'оплата за клик',
  'продвижение с оплатой за заказ',
  'реклама в сети интернет на сайте',
  'внешнее продвижение',
  'ozon рассрочка'
]);
function isAdvertisingAccrual(group,type) {
  const label=String(type).trim().toLowerCase();
  if (group==='Продвижение и реклама') return !label.includes('подписк');
  if (group.trim().toLowerCase()!=='услуги маркетплейса и штрафы') return false;
  return marketplacePromoTypes.has(label) || /^рассылка пуш-уведомлений(?:\s*:|$)/u.test(label);
}

function readReport(bytes, book = readOzonWorkbook(bytes)) {
  const norm = x=>String(x??'').trim().toLocaleLowerCase('ru').replace(/ё/g,'е').replace(/\s+/g,' ');
  const fields = ['Группа услуг','Тип начисления','Артикул','Количество','Сумма итого, руб.'].map(norm);
  function numeric(x,context) {
    const value=Number(String(x??'').replace(/\s/g,'').replace(',','.'));
    if (!Number.isFinite(value)) throw Error('Проверьте число в строке '+context);
    return value;
  }
  for (const name of book.SheetNames) {
    const rows=XLSX.utils.sheet_to_json(book.Sheets[name],{header:1,blankrows:true});
    const header=rows.findIndex(r=>fields.every(f=>r.map(norm).includes(f)));
    if(header<0) continue;
    const cols=fields.map(f=>rows[header].map(norm).indexOf(f));
    const groups=new Map(reference.groups.map(s=>[s,0])), types=new Map(reference.types.map(s=>[s,0]));
    const products=new Map(reference.products.map(([s])=>[s,{sold:0,returned:0}]));
    const canonical=(map,key)=>map.has(key)?key:[...map.keys()].find(k=>norm(k)===norm(key))??key;
    const ledger=[], lookup=t=>rows[header].findIndex(h=>norm(h)===norm(t));
    const dateCol=lookup('Дата начисления'),skuCol=lookup('SKU'),idCol=lookup('ID начисления');
    let count=0;
    for(let i=header+1;i<rows.length;i++){
      const [g,t,a,q,v]=cols.map(c=>rows[i][c]);
      if(!g&&!t&&!a&&(v==null||v==='')) continue;
      if(!g&&!t) throw Error('Не удалось определить операцию в строке '+(i+1));
      const amount=Math.round(numeric(v,i+1)*100);
      const group=canonical(groups,String(g||'Без группы')), type=canonical(types,String(t||'Без типа'));
      const qty=numeric(q,i+1), movement=accrualMovement(type), day=accrualDay(rows[i][dateCol]);
      const article=a!=null&&String(a).trim()?canonical(products,String(a).trim()):'';
      groups.set(group,(groups.get(group)||0)+amount); types.set(type,(types.get(type)||0)+amount);
      if(article){
        const product=products.get(article)||{sold:0,returned:0};
        if(movement==='sale') product.sold+=qty;
        if(movement==='return') product.returned+=qty;
        products.set(article,product);
      }
      ledger.push({day,month:day.slice(0,7),a:article,sku:String(rows[i][skuCol]??''),id:String(rows[i][idCol]??''),g:group,t:type,q:qty,amount});
      count++;
    }
    if(!count) throw Error('В отчёте есть заголовки, но нет операций.');
    return {groups,types,products,ledger,count,period:rows.slice(0,header).flat().find(v=>typeof v==='string'&&/период/i.test(v))||name};
  }
  throw Error('Нужен отчёт по начислениям Ozon с колонками «Группа услуг», «Тип начисления», «Артикул», «Количество» и «Сумма итого, руб.».');
}
function calculate(report,costs) {
  const accrued=[...report.groups.values()].reduce((sum,amount)=>sum+amount,0)/100;
  let cogs=0;
  for(const [a,p] of report.products) cogs+=(p.sold-p.returned)*(costs.get(a)??0);
  const tax=accrued*0.06;
  return {accrued,cogs,tax,profit:accrued-cogs-tax};
}

