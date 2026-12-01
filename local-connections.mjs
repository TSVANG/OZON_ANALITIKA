import {setTimeout as delay} from 'node:timers/promises';
import {api} from './service.mjs';

const sellerUrl = 'https://api-seller.ozon.ru';
const saved = {seller: null, performance: null};
const json = (body,status=200) => Response.json(body,{status,headers:{'Cache-Control':'no-store'}});
let checkingFinance = false;
let nextFinanceRequest = 0;

export async function localApi(request) {
  const origin = new URL(request.url).origin;
  if (request.method !== 'POST' || request.headers.get('origin') !== origin ||
      request.headers.get('content-type')?.split(';')[0] !== 'application/json') {
    return json({error:'Откройте приложение по локальному адресу.'},403);
  }
  const input = await request.json();
  const {op,kind} = input;
  const forward = body => api(new Request(request.url,{
    method:'POST',headers:request.headers,body:JSON.stringify(body)
  }));

  if (op === 'local-status') return json({seller:!!saved.seller,performance:!!saved.performance});
  if (op === 'local-forget' && Object.hasOwn(saved,kind)) {
    saved[kind] = null;
    return json({connected:false});
  }
  if (op === 'local-connect' && Object.hasOwn(saved,kind)) {
    const client = typeof input.client === 'string' ? input.client.trim() : '';
    const secret = typeof input.secret === 'string' ? input.secret.trim() : '';
    if (!client || !secret || client.length > 200 || secret.length > 512) {
      return json({error:'Введите Client ID и соответствующий ключ Ozon.'},400);
    }
    const result = await forward({op:kind === 'seller' ? 'seller-check' : 'token',client,secret});
    if (kind === 'performance' && result.status === 401) {
      return json({error:'Ozon отклонил рекламные доступы (401). Используйте пару из Performance API.'},401);
    }
    if (!result.ok) return result;
    const verified = await result.json();
    if (kind === 'performance' && !verified.access_token) return json({error:'Ozon не вернул токен Performance.'},502);
    saved[kind] = {client,secret};
    return json({connected:true,total:verified.total??null});
  }
  if (op === 'local-finance-day') {
    if (!saved.seller) return json({error:'Сначала подключите Seller API.'},401);
    const date = input.date;
    const parsed = typeof date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(date) ? new Date(date+'T00:00:00Z') : null;
    if (!parsed || Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0,10) !== date) {
      return json({error:'Выберите корректную дату начислений.'},400);
    }
    if (checkingFinance || Date.now() < nextFinanceRequest) return json({error:'Подождите несколько секунд перед следующей сверкой.'},429);
    checkingFinance = true;
    try {
      return await financeDay(date,saved.seller);
    } finally {
      nextFinanceRequest = Math.max(nextFinanceRequest,Date.now()+2000);
      checkingFinance = false;
    }
  }
  if (op === 'token' && !input.client && !input.secret) {
    if (!saved.performance) return json({error:'Сначала подключите Performance API в блоке «Доступы Ozon».'},400);
    return forward({op,...saved.performance});
  }
  return forward(input);
}

async function financeDay(date, credentials) {
  const ids = new Map(), cursors = new Set();
  let cursor = '';
  for (let page=0; page<20; page++) {
    if (page) await delay(2000);
    const response = await fetch(sellerUrl+'/v1/finance/accrual/by-day',{
      method:'POST',redirect:'error',signal:AbortSignal.timeout(25000),
      headers:{'Client-Id':credentials.client,'Api-Key':credentials.secret,'Content-Type':'application/json'},
      body:JSON.stringify({date,last_id:cursor})
    });
    if (!response.ok) {
      if (response.status === 429) {
        const seconds = Number(response.headers.get('Retry-After'));
        nextFinanceRequest = Date.now()+1000*(seconds > 0 ? seconds : 60);
      }
      return json({error:'Финансовый Seller API вернул HTTP '+response.status+'.'},response.status);
    }
    const body = await response.json();
    if (!Array.isArray(body.accruals) || typeof body.last_id !== 'string') {
      return json({error:'Не удалось проверить структуру ответа начислений Ozon.'},502);
    }
    for (const row of body.accruals) {
      const amount = String(row.total_amount?.amount ?? '');
      if (row.date !== date || row.total_amount?.currency !== 'RUB' || !/^-?\d+(?:\.\d{1,2})?$/.test(amount) || row.accrual_id == null) {
        return json({error:'В ответе Ozon не подтверждены дата, сумма или номер начисления.'},502);
      }
      const cents = Math.round(Number(amount)*100), id = String(row.accrual_id);
      if (!Number.isSafeInteger(cents) || ids.has(id) && ids.get(id) !== cents) {
        return json({error:'В ответе Ozon конфликтуют суммы начислений.'},502);
      }
      ids.set(id,cents);
    }
    cursor = body.last_id;
    if (!cursor) {
      const total = [...ids.values()].reduce((sum,cents)=>sum+cents,0);
      return json({date,total,count:ids.size});
    }
    if (cursors.has(cursor)) return json({error:'Ozon повторил страницу начислений. Итог дня не рассчитан.'},502);
    cursors.add(cursor);
  }
  return json({error:'Достигнут предел страниц. Итог дня не рассчитан.'},502);
}

