(() => {
const metrics = [
  ['shows', 'Показы всего'],
  ['search', 'Показы в поиске и каталоге'],
  ['ctr', 'Конверсия из поиска и каталога в карточку', true],
  ['visits', 'Посещения карточки товара'],
  ['cardRate', 'Конверсия из карточки в корзину', true],
  ['cardCart', 'Добавления из карточки в корзину'],
  ['cart', 'Добавления в корзину всего'],
  ['orderRate', 'Конверсия из корзины в заказ', true],
  ['orders', 'Заказано товаров'],
  ['buyRate', 'Конверсия из заказа в выкуп', true],
  ['bought', 'Выкуплено товаров']
];
const optionalMetrics = [
  ['nativeCpo', ['CPO','CPO (₽)','CPO, ₽','Стоимость заказа (CPO)']],
  ['adSpend', ['Расходы на продвижение','Расходы на рекламу','Расходы на продвижение, ₽','Расходы на рекламу, ₽']]
];
const importedMetrics = [...metrics,...optionalMetrics];
const technical = [
  ['technicalCtr','CTR, %',true,'Переходы в карточку / показы всего'],
  ['technicalCcr','CCR, %',true,'Добавления в корзину всего / переходы в карточку'],
  ['technicalOcr','OCR, %',true,'Заказано товаров / добавления в корзину всего'],
  ['technicalCpo','CPO, ₽',false,'CPO из отчёта или расходы на продвижение / заказанные товары']
];
const ratio = (a,b) => a!=null && b>0 ? a/b : null;
const norm = value => String(value ?? '').toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
const get = id => document.getElementById(id);
function element(tag, text) {
  const node = document.createElement(tag);
  if (text != null) node.textContent = text;
  return node;
}
const number = new Intl.NumberFormat('ru-RU', {maximumFractionDigits: 2});
const percent = new Intl.NumberFormat('ru-RU', {style: 'percent', maximumFractionDigits: 2});
const changePercent = new Intl.NumberFormat('ru-RU', {style: 'percent', maximumFractionDigits: 2, signDisplay: 'exceptZero'});
const display = (value, rate, key) => value == null ? '—' : key==='technicalCpo' ? rub(value) : (rate ? percent : number).format(value);
const isFunnel = book => book.SheetNames.some(name => norm(name) === 'по товарам');
const slots = Array.from(document.querySelectorAll('[data-f-slot]'), card => ({
  card, input: card.querySelector('input'), remove: card.querySelector('button'),
  status: card.querySelector('[role="status"]'), revision: 0, report: null, busy: false
}));
const identity = product => product.sku + '|' + product.scheme;

function parse(book) {
  const sheet = book.SheetNames.find(name => norm(name) === 'по товарам');
  if (!sheet) throw Error('Нужен отчёт Ozon «По товарам». Выберите «Скачать → Отчёт за период» в разделе аналитики.');
  const rows = XLSX.utils.sheet_to_json(book.Sheets[sheet], {header: 1, blankrows: true});
  const header = rows.findIndex(row => row.map(norm).includes('sku') && row.map(norm).includes('артикул'));
  if (header < 0) throw Error('Не найдены заголовки SKU и «Артикул». Скачайте исходный отчёт Ozon за период.');
  const names = Array.from(rows[header], norm);
  const subheader = Array.from(rows[header + 1] || [], norm);
  const columns = new Map(metrics.map(([key, label]) => [key, Math.max(names.indexOf(norm(label)), subheader.indexOf(norm(label)))]));
  const missing = metrics.filter(([key]) => columns.get(key) < 0);
  if (missing.length === metrics.length) throw Error('Не найдены показатели воронки. В Ozon выберите набор «Все показатели».');
  for (const [key, labels] of optionalMetrics) {
    columns.set(key,Math.max(...labels.map(label=>Math.max(names.indexOf(norm(label)),subheader.indexOf(norm(label))))));
  }
  const sku = names.indexOf('sku'), article = names.indexOf('артикул'), scheme = names.indexOf('схема работы');
  const candidates = new Map();
  for (const row of rows.slice(header + 1)) {
    if (!/^\d+$/.test(String(row[sku] ?? '').trim())) continue;
    const product = {sku: String(row[sku]).trim(), article: String(row[article] || row[sku]).trim(), name: String(row[0] || ''), scheme: String(row[scheme] || '').split(',').map(part => part.trim()).sort().join(', ')};
    for (const [key, , rate] of importedMetrics) {
      const value = row[columns.get(key)];
      const text = String(value ?? '').trim();
      const numeric = Number(text.replace(/\s/g, '').replace(',', '.').replace(/[%₽]$/, ''));
      product[key] = text && Number.isFinite(numeric) && numeric >= 0 ? (rate && text.endsWith('%') ? numeric / 100 : numeric) : null;
    }
    product.technicalCtr=ratio(product.visits,product.shows);
    product.technicalCcr=ratio(product.cart,product.visits);
    product.technicalOcr=ratio(product.orders,product.cart);
    product.technicalCpo=product.nativeCpo??ratio(product.adSpend,product.orders);
    const key = identity(product);
    const group = candidates.get(key) || [];
    group.push(product);
    candidates.set(key, group);
  }
  // The exports can repeat empty rows for the same SKU and scheme.
  const active = product => importedMetrics.some(([key]) => product[key] > 0);
  const products = new Map();
  const ambiguous = new Set();
  for (const [key, group] of candidates) {
    const withActivity = group.filter(active);
    if (withActivity.length <= 1) products.set(key, withActivity[0] || group[0]);
    else {
      const first = withActivity[0];
      if (withActivity.every(product => importedMetrics.every(([metric]) => product[metric] === first[metric]))) products.set(key, first);
      else ambiguous.add(key);
    }
  }
  // Ozon can include a zero row without a scheme alongside an active row with a scheme.
  const activeSkus = new Set([...products.values()].filter(active).map(product => product.sku));
  for (const [key, product] of products) {
    if (!product.scheme && !active(product) && activeSkus.has(product.sku)) products.delete(key);
  }
  if (!products.size) throw Error('В отчёте нет пригодных строк товаров. Проверьте период, фильтры и группировку «По товарам».');
  const period = String(rows.slice(0, header).flat().find(value => /^период\s*[:：]/i.test(String(value).trim())) || '').replace(/^\s*период\s*[:：]\s*/i, '');
  const dates = [...period.matchAll(/(\d{2})\.(\d{2})\.(\d{4})/g)].map(match => Number(match[3] + match[2] + match[1]));
  return {products, ambiguous, period, start: dates[0], end: dates[1] ?? dates[0], missing};
}

function reports() {
  const loaded = slots.filter(slot => slot.report).map(slot => slot.report);
  // Fall back to the labeled slot order if an export has no readable dates.
  return loaded.every(report => report.start) ? loaded.sort((a, b) => a.start - b.start || a.end - b.end) : loaded;
}

function pick(report, choice) {
  const key = identity(choice);
  if (report.ambiguous.has(key)) return null;
  if (report.products.has(key)) return report.products.get(key);
  const sameSku = [...report.products.values()].filter(product => product.sku === choice.sku);
  const ambiguousSku = [...report.ambiguous].some(candidate => candidate.startsWith(choice.sku + '|'));
  return sameSku.length === 1 && !ambiguousSku ? sameSku[0] : null;
}

function funnel(out, product) {
  const efficiency=element('dl');efficiency.className='f-technical';
  for(const [key,label,rate,formula] of technical){
    const item=element('div');
    const description=element('dd',formula);description.className='f-formula';
    item.append(element('dt',label),element('dd',display(product[key],rate,key)),description);
    efficiency.append(item);
  }
  out.append(efficiency);
  if(product.technicalCpo==null)out.append(element('p','В этой выгрузке нет CPO или суммы рекламных расходов по товару для расчёта.'));
  const stages = [
    ['Показы', product.shows, 'В поиске и каталоге: ' + display(product.search)],
    ['Переходы в карточку', product.visits, 'CTR поиска и каталога: ' + display(product.ctr, true)],
    ['Добавления в корзину', product.cart ?? product.cardCart, (product.cart == null ? 'Только из карточки' : 'Из карточки: ' + display(product.cardCart)) + ' · Конверсия из карточки: ' + display(product.cardRate, true)],
    ['Заказано товаров', product.orders, 'Конверсия из корзины: ' + display(product.orderRate, true)],
    ['Выкуплено товаров', product.bought, 'Доля выкупа: ' + display(product.buyRate, true)]
  ];
  const chart = element('div');
  chart.className = 'f-stages';
  for (const [i, [title, value, note]] of stages.entries()) {
    const stage = element('div');
    stage.className = 'f-stage';
    stage.style.setProperty('--accent', ['#186467', '#17756c', '#287858', '#427d42', '#607c32'][i]);
    const head = element('div');
    head.append(element('b', title), element('strong', display(value)));
    const bar = element('div');
    bar.className = 'f-bar';
    const fill = element('i');
    fill.style.width = (product.shows > 0 && value != null ? Math.min(100, value / product.shows * 100) : 0) + '%';
    bar.append(fill);
    stage.append(head, bar, element('small', note));
    chart.append(stage);
  }
  out.append(chart);
}

function comparison(out, periods, products) {
  const heading = element('h4', 'Сравнение периодов');
  const table = element('table');
  const header = table.createTHead().insertRow();
  header.append(element('th', 'Показатель'));
  for (const [i, report] of periods.entries()) {
    if (i) {
      const cell = element('th', 'Динамика');
      cell.className = 'f-delta';
      header.append(cell);
    }
    const cell = element('th', report.period || 'Отчёт ' + report.slot);
    const scheme = products[i]?.scheme;
    if (scheme) cell.append(element('small', scheme));
    header.append(cell);
  }
  const body = table.createTBody();
  for (const [key, label, rate, formula] of [...technical,...metrics]) {
    const row = body.insertRow();
    const title = element('th', label);
    title.scope = 'row';
    if(formula){title.title=formula;row.className='f-technical-row'}
    row.append(title);
    for (const [i, product] of products.entries()) {
      const current = product?.[key];
      if (i) {
        const previous = products[i - 1]?.[key];
        const delta = previous > 0 && current != null ? (current - previous) / previous : null;
        const cell = row.insertCell();
        cell.className = 'f-delta' + (delta > 0 ? ' f-up' : delta < 0 ? ' f-down' : '');
        cell.textContent = delta == null ? '—' : changePercent.format(delta);
        if (delta == null) cell.title = 'Нет значения или предыдущий показатель равен нулю';
      }
      row.insertCell().textContent = display(current, rate, key);
    }
  }
  const scroll = element('div');
  scroll.className = 'f-compare';
  scroll.tabIndex = 0;
  scroll.setAttribute('aria-label', 'Таблица сравнения показателей воронки');
  scroll.append(table);
  out.append(heading, scroll, element('small', 'Динамика показывает относительное изменение к предыдущему периоду, в том числе для конверсий. «—» означает, что показателя нет в файле или база для расчёта равна нулю.'));
  if(products.some(product=>product&&product.technicalCpo==null))out.append(element('p','Для CPO нужен готовый показатель из отчёта или сумма расходов на продвижение по товару.'));
  const schemes = new Set(products.filter(Boolean).map(product => product.scheme).filter(Boolean));
  if (schemes.size > 1) out.append(element('p', 'Схемы работы в выгрузках различаются. При сравнении учитывайте фильтры Ozon.'));
  if (products.some(product => !product)) {
    out.append(element('p', 'В одном или нескольких периодах нет однозначной строки для выбранного SKU и схемы работы.'));
  }
  if (periods.some((report, i) => i && report.start && periods[i - 1].end >= report.start) || periods.some(report => !report.start)) {
    out.append(element('p', periods.some(report => !report.start) ? 'В одном из файлов даты периода не распознаны. Сравнение показано в порядке полей загрузки.' : 'Периоды частично или полностью пересекаются. Проверьте даты в заголовках.'));
  }
}

function draw(periods = reports()) {
  const choice = get('f-products').selectedOptions[0]?.product;
  if (!choice) return;
  const out = get('f-chart');
  out.replaceChildren(element('small', 'SKU ' + choice.sku + (choice.scheme ? ' · ' + choice.scheme : '')), element('h3', choice.article), element('p', choice.name));
  const products = periods.map(report => pick(report, choice));
  if (periods.length === 1) {
    out.append(element('small', periods[0].period || periods[0].filename));
    funnel(out, products[0]);
  } else comparison(out, periods, products);
}

function refresh() {
  const periods = reports(), list = get('f-products'), selected = list.value;
  get('f-layout').hidden = !periods.length;
  get('f-layout').classList.toggle('f-layout-compare', periods.length > 1);
  if (!periods.length) return;
  const choices = new Map(), chosenSkus = new Set(), perSku = new Map();
  for (const report of periods) {
    const found = new Set();
    for (const product of report.products.values()) {
      perSku.set(product.sku, perSku.get(product.sku) !== false && !found.has(product.sku));
      found.add(product.sku);
    }
  }
  for (const report of [...periods].reverse()) {
    for (const product of report.products.values()) {
      const key = identity(product);
      if (periods.length > 1 && !product.scheme && periods.some(other => [...other.products.values()].some(item => item.sku === product.sku && item.scheme))) continue;
      const onlyOnePerPeriod = perSku.get(product.sku);
      if (!choices.has(key) && (!onlyOnePerPeriod || !chosenSkus.has(product.sku))) {
        choices.set(key, product);
        chosenSkus.add(product.sku);
      }
    }
  }
  // Retain a choice even when all rows have an unspecified scheme in the newest file.
  if (!choices.size) for (const report of periods) for (const product of report.products.values()) choices.set(identity(product), product);
  list.replaceChildren(...[...choices].map(([key, product]) => {
    const opt = element('option', product.article + ' · ' + product.sku + (product.scheme ? ' · ' + product.scheme : ''));
    opt.value = key;
    opt.product = product;
    return opt;
  }));
  list.value = choices.has(selected) ? selected : list.options[0].value;
  draw(periods);
}

function updateStatus(slot, text, state) {
  slot.card.dataset.state = state;
  slot.status.textContent = text;
  slot.remove.hidden = !slot.report && !slot.busy;
}
async function load(slot, filename, getBook) {
  const revision = ++slot.revision;
  slot.busy = true;
  updateStatus(slot, 'Читаем ' + filename + '…', 'loading');
  try {
    const book = await getBook();
    if (revision !== slot.revision) return;
    const result = parse(book);
    slot.report = {...result, filename, slot: slots.indexOf(slot) + 1};
    slot.busy = false;
    const caption = (result.period || 'Период не указан') + ' · ' + result.products.size + ' строк';
    const warning = result.missing.length ? ' · Отчёт неполный. Для всех метрик выберите «Все показатели».' : '';
    const duplicates = result.ambiguous.size ? ' · Пропущены неоднозначные строки: ' + result.ambiguous.size + '.' : '';
    updateStatus(slot, caption + warning + duplicates, warning || duplicates ? 'partial' : 'ready');
    refresh();
  } catch (error) {
    if (revision !== slot.revision) return;
    slot.busy = false;
    updateStatus(slot, 'Не удалось загрузить «' + filename + '». ' + error.message + (slot.report ? ' В этом поле оставлен отчёт за ' + (slot.report.period || slot.report.filename) + '.' : ''), 'error');
  }
}
function loadFile(slot, file) {
  if (!file) return;
  return load(slot, file.name, async () => {
    if (!/\.xlsx$/i.test(file.name)) throw Error('Выберите файл .xlsx.');
    try {
      return readOzonWorkbook(await file.arrayBuffer());
    } catch {
      throw Error('Файл не удалось прочитать как Excel. Скачайте .xlsx заново.');
    }
  });
}
for (const slot of slots) {
  slot.input.onchange = event => {
    const file = event.target.files[0];
    event.target.value = '';
    loadFile(slot, file);
  };
  slot.remove.onclick = () => {
    ++slot.revision;
    slot.busy = false;
    slot.report = null;
    updateStatus(slot, '', 'empty');
    refresh();
  };
  const zone = slot.input.closest('label');
  zone.ondragover = event => {event.preventDefault(); zone.classList.add('drag');};
  zone.ondragleave = () => zone.classList.remove('drag');
  zone.ondrop = event => {
    event.preventDefault();
    zone.classList.remove('drag');
    loadFile(slot, event.dataTransfer.files[0]);
  };
}
get('f-products').onchange = () => draw();
window.funnelProducts = () => reports().flatMap(report => [...report.products.values()]);
window.isFunnelWorkbook = isFunnel;
window.addFunnelWorkbook = async (book, filename) => {
  const slot = slots.find(item => !item.report && !item.busy);
  if (!slot) throw Error('Все три поля воронки заняты. Замените один из файлов во вкладке «Воронка продаж».');
  await load(slot, filename, () => book);
  return Boolean(slot.report);
};
})();
