// Run with Node.js: node tests/checkout-unit.cjs
// Minimal DOM adapters exercise application logic without a browser or network.
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const source = fs.readFileSync(path.join(__dirname, '../index.html'), 'utf8').match(/<script>([\s\S]*?)<\/script>/)[1];
class Element {
  constructor() { this.parentElement = { hidden: false }; this.value = ''; this.style = {}; this.dataset = {}; this.children = []; this.listeners = {}; this.textContent = ''; }
  addEventListener(type, callback) { this.listeners[type] = callback; }
  append(...children) { this.children.push(...children); }
  replaceChildren() { this.children = []; }
  closest() { return this; }
  scrollIntoView() {}
  focus() {}
  setAttribute() {}
  get lastElementChild() { return this.children.at(-1); }
}
function setup() {
  const elements = new Map();
  const get = id => { if (!elements.has(id)) elements.set(id, new Element()); return elements.get(id); };
  const radios = ['宅配', '面交'].map(value => Object.assign(new Element(), { value, dataset: { fee: value === '宅配' ? '65' : '0' } }));
  let selected = radios[0];
  radios.forEach(radio => Object.defineProperty(radio, 'checked', { get: () => selected === radio, set: value => { if (value) selected = radio; } }));
  const document = {
    getElementById: get,
    querySelector: selector => selector.includes('name="shipping"') ? selector.includes(':checked') ? selected : radios.find(r => selector.includes(`value="${r.value}"`)) : get(selector),
    querySelectorAll: selector => selector === 'input[name="shipping"]' ? radios : ['customerName', 'customerPhone', 'customerAddress', 'customerNote'].map(get),
    createElement: () => new Element()
  };
  const requests = [];
  let mode = 'success';
  let release;
  const context = vm.createContext({ document, console, navigator: { userAgent: 'unit-test' }, window: { addEventListener() {} }, fetch: async (url, options = {}) => {
    if (options.method !== 'POST') return { json: async () => ({ status: 'success', products: [] }) };
    requests.push(JSON.parse(options.body));
    if (mode === 'network') throw Error('simulated disconnect');
    if (mode === 'pending') await new Promise(resolve => { release = resolve; });
    return { text: async () => JSON.stringify(mode === 'reject' ? { status: 'error', retrySafe: true, message: '庫存不足' } : mode === 'duplicate' ? { status: 'duplicate' } : mode === 'no-id' ? { status: 'success' } : { status: 'success', orderId: 'TEST-' + requests.length }) };
  } });
  vm.runInContext(source, context);
  const run = code => vm.runInContext(code, context);
  run(`products = [{id:'veg',name:'蔬菜',unit:'份',price:100,shippingType:'normal',remainingQty:20},{id:'dumpling',name:'水餃',unit:'包',price:250,shippingType:'frozen',remainingQty:20},{id:'pickle',name:'酸菜',unit:'罐',price:150,shippingType:'chilled',remainingQty:20}]; sortedProducts = products; updateTotals();`);
  const qty = (id, count) => run(`setQty(${JSON.stringify(id)}, ${count})`);
  const customer = () => { get('customerName').value = '測試姓名'; get('customerPhone').value = '0912345678'; get('customerAddress').value = '測試地址'; };
  return { get, run, qty, customer, requests, radios, mode: value => { mode = value; }, release: () => release() };
}

(async()=>{
 const t=setup();
 t.run("websiteSettings.shippingDays='週一～週五'; updateShippingScheduleText()");
 assert.match(t.get('shippingDaysText').textContent,/週一～週五/);
 assert.match(t.get('receiptScheduleHint').textContent,/週一～週五/);
 t.run("products=[{id:'veg',name:'四季豆',unit:'份',price:95,shippingType:'normal'},{id:'dumpling',name:'野莧豬肉水餃',unit:'顆',price:11,shippingType:'frozen',remainingQty:60},{id:'cold',name:'冷藏商品',tag:'倆口田選物',unit:'包',price:100,shippingType:'chilled'},{id:'jar',name:'農婦香鬆',unit:'罐',price:250,shippingType:'normal'}];sortedProducts=products;state.quantities={};renderProducts()");
 assert.match(t.get('productList').innerHTML,/冷藏商品/);
 assert.match(t.get('productList').innerHTML,/data-quick-qty="20"/);
 t.qty('veg',2);t.qty('dumpling',20);
 t.run("activeShopCategory='dumplings';renderProducts()");
 assert.doesNotMatch(t.get('productList').innerHTML,/四季豆/);
 assert.match(t.get('productList').innerHTML,/value="20"/);
 t.get('productList').listeners.click({target:{closest:()=>({dataset:{quickQty:'50',productId:'dumpling'}})}});
 assert.equal(t.run("state.quantities.dumpling"),60);
 t.run("activeShopCategory='all';renderProducts()");
 assert.match(t.get('productList').innerHTML,/value="2"/);
 assert.equal(t.get('stickyGrandTotal').textContent,'1075 元');
 t.qty('cold',1);t.run("checkoutGroup='lowTemp'; updateTotals()");
 assert.equal(t.get('grandTotal').textContent,'920 元');
 t.run("isSubmittingOrder=true");
 t.get('productList').listeners.click({target:{closest:()=>({dataset:{quickQty:'20',productId:'dumpling'}})}});
 assert.equal(t.run('state.quantities.dumpling'),60);
 t.run("isSubmittingOrder=false");
 t.customer();await t.run('prepareSavedOrder()');
 assert.equal(t.requests.length,1);
 assert.deepEqual(t.requests[0].items.map(i=>i.id),['dumpling','cold']);
 assert.equal(t.requests[0].total,920);
 assert.equal(t.run('state.quantities.veg'),2);
 assert.match(t.run('savedOrders[0].text'),/920元/);
 assert.match(t.get('productList').innerHTML,/value="2"/);

 const detail=t.run("renderProductDetails({name:'野莧豬肉水餃',unit:'顆'})");
 assert.match(detail,/<details class="product-details">/);
 assert.match(detail,/充分加熱至內餡熟透/);
 assert.doesNotMatch(detail,/保存期限|完整成分/);
 assert.match(detail,/50顆一包/);
 assert.match(detail,/零散訂購建議20顆一包/);
 assert.match(detail,/內餡食材/);
 assert.match(detail,/野莧菜（鳥莧）、台灣豬肉、鹽/);
 assert.match(detail,/冷凍保存/);
 assert.match(t.run("renderProductDetails({name:'咸豐豬肉水餃',unit:'顆'})"),/大花咸豐草、台灣豬肉、鹽/);
 assert.match(t.run("renderProductDetails({name:'農夫田園水餃',unit:'顆'})"),/四季豆、羽衣甘藍、台灣豬肉、鹽/);
 assert.match(t.run("renderProductDetails({name:'農婦香鬆',unit:'罐'})"),/建議冷藏保存/);
 assert.match(t.run("renderProductDetails({name:'日曬菜脯',unit:'份'})"),/乾燥陰涼處/);
 assert.doesNotMatch(t.run("renderProductDetails({name:'韓國芝麻葉香料粉',unit:'份'})"),/個月|保存期限/);
 assert.match(t.run("renderProductDetails({name:'農婦香鬆',unit:'罐(25克)'})"),/燙青菜/);
 assert.match(t.run("renderProductDetails({name:'農婦日曬菜脯',unit:'份'})"),/煎蛋/);
 assert.match(t.run("renderProductDetails({name:'韓國芝麻葉香料粉',unit:'份'})"),/少量/);
 assert.match(t.run("renderProductDetails({name:'田園水餃',unit:'顆'})"),/當批食材/);
 assert.equal(t.run("renderProductDetails({name:'四季豆',unit:'份'})"),'');
 const escaped=t.run('renderProductDetails({name:"水餃",unit:"顆",ingredients:"<script>bad</script>",allergens:"芝麻",storageInstructions:"測試保存",shelfLife:"測試期限"})');
 assert.match(escaped,/&lt;script&gt;/);
 assert.doesNotMatch(escaped,/<script>/);
 assert.match(escaped,/過敏原/);
 assert.match(escaped,/測試期限/);
 console.log('PASS expandable details, serving suggestions, seasonal batch note, omission of unconfirmed storage/ingredients, escaped product metadata.');

 console.log('PASS schedule setting, category filtering, chilled visibility, retained selections, quick quantity stock cap, submission lock, split checkout payload and payment receipt. All network mocked.');
})().catch(e=>{console.error(e);process.exitCode=1});

