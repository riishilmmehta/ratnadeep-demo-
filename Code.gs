const CONFIG = {
  SPREADSHEET_ID: 'PASTE_YOUR_GOOGLE_SHEET_ID_HERE',
  BUSINESS_NAME: 'My Business',
  CURRENCY: 'INR',
  TIMEZONE: 'Asia/Kolkata',
  OWNER_EMAIL: 'OWNER_EMAIL_HERE@gmail.com' // <-- change before deploying: low-stock alerts go here
};

const SCHEMAS = {
  Products: ['id','name','sku','category','sellingPrice','costPrice','gstRate','stock','reorderLevel','status','alertSent','createdAt','updatedAt'],
  Customers: ['id','name','phone','email','address','city','notes','createdAt','updatedAt'],
  Orders: ['id','orderDate','customerId','customerName','phone','subtotal','discount','taxableAmount','cgst','sgst','shipping','total','paymentStatus','paymentMethod','orderStatus','shippingAddress','notes','createdAt','updatedAt'],
  Order_Items: ['id','orderId','productId','productName','sku','quantity','unitPrice','gstRate','taxable','cgst','sgst','lineTotal'],
  Payments: ['id','orderId','date','amount','method','reference','status','notes','createdAt'],
  Expenses: ['id','date','category','description','amount','paymentMethod','createdAt'],
  Suppliers: ['id','name','contactPerson','phone','email','address','notes','createdAt','updatedAt'],
  Inventory: ['id','date','productId','productName','type','quantity','reason','reference','createdAt'],
  Shipments: ['id','orderId','courier','trackingNumber','dispatchDate','deliveryDate','status','notes','createdAt','updatedAt'],
  Activity_Logs: ['id','timestamp','action','entity','entityId','details','user'],
  Settings: ['key','value']
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(CONFIG.BUSINESS_NAME + ' | Seller Panel')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function include(file) { return HtmlService.createHtmlOutputFromFile(file).getContent(); }

function db_() {
  if (!CONFIG.SPREADSHEET_ID || CONFIG.SPREADSHEET_ID.indexOf('PASTE_') === 0) {
    throw new Error('Set SPREADSHEET_ID in Code.gs before deployment.');
  }
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}
function setupDatabase() {
  const ss=db_();
  Object.keys(SCHEMAS).forEach(name=>{
    let sh=ss.getSheetByName(name);
    if(!sh) sh=ss.insertSheet(name);
    const headers=SCHEMAS[name];
    if(sh.getLastRow()===0) sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#eaf0f7');
  });
  return {ok:true,message:'Database tabs and headers are ready.'};
}
function sheet_(name) {
  if(!SCHEMAS[name]) throw new Error('Unknown data table: '+name);
  const sh=db_().getSheetByName(name);
  if(!sh) throw new Error('Database not initialized. Run setupDatabase() once.');
  return sh;
}
function rows_(name) {
  const sh=sheet_(name), values=sh.getDataRange().getValues();
  if(values.length<2) return [];
  const headers=values[0];
  return values.slice(1).filter(r=>r.some(v=>v!=='')).map(r=>{
    const o={}; headers.forEach((h,i)=>o[h]=r[i] instanceof Date ? r[i].toISOString() : r[i]); return o;
  });
}
function id_(){ return Utilities.getUuid(); }
function now_(){ return new Date().toISOString(); }
function log_(action,entity,entityId,details){
  try { sheet_('Activity_Logs').appendRow([id_(),now_(),action,entity,entityId,details,Session.getActiveUser().getEmail()||'Authorized user']); } catch(e){}
}
function getInitialData(){
  setupGuard_();
  const data={}; Object.keys(SCHEMAS).forEach(n=>{if(n!=='Settings'&&n!=='Activity_Logs') data[n]=rows_(n);});
  data.businessName=CONFIG.BUSINESS_NAME; data.currency=CONFIG.CURRENCY;
  return data;
}
function setupGuard_(){ Object.keys(SCHEMAS).forEach(n=>sheet_(n)); }
function saveRecord(table,record){
  if(!SCHEMAS[table] || ['Activity_Logs','Settings'].includes(table)) throw new Error('This table cannot be edited here.');
  if(!record || typeof record!=='object') throw new Error('Invalid record.');
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try{
    const sh=sheet_(table), headers=SCHEMAS[table], data=sh.getDataRange().getValues();
    const key=String(record.id||id_()); record.id=key;
    if(headers.includes('updatedAt')) record.updatedAt=now_();
    if(headers.includes('createdAt')&&!record.createdAt) record.createdAt=now_();
    const row=headers.map(h=>record[h]===undefined?'':record[h]);
    let found=-1;
    for(let i=1;i<data.length;i++) if(String(data[i][0])===key){found=i+1;break;}
    if(found>0) sh.getRange(found,1,1,headers.length).setValues([row]);
    else sh.appendRow(row);
    log_(found>0?'UPDATE':'CREATE',table,key,record.name||record.id);
    return {ok:true,id:key,record:record};
  } finally { lock.releaseLock(); }
}
function deleteRecord(table,id){
  if(!SCHEMAS[table] || ['Activity_Logs','Settings'].includes(table)) throw new Error('This table cannot be deleted here.');
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try{
    const sh=sheet_(table), data=sh.getDataRange().getValues();
    for(let i=1;i<data.length;i++){
      if(String(data[i][0])===String(id)){sh.deleteRow(i+1);log_('DELETE',table,id,'Record deleted');return {ok:true};}
    }
    throw new Error('Record not found.');
  } finally {lock.releaseLock();}
}
function createOrder(payload){
  if(!payload || !Array.isArray(payload.items) || !payload.items.length) throw new Error('Add at least one product.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try{
    const products=rows_('Products'), productMap={}; products.forEach(p=>productMap[String(p.id)]=p);

    // Aggregate quantity per product FIRST so two cart lines for the same
    // saree can't each pass a stock check against the same un-decremented number.
    const qtyByProduct={};
    payload.items.forEach(it=>{
      const q=Math.floor(Number(it.quantity));
      if(!productMap[String(it.productId)] || q<1) throw new Error('Invalid product or quantity.');
      qtyByProduct[String(it.productId)]=(qtyByProduct[String(it.productId)]||0)+q;
    });
    Object.keys(qtyByProduct).forEach(pid=>{
      const p=productMap[pid];
      if(Number(p.stock)<qtyByProduct[pid]) throw new Error('Insufficient stock for '+p.name+'. Available: '+p.stock+', requested: '+qtyByProduct[pid]);
    });

    let subtotal=0; const items=[];
    payload.items.forEach(it=>{
      const p=productMap[String(it.productId)], q=Math.floor(Number(it.quantity));
      const price=Number(it.unitPrice!==undefined?it.unitPrice:p.sellingPrice);
      if(price<0 || !isFinite(price)) throw new Error('Invalid item price.');
      const line=price*q; subtotal+=line;
      items.push({id:id_(),orderId:'',productId:p.id,productName:p.name,sku:p.sku,quantity:q,unitPrice:price,
        gstRate:Number(p.gstRate)||0,lineTotal_pretax:line});
    });

    const discount=Math.max(0,Number(payload.discount)||0), shipping=Math.max(0,Number(payload.shipping)||0);
    if(discount>subtotal) throw new Error('Discount cannot exceed subtotal.');

    // GST is calculated on the taxable amount AFTER discount, allocated
    // proportionally across lines so each line's GST rate is respected.
    let orderCgst=0, orderSgst=0, taxableAmount=subtotal-discount;
    items.forEach(it=>{
      const lineShareOfSubtotal = subtotal>0 ? it.lineTotal_pretax/subtotal : 0;
      const lineTaxable = it.lineTotal_pretax - lineShareOfSubtotal*discount;
      const rate = it.gstRate/100;
      it.taxable=Math.round(lineTaxable*100)/100;
      it.cgst=Math.round(lineTaxable*rate/2*100)/100;
      it.sgst=Math.round(lineTaxable*rate/2*100)/100;
      it.lineTotal=Math.round((lineTaxable+it.cgst+it.sgst)*100)/100;
      orderCgst+=it.cgst; orderSgst+=it.sgst;
      delete it.lineTotal_pretax;
    });
    orderCgst=Math.round(orderCgst*100)/100; orderSgst=Math.round(orderSgst*100)/100;
    const total=taxableAmount+orderCgst+orderSgst+shipping;

    const orderId='ORD-'+Utilities.formatDate(new Date(),CONFIG.TIMEZONE,'yyyyMMdd')+'-'+Math.floor(1000+Math.random()*9000);
    const order={id:orderId,orderDate:payload.orderDate||now_(),customerId:payload.customerId||'',customerName:payload.customerName||'Walk-in customer',phone:payload.phone||'',subtotal,discount,taxableAmount,cgst:orderCgst,sgst:orderSgst,shipping,total,paymentStatus:payload.paymentStatus||'Unpaid',paymentMethod:payload.paymentMethod||'',orderStatus:payload.orderStatus||'New',shippingAddress:payload.shippingAddress||'',notes:payload.notes||'',createdAt:now_(),updatedAt:now_()};
    const orderSheet=sheet_('Orders'); orderSheet.appendRow(SCHEMAS.Orders.map(h=>order[h]===undefined?'':order[h]));
    const itemSheet=sheet_('Order_Items');
    items.forEach(it=>{it.orderId=orderId;itemSheet.appendRow(SCHEMAS.Order_Items.map(h=>it[h]===undefined?'':it[h]));});

    items.forEach(it=>{
      const p=productMap[String(it.productId)]; p.stock=Number(p.stock)-it.quantity;
      const isLow = Number(p.stock)<=Number(p.reorderLevel||0);
      if(isLow && p.alertSent!=='SENT'){ sendLowStockEmail_(p.name, p.stock, p.reorderLevel); p.alertSent='SENT'; }
      else if(!isLow) p.alertSent=''; // re-arm so a future dip alerts again
      const sh=sheet_('Products'), values=sh.getDataRange().getValues();
      for(let i=1;i<values.length;i++) if(String(values[i][0])===String(p.id)){sh.getRange(i+1,1,1,SCHEMAS.Products.length).setValues([SCHEMAS.Products.map(h=>p[h]===undefined?'':p[h])]);break;}
      sheet_('Inventory').appendRow([id_(),now_(),p.id,p.name,'OUT',it.quantity,'Order placed',orderId,now_()]);
    });
    log_('CREATE','Orders',orderId,'Order total '+total);
    return {ok:true,order:order};
  } finally {lock.releaseLock();}
}

function sendLowStockEmail_(name, stock, reorderLevel){
  if(!CONFIG.OWNER_EMAIL || CONFIG.OWNER_EMAIL.indexOf('OWNER_EMAIL_HERE')===0) return; // not configured yet
  const subject=(Number(stock)===0?'OUT OF STOCK: ':'Low Stock: ')+name;
  const body='Automatic alert from '+CONFIG.BUSINESS_NAME+'.\n\nItem: '+name+'\nCurrent stock: '+stock+
    '\nReorder level: '+reorderLevel+'\n\nOpen your seller panel:\n'+ScriptApp.getService().getUrl();
  MailApp.sendEmail(CONFIG.OWNER_EMAIL, subject, body);
}
function getOrderDetails(orderId){
  const order=rows_('Orders').find(o=>String(o.id)===String(orderId));
  if(!order) throw new Error('Order not found.');
  return {order,items:rows_('Order_Items').filter(i=>String(i.orderId)===String(orderId))};
}
function updateStock(productId,quantity,type,reason){
  const q=Math.floor(Number(quantity)); if(q<1) throw new Error('Quantity must be at least 1.');
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try{
    const sh=sheet_('Products'), vals=sh.getDataRange().getValues(); let product=null,rowNo=-1;
    for(let i=1;i<vals.length;i++) if(String(vals[i][0])===String(productId)){rowNo=i+1;product={};SCHEMAS.Products.forEach((h,j)=>product[h]=vals[i][j]);break;}
    if(!product) throw new Error('Product not found.');
    const direction=type==='IN'?q:-q, next=Number(product.stock)+direction;
    if(next<0) throw new Error('Stock cannot become negative.');
    product.stock=next; product.updatedAt=now_();
    const isLow = next<=Number(product.reorderLevel||0);
    if(isLow && product.alertSent!=='SENT'){ sendLowStockEmail_(product.name, next, product.reorderLevel); product.alertSent='SENT'; }
    else if(!isLow) product.alertSent=''; // re-arm so a future dip alerts again
    sh.getRange(rowNo,1,1,SCHEMAS.Products.length).setValues([SCHEMAS.Products.map(h=>product[h]===undefined?'':product[h])]);
    sheet_('Inventory').appendRow([id_(),now_(),productId,product.name,type,q,reason||'Manual adjustment','',now_()]);
    log_('STOCK_'+type,'Products',productId,'Quantity '+q);
    return {ok:true,stock:next};
  }finally{lock.releaseLock();}
}
function getDashboardStats(){
  const orders=rows_('Orders'), products=rows_('Products'), expenses=rows_('Expenses'), payments=rows_('Payments');
  const today=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,'yyyy-MM-dd');
  const revenue=orders.reduce((s,o)=>s+Number(o.total||0),0);
  const todayOrders=orders.filter(o=>String(o.orderDate).slice(0,10)===today);
  const lowStock=products.filter(p=>Number(p.stock)<=Number(p.reorderLevel||0));
  const paid=payments.filter(p=>String(p.status).toLowerCase()==='paid').reduce((s,p)=>s+Number(p.amount||0),0);
  const expenseTotal=expenses.reduce((s,e)=>s+Number(e.amount||0),0);
  const recent=orders.slice(-7).reverse();
  const monthly={};
  orders.forEach(o=>{const d=new Date(o.orderDate);if(!isNaN(d)){const k=Utilities.formatDate(d,CONFIG.TIMEZONE,'MMM yyyy');monthly[k]=(monthly[k]||0)+Number(o.total||0);}});
  return {revenue,orderCount:orders.length,todayOrders:todayOrders.length,productCount:products.length,lowStockCount:lowStock.length,lowStock:lowStock.slice(0,8),paid,expenseTotal,estimatedNet:revenue-expenseTotal,recent,monthly};
}
function exportTableCsv(table){
  if(!SCHEMAS[table] || ['Settings'].includes(table)) throw new Error('Invalid export table.');
  const data=[SCHEMAS[table],...rows_(table).map(o=>SCHEMAS[table].map(h=>o[h]===undefined?'':o[h]))];
  return data.map(r=>r.map(v=>'"'+String(v??'').replace(/"/g,'""')+'"').join(',')).join('\r\n');
}
