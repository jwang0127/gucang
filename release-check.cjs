// Run with a private November 2026 fixture manifest. No source documents are published.
const fs=require('node:fs'),http=require('node:http'),path=require('node:path'),assert=require('node:assert/strict');
const {chromium}=require('node:module').createRequire(path.resolve(path.dirname(process.execPath),'../node_modules/package.json'))('playwright');
const cfg=JSON.parse(fs.readFileSync(process.argv[2],'utf8'));
const root=__dirname, expected=cfg.expected;
(async()=>{
  const server=http.createServer((req,res)=>{
    const name=decodeURIComponent(new URL(req.url,'http://localhost').pathname);
    const file=path.resolve(root,'.'+name);
    if(!file.startsWith(root+path.sep)||!fs.existsSync(file)||!fs.statSync(file).isFile()){res.writeHead(404);return res.end();}
    res.setHeader('Content-Type',({'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.css':'text/css'})[path.extname(file)]||'application/octet-stream');
    fs.createReadStream(file).pipe(res);
  });
  await new Promise(r=>server.listen(0,'127.0.0.1',r));
  let browser;
  try{
    browser=await chromium.launch({channel:'msedge',headless:true});const page=await browser.newPage();
    page.setDefaultTimeout(90000);page.on('pageerror',e=>console.error('page error',e.message));
    const base='http://127.0.0.1:'+server.address().port;
    if(!process.argv.includes('--pivot-only')){
    await page.goto(base+'/index.html#stock');await page.locator('#month').fill(cfg.stock.month);
    for(const key of ['closing','flow','orders','orders_extra','returns','inbound','inbound_extra','fob'])
      if(cfg.stock[key])await page.locator('#'+key).setInputFiles(cfg.stock[key]);
    await page.locator('#stockRun').click();await page.locator('#stockLinks a').first().waitFor();console.log('Stock data generated.',await page.locator('#monthCards').innerText());
    await page.getByText(expected.shipment,{exact:true}).waitFor();await page.getByText('期末快照待补',{exact:true}).waitFor();console.log('Stock quantity, coverage and stale closing snapshot verified.');
    await page.locator('#feeTab').click();await page.locator('#feeFiles').setInputFiles(cfg.feeFiles);
    await page.locator('#feeRun').click();await page.locator('#feeLinks a').first().waitFor();
    for(const c of expected.fee)assert.ok((await page.locator('#feeDetail').innerText()).includes(c));

    await page.getByText('各账期原币差额为 0',{exact:true}).waitFor();console.log('Fees: six invoice scan and original currency totals verified.');
    }
    await page.goto(base+'/index.html#analysis');await page.locator('#boardFile').setInputFiles(cfg.prior);
    await page.waitForFunction(()=>!document.querySelector('main').inert&&document.querySelector('#groupPivot table'));
    assert.ok((await page.locator('#groupPivot').innerText()).includes(expected.usd));
    if(cfg.orderFiles?.length){
      await page.locator('#boardStock').setInputFiles(cfg.orderFiles);
      await page.waitForFunction(()=>!document.querySelector('main').inert);
    }
    assert.ok((await page.locator('#returnPivot').innerText()).includes('退货单申报'));
    await page.locator('#pivotExport').click();
    await page.waitForFunction(()=>!document.querySelector('main').inert,null,{timeout:300000});
    console.log('Pivot export:',await page.locator('#boardStatus').innerText());
    assert.equal(await page.locator('#pivotLinks a').count(),1);
    if(cfg.result){const [download]=await Promise.all([page.waitForEvent('download'),page.locator('#pivotLinks a').click()]);await download.saveAs(cfg.result);}
    const summary=page.locator('#summaryPivot');
    assert.deepEqual(await summary.locator('th').allTextContents(),['SKU','正向物流费 USD','正向物流费 CAD','逆向物流费 USD','逆向物流费 CAD']);
    const totals=await summary.locator('tr.sum').innerText();
    await page.locator('#summarySplit').uncheck();
    await page.waitForFunction(()=>document.querySelector('#summaryPivot').innerText.includes('待分摊'));
    assert.equal(await summary.locator('tr.sum').innerText(),totals);
    await page.locator('#groupFilter').selectOption('Order Fees');await page.locator('#skuFilter').selectOption('待分摊');
    await page.locator('#ledgerRows button').first().click();const orig=await page.getByLabel('分摊金额',{exact:true}).inputValue();
    await page.getByLabel('SKU',{exact:true}).fill('QA-ONLY');await page.getByLabel('分摊依据或凭证').fill('发布验收测试');
    await page.getByLabel('分摊金额',{exact:true}).fill(String(Number(orig)*2));
    await page.getByRole('button',{name:'保存分摊'}).click();assert.match(await page.locator('#editError').innerText(),/不能超过/);
    await page.getByLabel('分摊金额',{exact:true}).fill(orig);await page.getByRole('button',{name:'保存分摊'}).click();
    await page.locator('#skuDialog').waitFor({state:'hidden'});await page.reload();
    await page.getByRole('button',{name:'QA-ONLY',exact:true}).waitFor();
    assert.ok((await page.locator('#skuPivot').innerText()).includes(expected.usd));
    const manual=summary.locator('tr').filter({has:page.getByText('QA-ONLY',{exact:true})});
    await manual.locator('button').first().click();
    assert.equal(await page.locator('#skuFilter').inputValue(),'QA-ONLY');
    console.log('Native pivot download, manual allocation validation, persistence and currency conservation verified.');
    for(const mode of ['amazon','tiktok']){
      await page.goto(base+'/platform/index.html#'+mode);
      if(mode==='amazon'){await page.locator('#amazon-csv').setInputFiles(cfg.amazon[0]);await page.locator('#amazon-pdf').setInputFiles(cfg.amazon[1]);}
      else await page.locator('#tiktok-income').setInputFiles(cfg.tiktok);
      if(cfg.platformRules)await page.locator('#'+mode+'-rules').setInputFiles(cfg.platformRules);
      await page.locator('#run').click();await page.locator('#result:not([hidden])').waitFor();
      assert.ok((await page.locator('#resultText').innerText()).includes(expected[mode]));console.log(mode,await page.locator('#resultText').innerText());
    }
    await page.goto(base+'/index.html#analysis');await page.locator('#boardMonth').fill(expected.tkMonth);
    await page.locator('#sharedOrders table').waitFor();assert.match(await page.locator('#sharedOrders').innerText(),/tiktok/);
  }finally{if(browser)await browser.close();await new Promise(r=>server.close(r));}
})().catch(e=>{console.error(e);process.exitCode=1;});
