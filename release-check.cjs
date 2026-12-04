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
    browser=await chromium.launch({channel:'msedge',headless:true});const context=await browser.newContext();const page=await context.newPage();
    page.setDefaultTimeout(90000);page.on('pageerror',e=>console.error('page error',e.message));
    const base=process.argv.find(a=>a.startsWith('--live='))?.slice(7)||'http://127.0.0.1:'+server.address().port;
    if(!process.argv.includes('--pivot-only')){
    await page.goto(base+'/index.html#stock');await page.locator('#month').fill(cfg.stock.month);
    for(const key of ['closing','flow','orders','orders_extra','returns','returns_extra','inbound','inbound_extra','fob'])
      if(cfg.stock[key]&&!['orders','orders_extra'].includes(key))await page.locator('#'+key).setInputFiles(cfg.stock[key]);
    const orderFiles=[cfg.stock.orders_extra,cfg.stock.orders].filter(Boolean);
    await page.locator('#stockBatch').setInputFiles(orderFiles);
    assert.equal(await page.locator('#orders').evaluate(e=>e.files.length),1);
    if(orderFiles.length===2)assert.equal(await page.locator('#orders_extra').evaluate(e=>e.files.length),1);
    assert.equal(await page.locator('.job-progress:visible,#feeProgress:visible').count(),0);
    await page.locator('#stockRun').click();await page.locator('#stockLinks a').first().waitFor();await page.locator('#stock .job-progress[data-state=done]').waitFor();
    if(process.argv.includes('--stock-only')){
      const links=page.locator('#stockLinks');
      for(const [name,path] of Object.entries(cfg.stockOutputs||{})){
        const download=page.waitForEvent('download');
        await links.getByRole('link',{name:'下载 '+name,exact:true}).click();
        await (await download).saveAs(path);
      }
      const editor=links.locator('.pivot-edit');
      await editor.locator('summary').click();
      await editor.getByLabel('数据来源').selectOption({label:'余额底表'});
      await editor.getByLabel('汇总数值').selectOption('期末良品');
      await editor.getByLabel('行分组').selectOption('SKU');
      await editor.getByLabel('数字格式').selectOption('3');
      const custom=page.waitForEvent('download');
      await editor.getByRole('button',{name:'导出自定义透视 Excel'}).click();
      const customized=await custom;
      await editor.locator('.job-progress[data-state=done]').waitFor();
      assert.ok(customized.suggestedFilename().endsWith('_自定义透视.xlsx'));
      if(cfg.customOutput)await customized.saveAs(cfg.customOutput);
      const overview=page.waitForEvent('popup');
      await links.getByText('打开库存月结看板',{exact:true}).click();
      const board=await overview;
      await board.locator('#dashboard:visible').waitFor();
      assert.equal(await board.locator('#detailContent table:visible').count(),0);
      const shipping=board.locator('#metrics .metric').filter({hasText:'订单发货'});
      assert.match(await shipping.innerText(),/579\s*件/);
      assert.match(await shipping.innerText(),/521 单/);
      if(cfg.stock.orders_extra)assert.doesNotMatch(await shipping.innerText(),/含流水补列/);

      const cards=board.locator('#metrics button');
      assert.equal(await cards.count(),4);
      for(const [i,title] of ['期末库存仓库分布','入库仓库分布','发货平台分布','退货类型分布'].entries()){
        await cards.nth(i).click();
        await board.getByRole('heading',{name:title}).waitFor();
        const sku=board.locator('#skuPlot button').first();
        const name=await sku.getAttribute('data-sku');
        await sku.click();
        assert.equal(await board.locator('#analysisSku').inputValue(),name);
        assert.ok((await board.locator('#rankSub').innerText()).startsWith(name+' · '));
        const count=await sku.locator('b').innerText();
        const parts=await board.locator('#rank b').allTextContents();
        const qty=text=>Number(text.replace(/[件,\s]/g,''));
        assert.equal(parts.reduce((n,text)=>n+qty(text),0),qty(count));
        await board.locator('#resetSku').click();
        assert.equal(await sku.getAttribute('aria-pressed'),'false');
      }
      await board.locator('#skuSearch').fill('sku-with-no-match');
      assert.equal(await board.locator('#skuPlot button').count(),0);
      const overviewChart=board.locator('#analysisCharts section').first();
      const compareRows=await overviewChart.locator('tbody tr').allTextContents();
      assert.ok(compareRows.length>0);
      const columns=await overviewChart.locator('tbody tr').evaluateAll(rows=>rows.reduce((sums,r)=>{
        [...r.querySelectorAll('td')].forEach((c,i)=>sums[i]+=Number(c.innerText.replaceAll(',','')));
        return sums;
      },[0,0,0]));
      assert.equal(columns[1],579);
      for(const i of [0,1,2,3]){
        await board.locator('[data-heat]').nth(i).click();
        assert.ok(await board.locator('.heat-cell').count()>0);
      }
      for(const title of ['库存结构','订单与退货','核对差异']){
        await board.locator('#analysisNav').getByRole('button',{name:title,exact:true}).click();
        assert.equal(await board.locator('#analysisCharts h3').count(),title==='核对差异' ? 4 : 5);
      }
      await board.locator('#warehouse').selectOption({index:1});
      await board.locator('#analysisNav').getByRole('button',{name:'业务对比'}).click();
      await board.locator('#analysisSku').selectOption({index:1});
      assert.ok(await overviewChart.locator('tbody tr').count()<=1);
      await board.setViewportSize({width:390,height:844});
      assert.ok(await board.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
      await board.close();
      const direct=await page.context().newPage();
      await direct.goto(base+'/app/browser/report-view.html');
      await direct.locator('#dashboard:visible').waitFor();
      assert.equal(await direct.locator('#monthLabel').innerText(),'2026 年 11 月');
      await direct.close();
      const popup=page.waitForEvent('popup');
      await links.getByText('查看入库与柜号',{exact:true}).click();
      const report=await popup;
      await report.getByText('入库单上架 · 件',{exact:true}).waitFor();
      assert.equal(await report.getByText('仅动态上架 · 件',{exact:true}).count(),0);
      await report.getByRole('button',{name:'月结差异',exact:true}).click();
      await report.getByText('业务单与动态 · 逐单对照').waitFor();
      const csv=report.waitForEvent('download');
      await report.locator('#csv').click();
      assert.ok((await csv).suggestedFilename().endsWith('.csv'));
      await report.locator('.job-progress[data-state=done]').waitFor();
      await report.getByRole('button',{name:'平台发货与收入',exact:true}).click();
      const account=report.waitForEvent('download');
      await report.locator('#saveAcct').click();
      assert.ok((await account).suggestedFilename().endsWith('.json'));
      await report.locator('.job-progress[data-state=done]').filter({hasText:'生成 JSON'}).waitFor();
      console.log('Stock reconciliation, receipt summary and downloads verified at',base);
      return;
    }
    const stockRecord=await page.evaluate(async month=>(await MonthBook.all()).get('stock/'+month),cfg.stock.month);
    const shipment=await page.evaluate(record=>CostModel.shipment(record),stockRecord);
    assert.equal(shipment,expected.shipment);assert.ok(!stockRecord['快照提示']?.['期末']);

    }
    await page.goto(base+'/index.html?v=fee-summary-8#analysis');
    await page.locator('#feeEvidence').waitFor();
    assert.equal(new URL(page.url()).hash,'#fee');
    assert.equal(await page.locator('#analysisTab').count(),0);
    await page.locator('#feeFiles').setInputFiles(cfg.feeFiles);
    if(cfg.evidence)await page.locator('#feeEvidence').setInputFiles(cfg.evidence);
    await page.locator('#feeRun').click();
    await page.waitForFunction(()=>document.querySelector('#feeLinks a')||document.querySelector('#feeProgress')?.dataset.state==='error',null,{timeout:600000});
    assert.equal(await page.locator('#feeLinks a').count(),1,await page.locator('#feeDetail').innerText());
    await page.waitForFunction(()=>document.querySelector('#feeProgress').dataset.state==='done');
    const message=await page.locator('#feeDetail').innerText();
    for(const c of expected.fee)assert.ok(message.includes(c),message);
    if(expected.pending!==undefined)assert.ok(message.includes('待确认 '+expected.pending+' 项'),message);
    // Compare fresh OCR results to locally verified values without loading them into the page.
    if(cfg.history){
      const ref=JSON.parse(fs.readFileSync(cfg.history,'utf8'));
      const crypto=require('node:crypto');
      const files=cfg.feeFiles.filter(f=>f.toLowerCase().endsWith('.pdf'));
      assert.equal(await page.locator('#review tr').count(),files.length);
      for(const file of files){
        const hash=crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex'),values=ref.invoices[hash];
        for(const [i,field] of ['number','currency','amount'].entries()){
          const result=await page.getByLabel(path.basename(file)+' '+field,{exact:true}).inputValue();
          if(field==='amount')assert.equal(Number(result),Number(values[i]));
          else assert.equal(result,values[i]);
        }
        assert.equal(await page.getByLabel(path.basename(file)+' 对应账单',{exact:true}).inputValue(),ref.billIds[hash]);
      }
      console.log('Verified scan fields and bill matches for',files.length,'invoices.');
    }
    await page.locator('#feeReport section').first().waitFor();
    if(cfg.evidence && !process.argv.includes('--partial-evidence')){
      assert.equal(await page.locator('#feeReport section').count(),7);
      const vas=await page.locator('#feeReport section').filter({hasText:'拦截费用'}).innerText();
      assert.match(vas,/SHOPIFY/);assert.match(vas,/25.50/);assert.match(vas,/37.00/);
      const rent=await page.locator('#feeReport section').filter({hasText:'仓租费用'}).innerText();
      assert.match(rent,/836.21/);assert.match(rent,/26.35/);
    }
    if(cfg.result){const download=page.waitForEvent('download');await page.locator('#feeLinks a').click();await(await download).saveAs(cfg.result);}
    if(cfg.approved){
      await page.getByText('打开已生成的费用底表',{exact:true}).click();
      await page.locator('#savedFeeReport').setInputFiles(cfg.approved);
      await page.waitForFunction(()=>/已读取|无法读取/.test(document.querySelector('#savedFeeStatus').textContent));
      assert.match(await page.locator('#savedFeeStatus').innerText(),/已读取/);
      const total=await page.locator('#feeReport section').first().locator('tr.sum').innerText();
      assert.ok(total.includes(expected.usd));
    }
    await page.reload();await page.locator('#lastFeeLinks a').waitFor();
    assert.ok(await page.locator('#feeProgress').isHidden());
    console.log('Fee report and download verified at',base);
    if(process.argv.includes('--pivot-only'))return;
    for(const mode of ['amazon','tiktok']){
      await page.goto(base+'/platform/index.html#'+mode);
      if(mode==='amazon'){await page.locator('#amazon-csv').setInputFiles(cfg.amazon[0]);await page.locator('#amazon-pdf').setInputFiles(cfg.amazon[1]);}
      else await page.locator('#tiktok-income').setInputFiles(cfg.tiktok);
      if(cfg.platformRules)await page.locator('#'+mode+'-rules').setInputFiles(cfg.platformRules);
      await page.locator('#run').click();await page.locator('#result:not([hidden])').waitFor();
      assert.ok((await page.locator('#resultText').innerText()).includes(expected[mode]));console.log(mode,await page.locator('#resultText').innerText());
    }
  }finally{if(browser)await browser.close();await new Promise(r=>server.close(r));}
})().catch(e=>{console.error(e);process.exitCode=1;});
