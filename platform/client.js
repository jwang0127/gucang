'use strict';
const $=id=>document.getElementById(id);
const platforms={
  kickstarter:{title:'Kickstarter',hint:'从上月定稿接续处理。本项目 SKU 和参考价已内置，结账按实际采购和发货期间归属。',required:[
    ['report','本期完整 Backer Report','.csv,.xlsx'],['prior','上月收入确认定稿','.xlsx']],optional:[
    ['prior_report','上月原始报告（上月定稿未附报告时）','.csv,.xlsx'],
    ['ship','仓库发货明细或谷仓订单导出（BABYLIST TOC）','.xlsx,.csv'],
    ['review','已核差异备注（可用本月终稿或含仓库订单号、SKU、已核差异原因的表）','.xlsx,.csv'],
    ['refund','本期第三方网关退款登记','.xlsx,.csv'],
    ['payout','新增打款登记或累计打款汇总','.xlsx,.csv'],
    ['bank','银行实收（批次标识、银行到账日期、银行实收HKD）','.xlsx,.csv'] ]},
  walmart:{title:'Walmart',hint:'每次处理一个付款日，支持标准版及 v1 版账单。',required:[
    ['csv','本期结算明细 CSV（标准版 / v1）','.csv'],['pdf','本期结算单 PDF','.pdf']],optional:[
    ['prior','形成期初负余额的上期调整 CSV','.csv']]},
  amazon:{title:'Amazon',hint:'按交易 CSV 的入账日期确定月份，并核对 PDF 账期。',required:[
    ['csv','交易明细 CSV','.csv'],['pdf','汇总报告 PDF','.pdf']],optional:[
    ['template','参考月结底稿（沿用匹配表及组合单价）','.xlsx'],['sales','销售订单（用于核对 Vine）','.csv,.txt,.tsv,.xlsx'],['evidence','售后核对工作簿','.xlsx'],
    ['archive','跨月交易历史','.csv'],['rules','本地商品映射与核实规则','.json']]},
  tiktok:{title:'TikTok',hint:'按收入账单中的报告期间和结算日期确定月份。',required:[
    ['income','收入账单 income','.xlsx']],optional:[
    ['orders','全部订单','.csv,.xlsx,.tsv'],['history','相邻月份收入账单（核对跨月付款）','.xlsx'],['returns','退货退款订单','.xlsx'],
    ['bank','网关或银行实收流水','.csv,.tsv,.xlsx'],['rules','本地商品映射与核实规则','.json']]}
};
const contents={
  kickstarter:[['应收汇总表','按奖励档位、未发货、本月已确认及确认数量生成四张 Excel 数据透视表。'],['收入确认定稿','保留历史确认记录，本月收款与履约核平后写入确认月份；跨期采购、缺件及退款异常单列。'],['发货差异','左侧按仓库实物汇总，右侧按应发 SKU 汇总，差异备注可追到订单和出库批次。'],['问题表与打款汇总','分别核对退款、平台净打款、银行到账和历史变化。']],
  walmart:[['按 SKU 汇总','按商品统计销量、含税收入、不含税净销售额、佣金、税额和平台打款。'],['调整与付款','保留退货运费的原始订单，核对备用金、跨期余额与结算单付款。']],
  amazon:[['十月底稿版式','费用按 SKU 横向列示，覆盖收入、税、平台费用和打款。参考底稿的匹配规则与分摊价格会保存在此浏览器。'],['Vine 与售后','添加销售订单后，可核对 Vine、退款、补发及组合拆件。']],
  tiktok:[['结算汇总','按商品简称和会计科目汇总，核对收入、费用及净额。'],['逐笔费用','从科目标注明细追溯到订单源行、英文费用字段及映射依据。'],['结算付款核对','按付款 ID 核对，跨期付款、退款及待核项目列入异常待核。']]
};
const amazonSites={
  amazon:['美国站','USD','英文'],
  'amazon-ca':['加拿大站','CAD','英文'],
  'amazon-mx':['墨西哥站','MXN','西班牙文']
};
const isAmazon=key=>Object.hasOwn(amazonSites,key);
const templateKey=key=>key+'-template-mapping-v1';
for(const [key,[region,currency,language]] of Object.entries(amazonSites)){
  platforms[key]={...platforms.amazon,title:'Amazon '+region,
    hint:'上传同月'+language+'交易 CSV 和汇总 PDF。按入账日期归月，使用 '+currency+' 结算。'};
  if(key!=='amazon')contents[key]=[
    ['本币月结（'+currency+'）','按 SKU 汇总收入、税费和平台费用，分列已释放和递延交易。无销售月份也可生成。'],
    ['科目与组合分摊','优先匹配本站科目，缺失时沿用美国站科目。美区单价仅用于计算分摊比例，不做汇兑。'],
    ['订单与售后','北美订单按销售站点筛选。可添加销售订单核对 Vine、退款和补发。']
  ];
}
function savedTemplate(key){
  const local=localStorage.getItem(templateKey(key));
  if(local||key==='amazon')return local;
  const us=JSON.parse(localStorage.getItem(templateKey('amazon'))||'null');
  if(!us?.sku)return null;
  const {B0HFJ84MG5:liquidation,...sku}=us.sku;
  return JSON.stringify({sku,name:'美国站 SKU 匹配表'});
}
function isShopify(key){return key==='shopify-us'||key==='shopify-ca';}
for(const [key,region,currency] of [['shopify-us','美国站','USD'],['shopify-ca','加拿大站','CAD / USD']]){
  platforms[key]={
    title:'Shopify '+region,
    hint:'本站工作簿提供结算月（站点配置 B3）、SKU 简称和单价。单独上传的底稿会替换对应工作表的数据。',
    required:[['book','本站本期工作簿','.xlsx,.xlsm'],['prior','往月审核定稿或最终快照（可多选）','.xlsx,.xlsm,.json']],
    sources:[['orders','Shopify 订单明细','.csv,.xlsx'],['paypal','PayPal（PP）交易流水','.csv,.xlsx'],['payoneer','派安盈（Payoneer）结算流水','.csv,.xlsx']],
    optional:[['discounts','Shopify 折扣码导出表','.xlsx']]
  };
  contents[key]=[['订单明细与汇总','按 SKU 拆分套餐、分摊折扣，并按上期审核结果处理补入订单和跨期退款。'],
                 ['网关对账（'+currency+'）',region==='加拿大站'?'分别核对 CAD 交易和 USD 结算，列出当月争议流水。':'核对 USD 收款、未匹配流水、争议及汇率差。'],
                 ['审核与结转','下载草稿，在 Excel 审核「收入确认」等字段。随后选择“审核后生成定稿”，重新计算凭证并下载下月快照。']];
}
const guides={
  tiktok:['上传本月 income 收入账单。','核对跨月付款时补相邻月份账单，有订单、退货或实收流水可一起上传。','点击生成并下载 Excel，按付款 ID 核对金额，再看页面的待解决问题。'],
  walmart:['选择同一付款日的结算明细 CSV 和结算单 PDF。','有上期负余额时补上期 CSV。识别失败可手填期初余额、备用金和付款额。','生成工作簿，核对平台打款、上期结转和本期退货运费。'],
  kickstarter:['选结账月份，上传本期完整 Backer Report 和上月定稿。首次使用可勾选「首次建账」。','按需补充仓库发货明细、退款登记、平台打款和银行实收。','生成工作簿，先查发货差异与收款，再核对收入确认月份。']
};
for(const [key,[region,currency,language]] of Object.entries(amazonSites)){
  guides[key]=[
    '上传'+region+'同月的'+language+'交易 CSV 和汇总 PDF（'+currency+'）。',
    '可补充订单或售后资料，再点「生成月结工作簿」。',
    '下载 Excel 核对 PDF 和待解决问题。需补映射时，填好本站维护表再回传。'
  ];
  platforms[key].hint='按交易入账日期归月，使用 '+currency+' 结算。'+(key==='amazon'?'北美订单按销售站点筛选。':'美区单价仅用于组合分摊，不换汇。');
}
for(const key of ['shopify-us','shopify-ca']){
  guides[key]=[
    '上传本站本期工作簿及往月定稿或快照。首次使用可勾选「首次建账」。',
    '生成并下载草稿，在 Excel 中审核收入确认和'+(key==='shopify-ca'?' CAD 交易、USD 结算。':' USD 收款。'),
    '选择「审核后生成定稿」，上传已审核的草稿，下载定稿和下月结转快照。'
  ];
}
function finalizing(key){return isShopify(key)&&$(key+'-final').checked;}
const results=new Map();
const fileProgress=createJobProgress({engine:'准备组件',read:'读取文件',match:'核对结算',export:'生成 Excel'});
let mode='amazon',busy=false,prepared=null;
function showTikTokIssues(issues){
  const section=$('tkIssues'),list=$('tkIssueList');
  list.replaceChildren();
  section.hidden=!issues;
  if(!issues)return;
  const groups=new Map();
  for(const row of issues){
    const kind=row[0]||'其他问题';
    if(!groups.has(kind))groups.set(kind,{count:0,example:row});
    groups.get(kind).count++;
  }
  $('tkIssuesTitle').textContent=issues.length?'待解决问题（'+groups.size+' 类，共 '+issues.length+' 条）':'本次核对没有待解决问题';
  for(const [kind,{count,example}] of groups){
    const [,object,reason,amount,unit,next,source]=example;
    const item=document.createElement('li'),heading=document.createElement('strong');
    heading.textContent=kind+' · '+count+' 条';item.append(heading);
    const reference=[object,amount==null?'':amount+' '+(unit||'')].filter(Boolean).join(' · ');
    for(const line of [(count>1?'示例：':'')+[reference,reason].filter(Boolean).join('。'),next,source?'工作簿位置 '+source:'']){
      if(!line)continue;
      const p=document.createElement('p');p.textContent=line;item.append(p);
    }
    list.append(item);
  }
}
function showResult(){
  PivotEditor.clear($('result'));
  const item=results.get(mode);
  const mappingRows=mode==='kickstarter'&&item?.skuMapping;
  $('ksMapping').hidden=!mappingRows;
  const body=$('ksMappingRows');
  body.replaceChildren();
  if(mappingRows){
    for(const rule of mappingRows){
      const row=body.insertRow();
      for(const key of ['Mapping Key','Stage','SKU','Qty','Reference Unit Price']){
        row.insertCell().textContent=rule[key];
      }
    }
  }
  const tk=mode==='tiktok';
  $('workbookAside').hidden=tk&&!item;
  $('result').hidden=!item;$('guide').hidden=tk||Boolean(item);
  showTikTokIssues(tk&&item?item.issues:null);
  $('run').textContent=tk?'生成并下载 Excel':'生成月结工作簿';
  if(isShopify(mode))$('run').textContent=finalizing(mode)?'生成定稿与快照':'生成月结草稿';
  const maintenance=$('amazonMaintenance');
  maintenance.hidden=!isAmazon(mode)||!item?.maintenanceURL;
  if(!maintenance.hidden){
    $('maintenanceDownload').href=item.maintenanceURL;
    $('maintenanceDownload').download=item.maintenanceName;
  }
  const snapshot=$('snapshotDownload');
  snapshot.hidden=!item?.snapshotURL;
  if(item?.snapshotURL){snapshot.href=item.snapshotURL;snapshot.download=item.snapshotName;}
  else snapshot.removeAttribute('href');
  if(item){
    $('resultText').textContent=item.description;
    if(!tk && mode!=='kickstarter'&&!isShopify(mode))PivotEditor.mount($('result'),item.blob,item.name);
    $('download').href=item.url;$('download').download=item.name;
  }else $('download').removeAttribute('href');
}
function resetResult(){
  fileProgress.hide();
  const old=results.get(mode);
  if(old)URL.revokeObjectURL(old.url);
  if(old?.snapshotURL)URL.revokeObjectURL(old.snapshotURL);
  if(old?.maintenanceURL)URL.revokeObjectURL(old.maintenanceURL);
  results.delete(mode);showResult();
  $('status').textContent='';delete $('status').dataset.kind;
}
function updateReadiness(){
  const firstMonth=mode==='kickstarter'&&$('ks-initial').checked;
  let skipPrior=firstMonth;
  if(isShopify(mode)){
    const final=finalizing(mode),first=$(mode+'-first'),prior=$(mode+'-prior'),discounts=$(mode+'-discounts');
    skipPrior=final||first.checked;
    first.disabled=final;first.closest('label').hidden=final;
    prior.disabled=skipPrior;prior.required=!skipPrior;prior.closest('label').hidden=skipPrior;
    discounts.disabled=final;discounts.closest('details').hidden=final;
    for(const [role] of platforms[mode].sources){
      const input=$(mode+'-'+role);input.disabled=final;input.closest('label').hidden=final;
    }
  }
  if(isShopify(mode)){const keep=$(mode+'-keep');keep.disabled=!finalizing(mode);keep.closest('label').hidden=keep.disabled;}
  const list=platforms[mode].required.filter(([key])=>!skipPrior||key!=='prior');
  if(mode==='kickstarter'){
    const prior=$('kickstarter-prior');prior.disabled=firstMonth;prior.required=!firstMonth;prior.closest('label').hidden=firstMonth;
  }
  const count=list.filter(([name])=>$(mode+'-'+name).files.length).length;
  $('fileCount').textContent='必选文件 '+count+' / '+list.length;
  $('run').disabled=busy||count<list.length;
}
function showPlatform(next){
  fileProgress.hide();
  if(next!==mode && !(isAmazon(next)&&isAmazon(mode)))discardEngine(prepared);
  mode=next;const cfg=platforms[mode];
  for(const [group,active] of [['amazon',isAmazon(mode)],['shopify',isShopify(mode)]]){
    const link=$(group+'GroupTab');
    $(group+'Sites').hidden=!active;
    if(active){
      link.setAttribute('aria-current','page');
      link.href='#'+mode;
    }else link.removeAttribute('aria-current');
  }
  for(const key of Object.keys(platforms)){
    const link=$(key+'Tab');
    if(key===mode)link.setAttribute('aria-current','page');
    else link.removeAttribute('aria-current');
  }
  for(const box of document.querySelectorAll('[data-platform]')){
    box.hidden=box.dataset.platform!==mode;
    for(const input of box.querySelectorAll('input'))input.disabled=box.hidden;
  }
  document.title='月结 · '+cfg.title+(mode==='kickstarter'||isShopify(mode)||isAmazon(mode)?'':' 美国站');
  $('formTitle').textContent=cfg.title+' 月结';$('periodHint').textContent=cfg.hint;
  $('guideSteps').replaceChildren(...guides[mode].map(text=>{
    const item=document.createElement('li');item.textContent=text;return item;
  }));
  $('contents').replaceChildren();
  for(const [title,detail] of contents[mode]){
    const dt=document.createElement('dt'),dd=document.createElement('dd');
    dt.textContent=title;dd.textContent=detail;$('contents').append(dt,dd);
  }
  $('status').textContent='';delete $('status').dataset.kind;
  showResult();updateReadiness();
}
for(const [key,cfg] of Object.entries(platforms)){
  const box=document.createElement('div');box.dataset.platform=key;
  const more=document.createElement('details'),summary=document.createElement('summary');
  summary.textContent='补充核对资料（可选）';more.append(summary);
  for(const [i,list] of [cfg.required,cfg.sources||[],cfg.optional].entries())for(const [name,label,accept] of list){
    const row=document.createElement('label'),input=document.createElement('input'),info=document.createElement('span');
    const caption=document.createElement('strong'),file=document.createElement('small'),action=document.createElement('span');
    row.className='file-choice';row.htmlFor=input.id=key+'-'+name;input.type='file';input.dataset.role=name;
    caption.textContent=label;caption.id=input.id+'-label';file.id=input.id+'-name';
    input.setAttribute('aria-labelledby',caption.id);input.setAttribute('aria-describedby',file.id);
    input.required=i===0;input.accept=accept;input.multiple=isShopify(key)&&name==='prior';
    input.addEventListener('click',()=>warmPlatform(key));
    const formats=accept.split(',').map(v=>v.slice(1).toUpperCase()).join(' / ');
    let emptyLabel=formats;
    if(isShopify(key)&&i===1)emptyLabel=formats+' · 未选择时使用工作簿内流水';
    if(isShopify(key)&&name==='orders')emptyLabel=formats+' · 未选择时使用工作簿内订单';
    if(isAmazon(key)&&name==='template'){try{const saved=JSON.parse(savedTemplate(key)||'null');if(saved?.name)emptyLabel='已沿用 '+saved.name+' 的匹配规则';}catch{}}
    file.textContent=emptyLabel;action.className='choose';action.textContent='选择文件';action.setAttribute('aria-hidden','true');
    input.onchange=()=>{
      const selected=input.files[0];row.classList.toggle('selected',Boolean(selected));file.textContent=input.files.length>1?Array.from(input.files,f=>f.name).join('、'):selected?.name||emptyLabel;
      action.textContent=selected?'更换文件':'选择文件';resetResult();updateReadiness();if(selected)warmPlatform(key);
    };
    info.append(caption,file);row.append(info,action,input);(i===2?more:box).append(row);
  }
  if(isShopify(key)){
    const options=document.createElement('fieldset');
    const legend=document.createElement('legend');legend.textContent='处理方式';options.append(legend);
    for(const [suffix,title] of [['draft','生成月结草稿'],['final','审核后生成定稿'],['first','首次建账，无上期结转'],['keep','保留已审核的凭证底稿（取消勾选则重算）']]){
      const row=document.createElement('label'),input=document.createElement('input');
      input.id=key+'-'+suffix;
      input.type=['keep','first'].includes(suffix)?'checkbox':'radio';
      if(input.type==='radio')input.name=key+'-operation';
      input.checked=suffix==='draft';input.onchange=()=>{resetResult();updateReadiness();};
      row.append(input,' '+title);options.append(row);
    }
    options.className='shopify-operation';box.prepend(options);
  }
  if(key==='kickstarter'){
    const label=document.createElement('label'),input=document.createElement('input');
    label.className='statement-value';input.type='month';input.required=true;input.id='ks-month';
    input.oninput=resetResult;label.append('结账月份',input);
    const choice=document.createElement('label'),initial=document.createElement('input');
    initial.type='checkbox';initial.id='ks-initial';initial.addEventListener('change',()=>{resetResult();updateReadiness();});
    choice.append(initial,' 首次建账（没有上月定稿）');box.prepend(label,choice);
  }
  if(key==='walmart'){
    const manual=document.createElement('details'),title=document.createElement('summary');
    title.textContent='手工填写 PDF 金额（自动识别失败时使用）';manual.append(title);
    for(const [id,label] of [['opening','期初余额'],['reserve','备用金'],['paid','结算单付款金额']]){
      const row=document.createElement('label'),input=document.createElement('input');
      row.className='statement-value';input.type='number';input.step='0.01';input.id='wm-'+id;
      input.oninput=resetResult;row.append(label+'（USD）',input);manual.append(row);
    }
    more.append(manual);
  }
  box.append(more);$('files').append(box);
}
function platformFromHash(){
  if(location.hash==='#tiktok-view')history.replaceState(history.state,'','#tiktok');
  const key=location.hash.slice(1);
  return Object.hasOwn(platforms,key)?key:'amazon';
}
showPlatform(platformFromHash());
$('startupNotice')?.remove();
const scripts=new Map();
function loadScript(path){
  if(!scripts.has(path)){
    const ready=new Promise((resolve,reject)=>{
      const tag=document.createElement('script');
      tag.src=path;
      tag.onload=resolve;
      tag.onerror=()=>{tag.remove();reject(Error('未能读取组件 '+path.split('/').pop().split('?')[0]+'，请重试。'));};
      document.head.append(tag);
    }).catch(error=>{scripts.delete(path);throw error;});
    scripts.set(path,ready);
  }
  return scripts.get(path);
}
async function workerMain(){
  let py;
  const unpack=s=>typeof s!=='string'?s:typeof Uint8Array.fromBase64==='function'?Uint8Array.fromBase64(s):Uint8Array.from(atob(s),c=>c.charCodeAt(0));
  self.onmessage=async({data})=>{
    try{
      const {assets,files,mode,ocr,manual}=data;
      if(assets){
        self.fetch=async resource=>{
          const name=(typeof resource==='string'?resource:resource.url||resource.href).split('/').pop();
          if(!Object.hasOwn(assets,name))throw Error('计算组件缺失：'+name);
          return new Response(unpack(assets[name]),{headers:{'Content-Type':name.endsWith('.wasm')?'application/wasm':name.endsWith('.json')?'application/json':'application/octet-stream'}});
        };
        py=await loadPyodide({indexURL:'https://local.invalid/engine/',fullStdLib:false});
        py.unpackArchive(unpack(assets['app.zip']),'zip',{extractDir:'/'});
        py.unpackArchive(unpack(assets.platform),'zip',{extractDir:'/platform'});
        if(data.amazon){
          await py.runPythonAsync("import sys\nsys.path[:0]=['/platform','/app','/lib']\nimport web_jobs, amazon_template, amazon_maintenance");
        }
        postMessage({ready:true});return;
      }
      const paths={};
      for(const [role,file] of Object.entries(files)){
        if(/[\\/:\x00]/.test(file.name)||file.name==='.'||file.name==='..')throw Error('请检查文件名');
        postMessage({step:'read',status:'正在读取 '+file.name});
        const dir='/job/input/'+role;py.FS.mkdirTree(dir);paths[role]=dir+'/'+file.name;
        py.FS.writeFile(paths[role],new Uint8Array(await file.arrayBuffer()));
      }
      postMessage({step:'match',status:'正在核对结算明细并生成 Excel…'});
      const writing=()=>postMessage({step:'export',status:'正在写入 Excel 工作表和透视数据…'});
      py.globals.set('_writing',writing);
      py.globals.set('mode',mode);py.globals.set('files_json',JSON.stringify(paths));
      await py.runPythonAsync("import sys,json\nsys.path[:0]=['/platform','/app','/lib']\nfrom pathlib import Path\npaths={k:Path(v) for k,v in json.loads(files_json).items()}\nfrom fee_accounts import FeeAccounts\nfee_accounts=FeeAccounts(paths.get('fee_mapping'))");
      if(mode==='walmart'){
        await py.runPythonAsync("from walmart import statement_image,generate");
        let controls=manual;
        if(!controls){
          try{
            py.runPython("Path('/job/page.jpg').write_bytes(statement_image(paths['pdf']))");
            const jpeg=py.FS.readFile('/job/page.jpg');
            postMessage({step:'match',status:'正在识别 Walmart 结算单上的三个金额…'});
            controls=await walmartAmounts(jpeg,ocr);
          }catch(e){console.warn(String(e));throw Error('未能识别结算单。请在补充核对资料中按 PDF 填写期初余额、备用金和付款金额，再生成。');}
        }
        postMessage({step:'match',status:'正在核对 Walmart 交易并生成透视表…'});
        py.globals.set('controls_json',JSON.stringify(controls));
        await py.runPythonAsync("result=generate(paths,json.loads(controls_json),Path('/job'),progress=_writing,fee_accounts=fee_accounts)");
      }else if(mode==='shopify-us'||mode==='shopify-ca'){
        py.globals.set('options_json',JSON.stringify(manual));
        await py.runPythonAsync("from shopify_web import generate\noptions=json.loads(options_json)\nresult=generate(paths,mode[-2:].upper(),options['action'],options['first'],Path('/job'),_writing,options['keep'],fee_accounts=fee_accounts)");
      }else if(mode==='kickstarter'){
        py.globals.set('period_value',manual);
        await py.runPythonAsync("from kickstarter import generate\nresult=generate(paths,period_value,Path('/job'),progress=_writing,fee_accounts=fee_accounts)");
      }else await py.runPythonAsync("from web_jobs import prepare_job,export_amazon,json_value\nresult=prepare_job(mode,json.loads(files_json),progress=_writing,fee_accounts=fee_accounts)");
      let meta;
      if(['amazon','amazon-ca','amazon-mx'].includes(mode)){
        writing();
        py.globals.set('keep_profile',Boolean(files.template||files.maintenance));
        meta=JSON.parse(await py.runPythonAsync("export_amazon(result,fee_accounts,keep_profile)"));
        if(mode!=='amazon')meta.orderIds=meta.orderIds.filter(id=>/^\d{3}-\d{7}-\d{7}/.test(id));
      }else meta=JSON.parse(py.runPython("json.dumps(result,default=json_value,ensure_ascii=False) if mode=='tiktok' else json.dumps(result,ensure_ascii=False)"));
      const snapshot=meta.snapshot?{snapshotBytes:py.FS.readFile(meta.snapshot),snapshotName:meta.snapshot.split('/').pop()}:{};
      const maintenance=meta.maintenancePath?{maintenanceBytes:py.FS.readFile(meta.maintenancePath),maintenanceName:meta.maintenancePath.split('/').pop()} : {};
      const bytes=py.FS.readFile(meta.file);postMessage({...snapshot,...maintenance,templateProfile:meta.templateProfile,skuMapping:meta.skuMapping,issues:meta.issues,verified:meta.verified,month:meta.month,orderIds:meta.orderIds,name:meta.file.split('/').pop(),summary:meta.summary,total:meta.total,review:meta.review,bytes},[bytes.buffer]);
    }catch(e){const lines=String(e.message||e).trim().split('\n');postMessage({error:lines.at(-1)||'生成失败'});}
  };
}
const fullEnginePath='../app/browser/engine-data.js?v=fee-accounts-4';
let corePromise;
async function downloadCore(){
  if(location.protocol==='file:'){
    await loadScript(fullEnginePath);
    return;
  }
  if(canLoadParts()){
    try{
      await prepareParts();
      return;
    }catch(error){
      progressListener?.('分包未能就绪，正在切换到完整计算包。');
      console.warn('分包加载失败',error.message);
    }
  }
  // The legacy bundle is a JSON object with a fixed assignment wrapper.
  // Read it as data so a slow, active download can keep making progress.
  const url=new URL(fullEnginePath,document.baseURI);
  const label='完整计算包 engine-data.js';
  const report=n=>progressListener?.('正在下载'+label+' · 已收到 '+(n/1000000).toFixed(1)+' MB');
  for(let attempt=0;attempt<2;attempt++){
    try{
      const blob=await fetchPart(url,report);
      const body=(await blob.text()).trim();
      const prefix='globalThis.gcAssets=';
      if(!body.startsWith(prefix)||!body.endsWith(';'))throw Error('文件格式不符');
      const assets=JSON.parse(body.slice(prefix.length,-1));
      for(const key of ['pyodide.js','pyodide.asm.js','pyodide.asm.wasm','python_stdlib.zip','pyodide-lock.json','app.zip']){
        if(typeof assets[key]!=='string'||!assets[key])throw Error('缺少 '+key);
      }
      globalThis.gcAssets=assets;
      return;
    }catch(error){
      if(attempt)throw Error(label+' 未能读完：'+error.message+' 所选文件已保留。');
      progressListener?.('完整计算包下载中断，正在自动重试…');
    }
  }
}
function coreAssets(){
  if(globalThis.gcAssets)return Promise.resolve();
  if(!corePromise)corePromise=downloadCore().catch(error=>{corePromise=null;throw error;});
  return corePromise;
}
// The UI can render before any calculation assets arrive.
let archivePromise;
async function readArchive(){
  const version=document.documentElement.dataset.archive;
  const offline='app-data.js?v='+version;
  if(location.protocol==='file:'||!globalThis.crypto?.subtle){
    await loadScript(offline);
    return;
  }
  const url=new URL('platform.bin?v='+version,document.baseURI).href;
  // Cache only reviewed application code, never the user's files.
  async function extract(blob){
    const bytes=await blob.arrayBuffer();
    const digest=await crypto.subtle.digest('SHA-256',bytes);
    const hash=Array.from(new Uint8Array(digest),b=>b.toString(16).padStart(2,'0')).join('');
    if(hash!==version)throw Error('平台组件版本不一致，请刷新页面重试。');
    globalThis.platformArchive=new Uint8Array(bytes);
  }
  let cache;
  try{
    cache=await caches.open('gucang-platform-v1');
    const hit=await cache.match(url);
    if(hit){await extract(await hit.blob());return;}
  }catch{}
  try{
    const blob=await downloadBinary(url,Number(document.documentElement.dataset.bytes),()=>{});
    await extract(blob);
    try{await cache?.put(url,new Response(blob));}catch{}
  }catch(error){
    console.warn(error.message);
    await loadScript(offline);
  }
}
function pageAssets(){
  if(!archivePromise)archivePromise=readArchive().catch(error=>{archivePromise=null;throw error;});
  return archivePromise;
}
function discardEngine(job){
  if(!job)return;
  if(prepared===job)prepared=null;
  if(progressListener===job.onBytes)progressListener=null;
  job.cancelled=true;job.worker?.terminate();job.reject?.(Error('已切换计算任务'));
  if(job.url){URL.revokeObjectURL(job.url);job.url=null;}
}
function platformEngine(platform,withOcr){
  if(prepared && prepared.withOcr===withOcr &&
     (prepared.platform===platform || (isAmazon(platform)&&isAmazon(prepared.platform))))return prepared;
  discardEngine(prepared);
  const job={platform,withOcr,message:'正在准备本地计算组件…'};
  prepared=job;
  const status=text=>{
    if(prepared!==job)return;
    job.message=text;if(busy)fileProgress.update('engine',text);
  };
  const stages={engine:'正在检查计算组件…',ocr:withOcr?'正在准备扫描识别组件…':''};
  function stage(key,text){
    stages[key]=text;
    status(Object.values(stages).filter(Boolean).join('　·　'));
  }
  job.onBytes=text=>stage('engine',text);
  progressListener=job.onBytes;
  job.ready=(async()=>{
    const [,ocr]=await Promise.all([
      coreAssets().then(()=>stage('engine','计算组件已读取')),
      withOcr?walmartOcrAssets(text=>stage('ocr',text)).then(model=>{stage('ocr','识别组件已读取');return model;}):null,
      pageAssets()
    ]);
    if(job.cancelled)throw Error('已切换计算任务');
    if(progressListener===job.onBytes)progressListener=null;
    status('正在初始化本地计算环境…');
    const assets={...globalThis.gcAssets,platform:globalThis.platformArchive};
    const decode=k=>typeof assets[k]!=='string'?assets[k]:Uint8Array.fromBase64?Uint8Array.fromBase64(assets[k]):Uint8Array.from(atob(assets[k]),c=>c.charCodeAt(0));
    const code=[ocr?ocr.source:'','\n',withOcr?walmartAmounts.toString():'','\n',decode('pyodide.asm.js'),decode('pyodide.js'),'('+workerMain.toString()+')();'];
    delete assets['pyodide.asm.js'];delete assets['pyodide.js'];
    job.url=URL.createObjectURL(new Blob(code,{type:'text/javascript'}));
    job.worker=new Worker(job.url);
    let timer;
    try{
      await new Promise((resolve,reject)=>{
        timer=setTimeout(()=>reject(Error('本地计算环境启动超时，请点生成重试。')),60000);
        job.reject=reject;job.worker.onerror=e=>reject(Error(e.message||'本地计算组件无法启动'));
        job.worker.onmessage=({data})=>data.ready?resolve():reject(Error(data.error||'计算组件初始化失败'));
        job.worker.postMessage({assets,amazon:isAmazon(platform)});
      });
    }finally{clearTimeout(timer);}
    job.reject=null;job.ocr=ocr?{wasm:ocr.wasm,english:ocr.english}:null;
    status('计算组件已就绪。');
  })().catch(error=>{discardEngine(job);throw error;});
  return job;
}
function warmPlatform(platform){
  if(busy||platform!==mode)return;
  if(platform==='walmart'&&!$('walmart-pdf').files.length){
    coreAssets().catch(()=>{});return;
  }
  const withOcr=platform==='walmart'&&['opening','reserve','paid'].every(k=>!$('wm-'+k).value);
  const job=platformEngine(platform,withOcr);
  job.ready.catch(()=>{});
}
async function buildMonthly(event,maintenanceFile=null){
  event?.preventDefault();if(busy||!$('monthly').reportValidity())return;
  busy=true;
  if(!maintenanceFile)resetResult();
  fileProgress.start($('run').parentElement,'正在准备本次工作簿…');
  $('monthly').setAttribute('aria-busy','true');document.querySelectorAll('#business-nav,.site-switch').forEach(nav=>{nav.inert=true;});
  const files=Object.fromEntries([...document.querySelectorAll('[data-platform="'+mode+'"] input[type=file]')].filter(i=>!i.disabled&&i.files.length).flatMap(i=>Array.from(i.files,(file,n)=>[n?i.dataset.role+'_'+n:i.dataset.role,file])));
  if(maintenanceFile)files.maintenance=maintenanceFile;
  if(isAmazon(mode)&&!files.template){
    try{const saved=savedTemplate(mode);if(saved)files.saved_template=new File([saved],'template-rules.json');}catch{}
  }
  const controls=[...document.querySelectorAll('input:not(:disabled), button')];controls.forEach(e=>e.disabled=true);
  let job;
  try{
    const feeMapping=await FeeMapping.selected();
    if(feeMapping)files.fee_mapping=feeMapping;
    let manual=mode==='kickstarter'?$('ks-month').value:null;
    if(isShopify(mode))manual={action:finalizing(mode)?'finalize':'process',first:$(mode+'-first').checked,keep:$(mode+'-keep').checked};
    if(mode==='walmart'&&!manual){
      const entries=['opening','reserve','paid'].map(k=>[k,$('wm-'+k).value]);
      if(entries.some(([,v])=>v!=='')){
        if(entries.some(([,v])=>v===''))throw Error('手工核对时请填齐三个金额，零金额请填 0。');
        manual=Object.fromEntries(entries);
      }
    }
    job=platformEngine(mode,mode==='walmart'&&!manual);
    fileProgress.update('engine',job.message);
    await job.ready;
    fileProgress.update('read','正在读取所选账单文件…');
    const res=await new Promise((resolve,reject)=>{
      job.worker.onerror=e=>reject(Error(e.message||'计算组件运行失败'));
      job.worker.onmessage=({data})=>{if(data.status)fileProgress.update(data.step,data.status);else if(data.error)reject(Error(data.error));else resolve(data);};
      job.worker.postMessage({files,mode,manual,ocr:job.ocr});
    });
    if(res.templateProfile){try{localStorage.setItem(templateKey(mode),JSON.stringify(res.templateProfile));}catch{}}
    const blob=new Blob([res.bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    const downloadURL=URL.createObjectURL(blob);
    const snapshotURL=res.snapshotBytes?URL.createObjectURL(new Blob([res.snapshotBytes],{type:'application/json'})):null;
    const maintenanceURL=res.maintenanceBytes?URL.createObjectURL(new Blob([res.maintenanceBytes],{type:blob.type})):null;
    const previous=results.get(mode);
    if(previous){URL.revokeObjectURL(previous.url);if(previous.maintenanceURL)URL.revokeObjectURL(previous.maintenanceURL);}
    results.set(mode,{blob,url:downloadURL,maintenanceURL,maintenanceName:res.maintenanceName,snapshotURL,snapshotName:res.snapshotName,name:res.name,skuMapping:res.skuMapping,issues:res.issues,description:isShopify(mode)?res.summary:res.summary+(mode==='kickstarter'?' · 期内商品额 HKD ':' · 结算净额 ')+res.total+(mode==='tiktok'?' · 待解决 '+res.review+' 条 · 已核实 '+res.verified+' 条':' · 核对记录 '+res.review+' 条')});
    showResult();
    if(mode==='tiktok'){
      $('download').click();
      $('result').scrollIntoView({block:'nearest'});
    }
    fileProgress.done(res.name+' 已生成。');
    if(isShopify(mode)){$('status').textContent=res.snapshotName?'已生成审核定稿和结转快照。':'草稿已生成，请下载并审核订单明细。';return;}
    if(mode==='kickstarter'){$('status').textContent='已生成月结底稿，可下载 Excel 查看分摊、逐批发货和异常待核。';return;}
    if(mode==='walmart'){$('status').textContent='生成完成，可下载 Excel 查看透视表与打款核对。';return;}
    const stored=await MonthBook.put(mode,res.month,{description:res.summary+' · 净额 '+res.total,orders:res.orderIds});
    $('status').textContent=stored?'生成完成。本月订单可在「库存核对」查看谷仓出库依据。':'生成完成。浏览器未能保存本次月结记录，请下载 Excel。';
  }catch(e){fileProgress.fail(e.message);$('status').dataset.kind='error';$('status').textContent='无法生成：'+e.message;}
  finally{
    discardEngine(job);
    scheduleWarmup();
    busy=false;$('monthly').removeAttribute('aria-busy');document.querySelectorAll('#business-nav,.site-switch').forEach(nav=>{nav.inert=false;});
    controls.forEach(e=>e.disabled=false);updateReadiness();
    if(platformFromHash()!==mode)showPlatform(platformFromHash());
  }
}
$('amazonMaintenanceFile').onchange=async event=>{
  const input=event.target,file=input.files[0];
  if(file&&isAmazon(mode)&&results.has(mode)){
    await buildMonthly(null,file);
    input.value='';
  }
};
// Each completed job is destroyed with all its inputs. Warm only a fresh worker.
function scheduleWarmup(){
  warmWhenVisible(()=>{
    if(busy||prepared)return;
    if(isAmazon(mode))warmPlatform(mode);
    else if(canLoadParts())prepareParts().catch(()=>{});
  });
}
scheduleWarmup();
$('monthly').onsubmit=buildMonthly;
addEventListener('hashchange',()=>{if(!busy && platformFromHash()!==mode)showPlatform(platformFromHash());});
