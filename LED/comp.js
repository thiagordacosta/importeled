(() => {
  'use strict';
  const id = key => document.getElementById(key);
  const mailApi=id('subscribe').dataset.mailApi;
  const attempts=new Map();
  const fileIds=new WeakMap();
  const words = {
    portal:'供应商平台', title:'LED 显示屏项目',
    intro:'查看屏幕规格，上传报价文件。',
    search:'搜索项目编号或点间距',
    all:'可报价', indoor:'室内', outdoor:'户外',
    unknown:'未指定', pending:'尺寸待确认',
    mount:'全部安装方式', fixed:'固定安装', mobile:'移动安装',
    order:'项目排序', recent:'项目编号 ↓', largest:'面积从大到小', smallest:'面积从小到大',
    updated:'数据日期', noData:'无法加载项目，请刷新页面。',
    empty:'没有匹配的项目，请更改筛选条件。',
    more:'加载更多项目', dimensions:'宽 × 高',
    area:'面积', missing:'尺寸待确认', waiting:'确认尺寸后即可报价。',
    pitches:'可选点间距', installation:'安装方式',
    bid:'提交报价', close:'关闭',
    send:'发送报价', sending:'发送中…', sent:'报价已提交给 ImporteLED。',
    privacy:'隐私政策（葡萄牙语）'
  };
  const t = key => words[key];
  const bidRecipient = 'thiago@caring.com.br';
  let projects = window.compProjects?.projects || [];
  let date = window.compProjects?.date || '';
  let projectsSig = '';
  const form = id('quote');
  const dialog = id('bid');
  const number = value => Number(value.toFixed(6));
  const area = p => p.width ? number(p.width*p.height) : p.area;
  const size = p => p.width + ' 米 × ' + p.height + ' 米';
  const pitches = p => p.pitches.map(v=>'P'+v).join(' / ') || t('unknown');
  let filter = 'all', limit = 12, current;
  const bids = new Map();

  // Same whitelist mapping as scripts/build-comp-projects.cjs (N,O,P,Q,S only).

  function dimensions(raw) {
    const str = String(raw || '').toLowerCase().replace(/,/g,'.').replace(/_/g,' ').trim();
    const length = (value, unit) => Number(value) / ({cm:100,mm:1000}[unit] || 1);
    const valid = x => x > 0 && x <= 200;
    const pair = (w,h) => valid(w) && valid(h) ? {width:w,height:h} : {};
    const axis = '(\\d{1,5}(?:\\.\\d{1,3})?)\\s*(mm|cm|metros?|m)?';
    const labeled = str.match(new RegExp('^largura\\s*'+axis+'\\s*altura\\s*'+axis+'$'));
    if (labeled) return pair(length(labeled[1],labeled[2]),length(labeled[3],labeled[4]));
    const reversed = str.match(new RegExp('^'+axis+'\\s*(?:de )?altura\\s*x\\s*'+axis+'\\s*largura$'));
    if (reversed) return pair(length(reversed[3],reversed[4]),length(reversed[1],reversed[2]));
    const m = str.match(new RegExp('^(?:outro\\s+)?'+axis+'\\s*(?:x|×|por|\\*)\\s*'+axis+'$'));
    if (m) return pair(length(m[1],m[2]||m[4]),length(m[3],m[4]||m[2]));
    const area = str.match(/^(\d{1,4}(?:\.\d+)?)\s*(?:m²|m2|metros quadrados)?$/);
    return area && Number(area[1]) > 0 ? {area:Number(area[1])} : {};
  }

  function mapRow({c}, index) {
      const [app,inside,outside,mount,sizeText] = Array.from({length:5},(_,i)=>String(c?.[i]?.v ?? '').trim());
      if (![app,inside,outside,mount,sizeText].some(Boolean)) return null;
      const env = /^indoor/i.test(app) ? 'indoor' : /^outdoor/i.test(app) ? 'outdoor' : 'unknown';
      const installation = /^sim/i.test(mount) ? 'fixed' : /^n[aã]o/i.test(mount) ? 'mobile' : 'unknown';
      const distance = env === 'indoor' ? inside : outside;
      const pitchList = [...distance.matchAll(/p(\d{1,2}(?:[.,]\d{1,3})?\+?)/gi)].map(m=>m[1].replace(',','.'));
      return {id:'LED-'+String(index+2).padStart(4,'0'), env, installation, pitches:pitchList, ...dimensions(sizeText)};
    }

  function sheetTable(query) {
      return new Promise((resolve, reject) => {
        const sheetId = globalThis.ImporteLEDPublicSheetId;
        if (!/^[A-Za-z0-9_-]{20,}$/.test(sheetId || '')) return reject(new Error('no-sheet'));
        const callback = `importeledComp_${Date.now()}_${Math.random().toString(36).slice(2)}`;
        const url = new URL(`https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq`);
        url.searchParams.set('gid', '0');
        url.searchParams.set('headers', '1');
        url.searchParams.set('tq', query);
        url.searchParams.set('tqx', `responseHandler:${callback}`);
        const script = document.createElement('script');
        const timer = setTimeout(() => { cleanup(); reject(new Error('timeout')); }, 20000);
        function cleanup() {
          clearTimeout(timer);
          try { delete globalThis[callback]; } catch (_) { globalThis[callback] = undefined; }
          script.remove();
        }
        globalThis[callback] = response => {
          cleanup();
          if (!response?.table) return reject(new Error('bad-response'));
          resolve(response.table);
        };
        script.onerror = () => { cleanup(); reject(new Error('network')); };
        script.src = url.href;
        document.head.appendChild(script);
      });
    }

  async function loadLiveProjects() {
      const table = await sheetTable('select N,O,P,Q,S');
      if (table?.cols?.map(c => c.id).join() !== 'N,O,P,Q,S') throw new Error('layout');
      return (table.rows || []).map(mapRow).filter(Boolean).reverse();
    }

  async function refreshProjects() {
      try {
        const next = await loadLiveProjects();
        const sig = JSON.stringify(next);
        if (sig === projectsSig) return false;
        projectsSig = sig;
        projects = next;
        date = new Date().toISOString().slice(0, 10);
        return true;
      } catch (_) {
        return false;
      }
    }

  function draw(canvas,p) {
      const scale = Math.min(257/p.width,116/p.height);
      const w = p.width*scale, h = p.height*scale, x = (302-w)/2, y = (150-h)/2;
      const ctx = canvas.getContext('2d');
      ctx.scale(2,2);
      ctx.translate(x,y);
      ctx.fillStyle='#101e38';
      ctx.shadowColor='#0e234347';ctx.shadowBlur=16;ctx.shadowOffsetY=8;
      ctx.fillRect(-4,-4,w+8,h+9);
      ctx.shadowColor='transparent';
      ctx.save();ctx.beginPath();ctx.rect(0,0,w,h);ctx.clip();
      const gradient=ctx.createLinearGradient(0,0,w,h);
      const colors = p.env==='outdoor' ? ['#031f64','#0770bd','#04c2bf','#072868'] : ['#06135b','#094fe0','#6837e1','#1d0b60'];
      colors.forEach((color,i)=>gradient.addColorStop(i/3,color));
      ctx.fillStyle=gradient;ctx.fillRect(0,0,w,h);
      ctx.globalCompositeOperation='lighter';
      for(let j=0;j<68;j++){
        const k=j/67;
        ctx.beginPath();ctx.moveTo(0,h*(.15+k*.65));
        ctx.bezierCurveTo(.38*w,h*(1.4-k),.6*w,h*(-.48+1.6*k),w,h*(.35+.39*k));
        ctx.strokeStyle=j%6===0?'#91f3ff52':'#43baff23';ctx.lineWidth=.9;ctx.stroke();
      }
      ctx.globalCompositeOperation='source-over';ctx.fillStyle='#06174670';
      for(let a=0;a<w;a+=3)ctx.fillRect(a,0,.5,h);
      for(let b=0;b<h;b+=3)ctx.fillRect(0,b,w,.5);
      ctx.restore();
      ctx.strokeStyle='#7890af';ctx.fillStyle='#1a406d';ctx.lineWidth=.9;
      ctx.font='600 12px system-ui';ctx.textAlign='center';ctx.textBaseline='middle';
      function measure(len,label){
        const gap=ctx.measureText(label).width/2+5;
        ctx.beginPath();
        for(const end of [0,len]){ctx.moveTo(end,-4);ctx.lineTo(end,4);
          if(len>gap*2){ctx.moveTo(end,0);ctx.lineTo(len/2+(end===0?-gap:gap),0)}}
        if(len>gap*2)ctx.stroke();
        ctx.fillText(label,len/2,0);
      }
      ctx.save();ctx.translate(0,h+21);measure(w,p.width+' 米');ctx.restore();
      ctx.translate(w+21,h);ctx.rotate(-Math.PI/2);measure(h,p.height+' 米');
    }

  function card(p) {
    const el = document.createElement('article');
    el.innerHTML = `
      <div class="card-top"><h3>${p.id}</h3><span class="badge ${p.env}"><svg aria-hidden="true"><use href="#${p.env==='outdoor'?'sun':'house'}"/></svg>${t(p.env)}</span></div>
      <div class="drawing">${p.width?'<canvas width="680" height="356" aria-hidden="true"></canvas>':t('missing')}</div>
      <div class="content">
        <div class="size"><span>${p.width?size(p):t('missing')}</span><small>${area(p)?area(p)+' 平方米':''}</small></div>
        <dl><div><dt>${t('pitches')}</dt><dd>${pitches(p)}</dd></div><div><dt>${t('installation')}</dt><dd>${t(p.installation)}</dd></div></dl>
        ${p.width?'<button type="button" class="primary">'+t('bid')+'<svg aria-hidden="true"><use href="#arrow"/></svg></button>':'<p class="hint">'+t('waiting')+'</p>'}
      </div>`;
    if(p.width) {
      el.querySelector('.size').setAttribute('aria-label',t('dimensions')+' '+size(p)+', '+t('area')+' '+area(p)+' 平方米');
      draw(el.querySelector('canvas'),p);
      el.querySelector('button').onclick=()=>openBid(p);
    }
    return el;
  }

  const matches = (p,key) => key==='pending' ? !p.width : !!p.width && (key==='all'||key===p.env);
  function render(append=false) {
    const search=id('query').value.trim().toLowerCase();
    const rows=projects.filter(p=>matches(p,filter) && (!id('mount').value||id('mount').value===p.installation)
      && (p.id+' '+pitches(p)).toLowerCase().includes(search));
    const sort=id('order').value;
    if(sort!=='recent') rows.sort((a,b)=>((area(a)||0)-(area(b)||0))*(sort==='largest'?-1:1));
    const grid=id('projects');
    if(!append) {grid.replaceChildren();limit=12;}
    else limit+=12;
    for(const p of rows.slice(grid.childElementCount,limit))grid.append(card(p));
    id('more').hidden=limit>=rows.length;
    id('empty').hidden=rows.length>0;
    id('empty').textContent=t(projects.length?'empty':'noData');
    id('count').textContent='共 '+rows.length+' 个项目，已显示 '+grid.childElementCount+' 个';
    for(const button of id('tabs').children)button.setAttribute('aria-pressed',button.value===filter);
  }
  function setup(){
    for(const el of document.querySelectorAll('[data-t]'))el.textContent=t(el.dataset.t);
    id('query').placeholder=t('search');
    id('query').setAttribute('aria-label',t('search'));
    id('close').setAttribute('aria-label',t('close'));
    id('more').textContent=t('more');
    id('date').textContent=date?t('updated')+'：'+new Date(date+'T00:00:00').toLocaleDateString('zh-CN',{dateStyle:'long'}):'';
    for(const [key,values] of [['mount',['','fixed','mobile']],['order',['recent','largest','smallest']]]){
      const select=id(key), value=select.value;
      select.setAttribute('aria-label',t(key));
      select.replaceChildren(...values.map(v=>new Option(t(v||key),v)));
      if(value)select.value=value;
    }
    id('tabs').replaceChildren();
    for(const key of ['all','indoor','outdoor','pending']){
      const button=document.createElement('button');
      button.value=key;
      button.innerHTML=t(key)+'<span>'+projects.filter(p=>matches(p,key)).length+'</span>';
      button.onclick=()=>{filter=key;render()};
      id('tabs').append(button);
    }
    render();
  }
  function deliveryError(recipient,error){
    const messages={
      AbortError:'未收到提交确认。请先联系收件人核实，避免重复发送。',
      TypeError:'无法连接到邮件服务，请检查网络或改用电子邮件。',
      attachment:'附件无效。请重新选择不超过 50 MB 的 PDF、XLS 或 XLSX 文件。',
      activation:'收件邮箱尚未激活。请直接发送电子邮件。',
      rejected:'邮件服务未接受此次提交，请改用电子邮件。',
      limited:'提交过于频繁，请稍后再试。',
      unavailable:'邮件服务暂时不可用，请稍后再试或改用电子邮件。'
    };
    return (messages[error.name] || messages[error.message] || '尚未收到有效确认，请先检查邮箱，避免重复提交。')
      + ' 联系邮箱：'+recipient;
  }

  async function sendRequest(notify,payload,file){
    const controller=new AbortController();
    const large=file && file.size>10*1024*1024;
    const timeout=setTimeout(()=>controller.abort(),large?600000:file?120000:mailApi?22000:120000);
    notify(file?'正在上传文件并提交报价…':'正在等待邮件服务确认…');
    const slow=setTimeout(()=>notify(file?'文件正在上传或等待确认，请勿重复提交。':'邮件服务响应较慢，正在等待确认，请勿重复提交。'),8000);

    try{
      // Reuse the same key after an uncertain response, until the form changes.
      const key=payload.project || payload.type;
      let attempt;
      if(mailApi){
        const body=JSON.stringify(payload);
        attempt=attempts.get(key);
        if(file && !fileIds.has(file))fileIds.set(file,crypto.randomUUID());
        const fileId=fileIds.get(file);
        if(attempt?.body!==body || attempt.fileId!==fileId){
          attempt={body,fileId,id:crypto.randomUUID()};
          attempts.set(key,attempt);
        }
      }
      let body;
      if(large){
        const metadata={...payload,id:attempt.id,extension:file.name.split('.').pop().toLowerCase()};
        body=new Blob([JSON.stringify(metadata)+'\n',file],{type:'text/plain'});
      }else if(mailApi){
        if(file)payload.attachment=await encodeAttachment(file);
        body=JSON.stringify({...payload,id:attempt.id});
      }else{
        body=new URLSearchParams({_subject:'ImporteLED | 新项目通知订阅申请',_template:'table',email:payload.email});
      }
      const endpoint=mailApi || 'https://formsubmit.co/ajax/'+subscriptionRecipient;
      const response=await fetch(large?endpoint+'/upload':endpoint,{
        method:'POST',signal:controller.signal,headers:{Accept:'application/json'},body
      });
      if(file && [413,415,422].includes(response.status))throw Error('attachment');
      if(response.status===429)throw Error('limited');
      if(response.status>=500)throw Error('unavailable');
      const data=await response.json();
      if(/activat|confirm your email/i.test(data?.message||''))throw Error('activation');
      if(!response.ok || String(data?.success)!=='true'){
        throw Error('rejected');
      }
      if(mailApi)attempts.delete(key);
    }finally{
      clearTimeout(timeout);
      clearTimeout(slow);
    }
  }
  const subscribe=id('subscribe');
  const subscriptionRecipient=new URL(subscribe.action).pathname.slice(1);
  const email=subscribe.elements.email;
  const submit=subscribe.querySelector('button');
  const result=id('subscription-result');
  function resetSubscription(){
    email.setCustomValidity('');
    result.textContent='';
    id('subscribe-another').hidden=true;
  }
  email.oninvalid=()=>email.setCustomValidity('请输入有效的工作邮箱地址。');
  email.oninput=resetSubscription;
  id('subscribe-another').onclick=()=>{
    resetSubscription();
    subscribe.hidden=false;
    email.focus();
  };
  subscribe.onsubmit=async event=>{
    event.preventDefault();
    if(subscribe.hidden || !subscribe.reportValidity())return;
    const details={email:email.value.trim()};
    if(submit.disabled)return;
    resetSubscription();
    submit.disabled=true;
    email.readOnly=true;
    submit.textContent='提交中…';
    try{
      await sendRequest(message=>{result.textContent=message},{type:'subscribe',...details});
      result.dataset.error='false';
      result.textContent='订阅申请已提交，等待 ImporteLED 团队确认。';
      subscribe.reset();
      subscribe.hidden=true;
      id('subscribe-another').hidden=false;
    }catch(error){
      result.dataset.error='true';
      result.textContent=deliveryError(subscriptionRecipient,error);
    }finally{
      submit.disabled=false;
      email.readOnly=false;
      submit.textContent='申请订阅';
    }
  };

  const picker=id('attachment');
  id('attachment-box').hidden=!mailApi;
  let attachment;
  function showAttachment(file,error=''){
    attachment=file;
    picker.value='';
    id('filename').textContent=error || file?.name || '';
    id('filename').dataset.error=String(!!error);
    id('remove-file').hidden=!file && !error;
    id('choose-file').textContent=file?'更换文件':'选择文件';
  }
  id('choose-file').onclick=()=>picker.click();
  id('remove-file').onclick=()=>{
    bids.delete(current.id);
    showAttachment();
    updateBid();
    id('choose-file').focus();
  };
  picker.onchange=()=>{
    const file=picker.files[0];
    if(!file)return;
    bids.delete(current.id);
    if(!file.size || file.size>50*1024*1024 || !/\.(pdf|xls|xlsx)$/i.test(file.name)){
      showAttachment(null,'请选择不超过 50 MB 的非空 PDF、XLS 或 XLSX 文件。');
    }else showAttachment(file);
    updateBid();
  };
  function encodeAttachment(file){
    return new Promise((resolve,reject)=>{
      const reader=new FileReader();
      reader.onerror=reader.onabort=()=>reject(Error('attachment'));
      reader.onload=()=>resolve({extension:file.name.split('.').pop().toLowerCase(),content:reader.result.split(',')[1]});
      reader.readAsDataURL(file);
    });
  }

  function openBid(p){
    current=p;
    id('spec').textContent=[p.id,t(p.env),size(p),area(p)+' 平方米',pitches(p)].join(' · ');
    showAttachment(bids.get(p.id)?.file);
    updateBid();
    dialog.showModal();
  }
  function updateBid(){
    const bid=bids.get(current.id);
    const pending=!!bid?.pending;
    picker.disabled=id('choose-file').disabled=id('remove-file').disabled=pending;
    id('send').disabled=pending || !attachment || !mailApi;
    id('send').textContent=t(pending?'sending':'send');
    form.hidden=!!bid?.sent;
    id('new-quote').hidden=!bid?.sent;
    id('feedback').textContent=bid?.message || '';
  }
  form.onsubmit=async event=>{
    event.preventDefault();
    if(!attachment || !mailApi || form.hidden || !current?.width)return;
    const key=current.id;
    const pending=!!bids.get(key)?.pending;
    if(pending)return;
    // Keep the response attached to its project even if another dialog opens.
    const bid={file:attachment,pending:true};
    const notify=message=>{
      bid.message=message;
      if(current.id===key)id('feedback').textContent=message;
    };
    bids.set(key,bid);
    updateBid();
    try{
      await sendRequest(notify,{type:'quote',project:key},bid.file);
      bid.file=undefined;
      if(current.id===key)showAttachment();
      bid.sent=true;
      bid.message=t('sent');
    }catch(error){
      bid.message=deliveryError(bidRecipient,error);
    }finally{
      bid.pending=false;
      if(current.id===key)updateBid();
    }
  };
  id('new-quote').onclick=()=>{
    bids.delete(current.id);
    form.reset();
    showAttachment();
    updateBid();
    id('choose-file').focus();
  };
  id('close').onclick=()=>dialog.close();
  id('query').oninput=()=>render();
  id('mount').onchange=id('order').onchange=()=>render();
  id('more').onclick=()=>render(true);
  setup();
  (async () => {
    if (await refreshProjects()) setup();
    const tick = async () => {
      if (document.visibilityState === 'hidden') return;
      if (await refreshProjects()) setup();
    };
    setInterval(tick, 60000);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') tick();
    });
  })();
})();
