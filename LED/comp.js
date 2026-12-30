(() => {
  'use strict';
  const id = key => document.getElementById(key);
  const mailApi=id('subscribe').dataset.mailApi;
  const provider=mailApi?'Cloudflare / Resend':'FormSubmit';
  id('provider').textContent=provider;
  const attempts=new Map();
  const words = {
    portal:'供应商平台', title:'LED 显示屏项目',
    intro:'查看屏幕规格，提交出厂单价（RMB/m²）。',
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
    bid:'提交报价', close:'关闭', company:'公司名称', email:'联系邮箱',
    pitch:'报价点间距', days:'生产周期（天）', price:'出厂单价（RMB/m²）',
    notes:'型号、箱体尺寸及备注（选填）',
    notice:'在线提交的报价和联系方式将通过 '+provider+' 发送给 ImporteLED，不会自动生成订单。',
    send:'发送报价', sending:'发送中…', sent:'报价已提交给 ImporteLED。',
    privacy:'隐私政策（葡萄牙语）'
  };
  const t = key => words[key];
  const bidRecipient = 'thiago@caring.com.br';
  const {projects = [], date} = window.compProjects || {};
  const form = id('quote');
  const dialog = id('bid');
  const number = value => Number(value.toFixed(6));
  const area = p => p.width ? number(p.width*p.height) : p.area;
  const size = p => p.width + ' 米 × ' + p.height + ' 米';
  const pitches = p => p.pitches.map(v=>'P'+v).join(' / ') || t('unknown');
  let filter = 'all', limit = 12, current;
  const bids = new Map();

  // Scale both axes together. The LED artwork illustrates aspect ratio only.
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
      activation:'收件邮箱尚未激活。请直接发送电子邮件。',
      rejected:'邮件服务未接受此次提交，请改用电子邮件。',
      limited:'提交过于频繁，请稍后再试。',
      unavailable:'邮件服务暂时不可用，请稍后再试或改用电子邮件。'
    };
    return (messages[error.name] || messages[error.message] || '尚未收到有效确认，请先检查邮箱，避免重复提交。')
      + ' 联系邮箱：'+recipient;
  }

  async function sendRequest(recipient,subject,details,notify,payload){
    const controller=new AbortController();
    const timeout=setTimeout(()=>controller.abort(),mailApi?22000:120000);
    notify('正在等待邮件服务确认…');
    const slow=setTimeout(()=>notify('邮件服务响应较慢，正在等待确认，请勿重复提交。'),8000);

    try{
      // Reuse the same key after an uncertain response, until the form changes.
      const key=payload.project || payload.type;
      let attempt;
      if(mailApi){
        const body=JSON.stringify(payload);
        attempt=attempts.get(key);
        if(attempt?.body!==body){
          attempt={body,id:crypto.randomUUID()};
          attempts.set(key,attempt);
        }
      }
      // A string body uses text/plain and avoids an extra CORS preflight.
      const response=await fetch(mailApi || 'https://formsubmit.co/ajax/'+recipient,{
        method:'POST',signal:controller.signal,headers:{Accept:'application/json'},
        body:mailApi?JSON.stringify({...payload,id:attempt.id}):
          new URLSearchParams({_subject:subject,_template:'table',...details})
      });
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
  function resetMail(form){
    const options=id(form.id+'-options');
    options.hidden=false;
    options.querySelector('div').textContent='';
    const text=options.querySelector('textarea');
    text.value='';
    text.hidden=true;
  }
  function prepareMail(button,recipient,subject,details,pending){
    const options=button.parentElement;
    const status=options.querySelector('div');
    const text=options.querySelector('textarea');
    const body=details.email || Object.entries(details).map(([k,v])=>k+'：'+v).join('\n');
    const warning=pending?'在线提交仍在处理中，请避免重复发送。':'';
    text.hidden=true;
    if(button.value==='copy'){
      text.value='收件人：'+recipient+'\n主题：'+subject+'\n\n'+body;
      text.hidden=false;
      text.select();
      status.textContent=warning+'请复制以下内容，并在邮箱中发送。';
      navigator.clipboard?.writeText(text.value).then(()=>{
        if(!text.hidden)status.textContent=warning+'已复制，请在邮箱中粘贴并发送至 '+recipient+'。';
      }).catch(()=>{});
    }else{
      status.textContent=warning+'请在邮箱应用中点击发送。若未打开，请使用复制功能。收件人：'+recipient;
      window.location.href='mailto:'+recipient+'?subject='+encodeURIComponent(subject)+'&body='+encodeURIComponent(body);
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
    resetMail(subscribe);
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
    const subject='ImporteLED | 新项目通知订阅申请';
    const details={email:email.value.trim()};
    if(event.submitter?.parentElement===id('subscribe-options'))
      return prepareMail(event.submitter,subscriptionRecipient,subject,details,submit.disabled);
    if(submit.disabled)return;
    resetSubscription();
    submit.disabled=true;
    email.readOnly=true;
    submit.textContent='提交中…';
    try{
      await sendRequest(subscriptionRecipient,subject,details,message=>{result.textContent=message},{type:'subscribe',...details});
      result.dataset.error='false';
      result.textContent='订阅申请已提交，等待 ImporteLED 团队确认。';
      subscribe.reset();
      subscribe.hidden=true;
      id('subscribe-options').hidden=true;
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

  function openBid(p){
    current=p;
    form.reset();form.hidden=false;
    for(const field of form.querySelectorAll('input'))field.setCustomValidity('');
    id('spec').textContent=[p.id,size(p),area(p)+' 平方米',pitches(p)].join(' · ');
    id('send').textContent=t('send');
    id('feedback').textContent='';
    resetMail(form);
    const bid=bids.get(p.id);
    if(bid)for(const [name,value] of Object.entries(bid.data))form.elements[name].value=value;
    updateBid();
    dialog.showModal();
  }
  const errors={
    company:'请输入公司名称。',email:'请输入有效的电子邮箱地址。',pitch:'请填写报价点间距，例如 P2.5。',
    days:'请输入 1 至 999 天之间的整数。',price:'请输入出厂单价（RMB/m²），范围为 0.01 至 1,000,000，最多保留两位小数。'
  };
  form.addEventListener('invalid',e=>e.target.setCustomValidity(errors[e.target.name]),true);
  function updateBid(){
    const bid=bids.get(current.id);
    const pending=!!bid?.pending;
    for(const field of form.querySelectorAll('input,textarea'))field.readOnly=pending;
    id('send').disabled=pending;
    id('send').textContent=t(pending?'sending':'send');
    form.hidden=id('quote-options').hidden=!!bid?.sent;
    id('new-quote').hidden=!bid?.sent;
    id('feedback').textContent=bid?.message || '';
  }
  form.oninput=event=>{
    event.target.setCustomValidity('');
    bids.delete(current.id);
    resetMail(form);
    updateBid();
  };
  form.onsubmit=async event=>{
    event.preventDefault();
    if(form.hidden || !current?.width || !form.reportValidity())return;
    const data=Object.fromEntries(new FormData(form));
    const subject='ImporteLED | 出厂报价 | '+current.id;
    const details={
      '项目编号':current.id,'屏幕尺寸（宽 × 高）':size(current),'面积（平方米）':area(current),
      '使用环境':t(current.env),'安装方式':t(current.installation),'可选点间距':pitches(current),'数据日期':date,
      '公司名称':data.company.trim(),'联系邮箱':data.email,'报价点间距':data.pitch.trim(),
      '生产周期（天）':data.days,[t('price')]:data.price,
      '备注':data.notes
    };
    const key=current.id;
    const pending=!!bids.get(key)?.pending;
    if(event.submitter?.parentElement===id('quote-options'))
      return prepareMail(event.submitter,bidRecipient,subject,details,pending);
    if(pending)return;
    resetMail(form);
    // Keep the response attached to its project even if another dialog opens.
    const bid={data,pending:true};
    const notify=message=>{
      bid.message=message;
      if(current.id===key)id('feedback').textContent=message;
    };
    bids.set(key,bid);
    updateBid();
    try{
      await sendRequest(bidRecipient,subject,details,notify,{
        type:'quote',project:key,company:data.company.trim(),email:data.email.trim(),
        pitch:data.pitch.trim(),price:Number(data.price),days:Number(data.days),notes:data.notes
      });
      bid.sent=true;
      bid.data={};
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
    resetMail(form);
    updateBid();
  };
  id('close').onclick=()=>dialog.close();
  id('query').oninput=()=>render();
  id('mount').onchange=id('order').onchange=()=>render();
  id('more').onclick=()=>render(true);
  setup();
})();
