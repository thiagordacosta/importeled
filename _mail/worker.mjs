import {directLimit,uploadLimit,validFile,readUpload,storeFile,download} from './files.mjs';
const origin='https://importeled.club';
const board=origin+'/LED/comp.html';
const sheetId='1O09lk9wRvvukM93His-xteZDjo_n-O4A9aOTxCXT-ek';
const headers={'Access-Control-Allow-Origin':origin,'Cache-Control':'no-store'};
const reply=status=>Response.json({success:status===200},{status,headers});
const labels={indoor:'Interno',outdoor:'Externo',fixed:'Fixo',mobile:'Móvel',
  indoor_zh:'室内',outdoor_zh:'室外',fixed_zh:'固定',mobile_zh:'移动'};
const line=(v,max)=>typeof v==='string' && v.trim().length>0 && v.length<=max && !/[\x00-\x1F\x7F]/.test(v);
const emailOk=v=>line(v,150) && /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(v);
const subKey=email=>'sub:'+email.toLowerCase();
const stateKey='notify-state';

function dimensions(raw){
  const str=String(raw||'').toLowerCase().replace(/,/g,'.').replace(/_/g,' ').trim();
  const length=(value,unit)=>Number(value)/({cm:100,mm:1000}[unit]||1);
  const valid=x=>x>0 && x<=200;
  const pair=(w,h)=>valid(w)&&valid(h)?{width:w,height:h}:{};
  const axis='(\\d{1,5}(?:\\.\\d{1,3})?)\\s*(mm|cm|metros?|m)?';
  const labeled=str.match(new RegExp('(?:largura|width|w)\\s*[:=]?\\s*'+axis+
    '[\\s,;|/]*'+'(?:altura|height|h)\\s*[:=]?\\s*'+axis,'i'));
  if(labeled)return pair(length(labeled[1],labeled[2]),length(labeled[3],labeled[4]));
  const m=str.match(new RegExp('^(?:outro\\s+)?'+axis+'\\s*(?:x|×|por|\\*)\\s*'+axis+'$'));
  if(m)return pair(length(m[1],m[2]||m[4]),length(m[3],m[4]||m[2]));
  const area=str.match(/^(\d{1,5}(?:\.\d{1,3})?)\s*(?:m2|m²)?$/);
  return area && Number(area[1])>0?{area:Number(area[1])}:{};
}

function project({c},index){
  const [app,inside,outside,mount,size]=Array.from({length:5},(_,i)=>String(c[i]?.v??'').trim());
  if(![app,inside,outside,mount,size].some(Boolean))return null;
  const env=/^indoor/i.test(app)?'indoor':/^outdoor/i.test(app)?'outdoor':'unknown';
  const installation=/^sim/i.test(mount)?'fixed':/^n[aã]o/i.test(mount)?'mobile':'unknown';
  const distance=env==='indoor'?inside:outside;
  const pitches=[...distance.matchAll(/p(\d{1,2}(?:[.,]\d{1,3})?\+?)/gi)].map(m=>m[1].replace(',','.'));
  return {id:'LED-'+String(index+2).padStart(4,'0'),env,installation,pitches,...dimensions(size)};
}

function projectLines(p,lang='pt'){
  const zh=lang==='zh';
  const env=zh?(labels[p.env+'_zh']||p.env||'—'):(labels[p.env]||p.env||'—');
  const install=zh?(labels[p.installation+'_zh']||p.installation||'—'):(labels[p.installation]||p.installation||'—');
  const size=p.width&&p.height?(p.width+' × '+p.height+(zh?' 米':' m')):(p.area?(p.area+(zh?' m²':' m²')):'—');
  const area=p.width&&p.height?Number((p.width*p.height).toFixed(6))+(zh?' m²':' m²'):'—';
  const pitches=(p.pitches||[]).map(v=>'P'+v).join(' / ')||'—';
  if(zh){
    return ['项目: '+p.id,'尺寸: '+size,'面积: '+area,'环境: '+env,'安装: '+install,'点距: '+pitches];
  }
  return ['Projeto: '+p.id,'Dimensões: '+size,'Área: '+area,'Ambiente: '+env,'Instalação: '+install,'Pitches: '+pitches];
}

function message(data,snapshot){
  if(data.type==='subscribe'){
    const email=data.email;
    if(!emailOk(email))return;
    return {to:['thiago@importeled.club'],subject:'ImporteLED | Cadastro de fornecedor',text:email,reply_to:email};
  }
  if(data.type!=='quote')return;
  const p=snapshot.projects.find(item=>item.id===data.project);
  if(!p?.width || !p.height)return;
  return {
    to:['thiago@caring.com.br'],subject:'ImporteLED | Cotação | '+p.id,
    text:[
      'Projeto: '+p.id,'Dimensões solicitadas (largura × altura): '+p.width+' × '+p.height+' m',
      'Área solicitada: '+Number((p.width*p.height).toFixed(6))+' m²',
      'Ambiente: '+(labels[p.env]||'—'),'Instalação: '+(labels[p.installation]||'—'),
      'Pitches: '+(p.pitches.map(v=>'P'+v).join(' / ')||'—'),'Data dos dados: '+snapshot.date
    ].join('\n')
  };
}

const maxEncoded=4*Math.ceil(directLimit/3);
function validAttachment(file){
  const {extension,content}=file || {};
  if(typeof content!=='string' || !content.length || content.length>maxEncoded || content.length%4 ||
    /[^a-zA-Z0-9+/=]/.test(content))return false;
  try{
    const decoded=atob(content);
    if(decoded.length>directLimit)return false;
    const bytes=new Uint8Array(decoded.length);
    for(let i=0;i<bytes.length;i++)bytes[i]=decoded.charCodeAt(i);
    return validFile(extension,bytes);
  }catch{return false}
}

async function sendMail(env,send,mail,key,timeout=15000){
  const response=await send('https://api.resend.com/emails',{
    method:'POST',headers:{Authorization:'Bearer '+env.RESEND_API_KEY,
      'Content-Type':'application/json','Idempotency-Key':key},
    body:JSON.stringify({...mail,from:'ImporteLED <formularios@avisos.importeled.club>'}),
    signal:AbortSignal.timeout(timeout)
  });
  if(!response.ok)throw Object.assign(new Error('resend'),{status:response.status===429?429:502});
  const result=await response.json();
  if(!result?.id)throw Object.assign(new Error('resend-id'),{status:502});
  return result;
}

async function saveSubscriber(store,email){
  if(!store)return;
  await store.put(subKey(email),JSON.stringify({email,at:Date.now()}));
}

async function listSubscribers(store){
  if(!store?.list)return [];
  const emails=[];
  let cursor;
  do{
    const page=await store.list({prefix:'sub:',cursor,limit:1000});
    for(const key of page.keys||[]){
      const value=await store.get(key.name,'json');
      const email=value?.email||key.name.slice(4);
      if(emailOk(email))emails.push(email);
    }
    cursor=page.list_complete?undefined:page.cursor;
  }while(cursor);
  return [...new Set(emails.map(v=>v.toLowerCase()))];
}

async function loadSheetProjects(send){
  const url=new URL('https://docs.google.com/spreadsheets/d/'+sheetId+'/gviz/tq');
  url.search=new URLSearchParams({tqx:'out:json',tq:'select N,O,P,Q,S',headers:'1',gid:'0'}).toString();
  const response=await send(url,{signal:AbortSignal.timeout(15000)});
  if(!response.ok)throw new Error('sheet');
  const text=await response.text();
  const start=text.indexOf('{');
  const end=text.lastIndexOf('}');
  if(start<0 || end<=start)throw new Error('sheet-json');
  const table=JSON.parse(text.slice(start,end+1))?.table;
  return (table?.rows||[]).map(project).filter(Boolean);
}

function notifyMail(projects){
  const body=[
    '有新的询价项目可报价：','',
    ...projects.flatMap((p,i)=>[...(i?['']:[]),...projectLines(p,'zh')]),
    '','打开看板报价：',board,'','ImporteLED'
  ].join('\n');
  const ids=projects.map(p=>p.id).join(', ');
  return {
    subject:projects.length===1
      ?('ImporteLED | 新项目 '+projects[0].id)
      :('ImporteLED | '+projects.length+' 个新项目'),
    text:body,
    _ids:ids
  };
}

async function notifyNewProjects(env,send,options={}){
  if(!env.RESEND_API_KEY || !env.QUOTE_FILES)return {ok:false,reason:'config'};
  const projects=options.projects || await loadSheetProjects(send);
  const ids=projects.map(p=>p.id);
  const prev=await env.QUOTE_FILES.get(stateKey,'json');
  // First run only records the current board so history is not spammed.
  if(prev==null || !Array.isArray(prev.ids)){
    await env.QUOTE_FILES.put(stateKey,JSON.stringify({ids,at:Date.now()}));
    return {ok:true,seeded:true,count:ids.length,sent:0};
  }
  const seen=new Set(prev.ids);
  const fresh=projects.filter(p=>!seen.has(p.id));
  if(!fresh.length)return {ok:true,count:0,sent:0};
  const subscribers=options.subscribers || await listSubscribers(env.QUOTE_FILES);
  if(!subscribers.length){
    await env.QUOTE_FILES.put(stateKey,JSON.stringify({ids:[...seen,...fresh.map(p=>p.id)],at:Date.now()}));
    return {ok:true,count:fresh.length,sent:0,subscribers:0};
  }
  const template=notifyMail(fresh);
  const stamp=fresh.map(p=>p.id).sort().join('+').slice(0,80);
  let sent=0;
  for(const email of subscribers){
    await sendMail(env,send,{to:[email],subject:template.subject,text:template.text},
      'notify-'+email.toLowerCase()+'-'+stamp,20000);
    sent++;
  }
  await env.QUOTE_FILES.put(stateKey,JSON.stringify({
    ids:[...new Set([...prev.ids,...fresh.map(p=>p.id)])],
    at:Date.now()
  }));
  return {ok:true,count:fresh.length,sent,projects:fresh.map(p=>p.id)};
}

export async function handle(request,env,snapshot,send=fetch){
  const url=new URL(request.url);
  if(url.pathname.startsWith('/download/') && ['GET','HEAD'].includes(request.method)){
    return download(request,env.QUOTE_FILES,url.pathname.slice('/download/'.length));
  }
  if(url.pathname==='/notify'){
    if(request.method!=='POST')return reply(405);
    const secret=env.NOTIFY_SECRET;
    if(!secret || request.headers.get('Authorization')!=='Bearer '+secret)return reply(401);
    try{
      let body={};
      try{body=await request.json()}catch{}
      const forced=Array.isArray(body.projects)?body.projects.filter(p=>p&&line(p.id,20)):null;
      const result=await notifyNewProjects(env,send,forced?{projects:forced}:{});
      return Response.json({success:!!result.ok,...result},{status:result.ok?200:503,headers});
    }catch(error){
      return reply(error?.status===429?429:502);
    }
  }
  const large=url.pathname==='/forms/upload';
  if(!large && url.pathname!=='/forms')return reply(404);
  if(request.headers.get('Origin')!==origin)return reply(403);
  if(request.method!=='POST')return reply(405);
  if(request.headers.get('Content-Type')?.split(';')[0]!=='text/plain')return reply(415);
  const length=Number(request.headers.get('Content-Length'));
  if(!length || length>(large?uploadLimit+8193:maxEncoded+8192))return reply(413);
  if(!env.RESEND_API_KEY || (large && !env.QUOTE_FILES))return reply(503);
  const key=request.headers.get('CF-Connecting-IP')||'unknown';
  if(!(await env.SUBMISSIONS.limit({key})).success)return reply(429);
  let data,file;
  try{
    if(large)({data,file}=await readUpload(request));
    else data=await request.json();
  }catch{return reply(400)}
  if(!data || !line(data.id,36) || !/^[a-f0-9-]{36}$/.test(data.id))return reply(400);
  const {attachment,...fields}=data;
  if(!large && length>8192 && new TextEncoder().encode(JSON.stringify(fields)).length>8192)return reply(413);
  const mail=message(fields,snapshot);
  if(!mail)return reply(400);
  if(data.type==='quote' && !large && attachment===undefined)return reply(422);
  try{
    if(large){
      if(file.length>uploadLimit)return reply(413);
      if(data.type!=='quote' || attachment!==undefined || file.length<=directLimit ||
         !validFile(data.extension,file))return reply(422);
      const token=await storeFile(env.QUOTE_FILES,data,file);
      mail.text+='\n\nBaixar arquivo da cotação ('+data.extension.toUpperCase()+
        ', link válido por 7 dias). Não compartilhe este link.\n'+url.origin+'/download/'+token;
    }else if(attachment!==undefined){
      if(data.type!=='quote' || !validAttachment(attachment))return reply(422);
      mail.attachments=[{filename:'Cotacao-'+data.project+'.'+attachment.extension,content:attachment.content}];
    }
    await sendMail(env,send,mail,data.type+'-'+data.id,attachment?30000:15000);
    if(data.type==='subscribe' && env.QUOTE_FILES){
      await saveSubscriber(env.QUOTE_FILES,data.email);
      try{
        await sendMail(env,send,{
          to:[data.email],
          subject:'ImporteLED | 已订阅新项目通知',
          text:['您已订阅 ImporteLED 新询价项目通知。','有新项目时我们会发邮件到此地址。','','打开看板：',board].join('\n')
        },'welcome-'+data.id);
      }catch{}
    }
    return reply(200);
  }catch(error){
    return reply(error?.status===429?429:error?.status?502:503);
  }
}

export async function scheduled(event,env,send=fetch){
  return notifyNewProjects(env,send);
}

export {notifyNewProjects,listSubscribers,project,dimensions};
