import {directLimit,uploadLimit,validFile,readUpload,storeFile,download} from './files.mjs';
const origin='https://importeled.club';
const headers={'Access-Control-Allow-Origin':origin,'Cache-Control':'no-store'};
const reply=status=>Response.json({success:status===200},{status,headers});
const labels={indoor:'Interno',outdoor:'Externo',fixed:'Fixo',mobile:'Móvel'};
const line=(v,max)=>typeof v==='string' && v.trim().length>0 && v.length<=max && !/[\x00-\x1F\x7F]/.test(v);

function message(data,snapshot){
  if(data.type==='subscribe'){
    const email=data.email;
    if(!line(email,150) || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email))return;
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

export async function handle(request,env,snapshot,send=fetch){
  const url=new URL(request.url);
  if(url.pathname.startsWith('/download/') && ['GET','HEAD'].includes(request.method)){
    return download(request,env.QUOTE_FILES,url.pathname.slice('/download/'.length));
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
    const response=await send('https://api.resend.com/emails',{
      method:'POST',headers:{Authorization:'Bearer '+env.RESEND_API_KEY,
        'Content-Type':'application/json','Idempotency-Key':data.type+'-'+data.id},
      body:JSON.stringify({...mail,from:'ImporteLED <formularios@avisos.importeled.club>'}),
      signal:AbortSignal.timeout(attachment?30000:15000)
    });
    if(!response.ok)return reply(response.status===429?429:502);
    const result=await response.json();
    return reply(result?.id?200:502);
  }catch{return reply(503)}
}
