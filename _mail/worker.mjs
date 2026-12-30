const origin='https://importeled.club';
const headers={'Access-Control-Allow-Origin':origin,'Cache-Control':'no-store'};
const reply=status=>Response.json({success:status===200},{status,headers});
const labels={indoor:'Interno',outdoor:'Externo',fixed:'Fixo',mobile:'Móvel'};
const line=(v,max)=>typeof v==='string' && v.trim().length>0 && v.length<=max && !/[\x00-\x1F\x7F]/.test(v);

function message(data,snapshot){
  const {email,type}=data;
  if(!line(email,150) || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email))return;
  if(type==='subscribe')return {
    to:['thiago@importeled.club'],subject:'ImporteLED | Cadastro de fornecedor',text:email
  };
  if(type!=='quote')return;
  const {company,pitch,price,days,notes='',project}=data;
  const p=snapshot.projects.find(item=>item.id===project);
  if(!p?.width || !p.height || !line(company,100) || !line(pitch,25) ||
    typeof notes!=='string' || notes.length>500 ||
    typeof price!=='number' || price<0.01 || price>1000000 || Number(price.toFixed(2))!==price ||
    !Number.isInteger(days) || days<1 || days>999)return;
  return {
    to:['thiago@caring.com.br'],subject:'ImporteLED | Cotação | '+p.id,
    text:[
      'Projeto: '+p.id,'Dimensões: '+p.width+' × '+p.height+' m',
      'Área: '+Number((p.width*p.height).toFixed(6))+' m²',
      'Ambiente: '+(labels[p.env]||'—'),'Instalação: '+(labels[p.installation]||'—'),
      'Pitches: '+(p.pitches.map(v=>'P'+v).join(' / ')||'—'),'Data dos dados: '+snapshot.date,
      'Fornecedor: '+company,'E-mail: '+email,'Pitch ofertado: '+pitch,
      'Prazo de produção: '+days+' dias','Preço de fábrica (RMB/m²): '+price.toFixed(2),
      'Observações: '+notes
    ].join('\n')
  };
}

export async function handle(request,env,snapshot,send=fetch){
  if(new URL(request.url).pathname!=='/forms')return reply(404);
  if(request.headers.get('Origin')!==origin)return reply(403);
  if(request.method!=='POST')return reply(405);
  if(request.headers.get('Content-Type')?.split(';')[0]!=='text/plain')return reply(415);
  const length=Number(request.headers.get('Content-Length'));
  if(!length || length>8192)return reply(413);
  if(!env.RESEND_API_KEY)return reply(503);
  let data;
  try{data=await request.json()}catch{return reply(400)}
  if(!data || !line(data.id,36) || !/^[a-f0-9-]{36}$/.test(data.id))return reply(400);
  const mail=message(data,snapshot);
  if(!mail)return reply(400);
  try{
    const key=request.headers.get('CF-Connecting-IP')||'unknown';
    if(!(await env.SUBMISSIONS.limit({key})).success)return reply(429);
    const response=await send('https://api.resend.com/emails',{
      method:'POST',headers:{Authorization:'Bearer '+env.RESEND_API_KEY,
        'Content-Type':'application/json','Idempotency-Key':data.type+'-'+data.id},
      body:JSON.stringify({...mail,from:'ImporteLED <formularios@avisos.importeled.club>',reply_to:data.email}),
      signal:AbortSignal.timeout(15000)
    });
    if(!response.ok)return reply(response.status===429?429:502);
    const result=await response.json();
    return reply(result?.id?200:502);
  }catch{return reply(503)}
}
