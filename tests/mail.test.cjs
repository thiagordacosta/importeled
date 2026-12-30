const test=require('node:test');
const assert=require('node:assert/strict');
const id='7706e9be-41a2-4022-9732-d6206650fb4a';
const email='supplier@example.com';
const signup={type:'subscribe',id,email};
const quote={type:'quote',id,project:'LED-0075'};
const pdf={extension:'pdf',content:Buffer.from('%PDF-1.4\n%%EOF').toString('base64')};
const snapshot={date:'2026-12-29',projects:[{id:quote.project,env:'indoor',installation:'fixed',pitches:['1.95'],width:3,height:2}]};

function memoryStore(seed={}){
  const cache=new Map(Object.entries(seed));
  return {
    cache,
    async put(key,value,options={}){
      cache.set(key,value);
      return options;
    },
    async get(key,type){
      if(!cache.has(key))return null;
      const value=cache.get(key);
      if(type==='json')return JSON.parse(value);
      if(type==='stream'){
        return new ReadableStream({start(c){c.enqueue(Buffer.from(value));c.close()}});
      }
      return value;
    },
    async list({prefix='',cursor,limit=1000}={}){
      const keys=[...cache.keys()].filter(name=>name.startsWith(prefix)).sort()
        .slice(cursor?Number(cursor):0).slice(0,limit).map(name=>({name}));
      return {keys,list_complete:true};
    },
    async delete(key){cache.delete(key)}
  };
}

async function submit(payload,options={}){
  const {handle}=await import('../_mail/worker.mjs');
  const body=typeof payload==='string'?payload:JSON.stringify(payload);
  const request=new Request(options.url||'https://example.org/forms',{method:options.method||'POST',body:options.rawBody||body,
    headers:{
      Origin:options.origin||'https://importeled.club',
      'Content-Type':options.contentType||'text/plain',
      'Content-Length':String(Buffer.byteLength(options.rawBody||body)),
      ...(options.auth?{Authorization:options.auth}:{}),
      ...(options.ip?{'CF-Connecting-IP':options.ip}:{})
    }});
  const calls=[];
  const files=options.files||memoryStore();
  const env={
    RESEND_API_KEY:options.noResend?undefined:'fake',
    NOTIFY_SECRET:options.notifySecret||'test-secret',
    SUBMISSIONS:{limit:async()=>({success:!options.limited})},
    QUOTE_FILES:options.noFiles?undefined:files
  };
  const response=await handle(request,env,snapshot,async(url,init)=>{
    if(String(url).includes('docs.google.com')){
      return options.sheet||Response.json({});
    }
    calls.push({url,headers:init.headers,mail:JSON.parse(init.body)});
    return Response.json(options.result||{id:'accepted'},{status:options.status||200});
  });
  assert.equal(response.headers.get('Access-Control-Allow-Origin'),'https://importeled.club');
  const json=await response.json();
  if(options.raw)return {calls,status:response.status,json,files};
  assert.equal(json.success,response.ok);
  return {calls,status:response.status,json,files};
}

test('cadastro envia só o endereço ao destino fixo e repete a chave em nova tentativa',async()=>{
  const {calls,status}=await submit({...signup,to:'other@example.com'},{noFiles:true});
  assert.equal(status,200);
  assert.equal(calls[0].url,'https://api.resend.com/emails');
  assert.deepEqual(calls[0].mail.to,['thiago@importeled.club']);
  assert.equal(calls[0].mail.text,email);
  assert.equal(calls[0].headers['Idempotency-Key'],'subscribe-'+id);
  assert.equal((await submit(signup,{noFiles:true})).calls.length,1);
});

test('cadastro grava assinante e confirma o fornecedor',async()=>{
  const files=memoryStore();
  const {calls,status}=await submit(signup,{files});
  assert.equal(status,200);
  assert.equal(calls.length,2);
  assert.deepEqual(calls[0].mail.to,['thiago@importeled.club']);
  assert.deepEqual(calls[1].mail.to,[email]);
  assert.match(calls[1].mail.subject,/订阅/);
  assert.match(calls[1].mail.text,/importeled\.club\/LED\/comp\.html/);
  assert.equal(JSON.parse(files.cache.get('sub:'+email)).email,email);
});

test('cotação exige apenas identificação do projeto e arquivo',async()=>{
  const {calls,status}=await submit({...quote,attachment:pdf});
  assert.equal(status,200);
  const {mail}=calls[0];
  assert.deepEqual(mail.to,['thiago@caring.com.br']);
  assert.equal(mail.reply_to,undefined);
  assert.match(mail.text,/LED-0075/);
  assert.match(mail.text,/3 × 2 m/);
  assert.doesNotMatch(mail.text,/undefined|Fornecedor:|Preço de fábrica|E-mail:|NaN/);
  assert.deepEqual(mail.attachments,[{filename:'Cotacao-LED-0075.pdf',content:pdf.content}]);
});

test('impede cotação sem arquivo ou com projeto inexistente',async()=>{
  assert.equal((await submit(quote)).status,422);
  assert.equal((await submit({...quote,project:'outro',attachment:pdf})).status,400);
});

test('ignora dados de contato e parâmetros de envio fornecidos na cotação',async()=>{
  const {calls}=await submit({...quote,email,company:'EXEMPLO',to:email,attachment:{...pdf,path:'https://example.org'}});
  const {mail}=calls[0];
  assert.equal(mail.reply_to,undefined);
  assert.doesNotMatch(JSON.stringify(mail),/example|EXEMPLO/);
});

test('cadastro continua exigindo e-mail válido e não aceita anexo',async()=>{
  assert.equal((await submit({...signup,email:'a@b.com\nBCC: x'})).status,400);
  assert.equal((await submit({...signup,attachment:pdf})).status,422);
  assert.equal((await submit(signup,{noFiles:true})).calls[0].mail.reply_to,email);
});

test('rejeita origem externa e limite excedido antes de chamar Resend',async()=>{
  assert.equal((await submit(quote,{origin:'https://example.org'})).status,403);
  assert.equal((await submit(quote,{limited:true})).status,429);
});

test('só confirma com ID de aceitação do Resend',async()=>{
  for(const options of [{result:{}},{status:500},{status:429}]){
    assert.equal((await submit({...quote,attachment:pdf},options)).status,options.status===429?429:502);
  }
});

test('recusa arquivo disfarçado de planilha, tipo não aceito e anexo direto acima de 10 MB',async()=>{
  for(const extension of ['pdf','xlsx','jpg','xls','xlsm']){
    const attachment={extension,content:Buffer.from('PK\x03\x04arquivo inválido').toString('base64')};
    assert.equal((await submit({...quote,attachment})).status,422);
  }
  const huge=Buffer.alloc(10*1024*1024+1,32);
  huge.write('%PDF-1.4\n');
  huge.write('%%EOF',huge.length-5);
  assert.equal((await submit({...quote,attachment:{extension:'pdf',content:huge.toString('base64')}})).status,422);
});

test('upload grande grava no KV e devolve link temporário no e-mail',async()=>{
  const {handle}=await import('../_mail/worker.mjs');
  const cache=new Map();
  const storage={
    async put(key,value,options={}){
      // File chunks/meta live 7 days; retry idempotency key is shorter (1 day).
      assert.equal(options.expirationTtl,String(key).startsWith('attempt:')?86400:7*86400);
      cache.set(key,value);
    },
    async get(key,type){
      if(!cache.has(key))return null;
      const value=cache.get(key);
      if(type==='json')return JSON.parse(value);
      assert.equal(type,'stream');
      return new ReadableStream({start(c){c.enqueue(value);c.close()}});
    }
  };
  const env={QUOTE_FILES:storage,RESEND_API_KEY:'test',SUBMISSIONS:{limit:async()=>({success:true})}};
  const metadata=JSON.stringify({...quote,extension:'pdf'})+'\n';
  const bytes=Buffer.alloc(50*1024*1024,32);
  bytes.write('%PDF-1.4\n');
  bytes.write('middle',24*1024*1024);
  bytes.write('%%EOF',bytes.length-5);
  const body=new Blob([metadata,bytes],{type:'text/plain'});
  const req=new Request('https://example.org/forms/upload',{method:'POST',body,
    headers:{Origin:'https://importeled.club','Content-Length':String(body.size)}});
  let mail;
  const result=await handle(req,env,snapshot,async(_,options)=>{
    mail=JSON.parse(options.body);
    return Response.json({id:'accepted'});
  });
  assert.equal(result.status,200);
  assert.equal(mail.attachments,undefined);
  const link=mail.text.split('\n').at(-1);
  assert.match(link,/^https:\/\/example\.org\/download\/[a-f0-9-]{36}$/);
  assert.ok(!link.includes(id));
  const response=await handle(new Request(link),env,snapshot);
  assert.equal(response.status,200);
  let offset=0;
  for await(const part of response.body){
    assert.ok(bytes.subarray(offset,offset+part.byteLength).equals(part));
    offset+=part.byteLength;
  }
  assert.equal(offset,bytes.length);
  const key=link.split('/').at(-1);
  const info=JSON.parse(cache.get(key));
  assert.ok(Math.abs(info.expiration-Date.now()/1000-7*86400)<10);
  cache.set(key,JSON.stringify({...info,expiration:1}));
  assert.equal((await handle(new Request(link),env,snapshot)).status,404);
});

test('notify exige secret e na primeira vez só registra o estado',async()=>{
  const files=memoryStore();
  const project={id:'LED-0075',env:'indoor',installation:'fixed',pitches:['1.95'],width:3,height:2};
  const denied=await submit({},{url:'https://example.org/notify',auth:'Bearer wrong',files,raw:true});
  assert.equal(denied.status,401);
  const first=await submit({projects:[project]},{
    url:'https://example.org/notify',auth:'Bearer test-secret',files,raw:true
  });
  assert.equal(first.status,200);
  assert.equal(first.json.seeded,true);
  assert.equal(first.calls.length,0);
  assert.deepEqual(JSON.parse(files.cache.get('notify-state')).ids,['LED-0075']);
});

test('notify avisa assinantes só com dados técnicos de leads novos',async()=>{
  const files=memoryStore({
    'notify-state':JSON.stringify({ids:['LED-0075']}),
    ['sub:'+email]:JSON.stringify({email})
  });
  const fresh={id:'LED-0076',env:'outdoor',installation:'mobile',pitches:['2.5'],width:4,height:3};
  const {status,calls,json}=await submit({projects:[
    {id:'LED-0075',env:'indoor',installation:'fixed',pitches:['1.95'],width:3,height:2},
    fresh
  ]},{url:'https://example.org/notify',auth:'Bearer test-secret',files,raw:true});
  assert.equal(status,200);
  assert.equal(json.count,1);
  assert.equal(json.sent,1);
  assert.equal(calls.length,1);
  assert.deepEqual(calls[0].mail.to,[email]);
  assert.match(calls[0].mail.subject,/LED-0076/);
  assert.match(calls[0].mail.text,/LED-0076/);
  assert.match(calls[0].mail.text,/4 × 3/);
  assert.match(calls[0].mail.text,/室外|outdoor/i);
  assert.doesNotMatch(calls[0].mail.text,/@|telefone|whatsapp|cliente/i);
  assert.match(calls[0].mail.text,/comp\.html/);
  assert.ok(JSON.parse(files.cache.get('notify-state')).ids.includes('LED-0076'));
});

test('scheduled lê a planilha e notifica leads novos',async()=>{
  const {scheduled}=await import('../_mail/worker.mjs');
  const files=memoryStore({
    'notify-state':JSON.stringify({ids:['LED-0002']}),
    ['sub:'+email]:JSON.stringify({email})
  });
  const env={RESEND_API_KEY:'fake',QUOTE_FILES:files};
  const calls=[];
  const result=await scheduled({},env,async(url,init)=>{
    if(String(url).includes('docs.google.com')){
      return new Response('/*O_o*/\ngoogle.visualization.Query.setResponse('+JSON.stringify({
        table:{rows:[
          {c:[{v:'Indoor'},{v:'P1.2'},{v:''},{v:'Sim'},{v:'2x2'}]},
          {c:[{v:'Outdoor'},{v:''},{v:'P2.5'},{v:'Não'},{v:'4x3'}]}
        ]}
      })+')');
    }
    calls.push(JSON.parse(init.body));
    return Response.json({id:'accepted'});
  });
  assert.equal(result.ok,true);
  assert.equal(result.count,1);
  assert.equal(result.sent,1);
  assert.deepEqual(calls[0].to,[email]);
  assert.match(calls[0].text,/LED-0003/);
  assert.match(calls[0].text,/4 × 3/);
  assert.doesNotMatch(calls[0].text,/@example|telefone/i);
});
