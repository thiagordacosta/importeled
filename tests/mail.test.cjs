const test=require('node:test');
const assert=require('node:assert/strict');
const id='7706e9be-41a2-4022-9732-d6206650fb4a';
const email='supplier@example.com';
const signup={type:'subscribe',id,email};
const quote={type:'quote',id,project:'LED-0075'};
const pdf={extension:'pdf',content:Buffer.from('%PDF-1.4\n%%EOF').toString('base64')};
const snapshot={date:'2026-12-29',projects:[{id:quote.project,pitches:['1.95'],width:3,height:2}]};
async function submit(payload,options={}){
  const {handle}=await import('../_mail/worker.mjs');
  const body=JSON.stringify(payload);
  const request=new Request('https://example.org/forms',{method:'POST',body,
    headers:{Origin:options.origin||'https://importeled.club','Content-Length':String(Buffer.byteLength(body))}});
  const calls=[];
  const env={RESEND_API_KEY:'fake',SUBMISSIONS:{limit:async()=>({success:!options.limited})}};
  const response=await handle(request,env,snapshot,async(url,init)=>{
    calls.push({url,headers:init.headers,mail:JSON.parse(init.body)});
    return Response.json(options.result||{id:'accepted'},{status:options.status||200});
  });
  assert.equal(response.headers.get('Access-Control-Allow-Origin'),'https://importeled.club');
  assert.deepEqual(await response.json(),{success:response.ok});
  return {calls,status:response.status};
}
test('cadastro envia só o endereço ao destino fixo e repete a chave em nova tentativa',async()=>{
  const {calls,status}=await submit({...signup,to:'other@example.com'});
  assert.equal(status,200);
  assert.equal(calls[0].url,'https://api.resend.com/emails');
  assert.deepEqual(calls[0].mail.to,['thiago@importeled.club']);
  assert.equal(calls[0].mail.text,email);
  assert.equal(calls[0].headers['Idempotency-Key'],'subscribe-'+id);
  assert.deepEqual((await submit(signup)).calls,calls);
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
  assert.deepEqual(await submit(quote),{status:422,calls:[]});
  assert.deepEqual(await submit({...quote,project:'outro',attachment:pdf}),{status:400,calls:[]});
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
  assert.equal((await submit(signup)).calls[0].mail.reply_to,email);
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
    assert.deepEqual(await submit({...quote,attachment}),{status:422,calls:[]});
  }
  const attachment={extension:'pdf',content:Buffer.alloc(10*1024*1024+10000).toString('base64')};
  assert.deepEqual(await submit({...quote,attachment}),{status:413,calls:[]});
});
test('anexo direto aceita 10 MB exatos e recusa um byte extra mesmo com o mesmo tamanho em Base64',async()=>{
  const limit=10*1024*1024;
  for(const size of [limit,limit+1]){
    const file=Buffer.alloc(size,32);
    file.write('%PDF-1.4\n');
    file.write('%%EOF',size-5);
    const attachment={extension:'pdf',content:file.toString('base64')};
    const {status,calls}=await submit({...quote,attachment});
    if(size===limit){
      assert.equal(status,200);
      assert.equal(calls[0].mail.attachments[0].content,attachment.content);
    }else{
      assert.equal(status,422);
      assert.equal(calls.length,0);
    }
  }
});
test('arquivo de 50 MB gera um link temporário e preserva os bytes na ordem correta',async()=>{
  const {handle}=await import('../_mail/worker.mjs');
  const cache=new Map();
  const storage={
    async put(key,value,options){
      assert.ok(options.expiration || options.expirationTtl);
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
