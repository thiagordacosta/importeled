const test=require('node:test');
const assert=require('node:assert/strict');
const id='7706e9be-41a2-4022-9732-d6206650fb4a';
const email='supplier@example.com';
const signup={type:'subscribe',id,email};
const quote={type:'quote',id,email,company:'供应商',price:4500.1,days:14,pitch:'P1.95',project:'LED-0075'};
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
test('cotação usa dimensões públicas e RMB/m², sem total',async()=>{
  const {calls,status}=await submit({...quote,width:100,subject:'outro'});
  assert.equal(status,200);
  const {mail}=calls[0];
  assert.deepEqual(mail.to,['thiago@caring.com.br']);
  assert.equal(mail.reply_to,email);
  assert.match(mail.text,/3 × 2 m/);
  assert.ok(mail.text.includes('RMB/m²): 4500.10'));
  assert.doesNotMatch(mail.text,/total|USD/i);
});
test('rejeita origem externa, limite excedido e dados inválidos antes de chamar Resend',async()=>{
  assert.equal((await submit(quote,{origin:'https://example.org'})).status,403);
  assert.equal((await submit(quote,{limited:true})).status,429);
  for(const patch of [{email:'a@b.com\nBCC: x'},{price:1.001},{days:0},{project:'outro'},{notes:'a'.repeat(501)}]){
    assert.deepEqual(await submit({...quote,...patch}),{status:400,calls:[]});
  }
});
test('só confirma com ID de aceitação do Resend',async()=>{
  for(const options of [{result:{}},{status:500},{status:429}]){
    assert.equal((await submit(signup,options)).status,options.status===429?429:502);
  }
});
