export const directLimit=10*1024*1024;
export const uploadLimit=50*1024*1024;
const chunkSize=20*1024*1024;
const week=7*86400;
const decoder=new TextDecoder();

// A short JSON line followed by raw bytes keeps large files out of JSON and Base64.
export async function readUpload(request){
  const bytes=new Uint8Array(await request.arrayBuffer());
  const split=bytes.subarray(0,8193).indexOf(10);
  if(split<1)throw Error('Missing metadata');
  return {data:JSON.parse(decoder.decode(bytes.subarray(0,split))),file:bytes.subarray(split+1)};
}

function isXlsx(bytes,view){
  const u16=i=>view.getUint16(i,true);
  const u32=i=>view.getUint32(i,true);
  if(bytes.length<22 || u32(0)!==0x04034b50)return false;
  let end=bytes.length-22;
  const start=Math.max(0,end-65535);
  while(end>=start && u32(end)!==0x06054b50)end--;
  if(end<start || end+22+u16(end+20)!==bytes.length)return false;
  let offset=u32(end+16);
  if(offset+u32(end+12)!==end)return false;
  const required=new Set(['[Content_Types].xml','xl/workbook.xml']);
  for(let i=0;i<u16(end+10);i++){
    if(offset+46>end || u32(offset)!==0x02014b50)return false;
    const length=u16(offset+28);
    const name=decoder.decode(bytes.subarray(offset+46,offset+46+length));
    const local=u32(offset+42);
    if(/vbaProject\.bin$/i.test(name) || local+30>offset || u32(local)!==0x04034b50 ||
       u16(local+26)!==length || decoder.decode(bytes.subarray(local+30,local+30+length))!==name)return false;
    required.delete(name);
    offset+=46+length+u16(offset+30)+u16(offset+32);
  }
  return offset===end && required.size===0;
}

// Legacy Excel workbooks use an OLE compound file with a directory of streams.
function isXls(bytes,view){
  if(bytes.length<1024 || view.getUint32(0)!==0xd0cf11e0 || view.getUint32(4)!==0xa1b11ae1 ||
     view.getUint16(28,true)!==0xfffe)return false;
  const shift=view.getUint16(30,true);
  if(shift!==9 && shift!==12)return false;
  const sector=2**shift;
  const directory=(view.getUint32(48,true)+1)*sector;
  if(directory+sector>bytes.length || bytes[directory+66]!==5)return false;
  const utf16=new TextDecoder('utf-16le');
  for(let pos=directory+128;pos<directory+sector;pos+=128){
    const size=view.getUint16(pos+64,true);
    if(bytes[pos+66]===2 && size>=2 && size<=64 &&
       /^(Workbook|Book)$/i.test(utf16.decode(bytes.subarray(pos,pos+size-2))))return true;
  }
  return false;
}

export function validFile(extension,bytes){
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.length);
  if(extension==='pdf')return decoder.decode(bytes.subarray(0,5))==='%PDF-' &&
    decoder.decode(bytes.subarray(-1024)).includes('%%EOF');
  if(extension==='xls')return isXls(bytes,view);
  return extension==='xlsx' && isXlsx(bytes,view);
}

// Use a random download token independent of the public quote ID and the browser's retry key.
export async function storeFile(storage,data,bytes){
  const retryKey='attempt:'+data.id;
  const existing=await storage.get(retryKey,'json');
  if(existing){
    if(existing.project!==data.project || existing.size!==bytes.length || existing.extension!==data.extension)
      throw Error('Inconsistent retry');
    return existing.token;
  }
  const token=crypto.randomUUID();
  const expiration=Math.floor(Date.now()/1000)+week;
  const info={size:bytes.length,extension:data.extension,project:data.project,expiration};
  for(let i=0;i<bytes.length;i+=chunkSize){
    await storage.put(token+':'+i,bytes.subarray(i,i+chunkSize),{expirationTtl:week});
  }
  await storage.put(token,JSON.stringify(info),{expirationTtl:week});
  await storage.put(retryKey,JSON.stringify({...info,token}),{expirationTtl:86400});
  return token;
}

export async function download(request,storage,token){
  const headers={'Cache-Control':'private, no-store','X-Content-Type-Options':'nosniff',
    'Referrer-Policy':'no-referrer','X-Robots-Tag':'noindex, nofollow'};
  const missing=()=>new Response('Arquivo indisponível ou expirado.',{status:404,headers});
  if(!storage || !/^[a-f0-9-]{36}$/.test(token))return missing();
  const info=await storage.get(token,'json');
  if(!info || info.expiration*1000<=Date.now())return missing();
  headers['Content-Type']='application/octet-stream';
  headers['Content-Disposition']='attachment; filename="Cotacao-'+info.project+'.'+info.extension+'"';
  if(request.method==='HEAD')return new Response(null,{headers});
  const parts=[];
  for(let i=0;i<info.size;i+=chunkSize){
    const stream=await storage.get(token+':'+i,'stream');
    if(!stream)return missing();
    parts.push(stream);
  }
  const readers=parts.map(part=>part.getReader());
  return new Response(new ReadableStream({
    async pull(controller){
      while(readers.length){
        const {done,value}=await readers[0].read();
        if(!done){controller.enqueue(value);return}
        readers.shift();
      }
      controller.close();
    },
    cancel(){return Promise.all(readers.map(reader=>reader.cancel()))}
  }),{headers});
}
