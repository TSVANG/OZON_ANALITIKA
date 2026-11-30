import http from 'node:http';import fs from 'node:fs/promises';import path from 'node:path';import {fileURLToPath} from 'node:url';import {spawn} from 'node:child_process';import {api} from './service.mjs';
const dir=fileURLToPath(new URL('./dist/',import.meta.url));
const server=http.createServer(async(req,res)=>{try{
  const origin='http://127.0.0.1:'+server.address().port;
  if(req.headers.host!==new URL(origin).host){res.writeHead(403).end();return}
  const pathname = new URL(req.url, origin).pathname;
  if(pathname==='/performance'){
    let input='';for await(const b of req){input+=b;if(input.length>10000){res.writeHead(413).end();return}}
    const response=await api(new Request(origin+'/performance',{method:req.method,headers:req.headers,body:input}),process.env);
    res.writeHead(response.status,Object.fromEntries(response.headers));res.end(Buffer.from(await response.arrayBuffer()));return;
  }
  const name=pathname==='/'?'index.html':pathname.slice(1);
  if(!/^[\w.-]+\.(?:js|css|html)$/.test(name)){res.writeHead(404).end();return}
  const bytes=await fs.readFile(path.join(dir,name));res.setHeader('Content-Type',(name.endsWith('.js')?'application/javascript':name.endsWith('css')?'text/css':'text/html')+'; charset=utf-8');res.end(bytes);
}catch{res.writeHead(502).end('Ошибка обработки запроса.')}});
server.listen(18376,'127.0.0.1',()=>{const url='http://127.0.0.1:18376';console.log(url);if(process.argv.includes('--open'))spawn('rundll32.exe',['url.dll,FileProtocolHandler',url],{windowsHide:true})});


