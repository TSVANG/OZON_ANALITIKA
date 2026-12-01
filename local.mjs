import http from 'node:http';import fs from 'node:fs/promises';import path from 'node:path';import {fileURLToPath} from 'node:url';import {spawn} from 'node:child_process';import {localApi} from './local-connections.mjs';
const dir=fileURLToPath(new URL('./dist/',import.meta.url));
const server=http.createServer(async(req,res)=>{try{
  const origin='http://127.0.0.1:'+server.address().port;
  if(req.headers.host!==new URL(origin).host){res.writeHead(403).end();return}
  const pathname = new URL(req.url, origin).pathname;
  if(pathname==='/performance'){
    let input='';for await(const b of req){input+=b;if(input.length>10000){res.writeHead(413).end();return}}
    const response=await localApi(new Request(origin+'/performance',{method:req.method,headers:req.headers,body:input}));
    res.writeHead(response.status,Object.fromEntries(response.headers));res.end(Buffer.from(await response.arrayBuffer()));return;
  }
  const name=pathname==='/'?'index.html':pathname.slice(1);
  if(!/^[\w.-]+\.(?:js|css|html)$/.test(name)){res.writeHead(404).end();return}
  const bytes=await fs.readFile(path.join(dir,name));res.setHeader('Content-Type',(name.endsWith('.js')?'application/javascript':name.endsWith('css')?'text/css':'text/html')+'; charset=utf-8');res.end(bytes);
}catch{res.writeHead(502).end('Ошибка обработки запроса.')}});
const url='http://127.0.0.1:18376/';

function openSite(reuse=false) {
  console.log(reuse ? 'Ozon Analitika is already running.' : 'Ozon Analitika is ready.');
  console.log('Open in a browser: '+url);
  if (!process.argv.includes('--open')) return;
  const browser = spawn('cmd.exe',['/d','/c','start','',url],{windowsHide:true,stdio:'ignore'});
  const launchFailed = () => {
    console.error('Could not open the browser automatically. Open '+url+' manually.');
    process.exitCode = 1;
  };
  browser.once('error',launchFailed);
  browser.once('exit',code=>{if(code!==0)launchFailed()});
}

server.once('error',async error=>{
  if (error.code === 'EADDRINUSE') {
    try {
      const response = await fetch(url,{signal:AbortSignal.timeout(2500),redirect:'error'});
      const html = response.ok ? await response.text() : '';
      if (html.includes('id="local-connections"') && html.includes('id="mono-files"')) {
        openSite(true);
        return;
      }
    } catch {}
    console.error('Port 18376 is busy with another program. Close that program and try again.');
  } else console.error('Could not start Ozon Analitika: '+error.message);
  process.exitCode = 1;
});

server.listen(18376,'127.0.0.1',()=>openSite());


