import fs from 'node:fs';import path from 'node:path';
const root=new URL('./',import.meta.url);const dir=new URL('./dist/',root),assets={};
for(const e of fs.readdirSync(dir,{withFileTypes:true}))if(e.isFile())assets[e.name]=fs.readFileSync(new URL(e.name,dir),'utf8');
const code=fs.readFileSync(new URL('service.mjs',root),'utf8')+'\nconst assets='+JSON.stringify(assets)+';\n'+`export default {async fetch(req,env){const p=new URL(req.url).pathname;if(p==='/performance'){try{return await api(req,env)}catch{return Response.json({error:'Соединение с Ozon прервано.'},{status:502})}}const name=p==='/'?'index.html':p.slice(1);if(!Object.hasOwn(assets,name))return new Response('Not found',{status:404});return new Response(assets[name],{headers:{'Content-Type':(name.endsWith('.js')?'application/javascript':name.endsWith('.css')?'text/css':'text/html')+';charset=utf-8','X-Content-Type-Options':'nosniff','Cache-Control':'no-cache'}})}}`;
fs.mkdirSync(new URL('server/',dir),{recursive:true});fs.writeFileSync(new URL('server/index.js',dir),code);

