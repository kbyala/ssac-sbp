import http from 'node:http';
import fs from 'node:fs';
import {createBackend} from './tests/gas-harness.mjs';
const backend=createBackend();
const methods=new Set(['login','logout','registerMember','listMembers','reviewMember','deleteMember','getMemberPhoto','getCapabilities']);
const html=fs.readFileSync(new URL('./template.html',import.meta.url),'utf8').replace('</head>','<script>window.SSAC_DEMO=true;</script></head>');
http.createServer(async(req,res)=>{
 res.setHeader('Cache-Control','no-store');res.setHeader('X-Content-Type-Options','nosniff');
 if(req.method==='GET'&&['/docs/','/docs/config.js'].includes(req.url)){res.setHeader('Content-Type',req.url.endsWith('.js')?'application/javascript':'text/html; charset=utf-8');return res.end(fs.readFileSync(new URL(req.url.endsWith('.js')?'./docs/config.js':'./docs/index.html',import.meta.url)))}
 if(req.method==='GET'&&req.url==='/'){res.setHeader('Content-Type','text/html; charset=utf-8');return res.end(html)}
 if(req.method==='POST'&&req.url.startsWith('/api/')){
  res.setHeader('Content-Type','application/json; charset=utf-8');
  try{const method=req.url.slice(5);if(!methods.has(method))throw new Error('ไม่พบคำสั่ง');let body='';for await(const chunk of req){body+=chunk;if(body.length>380000)throw new Error('ข้อมูลยาวเกินกำหนด')};const args=JSON.parse(body);if(!Array.isArray(args))throw new Error('ข้อมูลไม่ถูกต้อง');res.end(JSON.stringify(backend.call(method,args)))}catch(e){res.statusCode=400;res.end(JSON.stringify({error:e.message}))}return;
 }res.statusCode=404;res.end('Not found');
}).listen(3000,'0.0.0.0',()=>console.log('SSAC demo on port 3000; in-memory data only'));
