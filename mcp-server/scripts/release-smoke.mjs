import { readFile, mkdtemp, mkdir, rm, symlink, writeFile } from 'node:fs/promises';
import { spawn } from 'node:child_process';
import { createInterface } from 'node:readline';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
const root = fileURLToPath(new URL('../', import.meta.url));
const json = async f => JSON.parse(await readFile(join(root,f),'utf8'));
const [pkg,lock,registry] = await Promise.all(['package.json','package-lock.json','server.json'].map(json));
assert.equal(lock.version,pkg.version);
assert.equal(lock.packages[''].version,pkg.version);
assert.equal(registry.version,pkg.version);
assert(registry.packages.every(p=>p.version===pkg.version));
console.log('PASS manifest versions agree:', pkg.version);
const base=await mkdtemp(join(tmpdir(),'markdown-formatter-smoke-'));
const out=join(base,'exports'), outside=join(base,'outside');
await mkdir(out);await mkdir(outside);await writeFile(join(outside,'sentinel.docx'),'unchanged');
let p;
try{
 p=spawn(process.execPath,[join(root,pkg.bin['markdown-mcp-server'])],{cwd:base,env:{...process.env,MCP_OUTPUT_ROOT:out},stdio:['pipe','pipe','pipe']});
 const pending=new Map();let seq=0;
 createInterface({input:p.stdout}).on('line',line=>{let message;try{message=JSON.parse(line)}catch{return}const fn=pending.get(message.id);if(fn){pending.delete(message.id);fn(message)}});
 const req=(method,params)=>new Promise((resolve,reject)=>{const id=++seq;const timeout=setTimeout(()=>{pending.delete(id);reject(Error(method+' timed out'))},15000);pending.set(id,r=>{clearTimeout(timeout);resolve(r)});p.stdin.write(JSON.stringify({jsonrpc:'2.0',id,method,params})+'\n')});
 const call=async(name,args)=>(await req('tools/call',{name,arguments:args})).result;
 const init=await req('initialize',{protocolVersion:'2025-03-26',capabilities:{},clientInfo:{name:'release-smoke',version:'1'}});
 assert.equal(init.result.serverInfo.version,pkg.version);p.stdin.write(JSON.stringify({jsonrpc:'2.0',method:'notifications/initialized'})+'\n');
 const list=await req('tools/list');assert.equal(list.result.tools.length,34);
 const markdown='# Synthetic summary\n\n**Decision:** test\n\n| Owner | Task |\n| --- | --- |\n| Lee | Review |';
 const good=await call('convert_to_docx',{markdown,output_path:'summary.docx'});assert(good&&!good.isError);
 const doc=await readFile(join(out,'summary.docx'));assert.equal(doc.subarray(0,2).toString(),'PK');
 const invalid=[['absolute',join(outside,'absolute.docx')],['traversal','../outside/traverse.docx'],['hidden','.hidden.docx'],['wrong extension','wrong.txt'],['overwrite','summary.docx']];
 if(process.platform!=='win32'){await symlink(outside,join(out,'link-dir'),'dir');await symlink(join(outside,'sentinel.docx'),join(out,'link.docx'));invalid.push(['symlink parent','link-dir/new.docx'],['symlink file','link.docx'])}
 for(const [label,output_path] of invalid){const r=await call('convert_to_docx',{markdown,output_path});assert(r?.isError,label);console.log('PASS rejects',label)}
 assert((await readFile(join(out,'summary.docx'))).equals(doc));assert.equal(await readFile(join(outside,'sentinel.docx'),'utf8'),'unchanged');
 console.log('PASS actual stdio handshake, 34 tools, DOCX and file boundaries');
}finally{if(p){p.stdin.end();p.kill();await new Promise(r=>p.once('exit',r))}await rm(base,{recursive:true,force:true})}
