const vm=require('node:vm'),fs=require('node:fs'),assert=require('node:assert/strict');let passed=0;
const source=fs.readFileSync(require('path').resolve(__dirname,'../../src/outlook-addin/commands.js'),'utf8');
const user='11111111-1111-4111-8111-111111111111',caseId='22222222-2222-4222-8222-222222222222',mail='sender@example.test';
async function run(name,opt={},expect=true){
 const owner=user+'|'+mail+'|epoch',state={version:33,owner,nonce:'QA38-nonce',item_id:'QA38-draft',status:'open',appliedCase:caseId};
 const props=new Map([['canary33_state',JSON.stringify(state)],['canary33_binding',JSON.stringify({...state,caseId})],['canary_case_id',caseId],['canary_demo_archive_id','QA38-nonce']]);
 if(opt.unlinked)props.clear();if(opt.none){props.set('canary_case_id','');props.set('canary34_suppress','1');state.appliedCase='';props.set('canary33_state',JSON.stringify(state))}
 const requests=[],updates=[],shared={};let finish;
 const item={itemId:'QA38-draft',getItemIdAsync:cb=>cb({status:'ok',value:opt.wrongDraft?'QA38-other':'QA38-draft'}),loadCustomPropertiesAsync:cb=>cb({status:'ok',value:{get:k=>props.get(k),set:(k,v)=>props.set(k,v),saveAsync:cb=>cb({status:'ok'})}}),subject:{getAsync:cb=>cb({status:'ok',value:'QA38 final Café'}),setAsync:(s,cb)=>cb({status:'ok'})},internetHeaders:{setAsync:(h,cb)=>{updates.push(h);cb({status:'ok'})}},sessionData:opt.noSession?undefined:{getAsync:(k,cb)=>cb({status:'ok',value:JSON.stringify(state)})}};
 const ctx={Promise,Date,JSON,Math,Error,String,Object,encodeURIComponent,unescape,setTimeout,clearTimeout,Office:{AsyncResultStatus:{Succeeded:'ok'},actions:{associate:(n,f)=>{finish=f}},context:{roamingSettings:{get:k=>k==='canary_jwt'?(opt.roaming||'expired'):'epoch'},mailbox:{userProfile:{emailAddress:opt.wrongMailbox?'other@example.test':mail},item}}},localStorage:opt.noLocal?undefined:{getItem:k=>k==='canary_outlook_addin_jwt'?(opt.local||'valid'):'epoch'},OfficeRuntime:opt.noRuntime?undefined:{storage:{getItem:async k=>k==='canary_outlook_addin_jwt'?(opt.runtime||'valid'):'epoch'}}};
 ctx.XMLHttpRequest=function(){this.headers={};this.open=(m,url)=>this.url=url;this.setRequestHeader=(k,v)=>this.headers[k]=v;this.send=data=>{
 const token=(this.headers.Authorization||'').slice(7);requests.push({url:this.url,token,body:data&&JSON.parse(data)});this.status=200;let r={};
 if(this.url.endsWith('/event-session')){if(token==='expired'||token==='invalid'||token==='revoked'){this.status=401;r={detail:{code:token}}}else if(token==='policy'){this.status=403;r={detail:{message:'policy denied'}}}else r={user_id:token==='other'? 'other-user':user}}
 else if(this.url.endsWith('/event-draft')){if(opt.serverChanged){this.status=409;r={detail:'Draft changed'}}else r={status:'complete',revision:2,nonce:state.nonce,case_id:opt.none?'':caseId}}
 else if(this.url.endsWith('/archive-correlation'))r={correlation:'non-authorizing-correlation'};
 this.responseText=JSON.stringify(r);queueMicrotask(()=>this.onload())}}
 vm.createContext(ctx);vm.runInContext(source,ctx);let archives=0;
 ctx.CanaryDemoArchive.capture=async()=>({mailbox:mail,operation_id:'QA38-nonce',snapshot:{subject:'QA38 final Café',text:'Café\n\nSecond',to:[{emailAddress:mail}]}});
 ctx.CanaryDemoArchive.complete=async(token,root,c,p)=>{archives++;assert.equal(token,'valid');assert.equal(c,caseId);assert.equal(p.snapshot.subject,'QA38 final Café');return {status:'complete'}};
 let result;await finish({completed:r=>{result=r}});assert.equal(result.allowEvent,expect,JSON.stringify(result));
 if(expect&&!opt.unlinked&&!opt.none)assert.equal(archives,1);else assert.equal(archives,0);
 assert(!JSON.stringify([...props]).includes('Bearer'));assert(!JSON.stringify([...props]).includes('valid'));
 if(opt.unlinked)assert.equal(requests.length,0);if(opt.noLocal&&!opt.noRuntime&&!opt.unlinked)assert(requests.some(r=>r.token==='valid'));
 console.log('PASS Mocked event runtime:',name);passed++;
}
(async()=>{
 await run('current browser credential wins over stale roaming');
 await run('pane closed / no pane memory / runtime storage only',{noLocal:true});
 await run('browser storage only, no OfficeRuntime',{noRuntime:true});
 await run('expired browser and runtime fall back to valid roaming',{local:'expired',runtime:'invalid',roaming:'valid'});
 for(const reason of ['expired','invalid','revoked'])await run(reason+' credentials block with recovery',{local:reason,runtime:reason,roaming:reason},false);
 await run('policy failure cannot fall back to another credential',{local:'policy'},false);
 await run('different authenticated user cannot revive draft',{local:'other'},false);
 await run('wrong mailbox blocks',{wrongMailbox:true},false);
 await run('wrong saved draft blocks',{wrongDraft:true},false);
 await run('changed server matter/revision blocks',{serverChanged:true},false);
 await run('saved draft restored without SessionData',{noSession:true});
 await run('explicit None remains unlinked',{none:true});
 await run('unlinked send needs no auth or storage',{unlinked:true,noLocal:true,noRuntime:true});
 await run('legitimate retry after auth failure succeeds');
 console.log('TOTAL PASSED',passed)
})().catch(e=>{console.error(e);process.exitCode=1})
