import {test} from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import vm from 'node:vm'
const source=fs.readFileSync(new URL('../src/outlook-addin/taskpane.js',import.meta.url),'utf8')
const body=source.slice(source.indexOf('  async function fileMessageToCase('),source.indexOf('  async function refreshAuthAndCases('))
for (const status of ['pending','rejected']) test(status+' archives never get a filed category or completion receipt',async()=>{
 let categories=0,uploads=0;const shown=[],item={itemId:'synthetic-item'}
 const context=vm.createContext({Promise,Date,JSON,Math,Error,setTimeout,clearTimeout,verifyRead:()=>item,identity:()=>item.itemId,validRead:()=>true,selectedCaseId:'case',show:(...args)=>shown.push(args),$:()=>null,sanitizeFilename:x=>x,mailItemSubject:async()=> 'subject',apiRoot:()=>'',Office:{context:{mailbox:{item}}},applyCanaryOutlookCategoryWithRetries:()=>categories++,XMLHttpRequest:function(){this.open=()=>{};this.setRequestHeader=()=>{};this.send=()=>{uploads++;this.status=200;this.responseText=JSON.stringify({status,detail:'Security checks remain pending.'});this.onload()}}})
 vm.runInContext(source.slice(0,source.indexOf('/* global Office */')),context)
 // Use the real archive completion gate, with an expired deadline to avoid a polling delay.
 const complete=context.CanaryDemoArchive.complete
 context.CanaryDemoArchive.capture=async()=>({snapshot:{subject:'synthetic'}})
 context.CanaryDemoArchive.complete=(token,root,caseId,payload,copyId)=>complete(token,root,caseId,payload,copyId,0)
 vm.runInContext(body+'\nglobalThis.file=fileMessageToCase',context)
 await assert.rejects(()=>context.file('synthetic','case'),/Security checks remain pending/)
 assert.equal(uploads,1);assert.equal(categories,0);assert(!shown.some(x=>x[0]==='ok'&&x[1]))
})
