import {test} from 'node:test'
import assert from 'node:assert/strict'
import fs from 'node:fs'
import vm from 'node:vm'
for (const file of ['commands.js','commands-launch.js']) {
 test(file+' never infers a send target from message or conversation identifiers', async()=>{
  let handler, completed, requests=0
  const item={itemId:'unlinked-message',internetMessageId:'lookup-would-match@example.test',conversationId:'existing-matter-thread',subject:{getAsync:cb=>cb({status:'ok',value:'Ordinary reply'})},loadCustomPropertiesAsync:cb=>cb({status:'ok',value:{get:()=>undefined}})}
  const context=vm.createContext({setTimeout,clearTimeout,Promise,Date,JSON,Math,Error,Office:{AsyncResultStatus:{Succeeded:'ok'},context:{mailbox:{item}},actions:{associate:(_,f)=>handler=f}},XMLHttpRequest:function(){requests++;throw Error('Unlinked sends must not perform lookups')}})
  vm.runInContext(fs.readFileSync(new URL('../src/outlook-addin/'+file,import.meta.url),'utf8'),context)
  await handler({completed:r=>completed=r});assert.equal(completed.allowEvent,true);assert.equal(requests,0)
 })
}
