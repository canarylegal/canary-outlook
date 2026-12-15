/* Item-specific compose state. Never restore choices from mailbox/global storage. */
var CanaryDraftState = (function () {
  'use strict'
  var KEY='canary33_state', BIND='canary33_binding', TTL=7*86400000
  function call(o,m,args){return new Promise(function(resolve,reject){
    if(!o || typeof o[m]!=='function')return reject(new Error('Outlook cannot safely retain this draft state.'))
    var timer=setTimeout(function(){reject(new Error('Outlook draft state timed out. Reopen Canary.'))},10000)
    try{o[m].apply(o,(args||[]).concat(function(r){clearTimeout(timer);r&&r.status===Office.AsyncResultStatus.Succeeded?resolve(r.value):reject(new Error(r&&r.error&&r.error.message||'Outlook draft state unavailable.'))}))}catch(e){clearTimeout(timer);reject(e)}
  })}
  function uuid(){return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g,function(c){var r=Math.random()*16|0;return(c==='x'?r:(r&3|8)).toString(16)})}
  function parse(v){try{return typeof v==='string'?JSON.parse(v):v}catch(_){return null}}
  function epoch(){var e=localStorage.getItem('canary33_auth_epoch');if(!e){e=uuid();localStorage.setItem('canary33_auth_epoch',e)}return e}
  function scope(user){return String(user.id)+'|'+String(Office.context.mailbox.userProfile.emailAddress||'').toLowerCase()+'|'+epoch()}
  function valid(r,owner){return r&&r.version===33&&r.owner===owner&&r.status==='open'&&Date.now()-r.updated<TTL}
  async function savedId(item){
    if(item.getItemIdAsync){try{return String(await call(item,'getItemIdAsync')||'')}catch(_){return ''}}
    return String(item.itemId||'')
  }
  async function open(item,owner,kind,stillCurrent){
    var props=await call(item,'loadCustomPropertiesAsync'), saved=parse(props.get(KEY)), session=null, supportsSession=!!item.sessionData
    if(supportsSession){try{session=parse(await call(item.sessionData,'getAsync',[KEY]))}catch(_){}}
    var id=await savedId(item)
    if(!id&&item.saveAsync){await call(item,'saveAsync');id=await savedId(item)}
    if(!id)throw new Error('Save this draft in Outlook, then reopen Canary. A saved draft is required for safe operation ownership.')
    var revision=0,serverState=null
    async function server(action,fields){
      basic();var sh=globalThis.canaryOutlookShared,controller=new AbortController(),timer=setTimeout(()=>controller.abort(),15000)
      try{var response=await fetch(sh.apiRoot()+'/outlook-plugin/draft-operation',{method:'POST',headers:sh.jsonAuthHeaders(sh.getToken()),body:JSON.stringify(Object.assign({item_id:id,mailbox:owner.split('|')[1],nonce:current.nonce,revision:revision,action:action},fields||{})),signal:controller.signal}),data=await response.json();basic();if(!response.ok){var e=new Error('Draft verification failed');e.canaryUserMessage=typeof data.detail==='string'?data.detail:'Could not verify the saved draft. Reopen Canary.';throw e}if(action!=='state'){revision=data.revision;serverState=data}return data}finally{clearTimeout(timer)}}
    var cached=id?parse(localStorage.getItem('canary34_saved:'+owner+':'+id)):null
    var r=valid(session,owner)?session:null
    if(!r&&valid(cached,owner)&&cached.item_id===id&&cached.kind===kind)r=cached
    // Classic forwards may inherit parent's custom properties. Without the
    // current item's SessionData, only a verified saved forward/reply ID may
    // restore selections. A newMail never inherits a parent's property bag.
    if(!r&&valid(saved,owner)&&(id&&saved.item_id===id))r=saved
    if(!r)r={version:33,owner:owner,nonce:uuid(),kind:kind,item_id:id,status:'open',values:{},appliedCase:'',updated:Date.now()}
    var alive=true, queue=Promise.resolve(), current=r
    function basic(){if(!alive || !stillCurrent() || item!==Office.context.mailbox.item || owner.split('|')[1]!==String(Office.context.mailbox.userProfile.emailAddress||'').toLowerCase() || owner.split('|')[2]!==epoch())throw new Error('The message or signed-in user changed. Reopen Canary for this draft.')}
    async function assertCurrent(){basic();if(await savedId(item)!==id)throw new Error('Saved draft identity changed. Reopen Canary.');basic();var verified=await server('state');if(verified.revision!==revision){var e=new Error('Draft changed');e.canaryUserMessage='Another editor changed this saved draft. Canary has stopped writing from this pane. Close this Outlook editor without saving stale changes and reopen the latest saved draft.';throw e}}
    // Passive UI state never saves Outlook custom properties or native content.
    // In particular, a stale secondary editor must not save merely by gaining focus.
    async function persist(record,initial,commit){
      basic();record.item_id=await savedId(item);basic();record.updated=Date.now();record.serverRevision=revision
      var value=JSON.stringify(record)
      if(value.length>2300)throw new Error('These selections exceed Outlook’s draft-state limit. Reduce the selection before using the picker.')
      if(supportsSession){try{await call(item.sessionData,'setAsync',[KEY,value])}catch(e){if(!initial)throw e;supportsSession=false}}
      if(commit){
      await assertCurrent();basic();var p=await call(item,'loadCustomPropertiesAsync');basic();p.set(KEY,value);p.set('canary_demo_archive_id',record.nonce)
      if(record.appliedCase){p.set('canary_case_id',record.appliedCase);p.set(BIND,JSON.stringify({version:33,nonce:record.nonce,owner:owner,caseId:record.appliedCase,item_id:record.item_id,kind:record.kind}))}
      else {p.remove('canary_case_id');p.remove(BIND)}
      p.set('canary34_apply_status',record.operationStatus||'');p.set('canary34_suppress',record.suppress?'1':'');
      await call(p,'saveAsync');basic();}
      current=record;
      if(record.item_id)localStorage.setItem('canary34_saved:'+owner+':'+record.item_id,JSON.stringify(record))
    }
    serverState=await server('state');revision=serverState.revision
    if(revision){r.nonce=serverState.nonce||r.nonce;r.appliedCase=serverState.case_id||'';r.operationStatus=serverState.status==='running'?'in_progress':serverState.status;r.suppress=serverState.status==='complete'&&!r.appliedCase;if(r.serverRevision!==revision&&Object.keys(serverState.choices||{}).length)r.values=serverState.choices}
    await persist(r,true)
    function change(fn,commit){queue=queue.catch(function(){}).then(async function(){await assertCurrent();var next=JSON.parse(JSON.stringify(current));fn(next);await persist(next,false,commit);return next});return queue}
    return {item:item,owner:owner,nonce:r.nonce,kind:kind,get:function(){return JSON.parse(JSON.stringify(current))},
      server:server,serverState:function(){return serverState},identity:id,assertCurrent:assertCurrent,close:function(){alive=false},
      save:function(values){return change(function(n){n.values=values})},
      bind:function(caseId){return change(function(n){n.appliedCase=caseId||'';n.suppress=!caseId},true)},
      operation:function(status,caseId){return change(function(n){n.operationStatus=status;n.appliedCase=caseId||'';n.suppress=!caseId},true)},
      saveContent:async function(){await assertCurrent();if(!item.saveAsync)throw new Error('Outlook cannot confirm saving this draft. Keep the editor open and review before sending.');await call(item,'saveAsync');await assertCurrent()},
      refresh:async function(){basic();var latest=await server('state');return {changed:latest.revision!==revision,state:latest}},
      picker:async function(scroll){return change(function(n){n.picker={ticket:uuid(),expires:Date.now()+600000,scroll:scroll}})},
      finishPicker:function(ticket,ids,cancel){return change(function(n){if(!n.picker||n.picker.ticket!==ticket||n.picker.expires<Date.now())throw new Error('Attachment picker expired. Reopen it from this draft.');if(!cancel)n.values.attachIds=ids;n.picker.returned=true})},
      consumePicker:function(){return change(function(n){delete n.picker})}
    }
  }
  return {open:open,scope:scope,call:call,KEY:KEY,BIND:BIND,valid:valid,uuid:uuid}
})()
