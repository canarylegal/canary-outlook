/* Demo-only archive capture. Bundled into each runtime; no dynamic imports. */
var CanaryDemoArchive = (function () {
  'use strict'
  function call(owner, method, args) {
    return new Promise(function (resolve, reject) {
      if (!owner || typeof owner[method] !== 'function') return reject(new Error('Outlook does not support '+method+'. File the message from Sent Items.'))
      var timer = setTimeout(function () { var e=new Error('Outlook did not respond in time.');e.canaryStage='timeout';reject(e) }, 15000)
      try {
        owner[method].apply(owner, (args || []).concat(function (r) {
          clearTimeout(timer)
          if (r && r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value)
          else {var e=new Error('Outlook could not complete '+method+'.');e.officeCode=r&&r.error&&r.error.code;reject(e)}
        }))
      } catch (e) { clearTimeout(timer); reject(e) }
    })
  }
  function uuid() {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g,function(c){var r=Math.random()*16|0;return(c==='x'?r:(r&3|8)).toString(16)})
  }
  function b64(value) {
    var s=unescape(encodeURIComponent(value)), a='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/', out=''
    for(var i=0;i<s.length;i+=3){var n=(s.charCodeAt(i)<<16)|(s.charCodeAt(i+1)<<8)|s.charCodeAt(i+2);out+=a[n>>>18]+a[n>>>12&63]+(i+1<s.length?a[n>>>6&63]:'=')+(i+2<s.length?a[n&63]:'=')}
    return out
  }
  function recipients(owner, compose) { return compose ? call(owner,'getAsync') : Promise.resolve(owner || []) }
  function mailbox() { return String(Office.context.mailbox.userProfile.emailAddress || '') }
  function operation(item) {
    return call(item,'loadCustomPropertiesAsync').then(function (p) {
      var key=p.get('canary_demo_archive_id')
      if(key) return key
      key=uuid(); p.set('canary_demo_archive_id',key)
      return call(p,'saveAsync').then(function(){return key})
    })
  }
  function readOperation(item) {
    if(!item.loadCustomPropertiesAsync) return Promise.resolve('')
    return call(item,'loadCustomPropertiesAsync').then(function(p){return String(p.get('canary_demo_archive_id') || '')},function(){return ''})
  }
  // No filenames, message content, tokens or Office identifiers in diagnostics.
  var diagnostics=[]
  function diagnostic(stage,a,ordinal,data,err){
    var event={build:'1.0.38.0',stage:stage,ordinal:ordinal||0,type:String(a&&a.attachmentType||'unknown').replace(/[^a-zA-Z]/g,'').slice(0,24),format:String(data&&data.format||'').replace(/[^a-zA-Z]/g,'').slice(0,24),size:Number(a&&a.size)||0,code:String(err&&err.officeCode||'').replace(/[^a-zA-Z0-9_-]/g,'').slice(0,40)}
    diagnostics.push(event);if(diagnostics.length>60)diagnostics.shift()
  }
  function captureError(stage,a,ordinal,data,err){
    diagnostic(stage,a,ordinal,data,err)
    var reason=stage==='unsupported_format'?'is a cloud link or unsupported Outlook attachment':stage==='encoding'?'returned invalid content':stage==='changed_identifiers'?'changed while Outlook was preparing the message':stage==='timeout'?'did not respond in time':'could not be read from Outlook'
    var e=new Error((ordinal?'Attachment '+ordinal:'The attachment list')+' '+reason+'. No new archive was uploaded by this capture attempt. Save and reopen the draft, then retry. If it still fails, open Canary and explicitly choose None before sending, then file the complete message from Sent Items.');e.canaryStage=stage;return e
  }
  function metadata(a){return JSON.stringify([a.id,a.name,a.size,a.attachmentType,a.isInline,a.contentId])}
  function checkItem(item){if(item!==Office.context.mailbox.item)throw new Error('The Outlook message changed. Reopen Canary in the intended message.')}
  async function attachments(item,compose){
    var until=Date.now()+42000,lastError
    for(var attempt=0;attempt<3;attempt++){
      checkItem(item);var list
      try{list=compose?await call(item,'getAttachmentsAsync'):item.attachments||[]}catch(e){lastError=captureError('enumeration',null,0,null,e);if(attempt===2)throw lastError;continue}
      var out=[]
      try{
        for(var i=0;i<list.length;i++){
          checkItem(item);var a=list[i],data
          if(Date.now()>until)throw captureError('timeout',a,i+1)
          try{data=await call(item,'getAttachmentContentAsync',[a.id])}catch(e){throw captureError(e.canaryStage==='timeout'?'timeout':'content_callback',a,i+1,null,e)}
          checkItem(item)
          if(!data||typeof data.content!=='string')throw captureError('encoding',a,i+1,data)
          var format=String(data.format).toLowerCase(),mime=a.contentType||'application/octet-stream',content=data.content
          try{
            if(format==='eml'||format==='icalendar'){mime=format==='eml'?'message/rfc822':'text/calendar';content=b64(content)}
            else if(format!=='base64')throw captureError('unsupported_format',a,i+1,data)
            if(content.length%4||!/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(content))throw captureError('encoding',a,i+1,data)
          }catch(e){if(e.canaryStage)throw e;throw captureError('encoding',a,i+1,data)}
          if(/\.eml$/i.test(a.name||''))mime='message/rfc822'
          if(a.isInline&&!a.contentId)throw captureError('missing_cid',a,i+1,data)
          out.push({name:a.name||'attachment',mime:mime,base64:content,is_inline:!!a.isInline,content_id:String(a.contentId||'')})
          diagnostic('captured',a,i+1,data)
        }
        var finalList=compose?await call(item,'getAttachmentsAsync'):item.attachments||[];checkItem(item)
        if(JSON.stringify(list.map(metadata))!==JSON.stringify(finalList.map(metadata)))throw captureError('changed_identifiers',null,0)
        return out
      }catch(e){
        lastError=e;if(['unsupported_format','encoding','missing_cid'].indexOf(e.canaryStage)>=0||attempt===2||Date.now()>until)throw e
        // Discard ALL bytes and enumerate again. Never match replacements by name/size.
        diagnostic('reenumerating',null,0)
        await new Promise(function(resolve){setTimeout(resolve,400*(attempt+1))})
      }
    }
    throw lastError
  }
  function originalDate(item) {
    var fallback=item.dateTimeCreated
    if(!item.getAllInternetHeadersAsync) return Promise.resolve(fallback ? new Date(fallback).toISOString() : null)
    return call(item,'getAllInternetHeadersAsync').then(function(h){
      var m=/^Date:[ \t]*([^\r\n]+)/im.exec(h || '')
      return m && isFinite(Date.parse(m[1])) ? m[1] : fallback ? new Date(fallback).toISOString() : null
    })
  }
  function capture(item, compose) {
    checkItem(item)
    var base={mode:compose?'send':'read',mailbox:mailbox(),item_id:String(item.itemId || ''),operation_id:'',snapshot:{},capture:{method:compose?'compose_snapshot':'read_snapshot',reason:compose?'before_transport':'original_mime_unavailable'}}
    function fallback() {
      return Promise.all([
        recipients(item.to,compose), recipients(item.cc,compose), item.bcc?recipients(item.bcc,compose):Promise.resolve([]),
        compose?call(item.subject,'getAsync'):Promise.resolve(item.subject || ''),
        call(item.body,'getAsync',[Office.CoercionType.Text]), call(item.body,'getAsync',[Office.CoercionType.Html]),
        attachments(item,compose), compose?operation(item):readOperation(item),
        compose?Promise.resolve(new Date().toISOString()):originalDate(item),
        item.from && typeof item.from.getAsync==='function'?call(item.from,'getAsync'):Promise.resolve(item.from || Office.context.mailbox.userProfile)
      ]).then(function(v){
        checkItem(item);if(!compose && !v[8]) throw new Error('Original message date is unavailable. Use Outlook’s Save As EML and upload that copy.')
        base.operation_id=compose?v[7]:''
        base.snapshot={to:v[0],cc:v[1],bcc:v[2],subject:v[3],text:v[4],html:v[5],attachments:v[6],date:v[8],
          from:v[9] && v[9].emailAddress ? [v[9]] : mailbox(),message_id:String(item.internetMessageId || '')}
        if(!compose&&item.getAllInternetHeadersAsync)return call(item,'getAllInternetHeadersAsync').then(function(h){var m=/^X-Canary-Archive-Id:[ \t]*([^\r\n]+)/im.exec(h||'');if(m)base.correlation=m[1].trim();return base})
        if(!compose&&item.getAllInternetHeadersAsync)return call(item,'getAllInternetHeadersAsync').then(function(h){var m=/^X-Canary-Archive-Id:[ \t]*([^\r\n]+)/im.exec(h||'');if(m)base.correlation=m[1].trim();return base})
        return base
      })
    }
    if(!compose && typeof item.getAsFileAsync==='function') {
      return call(item,'getAsFileAsync').then(function(data){checkItem(item);base.original_mime=data;base.capture={method:'original_mime',reason:'office_getAsFileAsync'};return readOperation(item).then(function(id){base.operation_id='';return base})},function(){return fallback()})
    }
    return fallback()
  }
  function upload(token,root,caseId,payload,copyId) {
    diagnostic('upload_started',null,0);payload.case_id=caseId
    if(copyId) payload.copy_id=copyId
    return new Promise(function(resolve,reject){
      var xhr=new XMLHttpRequest()
      xhr.open('POST',root+'/outlook-plugin/archive',true)
      xhr.timeout=90000
      xhr.setRequestHeader('Content-Type','application/json')
      xhr.setRequestHeader('Authorization','Bearer '+token)
      xhr.onload=function(){
        var r;try{r=JSON.parse(xhr.responseText)}catch(_){r={}}
        if(xhr.status<200 || xhr.status>=300){var e=new Error(typeof r.detail==='string'?r.detail:'Archive failed (HTTP '+xhr.status+'). Retry to resume; do not create another copy.');e.status=xhr.status;return reject(e)}
        diagnostic(r.status==='complete'?'archive_complete':'archive_pending',null,0);resolve(r)
      }
      xhr.onerror=xhr.ontimeout=function(){reject(new Error('Archive response was not received. Retry to resume safely; completion has not been confirmed.'))}
      xhr.send(JSON.stringify(payload))
    })
  }
  function complete(token,root,caseId,payload,copyId,deadline) {
    return upload(token,root,caseId,payload,copyId).then(function(r){
      if(r.status==='complete') return r
      if(Date.now()>=deadline) throw new Error(r.detail || 'Security checks remain pending. Retry to confirm completion.')
      return new Promise(function(resolve){setTimeout(resolve,1200)}).then(function(){return complete(token,root,caseId,payload,copyId,deadline)})
    })
  }
  return {capture:capture,attachments:attachments,diagnostics:function(){return diagnostics.slice()},upload:upload,complete:complete,call:call,uuid:uuid,build:'1.0.38.0'}
})()


/* Event runtime credentials: never copy a credential into message properties or headers. */
var CanaryEventAuth=(function(){
  var root='https://YOUR_CANARY_PUBLIC_URL/api', recovery='Open Canary in this draft, sign in again if prompted, then choose Refresh filing sign-in. Your message has not been sent.'
  function get(store,key){try{return store&&store.getItem(key)||''}catch(_){return ''}}
  function request(token,path,body,source){return new Promise(function(resolve,reject){
    var x=new XMLHttpRequest();x.open(body?'POST':'GET',root+path,true);x.timeout=15000
    x.setRequestHeader('Authorization','Bearer '+token);x.setRequestHeader('Content-Type','application/json');x.setRequestHeader('X-Canary-Auth-Source',source||'unknown')
    x.onload=function(){var r;try{r=JSON.parse(x.responseText)}catch(_){r={}}
      if(x.status>=200&&x.status<300)return resolve(r)
      var d=r.detail,e=new Error(x.status===401?recovery:typeof d==='string'?d:d&&d.message||'Canary could not verify this request. Reopen Canary in this draft.');e.status=x.status;e.authCode=d&&d.code||'';reject(e)}
    x.onerror=x.ontimeout=function(){reject(new Error('Canary did not respond. Retry sending to resume safely.'))};x.send(body?JSON.stringify(body):null)
  })}
  async function resolve(expectedUser){
    var candidates=[],seen=[],ls=typeof localStorage!=='undefined'?localStorage:null
    function add(source,value,epoch){if(typeof value==='string'&&value&&seen.indexOf(value)<0){seen.push(value);candidates.push({source:source,token:value,epoch:epoch||''})}}
    add('browser',get(ls,'canary_outlook_addin_jwt'),get(ls,'canary33_auth_epoch'))
    if(typeof OfficeRuntime!=='undefined'&&OfficeRuntime.storage){try{add('runtime',await OfficeRuntime.storage.getItem('canary_outlook_addin_jwt'),await OfficeRuntime.storage.getItem('canary33_auth_epoch'))}catch(_){}}
    try{add('roaming',Office.context.roamingSettings.get('canary_jwt'),Office.context.roamingSettings.get('canary33_auth_epoch'))}catch(_){}
    for(var i=0;i<candidates.length;i++){
      var c=candidates[i],me
      try{me=await request(c.token,'/outlook-plugin/event-session',null,c.source)}catch(e){if(e.status===401)continue;throw e}
      // Never fall back to another signed-in account to revive an old draft.
      if(expectedUser&&String(me.user_id)!==expectedUser)throw new Error('This draft belongs to a different Canary sign-in. Reopen Canary and review its filing association.')
      c.user_id=String(me.user_id);return c
    }
    throw new Error(recovery)
  }
  return {resolve:resolve,request:request,recovery:recovery,build:'1.0.38.0'}
})()

/* One self-contained handler for both WebView and Classic JavaScript runtimes. */
;(function(){
  'use strict'
  var api=CanaryDemoArchive, root='https://YOUR_CANARY_PUBLIC_URL/api'
  function parse(s){try{return JSON.parse(s)}catch(_){return null}}
  var request=CanaryEventAuth.request
  async function run(event){
    var finished=false,deadline=Date.now()+110000
    function finish(e){if(finished)return;finished=true;clearTimeout(timer);event.completed(e?{allowEvent:false,errorMessage:String(e.message||e).slice(0,450)}:{allowEvent:true})}
    var timer=setTimeout(function(){finish(new Error('Complete archive not confirmed. Retry to resume safely; do not create a new copy.'))},115000)
    try{
      var item=Office.context.mailbox.item;if(!item)return finish()
      var p=await api.call(item,'loadCustomPropertiesAsync'),subject=await api.call(item.subject,'getAsync')
      var match=/^\[CANARY:([0-9a-f-]{36})\]\s*/i.exec(subject),b=parse(p.get('canary33_binding')),caseId=match?match[1]:String(p.get('canary_case_id')||'')
      var saved=parse(p.get('canary33_state'))
      // An untouched unlinked message needs no Canary authentication.
      if(!caseId&&!saved&&!b)return finish()
      if(['in_progress','review'].indexOf(String(p.get('canary34_apply_status')||''))>=0)throw new Error('A Canary Apply needs review. Open Canary in this message and choose a recovery option before sending.')
      var expected=(b&&b.owner||saved&&saved.owner||'').split('|')[0]
      var credential=await CanaryEventAuth.resolve(expected),auth=credential.token,me={id:credential.user_id}
      var mail=String(Office.context.mailbox.userProfile.emailAddress||'').toLowerCase(),actualId=''
      if(saved&&saved.item_id){
        actualId=item.getItemIdAsync?String(await api.call(item,'getItemIdAsync')):String(item.itemId||'')
        if(!actualId||actualId!==saved.item_id)throw new Error('The saved message identity changed. Reopen Canary before sending.')
        await request(auth,'/outlook-plugin/event-draft',{item_id:actualId,mailbox:mail,action:'state',nonce:saved.nonce,case_id:caseId},credential.source)
      }
      if(p.get('canary34_suppress')==='1'){if(match)await api.call(item.subject,'setAsync',[subject.replace(match[0],'')]);return finish()}
      if(!caseId)return finish()
      var state=null
      if(item.sessionData){try{state=parse(await api.call(item.sessionData,'getAsync',['canary33_state']))}catch(_){}}
      // A reopened saved draft can use its verified item-bound property state.
      // The server independently verified the current user/mailbox/item/nonce/matter above.
      if(!state&&saved&&actualId&&saved.item_id===actualId)state=saved
      var epoch=credential.epoch
      if(!match){
        if(!b||!state||!actualId||state.status!=='open'||state.item_id!==actualId||b.item_id!==actualId||state.nonce!==b.nonce||state.appliedCase!==caseId||b.caseId!==caseId||b.owner!==state.owner||b.owner.split('|')[0]!==String(me.id)||b.owner.split('|')[1]!==mail)
          throw new Error('This draft’s matter association needs review. Open Canary in this draft and choose Refresh filing sign-in before sending.')
        if(epoch&&b.owner.split('|')[2]!==epoch)throw new Error(CanaryEventAuth.recovery)
      }
      if(finished)return
      if(match){
        // Keep the explicit token until a verified binding has been persisted.
        var nonce=state&&state.nonce||api.uuid(),owner=String(me.id)+'|'+mail+'|'+epoch
        state={version:33,owner:owner,nonce:nonce,status:'open',appliedCase:caseId,values:{caseId:caseId},updated:Date.now()}
        if(!item.sessionData)throw new Error('Open Canary in this draft to review the matter; this Outlook host cannot verify draft isolation.')
        await api.call(item.sessionData,'setAsync',['canary33_state',JSON.stringify(state)])
        p.set('canary33_binding',JSON.stringify({version:33,owner:owner,nonce:nonce,caseId:caseId}));p.set('canary_case_id',caseId);p.set('canary_demo_archive_id',nonce)
        await api.call(p,'saveAsync');await api.call(item.subject,'setAsync',[subject.replace(match[0],'')])
      }
      var payload=await api.capture(item,true);if(finished)return
      var signed=await request(auth,'/outlook-plugin/archive-correlation',{case_id:caseId,mailbox:payload.mailbox,operation_id:payload.operation_id})
      await api.call(item.internetHeaders,'setAsync',[{'X-Canary-Archive-Id':signed.correlation}]);payload.correlation=signed.correlation
      payload.filename=(payload.snapshot.subject||'sent-message').replace(/[\\/:*?"<>|]/g,'_').slice(0,220)+'.eml'
      if(finished)return
      var result=await api.complete(auth,root,caseId,payload,null,deadline)
      if(!result||result.status!=='complete')throw new Error('Canary has not confirmed a complete archive.')
      // SessionData ends with this item. Keep its ID for a cancelled transport
      // send/retry; no global state is reused for a later draft.
      finish()
    }catch(e){finish(e)}
  }
  Office.actions.associate('onMessageSendHandler',run)
  if(Office.onReady)Office.onReady(function(){Office.actions.associate('onMessageSendHandler',run)})
})()
