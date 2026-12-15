/* Per-draft Apply journal. No attachment contents or authentication tokens stored. */
var CanaryApplyOperation=(function(){
  function clone(v){return JSON.parse(JSON.stringify(v))}
  function freeze(v){if(v&&typeof v==='object'){Object.keys(v).forEach(function(k){freeze(v[k])});Object.freeze(v)}return v}
  function key(ctx){return 'canary34_operation:'+ctx.owner+':'+ctx.nonce}
  function read(ctx){try{return JSON.parse(localStorage.getItem(key(ctx))||'null')}catch(_){return null}}
  function write(ctx,v){localStorage.setItem(key(ctx),JSON.stringify(v))}
  async function request(body,auth){var sh=globalThis.canaryOutlookShared,controller=new AbortController(),timer=setTimeout(function(){controller.abort()},15000);try{var r=await fetch(sh.apiRoot()+'/outlook-plugin/draft-operation',{method:'POST',headers:sh.jsonAuthHeaders(auth),body:JSON.stringify(body),signal:controller.signal}),data=await r.json();if(!r.ok){var e=new Error('Draft operation unavailable');e.canaryUserMessage=typeof data.detail==='string'?data.detail:'The draft operation could not be confirmed.';throw e}return data}finally{clearTimeout(timer)}}
  function describe(j){if(!j)return 'An earlier Apply did not finish. Review this message in Outlook.';if(j.unowned)return 'Apply ownership could not be confirmed. No content was added by this attempt. Close other Canary panes for this draft, then use keep without filing to recover safely. A recently active server operation may require a two-minute wait.';return 'Review this message in Outlook. '+(j.steps.length?j.steps.map(s=>s.label+': '+(s.state==='done'?'added/updated':s.state==='pending'?'completion uncertain':'not completed')).join('; ')+'. ':'')+'No automatic retry or attachment removal will occur.'}
  function begin(ctx,snapshot,stillCurrent){
    var j={version:36,id:CanaryDraftState.uuid(),caseId:snapshot.case.id,caseLabel:snapshot.caseLabel,choices:clone(snapshot.values),status:'in_progress',steps:[]},cancelled=false
    var filingCaseId=snapshot.filingCaseId===undefined?snapshot.case.id:snapshot.filingCaseId
    var acquired=false,auth=globalThis.canaryOutlookShared.getToken()
    async function lease(action,status){return ctx.server(action,{operation_id:j.id,choices:snapshot.values,status:status,case_id:status==='complete'?filingCaseId:''})}
    write(ctx,j)
    async function guard(){if(cancelled||!stillCurrent())throw new Error('The message or sign-in changed. Review the original draft.');await ctx.assertCurrent();if(acquired)await lease('check');if(cancelled||!stillCurrent())throw new Error('The message or sign-in changed. Review the original draft.')}
    return {snapshot:snapshot,journal:j,
      guard:guard,cancel:function(){cancelled=true},
      start:async function(){progress('Verifying saved draft ownership…');await guard();await lease('acquire');acquired=true;await ctx.operation('in_progress','');await guard();progress('Preparing the merge…')},
      finish:async function(){if(acquired&&j.status!=='complete'){try{await lease('finish','review')}catch(_){}}},
      plan:function(labels){for(var label of labels)j.steps.push({label:label,state:'queued'});write(ctx,j)},
      step:async function(label,mutation){await guard();var step=j.steps.find(function(s){return s.label===label&&s.state==='queued'});if(!step){step={label:label,state:'pending'};j.steps.push(step)}step.state='pending';write(ctx,j);progress('Applying '+label+'…');var value=await mutation();step.state='done';if(typeof value==='string')step.attachmentId=value;write(ctx,j);await guard();return value},
      complete:async function(){progress(filingCaseId?'Saving the filing association…':'Saving choices for manual filing…');await guard();await ctx.operation('complete',filingCaseId);progress('Saving the Outlook draft…');await ctx.saveContent();await lease('finish','complete');acquired=false;j.status='complete';write(ctx,j)},
      fail:async function(){j.status='review';if(acquired){write(ctx,j);try{await guard();await ctx.operation('review','')}catch(_){}}else{j.unowned=true;j.status='failed_before_mutation';write(ctx,j)}},
      description:function(){return describe(j)}
    }
  }
  async function recover(ctx,caseId){return ctx.server('recover',{case_id:caseId||''})}
  function progress(message){if(typeof window!=='undefined')window.dispatchEvent(new CustomEvent('canary-apply-progress',{detail:message}))}
  return {recover:recover,freeze:freeze,begin:begin,read:read,describe:describe,clear:function(ctx){localStorage.removeItem(key(ctx))}}
})()
