/* Capability diagnostics only: no message contents, identifiers, tokens or mailbox addresses. */
(function () {
  'use strict'
  var started=Date.now(), registered=false, complete=false, sdkFailed=false, interval
  var lines=['Canary diagnostic build: 1.0.38.0']
  function clean(value){return String(value || 'unknown').replace(/[^a-zA-Z0-9 ._-]/g,'').slice(0,80)}
  function render(status, next){document.getElementById('result').textContent=lines.concat([status]).join('\n');document.getElementById('next-step').textContent=next || ''}
  function finish(status,next){complete=true;clearInterval(interval);render(status,next)}
  function ready(info){
    var ctx=typeof Office!=='undefined'&&Office.context, mailbox=ctx&&ctx.mailbox
    if(!info||info.host!=='Outlook'||!mailbox){finish('Office ready: no Outlook mailbox context','Open Canary Diagnostic from Classic Outlook in a message or draft. Opening this page in a browser is only a web-resource check.');return}
    lines.push('Office ready: yes','Host: '+clean(info.host),'Platform: '+clean(info.platform),'Host version: '+clean(mailbox.diagnostics&&mailbox.diagnostics.hostVersion))
    ;['1.1','1.3','1.8','1.9','1.10','1.11','1.12'].forEach(function(v){var supported='unknown';try{supported=!!ctx.requirements.isSetSupported('Mailbox',v)}catch(_){}lines.push('Mailbox '+v+': '+supported)})
    var item=mailbox.item
    function has(owner,key){return !!owner&&typeof owner[key]==='function'}
    lines.push('Item available: '+!!item,'Compose context: '+has(item&&item.subject,'setAsync'),'Custom properties API: '+has(item,'loadCustomPropertiesAsync'),'Save draft API: '+has(item,'saveAsync'),'Attachment enumeration API: '+has(item,'getAttachmentsAsync'),'Attachment content API: '+has(item,'getAttachmentContentAsync'),'Dialog API: '+has(ctx.ui,'displayDialogAsync'),'Session data API: '+!!(item&&item.sessionData))
    finish('On-send execution: not tested','If Mailbox 1.8 is supported, test File to Case and Compose from matter. Requirement-set support alone does not prove Smart Alerts are registered or running. Confirm the actual filing result in Canary. Copy this diagnostic alongside the Classic test result.')
  }
  function check(){
    if(complete)return
    if(sdkFailed){finish('Office.js: download failed','The diagnostic page loaded but the Microsoft Office.js SDK did not. Check the Windows connection to appsforoffice.microsoft.com; do not disable certificate verification.');return}
    if(!registered&&typeof Office!=='undefined'&&typeof Office.onReady==='function'){
      registered=true
      try{var p=Office.onReady(ready);if(p&&typeof p.catch==='function')p.catch(function(){finish('Office ready: initialization failed','Reopen the diagnostic from Classic Outlook and collect the local availability report.');})}catch(_){finish('Office ready: initialization failed','Reopen the diagnostic from Classic Outlook.')}
    }
    if(!complete&&Date.now()-started>=15000)finish(registered?'Office.js loaded; Outlook initialization timed out':'Office.js did not become available within 15 seconds','This does not confirm an Outlook catalogue failure. Reopen from the Outlook command and check the Office.js network connection.');
  }
  var sdk=document.getElementById('office-sdk');if(sdk)sdk.addEventListener('error',function(){sdkFailed=true;check()})
  document.getElementById('copy-diagnostic').onclick=function(){
    var text=document.getElementById('result').textContent,status=document.getElementById('copy-status')
    if(navigator.clipboard&&navigator.clipboard.writeText)navigator.clipboard.writeText(text).then(function(){status.textContent='Diagnostic copied.'},function(){status.textContent='Select and copy the diagnostic text above.'})
    else status.textContent='Select and copy the diagnostic text above.'
  }
  render('Waiting for Office.js and Outlook…')
  interval=setInterval(check,250);check()
})()
