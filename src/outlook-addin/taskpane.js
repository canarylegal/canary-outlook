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

/* global Office */

;(function () {
  'use strict'

  const RS_KEY = 'canary_jwt'
  const LS_API_ORIGIN_KEY = 'canary_outlook_addin_api_origin'
  const RS_API_ORIGIN_KEY = 'canary_api_origin'
  /** Same-origin backup when ``roamingSettings`` is empty (common in Outlook on the web). */
  const LS_KEY = 'canary_outlook_addin_jwt'
  /** Outlook master + item category applied after a successful file (client-only). */
  const CANARY_CATEGORY = 'Canary'
  /** Bumped when task pane logic changes — shown in error text so you can confirm the browser loaded the new bundle. */
  const ADDIN_UI_VERSION = '1.0.38.0'
  const officeMail = function () {
    return globalThis.canaryOutlookShared || {}
  }
  const CATEGORY_APPLY_ATTEMPTS = 3
  const CATEGORY_RETRY_DELAY_MS = 450

  function pageOrigin() {
    const u = new URL(window.location.href)
    return u.origin
  }

  /** Same convention as the main SPA when ``VITE_API_BASE`` is unset: ``/api`` on the UI origin. */
  function apiRoot() {
    return pageOrigin() + '/api'
  }

  function $(id) {
    return document.getElementById(id)
  }

  /** @type {Array<{ id: unknown, case_number?: unknown, client_name?: unknown, matter_description?: unknown }>} */
  let allCases = []
  const completedFiles = new Set()
  const possibleFiles = new Set()
  let repeatKey = ''
  const copyRequests = new Map()
  let busyFiling = false
  let observedItem=null, observedIdentity='', contextInvalid=false, focusLost=false
  function identity(item){return item?String(item.itemId||item.internetMessageId||'')+'|'+(typeof item.subject==='string'?'read':'compose'):''}
  function invalidateReadContext(){
    focusLost=true;contextInvalid=true;++filingLookupGeneration;repeatKey='';copyRequests.clear();selectedCaseId='';linkedCaseId='';
    setCaseSelection('','');resetMailDescriptionField();const search=$('case-search');if(search)search.value='';
    const extra=$('demo-additional-copy');if(extra)extra.remove();
    for(const id of ['filing-matches','case-results']){const el=$(id);if(el){el.replaceChildren();el.hidden=true}}
    show('ok','',false);show('msg','Canary lost focus or Outlook changed messages. Close this pane and reopen Canary from the message you want to file. Filing is disabled until then.',true);
    document.querySelectorAll('#panel-post-auth input,#panel-post-auth textarea,#panel-post-auth select,#panel-post-auth button').forEach(el=>{if(el.id!=='btn-logout')el.disabled=true});updateFilingButton()
  }
  function validRead(item){return !!item&&typeof item.subject==='string'&&item===Office.context.mailbox.item&&identity(item)===observedIdentity&&!contextInvalid&&!focusLost}
  function verifyRead(){const item=Office.context.mailbox.item;if(!validRead(item))throw new Error('The Outlook context changed. Close Canary and reopen it in this message.');return item}
  function watchContext(){const item=Office.context.mailbox.item,id=identity(item);if(item!==observedItem||id!==observedIdentity){observedItem=item;observedIdentity=id;onMailItemChanged()}}
  function fileKey(item, id) {
    return JSON.stringify([item && (item.internetMessageId || item.itemId), String(id)])
  }
  function updateFilingButton() {
    const item = Office.context.mailbox.item
    const done = completedFiles.has(fileKey(item, selectedCaseId))
    const button = $('btn-file')
    button.disabled = contextInvalid || !item || typeof item.subject!=='string' || busyFiling || !selectedCaseId || done
    if (repeatKey !== fileKey(item, selectedCaseId)) repeatKey = ''
    button.textContent = done ? 'Filed to this matter' : busyFiling ? 'Filing…' : repeatKey ? 'File another copy' : 'File this message'
  }
  function originalDate(item) {
    return new Promise(resolve => {
      const fallback = item.dateTimeCreated || item.dateTimeModified || new Date()
      if (!item.getAllInternetHeadersAsync) return resolve(fallback)
      try {
        item.getAllInternetHeadersAsync(r => {
          const match = /^Date:[ \t]*([^\r\n]+)/im.exec(String(r && r.value || ''))
          resolve(match && Number.isFinite(Date.parse(match[1])) ? new Date(match[1]) : fallback)
        })
      } catch (_) { resolve(fallback) }
    })
  }
  let selectedCaseId = ''
  /** Case id from ``/outlook-plugin/linked-case`` for the current mail item (if any). */
  let linkedCaseId = ''
  let filingLookupGeneration = 0

  function show(elId, text, asError) {
    const el = $(elId)
    if (!el) return
    el.style.display = text ? 'block' : 'none'
    el.textContent = text || ''
    el.className = asError ? 'error' : 'ok'
  }

  function sanitizeFilename(name) {
    let n = String(name || '').trim()
    if (!n) return 'attachment'
    n = n.replace(/[^A-Za-z0-9._@-]+/g, '_').replace(/^[._-]+|[._-]+$/g, '')
    return n || 'attachment'
  }

  function randomMessageId() {
    const id =
      typeof crypto !== 'undefined' && crypto.randomUUID
        ? crypto.randomUUID()
        : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
            const r = (Math.random() * 16) | 0
            const v = c === 'x' ? r : (r & 0x3) | 0x8
            return v.toString(16)
          })
    return `<${id}@canary-outlook-addin>`
  }

  function wrapMessageId(id) {
    const s = String(id || '').trim()
    if (!s) return randomMessageId()
    if (s.startsWith('<')) return s
    return `<${s}>`
  }

  function encode64(value) {
    var bytes = unescape(encodeURIComponent(value))
    var alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
    var result = ''
    for (var i = 0; i < bytes.length; i += 3) {
      var word = (bytes.charCodeAt(i) << 16) | (bytes.charCodeAt(i + 1) << 8) | bytes.charCodeAt(i + 2)
      result += alphabet[word >> 18] + alphabet[(word >> 12) & 63] +
        (i + 1 < bytes.length ? alphabet[(word >> 6) & 63] : '=') +
        (i + 2 < bytes.length ? alphabet[word & 63] : '=')
    }
    return result
  }

  function subjectHeader(value) {
    var clean = String(value).replace(/[\r\n]+/g, ' ')
    if (/^[\x20-\x7e]{0,68}$/.test(clean)) return clean
    var words = [], chunk = ''
    clean.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|[\s\S]/g, function (character) {
      if (encode64(chunk + character).length > 52) {
        words.push('=?UTF-8?B?' + encode64(chunk) + '?=')
        chunk = ''
      }
      chunk += character
      return character
    })
    if (chunk) words.push('=?UTF-8?B?' + encode64(chunk) + '?=')
    return words.join('\r\n ')
  }

  function formatRecipients(list) {
    if (!list || !list.length) return ''
    return list
      .map((r) => {
        if (!r) return ''
        const em = String(r.emailAddress || '').trim()
        let name = String(r.displayName || '').trim().replace(/"/g, '')
        if (name) return `"${name}" <${em}>`
        return em
      })
      .filter(Boolean)
      .join(', ')
  }

  function rfc2822(d) {
    try {
      return new Date(d).toUTCString()
    } catch {
      return new Date().toUTCString()
    }
  }

  function getToken() {
    try {
      const fromLs = localStorage.getItem(LS_KEY)
      if (fromLs) return String(fromLs)
    } catch {
      /* ignore */
    }
    try {
      return Office.context.roamingSettings.get(RS_KEY) || ''
    } catch {
      return ''
    }
  }

  /**
   * Persist JWT: write ``localStorage`` first (reliable in Outlook on the web), then roaming settings.
   * Roaming alone is often empty on read right after login; ``localStorage`` keeps the session usable.
   */
  function persistTokenAsync(token) {
    return globalThis.canaryOutlookShared.persistTokenAsync(token)
  }

  function setAuthPanels(signedIn) {
    const pre = $('panel-pre-auth')
    const post = $('panel-post-auth')
    if (pre) pre.classList.toggle('panel-hidden', !!signedIn)
    if (post) post.classList.toggle('panel-hidden', !signedIn)
    if (signedIn) void syncMailDescriptionField()
  }

  async function mailItemSubject() {
    try {
      const item = Office.context.mailbox && Office.context.mailbox.item
      if (!item) return 'email'
      const subj = officeMail().getSubjectAsync
        ? await officeMail().getSubjectAsync(item)
        : typeof item.subject === 'string'
          ? String(item.subject).trim()
          : ''
      return subj || 'email'
    } catch {
      return 'email'
    }
  }

  async function syncMailDescriptionField() {
    const el = $('mail-description')
    if (!el) return
    if (el.dataset.userEdited === '1') return
    const item=Office.context.mailbox.item,stamp=identity(item),value=await mailItemSubject();if(validRead(item)&&identity(item)===stamp&&!el.dataset.userEdited)el.value=value
  }

  function resetMailDescriptionField() {
    const el = $('mail-description')
    if (!el) return
    el.value = ''
    delete el.dataset.userEdited
  }

  function loginShowErr(msg) {
    const el = $('login-err')
    if (!el) return
    el.style.display = msg ? 'block' : 'none'
    el.textContent = msg || ''
  }

  async function connectToCanary() {
    loginShowErr('')
    show('msg', '', true)
    show('ok', '', false)
    const btn = $('btn-sign-in')
    if (btn) btn.disabled = true
    try {
      const run = officeMail().runPluginConnect
      if (typeof run !== 'function') {
        loginShowErr('Add-in update required — reload the add-in.')
        return
      }
      await run()
      await refreshAuthAndCases()
    } catch (e) {
      loginShowErr(e && e.message ? String(e.message) : 'Could not connect.')
    } finally {
      if (btn) btn.disabled = false
    }
  }

  function authHeaders(token) {
    const h = new Headers()
    if (token) h.set('Authorization', 'Bearer ' + token)
    h.set('Accept', 'application/json')
    return h
  }

  function jsonAuthHeaders(token) {
    const h = authHeaders(token)
    h.set('Content-Type', 'application/json')
    return h
  }

  /**
   * Best-effort: seed the mailbox master category list via Canary API + Microsoft Graph (app-only),
   * so Office.js can apply the Canary category without each user creating it manually in Outlook.
   * Safe to ignore failures — filing still runs ``applyCanaryOutlookCategoryWithRetries``.
   */
  async function ensureMasterCategoryViaCanaryApi() {
    const token = getToken()
    if (!token) return
    var mailbox = ''
    try {
      var prof = Office.context.mailbox && Office.context.mailbox.userProfile
      if (prof && prof.emailAddress) mailbox = String(prof.emailAddress).trim()
    } catch (_) {}
    if (!mailbox) return
    try {
      await fetch(apiRoot() + '/outlook-plugin/ensure-master-category', {
        method: 'POST',
        headers: jsonAuthHeaders(token),
        body: JSON.stringify({ mailbox: mailbox }),
      })
    } catch (_) {
      /* optional Graph path */
    }
  }

  /**
   * Graph expects a REST message id. Raw ``item.itemId`` is often EWS-shaped (slashes/base64);
   * use ``mailbox.convertToRestId(..., v2.0)`` when available or Graph returns ParseUri / segment errors.
   */
  function graphRestItemIdFromItem(item) {
    if (!item || !item.itemId) return ''
    var raw = String(item.itemId).trim()
    try {
      var mb = Office.context.mailbox
      if (mb && typeof mb.convertToRestId === 'function') {
        var RV = Office.MailboxEnums && Office.MailboxEnums.RestVersion
        var ver = RV && RV.v2_0 != null ? RV.v2_0 : 'v2.0'
        var converted = mb.convertToRestId(raw, ver)
        if (converted) return String(converted).trim()
      }
    } catch (_) {
      /* fall through */
    }
    return raw
  }

  /** Prefer REST / Graph id for API + OWA deeplinks; fall back to raw itemId if conversion is unavailable. */
  function primaryOutlookItemIdForApi(item) {
    var rest = graphRestItemIdFromItem(item)
    if (rest) return rest
    try {
      if (item && item.itemId) return String(item.itemId).trim()
    } catch (_) {}
    return ''
  }

  /**
   * When Office.js cannot set ``categories``, PATCH the message via Canary API + Graph (Mail.ReadWrite app).
   * @returns {Promise<'ok'|string>} ``'ok'`` or an error detail string
   */
  async function applyCategoryTagViaCanaryGraph(item, token) {
    var mailbox = ''
    try {
      var prof = Office.context.mailbox && Office.context.mailbox.userProfile
      if (prof && prof.emailAddress) mailbox = String(prof.emailAddress).trim()
    } catch (_) {}
    var restId = graphRestItemIdFromItem(item)
    var internetMid = ''
    try {
      if (item && item.internetMessageId) internetMid = String(item.internetMessageId).trim()
    } catch (_) {}
    if (!mailbox || !restId) {
      return 'Missing mailbox or item id for Graph tagging.'
    }
    try {
      const res = await fetch(apiRoot() + '/outlook-plugin/graph-tag-category', {
        method: 'POST',
        headers: jsonAuthHeaders(token),
        body: JSON.stringify({
          mailbox: mailbox,
          rest_item_id: restId,
          internet_message_id: internetMid || null,
        }),
      })
      const body = await res.json().catch(function () {
        return null
      })
      if (body && body.ok === true) return 'ok'
      const det = body && body.detail
      if (typeof det === 'string' && det) return det
      return 'Graph tag failed (HTTP ' + res.status + ').'
    } catch (e) {
      return e && e.message ? String(e.message) : 'Graph tag request failed.'
    }
  }

  async function apiGetCases(token) {
    const res = await fetch(apiRoot() + '/cases', { headers: authHeaders(token) })
    const ct = (res.headers.get('content-type') || '').toLowerCase()
    const body = await res.json().catch(() => null)
    if (!res.ok) {
      if (res.status === 401) throw new Error('401 Unauthorized')
      const detail = body && typeof body === 'object' && body.detail
      const msg = typeof detail === 'string' ? detail : 'Could not load matters.'
      throw new Error(msg)
    }
    if (!Array.isArray(body)) {
      if (ct.includes('text/html')) {
        throw new Error('Matters request returned HTML (wrong API URL or session).')
      }
      throw new Error('Matters request returned an unexpected JSON shape.')
    }
    return body
  }

  async function apiGetMe(token) {
    const res = await fetch(apiRoot() + '/auth/me', { headers: authHeaders(token) })
    const ct = (res.headers.get('content-type') || '').toLowerCase()
    const body = await res.json().catch(() => null)
    if (!res.ok) {
      if (res.status === 401) throw new Error('401 Unauthorized')
      const detail = body && typeof body === 'object' && body.detail
      const msg = typeof detail === 'string' ? detail : 'Could not verify session.'
      throw new Error(msg)
    }
    if (!body || typeof body !== 'object' || !body.email) {
      if (ct.includes('text/html')) {
        throw new Error('Session check returned HTML (wrong API URL).')
      }
      throw new Error('Session check returned an unexpected response.')
    }
    return body
  }

  async function uploadMultipart(
    token,
    caseId,
    { blob, filename, mime, parentFileId, outlookItemId, outlookConversationId, internetMessageId },
  ) {
    const fd = new FormData()
    fd.append('upload', blob, filename)
    fd.append('folder', '')
    if (parentFileId) fd.append('parent_file_id', parentFileId)
    else {
      if (outlookItemId) fd.append('outlook_item_id', outlookItemId)
      if (outlookConversationId) fd.append('outlook_conversation_id', outlookConversationId)
      const imid = (internetMessageId || '').trim()
      if (imid) fd.append('source_internet_message_id', imid)
    }

    const res = await fetch(apiRoot() + '/cases/' + encodeURIComponent(caseId) + '/files', {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + token },
      body: fd,
    })
    const body = await res.json().catch(() => null)
    if (!res.ok) {
      const detail = body && typeof body === 'object' && body.detail
      const msg = typeof detail === 'string' ? detail : 'Upload failed (' + res.status + ')'
      throw new Error(msg)
    }
    if (!body || typeof body !== 'object' || !body.id) {
      throw new Error('Upload succeeded but no file id returned.')
    }
    return body
  }

  function base64ToBlob(base64, mime) {
    const bin = atob(base64)
    const bytes = new Uint8Array(bin.length)
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
    return new Blob([bytes], { type: mime || 'application/octet-stream' })
  }

  function getAttachmentTypeEnum() {
    return Office.MailboxEnums && Office.MailboxEnums.AttachmentType ? Office.MailboxEnums.AttachmentType : null
  }

  function shouldSkipAttachment(att) {
    if (!att || !att.id) return true
    const T = getAttachmentTypeEnum()
    if (T && att.attachmentType === T.Reference) return true
    return false
  }

  function getBodyAsync(item, coercionType) {
    return new Promise((resolve, reject) => {
      try {
        item.body.getAsync(coercionType, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            reject(new Error(r.error ? r.error.message : 'getAsync failed'))
            return
          }
          resolve(String(r.value || ''))
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  function getAttachmentContentAsync(item, id) {
    return new Promise((resolve, reject) => {
      try {
        item.getAttachmentContentAsync(id, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            reject(new Error(r.error ? r.error.message : 'getAttachmentContentAsync failed'))
            return
          }
          resolve(r.value)
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  function buildSyntheticEml(item, bodyText, displaySubject, originalWhen) {
    const subj =
      displaySubject != null && String(displaySubject).trim() !== ''
        ? String(displaySubject).trim()
        : '(no subject)'
    const fromDisp = item.from ? formatRecipients([item.from]) : ''
    const toDisp = formatRecipients(item.to || [])
    const ccDisp = formatRecipients(item.cc || [])
    const when = originalWhen || item.dateTimeCreated || new Date()
    const mid = officeMail().wrapMessageId
      ? officeMail().wrapMessageId(officeMail().safeInternetMessageId(item))
      : wrapMessageId('')

    let hdr = ''
    hdr += 'From: ' + fromDisp + '\r\n'
    if (toDisp) hdr += 'To: ' + toDisp + '\r\n'
    if (ccDisp) hdr += 'Cc: ' + ccDisp + '\r\n'
    hdr += 'Subject: ' + subjectHeader(subj) + '\r\n'
    hdr += 'Date: ' + rfc2822(when) + '\r\n'
    hdr += 'Message-ID: ' + mid + '\r\n'
    hdr += 'MIME-Version: 1.0\r\n'
    hdr += 'Content-Type: text/plain; charset="utf-8"\r\n'
    hdr += '\r\n'
    hdr += (bodyText || '').replace(/\r\n?/g, '\n').replace(/\n/g, '\r\n')
    return new Blob([hdr], { type: 'message/rfc822' })
  }

  function matterLabel(c) {
    const num = c.case_number != null ? String(c.case_number) : ''
    const client = c.client_name ? String(c.client_name) : ''
    const title = c.matter_description ? String(c.matter_description) : ''
    const primary = [num, client].filter(Boolean).join(' — ') || String(c.id)
    return title ? primary + ' — ' + title : primary
  }

  function matterSearchText(c) {
    return matterLabel(c).toLowerCase()
  }

  function filterCases(query) {
    const q = String(query || '')
      .trim()
      .toLowerCase()
    if (!q) return []
    return allCases.filter((c) => matterSearchText(c).includes(q))
  }

  function setCaseSelection(caseId, labelText) {
    selectedCaseId = caseId ? String(caseId) : ''
    const selEl = $('case-selected')
    if (selEl) {
      if (selectedCaseId && labelText) {
        selEl.hidden = false
        selEl.textContent = 'Selected: ' + labelText
      } else {
        selEl.hidden = true
        selEl.textContent = ''
      }
    }
    const fileBtn = $('btn-file')
    if (fileBtn) updateFilingButton()
  }

  function renderCaseResults() {
    const box = $('case-results')
    const input = $('case-search')
    if (!box || !input) return

    if (input.disabled || !allCases.length) {
      box.innerHTML = ''
      box.hidden = true
      return
    }

    const q = String(input.value || '').trim()
    box.innerHTML = ''

    if (!q) {
      const hint = document.createElement('div')
      hint.className = 'case-results-empty muted'
      hint.textContent = 'Type in the box to search matters.'
      box.appendChild(hint)
      box.hidden = false
      return
    }

    const matches = filterCases(input.value)
    if (!matches.length) {
      const empty = document.createElement('div')
      empty.className = 'case-results-empty muted'
      empty.textContent = 'No matters match your search.'
      box.appendChild(empty)
      box.hidden = false
      return
    }

    const maxRows = 80
    const rows = matches.length > maxRows ? matches.slice(0, maxRows) : matches
    for (const c of rows) {
      const id = String(c.id)
      const btn = document.createElement('button')
      btn.type = 'button'
      btn.className = 'case-result-row' + (id === selectedCaseId ? ' is-selected' : '')
      btn.setAttribute('role', 'option')
      btn.dataset.caseId = id
      btn.textContent = matterLabel(c)
      btn.onclick = () => {
        setCaseSelection(id, matterLabel(c))
        void renderCaseResults()
      }
      box.appendChild(btn)
    }

    if (matches.length > maxRows) {
      const more = document.createElement('div')
      more.className = 'case-results-more muted'
      more.textContent =
        'Showing ' + maxRows + ' of ' + matches.length + ' matches. Type more to narrow the list.'
      box.appendChild(more)
    }

    box.hidden = false
  }

  /**
   * Show possible email copies without selecting a matter.
   * Uses Outlook item id + internet Message-ID against stored file metadata.
   */
  async function refreshLinkedCaseForCurrentItem(offset = 0) {
    const generation = ++filingLookupGeneration
    const hints = $('filing-matches')
    if (hints && !offset){hints.hidden=false;hints.replaceChildren()}
    const token = getToken()
    if (!token) {
      linkedCaseId = ''
      setCaseSelection('', '')
      renderCaseResults()
      return
    }

    var item = null
    try {
      item = Office.context.mailbox && Office.context.mailbox.item
    } catch (_) {
      linkedCaseId = ''
      setCaseSelection('', '')
      renderCaseResults()
      return
    }

    var Msg = Office.MailboxEnums && Office.MailboxEnums.ItemType && Office.MailboxEnums.ItemType.Message
    if (!item || (Msg != null && item.itemType !== Msg)) {
      linkedCaseId = ''
      setCaseSelection('', '')
      renderCaseResults()
      return
    }

    var oid = ''
    var imid = ''
    var conv = ''
    try {
      oid = primaryOutlookItemIdForApi(item)
    } catch (_) {}
    try {
      if (item.internetMessageId) imid = String(item.internetMessageId)
    } catch (_) {}
    try {
      if (item.conversationId) conv = String(item.conversationId).trim()
    } catch (_) {}

    if (!oid && !imid && !conv) {
      linkedCaseId = ''
      setCaseSelection('', '')
      renderCaseResults()
      return
    }

    try {
      const res = await fetch(apiRoot() + '/outlook-plugin/linked-case', {
        method: 'POST',
        headers: jsonAuthHeaders(token),
        body: JSON.stringify({
          offset,
          outlook_item_id: oid || null,
          internet_message_id: imid || null,
          conversation_id: conv || null,
        }),
      })
      const body = await res.json().catch(function () {
        return null
      })
      if (generation !== filingLookupGeneration || focusLost) return
      if (!res.ok) {
        linkedCaseId = ''
        setCaseSelection('', '')
        renderCaseResults()
        return
      }
      if (generation !== filingLookupGeneration || focusLost) return
      linkedCaseId = ''
      if (hints) {
        const matches = body && Array.isArray(body.matches) ? body.matches : []
        if (!offset) hints.textContent = matches.length
          ? 'Possible email copies — verify before choosing a matter. You can also file to another matter.'
          : 'No exact Message-ID match. A send-time archive may use a temporary ID; review the matter before filing another copy.'
        for (const old of hints.querySelectorAll('.filing-more')) old.remove()
        for (const match of matches) {
          possibleFiles.add(fileKey(item, match.id))
          const row = document.createElement('div')
          const label = document.createElement('span')
          label.textContent = matterLabel(match) + ' — ' + (match.folder_path || 'Root folder') + ' — ' + match.file_name + ' '
          const choose = document.createElement('button')
          choose.type = 'button'
          choose.textContent = 'Choose this matter'
          choose.onclick = () => { setCaseSelection(String(match.id), matterLabel(match)); renderCaseResults() }
          row.append(label, choose)
          hints.append(row)
        }
        if (body && body.next_offset != null) {
          const more = document.createElement('button')
          more.type = 'button'; more.className = 'filing-more'; more.textContent = 'Show more possible copies'
          more.onclick = () => { more.disabled = true; void refreshLinkedCaseForCurrentItem(body.next_offset) }
          hints.append(more)
        }
      }
    } catch (_) {
      if (generation !== filingLookupGeneration || focusLost) return
      linkedCaseId = ''
      setCaseSelection('', '')
    }
    renderCaseResults()
  }

  /** Called when the user selects a different message (pinned task pane + ItemChanged). */
  function onMailItemChanged() {invalidateReadContext()}

  function delay(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms))
  }

  function categoryNameFromEntry(entry) {
    if (!entry) return ''
    if (typeof entry === 'string') return entry
    return String(entry.displayName || entry.name || '')
  }

  function hasCanaryCategory(entries) {
    const list = Array.isArray(entries) ? entries : []
    return list.some((e) => categoryNameFromEntry(e).trim().toLowerCase() === CANARY_CATEGORY.toLowerCase())
  }

  /**
   * True only for errors that indicate the host blocked APIs for lack of mailbox permission.
   * Avoid a bare /denied/ match — many unrelated Outlook strings contain “denied”.
   */
  function isElevatedPermissionMessage(msg) {
    const s = String(msg || '')
    return (
      /elevated permission|permission is required to perform this operation|requires?\s+elevated\s+permission/i.test(
        s,
      ) ||
      /\baccess denied\b.*(mailbox|category|master)/i.test(s) ||
      /\bnot authorized\b.*(mailbox|operation)/i.test(s) ||
      /\binsufficient\s+(permission|privileges?)\b/i.test(s)
    )
  }

  function categoryMasterPermissionHint() {
    return (
      'Your message was saved to Canary, but Outlook would not let the add-in tag it automatically. ' +
      'Confirm the add-in manifest requests ReadWriteMailbox, re-upload it in Microsoft 365 (or sideload again), and fully restart Outlook so the permission applies. ' +
      'Or, once per mailbox, create an Outlook master category named exactly “Canary” (Home → Categorize → Categories), then use File to Case again on this message.'
    )
  }

  /** Prefer a concrete client message when it is not a generic “need permission” case. */
  function categoryFailureMessage(mItem, mMaster) {
    const a = String(mItem || '').trim()
    const b = String(mMaster || '').trim()
    if (/master categories are not available|item categories are not available|categories are not supported/i.test(a + ' ' + b)) {
      return (
        'Filed to Canary, but Outlook could not use categories in this client: ' +
        (b || a).slice(0, 280)
      )
    }
    if (isElevatedPermissionMessage(a) || isElevatedPermissionMessage(b)) {
      const detail = (b || a).trim()
      return detail
        ? categoryMasterPermissionHint() + ' Outlook detail: ' + detail.slice(0, 220)
        : categoryMasterPermissionHint()
    }
    const raw = b || a || 'Category tagging failed.'
    return 'Filed to Canary, but the Outlook category step failed: ' + raw.slice(0, 400)
  }

  function pickCanaryMasterColor() {
    try {
      const C = Office.MailboxEnums && Office.MailboxEnums.CategoryColor
      if (C && C.Preset4 != null) return C.Preset4
      if (C && C.Preset9 != null) return C.Preset9
    } catch (_) {
      /* ignore */
    }
    return 'Preset4'
  }

  function masterCategoriesGetAsync() {
    return new Promise((resolve, reject) => {
      try {
        const mc = Office.context.mailbox.masterCategories
        if (!mc || typeof mc.getAsync !== 'function') {
          reject(new Error('Master categories are not available in this Outlook client.'))
          return
        }
        mc.getAsync((r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            reject(new Error(r.error ? r.error.message : 'masterCategories.getAsync failed.'))
            return
          }
          resolve(r.value || [])
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  function masterCategoriesAddAsync(details) {
    return new Promise((resolve, reject) => {
      try {
        Office.context.mailbox.masterCategories.addAsync(details, (r) => {
          if (r.status === Office.AsyncResultStatus.Succeeded) {
            resolve()
            return
          }
          const msg = (r.error && r.error.message) || ''
          if (/already exists|duplicate|same name|already in the master/i.test(msg)) {
            resolve()
            return
          }
          reject(new Error(msg || 'masterCategories.addAsync failed.'))
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  function itemCategoriesGetAsync(item) {
    return new Promise((resolve, reject) => {
      try {
        if (!item || !item.categories || typeof item.categories.getAsync !== 'function') {
          reject(new Error('Item categories are not available.'))
          return
        }
        item.categories.getAsync((r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            reject(new Error(r.error ? r.error.message : 'categories.getAsync failed.'))
            return
          }
          resolve(r.value || [])
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  function itemCategoriesAddAsync(item, names) {
    return new Promise((resolve, reject) => {
      try {
        item.categories.addAsync(names, (r) => {
          if (r.status === Office.AsyncResultStatus.Succeeded) {
            resolve()
            return
          }
          const msg = (r.error && r.error.message) || ''
          if (/already been assigned|already exists|duplicate|already applied|same category|in the list/i.test(msg)) {
            resolve()
            return
          }
          reject(new Error(msg || 'categories.addAsync failed.'))
        })
      } catch (e) {
        reject(e)
      }
    })
  }

  async function ensureMasterCanaryCategoryAsync() {
    let existing = []
    try {
      existing = await masterCategoriesGetAsync()
    } catch (e) {
      throw e
    }
    if (hasCanaryCategory(existing)) return
    await masterCategoriesAddAsync([{ displayName: CANARY_CATEGORY, color: pickCanaryMasterColor() }])
  }

  async function ensureItemCanaryCategoryAsync(item) {
    await itemCategoriesAddAsync(item, [CANARY_CATEGORY])
  }

  async function applyCanaryOutlookCategoryWithRetries(item) {
    if (!item || !item.categories || typeof item.categories.addAsync !== 'function') {
      return 'Categories are not supported for this message in this Outlook client.'
    }
    let lastErr = 'Unknown error.'
    for (let attempt = 1; attempt <= CATEGORY_APPLY_ATTEMPTS; attempt++) {
      try {
        await ensureItemCanaryCategoryAsync(item)
        return null
      } catch (eItem) {
        const mItem = eItem && eItem.message ? String(eItem.message) : ''
        try {
          await ensureMasterCanaryCategoryAsync()
          await ensureItemCanaryCategoryAsync(item)
          return null
        } catch (eMaster) {
          const mMaster = eMaster && eMaster.message ? String(eMaster.message) : ''
          lastErr = categoryFailureMessage(mItem, mMaster)
        }
      }
      if (attempt < CATEGORY_APPLY_ATTEMPTS) await delay(CATEGORY_RETRY_DELAY_MS)
    }
    return lastErr
  }

  async function fileMessageToCase(token, caseId, copyId) {
    const item=verifyRead(),initialIdentity=identity(item)
    show('msg','Reading the complete email and attachments…',false)
    show('ok','',false)
    const payload=await CanaryDemoArchive.capture(item,false)
    payload.filename=(sanitizeFilename(($('mail-description') && $('mail-description').value) || await mailItemSubject())+'.eml').slice(-240)
    if(!validRead(item)||identity(item)!==initialIdentity || caseId!==selectedCaseId) throw new Error('Message or matter changed. Select the matter again.')
    show('msg','Uploading and checking every attachment. Retrying will resume safely…',false)
    const result=await CanaryDemoArchive.complete(token,apiRoot(),caseId,payload,copyId,Date.now()+90000)
    if(!validRead(item)||identity(item)!==initialIdentity)return
    ++filingLookupGeneration;const hints=$('filing-matches');if(hints){hints.textContent='';hints.hidden=true}
    completedFiles.add(fileKey(item,caseId))
    if(item!==Office.context.mailbox.item||caseId!==selectedCaseId)return
    let extra=document.getElementById('demo-additional-copy')
    if(!extra){extra=document.createElement('button');extra.id='demo-additional-copy';$('btn-file').after(extra)}
    extra.textContent='File an additional copy…'
    let confirmed=false
    extra.onclick=()=>{
      if(!validRead(item)||identity(item)!==initialIdentity || caseId!==selectedCaseId) return
      if(!confirmed){confirmed=true;extra.textContent='Confirm additional copy';show('msg','This email is already filed. Confirm only if you deliberately need another copy in this matter.',true);return}
      copyRequests.set(fileKey(item,caseId),CanaryDemoArchive.uuid())
      completedFiles.delete(fileKey(item,caseId));extra.remove();updateFilingButton();$('btn-file').click()
    }

    show('msg','',false)
    show('ok',(result.duplicate?'Already filed':'Filed')+' to matter '+result.case_number+': '+(result.fidelity||'email copy')+'; '+result.attachments+' attachment(s).',false)
    const warn=await applyCanaryOutlookCategoryWithRetries(item)
    if(warn&&validRead(item)&&identity(item)===initialIdentity) show('msg','Archive complete. Outlook category could not be applied; no refiling is needed.',false)
  }

  async function refreshAuthAndCases() {
    const token = getToken()
    linkedCaseId = ''
    $('auth-status').textContent = token ? 'Loading…' : ''
    $('btn-file').disabled = true
    const searchInput = $('case-search')
    if (searchInput) {
      searchInput.value = ''
      searchInput.disabled = true
    }
    allCases = []
    setCaseSelection('', '')
    const results = $('case-results')
    if (results) {
      results.innerHTML = ''
      results.hidden = true
    }

    if (!token) {
      setAuthPanels(false)
      loginShowErr('')
      if (searchInput) {
        searchInput.disabled = true
        searchInput.placeholder = 'Sign in to search matters'
      }
      return
    }

    setAuthPanels(true)

    try {
      const cases = await apiGetCases(token)
      if(focusLost)return
      allCases = Array.isArray(cases) ? cases : []
      let meEmail = ''
      try {
        const me = await apiGetMe(token)
        if (me && me.email) meEmail = String(me.email)
      } catch {
        /* matters loaded; session line is optional */
      }
      const who = meEmail ? 'Signed in as ' + meEmail : 'Signed in'
      $('auth-status').textContent = who + ' · ' + allCases.length + ' matter(s).'
      if(focusLost){invalidateReadContext();return}
      if (searchInput) {
        searchInput.disabled = false
        searchInput.placeholder = allCases.length
          ? 'Type to search…'
          : 'No matters yet — create one in Canary web'
      }
      renderCaseResults();await refreshLinkedCaseForCurrentItem()
      void ensureMasterCategoryViaCanaryApi()
    } catch (e) {
      const msg = e && e.message ? String(e.message) : 'Failed to load matters.'
      show('msg', msg, true)
      if (msg === '401 Unauthorized') {
        try {
          await persistTokenAsync('')
        } catch {
          /* ignore */
        }
        $('auth-status').textContent = ''
        resetMailDescriptionField()
        setAuthPanels(false)
      }
      allCases = []
      if (searchInput) {
        searchInput.disabled = true
        searchInput.placeholder = 'Sign in to search matters'
      }
      if (results) {
        results.innerHTML = ''
        results.hidden = true
      }
      if (msg !== '401 Unauthorized' && getToken() && searchInput) {
        searchInput.disabled = false
        searchInput.placeholder = 'Type to search…'
      }
    }
  }

  function hideBootStatus() {
    const boot = $('canary-boot-status')
    if (boot) boot.hidden = true
  }

  function showBootError(msg) {
    const boot = $('canary-boot-status')
    if (!boot) return
    boot.hidden = false
    boot.className = 'error'
    boot.textContent = msg
  }

  if (typeof Office === 'undefined') {
    showBootError(
      'Office.js did not load. Check network / ad blockers, or sideload manifest.xml from ' +
          pageOrigin() +
          '/outlook-addin/manifest.xml.',
    )
  } else {
    const bootTimer = setTimeout(function () {
      showBootError(
        'Outlook has not initialized this add-in yet. Open a mail message, then try again. If this persists, remove the add-in and sideload a manifest downloaded from ' +
          pageOrigin() +
          '/outlook-addin/manifest.xml',
      )
    }, 15000)
    Office.onReady(function () {
    observedItem=Office.context.mailbox.item;observedIdentity=identity(observedItem);setInterval(watchContext,500);window.addEventListener('focus',watchContext);window.addEventListener('blur',invalidateReadContext);document.addEventListener('visibilitychange',()=>{if(document.hidden)invalidateReadContext()});

      clearTimeout(bootTimer)
      hideBootStatus()
      initTaskPane()
    })
  }

  function initTaskPane() {
    const signIn = $('btn-sign-in')
    if (signIn) {
      signIn.onclick = () => {
        void connectToCanary()
      }
    }
    const mailDesc = $('mail-description')
    if (mailDesc) {
      mailDesc.addEventListener('input', () => {
        mailDesc.dataset.userEdited = '1'
      })
    }
    const logoutBtn = $('btn-logout')
    if (logoutBtn) logoutBtn.onclick = () => {
      void (async () => {
        try {
          linkedCaseId = ''
          resetMailDescriptionField()
          await persistTokenAsync('')
          await refreshAuthAndCases()
        } catch (e) {
          show('msg', e && e.message ? String(e.message) : 'Could not sign out.', true)
        }
      })()
    }
    const searchInput = $('case-search')
    if (searchInput) {
      searchInput.addEventListener('input', () => {
        if (selectedCaseId) {
          const visible = filterCases(searchInput.value)
          const still = visible.some((c) => String(c.id) === selectedCaseId)
          const linked = linkedCaseId && String(linkedCaseId) === String(selectedCaseId)
          if (!still && !linked) setCaseSelection('', '')
        }
        renderCaseResults()
      })
    }
    $('btn-file').onclick = async () => {
      const token = getToken()
      const caseId = selectedCaseId
      const item = Office.context.mailbox.item
      const key = fileKey(item, caseId)
      if (!token || !caseId || !validRead(item) || busyFiling || completedFiles.has(key)) return
      busyFiling = true
      updateFilingButton()
      try {
        if (repeatKey === key && !copyRequests.has(key)) copyRequests.set(key, CanaryDemoArchive.uuid())

        repeatKey = ''
        if (Office.context.mailbox.item !== item || selectedCaseId !== caseId) return
        await fileMessageToCase(token, caseId, copyRequests.get(key))
      } catch (e) {
        if(!validRead(item)||selectedCaseId!==caseId)return
        if(e && e.status===409) repeatKey=key
        const msg = e && e.message ? String(e.message) : 'Failed.'
        show('msg', completedFiles.has(key) ? 'Parent saved. Verify all attachments before retrying. ' + msg : msg + (e && e.status===409 ? ' Review the existing record. Click File another copy only to confirm an additional archive.' : ''), true)
      } finally {
        busyFiling = false
        updateFilingButton()
        const notice = $('msg').textContent ? $('msg') : $('ok')
        if (notice.textContent) notice.scrollIntoView({block: 'nearest'})
      }
    }

    void refreshAuthAndCases()

    try {
      if (Office.context.mailbox && typeof Office.context.mailbox.addHandlerAsync === 'function') {
        Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
          onMailItemChanged()
        })
      }
    } catch (_) {
      /* Pinned read pane + ItemChanged (not declared in manifest — schema only allows SupportsPinning, etc.) */
    }
  }
})()

;(function(){function badge(){var e=document.createElement('small');e.id='canary-runtime-build';e.textContent='Canary runtime 1.0.38.0';e.style.cssText='display:block;padding:8px;color:#52665b;font-size:11px';document.body.appendChild(e)}if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',badge);else badge()})();
