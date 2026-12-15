/* global Office */
;(function () {
  'use strict'

  const sh = function () {
    return globalThis.canaryOutlookShared
  }
  const applyApi = function () {
    return globalThis.canaryOutlookApplyCompose
  }
  const MAX_ATTACH = 25
  const ADDIN_UI_VERSION = '1.0.38.0'
  function automaticFilingAvailable(){
    if(new URLSearchParams(window.location.search).get('sendEvents')==='unavailable')return false
    try{return !!Office.context.requirements.isSetSupported('Mailbox','1.12')}catch(_){return false}
  }
  function filingStatus(label){return automaticFilingAvailable()?'On send: file to '+label+'.':'File the sent message to '+label+' from Sent Items. Automatic filing is unavailable in this mode.'}

  let draftContext=null, paneGeneration=0, selectionGeneration=0, loadingCase=false, applying=false, contextBlocked=false, verifyingFocus=false
  function currentContext(){if(!draftContext)throw new Error('Wait for this draft to finish loading.');return draftContext}

  let activeOperation=null, recovering=false
  let allCases = []
  let selectedCase = null
  let caseFiles = []
  let caseContacts = []
  let precedents = []
  let selectedAttachIds = []
  let isReplyCompose = false
  /** @type {{ kind: 'none'|'all_clients'|'matter', matterId?: string, label?: string }} */
  let recipientPick = { kind: 'none' }

  function $(id) {
    return document.getElementById(id)
  }

  function showStatus(elId, text, asError) {
    const el = $(elId)
    if (!el) return
    el.style.display = text ? 'block' : 'none'
    el.textContent = text || ''
    el.className = asError ? 'error' : 'ok'
  }

  function loginShowErr(msg) {
    const el = $('login-err')
    if (!el) return
    el.style.display = msg ? 'block' : 'none'
    el.textContent = msg || ''
  }

  function setAuthPanels(signedIn) {
    const pre = $('panel-pre-auth')
    const post = $('panel-post-auth')
    if (pre) pre.classList.toggle('panel-hidden', !!signedIn)
    if (post) post.classList.toggle('panel-hidden', !signedIn)
  }

  async function apiGet(token, path) {
    const res = await fetch(sh().apiRoot() + path, { headers: sh().authHeaders(token) })
    const body = await res.json().catch(function () {
      return null
    })
    if (!res.ok) {
      if (res.status === 401) throw new Error('401 Unauthorized')
      const detail = body && body.detail
      throw new Error(typeof detail === 'string' ? detail : 'Request failed (' + res.status + ')')
    }
    return body
  }

  async function connectToCanary() {
    loginShowErr('')
    showStatus('msg', '', true)
    showStatus('ok', '', false)
    const btn = $('btn-sign-in')
    if (btn) btn.disabled = true
    try {
      const run = sh().runPluginConnect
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

  function setCaseSelection(caseId, labelText) {
    const selEl = $('case-selected')
    if (selEl) {
      if (caseId && labelText) {
        selEl.hidden = false
        selEl.textContent = 'Selected: ' + labelText
      } else {
        selEl.hidden = true
        selEl.textContent = ''
      }
    }
  }

  function renderCaseResults() {
    const box = $('case-results')
    const input = $('case-search')
    if (!box || !input) return
    box.innerHTML = ''
    const q = String(input.value || '').trim()
    if (!q) {
      box.hidden = true
      return
    }
    const matches = sh().filterCases(allCases, q)
    if (!matches.length) {
      const empty = document.createElement('div')
      empty.className = 'case-results-empty muted'
      empty.textContent = 'No matters match your search.'
      box.appendChild(empty)
      box.hidden = false
      return
    }
    const rows = matches.length > 80 ? matches.slice(0, 80) : matches
    for (const c of rows) {
      const id = String(c.id)
      const btn = document.createElement('button')
      btn.type = 'button'
      btn.className =
        'case-result-row' + (selectedCase && String(selectedCase.id) === id ? ' is-selected' : '')
      btn.setAttribute('role', 'option')
      btn.textContent = sh().matterLabel(c)
      btn.onclick = function () {
        void selectCase(c).catch(stateError)
      }
      box.appendChild(btn)
    }
    box.hidden = false
  }

  function contactLabel(cc) {
    const parts = [cc.name || 'Contact']
    if (cc.email) parts.push(cc.email)
    if (cc.matter_contact_reference) parts.push('Ref: ' + cc.matter_contact_reference)
    return parts.join(' — ')
  }

  function setRecipientPick(pick) {
    if(rejectEdit())return
    recipientPick = pick
    void currentRecipients()
    if(draftContext) void saveComposeDraft().then(updateOperationUi).catch(stateError)
    const el = $('recipient-selected')
    if (!el) return
    if (pick.kind === 'none') {
      el.textContent = 'Merge contact: none (fill To yourself)'
    } else if (pick.kind === 'all_clients') {
      el.textContent = 'Merge contact: all clients (merge fields only)'
    } else {
      el.textContent = 'Merge contact: ' + (pick.label || pick.kind)
    }
    const box = $('recipient-pick')
    if (box) {
      box.querySelectorAll('[data-recipient]').forEach(function (btn) {
        btn.classList.remove('is-selected')
      })
      if (pick.kind === 'none' || pick.kind === 'all_clients') {
        const b = box.querySelector('[data-recipient="' + pick.kind + '"]')
        if (b) b.classList.add('is-selected')
      } else if (pick.kind === 'matter' && pick.matterId) {
        const b = box.querySelector('[data-recipient="matter:' + pick.matterId + '"]')
        if (b) b.classList.add('is-selected')
      }
    }
  }

  function renderRecipientPick() {
    const box = $('recipient-pick')
    if (!box) return
    box.innerHTML = ''
    const noneBtn = document.createElement('button')
    noneBtn.type = 'button'
    noneBtn.className = 'case-result-row'
    noneBtn.dataset.recipient = 'none'
    noneBtn.textContent = 'None'
    noneBtn.onclick = function () {
      setRecipientPick({ kind: 'none' })
    }
    box.appendChild(noneBtn)
    const allBtn = document.createElement('button')
    allBtn.type = 'button'
    allBtn.className = 'case-result-row'
    allBtn.dataset.recipient = 'all_clients'
    allBtn.textContent = 'All clients (merge only)'
    allBtn.onclick = function () {
      setRecipientPick({ kind: 'all_clients' })
    }
    box.appendChild(allBtn)
    for (const cc of caseContacts) {
      if (!cc.email) continue
      const id = String(cc.id)
      const btn = document.createElement('button')
      btn.type = 'button'
      btn.className = 'case-result-row'
      btn.dataset.recipient = 'matter:' + id
      btn.textContent = contactLabel(cc)
      btn.onclick = function () {
        setRecipientPick({ kind: 'matter', matterId: id, label: contactLabel(cc) })
      }
      box.appendChild(btn)
    }
    setRecipientPick(recipientPick)
  }

  function fillFolderSelect() {
    const sel = $('folder')
    if (!sel) return
    const prev = sel.value
    sel.innerHTML = ''
    const o0 = document.createElement('option')
    o0.value = ''
    o0.textContent = 'None (matter root)'
    sel.appendChild(o0)
    for (const path of sh().collectFolderPaths(caseFiles)) {
      const o = document.createElement('option')
      o.value = path
      o.textContent = path
      sel.appendChild(o)
    }
    if (prev && Array.from(sel.options).some(function (o) {
      return o.value === prev
    })) {
      sel.value = prev
    }
  }

  function fillPrecedentSelect() {
    const sel = $('precedent')
    if (!sel) return
    const prev = sel.value
    sel.innerHTML = ''
    const o0 = document.createElement('option')
    o0.value = ''
    o0.textContent = '(none)'
    sel.appendChild(o0)
    for (const p of precedents) {
      const o = document.createElement('option')
      o.value = String(p.id)
      o.textContent = p.name || p.title || String(p.id)
      sel.appendChild(o)
    }
    if (prev && Array.from(sel.options).some(function (o) {
      return o.value === prev
    })) {
      sel.value = prev
    }
  }

  function updateAttachSummary() {
    const summary = $('attach-selected-summary')
    if (!summary) return
    const n = selectedAttachIds.length
    if (!n) {
      summary.textContent = 'No files selected for attach.'
      return
    }
    const names = []
    for (let i = 0; i < selectedAttachIds.length && names.length < 4; i++) {
      const id = selectedAttachIds[i]
      const f = caseFiles.find(function (x) {
        return String(x.id) === String(id)
      })
      names.push(f && f.original_filename ? f.original_filename : id)
    }
    let text = n + ' file' + (n === 1 ? '' : 's') + ' selected'
    if (names.length) text += ': ' + names.join(', ')
    if (n > names.length) text += '…'
    summary.textContent = text
  }

  function stateError(e){showStatus('ok','',false);showStatus('msg',e.canaryUserMessage||'This action could not finish. Review the current message and reopen Canary if necessary.',true);return;
showStatus('msg',e.message||'Draft state unavailable. Reopen Canary.',true)}
  function recoveryNeeded(){const c=draftContext;return c&&(['in_progress','review'].includes(c.get().operationStatus)||['in_progress','review'].includes((CanaryApplyOperation.read(c)||{}).status))}
  function rejectEdit(){if(!contextBlocked&&!activeOperation&&!recovering&&!recoveryNeeded())return false;if(activeOperation){const v=activeOperation.snapshot.values;$('matter-mode').value=v.matterMode;$('folder').value=v.folder;$('precedent').value=v.precedent}return true}
  function updateOperationUi(){
    const busy=contextBlocked||!!activeOperation||recovering, review=!activeOperation&&!!recoveryNeeded()
    $('panel-post-auth').setAttribute('aria-busy',String(busy))
    document.querySelectorAll('#panel-post-auth input,#panel-post-auth select,#panel-post-auth button').forEach(el=>{if(el.id!=='btn-logout')el.disabled=busy||review})
    const ctx=draftContext,j=ctx?CanaryApplyOperation.read(ctx):null
    $('apply-recovery').hidden=!review
    $('recover-file').hidden=!automaticFilingAvailable()
    if(review){$('recovery-description').textContent=CanaryApplyOperation.describe(j);$('recover-file').disabled=busy||!j||j.unowned||!allCases.some(c=>String(c.id)===String(j.caseId));$('recover-none').disabled=busy}
    const linked=ctx&&ctx.get().appliedCase, found=allCases.find(c=>String(c.id)===String(linked))
    $('filing-destination').textContent=contextBlocked?'This editor is stale. Close it without saving stale content, then reopen the saved draft.':activeOperation?'Applying choices to this draft. Wait for completion before sending.':review?'Apply needs review. Review this draft and choose a recovery option before sending.':!automaticFilingAvailable()?'Automatic filing is unavailable here. After sending, open the message in Sent Items and choose File to Case.':linked?filingStatus(found?sh().matterLabel(found):'the applied matter'):'On send: no Canary filing association.'
    const same=alreadyApplied(ctx,j,values())
    $('btn-apply').disabled=busy||review||same||!ctx||loadingCase||($('matter-mode').value!=='none'&&!selectedCase)
  }
  async function clearAssociation(ctx){
    await ctx.assertCurrent();await ctx.server('none');const subject=await CanaryDraftState.call(ctx.item.subject,'getAsync');await ctx.assertCurrent();const parsed=applyApi().parseSubjectCaseToken(subject)
    if(parsed.caseId)await CanaryDraftState.call(ctx.item.subject,'setAsync',[parsed.cleanSubject])
    await ctx.operation('complete','');await ctx.saveContent();await ctx.save({caseId:'',attachIds:[],recipientPick:{kind:'none'},folder:'',precedent:'',matterMode:'none'});await sh().mirrorAuthToEventRuntimeAsync(sh().getToken())
  }
  async function recoverApply(file){
    if(contextBlocked||activeOperation||recovering||!draftContext)return
    if(file&&!automaticFilingAvailable())return
    const ctx=draftContext,j=CanaryApplyOperation.read(ctx);recovering=true;updateOperationUi()
    try{await ctx.assertCurrent();await CanaryApplyOperation.recover(ctx,file&&j?j.caseId:'');await ctx.assertCurrent();if(file){if(!j||j.unowned||!allCases.some(c=>String(c.id)===String(j.caseId)))throw new Error('Matter unavailable');const subject=await CanaryDraftState.call(ctx.item.subject,'getAsync'),parsed=applyApi().parseSubjectCaseToken(subject);await ctx.assertCurrent();if(parsed.caseId)await CanaryDraftState.call(ctx.item.subject,'setAsync',[parsed.cleanSubject]);await ctx.operation('complete',j.caseId);await ctx.saveContent();await sh().mirrorAuthToEventRuntimeAsync(sh().getToken())}else await clearAssociation(ctx)
      CanaryApplyOperation.clear(ctx);selectedAttachIds=[];recipientPick={kind:'none'};$('precedent').value='';await saveComposeDraft();updateAttachSummary();showStatus('msg','',false);showStatus('ok','Existing Outlook content kept. No merge or attachment was added. Review the filing destination before sending.',false)
    }catch(e){stateError(e)}finally{recovering=false;if(ctx===draftContext){updateMatterPickVisibility();updateOperationUi()}}
  }
  function alreadyApplied(ctx,j,form){
    const confirmed=ctx&&ctx.serverState();return !!((j&&j.status==='complete'&&JSON.stringify(j.choices)===JSON.stringify(form))||(confirmed&&confirmed.status==='complete'&&confirmed.choices&&confirmed.choices.filingMode==='manual'&&JSON.stringify(confirmed.choices)===JSON.stringify(form)))
  }
  function values(){const form={caseId:selectedCase?String(selectedCase.id):'',attachIds:selectedAttachIds.slice(),
    recipientPick:{kind:recipientPick.kind,matterId:recipientPick.matterId||''},folder:$('folder').value,
    precedent:$('precedent').value,matterMode:$('matter-mode').value};if(!automaticFilingAvailable())form.filingMode='manual';return form}
  async function saveComposeDraft(){if(!draftContext)return;await draftContext.save(values())}
  async function restoreComposeDraft(){
    const ctx=currentContext(), r=ctx.get(), d=r.values
    if(d&&d.matterMode==='none'){$('matter-mode').value='none';return}
    if(!d || !d.caseId)return
    const c=allCases.find(x=>String(x.id)===d.caseId);if(!c)return
    await selectCase(c,{restoring:true});await ctx.assertCurrent()
    selectedAttachIds=(d.attachIds||[]).filter(id=>caseFiles.some(f=>String(f.id)===id))
    const pick=d.recipientPick||{kind:'none'}
    const contact=caseContacts.find(x=>String(x.id)===pick.matterId)
    recipientPick=contact?{kind:'matter',matterId:String(contact.id),label:contactLabel(contact)}:pick.kind==='all_clients'?{kind:'all_clients'}:{kind:'none'}
    if(isReplyCompose)recipientPick={kind:'none'}
    $('folder').value=d.folder||'';$('precedent').value=d.precedent||''
    setRecipientPick(recipientPick);updateAttachSummary();await saveComposeDraft()
    if(r.picker&&r.picker.returned){const scroll=r.picker.scroll||0;await ctx.consumePicker();requestAnimationFrame(()=>{window.scrollTo(0,scroll);$('btn-attach-from-file').focus({preventScroll:true});$('attach-selected-summary').scrollIntoView({block:'nearest'})})}
  }
  async function openAttachPicker(){
    if(rejectEdit())return
    try{
      const ctx=currentContext();await ctx.assertCurrent()
      if(!selectedCase)throw new Error('Select a matter first.')
      await saveComposeDraft();const r=await ctx.picker(window.scrollY)
      window.location.href='./attach-picker.html?v=1.0.38.0&draft='+encodeURIComponent(ctx.nonce)+'&ticket='+encodeURIComponent(r.picker.ticket)+(automaticFilingAvailable()?'':'&sendEvents=unavailable')
    }catch(e){stateError(e)}
  }
  async function currentRecipients(){
    const ctx=draftContext;if(!ctx)return
    try{await ctx.assertCurrent();const v=await Promise.all(['to','cc'].map(k=>CanaryDraftState.call(ctx.item[k],'getAsync')));if(ctx!==draftContext)return
      const list=v.map(a=>(a||[]).map(x=>x.emailAddress).join(', '))
      $('actual-recipients').textContent='Current Outlook To: '+(list[0]||'(none)')+'; Cc: '+(list[1]||'(none)')
      const contact=caseContacts.find(x=>String(x.id)===recipientPick.matterId)
      $('recipient-mismatch').textContent=contact&&contact.email&&!v[0].some(x=>x.emailAddress.toLowerCase()===contact.email.toLowerCase())?'The merge contact differs from Outlook’s current To recipients. Review the merged wording; sending uses the current Outlook recipients.':''
    }catch(_){if(ctx===draftContext)$('actual-recipients').textContent='Current recipients unavailable. Check the To/Cc fields in Outlook.'}
  }
  function updateMatterPickVisibility() {
    if(activeOperation||recovering||recoveryNeeded()){updateOperationUi();return}
    const mode = ($('matter-mode') && $('matter-mode').value) || 'pick'
    const pick = $('matter-pick')
    const fields = $('matter-fields')
    const applyBtn = $('btn-apply')
    if (mode === 'none') {
      if (pick) pick.hidden = true
      if (fields) fields.hidden = true
      if (applyBtn) applyBtn.disabled = !draftContext || applying
      setCaseSelection('', '')
      selectedCase = null
      return
    }
    if (pick) pick.hidden = false
    if (fields) fields.hidden = !selectedCase
    if (applyBtn) applyBtn.disabled = !draftContext || !selectedCase || loadingCase || applying
  }

  function updateComposeKindUi() {
    const note = $('compose-kind-note')
    const replyNote = $('recipient-reply-note')
    const section = $('recipient-section')
    if (section) section.classList.toggle('is-disabled', isReplyCompose)
    if (note) {
      if (isReplyCompose) {
        note.hidden = false
        note.textContent = 'Reply or forward — merge applies to subject/body; To is unchanged.'
      } else {
        note.hidden = true
      }
    }
    if (replyNote) replyNote.hidden = !isReplyCompose
    if (isReplyCompose) {
      recipientPick = { kind: 'none' }
      setRecipientPick(recipientPick)
    }
  }

  async function selectCase(c, opts){
    if(rejectEdit())return
    const ctx=currentContext(), generation=++selectionGeneration;loadingCase=true
    selectedCase=c;selectedAttachIds=[];recipientPick={kind:'none'};caseFiles=[];caseContacts=[];precedents=[]
    $('folder').value='';$('precedent').value='';setCaseSelection(String(c.id),sh().matterLabel(c));updateMatterPickVisibility();updateAttachSummary()
    try{
      await ctx.assertCurrent()
      if(!(opts&&opts.restoring)){await saveComposeDraft()}
      const token=sh().getToken(), id=encodeURIComponent(c.id)
      const data=await Promise.all([apiGet(token,'/cases/'+id+'/files'),apiGet(token,'/cases/'+id+'/contacts'),apiGet(token,'/precedents?kind=email'+(c.matter_sub_type_id?'&matter_sub_type_id='+encodeURIComponent(c.matter_sub_type_id):''))])
      await ctx.assertCurrent();if(ctx!==draftContext||generation!==selectionGeneration)return
      caseFiles=data[0];caseContacts=data[1];precedents=data[2]
      fillFolderSelect();fillPrecedentSelect();renderRecipientPick();updateAttachSummary()
      if(!(opts&&opts.restoring))await saveComposeDraft()
    }catch(e){if(ctx===draftContext&&generation===selectionGeneration){selectedCase=null;stateError(e)}}
    finally{if(ctx===draftContext&&generation===selectionGeneration){loadingCase=false;updateMatterPickVisibility();renderCaseResults();void currentRecipients()}}
  }
  function readFormPayload() {
    const folderEl = $('folder')
    const precEl = $('precedent')
    const folder = folderEl ? folderEl.value : ''
    const precedentId = precEl && precEl.value ? precEl.value : null
    let caseContactId = null
    let mergeAllClients = false
    if (!isReplyCompose) {
      if (recipientPick.kind === 'all_clients') {
        mergeAllClients = true
      } else if (recipientPick.kind === 'matter' && recipientPick.matterId) {
        caseContactId = recipientPick.matterId
      }
    }
    return {
      folder: folder,
      precedent_id: precedentId,
      case_contact_id: caseContactId,
      global_contact_id: null,
      precedent_merge_all_clients: mergeAllClients,
      attachment_file_ids: selectedAttachIds.slice(),
    }
  }

  async function syncPendingSend(token,caseId){
    await currentContext().bind(caseId||'')
    await sh().mirrorAuthToEventRuntimeAsync(token)
  }

  async function applyToMessage(){
    // Lock before the first await. The immutable snapshot owns every later read.
    if(contextBlocked||activeOperation||recovering||recoveryNeeded()||loadingCase)return
    const ctx=draftContext,token=sh().getToken();if(!ctx||!token)return
    const chosen=selectedCase?JSON.parse(JSON.stringify(selectedCase)):null,form=JSON.parse(JSON.stringify(values())),payload=JSON.parse(JSON.stringify(readFormPayload()))
    if(form.matterMode==='none'){recovering=true;updateOperationUi();try{await clearAssociation(ctx);showStatus('msg','',false);showStatus('ok','No Canary filing on send. Existing Outlook content is unchanged.',false)}catch(e){stateError(e)}finally{recovering=false;$('matter-mode').value='none';selectedCase=null;selectedAttachIds=[];recipientPick={kind:'none'};$('precedent').value='';updateMatterPickVisibility();updateOperationUi()}return}
    if(!chosen)return
    const previous=CanaryApplyOperation.read(ctx);if(previous&&['in_progress','review'].includes(previous.status)){showStatus('msg','Another Apply is running or needs review. Reopen Canary in the original draft.',true);return}if(alreadyApplied(ctx,previous,form))return
    const snapshot=CanaryApplyOperation.freeze({case:chosen,filingCaseId:automaticFilingAvailable()?String(chosen.id):'',caseLabel:sh().matterLabel(chosen),values:form,payload:payload,skipTo:isReplyCompose,user:ctx.owner,mailbox:String(Office.context.mailbox.userProfile.emailAddress||'')})
    const op=CanaryApplyOperation.begin(ctx,snapshot,()=>ctx===draftContext&&token===sh().getToken());activeOperation=op;applying=true;updateOperationUi();showStatus('msg','',false);showStatus('ok','Applying choices to this draft…',false)
    try{
      await op.start();const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),30000);let response
      try{response=await fetch(sh().apiRoot()+'/mail-plugin/cases/'+encodeURIComponent(chosen.id)+'/compose-bundle',{method:'POST',headers:sh().jsonAuthHeaders(token),body:JSON.stringify(snapshot.payload),signal:controller.signal})}finally{clearTimeout(timer)}
      const bundle=await response.json();if(!response.ok||!bundle)throw new Error('The selected content could not be prepared.')
      await op.guard()
      if(snapshot.payload.precedent_id&&chosen.matter_description){bundle.subject=String(chosen.matter_description);bundle.matter_description=String(chosen.matter_description);bundle.precedent_id=snapshot.payload.precedent_id}
      const count=await applyApi().applyComposeBundle(bundle,{item:ctx.item,skipTo:snapshot.skipTo,operation:op})
      await op.complete();await sh().mirrorAuthToEventRuntimeAsync(token)
      showStatus('ok','Apply completed. '+count+' attachment(s) added. '+filingStatus(snapshot.caseLabel),false);await currentRecipients()
    }catch(e){await op.fail();if(ctx===draftContext){showStatus('ok','',false);showStatus('msg',e.canaryUserMessage||('Apply did not complete. '+op.description()),true)}}
    finally{await op.finish();if(activeOperation===op)activeOperation=null;applying=!!activeOperation;if(ctx===draftContext){updateMatterPickVisibility();updateOperationUi();($('msg').textContent?$('msg'):$('ok')).scrollIntoView({block:'nearest'})}}
  }

  async function verifyFocusedDraft(){
    if(verifyingFocus||contextBlocked||activeOperation||recovering||!draftContext)return
    const ctx=draftContext;verifyingFocus=true
    try{const result=await ctx.refresh();if(ctx!==draftContext)return;if(result.changed){contextBlocked=true;showStatus('ok','',false);showStatus('msg','Another editor changed this saved draft. No Outlook content or custom properties were saved by this refresh. Close this editor without saving stale content and reopen the latest draft. Avoid opening one draft in two editors.',true);updateOperationUi()}}
    catch(e){if(ctx===draftContext){contextBlocked=true;stateError(e);updateOperationUi()}}finally{verifyingFocus=false}
  }

  async function refreshAuthAndCases(){
    if(activeOperation)activeOperation.cancel();activeOperation=null;recovering=false
    contextBlocked=false;const generation=++paneGeneration;++selectionGeneration
    if(draftContext)draftContext.close();draftContext=null
    allCases=[];selectedCase=null;selectedAttachIds=[];caseFiles=[];caseContacts=[];precedents=[];recipientPick={kind:'none'};loadingCase=false;applying=false
    $('matter-mode').value='pick';$('folder').innerHTML='<option value="">None (matter root)</option>';$('precedent').innerHTML='<option value="">(none)</option>'
    $('case-search').value='';$('recipient-pick').innerHTML='';setRecipientPick(recipientPick);updateAttachSummary();setCaseSelection('','');updateMatterPickVisibility();renderCaseResults()
    showStatus('msg','',false);showStatus('ok','',false);$('actual-recipients').textContent='';$('recipient-mismatch').textContent=''
    const token=sh().getToken();setAuthPanels(!!token);$('case-search').disabled=true;if(!token)return
    $('auth-status').textContent='Verifying this draft…'
    try{
      const me=await apiGet(token,'/auth/me'), item=Office.context.mailbox.item
      if(!item||!item.subject||typeof item.subject.setAsync!=='function')throw new Error('Open Canary from this message’s current compose window.')
      const type=await applyApi().getComposeTypeAsync(item)
      if(generation!==paneGeneration||token!==sh().getToken())return
      isReplyCompose=type==='reply'||type==='forward';updateComposeKindUi()
      draftContext=await CanaryDraftState.open(item,CanaryDraftState.scope(me),type||'newMail',()=>generation===paneGeneration&&token===sh().getToken())
      const ctx=draftContext,authoritative=ctx.serverState();if(authoritative&&['running','review'].includes(authoritative.status)&&!CanaryApplyOperation.read(ctx)){localStorage.setItem('canary34_operation:'+ctx.owner+':'+ctx.nonce,JSON.stringify({status:'review',caseId:(authoritative.choices||{}).caseId||'',steps:[],choices:authoritative.choices||{}}))}allCases=await apiGet(token,'/cases');await ctx.assertCurrent()
      $('auth-status').textContent='Signed in as '+me.email+' · this draft only';await sh().persistTokenAsync(token)
      if(!recoveryNeeded())await restoreComposeDraft()
      // Only the explicit CMS handoff token on this item can initialize a matter.
      if(!selectedCase&&!recoveryNeeded()){const subject=await CanaryDraftState.call(item.subject,'getAsync'),parsed=applyApi().parseSubjectCaseToken(subject)
        if(parsed.caseId){const c=allCases.find(x=>String(x.id)===parsed.caseId);if(c){await selectCase(c);showStatus('ok','Matter suggested by this handoff. Review this draft and Apply to confirm.',false)}}}
      await currentRecipients();updateMatterPickVisibility();updateOperationUi();renderCaseResults()
      if(item.addHandlerAsync&&Office.EventType.RecipientsChanged)item.addHandlerAsync(Office.EventType.RecipientsChanged,()=>{if(ctx===draftContext)void currentRecipients()})
    }catch(e){if(generation===paneGeneration){if(draftContext)draftContext.close();draftContext=null;stateError(e);updateMatterPickVisibility()}}
  }

  async function detectComposeKind() {
    try {
      const item = Office.context.mailbox.item
      if (!item) return
      const ct = await applyApi().getComposeTypeAsync(item)
      isReplyCompose = ct === 'reply' || ct === 'forward'
      if (!isReplyCompose) {
        showStatus('ok', '', false)
      }
      updateComposeKindUi()
    } catch (_) {
      isReplyCompose = false
    }
  }

  Office.onReady(function () {
    if(!automaticFilingAvailable()){
      $('send-capability').hidden=false
      $('send-capability').textContent='Manual filing mode: prepare your message here, then file the sent copy from Sent Items. Automatic filing and on-send checks are unavailable in this mode.'
      document.querySelector('#matter-mode option[value="none"]').textContent='None — clear the filing association'
    }

    globalThis.canarySendUploadStatus = function (ok, msg) {
      if (ok) {
        showStatus('ok', msg, false)
      } else {
        showStatus('msg', msg, true)
      }
    }

    const signIn = $('btn-sign-in')
    if (signIn) signIn.onclick = function () {
      void connectToCanary()
    }
    $('btn-refresh-filing').onclick = function () {
      void (async function(){
        if(activeOperation||recovering||applying)return
        const ctx=draftContext;if(!ctx){showStatus('msg','Sign in to Canary, then reopen this draft’s pane to refresh its filing sign-in.',true);return}
        try{
          await ctx.assertCurrent();const verified=await ctx.server('state')
          if(verified.status!=='complete'||!verified.case_id)throw new Error('This draft has no confirmed filing association. Select a matter and Apply first.')
          await ctx.bind(verified.case_id);await ctx.saveContent();await sh().persistTokenAsync(sh().getToken())
          showStatus('ok','Filing sign-in refreshed. Recipients, subject, body and attachments were not changed. You can close this pane and send.',false)
        }catch(e){stateError(e)}
      })()
    }
    $('btn-logout').onclick = function () {
      void (async function () {
        try {
          await sh().persistTokenAsync('')
          selectedCase = null
          await refreshAuthAndCases()
        } catch (e) {
          showStatus('msg', e && e.message ? String(e.message) : 'Could not sign out.', true)
        }
      })()
    }
    const matterMode = $('matter-mode')
    if (matterMode) {
      matterMode.onchange = function () {
        if(rejectEdit())return
        if(matterMode.value==='none'){void applyToMessage();return}
        ++selectionGeneration
        selectedAttachIds=[];recipientPick={kind:'none'};setRecipientPick(recipientPick);updateAttachSummary();if(draftContext)void saveComposeDraft().catch(stateError)
        updateMatterPickVisibility()
        if (matterMode.value === 'pick' && $('case-search')) {
          $('case-search').focus()
        }
      }
    }
    const searchInput = $('case-search')
    if (searchInput) {
      searchInput.addEventListener('input', function () {
        renderCaseResults()
      })
    }
    $('btn-apply').onclick = function () {
      void applyToMessage().catch(stateError)
    }
    const attachBtn = $('btn-attach-from-file')
    if (attachBtn) {
      attachBtn.onclick = function () {
        openAttachPicker()
      }
    }

    for(const id of ['folder','precedent'])$(id).addEventListener('change',()=>{if(rejectEdit())return;void saveComposeDraft().then(updateOperationUi).catch(stateError)})
    if(Office.context.mailbox.addHandlerAsync&&Office.EventType.ItemChanged)Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged,()=>{void refreshAuthAndCases()})
    window.addEventListener('storage',e=>{if(e.key==='canary_outlook_addin_jwt'||e.key==='canary33_auth_epoch')void refreshAuthAndCases()})
    window.addEventListener('focus',()=>{void verifyFocusedDraft()})
    window.addEventListener('canary-apply-progress',e=>{if(activeOperation)showStatus('ok',e.detail,false)})
    $('recover-file').onclick=()=>{void recoverApply(true)};$('recover-none').onclick=()=>{void recoverApply(false)}
    window.addEventListener('pagehide',()=>{if(activeOperation)activeOperation.cancel();if(draftContext)draftContext.close()})
    setInterval(()=>{if(draftContext&&draftContext.item!==Office.context.mailbox.item){if(activeOperation)activeOperation.cancel();void refreshAuthAndCases()}},500)
    void refreshAuthAndCases()
  })
})()

;(function(){function badge(){var e=document.createElement('small');e.id='canary-runtime-build';e.textContent='Canary runtime 1.0.38.0';e.style.cssText='display:block;padding:8px;color:#52665b;font-size:11px';document.body.appendChild(e)}if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',badge);else badge()})();
