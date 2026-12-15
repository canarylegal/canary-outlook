/* global Office */
;(function () {
  'use strict'

  const sh = function () {
    return globalThis.canaryOutlookShared
  }
  const ui = function () {
    return globalThis.canaryOutlookAttachUi
  }
  let context=null, ticket='', initialIds=[]

  let caseId = ''
  let browseFolder = ''
  let caseFiles = []
  let selectedIds = []

  function $(id) {
    return document.getElementById(id)
  }

  function params() {
    try {
      return new URLSearchParams(String(window.location.search || ''))
    } catch (_) {
      return new URLSearchParams()
    }
  }

  function showErr(msg) {
    const el = $('err')
    if (!el) return
    el.style.display = msg ? 'block' : 'none'
    el.textContent = msg || ''
  }

  function updateFooter() {
    const line = $('selection-line')
    const btn = $('btn-done')
    const n = selectedIds.length
    const max = ui().MAX_ATTACH
    if (line) {
      line.textContent =
        n === 0
          ? 'Click files to select (up to ' + max + ').'
          : n + ' file' + (n === 1 ? '' : 's') + ' selected'
    }
    if (btn) btn.disabled = false
  }

  function normalizeCaseFiles(body) {
    if (Array.isArray(body)) return body
    if (body && Array.isArray(body.files)) return body.files
    return []
  }

  function renderList() {
    const root = $('picker-root')
    if (!root || !ui()) return
    const term=String($('file-search').value||'').trim().toLocaleLowerCase();const matching=caseFiles.filter(f=>!term||(String(f.original_filename||'')+' '+String(f.id||'')).toLocaleLowerCase().includes(term));$('file-search-count').textContent=matching.length+' matching file(s)';
    ui().renderAttachPicker(root, {
      files: matching,
      selectedIds: selectedIds,
      browseFolder: browseFolder,
      onBrowseFolder: function (path) {
        browseFolder = path
        renderList()
      },
      onSelectionChange: function (ids) {
        selectedIds = ids
        updateFooter()
      },
      onStatus: function (text, isErr) {
        if (isErr) showErr(text)
        else showErr('')
      },
    })
  }

  async function returnToComposePane(cancel){
    try{await context.assertCurrent();await context.finishPicker(ticket,selectedIds,!!cancel);window.location.href='./compose-pane.html?v=1.0.38.0'+(new URLSearchParams(window.location.search).get('sendEvents')==='unavailable'?'&sendEvents=unavailable':'')}catch(e){showErr(e.message)}
  }

  async function loadFiles() {
    const token = sh().getToken()
    if (!token) throw new Error('Sign in via Compose from matter first.')
    const body = await fetch(sh().apiRoot() + '/cases/' + encodeURIComponent(caseId) + '/files', {
      headers: sh().authHeaders(token),
    }).then(async function (res) {
      const data = await res.json().catch(function () {
        return null
      })
      if (!res.ok) throw new Error('Could not load matter files.')
      return data
    })
    caseFiles = normalizeCaseFiles(body)
    const matterLine = $('matter-line')
    if (matterLine) {
      matterLine.textContent =
        caseFiles.length === 0
          ? 'No files in this matter'
          : caseFiles.length + ' file' + (caseFiles.length === 1 ? '' : 's') + ' in matter'
    }
  }

  Office.onReady(function(){
    $('file-search').addEventListener('input',renderList);$('btn-done').disabled=true
    $('btn-cancel').onclick=()=>{if(context)void returnToComposePane(true);else window.location.href='./compose-pane.html?v=1.0.38.0'+(new URLSearchParams(window.location.search).get('sendEvents')==='unavailable'?'&sendEvents=unavailable':'')}
    $('btn-done').onclick=()=>{void returnToComposePane(false)}
    void(async()=>{try{
      const token=sh().getToken();if(!token)throw new Error('Sign in again from the compose pane.')
      const me=await fetch(sh().apiRoot()+'/auth/me',{headers:sh().authHeaders(token)}).then(r=>{if(!r.ok)throw new Error('Sign-in expired');return r.json()})
      const item=Office.context.mailbox.item, type=await globalThis.canaryOutlookApplyCompose.getComposeTypeAsync(item)
      context=await CanaryDraftState.open(item,CanaryDraftState.scope(me),type||'newMail',()=>token===sh().getToken())
      const p=params(),state=context.get();ticket=p.get('ticket')||''
      if(p.get('draft')!==context.nonce||!state.picker||state.picker.ticket!==ticket||state.picker.expires<Date.now())throw new Error('This picker does not belong to the current draft. Return to Canary and reopen it.')
      caseId=state.values.caseId;if(!caseId)throw new Error('Select a matter in this draft first.')
      initialIds=(state.values.attachIds||[]).slice();selectedIds=initialIds.slice()
      await loadFiles();await context.assertCurrent();renderList();updateFooter()
    }catch(e){context=null;showErr(e.message);$('btn-done').disabled=true}})()
  })
})()

;(function(){function badge(){var e=document.createElement('small');e.id='canary-runtime-build';e.textContent='Canary runtime 1.0.38.0';e.style.cssText='display:block;padding:8px;color:#52665b;font-size:11px';document.body.appendChild(e)}if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',badge);else badge()})();
