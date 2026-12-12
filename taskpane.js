/*
 * Complemento Inkora para Word, Excel y Outlook (Microsoft 365).
 * 1. Toma el documento (Word: ya en PDF; Excel: el libro; Outlook: el adjunto elegido).
 * 2. Lo sube a OneDrive, a la carpeta Inkora/Bandeja, con la cuenta con la que usas Office
 *    (autenticación anidada de Office con MSAL: no hay contraseñas ni secretos aquí).
 * 3. Abre Inkora con un enlace inkora://abrir?id=…&modo=firmar|rellenar.
 *    Si el enlace no se abre, el documento sigue en la Bandeja de Office de Inkora.
 */
;(function () {
  'use strict'
  var CFG = window.INKORA_CONFIG || {}
  var GRAPH = 'https://graph.microsoft.com/v1.0'
  var SIMPLE_MAX = 4 * 1024 * 1024
  var CHUNK = 320 * 1024 * 12
  var OPENABLE = /\.(pdf|docx?|xlsx?|pptx?)$/i

  // ---------- textos ----------
  var TEXTS = {
    es: {
      thisDoc: 'Este documento', word: 'Se enviará como PDF.', excel: 'Microsoft lo convertirá a PDF al abrirlo en Inkora.',
      attachments: 'Adjuntos de este correo', noAttachments: 'Este correo no tiene adjuntos PDF, Word ni Excel.',
      sign: 'Firmar en Inkora', fill: 'Rellenar en Inkora', view: 'Abrir en Inkora',
      stepRead: 'Leyendo el documento', stepUpload: 'Subiendo a tu OneDrive (Inkora/Bandeja)', stepOpen: 'Abriendo Inkora',
      done: 'Listo. Si Inkora no se ha abierto, pulsa el botón o abre Inkora y entra en «Bandeja de Office».',
      openAgain: 'Abrir Inkora', error: 'No se pudo enviar:', noClientId: 'Falta el Id. de aplicación en config.js.',
      foot: 'Los documentos se guardan en tu OneDrive, en Inkora/Bandeja. Inkora no ve tu contraseña.',
      untitledWord: 'Documento de Word', untitledExcel: 'Libro de Excel', unsupported: 'Abre un documento de Word, un libro de Excel o un correo de Outlook.',
    },
    en: {
      thisDoc: 'This document', word: 'It will be sent as a PDF.', excel: 'Microsoft converts it to PDF when Inkora opens it.',
      attachments: 'Attachments in this email', noAttachments: 'This email has no PDF, Word or Excel attachments.',
      sign: 'Sign in Inkora', fill: 'Fill in Inkora', view: 'Open in Inkora',
      stepRead: 'Reading the document', stepUpload: 'Uploading to your OneDrive (Inkora/Bandeja)', stepOpen: 'Opening Inkora',
      done: "Done. If Inkora didn't open, press the button or open Inkora and go to “Office inbox”.",
      openAgain: 'Open Inkora', error: "Couldn't send:", noClientId: 'The application ID is missing in config.js.',
      foot: 'Documents are saved in your OneDrive, in Inkora/Bandeja. Inkora never sees your password.',
      untitledWord: 'Word document', untitledExcel: 'Excel workbook', unsupported: 'Open a Word document, an Excel workbook or an Outlook email.',
    },
    fr: {
      thisDoc: 'Ce document', word: 'Il sera envoyé en PDF.', excel: "Microsoft le convertit en PDF à l'ouverture dans Inkora.",
      attachments: 'Pièces jointes de ce courriel', noAttachments: "Ce courriel n'a pas de pièce jointe PDF, Word ou Excel.",
      sign: 'Signer dans Inkora', fill: 'Remplir dans Inkora', view: 'Ouvrir dans Inkora',
      stepRead: 'Lecture du document', stepUpload: 'Envoi vers votre OneDrive (Inkora/Bandeja)', stepOpen: "Ouverture d'Inkora",
      done: "Terminé. Si Inkora ne s'est pas ouvert, cliquez sur le bouton ou ouvrez Inkora puis « Boîte Office ».",
      openAgain: 'Ouvrir Inkora', error: "Échec de l'envoi :", noClientId: "L'ID d'application manque dans config.js.",
      foot: 'Les documents sont enregistrés dans votre OneDrive, dans Inkora/Bandeja. Inkora ne voit jamais votre mot de passe.',
      untitledWord: 'Document Word', untitledExcel: 'Classeur Excel', unsupported: 'Ouvrez un document Word, un classeur Excel ou un courriel Outlook.',
    },
    nl: {
      thisDoc: 'Dit document', word: 'Het wordt als pdf verstuurd.', excel: 'Microsoft zet het om naar pdf wanneer Inkora het opent.',
      attachments: 'Bijlagen van deze e-mail', noAttachments: 'Deze e-mail heeft geen pdf-, Word- of Excel-bijlagen.',
      sign: 'Ondertekenen in Inkora', fill: 'Invullen in Inkora', view: 'Openen in Inkora',
      stepRead: 'Document lezen', stepUpload: 'Uploaden naar je OneDrive (Inkora/Bandeja)', stepOpen: 'Inkora openen',
      done: 'Klaar. Is Inkora niet geopend? Klik op de knop of open Inkora en ga naar ‘Office-inbox’.',
      openAgain: 'Inkora openen', error: 'Versturen mislukt:', noClientId: 'De toepassings-id ontbreekt in config.js.',
      foot: 'Documenten worden opgeslagen in je OneDrive, in Inkora/Bandeja. Inkora ziet je wachtwoord nooit.',
      untitledWord: 'Word-document', untitledExcel: 'Excel-werkmap', unsupported: 'Open een Word-document, een Excel-werkmap of een Outlook-e-mail.',
    },
    de: {
      thisDoc: 'Dieses Dokument', word: 'Es wird als PDF gesendet.', excel: 'Microsoft wandelt es beim Öffnen in Inkora in PDF um.',
      attachments: 'Anhänge dieser E-Mail', noAttachments: 'Diese E-Mail hat keine PDF-, Word- oder Excel-Anhänge.',
      sign: 'In Inkora unterschreiben', fill: 'In Inkora ausfüllen', view: 'In Inkora öffnen',
      stepRead: 'Dokument wird gelesen', stepUpload: 'Hochladen in Ihr OneDrive (Inkora/Bandeja)', stepOpen: 'Inkora wird geöffnet',
      done: 'Fertig. Falls Inkora sich nicht geöffnet hat, klicken Sie auf die Schaltfläche oder öffnen Sie Inkora > „Office-Eingang“.',
      openAgain: 'Inkora öffnen', error: 'Senden fehlgeschlagen:', noClientId: 'Die Anwendungs-ID fehlt in config.js.',
      foot: 'Dokumente werden in Ihrem OneDrive unter Inkora/Bandeja gespeichert. Inkora sieht Ihr Passwort nie.',
      untitledWord: 'Word-Dokument', untitledExcel: 'Excel-Arbeitsmappe', unsupported: 'Öffnen Sie ein Word-Dokument, eine Excel-Arbeitsmappe oder eine Outlook-E-Mail.',
    },
  }
  var T = TEXTS.es

  // ---------- utilidades ----------
  function el(tag, attrs, children) {
    var n = document.createElement(tag)
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === 'text') n.textContent = attrs[k]
      else if (k === 'class') n.className = attrs[k]
      else if (k.slice(0, 2) === 'on') n.addEventListener(k.slice(2), attrs[k])
      else n.setAttribute(k, attrs[k])
    })
    ;(children || []).forEach(function (c) { if (c) n.appendChild(c) })
    return n
  }
  function ext(name) { var m = /\.([a-z0-9]+)$/i.exec(name || ''); return m ? m[1].toLowerCase() : '' }
  function docCard(name) {
    return el('div', { class: 'doc' }, [el('span', { class: 'ext ' + ext(name), text: ext(name).toUpperCase() || '?' }), el('span', { class: 'name', text: name })])
  }
  function baseName(url, fallback) {
    var last = decodeURIComponent(String(url || '').split(/[\\/]/).pop() || '').replace(/\?.*$/, '')
    return last.replace(/\.[^.]+$/, '') || fallback
  }
  function safeName(name) { return name.replace(/[\\/:*?"<>|#%]/g, '_').trim() || 'documento' }
  function promisify(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (r) { r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error) })
    })
  }
  function fromBase64(b64) {
    var bin = atob(b64), out = new Uint8Array(bin.length)
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
    return out
  }

  // ---------- leer el documento ----------
  function readWholeFile(type) {
    return promisify(function (cb) { Office.context.document.getFileAsync(type, { sliceSize: SIMPLE_MAX }, cb) }).then(function (file) {
      var parts = [], total = 0
      function next(i) {
        if (i >= file.sliceCount) {
          file.closeAsync()
          var out = new Uint8Array(total), off = 0
          parts.forEach(function (p) { out.set(p, off); off += p.length })
          return out
        }
        return promisify(function (cb) { file.getSliceAsync(i, cb) }).then(function (slice) {
          var bytes = new Uint8Array(slice.data)
          parts.push(bytes)
          total += bytes.length
          return next(i + 1)
        })
      }
      return next(0).catch(function (e) { file.closeAsync(); throw e })
    })
  }

  // ---------- cuenta y OneDrive ----------
  var pca = null
  function token() {
    if (!CFG.clientId || !/^[0-9a-f-]{36}$/i.test(CFG.clientId)) return Promise.reject(new Error(T.noClientId))
    var req = { scopes: ['Files.ReadWrite'] }
    var ready = pca ? Promise.resolve(pca) : msal.createNestablePublicClientApplication({
      auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/common', redirectUri: location.origin + location.pathname },
    }).then(function (p) { pca = p; return p })
    return ready.then(function (p) {
      return p.acquireTokenSilent(req).catch(function () { return p.acquireTokenPopup(req) })
    }).then(function (r) { return r.accessToken })
  }

  function graphError(res) {
    return res.json().catch(function () { return {} }).then(function (b) {
      throw new Error('Microsoft Graph ' + res.status + ': ' + ((b.error && b.error.message) || ''))
    })
  }

  function upload(bytes, name) {
    var folder = (CFG.inboxPath || 'Inkora/Bandeja').split('/').map(encodeURIComponent).join('/')
    var path = GRAPH + '/me/drive/root:/' + folder + '/' + encodeURIComponent(name) + ':'
    return token().then(function (tk) {
      if (bytes.length <= SIMPLE_MAX) {
        return fetch(path + '/content?@microsoft.graph.conflictBehavior=rename', {
          method: 'PUT', headers: { Authorization: 'Bearer ' + tk, 'Content-Type': 'application/octet-stream' }, body: bytes,
        }).then(function (r) { return r.ok ? r.json() : graphError(r) })
      }
      return fetch(path + '/createUploadSession', {
        method: 'POST', headers: { Authorization: 'Bearer ' + tk, 'Content-Type': 'application/json' },
        body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }),
      }).then(function (r) { return r.ok ? r.json() : graphError(r) }).then(function (s) {
        function put(from) {
          var to = Math.min(from + CHUNK, bytes.length)
          return fetch(s.uploadUrl, {
            method: 'PUT', headers: { 'Content-Range': 'bytes ' + from + '-' + (to - 1) + '/' + bytes.length }, body: bytes.slice(from, to),
          }).then(function (r) {
            if (!r.ok) return graphError(r)
            return to < bytes.length ? put(to) : r.json()
          })
        }
        return put(0)
      })
    })
  }

  // ---------- abrir Inkora ----------
  function inkoraLink(id, mode) { return 'inkora://abrir?id=' + encodeURIComponent(id) + '&modo=' + mode }
  function launch(link) {
    // En Office de escritorio el panel puede bloquear esquemas propios: se prueba y,
    // si no funciona, queda el botón y la Bandeja de Office en Inkora.
    try {
      var a = el('a', { href: link, style: 'display:none' })
      document.body.appendChild(a)
      a.click()
      a.remove()
    } catch (e) { /* queda el botón */ }
  }

  // ---------- interfaz ----------
  var app, statusBox
  function setStatus(steps, now, extra, kind) {
    statusBox.className = 'status' + (kind ? ' ' + kind : '')
    statusBox.innerHTML = ''
    if (steps) {
      statusBox.appendChild(el('ol', { class: 'steps' }, steps.map(function (s, i) {
        return el('li', { class: i < now ? 'done' : i === now ? 'now' : '', text: (i < now ? '✓ ' : '') + s })
      })))
    }
    ;(extra || []).forEach(function (n) { statusBox.appendChild(n) })
    statusBox.hidden = false
  }

  function send(getFile, mode, buttons) {
    var steps = [T.stepRead, T.stepUpload, T.stepOpen]
    buttons.forEach(function (b) { b.disabled = true })
    setStatus(steps, 0)
    getFile().then(function (f) {
      setStatus(steps, 1)
      return upload(f.bytes, f.name)
    }).then(function (item) {
      var link = inkoraLink(item.id, mode)
      setStatus(steps, 2)
      launch(link)
      setTimeout(function () {
        setStatus(steps, 3, [el('p', { class: 'muted', text: T.done }), el('a', { class: 'btn secondary', href: link, text: T.openAgain })], 'ok')
      }, 600)
    }).catch(function (e) {
      setStatus(null, 0, [el('p', { text: T.error + ' ' + ((e && e.message) || e) })], 'err')
    }).then(function () {
      buttons.forEach(function (b) { b.disabled = false })
    })
  }

  function actionButtons(getFile, allowFill) {
    var sign = el('button', { class: 'primary', text: '✍️ ' + T.sign })
    var fill = el('button', { class: 'secondary', text: '📝 ' + T.fill })
    var all = allowFill ? [sign, fill] : [sign]
    sign.addEventListener('click', function () { send(getFile, 'firmar', all) })
    fill.addEventListener('click', function () { send(getFile, 'rellenar', all) })
    return el('div', { class: 'actions' }, all)
  }

  function renderWord() {
    var name = safeName(baseName(Office.context.document.url, T.untitledWord)) + '.pdf'
    app.append(el('h2', { text: T.thisDoc }), docCard(name), el('p', { class: 'muted', text: T.word }),
      actionButtons(function () {
        return readWholeFile(Office.FileType.Pdf).then(function (bytes) { return { bytes: bytes, name: name } })
      }, true))
  }

  function renderExcel() {
    var name = safeName(baseName(Office.context.document.url, T.untitledExcel)) + '.xlsx'
    app.append(el('h2', { text: T.thisDoc }), docCard(name), el('p', { class: 'muted', text: T.excel }),
      actionButtons(function () {
        return readWholeFile(Office.FileType.Compressed).then(function (bytes) { return { bytes: bytes, name: name } })
      }, true))
  }

  function renderOutlook() {
    var item = Office.context.mailbox.item
    var atts = (item.attachments || []).filter(function (a) { return OPENABLE.test(a.name) })
    app.append(el('h2', { text: T.attachments }))
    if (!atts.length) { app.append(el('p', { class: 'empty', text: T.noAttachments })); return }
    var chosen = atts[0]
    app.append(el('div', { class: 'list', role: 'radiogroup' }, atts.map(function (a, i) {
      var input = el('input', { type: 'radio', name: 'att', value: a.id })
      if (i === 0) input.checked = true
      input.addEventListener('change', function () { chosen = a })
      return el('label', {}, [input, docCard(a.name)])
    })))
    app.append(actionButtons(function () {
      return promisify(function (cb) { item.getAttachmentContentAsync(chosen.id, cb) }).then(function (c) {
        if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) throw new Error(chosen.name)
        return { bytes: fromBase64(c.content), name: safeName(chosen.name) }
      })
    }, true))
  }

  Office.onReady(function (info) {
    var lang = String((Office.context && Office.context.displayLanguage) || navigator.language || 'es').slice(0, 2).toLowerCase()
    T = TEXTS[lang] || TEXTS.en
    document.documentElement.lang = lang
    app = document.getElementById('app')
    app.innerHTML = ''
    if (info.host === Office.HostType.Word) renderWord()
    else if (info.host === Office.HostType.Excel) renderExcel()
    else if (info.host === Office.HostType.Outlook) renderOutlook()
    else app.append(el('p', { class: 'empty', text: T.unsupported }))
    statusBox = el('div', { class: 'status', hidden: '' })
    app.append(statusBox)
    document.getElementById('foot').textContent = T.foot
  })
})()
