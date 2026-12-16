/* Complément Outlook A.I.R « Vérifier le prix » (logique du panneau, sans données) */
(function () {
  'use strict';
  var mailBox = document.getElementById('mail'), go = document.getElementById('go'), hint = document.getElementById('hint');
  var params = new URLSearchParams(location.search);
  var artifact = (params.get('a') || '').trim();
  var info = null;

  function show(subject, from, date) {
    mailBox.textContent = '';
    var b = document.createElement('b'); b.textContent = subject || '(sans objet)';
    var s = document.createElement('span'); s.textContent = [from, date ? new Date(date).toLocaleDateString('fr-FR', { day: '2-digit', month: 'short' }) : ''].filter(Boolean).join(' · ');
    mailBox.appendChild(b); mailBox.appendChild(s);
  }
  function readItem() {
    var it = Office.context.mailbox && Office.context.mailbox.item;
    if (!it) { info = null; mailBox.innerHTML = '<b>Ouvrez un mail pour vérifier son prix.</b>'; go.disabled = true; return; }
    var from = it.from || it.sender || {};
    var d = it.dateTimeCreated instanceof Date ? it.dateTimeCreated.toISOString() : '';
    info = { s: it.subject || '', f: from.emailAddress || '', n: from.displayName || '', d: d };
    show(info.s, info.n || info.f, info.d);
    go.disabled = !/^[A-Za-z0-9_-]{6,64}$/.test(artifact);
    if (go.disabled) { hint.className = 'warn'; hint.textContent = 'Le complément est mal installé : l’adresse d’AIR Docs manque dans le manifeste.'; }
  }
  var TAG = 'AIR Prix', lastErr = '';
  function detail() { var d = document.getElementById('err'); d.textContent = lastErr ? 'Détail : ' + lastErr.slice(0, 300) : ''; }
  function link() {
    var p = new URLSearchParams({ outlook: '1', s: info.s.slice(0, 300), f: info.f.slice(0, 200), d: info.d });
    return 'https://claude.ai/artifact/' + encodeURIComponent(artifact) + '?' + p.toString();
  }
  // Marque le mail avec la catégorie « AIR Prix » (créée dans la liste des catégories si besoin)
  function tag(cb) {
    var over = false;
    function done(e) { if (over) return; over = true; clearTimeout(timer); cb(e); }
    var timer = setTimeout(function () { done('timeout'); }, 8000);
    try {
      var it = Office.context.mailbox.item;
      if (!it || !it.categories || !it.categories.addAsync) return done('old');
      it.categories.addAsync([TAG], function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) return done(null);
        var code = r.error && (r.error.code || r.error.name);
        lastErr = String((r.error && r.error.name) || '') + ' ' + String((r.error && r.error.code) || '') + ' ' + String((r.error && r.error.message) || '');
        if (/permission|access/i.test(String(code) + ' ' + (r.error && r.error.message))) return done('perm');
        var mc = Office.context.mailbox.masterCategories;
        if (!mc || !mc.addAsync) return done('master');
        try {
          mc.addAsync([{ displayName: TAG, color: Office.MailboxEnums.CategoryColor.Preset1 }], function (rm) {
            if (rm && rm.error) lastErr += ' | liste : ' + String(rm.error.name || '') + ' ' + String(rm.error.message || '');
            try { it.categories.addAsync([TAG], function (r2) { if (r2.error) lastErr += ' | 2e essai : ' + String(r2.error.name || '') + ' ' + String(r2.error.message || ''); done(r2.status === Office.AsyncResultStatus.Succeeded ? null : 'master'); }); } catch (e) { lastErr += ' | ' + e.message; done('master'); }
          });
        } catch (e) { lastErr += ' | liste : ' + e.message; done('master'); }
      });
    } catch (e) { lastErr = String(e && (e.message || e.name)); done('perm'); }
  }
  function openAir() {
    var url = link();
    try {
      if (Office.context.ui && Office.context.ui.openBrowserWindow) Office.context.ui.openBrowserWindow(url);
      else window.open(url, '_blank', 'noopener');
    } catch (e) { window.open(url, '_blank', 'noopener'); }
  }
  // bouton secondaire : ouvrir AIR Docs dans le navigateur (si l'app AIR Docs n'est pas ouverte)
  var web = document.createElement('button');
  web.textContent = 'Ouvrir AIR Docs dans le navigateur';
  web.style.cssText = 'background:#fff;color:#4c7d1c;border:1px solid #cfe5b3;padding:10px 14px;font-weight:600';
  go.parentNode.insertBefore(web, hint.nextSibling);
  function run(openBrowser) {
    if (!info || go.disabled) return;
    go.disabled = true; hint.className = ''; hint.textContent = 'Envoi à AIR Docs…';
    lastErr = '';
    tag(function (err) {
      go.disabled = false; detail();
      if (err === 'perm' || err === 'timeout') { hint.className = 'warn'; hint.innerHTML = '<b>Le complément doit être réinstallé</b> avec le nouveau fichier manifest.xml (il a besoin du droit de marquer le mail). Outlook › Applications › Gérer › retirez « A.I.R Price Checker », puis ajoutez le nouveau fichier.'; return; }
      if (err === 'master') { hint.className = 'warn'; hint.textContent = 'Outlook refuse de marquer ce mail avec la catégorie « AIR Prix ». Envoyez une capture de ce panneau à Claude.'; return; }
      if (err === 'old') { hint.className = 'warn'; hint.textContent = 'Cette version d’Outlook est trop ancienne pour ce bouton. Utilisez Outlook sur le web ou le nouvel Outlook.'; return; }
      if (openBrowser) openAir();
      go.textContent = '✓ Envoyé à AIR Docs';
      hint.className = 'step';
      hint.innerHTML = '<b>Passez sur AIR Docs</b> (votre app ou votre onglet) : le Price Checker de ce mail s’ouvre tout seul, en quelques secondes.';
    });
  }
  function fresh() { go.textContent = 'Envoyer à AIR Docs'; hint.className = ''; hint.textContent = 'Le mail est envoyé au Price Checker d’AIR Docs.'; }
  go.addEventListener('click', function () { run(false); });
  web.addEventListener('click', function () { run(true); });
  Office.onReady(function () {
    readItem(); fresh();
    run(false); // un seul clic dans Outlook : le mail est aussitôt envoyé à AIR Docs
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () { readItem(); fresh(); }); } catch (e) { }
  });
})();
