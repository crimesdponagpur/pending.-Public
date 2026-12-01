/* MCR • नवीन मुख्य पान (Command Desk) — v11
   जुने टाइल / आकडे काढून नवी मांडणी: मोठा "प्रलंबित" पॅनल + आज करायचे + या महिन्याचे + पो.स्टे.निहाय.
   मूळ portal() चालवून त्यातले इशारे (सर्व्हर, बॅकअप इ.) तसेच ठेवते; फक्त टाइल / आकडे बदलते. */
(function () {
  'use strict';
  if (typeof portal !== 'function') return;
  var portal0 = portal;

  function hmGo(k) {
    if (k === 'rp' || k === 'rpn' || k === 'rpp' || k === 'rpm' || k === 'rpo') { RP.top = k === 'rpp' ? 'pn' : k === 'rpm' ? 'rg' : k === 'rpo' ? 'ot' : 'nt'; return navTo('reports'); }
    if (k === 'pg') go('all', { type: '!AD' });
    else if (k === 'pm') go('all', { type: 'AD' });
    else if (k === 'pp') go('all', {});
    else if (k === 'dn') go('disp', { month: '1', type: '!AD' });
    else if (k === 'da') go('disp', { month: '1', type: 'AD' });
    else if (k === 'mc' || k === 'mca' || k === 'mcb') { NT.sf = k === 'mca' ? 'ok' : k === 'mcb' ? 'pend' : ''; navTo('nta'); }
    else if (k === 'nc' || k === 'na') { neDefSet(); NE.ad = k === 'na' ? 'm' : 'g'; NE.kind = ''; navTo('newe'); }
    else if (k === 'add') addMenu();
    else navTo(k);
  }

  function stat(label, val, key, tone) {
    return '<button class="hm-st' + (tone ? ' ' + tone : '') + '" data-hm="' + key + '"><span>' + label + '</span><b>' + val + '</b></button>';
  }

  function build() {
    var main = $('main'), root = main && main.firstElementChild; if (!root || root.querySelector('.hm')) return;
    var R = scopeRows().filter(function (o) { return !o.del && inSec(o, 'all') && !o.ad; });
    var ad = scopeRows().filter(function (o) { return !o.del && inSec(o, 'all') && o.ad; }).length;
    var P = ['-3', '3-6', '6-12', '12+'], C = { '12+': 'a4', '6-12': 'a3', '3-6': 'a2', '-3': 'a1' }, pc = {};
    P.forEach(function (p) { pc[p] = R.filter(function (o) { return o.per === p; }).length; });
    var tot = R.length || 1, cy = D.today.slice(0, 4), cur = R.filter(function (o) { return String(o.year) === cy; }).length;
    var ym = rptYm(), all = scopeRows().filter(function (o) { return !o.del; });
    var dmL = all.filter(thisMonth), dmC = dmL.filter(function (o) { return !o.ad; }).length;
    var neL = all.filter(function (o) { var e = entryDate(o); return e && String(o.date).slice(0, 7) === ym; }), neC = neL.filter(function (o) { return !o.ad; }).length;
    var mcL = NT.d && NT.list ? NT.list : null, mcPe = mcL ? mcL.filter(function (it) { return !it.ok; }).length : 0;
    var sc = can('all') ? 'सर्व पो.स्टे.' : esc(psName(D.ps)) + ' पो.स्टे.';

    /* आज करायचे: मूळ यादीतून */
    var todo = [];
    qa(root, '.nt-todo button').forEach(function (b) {
      var s = b.querySelector('span'); todo.push({ k: b.dataset.pt, t: s ? (s.querySelector('b') || s).textContent : '', s: s && s.querySelector('small') ? s.querySelector('small').textContent : '', w: /warn/.test(b.className) });
    });

    var h = '<div class="hm">' +
      '<section class="hm-hero"><div class="hm-hl"><span class="hm-eye">' + longDate(D.today) + ' • ' + sc + '</span><h2>' + greet() + ', ' + esc(D.user.name) + '</h2></div>' +
      '<div class="hm-big"><div><span class="hm-lab">एकूण प्रलंबित गुन्हे</span><b>' + nf(R.length) + '</b></div>' +
      '<div class="hm-mini"><button data-hm="pg"><span>चालू वर्ष</span><b>' + nf(cur) + '</b></button><button data-hm="pg"><span>जुने वर्ष</span><b>' + nf(R.length - cur) + '</b></button><button data-hm="pm"><span>मर्ग</span><b>' + nf(ad) + '</b></button></div></div>' +
      '<div class="hm-bar">' + P.map(function (p) { return '<i class="' + C[p] + '" style="flex:' + Math.max(pc[p], 0.4) + '"></i>'; }).join('') + '</div>' +
      '<div class="hm-bands">' + P.map(function (p) { return '<button class="' + C[p] + '" data-v9="per:' + p + '"><span>' + esc(PER_MR[p]) + '</span><b>' + nf(pc[p]) + '</b><em>' + Math.round(pc[p] * 100 / tot) + '%</em></button>'; }).join('') + '</div></section>' +

      '<aside class="hm-side">' +
      '<div class="hm-qa">' + (can('w') ? '<button class="gold" data-hm="add">' + ic('plus') + '<span>नवीन गुन्हा / निपटारा</span></button>' : '') +
      '<button data-hm="pp">' + ic('list') + '<span>प्रलंबित यादी</span></button><button data-hm="rpn">' + ic('chart') + '<span>अहवाल</span></button><button data-hm="nta">' + ic('filecheck') + '<span>मंजुरी</span></button></div>' +
      '<div class="hm-card"><h3>या महिन्याचे • ' + esc(ntMonL(ym)) + '</h3><div class="hm-sts">' +
      stat('नवीन दाखल', nf(neC), 'nc', '') + stat('निपटारा', nf(dmC), 'dn', 'ok') + stat('मंजुरी बाकी', mcL ? nf(mcPe) : '…', 'mcb', mcPe ? 'warn' : '') + '</div></div>' +
      '<div class="hm-card"><h3>आज करायचे</h3>' + (todo.length ? '<div class="hm-todo">' + todo.map(function (t) { return '<button class="' + (t.w ? 'warn' : '') + '" data-hm="' + t.k + '"><span><b>' + esc(t.t) + '</b>' + (t.s ? '<small>' + esc(t.s) + '</small>' : '') + '</span>' + ic('chev', 's') + '</button>'; }).join('') + '</div>' : '<p class="hm-none">सध्या काही बाकी नाही ✓</p>') + '</div>' +
      '</aside>';

    var pss = (D.psList || []).filter(function (p) { return R.some(function (o) { return o.ps === p; }); });
    if (pss.length > 1) h += '<section class="hm-ps"><h3>पो.स्टे.निहाय प्रलंबित</h3><div class="hm-pst">' +
      pss.map(function (ps) {
        var r = R.filter(function (o) { return o.ps === ps; }), n = r.length || 1;
        return '<button data-v9="ps:' + ps + '"><div class="hm-pn"><b>' + esc(psName(ps)) + '</b><em>' + nf(r.length) + '</em></div><div class="hm-bar sm">' + P.map(function (p) { return '<i class="' + C[p] + '" style="flex:' + Math.max(r.filter(function (o) { return o.per === p; }).length, 0.3) + '"></i>'; }).join('') + '</div></button>';
      }).join('') + '</div></section>';
    h += '</div>';

    ['.hello', '#ntTiles', '.ord-hint', '.v9cc', '.nt-h3', '.nt-todo'].forEach(function (s) { qa(root, s).forEach(function (e) { e.remove(); }); });
    root.insertAdjacentHTML('beforeend', h);
    qa(root, '[data-hm]').forEach(function (b) { b.onclick = function () { snd && snd('tap'); hmGo(b.dataset.hm); }; });
    qa(root, '[data-v9]').forEach(function (b) { b.onclick = function (e) { e.stopPropagation(); var q = b.dataset.v9.split(':'), f = {}; f[q[0]] = q.slice(1).join(':'); go('all', f); }; });
  }

  portal = function () { portal0.apply(this, arguments); try { build(); } catch (e) { if (window.console) console.warn('home2', e); } };
})();
