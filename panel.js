/* PROCENZA panel: u Outlooku piše u mail koji se sastavlja;
   otvoren u pregledniku radi nad oglednim mailom desno. */
(function () {
  var uOutlooku = false;
  var $ = function (id) { return document.getElementById(id); };

  /* ---------- poruke ---------- */
  var tajmer;
  function poruka(tekst, greska) {
    var el = $('poruka');
    el.textContent = tekst;
    el.classList.toggle('greska', !!greska);
    el.classList.add('vidi');
    clearTimeout(tajmer);
    tajmer = setTimeout(function () { el.classList.remove('vidi'); }, greska ? 4200 : 1800);
  }

  /* ---------- Outlook ---------- */
  function item() { return Office.context.mailbox.item; }

  function provjeriHtml() {
    return new Promise(function (ok, ne) {
      item().body.getTypeAsync(function (r) {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return ok();
        if (r.value === Office.CoercionType.Html || r.value === 'html') return ok();
        ne(new Error('Mail je u običnom tekstu. Prebaci ga na HTML (Format → HTML), pa pokušaj ponovno.'));
      });
    });
  }

  function upisi(html) {
    return provjeriHtml().then(function () {
      return new Promise(function (ok, ne) {
        item().body.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
          r.status === Office.AsyncResultStatus.Succeeded ? ok() : ne(r.error);
        });
      });
    });
  }

  function oznaceno(vrsta) {
    return new Promise(function (ok, ne) {
      item().getSelectedDataAsync(vrsta, function (r) {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return ne(r.error);
        ok(r.value || { data: '' });
      });
    });
  }

  function oznacenoHtml() {
    return oznaceno(Office.CoercionType.Html).catch(function () {
      return oznaceno(Office.CoercionType.Text).then(function (v) {
        return { data: P.esc(v.data || '').replace(/\r?\n/g, '<br>'), sourceProperty: v.sourceProperty };
      });
    });
  }

  function cistiTekst(s) {
    var d = document.createElement('div');
    d.innerHTML = String(s || '');
    return (d.textContent || '').replace(/\s+/g, ' ').trim();
  }

  function jeLiUNaslovu(html) {
    return new Promise(function (ok) {
      var sel = cistiTekst(html);
      if (!item().subject || !item().subject.getAsync) return ok(false);
      item().subject.getAsync(function (r) {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return ok(false);
        var naslov = cistiTekst(r.value);
        ok(!!sel && naslov.indexOf(sel) !== -1);
      });
    });
  }

  function zaOznaceno(fn) {
    if (!uOutlooku) return demoZaOznaceno(fn);
    oznacenoHtml().then(function (v) {
      if (!v.data || !String(v.data).replace(/<[^>]*>|&nbsp;|\s/g, '')) throw new Error('Prvo označi tekst u mailu.');
      /* Outlook za Mac zna javiti „subject" i kad je tekst označen u tijelu maila.
         Zato vjerujemo tome samo ako se označeni tekst stvarno nalazi u naslovu. */
      if (v.sourceProperty !== 'subject') return upisi(fn(v.data));
      return jeLiUNaslovu(v.data).then(function (uNaslovu) {
        if (uNaslovu) throw new Error('Boje rade samo u tekstu maila, ne u naslovu.');
        return upisi(fn(v.data));
      });
    }).then(function () { poruka('Gotovo.'); }, function (e) { poruka((e && e.message) || 'Nije uspjelo.', true); });
  }

  function ubaci(html, naziv) {
    if (!uOutlooku) { demoUbaci(html); poruka(naziv + ': ubačeno.'); return; }
    upisi(html).then(function () { poruka(naziv + ': ubačeno.'); },
      function (e) { poruka((e && e.message) || 'Nije uspjelo. Klikni u tekst maila pa pokušaj ponovno.', true); });
  }

  function ocisti() {
    if (!uOutlooku) {
      var t = String(window.getSelection());
      if (!t) return poruka('Prvo označi tekst u mailu.', true);
      document.execCommand('insertText', false, t);
      return poruka('Oblikovanje uklonjeno.');
    }
    oznaceno(Office.CoercionType.Text).then(function (v) {
      if (!v.data) throw new Error('Prvo označi tekst u mailu.');
      return upisi(P.esc(v.data).replace(/\r?\n/g, '<br>'));
    }).then(function () { poruka('Oblikovanje uklonjeno.'); }, function (e) { poruka((e && e.message) || 'Nije uspjelo.', true); });
  }

  /* ---------- pregled u pregledniku ---------- */
  var demoRaspon = null;
  function uDemu(n) { var m = $('demo-mail'); return n && (n === m || m.contains(n)); }
  document.addEventListener('selectionchange', function () {
    var s = window.getSelection();
    if (s.rangeCount && uDemu(s.anchorNode)) demoRaspon = s.getRangeAt(0).cloneRange();
  });
  function vratiOdabir() {
    var m = $('demo-mail');
    var s = window.getSelection();
    if (s.rangeCount && uDemu(s.anchorNode)) demoRaspon = s.getRangeAt(0).cloneRange();
    m.focus();
    s.removeAllRanges();
    if (demoRaspon) s.addRange(demoRaspon);
    else { var r = document.createRange(); r.selectNodeContents(m); r.collapse(false); s.addRange(r); }
    return s;
  }
  function demoUbaci(html) { vratiOdabir(); document.execCommand('insertHTML', false, html); }
  function demoZaOznaceno(fn) {
    var s = vratiOdabir();
    if (!s.rangeCount || s.isCollapsed) return poruka('Prvo označi tekst u mailu.', true);
    var d = document.createElement('div');
    d.appendChild(s.getRangeAt(0).cloneContents());
    document.execCommand('insertHTML', false, fn(d.innerHTML));
    poruka('Gotovo.');
  }

  /* ---------- gradnja panela ---------- */
  function gumb(roditelj, klasa, html, naslov, akcija) {
    var b = document.createElement('button');
    b.type = 'button';
    b.className = klasa;
    b.innerHTML = html;
    if (naslov) b.title = naslov;
    /* ne kradi odabir iz maila */
    b.addEventListener('mousedown', function (e) { e.preventDefault(); });
    b.addEventListener('click', akcija);
    roditelj.appendChild(b);
    return b;
  }

  P.BOJE_TEKSTA.forEach(function (b) {
    gumb($('boje'), 'boja', '<i style="background:' + b.hex + '"></i>' + b.naziv, b.naziv + ' ' + b.hex,
      function () { zaOznaceno(function (h) { return P.obojiTekst(h, b.hex); }); });
  });

  ['kriticno', 'potvrdeno', 'upozorenje', 'info'].forEach(function (k) {
    var s = P.SIGNAL[k];
    var b = gumb($('istakni'), 'oznaka', s.naziv, 'Istakni označeni tekst: ' + s.naziv,
      function () { zaOznaceno(function (h) { return P.istakni(h, k); }); });
    b.style.background = s.pozadina; b.style.color = s.tekst;
  });

  var opisNapomene = {
    kriticno: 'rizik, isključenje', potvrdeno: 'usklađeno, riješeno',
    upozorenje: 'pazi, provjeriti', info: 'dodatno pojašnjenje'
  };
  ['kriticno', 'potvrdeno', 'upozorenje', 'info'].forEach(function (k) {
    var s = P.SIGNAL[k];
    var b = gumb($('napomene'), 'napomena-gumb', s.oznaka + '<span>' + opisNapomene[k] + '</span>', null,
      function () { ubaci(P.napomena(k), 'Napomena'); });
    b.style.background = s.pozadina; b.style.borderLeftColor = s.traka; b.style.color = s.tekst;
  });

  [
    ['naslov', 'Naslov odjeljka', 'kratki naslov s crtom', function () { return P.naslov(); }],
    ['lista', 'Lista', 'stavke sa Sky kvadratićem', function () { return P.lista(); }],
    ['brojevi', 'Numerirana lista', '01, 02, 03', function () { return P.brojevi(); }],
    ['ukratko', 'Ukratko', 'sažetak na vrhu maila', function () { return P.ukratko(); }],
    ['postupak', 'Podaci o postupku', 'naručitelj, predmet, rok', function () { return P.postupak(); }],
    ['koraci', 'Sljedeći koraci', 'zadatak, tko, do kada', function () { return P.koraci(); }],
    ['razdjelnik', 'Razdjelnik', 'tanka crta', function () { return P.razdjelnik(); }]
  ].forEach(function (x) {
    gumb($('blokovi'), 'blok',
      '<span class="blok-ikona ik-' + x[0] + '"></span><span><span class="blok-ime">' + x[1] + '</span><span class="blok-opis">' + x[2] + '</span></span>',
      null, function () { ubaci(x[3](), x[1]); });
  });

  $('rok-ubaci').addEventListener('mousedown', function (e) { if (!uOutlooku) e.preventDefault(); });
  $('rok-ubaci').addEventListener('click', function () {
    ubaci(P.rok($('rok-datum').value, $('rok-sat').value.trim(), $('rok-opis').value.trim()), 'Rok');
  });
  $('ocisti').addEventListener('mousedown', function (e) { e.preventDefault(); });
  $('ocisti').addEventListener('click', ocisti);

  /* ---------- pokretanje ---------- */
  function pokreniDemo() { $('demo').hidden = false; }
  if (typeof Office !== 'undefined' && Office.onReady) {
    Office.onReady(function (info) {
      uOutlooku = !!(info && info.host === Office.HostType.Outlook && Office.context.mailbox && Office.context.mailbox.item);
      if (!uOutlooku) pokreniDemo();
    });
  } else {
    pokreniDemo();
  }
})();
