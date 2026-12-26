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

  /* Označeni tekst: {html, redovi}. Ako ništa nije označeno, redovi = []. */
  function odabir() {
    if (!uOutlooku) return Promise.resolve(demoOdabir());
    return oznaceno(Office.CoercionType.Html).then(function (v) {
      var html = String(v.data || '');
      return { html: html, redovi: P.redoviIzHtml(html) };
    }).catch(function () {
      return oznaceno(Office.CoercionType.Text).then(function (v) {
        var redovi = P.redoviIzTeksta(v.data);
        return { html: redovi.join('<br>'), redovi: redovi };
      });
    }).catch(function () { return { html: '', redovi: [] }; });
  }

  function pisi(html) {
    if (!uOutlooku) { demoUbaci(html); return Promise.resolve(); }
    return upisi(html);
  }

  function greska(e) {
    poruka((e && e.message) || 'Nije uspjelo. Klikni u tekst maila pa pokušaj ponovno.', true);
  }

  /* Boja / isticanje: radi samo nad označenim tekstom. */
  function zaOznaceno(fn) {
    odabir().then(function (sel) {
      if (!sel.redovi.length) throw new Error('Prvo označi tekst u mailu.');
      return pisi(fn(sel.html));
    }).then(function () { poruka('Gotovo.'); }, greska);
  }

  /* Blok: s označenim tekstom ga pretvori u blok; bez njega ubaci prazan blok. */
  function primijeni(gradi, naziv) {
    odabir().then(function (sel) {
      var imaOdabir = sel.redovi.length > 0;
      return pisi(gradi(sel.redovi, sel)).then(function () {
        poruka(naziv + (imaOdabir ? ': označeni tekst je složen u blok.' : ': ubačen prazan blok.'));
      });
    }).catch(greska);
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
  function demoOdabir() {
    var s = vratiOdabir();
    if (!s.rangeCount || s.isCollapsed) return { html: '', redovi: [] };
    var d = document.createElement('div');
    d.appendChild(s.getRangeAt(0).cloneContents());
    return { html: d.innerHTML, redovi: P.redoviIzHtml(d.innerHTML) };
  }

  /* ---------- usklađivanje cijelog maila ---------- */
  var prijeUskladivanja = null;

  function tijeloHtml() {
    return new Promise(function (ok, ne) {
      item().body.getAsync(Office.CoercionType.Html, function (r) {
        r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : ne(r.error);
      });
    });
  }
  function postaviTijelo(html) {
    return new Promise(function (ok, ne) {
      item().body.setAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
        r.status === Office.AsyncResultStatus.Succeeded ? ok() : ne(r.error);
      });
    });
  }

  function uskladiMail() {
    if (!uOutlooku) {
      var m = $('demo-mail'), staro = m.innerHTML;
      var n = P.uskladi(m);
      if (!n) return poruka('Mail je već usklađen.');
      prijeUskladivanja = staro; $('ponisti').hidden = false;
      return poruka('Mail je usklađen s brandom.');
    }
    provjeriHtml().then(tijeloHtml).then(function (html) {
      var doc = new DOMParser().parseFromString(html, 'text/html');
      var n = P.uskladi(doc.body);
      if (!n) { poruka('Mail je već usklađen.'); return; }
      var novo = '<html>' + doc.head.outerHTML + doc.body.outerHTML + '</html>';
      return postaviTijelo(novo).then(function () {
        prijeUskladivanja = html; $('ponisti').hidden = false;
        poruka('Mail je usklađen s brandom.');
      });
    }).catch(greska);
  }

  function ponistiUskladivanje() {
    if (prijeUskladivanja === null) return;
    var staro = prijeUskladivanja;
    var gotovo = function () { prijeUskladivanja = null; $('ponisti').hidden = true; poruka('Vraćeno kako je bilo.'); };
    if (!uOutlooku) { $('demo-mail').innerHTML = staro; return gotovo(); }
    postaviTijelo(staro).then(gotovo, greska);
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
      function () { primijeni(function (r) { return P.napomena(k, r); }, s.naziv); });
    b.style.background = s.pozadina; b.style.borderLeftColor = s.traka; b.style.color = s.tekst;
  });

  [
    ['naslov', 'Naslov odjeljka', 'kratki naslov s crtom', P.naslov],
    ['podnaslov', 'Podnaslov //', '// što sam maknuo', P.podnaslov],
    ['lista', 'Lista', 'svaki red postaje stavka', P.lista],
    ['brojevi', 'Numerirana lista', '01, 02, 03', P.brojevi],
    ['ukratko', 'Ukratko', 'sažetak na vrhu maila', P.ukratko],
    ['postupak', 'Podaci o postupku', 'redovi „Naručitelj: …"', P.postupak],
    ['koraci', 'Sljedeći koraci', 'svaki red postaje zadatak', P.koraci],
    /* razdjelnik ne smije pojesti označeni tekst: vrati ga ispred crte */
    ['razdjelnik', 'Razdjelnik', 'tanka crta', function (r, sel) { return (sel && sel.html ? sel.html : '') + P.razdjelnik(); }]
  ].forEach(function (x) {
    gumb($('blokovi'), 'blok',
      '<span class="blok-ikona ik-' + x[0] + '"></span><span><span class="blok-ime">' + x[1] + '</span><span class="blok-opis">' + x[2] + '</span></span>',
      null, function () { primijeni(x[3], x[1]); });
  });

  $('odr-ubaci').addEventListener('mousedown', function (e) { if (!uOutlooku) e.preventDefault(); });
  $('odr-ubaci').addEventListener('click', function () {
    var oznaka = $('odr-oznaka').value.trim();
    primijeni(function (r) { return P.odredba(oznaka, r); }, 'Odredba');
  });
  $('uskladi').addEventListener('click', uskladiMail);
  $('ponisti').addEventListener('click', ponistiUskladivanje);

  $('rok-ubaci').addEventListener('mousedown', function (e) { if (!uOutlooku) e.preventDefault(); });
  $('rok-ubaci').addEventListener('click', function () {
    var opis = $('rok-opis').value.trim();
    /* bez upisanog opisa, označeni tekst postaje opis roka */
    primijeni(function (r) {
      return P.rok($('rok-datum').value, $('rok-sat').value.trim(), opis ? P.esc(opis) : r.join(' '));
    }, 'Rok');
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
