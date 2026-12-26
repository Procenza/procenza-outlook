/* PROCENZA — blokovi za Outlook.
   HTML je pisan za e-mail: tablice i inline stilovi, da ga ispravno prikaže
   i Outlook na Windowsima (Wordov prikaz), Outlook za Mac, web i mobitel.

   Blokovi primaju "redove": niz očišćenih HTML redaka iz označenog teksta
   (smije ostati samo podebljano, kurziv, podcrtano i link). Prazan niz = prazan blok. */

var P = (function () {
  var F = "Inter,'Segoe UI',Helvetica,Arial,sans-serif";
  var M = "'JetBrains Mono','Courier New',Courier,monospace";

  var C = {
    slate900: '#0F172A', slate700: '#334155', slate500: '#64748B',
    sky: '#0EA5E9', sky700: '#0369A1', line: '#E2E8F0', bg: '#F1F5F9'
  };

  var SIGNAL = {
    kriticno:   { naziv: 'Kritično',   oznaka: 'KRITIČNO',   traka: '#9B2C3B', pozadina: '#FAF1F2', tekst: '#9B2C3B' },
    potvrdeno:  { naziv: 'Potvrđeno',  oznaka: 'POTVRĐENO',  traka: '#0F766E', pozadina: '#EEF7F6', tekst: '#0F766E' },
    upozorenje: { naziv: 'Upozorenje', oznaka: 'UPOZORENJE', traka: '#D9A441', pozadina: '#FBF6EA', tekst: '#8A5A00' },
    info:       { naziv: 'Info',       oznaka: 'NAPOMENA',   traka: '#0EA5E9', pozadina: '#F0F7FB', tekst: '#0369A1' }
  };

  /* Boje teksta: samo one koje su čitljive na bijeloj podlozi. */
  var BOJE_TEKSTA = [
    { naziv: 'Slate 900', hex: '#0F172A' },
    { naziv: 'Slate 700', hex: '#334155' },
    { naziv: 'Sky 700',   hex: '#0369A1' },
    { naziv: 'Bordo',     hex: '#9B2C3B' },
    { naziv: 'Petrol',    hex: '#0F766E' },
    { naziv: 'Jantar',    hex: '#8A5A00' }
  ];

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ---------- označeni tekst → redovi ---------- */
  var BLOKOVSKI = /^(P|DIV|LI|UL|OL|TR|TABLE|TBODY|THEAD|H1|H2|H3|H4|H5|H6|BLOCKQUOTE|PRE|SECTION|ARTICLE|HEADER|FOOTER)$/;
  var IZBACI = /^(STYLE|SCRIPT|META|LINK|TITLE|HEAD|XML|O:P|IMG|SVG)$/;

  function serijaliziraj(n) {
    if (n.nodeType === 3) return esc(n.nodeValue.replace(/\u00a0/g, ' ').replace(/[\r\n\t]+/g, ' '));
    if (n.nodeType !== 1) return '';
    var t = n.tagName.toUpperCase();
    if (IZBACI.test(t)) return '';
    if (t === 'BR') return '\n';
    var unutra = '';
    for (var i = 0; i < n.childNodes.length; i++) unutra += serijaliziraj(n.childNodes[i]);
    if (t === 'TD' || t === 'TH') return unutra + ' ';
    if (BLOKOVSKI.test(t)) return '\n' + unutra + '\n';
    if (!unutra.replace(/\s/g, '')) return unutra;
    if (t === 'B' || t === 'STRONG') return '<b>' + unutra + '</b>';
    if (t === 'I' || t === 'EM') return '<i>' + unutra + '</i>';
    if (t === 'U') return '<u>' + unutra + '</u>';
    if (t === 'A') {
      var href = n.getAttribute('href') || '';
      if (/^(https?:|mailto:|tel:)/i.test(href)) return '<a href="' + esc(href) + '" style="color:' + C.sky700 + ';text-decoration:underline;">' + unutra + '</a>';
      return unutra;
    }
    if (t === 'SPAN' || t === 'FONT') {
      var st = (n.getAttribute('style') || '').toLowerCase();
      if (/font-weight\s*:\s*(bold|[6-9]00)/.test(st)) return '<b>' + unutra + '</b>';
    }
    return unutra;
  }

  /* Parsiranje u zasebnom dokumentu: slike se ne učitavaju, skripte se ne izvršavaju. */
  function inertno(html) {
    return new DOMParser().parseFromString('<body>' + String(html || '') + '</body>', 'text/html').body;
  }

  function redoviIzHtml(html) {
    if (!html) return [];
    return serijaliziraj(inertno(html)).split('\n')
      .map(function (r) { return r.replace(/\s+/g, ' ').trim(); })
      .filter(function (r) { return r.replace(/<[^>]*>/g, '').replace(/&nbsp;|\s/g, '') !== ''; });
  }

  function redoviIzTeksta(t) {
    return String(t || '').split(/\r?\n/).map(function (r) { return esc(r.trim()); }).filter(Boolean);
  }

  /* čisti tekst iz reda (za naslove i tablicu postupka) */
  function tekst(red) {
    return (inertno(red).textContent || '').replace(/\s+/g, ' ').trim();
  }

  function ili(redovi, zadano) {
    return redovi && redovi.length ? redovi : zadano.map(esc);
  }

  /* ---------- gradivni dijelovi ---------- */
  var TXT = 'font-family:' + F + ';font-size:14px;line-height:22px;color:' + C.slate700 + ';';
  var LBL = 'font-family:' + F + ';font-size:11px;line-height:16px;font-weight:700;letter-spacing:1px;';

  function tablica(inner, extra) {
    return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" ' +
      'style="border-collapse:collapse;width:100%;max-width:600px;' + (extra || '') + '">' + inner + '</table>';
  }
  /* Prazan red iza bloka, da se može nastaviti pisati ispod njega. */
  var IZA = '<p style="margin:0;' + TXT + '">&nbsp;</p>';

  /* ---------- blokovi ---------- */
  function naslov(redovi) {
    var t = redovi && redovi.length ? redovi.map(tekst).join(' ') : 'Naslov odjeljka';
    return tablica(
      '<tr><td style="padding:14px 0 6px 0;border-bottom:1px solid ' + C.line + ';' + LBL + 'font-size:12px;color:' + C.slate900 + ';">' +
      '<span style="color:' + C.sky + ';">&#9632;</span>&nbsp; ' + esc(t.toLocaleUpperCase('hr')) + '</td></tr>'
    ) + IZA;
  }

  function podnaslov(redovi) {
    redovi = ili(redovi, ['što sam maknuo']);
    return redovi.map(function (r) {
      return '<p style="margin:14px 0 6px 0;font-family:' + M + ';font-size:13px;line-height:20px;font-weight:700;color:' + C.slate900 + ';">' +
        '<span style="color:' + C.sky + ';">//</span>&nbsp;' + r + '</p>';
    }).join('');
  }

  function stavke(redovi, oznaka, razmak) {
    return redovi.map(function (s, i) {
      return '<tr>' + oznaka(i) + '<td valign="top" style="padding:0 0 ' + razmak + 'px 0;' + TXT + '">' + s + '</td></tr>';
    }).join('');
  }
  function kvadratic(razmak) {
    return function () {
      return '<td width="18" valign="top" style="width:18px;padding:0 0 ' + razmak + 'px 0;font-family:Arial,sans-serif;font-size:10px;line-height:22px;color:' + C.sky + ';">&#9632;</td>';
    };
  }

  function lista(redovi) {
    return tablica(stavke(ili(redovi, ['Prva stavka', 'Druga stavka', 'Treća stavka']), kvadratic(6), 6)) + IZA;
  }

  function brojevi(redovi) {
    return tablica(stavke(ili(redovi, ['Prvi korak', 'Drugi korak', 'Treći korak']), function (i) {
      var n = (i < 9 ? '0' : '') + (i + 1);
      return '<td width="34" valign="top" style="width:34px;padding:0 0 6px 0;font-family:' + M + ';font-size:13px;line-height:22px;font-weight:700;color:' + C.sky700 + ';">' + n + '</td>';
    }, 6)) + IZA;
  }

  function napomena(vrsta, redovi) {
    var s = SIGNAL[vrsta] || SIGNAL.info;
    redovi = ili(redovi, ['Tekst napomene.']);
    var tijelo = redovi.map(function (r, i) {
      return '<p style="margin:' + (i ? '6px' : '0') + ' 0 0 0;' + TXT + '">' + r + '</p>';
    }).join('');
    return tablica(
      '<tr><td bgcolor="' + s.pozadina + '" style="background-color:' + s.pozadina + ';border-left:4px solid ' + s.traka + ';padding:12px 16px;">' +
      '<p style="margin:0 0 4px 0;' + LBL + 'color:' + s.tekst + ';">' + s.oznaka + '</p>' + tijelo +
      '</td></tr>'
    ) + IZA;
  }

  function ukratko(redovi) {
    redovi = ili(redovi, ['Glavni zaključak u jednoj rečenici.', 'Što to znači za vas.', 'Što predlažemo kao sljedeći korak.']);
    return tablica(
      '<tr><td bgcolor="' + C.bg + '" style="background-color:' + C.bg + ';border-top:2px solid ' + C.slate900 + ';padding:12px 16px 10px 16px;">' +
      '<p style="margin:0 0 6px 0;' + LBL + 'color:' + C.sky700 + ';">UKRATKO</p>' +
      tablica(stavke(redovi, kvadratic(4), 4)) + '</td></tr>'
    ) + IZA;
  }

  function datumHr(iso) {
    if (!iso) return '15. 1. 2027.';
    var d = iso.split('-');
    return parseInt(d[2], 10) + '. ' + parseInt(d[1], 10) + '. ' + d[0] + '.';
  }

  /* opisHtml je već siguran HTML (iz odabira ili esc-an unos) */
  function rok(isoDatum, sat, opisHtml) {
    var s = SIGNAL.upozorenje;
    var kada = datumHr(isoDatum) + (sat ? '</p><p style="margin:0;font-family:' + F + ';font-size:13px;line-height:20px;color:' + C.slate700 + ';">u ' + esc(sat) : '');
    return tablica(
      '<tr><td bgcolor="' + s.pozadina + '" style="background-color:' + s.pozadina + ';border-left:4px solid ' + s.traka + ';padding:12px 16px;">' +
      tablica(
        '<tr>' +
        '<td valign="top" width="170" style="width:170px;padding:0 16px 0 0;">' +
        '<p style="margin:0 0 2px 0;' + LBL + 'color:' + s.tekst + ';">ROK</p>' +
        '<p style="margin:0;font-family:' + F + ';font-size:18px;line-height:26px;font-weight:700;color:' + C.slate900 + ';">' + kada + '</p></td>' +
        '<td valign="top" style="padding:0 0 0 16px;border-left:1px solid #EADBB5;">' +
        '<p style="margin:0 0 2px 0;' + LBL + 'color:' + s.tekst + ';">ŠTO</p>' +
        '<p style="margin:0;' + TXT + '">' + (opisHtml || 'Rok za dostavu ponuda') + '</p></td>' +
        '</tr>'
      ) + '</td></tr>'
    ) + IZA;
  }

  /* Redovi oblika "Naručitelj: Grad X" → dva stupca. Bez dvotočke: cijeli red je vrijednost. */
  function postupak(redovi) {
    var parovi;
    if (redovi && redovi.length) {
      parovi = redovi.map(function (r) {
        var t = tekst(r), i = t.indexOf(':');
        return i > 0 ? [t.slice(0, i).trim(), t.slice(i + 1).trim() || '—'] : ['', t];
      });
    } else {
      parovi = [
        ['Naručitelj', '—'],
        ['Predmet nabave', '—'],
        ['Evidencijski broj', '—'],
        ['Procijenjena vrijednost', '— EUR bez PDV-a'],
        ['Rok za dostavu ponuda', '—']
      ];
    }
    var r = parovi.map(function (x, i) {
      var b = i === parovi.length - 1 ? '' : 'border-bottom:1px solid ' + C.line + ';';
      return '<tr>' +
        '<td width="40%" valign="top" style="width:40%;padding:7px 12px 7px 0;' + b + 'font-family:' + F + ';font-size:12px;line-height:20px;color:' + C.slate500 + ';">' + esc(x[0]) + '</td>' +
        '<td valign="top" style="padding:7px 0;' + b + 'font-family:' + F + ';font-size:14px;line-height:20px;font-weight:600;color:' + C.slate900 + ';">' + esc(x[1]) + '</td></tr>';
    }).join('');
    return tablica(r, 'border-top:2px solid ' + C.slate900 + ';border-bottom:1px solid ' + C.line + ';') + IZA;
  }

  function koraci(redovi) {
    var zadaci;
    if (redovi && redovi.length) {
      zadaci = redovi.map(function (r) { return [r, '—', '—']; });
    } else {
      zadaci = [
        ['Dostaviti traženu dokumentaciju', 'Klijent', '—'],
        ['Pregled i komentari', 'PROCENZA', '—'],
        ['Predaja ponude u EOJN-u', 'Klijent', '—']
      ].map(function (x) { return x.map(esc); });
    }
    var th = 'padding:0 8px 6px 0;border-bottom:1px solid ' + C.slate900 + ';' + LBL + 'font-size:10px;color:' + C.slate500 + ';';
    var r = '<tr><td width="22" style="width:22px;' + th + '">&nbsp;</td><td style="' + th + '">ZADATAK</td>' +
      '<td width="110" style="width:110px;' + th + '">TKO</td><td width="90" style="width:90px;' + th + '">DO KADA</td></tr>';
    r += zadaci.map(function (x) {
      var td = 'padding:7px 8px 7px 0;border-bottom:1px solid ' + C.line + ';vertical-align:top;';
      return '<tr><td style="' + td + 'font-family:\'Segoe UI Symbol\',Arial,sans-serif;font-size:14px;line-height:20px;color:' + C.sky700 + ';">&#9744;</td>' +
        '<td style="' + td + 'font-family:' + F + ';font-size:14px;line-height:20px;color:' + C.slate900 + ';">' + x[0] + '</td>' +
        '<td style="' + td + 'font-family:' + F + ';font-size:13px;line-height:20px;color:' + C.slate700 + ';">' + x[1] + '</td>' +
        '<td style="' + td + 'font-family:' + M + ';font-size:12px;line-height:20px;color:' + C.slate700 + ';">' + x[2] + '</td></tr>';
    }).join('');
    return tablica(r) + IZA;
  }

  function razdjelnik() {
    return tablica(
      '<tr><td width="48" style="width:48px;border-top:2px solid ' + C.sky + ';font-size:1px;line-height:1px;">&nbsp;</td>' +
      '<td style="border-top:2px solid ' + C.line + ';font-size:1px;line-height:1px;">&nbsp;</td></tr>',
      'margin:8px 0;'
    ) + IZA;
  }


  /* Odredba propisa: oznaka članka u mono fontu, citat ispod.
     Ako prvi označeni red izgleda kao oznaka članka, a ima ih više, on postaje oznaka. */
  var OZNAKA_CLANKA = /^(čl\.|članak|clanak|točka|toč\.|st\.|stavak|pravilnik|zjn)/i;
  function odredba(oznaka, redovi) {
    redovi = (redovi || []).slice();
    if (!oznaka && redovi.length > 1 && OZNAKA_CLANKA.test(tekst(redovi[0]))) oznaka = tekst(redovi.shift());
    oznaka = oznaka || 'čl. [X]. ZJN 2016';
    redovi = ili(redovi, ['Tekst odredbe koju citiramo.']);
    var zadnji = redovi.length - 1;
    var citat = redovi.map(function (r, i) {
      var t = tekst(r);
      var poc = i === 0 && !/^[„"“]/.test(t) ? '„' : '';
      var kraj = i === zadnji && !/[“"”]$/.test(t) ? '“' : '';
      return '<p style="margin:' + (i ? '6px' : '0') + ' 0 0 0;font-family:' + F + ';font-size:14px;line-height:22px;color:' + C.slate900 + ';">' + poc + r + kraj + '</p>';
    }).join('');
    return tablica(
      '<tr><td style="padding:0 0 6px 0;font-family:' + M + ';font-size:12px;line-height:18px;font-weight:700;color:' + C.sky700 + ';">' +
      '<span style="color:' + C.sky + ';">&sect;</span>&nbsp;' + esc(oznaka) + '</td></tr>' +
      '<tr><td bgcolor="' + C.bg + '" style="background-color:' + C.bg + ';border-left:3px solid ' + C.slate900 + ';padding:12px 16px;">' + citat + '</td></tr>'
    ) + IZA;
  }

  /* ---------- usklađivanje cijelog maila s brandom ----------
     Dira samo tekst koji je napisan u ovom mailu. Staje na citatu odgovora ili potpisu
     i ne dira tablice (naši blokovi, potpis, tablice iz Worda). */
  var GRANICA = '#divRplyFwdMsg, #appendonsend, #mail-editor-reference-message-container, #OLK_SRC_BODY_SECTION, ' +
    'blockquote, .gmail_quote, hr, #Signature, #signature, [id^="Signature"], [id^="signature"], [id="ms-outlook-mobile-signature"]';
  var DOPUSTENE_BOJE = BOJE_TEKSTA.map(function (b) { return b.hex.toLowerCase(); }).concat([C.sky.toLowerCase()]);
  var DOPUSTENE_POZADINE = Object.keys(SIGNAL).map(function (k) { return SIGNAL[k].pozadina.toLowerCase(); }).concat([C.bg.toLowerCase()]);

  function hex(boja) {
    if (!boja) return '';
    boja = boja.trim().toLowerCase();
    var m = boja.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/);
    if (m) return '#' + [m[1], m[2], m[3]].map(function (x) { return ('0' + parseInt(x, 10).toString(16)).slice(-2); }).join('');
    if (/^#[0-9a-f]{3}$/.test(boja)) return '#' + boja[1] + boja[1] + boja[2] + boja[2] + boja[3] + boja[3];
    return boja;
  }

  function uskladi(korijen) {
    var granica = korijen.querySelector(GRANICA);
    var promjena = 0;
    function preskoci(el) {
      if (el.closest('table')) return true;
      /* omotač koji sadrži i citat: ne diraj, inače bi se stil prelio na citat */
      if (granica && el.contains(granica)) return true;
      if (granica && (el === granica || granica.contains(el) ||
        (granica.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING))) return true;
      return false;
    }
    /* <font> → <span>, zadrži samo dopuštenu boju */
    Array.prototype.slice.call(korijen.querySelectorAll('font')).forEach(function (f) {
      if (preskoci(f)) return;
      var sp = f.ownerDocument.createElement('span');
      var b = hex(f.getAttribute('color'));
      if (b && DOPUSTENE_BOJE.indexOf(b) !== -1) sp.style.color = b;
      while (f.firstChild) sp.appendChild(f.firstChild);
      f.parentNode.replaceChild(sp, f);
      promjena++;
    });
    var BLOK = /^(P|DIV|LI|UL|OL)$/;
    Array.prototype.slice.call(korijen.querySelectorAll('p, div, span, li, ul, ol, b, strong, i, em, u, a, h1, h2, h3, h4, h5, h6')).forEach(function (el) {
      if (preskoci(el)) return;
      var st = el.style, t = el.tagName.toUpperCase(), naslovni = /^H\d$/.test(t) || !!el.closest('h1,h2,h3,h4,h5,h6');
      var prije = el.getAttribute('style') || '';
      st.fontFamily = F;
      if (!naslovni) {
        if (BLOK.test(t)) { st.fontSize = '14px'; st.lineHeight = '22px'; }
        else st.removeProperty('font-size');
      }
      var c = hex(st.color);
      if (c && DOPUSTENE_BOJE.indexOf(c) === -1) st.removeProperty('color');
      if (BLOK.test(t) && !st.color) st.color = C.slate700;
      if (t === 'A') st.color = C.sky700;
      var bg = hex(st.backgroundColor);
      if (bg && DOPUSTENE_POZADINE.indexOf(bg) === -1) { st.removeProperty('background-color'); st.removeProperty('background'); }
      el.removeAttribute('face');
      if ((el.getAttribute('style') || '') !== prije) promjena++;
    });
    return promjena;
  }

  /* Boja i isticanje označenog teksta */
  function obojiTekst(html, hex) {
    return '<span style="color:' + hex + ';">' + html + '</span>';
  }
  function istakni(html, vrsta) {
    var s = SIGNAL[vrsta] || SIGNAL.info;
    return '<span style="background-color:' + s.pozadina + ';color:' + s.tekst + ';font-weight:600;padding:1px 4px;">' + html + '</span>';
  }

  return {
    C: C, SIGNAL: SIGNAL, BOJE_TEKSTA: BOJE_TEKSTA, esc: esc, tekst: tekst,
    redoviIzHtml: redoviIzHtml, redoviIzTeksta: redoviIzTeksta,
    naslov: naslov, podnaslov: podnaslov, lista: lista, brojevi: brojevi, napomena: napomena, ukratko: ukratko,
    rok: rok, postupak: postupak, koraci: koraci, razdjelnik: razdjelnik, odredba: odredba, uskladi: uskladi,
    obojiTekst: obojiTekst, istakni: istakni
  };
})();
