/* PROCENZA — blokovi za Outlook.
   HTML je pisan za e-mail: tablice i inline stilovi, da ga ispravno prikaže
   i Outlook na Windowsima (Wordov prikaz), Outlook za Mac, web i mobitel. */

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

  var TXT = 'font-family:' + F + ';font-size:14px;line-height:22px;color:' + C.slate700 + ';';
  var LBL = 'font-family:' + F + ';font-size:11px;line-height:16px;font-weight:700;letter-spacing:1px;';

  function tablica(inner, extra) {
    return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" ' +
      'style="border-collapse:collapse;width:100%;max-width:600px;' + (extra || '') + '">' + inner + '</table>';
  }
  /* Prazan red iza bloka, da se može nastaviti pisati ispod njega. */
  var IZA = '<p style="margin:0;' + TXT + '">&nbsp;</p>';

  function naslov(tekst) {
    return tablica(
      '<tr><td style="padding:14px 0 6px 0;border-bottom:1px solid ' + C.line + ';' + LBL + 'font-size:12px;color:' + C.slate900 + ';">' +
      '<span style="color:' + C.sky + ';">&#9632;</span>&nbsp; ' + esc(tekst || 'NASLOV ODJELJKA') + '</td></tr>'
    ) + IZA;
  }

  function lista(stavke) {
    stavke = stavke || ['Prva stavka', 'Druga stavka', 'Treća stavka'];
    var r = stavke.map(function (s) {
      return '<tr><td width="18" valign="top" style="width:18px;padding:0 0 6px 0;font-family:Arial,sans-serif;font-size:10px;line-height:22px;color:' + C.sky + ';">&#9632;</td>' +
        '<td valign="top" style="padding:0 0 6px 0;' + TXT + '">' + esc(s) + '</td></tr>';
    }).join('');
    return tablica(r) + IZA;
  }

  function brojevi(stavke) {
    stavke = stavke || ['Prvi korak', 'Drugi korak', 'Treći korak'];
    var r = stavke.map(function (s, i) {
      var n = (i < 9 ? '0' : '') + (i + 1);
      return '<tr><td width="34" valign="top" style="width:34px;padding:0 0 6px 0;font-family:' + M + ';font-size:13px;line-height:22px;font-weight:700;color:' + C.sky700 + ';">' + n + '</td>' +
        '<td valign="top" style="padding:0 0 6px 0;' + TXT + '">' + esc(s) + '</td></tr>';
    }).join('');
    return tablica(r) + IZA;
  }

  function napomena(vrsta, tekst) {
    var s = SIGNAL[vrsta] || SIGNAL.info;
    return tablica(
      '<tr><td bgcolor="' + s.pozadina + '" style="background-color:' + s.pozadina + ';border-left:4px solid ' + s.traka + ';padding:12px 16px;">' +
      '<p style="margin:0 0 4px 0;' + LBL + 'color:' + s.tekst + ';">' + s.oznaka + '</p>' +
      '<p style="margin:0;' + TXT + '">' + esc(tekst || 'Tekst napomene.') + '</p>' +
      '</td></tr>'
    ) + IZA;
  }

  function ukratko(stavke) {
    stavke = stavke || ['Glavni zaključak u jednoj rečenici.', 'Što to znači za vas.', 'Što predlažemo kao sljedeći korak.'];
    var r = stavke.map(function (s) {
      return '<tr><td width="18" valign="top" style="width:18px;padding:0 0 4px 0;font-family:Arial,sans-serif;font-size:10px;line-height:22px;color:' + C.sky + ';">&#9632;</td>' +
        '<td valign="top" style="padding:0 0 4px 0;' + TXT + '">' + esc(s) + '</td></tr>';
    }).join('');
    return tablica(
      '<tr><td bgcolor="' + C.bg + '" style="background-color:' + C.bg + ';border-top:2px solid ' + C.slate900 + ';padding:12px 16px 10px 16px;">' +
      '<p style="margin:0 0 6px 0;' + LBL + 'color:' + C.sky700 + ';">UKRATKO</p>' +
      tablica(r) + '</td></tr>'
    ) + IZA;
  }

  function datumHr(iso) {
    if (!iso) return '15. 1. 2027.';
    var d = iso.split('-');
    return parseInt(d[2], 10) + '. ' + parseInt(d[1], 10) + '. ' + d[0] + '.';
  }

  function rok(isoDatum, sat, opis) {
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
        '<p style="margin:0;' + TXT + '">' + esc(opis || 'Rok za dostavu ponuda') + '</p></td>' +
        '</tr>'
      ) + '</td></tr>'
    ) + IZA;
  }

  function postupak(redovi) {
    redovi = redovi || [
      ['Naručitelj', '—'],
      ['Predmet nabave', '—'],
      ['Evidencijski broj', '—'],
      ['Procijenjena vrijednost', '— EUR bez PDV-a'],
      ['Rok za dostavu ponuda', '—']
    ];
    var r = redovi.map(function (x, i) {
      var zadnji = i === redovi.length - 1;
      var b = zadnji ? '' : 'border-bottom:1px solid ' + C.line + ';';
      return '<tr>' +
        '<td width="40%" valign="top" style="width:40%;padding:7px 12px 7px 0;' + b + 'font-family:' + F + ';font-size:12px;line-height:20px;color:' + C.slate500 + ';">' + esc(x[0]) + '</td>' +
        '<td valign="top" style="padding:7px 0;' + b + 'font-family:' + F + ';font-size:14px;line-height:20px;font-weight:600;color:' + C.slate900 + ';">' + esc(x[1]) + '</td></tr>';
    }).join('');
    return tablica(r, 'border-top:2px solid ' + C.slate900 + ';border-bottom:1px solid ' + C.line + ';') + IZA;
  }

  function koraci(redovi) {
    redovi = redovi || [
      ['Dostaviti traženu dokumentaciju', 'Klijent', '—'],
      ['Pregled i komentari', 'PROCENZA', '—'],
      ['Predaja ponude u EOJN-u', 'Klijent', '—']
    ];
    var th = 'padding:0 8px 6px 0;border-bottom:1px solid ' + C.slate900 + ';' + LBL + 'font-size:10px;color:' + C.slate500 + ';';
    var r = '<tr><td width="22" style="width:22px;' + th + '">&nbsp;</td><td style="' + th + '">ZADATAK</td>' +
      '<td width="110" style="width:110px;' + th + '">TKO</td><td width="90" style="width:90px;' + th + '">DO KADA</td></tr>';
    r += redovi.map(function (x) {
      var td = 'padding:7px 8px 7px 0;border-bottom:1px solid ' + C.line + ';vertical-align:top;';
      return '<tr><td style="' + td + 'font-family:\'Segoe UI Symbol\',Arial,sans-serif;font-size:14px;line-height:20px;color:' + C.sky700 + ';">&#9744;</td>' +
        '<td style="' + td + 'font-family:' + F + ';font-size:14px;line-height:20px;color:' + C.slate900 + ';">' + esc(x[0]) + '</td>' +
        '<td style="' + td + 'font-family:' + F + ';font-size:13px;line-height:20px;color:' + C.slate700 + ';">' + esc(x[1]) + '</td>' +
        '<td style="' + td + 'font-family:' + M + ';font-size:12px;line-height:20px;color:' + C.slate700 + ';">' + esc(x[2]) + '</td></tr>';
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

  /* Boja i isticanje označenog teksta */
  function obojiTekst(html, hex) {
    return '<span style="color:' + hex + ';">' + html + '</span>';
  }
  function istakni(html, vrsta) {
    var s = SIGNAL[vrsta] || SIGNAL.info;
    return '<span style="background-color:' + s.pozadina + ';color:' + s.tekst + ';font-weight:600;padding:1px 4px;">' + html + '</span>';
  }

  return {
    C: C, SIGNAL: SIGNAL, BOJE_TEKSTA: BOJE_TEKSTA, esc: esc,
    naslov: naslov, lista: lista, brojevi: brojevi, napomena: napomena, ukratko: ukratko,
    rok: rok, postupak: postupak, koraci: koraci, razdjelnik: razdjelnik,
    obojiTekst: obojiTekst, istakni: istakni
  };
})();
