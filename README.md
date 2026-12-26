# PROCENZA — dodatak za Outlook

Panel s bojama i gotovim blokovima PROCENZA za mailove. Otvara se dok pišeš mail.

- **Boja teksta:** označi tekst, klikni boju (Slate 900, Slate 700, Sky 700, bordo, petrol, jantar).
- **Istakni:** označeni tekst dobije signalnu pozadinu (kritično, potvrđeno, upozorenje, info).
- **Napomena:** okvir s bočnom trakom u četiri signalne boje.
- **Blokovi:** naslov odjeljka, podnaslov `//`, lista, numerirana lista, ukratko, podaci o postupku, sljedeći koraci, razdjelnik.
- **Rok:** upišeš datum, sat i opis, pa ubaciš okvir s rokom.
- **Odredba propisa:** oznaka članka (npr. `čl. 266. st. 1. ZJN 2016`) i citat ispod. Ako je prvi označeni red oznaka članka, ona se uzme sama.
- **Uskladi mail s brandom:** font i boje u tekstu koji si napisao prebaci na brand. Citirani mail, potpis i tablice ostaju; gumb *Poništi usklađivanje* vraća kako je bilo.

**Označeni tekst ide u blok.** Napišeš tekst, označiš ga i klikneš blok: svaki označeni red postane stavka liste,
odlomak napomene, red podnaslova ili zadatak. Kod „Podaci o postupku" redovi oblika `Naručitelj: Grad X` postanu dva stupca.
Podebljano, kurziv, podcrtano i linkovi ostaju; ostalo oblikovanje se zamijeni brand stilom.
Bez označenog teksta blok se ubaci prazan, s primjerom teksta.

Blokovi su građeni tablicama i inline stilovima, da ih ispravno vidi i primatelj u Outlooku na Windowsima.

## Instalacija (jednom)

1. Preuzmi `manifest.xml` s adrese
   https://procenza.github.io/procenza-outlook/manifest.xml (Spremi kao…).
2. Otvori https://aka.ms/olksideload u pregledniku (Outlook na webu otvori prozor *Add-ins for Outlook*).
3. **My add-ins → Custom Addins → Add a custom add-in → Add from File…** i odaberi `manifest.xml`.
4. Dodatak se pojavi u Outlooku za Mac, Windows i web, na svim računalima s tim računom.

## Korištenje

Otvori novi mail → na traci gumb **PROCENZA** (u novom Outlooku za Mac može biti pod **⋯ / Apps**) → panel se otvori desno.
Klikni u tekst maila gdje želiš blok, pa na blok u panelu.

Mail mora biti u HTML formatu, ne u običnom tekstu.

## Izmjene

Datoteke su u `PROCENZA_SUSTAV_v2/10_OUTLOOK_DODATAK`. Nakon `git push` GitHub Pages objavi novu verziju za minutu-dvije;
Outlook je učita sam, ponovna instalacija nije potrebna (osim kad se mijenja `manifest.xml`).

Otvoren u pregledniku (https://procenza.github.io/procenza-outlook/) panel radi nad oglednim mailom, za pregled.
