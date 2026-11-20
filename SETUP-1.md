# PROJEKTITA lauke – įdiegimas (vienkartinis, ~20 min)

Programėlė – tai paprasta svetainė (PWA), kuri telefone veikia kaip programa. Ji siunčia pastabas,
nuotraukas, išlaidas ir SurPad failus į OneDrive aplanką `Telefono_inbox`, o kompiuteryje
PROJEKTITA langas **„Telefono dėžutė“** juos peržiūri ir importuoja. Duomenų bazės telefonas **niekada** nelieka.

Reikia atlikti du dalykus: **(A)** paskelbti programėlės failus internete ir **(B)** užregistruoti programą Microsoft (kad telefonas galėtų rašyti į jūsų OneDrive).

---

## A. Paskelbti programėlę (GitHub Pages – nemokama)

Programėlės faluose slaptų duomenų nėra, todėl viešas saugykla (repository) tinka.

1. Susikurkite paskyrą https://github.com (jei dar neturite).
2. **New repository** → pavadinimas, pvz. `projektita-lauke` → **Public** → Create.
3. **Add file → Upload files** → nuvilkite VISĄ aplanko `telefonas` turinį (`index.html`, `app.js`, `app.css`, `sw.js`, `manifest.webmanifest`, `config.js`, aplankas `icons`). Failo `SETUP.md` kelti nebūtina. → **Commit changes**.
4. **Settings → Pages** → Source: *Deploy from a branch* → Branch: `main` / `(root)` → Save.
5. Po 1–2 min pamatysite adresą, pvz. `https://JUSU-VARDAS.github.io/projektita-lauke/`. **Užsirašykite jį tiksliai** (su pabaigos `/`).

## B. Užregistruoti programą Microsoft Entra (Azure)

1. Atidarykite https://entra.microsoft.com (prisijunkite įmonės paskyra) → **Applications → App registrations → New registration**.
2. Name: `PROJEKTITA lauke`. Supported account types: **Accounts in this organizational directory only (Single tenant)**.
3. Redirect URI: platforma **Single-page application (SPA)**, reikšmė – **tiksliai** adresas iš A.5 (pvz. `https://JUSU-VARDAS.github.io/projektita-lauke/`). → Register.
4. Atsidariusiame puslapyje nusikopijuokite **Application (client) ID** ir **Directory (tenant) ID**.
5. **API permissions → Add a permission → Microsoft Graph → Delegated permissions** → pažymėkite `Files.ReadWrite` ir `User.Read` (`offline_access`, `openid`, `profile` taip pat) → Add. Jei mato **Grant admin consent** ir esate administratorius – paspauskite.
   (Jei administratoriaus neturite – pirmą kartą prisijungus telefone Microsoft paprašys sutikimo.)

## C. Nustatyti telefone

1. Telefone (Chrome) atidarykite adresą iš A.5.
2. **Nustatymai ir diagnostika** → įrašykite *Application (client) ID* ir *Directory (tenant) ID* → **Išsaugoti nustatymus**.
   Aplanko kelią (`GEO_programs/PROJEKTITA sistema/Telefono_inbox`) palikite, jei jūsų PROJEKTITA darbo aplankas OneDrive yra toks pat; kitaip pataisykite (kelias nuo OneDrive šaknies).
3. **Prisijungti su Microsoft** → prisijunkite įmonės paskyra.
4. **Atnaujinti projektų sąrašą** (kompiuteryje turi būti bent kartą paleista PROJEKTITA – ji paskelbia projektų sąrašą).
5. Chrome meniu → **Pridėti į pagrindinį ekraną / Įdiegti programą**.
6. Tą patį pakartokite antrame (GPS valdiklio) telefone, jei jame yra Chrome. Įrenginio vardą galite pakeisti nustatymuose (matomas importo lange).

## Kasdienis naudojimas

- **Pastaba** – projektas, tipas, tema, tekstas, nuotraukos. Kompiuteryje atsiranda projekto pastabose, nuotraukos – projekto aplanke `Pastabos`.
- **Ribožymio foto** – pasirinkite projektą ir tašką (taškų sąrašas imamas iš KADMAT skilties priskirto DWG; kompiuteryje atidarius KADMAT jis atsinaujina). Nuotrauka priskiriama KADMAT taškui, originalas – į `04 matavimu duomenys\<artimiausia data>\foto`.
- **Išlaida** – kategorija, kaina pagal nutylėjimą, kvito nuotrauka. Patenka į Apskaitą (ISLAIDOS).
- **SurPad sinchronizacija** – importas: kompiuteryje PRJ_FPP mygtukas „SurPad“ įrašo DXF/CSV į OneDrive `Phone/Input/<PRJ>`; telefone ekrane pasirinkite projektą ir SurPad aplanką – failai nukopijuojami į aplanko poaplankį `Import` (SurPad: Import → AutoCAD DXF). Eksportas: SurPad aplanko CSV/HTML keliami į eilę ir kompiuteryje patenka į `04 matavimu duomenys`. Aplanko prieigą palaiko Android Chrome (File System Access API); kitur – „Atsisiųsti / Dalintis“ ir rankinis failų pasirinkimas.
- **Matavimų failai** – SurPad CSV (ir HTML). Kompiuteryje sudedami į `04 matavimu duomenys\NN <matavimo data>`.
- Nėra ryšio? Įrašai lieka **eilėje** ir išsiunčiami patys, kai tik atsiranda internetas.
- Kompiuteryje: PROJEKTITA → **„Telefono dėžutė“** → peržiūrėti → **Importuoti**. Nieko nesuimportuota be jūsų patvirtinimo.

## Žinotini dalykai

- Prisijungimas Microsoft sesija telefone galioja ~24 val.; kitą dieną gali tekti paspausti „Prisijungti“ iš naujo (ekrane bus aiškus pranešimas).
- Programėlė išbandyta kompiuteryje su imituotu Microsoft; **realiame telefone su tikru OneDrive** pirmą kartą išbandykite su viena bandomąja pastaba. Jei kas nors neveikia – **Nustatymai → Kopijuoti žurnalą** ir atsiųskite man.
- Nuotraukos prieš siuntimą sumažinamos (iki 2000 px), kad nešvaistytų duomenų.
- Atnaujinus programėlę (naujas `app.js`), telefone gali tekti atnaujinti puslapį (arba uždaryti ir atidaryti programą) du kartus.
