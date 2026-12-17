# Koguste arvutamise reeglid (Aleksandr)

Allikas: toidulehed (X:\Statistika\Toidulehed_2026 UUS.xlsx) → osakonnad.json. Ainult arvud, nimesid ei hoita.

## Kliendid
- Üldtoit = kõik kliendid (osakonnad + söökla), peenestatud ja suhkruvaba kaasa arvatud.
- Puhvet lisandub ainult lõunal: E–R 70, L–P 46 (kliendid 304 + puhvet = 374 / 350).
- Päevahoid (4A/2, 4) on E–R klientide hulgas; L ja P lahutatakse. Seega E–R kliente = osakonnad + päevahoid + söökla (toidulehe statistikaga 309), L–P 304.
- Hommik, õhtu, ööoode: sama klientide arv kui lõunal ilma puhvetita.
- Salat: kõik kliendid + puhvet; kliendile 50 g, puhvetile 100 g.

## Peenestatud eraldi rida EI OLE (läheb kokku)
- Pudrud, helbed, moos, keedis, merevaik, kohv, tee, piim, keefir, mahl, morss, kakao
- Kisellid, pasteedid, või
- Kastmed, hapukoor, ketšup – ainult kui portsjon on 20, 30 või 50 g
- Kakao-kohupiim, banaani-kohupiim
- Salat
- Saiake: peenestatud ei saa (tükikaup)

## Peenestatud eraldi rida ON
- Supp (üldkogusest lahutada peenestatud kogus ja püreerida)
- Kartul, liha, makaronid, vahud, kohupiimavorm/-kook, kastmed ≥ 100 g jne

## Tükikaup, peenestatud juures kaal g
- Tükikaubal on PORTSJON kaalus (nt kalapala 4 tk = 100 g). Põhikogus näidatakse kg-des (nt 30,8 kg), tükkide arv (1232 tk) on ainult INFOKS.
- Õunakook 120 g (Aleksandr 25.11.2026; menüüs 1TK, kaal vaikimisi 120 g);
- Lõhevorm 150 g; kalapala, sardell, pihv, kanapihv, toorvorst, viiner 100 g (kaste mitte)

## Piimavaba rida (osakonniti) ON
- Pudrud, piim, keefir, jogurt, kohupiim, kakao, kohuke, hapukoor, frikadellikaste, karamellkissell
## Piimavaba rida EI OLE
- Juust, juustupasteet (laktoosivaba), vahukoor, või
- Hirsipuder (esmaspäeval) on tehtud ilma piimata, seega piimavaba rida pole vaja

## Vorm
- Üksuse rida: sulgudes tavatoidu arv (kliendid MIINUS peenestatud) ja selle kg, kõrval "+ peenestatud (arv) kg". Nt 1A (24) 3,6 kg + peenestatud (4) 0,6 kg.
- Piimavaba sama põhimõte: sulgudes tavatoit = kliendid − peenestatud − piimavaba; kõrval "+ piimavaba (arv) kg". Piimavaba = ainult mitte-peenestatud (peenestatud piimavabu eraldi rida pole, nad on peenestatud hulgas). Arv tuleb väljalt `mv` (osakonnad.json).
- Portsjoni kogust (nt kalapala 4 tk → 1 tk) saab äpis päeva kaupa muuta (avatud rea lahter „Portsjon“); kaal EI muutu (portsjon jääb nt 100 g, tk on ainult info). Muudatus kehtib ainult sellel päeval ja selles telefonis, „Lähtesta“ toob menüü väärtuse tagasi.
- KÕIGIL tükkides (tk) toitudel (banaan, kotlet, pannkook jne) on lahter „Portsjoni kaal (g)“: selle muutmine arvutab kaalu (kg) vastavalt tootele (nt 80 g → 24,64 kg); tk lahter on ainult info. Päeva kaupa, selles telefonis.
- Ühine salvestus (Google Apps Script, tools/google-skript.gs): PIN-iga (Seaded avatud) tehtud muudatused (osakondade arvud ja portsjonid/kaalud) näevad kõik kokad; kokad ei saa kirjutada. Käsitsi arvud kehtivad, kuni toidulehe andmed päriselt muutuvad. Sünkroon SYNC_URL on kokad/index.html alguses.

- Toidulehe tekstuuritabeli „märkus“ veerust (G6–G8) näidatakse äpis ainult toidu juhiseid (nt „lisandina keefir“), ilma sildita „Üldtoit/Püreeritud“. Dieedi kirjeldusi (PV, DB, laktoos, diabeet, …vaba), söötmist, sondi ega „Sööklas“ märkust ei näidata (Aleksandr 26.11.2026). Punane märgistus on välja lülitatud (SHOW_NEW_RED=false, 26.11.2026).
- Tarretis (nt KEEFIRITARRETIS, PUUVILJATARRETIS) on menüüs tükina (1TK), aga tüki kaal on 150 g – äpis infoks (Aleksandr 26.11.2026).
- Nädalate tsükkel nihutati: 30.11.2026 = Nädal 1 (Nädal 5 jäi vahele), edasi 07.12 = 2 jne. Varasemad nädalad vana tsükli järgi (23.11 = 4). (Aleksandr 26.11.2026)
- Eridieedid äpis ainult toidulehe realt „Eri / märkused“ (rida 31); lisamärked, VR ja märkuste veerg peidus (SHOW_ML=false). (Aleksandr 27.11.2026)

- Toidulehe lahter B32 igal osakonna lehel = „Teade kööki“ (kiireloomuline). Muutumisel ilmub äpis hüpik „📢 Teade kööki“. Tekst läbib nimede maskeerimise; sagedased lausealgussõnad on lubatud (ALLOW). (Aleksandr 17.12.2026)
