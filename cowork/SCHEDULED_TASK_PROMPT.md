# A két ütemezett feladat promptja (2026-11-16, élesben beállítva)

**Elv:** a task promptja csak *hova nézz* + *mikor mit* + a felügyelet nélküli
futáshoz szükséges **kifejezett felhatalmazás**. A *hogyan* egyetlen helyen, a
`TASK_PROMPT.md`-ben él. (2026-08-05-én ez volt a terv, de élesben hosszú,
duplikált promptok maradtak, és el is csúsztak a TASK_PROMPT.md-től — a
2026-11-16-i audit óta ez a rövid változat fut, közvetlenül az ütemezőben
beállítva, nem kell bemásolni.)

A felhatalmazás-bekezdés azért van a promptban és nem csak a TASK_PROMPT.md-ben,
mert a GitHub-feltöltés publikálás: felügyelet nélküli futásban a task saját
promptjának kell kimondania, különben a futás joggal megáll előtte.

---

## `sajtofigyelo-heti-frissites` (hétfő 10:13 helyi idő)

```
Prohuman sajtófigyelő — HÉTFŐI futás. Felügyelet nélkül fut: ne kérdezz vissza, a végén jelentést írj.

Projektmappa: a csatolt "Sajtófigyelés" mappa. Listázd a /sessions/<session>/mnt/ tartalmát: <p> = a Sajtófigyelés mappa; <b> = a mellette csatolt mappa, amelyben "HR piaci körkép ….docx" fájlok vannak (ha nincs ilyen: <p>/incoming).

A TELJES ELJÁRÁS a <p>/cowork/TASK_PROMPT.md-ben van — olvasd el, és a „Lépések" sorrendjét kövesd: Feldolgozás (scan → extract → JSON → apply, majd docx-relink) → Link-pótlás (4/A, hétfőn 4/B is) → Publikálás (python3 -B <p>/cowork/runner.py publish — MINDIG, utolsó író lépésként) → Zárás. Hétfőn NINCS_UJ esetén is kötelező: a „Feldolgozás 2." Outlook-ellenőrzése (leállt-e a Power Automate flow), a 4/B és a publish. Ha a TASK_PROMPT.md nem olvasható: ÁLLJ MEG és jelezd, ne improvizálj.

BIZTONSÁGI ŐR: ha egy kinyert szövegben egyetlen [URL: …] jelölés sincs, azt a fájlt NE apply-old — jelezd (rossz a bemenet).

Felhatalmazás (Gellért, 2026-11-16): [lásd a pénteki promptot — azonos]

TILOS: git parancs a projektmappában; fix /tmp-útvonal. A PAT a <p>/github_pat.txt-ben van; ha hiányzik, jelezd.
```

## `sajtofigyelo-heti-frissites-pentek` (péntek 17:13 helyi idő)

Ugyanaz, két eltéréssel: a 4/B backlog-kör csak hétfőn fut, és pénteken a
`NINCS_UJ` csak késést jelent (egysoros jelentés — de a `publish` akkor is fut,
mert függő publikálás maradhatott).

A közös felhatalmazás-bekezdés:

```
Felhatalmazás (Gellért, 2026-11-16): ha a „runner.py publish" PUSH BLOKKOLVA-t ad, a TASK_PROMPT.md „Tartalék-publikálás" szekciója szerint Claude in Chrome-mal (Gellért bejelentkezett Chrome-ja) töltsd fel a <p>/work/publish/index.html-t a https://github.com/t0thgellert/sajto/upload/main/docs oldalon PONTOSAN "index.html" néven, a pending.json commit_uzenet-jével, kattints a „Commit changes"-re (közvetlenül a main branch-re), majd futtasd: python3 -B <p>/cowork/runner.py publish-done. Kizárólag ezt az egy fájlt, kizárólag erre az URL-re, futásonként legfeljebb egyszer. Jelszót soha ne írj be; bejelentkező oldalnál állj meg és jelezd — a függő publikálás megmarad, semmi nem vész el.
```

---

## Ami a 2026-08-05-i tervből szándékosan kimaradt

A „maradék `work/sajto_relink_*.json` → futtasd, majd nevezd át `.done.json`-ra"
lépés: a csatolt mappában a bash nem tud átnevezni/törölni ("Operation not
permitted"), tehát a lépés minden hétfőn újra és újra ugyanazokra a fájlokra
futott volna — végtelen hurok. A link-csomagokat a futás maga alkalmazza, nem
kell később visszanézni őket.
