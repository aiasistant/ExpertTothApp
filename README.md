# ExpertTothApp

Google Táblázatokra és Google Apps Scriptre épülő rendelés- és gyártáskövető rendszer. A repó a táblázathoz kötött Apps Script-projekt forráskódját tartalmazza; a Google-oldali projekt és a GitHub között a `clasp` biztosítja a szinkronizációt.

## Jelenlegi állapot

A rendszer még fejlesztési, nem production állapotban van. Az első stabil kiadásig a fejlesztés közvetlenül a jelenlegi Google Táblázatban és a hozzá tartozó Apps Script-projektben is történhet. Minden érdemi módosítás után a Google-oldali forrást le kell húzni, ellenőrizni, majd Git-commitban rögzíteni, hogy bármely korábbi kódállapot visszaállítható legyen.

Az első stabil állapotot `v1.0.0` címkével kell megjelölni. Ettől kezdve a `main` ág kizárólag kiadható, ellenőrzött állapotot tartalmazhat.

## Fejlesztési folyamat az első stabil kiadásig

1. A módosítás elkészítése és kipróbálása a jelenlegi Apps Script-projektben és teszt-táblázatban.
2. A legfrissebb Google-oldali forrás átvétele: `clasp pull`.
3. A változások áttekintése: `git diff` és `clasp status`.
4. Rövid, egyértelmű commit készítése, majd feltöltés a `main` ágra.
5. Fontosabb mérföldkő előtt a táblázat adatainak külön biztonsági mentése.

Ebben az időszakban a `main` fejlődő állapotot tartalmazhat, ezért még nem tekintendő production ágnak.

## Fejlesztési folyamat a `v1.0.0` kiadástól

Minden új funkció és javítás külön ágon készül:

- `feature/rovid-leiras` – új funkció;
- `fix/rovid-leiras` – hibajavítás;
- `refactor/rovid-leiras` – működést nem változtató átszervezés;
- `docs/rovid-leiras` – dokumentáció.

Javasolt munkamenet:

```bash
git switch main
git pull
git switch -c feature/rovid-leiras
# fejlesztés, ellenőrzés, commitok
git push -u origin feature/rovid-leiras
```

Az ág Pull Requesten, áttekintésen és funkcionális teszten keresztül kerülhet a `main` ágba. Telepítés csak a friss `main` ágból történjen. Sikeres kiadáskor verziócímkét kell készíteni (például `v1.1.0` vagy `v1.1.1`). Hibás kiadásnál az előző címke kódja visszaállítható, majd `clasp push` paranccsal visszatölthető az Apps Script-projektbe.

## Google Apps Script szinkronizáció

A `.clasp.json` összeköti ezt a munkapéldányt a megfelelő Apps Script-projekttel. A Google-fiók helyi OAuth-hitelesítése (`.clasprc.json`) személyes adat, ezért tilos commitolni.

Gyakori parancsok:

```bash
clasp status       # a szinkronizálandó fájlok ellenőrzése
clasp pull         # Google Apps Script -> helyi repó
clasp push         # helyi repó -> Google Apps Script
```

`clasp push` előtt mindig ellenőrizni kell a megfelelő Git-ágat és a változásokat. A stabil kiadás után közvetlenül feature ágról production projektbe feltölteni nem szabad.

## Mit véd a Git – és mit nem

A Git a `.js`, `.html` és `appsscript.json` fájlok előzményeit őrzi. Nem menti automatikusan a Google Táblázat adatait, formázását, jogosultságait, telepített triggereit, Script Properties értékeit, Drive-fájljait vagy webalkalmazás-telepítéseit. Ezekhez külön mentési és visszaállítási eljárás szükséges.

## Biztonsági szabályok

- OAuth-token, jelszó, API-kulcs és más titok nem kerülhet a repóba.
- Éles ügyféladat nem használható fejlesztési tesztadatként.
- Nagyobb módosítás előtt készüljön táblázatmentés és ellenőrzött Git-commit.
- A jogosultságok, triggerek és Script Properties beállításai legyenek külön dokumentálva.

