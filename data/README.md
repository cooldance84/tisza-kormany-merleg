# Adatfájlok

A könyvtár a TISZA-kormány mérleg aktuális, géppel is könnyen feldolgozható CSV-változatait tartalmazza.

- **TISZA_merleg.csv** – a teljes mérleg, 59 tétellel
- **Osszefoglalo.csv** – státuszok, jelentésük és tételszámuk
- **Forrasjegyzek.csv** – kiemelt források
- **TISZA_kormany_merleg.xlsx** – ugyanez Excel-munkafüzetként (plusz *Projekt* munkalap)

**Állapot:** első snapshot 2026-10-19, frissítések 2026-11-02, 2026-11-24, 2026-11-27, 2026-12-01, 2026-12-03, 2026-12-06, 2026-12-07, 2026-12-08, 2026-12-09, 2026-12-10, 2026-12-12, 2026-12-18, 2026-12-21, 2026-12-24 és 2026-12-29. Tételenként az `Utolsó ellenőrzés` oszlop mutatja, mikor vetették össze utoljára a forrásokkal; a változások a [`CHANGELOG.md`](../CHANGELOG.md)-ben vannak.

A sorokban szereplő státuszok az adott snapshot időpontjának állapotát mutatják. Egy későbbi bejelentés, jogszabály vagy végrehajtási adat a státuszt megváltoztathatja.

A CSV-formátum szándékos: GitHubon jól diffelhető, kereshető és géppel feldolgozható. Kódolás: UTF-8, sorvég: LF, elválasztó: vessző.

## TISZA_merleg.csv

| Oszlop | Tartalom |
|---|---|
| `ID` | Sorszám, 1-től hézag nélkül |
| `Terület` | Téma rövid neve |
| `Probléma / vállalás` | A kiinduló probléma vagy a vállalás |
| `Mi történt a kormányváltás óta?` | A snapshot-dátumig ellenőrizhető fejlemények |
| `Státusz` | Az `Osszefoglalo.csv` egyik státusza, emojival együtt |
| `Kapcsolódó TISZA-programvállalás` | Idézet vagy összefoglaló a programból |
| `Forrás / ellenőrzés` | Soronként egy link, opcionális címkével: `Program: https://…`, `Program-összefoglaló: https://…` |
| `Vállalt határidő` | Kötelező. A program szövegében szereplő határidő (pl. `azonnal`, `2030-ra`); `első intézkedések`, ha a vállalás a program „első intézkedések” listájában szerepel (10–11. o.); `nincs megadva`, ha a program nem nevez meg határidőt. A határidőkhöz tartozó szabályokat a fő [README](../README.md) „Határidők és a tételek életciklusa” szakasza írja le |
| `Utolsó ellenőrzés` | `ÉÉÉÉ-HH-NN` – amikor a tétel státuszát utoljára vetették össze a forrásokkal |

Egy cellában több forrás is lehet, ilyenkor soronként egy szerepel (idézőjeles, többsoros CSV-mező).

## Osszefoglalo.csv

`Státusz`, `Jelentés`, `Tételek száma` – a státuszok listája egyben az engedélyezett értékkészlet a `TISZA_merleg.csv` *Státusz* oszlopához. A darabszámokat a [`scripts/validate.ps1`](../scripts/validate.ps1) összeveti a mérleggel. A módszertani megjegyzések a fő [README](../README.md)-ben vannak.

## Forrasjegyzek.csv

`Forrás`, `Típus`, `Mire használjuk?`, `Megjegyzés`, `Link` – a `Megjegyzés` szöveges, a linkek a `Link` oszlopban vannak (több link esetén soronként egy).

## Excel-munkafüzet

A *TISZA mérleg* és a *Forrásjegyzék* munkalapnak cellára egyeznie kell a megfelelő CSV-vel; az *Összefoglaló* munkalap a darabszámokat `COUNTIF` képlettel, a teljes *Státusz* oszlopra számolja. A munkafüzetet a [`scripts/sync_xlsx.ps1`](../scripts/sync_xlsx.ps1) állítja elő a CSV-kből (a formázás megmarad); kézi Excel-szerkesztés helyett ezt futtasd, az eltérést a validátor jelzi. A szkript az *Összefoglaló* címében és a *Projekt* munkalap „Utolsó frissítés” sorában a legkésőbbi `Utolsó ellenőrzés` dátumát írja be, a *Projekt* lap „Tételek száma” sorába pedig a tételszámot.

Formázás, amelyet a szkript minden futáskor beállít:

- **Színezés státusz szerint:** a *TISZA mérleg* minden sora a státuszának színét kapja. A színeket az *Összefoglaló* darabszám-táblázata adja (✅ zöld, ↗️ és 🔄 világoskék, 🟦 kék, ⏳ szürke, ⚠️ sárga, ❌ piros); ugyanezt kapja a jelmagyarázat is. Más szín beállításához elég az *Összefoglaló* táblázatában átszínezni a státusz celláját, majd újra futtatni a szkriptet.
- **Rögzített sor és oszlopok:** a fejléc és az A–B oszlop (ID, Terület) jobbra és lefelé görgetéskor is látható marad.

A fájlnév szándékosan dátum nélküli (2026. november 24-ig `TISZA_kormany_merleg_2026-10-19.xlsx` volt), így a rá mutató hivatkozások frissítéskor sem változnak; a frissítés dátuma a munkalapokon látható.
