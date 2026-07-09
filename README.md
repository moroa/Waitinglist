A szkript hat, jól elkülönített részből áll:
Konfiguráció — a fájlnevek, a klaszterszám, a zajszűrési küszöb (10 fő) és a winsorizálási határok mind egy helyen, felül állíthatók. A következő lekérdezésnél elég a CEL_FAJL átírása.
1. Adatbetöltés — a parse_nap és betolt kezeli a NEAK-export két lapelnevezését ('Ellátás típusa szerint' / 'Nyers adatok') és a pozíció szerinti oszlopolvasást (mert a fejlécek időnként változnak).
2. Jellemző-építés — az intézmény×lista egységek öt jellemzője, kommentekkel arról, mit mér a felszámolási idő, a trend és a medián–átlag rés.
3. Klaszterezés — a K-means a silhouette-diagnosztikával, és egy fontos robusztussági elem: a klaszterek átnevezése nem a K-means által adott (futásonként változó) sorszám alapján történik, hanem a profil-jellemzőkből (legnagyobb rés → K2, legmagasabb trend → K4 stb.). Így a K1–K4 címkék akkor is stabilak maradnak, ha új adaton futtatod.
4–5. Profil-összefoglaló és három diagram — a térkép, a dumbbell és a súly-ábrák a javított, jól látható stílussal.
Két dolgot érdemes tudni a használatához. A RANDOM_ST = 42 rögzíti a véletlenszám-generátort, tehát a futás determinisztikus és reprodukálható. A klaszter-átnevező logika viszont feltételezi, hogy a négy profiltípus elkülönül — ha egy jövőbeli adaton a szerkezet érdemben megváltozik (pl. a K2 rés-mintázata eltűnik), a címkézést érdemes lesz felülvizsgálni. Ezt a main() végén a profil-kiírás azonnal jelezné.

