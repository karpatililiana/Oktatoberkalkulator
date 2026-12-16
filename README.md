# Pedagógus bérkalkulátor

## A program célja

A program Excel-fájlban szereplő megtartott tanórák alapján készít bérkimutatást.
Összesíti a pedagógusok óráit, majd kiszámolja a fizetendő bruttó összeget.
Az elmaradt órákat nem veszi figyelembe.

## Bemeneti Excel-fájl

A program az Excel-fájl első munkalapját olvassa be. Az első sorban a következő oszlopneveknek kell szerepelniük:

- Óra kezdete
- Eredeti pedagógus
- Helyettesítő pedagógus
- Osztály csoport
- Tantárgy

## A program működése

1. Bekéri a forrás Excel-fájl elérési útját.
2. Bekéri a bruttó órabért forint/óra formában.
3. Beolvassa az Excel-fájl első munkalapját.
4. Kiválasztja a megtartott órákat, az elmaradtakat kihagyja.
5. Ha van helyettesítő pedagógus, az ő nevét használja.
6. Ha nincs helyettesítő, az eredeti pedagógus nevét veszi figyelembe.
7. Pedagógus, osztály és tantárgy szerint összesíti az órákat.
8. Elkészíti a bérkimutatást.

## Kimeneti fájl

A kimutatás a forrásfájl mappájába kerül:

`Pedagogus_berkimutatas.xlsx`

A fájlban szerepel az oktató neve, az osztály és csoport, a tantárgy, az órák száma, az időpontok és a fizetendő bruttó összeg.

## Indítás

1. Nyisd meg a projektet a fejlesztői környezetben.
2. Telepítsd a `ClosedXML` csomagot.
3. Indítsd el a programot.
4. Add meg a kért adatokat.
5. Keresd meg a létrejött kimutatást a forrásfájl mappájában.

## Megjegyzés

A megadott kódrészlet vége hiányosnak tűnik, ezért a program javításra szorulhat, mielőtt lefordul és elindul.