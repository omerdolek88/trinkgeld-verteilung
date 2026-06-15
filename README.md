# Trinkgeldverteilung (Excel VBA)

Ein Excel-Tool mit VBA-Makro, das Trinkgeld automatisch und fair auf das Team verteilt — basierend auf den geleisteten Stunden und einem rollenabhängigen Faktor.

## Funktionen

- Automatische, gewichtete Verteilung des Gesamttrinkgelds per Makro-Ausführung.
- Berücksichtigt zwei dynamische Faktoren: geleistete Stunden und einen Rollen-Faktor (z. B. Koch, Kellner, Aushilfe).
- Das Ergebnis wird direkt in die Tabelle geschrieben.

## Funktionsweise

Für jede Person wird ein gewichteter Wert berechnet: `Stunden × Faktor`. Das Gesamttrinkgeld wird anschließend proportional zu diesen Werten verteilt:

`Anteil = Gesamttrinkgeld × (Stunden × Faktor) / Summe aller (Stunden × Faktor)`

## Aufbau der Tabelle

- Spalte A: Name
- Spalte B: Stunden
- Spalte C: Faktor (Rollen-Gewichtung)
- Spalte D: Anteil (EUR) — wird vom Makro gefüllt
- Zelle F2: Gesamttrinkgeld

## Nutzung

1. Die Datei `Trinkgeldverteilung.xlsm` in Excel öffnen (Makros aktivieren).
2. Namen, Stunden und Faktoren eintragen; Gesamttrinkgeld in Zelle F2 setzen.
3. Das Makro `TrinkgeldVerteilen` ausführen (Extras → Makro → Makros) — Spalte D wird automatisch berechnet.

## Dateien

- `Trinkgeldverteilung.xlsm` — Excel-Datei mit dem Makro
- `TrinkgeldVerteilen.bas` — der VBA-Quellcode zum Nachlesen

## Motivation & Lernziel

Motiviert durch eine reale Aufgabe aus dem Backoffice eines Restaurants, entstand dieses Projekt, um die Automatisierung wiederkehrender Berechnungsprozesse mit Excel-VBA praktisch umzusetzen. Dadurch konnte in einem einfachen Prozess durch eine kleine Automatisierung eine spürbare Zeitersparnis erzielt werden — von der Verarbeitung tabellarischer Daten bis zu einer gewichteten, nachvollziehbaren Verteilungslogik.
