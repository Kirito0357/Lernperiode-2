

# Lernperiode-2

# Fertiges Programm

Mein Programm ist eine Datenbank für Elden Ring. Im Hauptmenü kann man zwischen Ausrüstung, Nutz-Items, Bossen, Gegnern und dem Zufalls-Build wählen. Alle Daten kommen aus einer Excel-Datei. Es gibt eine deutsche und eine englische Version, und mit dem Knopf «English» / «Deutsch» wechselt man die Sprache. Die gewählte Sprache bleibt gespeichert.

Im Ausrüstungs-Fenster wählt man eine Nahkampfwaffe, eine Fernkampfwaffe oder einen Katalysator und vier Rüstungsteile. Mit den eigenen Stats und der Verbesserungsstufe berechnet das Programm die Angriffskraft. Die Werte sind eine Schätzung. Fehlen Anforderungen, gibt es einen Abzug. Unten wird das Gesamtgewicht mit der Gewichtsklasse angezeigt. Eine Startklasse setzt die Stats auf ihre Startwerte. «Top 10 Waffen» zeigt die stärksten Waffen für die eigenen Stats. «Rüstung optimieren» wählt die Rüstung mit der höchsten physischen Abwehr für eine Gewichtsklasse. Im Waffenvergleich stehen zwei Waffen nebeneinander, und in der Mitte steht, welche wo besser ist.

Waffen kann man als Favorit speichern und im Favoriten-Fenster mit den aktuellen Stats ansehen. Im Boss-Fenster kann man Bosse als besiegt abhaken und nur die fehlenden anzeigen lassen. Man kann auch die eigenen Tode pro Boss zählen und sich eine Rangliste anzeigen lassen. Der Zufalls-Build würfelt Waffen, Rüstung, vier Talismane und eine Geisterasche, jeweils mit Bild. Die Tagesherausforderung gibt jeden Tag eine neue Challenge, die man abhaken kann.

In den Fenstern Bosse, Gegner und Nutz-Items gibt es ein Suchfeld. Bei nur einem Treffer wird er direkt angezeigt. Alle Listen sind alphabetisch sortiert. Mit Esc schliesst man ein Fenster, und mit Strg+C kopiert man die angezeigten Infos. Die Bilder werden beim Anzeigen aus dem Elden Ring Wiki geladen, darum braucht man dafür Internet.

Man kann mehrere Charaktere anlegen. Jeder Charakter hat eigene Stats, Favoriten, besiegte Bosse, Tode und Tagesherausforderungen. Diese Daten werden unter `%APPDATA%\Elden Ring Datenbank\` als Textdateien gespeichert. Die Daten selbst stehen in `Waffen_Datenbank Offiziell.xlsx` und `Waffen_Datenbank Englisch.xlsx`, die beide neben dem Programm liegen müssen.

<img width="383" height="296" alt="image" src="https://github.com/user-attachments/assets/c51dc376-c39a-419d-b81e-65bc0585cd7e" />

## 16.10.26 
- [x] Excel Datei fixen
- [x] Anfangen mit Rüstungsauswahl
- Ich habe heute die Zeit damit verbracht, die Excel Datei, die im Programm eingefügt ist zu überarbeiten da es bei manchen Sachen fehler hatte.

## 23.10.26
- [x] Alle Kopfbedeckungen in die excel Datei (mit Stats)
- [x] Alle Brustplattem in die Excel Datei (mit stats)
- [x] Alle beinschützer in die Excel Datei (mit stats)
- [x] Alle Armschützer in die Excel datei (mit stats)
- Ich habe heute alle Rüstungsteile im Game mit ihren Werten in die Excel Datei gelegt die mit meinem Programm verbunden ist. Dazu habe ich leichte Änderungen an dem Layout gemacht, was die listBoxen zuerst invisible macht und sobald was in der jeweilig vorherigen comboBox ausgewählt wurde visible macht.

## 30.10.26
- [x] Hausaufgabe: Alle Talismane in die Excel Datei einfügen
- [x] Alle Spells in die Excel Datei einfügen
- [x] Auswahl des ungefähren gewichts der Ausrüstung 
- [x] Alle Fertigkeiten (Ashes of war) der Waffen einfügen
- [x] Fotos hinzufügen (screenshots von mir)
- Heute habe ich die ganzen spells in die Excel Datei eingefügt und eine ListBox die das addierte Gewicht der Ausrüstung herausgibt.
  Dazu habe ich noch 3 weitere ListBoxen eingefügt um ein ganzes Rüstungsset zusammenzustellen. Ausserdem habe ich die fehlenden Fertigkeiten der Waffen eingefügt. Und daher dass ich einen wichtigen Teil meines Codes mit Claude gemacht habe, habe ich mich informiert wie dieser Code eigentlich genau funktioniert, da ich nicht einfach ein Programm machen kann bei dem ich nicht verstehe was im Code passiert.

## 06.11.26
- [x] Fotos Hinzufügen
- [x] Stats und Einfluss der Stats einfügen
- [x] Design ändern
- [x] Code optimieren
- [x] Code Studieren?
- Heute habe ich den Code so erweiteret, dass man seine Stats angeben kann und es dann den Schaden mit den jeweiligen Stats anzeigt. Das Design habe ich auch geändert, denn jetzt ist die Schrift so ein Gold oder Gelb und der Hintergrund ist Schwarz. Den Code hat mir Claude optimiert aber ich habe danach den geänderten Code studiert den mir Claude erklärt hat. Fotos habe ich auch welche gemacht, aber noch bei weitem nicht alle.

## 13.11.26
- [x] Fotos hinzufügen
- [x] Gewicht Stat einfügen lassen um das Gewicht zu bestimmen
- [x] Alle usage Items einfügen
- [x] Alle Geister einfügen
- [x] Anzeigen Ändern für bessere Platznutzung
- Heute habe ich eine der Listboxen überarbeitet, dass es jetzt das Gewicht an den Ausdauer Stat anzeigt und herausgibt ob es leichtes, mittleres oder hohes Gewicht ist das man im Moment ausgewählt hat. Die Anordnung der Boxen habe ich auch verbessert und jetzt sieht es etwas übersichtlicher wie vorher aus. Die ganzen Items und Geister habe ich jedoch nicht alle reinbekommen. Bei den Fotos bin ich immernoch nicht sehr weit

## 20.11.26
- [x] Alle usage Items einfügen
- [x] Alle Geister einfügem
- [x] Anfangen mit einem Hauptmenü
- [x] Boss Datenbank machen
- Heute habe ich alle Usage Items in meine Excel Datei eingefügt und ein paar weitere comboBoxen. Dazu habe ich noch ein Hauptmenü gemacht und ein Favoriten Feature.

- ## 27.11.26
- [x] Alle Geister einfügen
- [x] Boss Datenbank machen
- [x] QOF Features einfügen
- [x] Hauptmenü überarbeiten
- heute habe ich das Design der ComboBoxen und ListBoxen geändert dass es nicht mehr von geraden Linien abgegrenzt wird somndern wie einen flüssigen Übergang von Box zum Hintergrund. Dazu habe ich auch alle Bosse im Game in die Excel Datei eingefügt mit stärken und schwächen und kurzen Beschreibungen. Dazu habe ich alle Fotos der Items eingefügt.

- ## 04.12.26
- [x] QOF Features einfügen
- [x] Erste paar hundert Zeilen Code ändern (HA)
- [x] Waffenverbesserungen einfügen (HA)
- [x] Gegner Datenbank einfügen
- [x] Sprache auswahl machen
- Heute habe ich ein Feature eingefügt, mit dem man jetzt mit esc aus der seite gehen kann, ein Feature mit dem man eine Suchleiste hat und die letzte Suche wird gespeichert. Alle Gegner habe ich eingefügt und auf der Startseite als Auswahl gegeben. Dazu habe ich noch eine Funktion mit der man zwischen Englisch und Deutsch wechseln kann gemacht.

-  ## 11.12.26
- [x] Waffenvergleich möglichkeit
- [ ] Ideales Gewicht
- [x] Checkliste für Bosse machen
- [x] Sortier Funktion (HA)
- [x] Zuffals-Build (HA)

Heute habe ich eine Checkliste für Bosse eingefügt, bei der man besiegte Bosse abhaken kann. dazu habe ich noch ein Feature zum Waffenvergleich eingügt.
- ## 18.12.26
- [x] Klassen Startwerte
- [x] Tagesherausforderung
- [x] Boss Tagebuch mit Toden
- [x] Mehrere gespeicherte Charaktere
- [x] Waffen Rangliste für Stats
- [x] Gerwichtsoptimierer
