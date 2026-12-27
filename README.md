# Akku-Tool

Windows-11-Programm, das den **Zustand des Laptop-Akkus selbst berechnet und überwacht** – inklusive Belastungstest mit CPU- und GPU-Volllast, Erkennung plötzlicher Ladestand-Sprünge (z. B. „50 % → 0 %“) und fester Ladegrenze für Dell-Laptops.

## ⬇️ Download

**[Akku-Tool.zip herunterladen](https://github.com/zigeunerich1/akku-tool/releases/latest/download/Akku-Tool.zip)** – ein Klick, dann entpacken und **`Akku-Tool starten.cmd`** doppelklicken.

Scharfe Darstellung auch bei Windows-Skalierung (125 %, 150 %). Kein Installer, keine .exe: Das Programm ist ein PowerShell-Skript mit eingebettetem C#-Code (WinForms), das beim Start kompiliert wird. Es läuft deshalb auch auf Rechnern, auf denen unsignierte Programme blockiert werden (z. B. Smart App Control).

## Funktionen

Moderne Oberfläche mit Seitenleiste, Gesundheits-Ring und Kacheln – hell, dunkel oder automatisch wie Windows. Tastenkürzel: Strg+1 … Strg+7 wechseln die Seite, F5 aktualisiert.

| Seite | Inhalt |
|---|---|
| **Übersicht** | Kacheln für Gesundheit, Kapazität, Ladestand (inkl. realistischem Wert aus der Spannung) und sichere Restlaufzeit; Akku-Details, persönliche Tipps, Google-Suche nach dem passenden Ersatzakku (Typnummer wird automatisch erkannt) |
| **Laden** | Ladeleistung, Zeit bis 80 % / 100 %, Ladekurve, Vergleich verschiedener Netzteile/Kabel, Warnung „Netzteil reicht nicht“, wenn der Akku trotz Netzteil entladen wird |
| **Info-Karten** | Jede Kachel hat ein ⓘ: Ein Klick öffnet eine Karte mit „Was bedeutet das?“, dem Optimalwert und dem eigenen aktuellen Wert |
| **Abschalt-Warnung** | Kennt das Tool aus den Belastungstests die Abschaltgrenze (vorsichtigster Wert der letzten 3 Tests), warnt es im Akkubetrieb 5 % vorher per Benachrichtigung. Bei wenig Last wird die Grenze entsprechend tiefer angesetzt; Tray-Symbol und Ring werden rot |
| **Live & Messung** | Spannung, Strom, Leistung, Zellspannung, Diagramm. Eigene Kapazitätsmessung per Energiezählung, Innenwiderstand aus Lastwechseln, die größten Stromfresser (Programme mit der meisten Prozessorlast) |
| **Belastungstest** | Volllast auf CPU, Intel-Grafik und NVIDIA-GPU (WebGL in Edge). Misst Spannungseinbruch, Innenwiderstand, ob die %-Anzeige stimmt und **bei wie viel % der Akku unter Last abschalten würde**. Sicherheitsabbruch unter 3,30 V/Zelle |
| **Sprünge & Abschaltungen** | Findet plötzliche Ladestand-Sprünge im Windows-Akkubericht, live und nach Notabschaltungen (Ereignisanzeige Kernel-Power 41 / 6008). Warnt bei zu niedriger Zellspannung: „Absturzgefahr – jetzt speichern!“ |
| **Verlauf & Prognose** | Kapazitätsverlauf mit Trendlinie und Prognose (wann 40 % / 30 % Gesundheit erreicht werden) |
| **Akkubericht** | Knopf „Bericht speichern“: Kacheln mit den wichtigsten Werten, Verlaufsdiagramm, Sprünge, Belastungstests und eigene Messungen in einer HTML-Datei – z. B. für Händler, Werkstatt oder Garantiefall |
| **Einstellungen** | Design (hell/dunkel/wie Windows), Infobereich-Symbol mit Ladestand, Autostart, Lade-Erinnerungen (z. B. bei 80 % abstecken), feste Ladegrenze im **Dell-BIOS**, Kalibrier-Assistent |

**Infobereich:** Linksklick öffnet das Fenster, Rechtsklick zeigt Ladestand/Gesundheit und springt direkt zu Laden, Belastungstest oder Sprüngen. Der Tooltip zeigt Restlaufzeit bzw. Zeit bis 80 %. Ein zweiter Programmstart holt das laufende Fenster nach vorne.

Das Fenster merkt sich Position, Größe und zuletzt geöffnete Seite. Im Hintergrund wird nur gemessen, nicht gezeichnet (ca. 0,3 % CPU-Last). Unerwartete Fehler landen in `fehler.log` statt in einem Absturzdialog.

## Voraussetzungen

- Windows 10/11 mit Akku (Laptop)
- Windows PowerShell 5.1 (vorinstalliert) und .NET Framework 4.x (vorinstalliert)
- Optional: Microsoft Edge (für GPU-Last), NVIDIA-Treiber mit `nvidia-smi` (für NVIDIA-Messwerte), Dell-Laptop mit BIOS-WMI (für die Ladegrenze)

## Starten

1. **[Akku-Tool.zip herunterladen](https://github.com/zigeunerich1/akku-tool/releases/latest/download/Akku-Tool.zip)** und entpacken (Rechtsklick → *Alle extrahieren*).
2. Doppelklick auf **`Akku-Tool starten.cmd`**.
3. Falls Windows „Der Computer wurde durch Windows geschützt“ meldet: *Weitere Informationen* → *Trotzdem ausführen*. Das Skript gibt danach die übrigen Dateien selbst frei.

Der erste Start dauert ein paar Sekunden (der C#-Code wird einmal kompiliert), danach startet es in unter einer Sekunde.

Alternativ in PowerShell:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -STA -File .\AkkuTool.ps1
```

Ohne Fenster im Infobereich starten: Parameter `-Minimiert` anhängen (so nutzt es auch die Autostart-Option).

## Dateien

| Datei | Zweck |
|---|---|
| `AkkuTool.ps1` | Startskript, kompiliert `AkkuTool.cs` per `Add-Type` |
| `AkkuTool.cs` | Das eigentliche Programm (C# 5, WinForms) |
| `DellLadegrenze.ps1` | Liest/setzt die Dell-Ladekonfiguration im BIOS (wird mit Administratorrechten gestartet) |
| `gpulast.html` | WebGL2-Shader für die GPU-Last im Belastungstest |
| `Akku-Tool starten.cmd` | Start per Doppelklick |

Messwerte und Einstellungen werden lokal unter `%LOCALAPPDATA%\AkkuTool` gespeichert. Dort liegt im Ordner `cache` auch das kompilierte Programm – so startet das Tool in ca. 0,3 s; nach einer Änderung an `AkkuTool.cs` wird automatisch neu kompiliert. Es werden keine Daten ins Internet gesendet (Ausnahme: die Google-Suche, wenn du sie anklickst).

## Datenquellen

- WMI `root\wmi`: `BatteryStatus`, `BatteryFullChargedCapacity`, `BatteryCycleCount`
- `powercfg /batteryreport /xml`: Werkskapazität, Kapazitätsverlauf, Nutzungsliste
- Ereignisanzeige (System): unerwartete Abschaltungen
- `nvidia-smi`: GPU-Auslastung und -Leistung

## Hinweise

- Innenwiderstand, „Ladestand laut Spannung“ und Abschalt-Prognose sind **Schätzwerte**: Die Akku-Elektronik glättet und verzögert ihre Messwerte, und die Ruhespannungskurve ist eine typische Lithium-Kurve.
- Der Belastungstest belastet einen schwachen Akku stark – vorher alles speichern.
- Das Ändern der BIOS-Ladegrenze erfolgt auf eigene Verantwortung; die Einstellung lässt sich jederzeit im Tool oder im BIOS (F2) zurücksetzen.

## Lizenz

MIT – siehe [LICENSE](LICENSE).
