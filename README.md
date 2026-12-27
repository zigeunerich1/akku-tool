# Akku-Tool

Windows-11-Programm, das den **Zustand des Laptop-Akkus selbst berechnet und überwacht** – inklusive Belastungstest mit CPU- und GPU-Volllast, Erkennung plötzlicher Ladestand-Sprünge (z. B. „50 % → 0 %“) und fester Ladegrenze für Dell-Laptops.

Kein Installer, keine .exe: Das Programm ist ein PowerShell-Skript mit eingebettetem C#-Code (WinForms), das beim Start kompiliert wird. Es läuft deshalb auch auf Rechnern, auf denen unsignierte Programme blockiert werden (z. B. Smart App Control).

## Funktionen

| Registerkarte | Inhalt |
|---|---|
| **Zustand** | Gesundheit in % (volle Kapazität ÷ Werkskapazität), Verschleiß, Bewertung, Laufzeit bei Ø-Verbrauch, persönliche Tipps, Google-Suche nach dem passenden Ersatzakku (Typnummer wird automatisch erkannt) |
| **Live & Messung** | Spannung, Strom, Leistung, Diagramm. Eigene Kapazitätsmessung per Energiezählung, Innenwiderstand aus Lastwechseln |
| **Belastungstest** | Volllast auf CPU, Intel-Grafik und NVIDIA-GPU (WebGL in Edge). Misst Spannungseinbruch, Innenwiderstand, ob die %-Anzeige stimmt und **bei wie viel % der Akku unter Last abschalten würde**. Sicherheitsabbruch unter 3,30 V/Zelle |
| **Sprünge & Abschaltungen** | Findet plötzliche Ladestand-Sprünge im Windows-Akkubericht, live und nach Notabschaltungen (Ereignisanzeige Kernel-Power 41 / 6008). Warnt bei zu niedriger Zellspannung: „Absturzgefahr – jetzt speichern!“ |
| **Verlauf & Prognose** | Kapazitätsverlauf mit Trendlinie und Prognose (wann 40 % / 30 % Gesundheit erreicht werden) |
| **Einstellungen** | Infobereich-Symbol mit Ladestand, Autostart, Lade-Erinnerungen (z. B. bei 80 % abstecken), feste Ladegrenze im **Dell-BIOS** |

## Voraussetzungen

- Windows 10/11 mit Akku (Laptop)
- Windows PowerShell 5.1 (vorinstalliert) und .NET Framework 4.x (vorinstalliert)
- Optional: Microsoft Edge (für GPU-Last), NVIDIA-Treiber mit `nvidia-smi` (für NVIDIA-Messwerte), Dell-Laptop mit BIOS-WMI (für die Ladegrenze)

## Starten

1. Repository herunterladen (grüner Knopf **Code → Download ZIP**) und entpacken.
2. Doppelklick auf **`Akku-Tool starten.cmd`**.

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

Messwerte und Einstellungen werden lokal unter `%LOCALAPPDATA%\AkkuTool` gespeichert. Es werden keine Daten ins Internet gesendet (Ausnahme: die Google-Suche, wenn du sie anklickst).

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
