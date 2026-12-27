using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Management;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

namespace AkkuTool
{
    // ---------------------------------------------------------------- Messwerte
    public class Werte
    {
        public DateTime Zeit;
        public bool Ok;
        public long Restkap = -1;     // mWh
        public long Vollkap = -1;     // mWh
        public long Spannung = -1;    // mV
        public long Leistung;         // mW, + = Entladen, - = Laden
        public bool Laedt, Entlaedt, Netz;
        public int Zyklen = -1;
    }

    public class HistPunkt
    {
        public DateTime Datum;
        public long Voll;
        public long Design;
    }

    public class Sprung
    {
        public DateTime Zeit;
        public double Von = double.NaN, Bis = double.NaN;      // Ladestand in %
        public double Spannung = double.NaN, Leistung = double.NaN;   // vorher: V gesamt, W
        public string Art = "", Quelle = "";
    }

    public class Stammdaten
    {
        public int Zellen = 0;                 // Zellen in Reihe (aus Nennspannung)
        public List<Sprung> HistSpruenge = new List<Sprung>();
        public long Design = -1;
        public string Name = "", Hersteller = "", Chemie = "", Serie = "";
        public int Zyklen = -1;
        public List<HistPunkt> Verlauf = new List<HistPunkt>();
        public string Fehler = "";
        public string Laptop = "";
        public double NetzStunden, AkkuStunden;   // aus dem Windows-Akkubericht

        // Akkutyp fuer die Suche, z. B. "DELL M59JH12" -> "M59JH" (Dell-Teilenummern haben 5 Zeichen)
        public string Typ
        {
            get
            {
                string n = (Name ?? "").Trim();
                var m = System.Text.RegularExpressions.Regex.Match(n, @"^DELL\s+([0-9A-Z]{5})[0-9A-Z]*$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                if (m.Success) return m.Groups[1].Value.ToUpperInvariant();
                return n;
            }
        }

        public string Suchbegriff
        {
            get
            {
                string q = Typ;
                if (q == "") q = Hersteller;
                q += " Akku";
                if (Laptop != "") q += " " + Laptop;
                return q.Trim();
            }
        }
    }

    public static class Akku
    {
        static long Num(object o)
        {
            if (o == null) return -1;
            try
            {
                long v = Convert.ToInt64(o);
                if (v < 0 || v >= 0x7FFFFFFF) return -1;
                return v;
            }
            catch { return -1; }
        }

        static ManagementScope wmiScope;
        static ManagementObject Erstes(string klasse)
        {
            try
            {
                if (wmiScope == null) { wmiScope = new ManagementScope(@"root\wmi"); wmiScope.Connect(); }
                using (var s = new ManagementObjectSearcher(wmiScope, new ObjectQuery("SELECT * FROM " + klasse)))
                    foreach (ManagementObject m in s.Get()) return m;
            }
            catch { }
            return null;
        }

        public static Werte Lesen()
        {
            var w = new Werte();
            w.Zeit = DateTime.Now;
            var st = Erstes("BatteryStatus");
            if (st != null)
            {
                w.Restkap = Num(st["RemainingCapacity"]);
                w.Spannung = Num(st["Voltage"]);
                long d = Num(st["DischargeRate"]);
                long c = Num(st["ChargeRate"]);
                w.Laedt = Convert.ToBoolean(st["Charging"]);
                w.Entlaedt = Convert.ToBoolean(st["Discharging"]);
                w.Netz = Convert.ToBoolean(st["PowerOnline"]);
                if (w.Entlaedt) w.Leistung = Math.Max(d, 0);
                else if (w.Laedt) w.Leistung = -Math.Max(c, 0);
                w.Ok = true;
            }
            // aendern sich kaum -> nur einmal pro Minute abfragen (spart CPU)
            if ((w.Zeit - statikZeit).TotalSeconds > 60 || statikVoll <= 0)
            {
                statikZeit = w.Zeit;
                var fc = Erstes("BatteryFullChargedCapacity");
                statikVoll = fc != null ? Num(fc["FullChargedCapacity"]) : -1;
                var cc = Erstes("BatteryCycleCount");
                statikZyklen = cc != null ? (int)Num(cc["CycleCount"]) : -1;
            }
            w.Vollkap = statikVoll; w.Zyklen = statikZyklen;
            return w;
        }
        static DateTime statikZeit = DateTime.MinValue; static long statikVoll = -1; static int statikZyklen = -1;

        static string A(XmlElement e, string n) { return e.HasAttribute(n) ? e.GetAttribute(n) : ""; }
        static string K(XmlElement e, string n)
        {
            foreach (XmlNode c in e.ChildNodes) if (c.LocalName == n) return c.InnerText.Trim();
            return "";
        }
        static long L(string s) { long v; return long.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : -1; }

        // Stammdaten + Verlauf aus "powercfg /batteryreport /xml" (braucht keine Adminrechte)
        public static Stammdaten StammdatenLesen(string ordner)
        {
            var sd = new Stammdaten();
            var st = Erstes("BatteryStaticData");   // klappt meist nur als Admin
            if (st != null)
            {
                sd.Design = Num(st["DesignedCapacity"]);
                try { sd.Name = Convert.ToString(st["DeviceName"]); sd.Hersteller = Convert.ToString(st["ManufactureName"]); } catch { }
            }
            try
            {
                string xml = Path.Combine(ordner, "batteryreport.xml");
                var psi = new ProcessStartInfo("powercfg", "/batteryreport /xml /output \"" + xml + "\"");
                psi.CreateNoWindow = true; psi.UseShellExecute = false;
                psi.RedirectStandardOutput = true; psi.RedirectStandardError = true;
                using (var p = Process.Start(psi)) { p.StandardOutput.ReadToEnd(); p.WaitForExit(30000); }
                var doc = new XmlDocument();
                doc.Load(xml);
                foreach (XmlNode n in doc.GetElementsByTagName("Battery"))
                {
                    var e = n as XmlElement; if (e == null) continue;
                    if (sd.Design <= 0) sd.Design = L(K(e, "DesignCapacity"));
                    if (sd.Name == "") sd.Name = K(e, "Id");
                    if (sd.Hersteller == "") sd.Hersteller = K(e, "Manufacturer");
                    sd.Chemie = K(e, "Chemistry");
                    sd.Serie = K(e, "SerialNumber");
                    sd.Zyklen = (int)L(K(e, "CycleCount"));
                    break;
                }
                foreach (XmlNode n in doc.GetElementsByTagName("HistoryEntry"))
                {
                    var e = n as XmlElement; if (e == null) continue;
                    var h = new HistPunkt();
                    DateTime d;
                    string ds = A(e, "LocalEndDate"); if (ds == "") ds = A(e, "LocalStartDate");
                    if (!DateTime.TryParse(ds, CultureInfo.InvariantCulture, DateTimeStyles.None, out d)) continue;
                    h.Datum = d;
                    h.Voll = L(A(e, "FullChargeCapacity"));
                    h.Design = L(A(e, "DesignCapacity"));
                    if (h.Voll > 0) sd.Verlauf.Add(h);
                    sd.NetzStunden += Std(A(e, "ActiveAcTime")) + Std(A(e, "CsAcTime"));
                    sd.AkkuStunden += Std(A(e, "ActiveDcTime")) + Std(A(e, "CsDcTime"));
                }
                sd.Verlauf.Sort(delegate (HistPunkt a, HistPunkt b) { return a.Datum.CompareTo(b.Datum); });

                // Verdaechtige Spruenge in der Nutzungsliste des Windows-Akkuberichts suchen:
                // aktiver Akkubetrieb, Ladestand faellt >= 15 Punkte, rechnerisch > 45 W noetig
                var u = new List<XmlElement>();
                foreach (XmlNode n in doc.GetElementsByTagName("UsageEntry")) { var e = n as XmlElement; if (e != null) u.Add(e); }
                for (int i = 0; i + 1 < u.Count; i++)
                {
                    XmlElement a = u[i], b = u[i + 1];
                    if (A(a, "Ac") != "0" || A(a, "EntryType") != "Active") continue;
                    double fa = L(A(a, "FullChargeCapacity")), fb = L(A(b, "FullChargeCapacity"));
                    double ca = L(A(a, "ChargeCapacity")), cb = L(A(b, "ChargeCapacity"));
                    DateTime ta, tb;
                    if (fa <= 0 || fb <= 0 || ca < 0 || cb < 0) continue;
                    if (!DateTime.TryParse(A(a, "LocalTimestamp"), CultureInfo.InvariantCulture, DateTimeStyles.None, out ta)) continue;
                    if (!DateTime.TryParse(A(b, "LocalTimestamp"), CultureInfo.InvariantCulture, DateTimeStyles.None, out tb)) continue;
                    double pa = 100 * ca / fa, pb = 100 * cb / fb, std = (tb - ta).TotalHours;
                    if (std <= 0) continue;
                    double watt = (ca - cb) / 1000.0 / std;
                    if (pa - pb >= 15 && watt > 45)
                        sd.HistSpruenge.Add(new Sprung { Zeit = ta, Von = pa, Bis = pb, Art = "Sprung im Betrieb (" + P0(std * 60) + " min, rechnerisch " + P0(watt) + " W)", Quelle = "Windows-Akkubericht" });
                }
            }
            catch (Exception ex) { sd.Fehler = ex.Message; }
            try
            {
                using (var s = new ManagementObjectSearcher("SELECT DesignVoltage FROM Win32_Battery"))
                    foreach (ManagementObject m in s.Get())
                    {
                        long dv = Num(m["DesignVoltage"]);
                        if (dv > 3000) sd.Zellen = (int)Math.Round(dv / 3700.0);
                        break;
                    }
            }
            catch { }
            try
            {
                using (var s = new ManagementObjectSearcher("SELECT Manufacturer, Model FROM Win32_ComputerSystem"))
                    foreach (ManagementObject m in s.Get())
                    {
                        string her = Convert.ToString(m["Manufacturer"]).Replace(" Inc.", "").Replace(" Inc", "").Trim();
                        string mod = Convert.ToString(m["Model"]).Trim();
                        if (her.ToLower().Contains("to be filled") || her.ToLower().Contains("system manufacturer")) her = "";
                        sd.Laptop = (mod.StartsWith(her, StringComparison.OrdinalIgnoreCase) ? mod : her + " " + mod).Trim();
                        break;
                    }
            }
            catch { }
            return sd;
        }

        static int nvidia = -1;
        public static bool NvidiaVorhanden()
        {
            if (nvidia < 0)
            {
                nvidia = 0;
                try
                {
                    using (var s = new ManagementObjectSearcher("SELECT Name FROM Win32_VideoController"))
                        foreach (ManagementObject m in s.Get())
                            if (Convert.ToString(m["Name"]).IndexOf("NVIDIA", StringComparison.OrdinalIgnoreCase) >= 0) nvidia = 1;
                }
                catch { }
            }
            return nvidia == 1;
        }

        static string P0(double v) { return v.ToString("0", CultureInfo.GetCultureInfo("de-DE")); }

        // Unerwartete Abschaltungen (Kernel-Power 41 / EventLog 6008) seit einem Zeitpunkt
        public static List<DateTime> Abschaltungen(DateTime seit)
        {
            var l = new List<DateTime>();
            try
            {
                string q = "*[System[(EventID=41 or EventID=6008) and TimeCreated[@SystemTime>='" +
                           seit.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z") + "']]]";
                var query = new System.Diagnostics.Eventing.Reader.EventLogQuery("System", System.Diagnostics.Eventing.Reader.PathType.LogName, q);
                using (var r = new System.Diagnostics.Eventing.Reader.EventLogReader(query))
                {
                    System.Diagnostics.Eventing.Reader.EventRecord e;
                    while ((e = r.ReadEvent()) != null)
                        using (e) if (e.TimeCreated.HasValue) l.Add(e.TimeCreated.Value);
                }
            }
            catch { }
            return l;
        }

        static double Std(string iso)
        {
            if (string.IsNullOrEmpty(iso)) return 0;
            try { return XmlConvert.ToTimeSpan(iso).TotalHours; } catch { return 0; }
        }
    }

    // ---------------------------------------------------------------- Eigene Messungen
    public class Messung
    {
        // Energiezaehlung (Entladung)
        public DateTime Start;
        public bool Laeuft;
        public double EnergieWh;          // selbst integriert: Leistung x Zeit
        public bool Gespeichert;
        public long RestStart = -1;       // mWh beim Start
        public long RestJetzt = -1;
        DateTime letzte = DateTime.MinValue;

        // Innenwiderstand aus Lastwechseln
        public List<double> Widerstaende = new List<double>();
        double lI = double.NaN, lU = double.NaN; DateTime lT = DateTime.MinValue;

        public void Zuruecksetzen()
        {
            Laeuft = false; EnergieWh = 0; RestStart = -1; RestJetzt = -1; letzte = DateTime.MinValue;
            Widerstaende.Clear(); lI = double.NaN;
        }

        public void Neu(Werte w)
        {
            if (!w.Ok) return;
            if (w.Entlaedt && w.Leistung > 0 && w.Restkap >= 0)
            {
                if (!Laeuft)
                {
                    Laeuft = true; Gespeichert = false; Start = w.Zeit; EnergieWh = 0; RestStart = w.Restkap; letzte = w.Zeit;
                }
                else
                {
                    double dt = (w.Zeit - letzte).TotalHours;
                    if (dt > 0 && dt < 0.02) EnergieWh += w.Leistung / 1000.0 * dt;   // Luecken > 72 s (Standby) nicht zaehlen
                    letzte = w.Zeit;
                }
                RestJetzt = w.Restkap;

                // Innenwiderstand: U = U0 - I*R  ->  R = -dU/dI bei schnellem Lastwechsel
                if (w.Spannung > 0)
                {
                    double U = w.Spannung / 1000.0, I = (w.Leistung / 1000.0) / U;
                    if (!double.IsNaN(lI) && (w.Zeit - lT).TotalSeconds <= 6)
                    {
                        double dI = I - lI, dU = U - lU;
                        if (Math.Abs(dI) >= 0.4)
                        {
                            double r = -dU / dI;
                            if (r > 0.005 && r < 1.5) { Widerstaende.Add(r); if (Widerstaende.Count > 200) Widerstaende.RemoveAt(0); }
                        }
                    }
                    lI = I; lU = U; lT = w.Zeit;
                }
            }
            else
            {
                // Laden/Netz: Energiezaehlung beenden (Ergebnis bleibt sichtbar, bis neu entladen wird)
                if (Laeuft && w.Laedt) Laeuft = false;
                lI = double.NaN;
                if (!Laeuft && w.Entlaedt == false && w.Laedt) { /* bleibt */ }
            }
        }

        public double GemeldeterVerbrauchWh { get { return (RestStart >= 0 && RestJetzt >= 0) ? (RestStart - RestJetzt) / 1000.0 : 0; } }

        public double MedianWiderstand()
        {
            if (Widerstaende.Count == 0) return double.NaN;
            var l = new List<double>(Widerstaende); l.Sort();
            return l[l.Count / 2];
        }
    }

    // ---------------------------------------------------------------- Diagramm
    public class Diagramm : Control
    {
        public string Titel = "", Einheit = "";
        public List<double> X = new List<double>(), Y = new List<double>();
        public bool XDatum;                 // X = OADate, Beschriftung Datum
        public bool XUhrzeit;               // X = OADate, Beschriftung Uhrzeit
        public bool NullLinie;
        public double MinXSpanne;           // minimale Breite der X-Achse
        public double MinYSpanne;           // minimale Hoehe der Y-Achse (verhindert extremes Hineinzoomen)
        public double Referenz = double.NaN; public string ReferenzText = "";
        public bool Trend; public double TrendA, TrendB, TrendBisX;   // y = A + B*x
        public Color Linie = Color.FromArgb(37, 99, 235);

        public Diagramm()
        {
            DoubleBuffered = true; ResizeRedraw = true; BackColor = Color.White;
            Font = new Font("Segoe UI", 8.5f);
        }

        string XText(double x)
        {
            if (XDatum) return DateTime.FromOADate(x).ToString("dd.MM.yy");
            if (XUhrzeit) return DateTime.FromOADate(x).ToString("HH:mm");
            return x.ToString("0.#");
        }

        protected override void OnPaint(PaintEventArgs e) { Zeichnen(e.Graphics, Width, Height, Stil.Dunkel); }

        // Diagramm als Bild (z. B. fuer den HTML-Bericht), unabhaengig davon, ob es gerade sichtbar ist
        public Bitmap AlsBild(int b, int h)
        {
            var bmp = new Bitmap(b, h);
            using (var g = Graphics.FromImage(bmp)) Zeichnen(g, b, h, false);
            return bmp;
        }

        void Zeichnen(Graphics g, int W, int H, bool dunkel)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            Color hg = dunkel ? Color.FromArgb(30, 41, 59) : Color.White;
            var titelB = new SolidBrush(dunkel ? Color.FromArgb(241, 245, 249) : Color.Black);
            var achsB = new SolidBrush(dunkel ? Color.FromArgb(148, 163, 184) : Color.DimGray);
            var rahmen = new Pen(dunkel ? Color.FromArgb(71, 85, 105) : Color.Silver);
            Color gitterF = dunkel ? Color.FromArgb(51, 65, 85) : Color.FromArgb(230, 230, 230);
            Color linieF = dunkel && Linie == Color.FromArgb(37, 99, 235) ? Color.FromArgb(96, 165, 250) : Linie;
            try { ZeichnenInnen(g, W, H, hg, titelB, achsB, rahmen, gitterF, linieF); }
            finally { titelB.Dispose(); achsB.Dispose(); rahmen.Dispose(); }
        }

        void ZeichnenInnen(Graphics g, int W, int H, Color hg, Brush titelB, Brush achsB, Pen rahmen, Color gitterF, Color linieF)
        {
            g.Clear(hg);
            float f = g.DpiX / 96f; if (f < 1) f = 1;
            using (var tf = new Font("Segoe UI", 9.5f, FontStyle.Bold)) g.DrawString(Titel, tf, titelB, 6 * f, 4 * f);
            var r = new Rectangle((int)(62 * f), (int)(28 * f), W - (int)(80 * f), H - (int)(54 * f));
            if (r.Width < 50 || r.Height < 30) return;
            if (X.Count == 0) { g.DrawString("Noch keine Daten …", Font, achsB, r.X + 10, r.Y + 10); return; }

            double x0 = double.MaxValue, x1 = double.MinValue, y0 = double.MaxValue, y1 = double.MinValue;
            for (int i = 0; i < X.Count; i++)
            {
                x0 = Math.Min(x0, X[i]); x1 = Math.Max(x1, X[i]); y0 = Math.Min(y0, Y[i]); y1 = Math.Max(y1, Y[i]);
            }
            if (Trend && TrendBisX > x1) { x1 = TrendBisX; double ye = TrendA + TrendB * TrendBisX; y0 = Math.Min(y0, ye); y1 = Math.Max(y1, ye); }
            if (!double.IsNaN(Referenz)) { y0 = Math.Min(y0, Referenz); y1 = Math.Max(y1, Referenz); }
            if (NullLinie) { y0 = Math.Min(y0, 0); y1 = Math.Max(y1, 0); }
            if (MinXSpanne > 0 && x1 - x0 < MinXSpanne) x0 = x1 - MinXSpanne;
            if (x1 - x0 < 1e-9) { x0 -= 0.5; x1 += 0.5; }
            if (MinYSpanne > 0 && y1 - y0 < MinYSpanne) { double m = (y0 + y1) / 2; y0 = m - MinYSpanne / 2; y1 = m + MinYSpanne / 2; }
            double pad = (y1 - y0) * 0.08; if (pad < 1e-6) pad = 1;
            y0 -= pad; y1 += pad;
            if (y0 < 0 && !NullLinie) y0 = Math.Max(y0, 0);

            Func<double, float> px = delegate (double v) { return (float)(r.X + (v - x0) / (x1 - x0) * r.Width); };
            Func<double, float> py = delegate (double v) { return (float)(r.Bottom - (v - y0) / (y1 - y0) * r.Height); };

            using (var grid = new Pen(gitterF))
            {
                for (int i = 0; i <= 5; i++)
                {
                    double v = y0 + (y1 - y0) * i / 5;
                    float yy = py(v);
                    g.DrawLine(grid, r.X, yy, r.Right, yy);
                    string s = v.ToString((y1 - y0) < 0.5 ? "0.00" : (y1 - y0) < 5 ? "0.0" : "0") + " " + Einheit;
                    var sz = g.MeasureString(s, Font);
                    g.DrawString(s, Font, achsB, r.X - sz.Width - 2, yy - sz.Height / 2);
                }
                for (int i = 0; i <= 4; i++)
                {
                    double v = x0 + (x1 - x0) * i / 4;
                    float xx = px(v);
                    g.DrawLine(grid, xx, r.Y, xx, r.Bottom);
                    string s = XText(v);
                    var sz = g.MeasureString(s, Font);
                    float lx = Math.Min(Math.Max(xx - sz.Width / 2, r.X - 20), r.Right - sz.Width + 10);
                    g.DrawString(s, Font, achsB, lx, r.Bottom + 4);
                }
            }
            g.DrawRectangle(rahmen, r);
            if (NullLinie) using (var nl = new Pen(achsB is SolidBrush ? ((SolidBrush)achsB).Color : Color.Gray)) g.DrawLine(nl, r.X, py(0), r.Right, py(0));
            if (!double.IsNaN(Referenz))
            {
                using (var p = new Pen(Color.FromArgb(22, 163, 74), 1.5f) { DashStyle = DashStyle.Dash })
                    g.DrawLine(p, r.X, py(Referenz), r.Right, py(Referenz));
                g.DrawString(ReferenzText, Font, new SolidBrush(Color.FromArgb(22, 163, 74)), r.X + 4 * f, py(Referenz) - 16 * f);
            }
            if (Trend)
            {
                using (var p = new Pen(Color.FromArgb(220, 38, 38), 1.5f) { DashStyle = DashStyle.Dash })
                {
                    double xa = X[0], xb = Math.Max(x1, X[X.Count - 1]);
                    g.DrawLine(p, px(xa), py(TrendA + TrendB * xa), px(xb), py(TrendA + TrendB * xb));
                }
            }
            if (X.Count >= 2)
            {
                var pts = new PointF[X.Count];
                for (int i = 0; i < X.Count; i++) pts[i] = new PointF(px(X[i]), py(Y[i]));
                using (var p = new Pen(linieF, 2f * f)) g.DrawLines(p, pts);
            }
            using (var b = new SolidBrush(linieF))
                for (int i = 0; i < X.Count; i++) if (X.Count < 80) g.FillEllipse(b, px(X[i]) - 2.5f * f, py(Y[i]) - 2.5f * f, 5 * f, 5 * f);
        }
    }

    // einfaches Panel mit Kartenoptik
    public class KartenPanel : Panel
    {
        public KartenPanel() { DoubleBuffered = true; ResizeRedraw = true; }
        protected override void OnPaintBackground(PaintEventArgs e) { Stil.KarteZeichnen(e.Graphics, this, e.Graphics.DpiX / 96f, Color.Empty); }
    }

    // Bereich mit Kartenoptik (abgerundet, Rahmen) fuer Einstellungen
    public class KartenFlaeche : FlowLayoutPanel
    {
        public KartenFlaeche()
        {
            FlowDirection = FlowDirection.TopDown; WrapContents = false; AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(20, 4, 20, 6); Margin = new Padding(0, 0, 0, 12);
            DoubleBuffered = true; ResizeRedraw = true; BackColor = Color.White;
        }
        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Stil.KarteZeichnen(e.Graphics, this, e.Graphics.DpiX / 96f, Color.Empty);
        }
    }

    // Farben fuer das Kontextmenue im Infobereich (hell/dunkel)
    public class MenueFarben : ProfessionalColorTable
    {
        public override Color ToolStripDropDownBackground { get { return Stil.Karte; } }
        public override Color MenuBorder { get { return Stil.Rand; } }
        public override Color MenuItemBorder { get { return Stil.Rand; } }
        public override Color MenuItemSelected { get { return Stil.Dunkel ? Color.FromArgb(51, 65, 85) : Color.FromArgb(229, 231, 235); } }
        public override Color MenuItemSelectedGradientBegin { get { return MenuItemSelected; } }
        public override Color MenuItemSelectedGradientEnd { get { return MenuItemSelected; } }
        public override Color SeparatorDark { get { return Stil.Rand; } }
        public override Color SeparatorLight { get { return Stil.Karte; } }
        public override Color ImageMarginGradientBegin { get { return Stil.Karte; } }
        public override Color ImageMarginGradientMiddle { get { return Stil.Karte; } }
        public override Color ImageMarginGradientEnd { get { return Stil.Karte; } }
    }

    // Label ohne Flackern: doppelt gepuffert, zeichnet nur bei echter Textaenderung neu
    public class RuhigesLabel : Label
    {
        public RuhigesLabel() { DoubleBuffered = true; SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true); }
        public override string Text { get { return base.Text; } set { if (value != base.Text) base.Text = value; } }
    }

    // ---------------------------------------------------------------- Design
    public static class Stil
    {
        public static bool Dunkel;
        public static Color Hintergrund, Karte, Rand, Linie, Text, Grau, Akzent, AkzentHover, Gruen, Orange, Rot, Navi, NaviAktiv, Gitter;
        static Stil() { Setzen(false); }

        public static void Setzen(bool dunkel)
        {
            Dunkel = dunkel;
            Func<int, int, int, Color> c = Color.FromArgb;
            if (!dunkel)
            {
                Hintergrund = c(243, 244, 246); Karte = Color.White; Rand = c(229, 231, 235); Linie = c(243, 244, 246);
                Text = c(17, 24, 39); Grau = c(107, 114, 128); Akzent = c(37, 99, 235); AkzentHover = c(29, 78, 216);
                Gruen = c(22, 163, 74); Orange = c(234, 88, 12); Rot = c(220, 38, 38);
                Navi = c(17, 24, 39); NaviAktiv = c(37, 47, 66); Gitter = c(230, 230, 230);
            }
            else
            {
                Hintergrund = c(15, 23, 42); Karte = c(30, 41, 59); Rand = c(51, 65, 85); Linie = c(41, 53, 72);
                Text = c(241, 245, 249); Grau = c(148, 163, 184); Akzent = c(59, 130, 246); AkzentHover = c(96, 165, 250);
                Gruen = c(74, 222, 128); Orange = c(251, 146, 60); Rot = c(248, 113, 113);
                Navi = c(2, 6, 23); NaviAktiv = c(30, 41, 59); Gitter = c(51, 65, 85);
            }
        }

        // eigenes App-Symbol: Akku mit Blitz
        public static Icon AppSymbol()
        {
            using (var bmp = new Bitmap(64, 64))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(Color.Transparent);
                    using (var p = Rund(new RectangleF(4, 14, 50, 36), 8)) using (var b = new SolidBrush(Color.FromArgb(37, 99, 235))) g.FillPath(b, p);
                    using (var b = new SolidBrush(Color.FromArgb(37, 99, 235))) g.FillRectangle(b, 54, 25, 6, 14);
                    using (var p = Rund(new RectangleF(9, 19, 40, 26), 5)) using (var b = new SolidBrush(Color.FromArgb(22, 163, 74))) g.FillPath(b, p);
                    var blitz = new PointF[] { new PointF(32, 17), new PointF(20, 34), new PointF(29, 34), new PointF(25, 47), new PointF(39, 29), new PointF(30, 29), new PointF(34, 17) };
                    using (var b = new SolidBrush(Color.White)) g.FillPolygon(b, blitz);
                }
                IntPtr h = bmp.GetHicon();
                var ico = (Icon)Icon.FromHandle(h).Clone();
                DestroyIconHandle(h);
                return ico;
            }
        }
        [System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "DestroyIcon")] static extern bool DestroyIconHandle(IntPtr h);

        // Windows-Einstellung "App-Modus dunkel"?
        public static bool WindowsDunkel()
        {
            try
            {
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                    return k != null && Convert.ToInt32(k.GetValue("AppsUseLightTheme", 1)) == 0;
            }
            catch { return false; }
        }

        public static GraphicsPath Rund(RectangleF r, float rad)
        {
            var p = new GraphicsPath(); float d = rad * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure(); return p;
        }

        // weisse Karte mit abgerundeten Ecken; gibt den Innenbereich zurueck
        public static RectangleF KarteZeichnen(Graphics g, Control c, float f, Color akzent)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(c.Parent != null ? c.Parent.BackColor : Hintergrund);
            var r = new RectangleF(1, 1, c.Width - 3, c.Height - 3);
            using (var p = Rund(r, 10 * f))
            {
                using (var b = new SolidBrush(Karte)) g.FillPath(b, p);
                using (var pen = new Pen(Rand)) g.DrawPath(pen, p);
                if (akzent != Color.Empty)
                {
                    var alt = g.Clip; g.SetClip(p);
                    using (var b = new SolidBrush(akzent)) g.FillRectangle(b, r.X, r.Y, 5 * f, r.Height);
                    g.Clip = alt;
                }
            }
            return new RectangleF(r.X + 16 * f, r.Y + 12 * f, r.Width - 30 * f, r.Height - 22 * f);
        }
    }

    public class Kachel : Control
    {
        string titel = "", wert = "", unter = ""; Color farbe = Stil.Text, akzent = Color.Empty; bool ueber;
        public Kachel() { DoubleBuffered = true; ResizeRedraw = true; Margin = new Padding(6); }
        public void Setzen(string t, string w, string u, Color f, Color a)
        {
            if (t == titel && w == wert && u == unter && f == farbe && a == akzent) return;
            titel = t; wert = w; unter = u; farbe = f; akzent = a; Invalidate();
            Cursor = Info != null ? Cursors.Hand : Cursors.Default;
        }
        // Erklaerung zum Kacheltitel: { Bedeutung, Optimal }
        public static Func<string, string[]> InfoQuelle;
        string[] Info { get { return InfoQuelle == null ? null : InfoQuelle(titel); } }
        protected override void OnMouseEnter(EventArgs e) { ueber = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { ueber = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            var i = Info; if (i != null) InfoKarte.Zeigen(this, titel, i, wert, unter, farbe);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; float f = g.DpiX / 96f;
            var r = Stil.KarteZeichnen(g, this, f, akzent);
            if (Info != null)
                using (var fi = new Font(NaviKnopf.SymbolSchrift, 10f)) using (var bi = new SolidBrush(ueber ? Stil.Akzent : Stil.Grau))
                {
                    var gr = g.MeasureString("\uE946", fi);
                    g.DrawString("\uE946", fi, bi, Width - 14 * f - gr.Width, 12 * f);
                }
            using (var ft = new Font("Segoe UI", 9f)) using (var fw = new Font("Segoe UI Semibold", 19f)) using (var fu = new Font("Segoe UI", 8.75f))
            using (var bg = new SolidBrush(Stil.Grau)) using (var bw = new SolidBrush(farbe))
            {
                g.DrawString(titel.ToUpperInvariant(), ft, bg, r.X, r.Y);
                float y = r.Y + ft.GetHeight(g) + 2 * f;
                g.DrawString(wert, fw, bw, r.X - 2 * f, y);
                y += fw.GetHeight(g) + 2 * f;
                g.DrawString(unter, fu, bg, new RectangleF(r.X, y, r.Width, r.Bottom - y));
            }
        }
    }

    // Aufklappende Erklaerkarte unter einer Kachel: Bedeutung, Optimum, eigener Wert
    public class InfoKarte : Control
    {
        string titel, bedeutung, optimal, dein; Color farbe;
        static ToolStripDropDown offen; static string offenTitel; static DateTime geschlossen;

        class Zeichner : ToolStripRenderer
        {
            protected override void OnRenderToolStripBackground(ToolStripRenderEventArgs e) { using (var b = new SolidBrush(Stil.Karte)) e.Graphics.FillRectangle(b, e.AffectedBounds); }
            protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
            { using (var p = new Pen(Stil.Rand)) e.Graphics.DrawRectangle(p, 0, 0, e.ToolStrip.Width - 1, e.ToolStrip.Height - 1); }
        }

        public static void Zeigen(Control bei, string titel, string[] info, string wert, string unter, Color farbe)
        {
            // zweiter Klick auf dieselbe Kachel schliesst nur
            bool warOffen = offenTitel == titel && (DateTime.Now - geschlossen).TotalMilliseconds < 300;
            if (offen != null) { offen.Close(); }
            if (warOffen) { offenTitel = null; return; }
            var k = new InfoKarte { titel = titel, bedeutung = info[0], optimal = info.Length > 1 ? info[1] : "", farbe = farbe };
            k.dein = wert + (unter != "" ? " – " + unter : "");
            int w; int h;
            using (var g = bei.CreateGraphics())
            {
                float f = g.DpiX / 96f;
                w = (int)Math.Max(bei.Width, 340 * f);
                h = k.Aufbau(g, w, false);
            }
            k.Size = new Size(w, h);
            var host = new ToolStripControlHost(k) { Margin = Padding.Empty, Padding = Padding.Empty, AutoSize = false, Size = k.Size };
            var dd = new ToolStripDropDown { Padding = new Padding(1), Renderer = new Zeichner(), DropShadowEnabled = true };
            dd.Items.Add(host);
            dd.Closed += delegate { geschlossen = DateTime.Now; var d = dd; if (offen == d) offen = null; d.BeginInvoke((MethodInvoker)delegate { d.Dispose(); }); };
            k.Click += delegate { dd.Close(); };
            offen = dd; offenTitel = titel;
            // unter der Kachel, sonst darueber, nie ausserhalb des Bildschirms
            var scr = Screen.FromControl(bei).WorkingArea;
            var p = bei.PointToScreen(new Point(0, bei.Height + 2));
            if (p.Y + h + 4 > scr.Bottom) p = bei.PointToScreen(new Point(0, -h - 4));
            if (p.X + w + 2 > scr.Right) p.X = scr.Right - w - 2;
            dd.Show(p);
        }

        public static Bitmap OffenAlsBild()
        {
            if (offen == null) return null;
            var bmp = new Bitmap(offen.Width, offen.Height);
            offen.DrawToBitmap(bmp, new Rectangle(0, 0, offen.Width, offen.Height));
            return bmp;
        }
        public static void Schliessen() { if (offen != null) offen.Close(); }

        public InfoKarte() { DoubleBuffered = true; Cursor = Cursors.Hand; }
        protected override void OnPaint(PaintEventArgs e) { e.Graphics.Clear(Stil.Karte); Aufbau(e.Graphics, Width, true); }

        // misst (zeichnen=false) oder zeichnet den Inhalt, liefert die Hoehe
        int Aufbau(Graphics g, int w, bool zeichnen)
        {
            float f = g.DpiX / 96f, x = 16 * f, bw = w - 32 * f, y = 14 * f;
            using (var ft = new Font("Segoe UI", 8.5f)) using (var fh = new Font("Segoe UI Semibold", 10f)) using (var fb = new Font("Segoe UI", 9.75f))
            using (var bg = new SolidBrush(Stil.Grau)) using (var bt = new SolidBrush(Stil.Text)) using (var bgr = new SolidBrush(Stil.Gruen))
            using (var bf = new SolidBrush(farbe == Color.Empty ? Stil.Text : farbe)) using (var linie = new Pen(Stil.Linie))
            {
                var tf = TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.TextBoxControl;
                Action<string, Font, Brush, float> text = delegate (string s, Font fo, Brush b, float einr)
                {
                    int breite = (int)(bw - einr);
                    var gr = TextRenderer.MeasureText(g, s, fo, new Size(breite, 0), tf);
                    if (zeichnen) TextRenderer.DrawText(g, s, fo, new Rectangle((int)(x + einr), (int)y, breite, gr.Height + 2), ((SolidBrush)b).Color, tf);
                    y += gr.Height + 1 * f;
                };
                text("ERKLÄRUNG · " + titel.ToUpperInvariant(), ft, bg, 0);
                y += 8 * f;
                text("Was bedeutet das?", fh, bt, 0); y += 2 * f;
                text(bedeutung, fb, bt, 0);
                if (optimal != "")
                {
                    y += 10 * f;
                    if (zeichnen) g.FillEllipse(bgr, x, y + 6 * f, 8 * f, 8 * f);
                    float y0 = y; y = y0; text("Optimal", fh, bgr, 14 * f); y += 2 * f;
                    text(optimal, fb, bt, 0);
                }
                if (dein.Trim('–', ' ') != "")
                {
                    y += 10 * f;
                    if (zeichnen) g.DrawLine(linie, x, y, x + bw, y);
                    y += 8 * f;
                    text("Dein Wert", fh, bt, 0); y += 2 * f;
                    text(dein, fb, bf, 0);
                }
                y += 6 * f;
                text("Klicken zum Schließen", ft, bg, 0);
                y += 12 * f;
            }
            return (int)Math.Ceiling(y);
        }
    }

    // Karte mit Ueberschrift und zweispaltiger Liste (Bezeichnung | Wert)
    public class DetailListe : Control
    {
        public string Titel = "";
        List<string[]> zeilen = new List<string[]>(); List<Color> farben = new List<Color>();
        string schluessel = "";
        public DetailListe() { DoubleBuffered = true; ResizeRedraw = true; Margin = new Padding(6); }
        public void Setzen(List<string[]> z, List<Color> c)
        {
            var sb = new StringBuilder(); foreach (var x in z) sb.Append(x[0]).Append('|').Append(x[1]).Append('\n');
            foreach (var x in c) sb.Append(x.ToArgb());
            if (sb.ToString() == schluessel) return;
            schluessel = sb.ToString(); zeilen = z; farben = c; Invalidate();
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; float f = g.DpiX / 96f;
            var r = Stil.KarteZeichnen(g, this, f, Color.Empty);
            using (var fh = new Font("Segoe UI Semibold", 11f)) using (var fl = new Font("Segoe UI", 9.75f)) using (var fv = new Font("Segoe UI Semibold", 9.75f))
            using (var bt = new SolidBrush(Stil.Text)) using (var bg = new SolidBrush(Stil.Grau)) using (var linie = new Pen(Stil.Linie))
            {
                g.DrawString(Titel, fh, bt, r.X, r.Y);
                float y = r.Y + fh.GetHeight(g) + 8 * f, zh = fl.GetHeight(g) + 9 * f, sp = 0;
                foreach (var zl in zeilen) sp = Math.Max(sp, g.MeasureString(zl[0], fl).Width);
                sp = Math.Min(sp + 14 * f, r.Width * 0.5f);
                using (var sf = new StringFormat(StringFormatFlags.NoWrap) { Trimming = StringTrimming.EllipsisCharacter })
                for (int i = 0; i < zeilen.Count && y + zh <= r.Bottom + 4 * f; i++)
                {
                    if (zeilen[i][0] == "") { y += zh * 0.4f; continue; }
                    g.DrawString(zeilen[i][0], fl, bg, new RectangleF(r.X, y + 4 * f, sp - 6 * f, zh), sf);
                    using (var bv = new SolidBrush(i < farben.Count && farben[i] != Color.Empty ? farben[i] : Stil.Text))
                        g.DrawString(zeilen[i][1], fv, bv, new RectangleF(r.X + sp, y + 4 * f, r.Width - sp, zh), sf);
                    y += zh;
                    g.DrawLine(linie, r.X, y, r.Right, y);
                }
            }
        }
    }

    // Karte mit Ueberschrift und Aufzaehlung (umbricht automatisch)
    public class Hinweise : Control
    {
        public string Titel = "";
        List<string> punkte = new List<string>(); List<Color> farben = new List<Color>(); string schluessel = "";
        public Hinweise() { DoubleBuffered = true; ResizeRedraw = true; Margin = new Padding(6); }
        public void Setzen(List<string> p, List<Color> c)
        {
            string k = string.Join("\n", p.ToArray()) + c.Count;
            if (k == schluessel) return;
            schluessel = k; punkte = p; farben = c; Invalidate();
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; float f = g.DpiX / 96f;
            var r = Stil.KarteZeichnen(g, this, f, Color.Empty);
            using (var fh = new Font("Segoe UI Semibold", 11f)) using (var ft = new Font("Segoe UI", 9.5f))
            using (var bt = new SolidBrush(Stil.Text))
            {
                g.DrawString(Titel, fh, bt, r.X, r.Y);
                float y = r.Y + fh.GetHeight(g) + 8 * f, einzug = 16 * f;
                for (int i = 0; i < punkte.Count; i++)
                {
                    string s = punkte[i].Replace("\n  ", " ").Replace("\n", " ");
                    var groesse = g.MeasureString(s, ft, (int)(r.Width - einzug));
                    if (y + groesse.Height > r.Bottom + 6 * f) break;
                    Color c = i < farben.Count && farben[i] != Color.Empty ? farben[i] : Stil.Akzent;
                    using (var b = new SolidBrush(c)) g.FillEllipse(b, r.X + 2 * f, y + 6 * f, 6 * f, 6 * f);
                    g.DrawString(s, ft, bt, new RectangleF(r.X + einzug, y, r.Width - einzug, groesse.Height + 2));
                    y += groesse.Height + 7 * f;
                }
            }
        }
    }

    // Ring-Anzeige fuer die Seitenleiste
    public class Ring : Control
    {
        double wert = double.NaN; string text = "", zeile2 = ""; Color farbe2 = Color.White;
        public Ring() { DoubleBuffered = true; ResizeRedraw = true; }
        public void Setzen(double v, string t, string z2, Color f2) { if (v.Equals(wert) && t == text && z2 == zeile2 && f2 == farbe2) return; wert = v; text = t; zeile2 = z2; farbe2 = f2; Invalidate(); }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; float f = g.DpiX / 96f;
            g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            g.Clear(BackColor);
            float d = Math.Min(Width, Height - 48 * f) - 12 * f, x = (Width - d) / 2, y = 4 * f, dicke = 9 * f;
            var r = new RectangleF(x + dicke / 2, y + dicke / 2, d - dicke, d - dicke);
            using (var p = new Pen(Color.FromArgb(55, 65, 81), dicke)) g.DrawArc(p, r, 0, 360);
            if (!double.IsNaN(wert))
                using (var p = new Pen(Balken.Farbe(wert), dicke) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawArc(p, r, -90, (float)(360 * Math.Max(0.01, Math.Min(1, wert / 100))));
            string z = double.IsNaN(wert) ? "–" : wert.ToString("0") + " %";
            using (var fz = new Font("Segoe UI Semibold", 17f)) using (var ft = new Font("Segoe UI", 8.5f))
            {
                var sz = g.MeasureString(z, fz);
                g.DrawString(z, fz, Brushes.White, Width / 2f - sz.Width / 2, y + d / 2 - sz.Height / 2);
                var st = g.MeasureString(text, ft);
                using (var b = new SolidBrush(Color.FromArgb(156, 163, 175))) g.DrawString(text, ft, b, Width / 2f - st.Width / 2, y + d + 2 * f);
                if (zeile2 != "")
                    using (var f2 = new Font("Segoe UI Semibold", 10f)) using (var b2 = new SolidBrush(farbe2))
                    { var s2 = g.MeasureString(zeile2, f2); g.DrawString(zeile2, f2, b2, Width / 2f - s2.Width / 2, y + d + st.Height + 8 * f); }
            }
        }
    }

    // Eintrag der Seitenleiste
    public class NaviKnopf : Control
    {
        public string Symbol = ""; public bool Aktiv; bool ueber;
        public NaviKnopf() { DoubleBuffered = true; ResizeRedraw = true; Cursor = Cursors.Hand; }
        static string symbolSchrift;
        public static string SymbolSchrift
        {
            get
            {
                if (symbolSchrift == null)
                {
                    symbolSchrift = "Segoe MDL2 Assets";
                    foreach (var ff in FontFamily.Families) if (ff.Name == "Segoe Fluent Icons") { symbolSchrift = ff.Name; break; }
                }
                return symbolSchrift;
            }
        }
        protected override void OnMouseEnter(EventArgs e) { ueber = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { ueber = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; float f = g.DpiX / 96f;
            g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(Stil.Navi);
            if (Aktiv || ueber)
                using (var p = Stil.Rund(new RectangleF(8 * f, 2 * f, Width - 16 * f, Height - 4 * f), 6 * f))
                using (var b = new SolidBrush(Aktiv ? Stil.NaviAktiv : Color.FromArgb(31, 41, 55))) g.FillPath(b, p);
            if (Aktiv) using (var b = new SolidBrush(Color.FromArgb(96, 165, 250))) g.FillRectangle(b, 8 * f, Height * 0.3f, 3 * f, Height * 0.4f);
            Color c = Aktiv ? Color.White : Color.FromArgb(209, 213, 219);
            using (var fs = new Font(SymbolSchrift, 11.5f)) using (var ft = new Font("Segoe UI", 10f, Aktiv ? FontStyle.Bold : FontStyle.Regular)) using (var b = new SolidBrush(c))
            {
                var hs = g.MeasureString(Symbol, fs); g.DrawString(Symbol, fs, b, 22 * f, (Height - hs.Height) / 2 + 1 * f);
                var ts = g.MeasureString(Text, ft); g.DrawString(Text, ft, b, 52 * f, (Height - ts.Height) / 2);
            }
        }
    }

    // ---------------------------------------------------------------- Gesundheitsbalken
    public class Balken : Control
    {
        public double Wert = double.NaN;   // 0..100
        public Balken() { DoubleBuffered = true; ResizeRedraw = true; Height = 34; }
        public static Color Farbe(double v)
        {
            if (v >= 80) return Color.FromArgb(22, 163, 74);
            if (v >= 60) return Color.FromArgb(202, 138, 4);
            if (v >= 40) return Color.FromArgb(234, 88, 12);
            return Color.FromArgb(220, 38, 38);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            var r = new Rectangle(0, 4, Width - 1, Height - 9);
            using (var b = new SolidBrush(Color.FromArgb(229, 231, 235))) g.FillRectangle(b, r);
            if (!double.IsNaN(Wert))
            {
                int w = (int)(r.Width * Math.Max(0, Math.Min(100, Wert)) / 100.0);
                using (var b = new SolidBrush(Farbe(Wert))) g.FillRectangle(b, r.X, r.Y, w, r.Height);
                using (var f = new Font("Segoe UI", 11f, FontStyle.Bold))
                {
                    string s = Wert.ToString("0.0") + " % Gesundheit";
                    g.DrawString(s, f, Brushes.White, r.X + 8, r.Y + (r.Height - f.Height) / 2f);
                }
            }
            foreach (int m in new int[] { 40, 60, 80 })
            {
                float x = r.X + r.Width * m / 100f;
                g.DrawLine(Pens.White, x, r.Y, x, r.Bottom);
            }
            g.DrawRectangle(Pens.Silver, r);
        }
    }

    // ---------------------------------------------------------------- Lasterzeuger (CPU + GPUs)
    public class Lasterzeuger
    {
        volatile bool cpuAn;
        string ordner;
        public string Fehler = "";
        // NVIDIA-Messwerte (nvidia-smi)
        public double NvAuslastung = double.NaN, NvLeistung = double.NaN;
        Process nvsmi;

        public Lasterzeuger(string ordner) { this.ordner = ordner; }

        public void CpuStarten()
        {
            if (cpuAn) return;
            cpuAn = true;
            for (int i = 0; i < Environment.ProcessorCount; i++)
            {
                var t = new Thread(delegate ()
                {
                    double x = 1.0001;
                    while (cpuAn) for (int k = 0; k < 200000; k++) x = Math.Sqrt(x * x + 1.0001) * 0.9999 + Math.Sin(x);
                    if (x == 42.0) Console.Write("");
                });
                t.IsBackground = true; t.Priority = ThreadPriority.BelowNormal; t.Start();
            }
        }

        public static string Edge()
        {
            foreach (var p in new string[] {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft\Edge\Application\msedge.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft\Edge\Application\msedge.exe") })
                if (File.Exists(p)) return p;
            return null;
        }

        // GPU-Last ueber Edge (WebGL2-Shader); "hoch" = NVIDIA, "niedrig" = Intel
        public void GpuStarten(string html, bool nvidia, int x)
        {
            string edge = Edge();
            if (edge == null) { Fehler = "Microsoft Edge nicht gefunden – GPU-Last nicht möglich."; return; }
            string profil = Path.Combine(ordner, nvidia ? "edge_nvidia" : "edge_intel");
            string url = new Uri(html).AbsoluteUri + (nvidia ? "#high" : "#low");
            string args = "--user-data-dir=\"" + profil + "\" --no-first-run --no-default-browser-check " +
                "--disable-background-timer-throttling --disable-renderer-backgrounding --disable-backgrounding-occluded-windows " +
                "--window-size=420,300 --window-position=" + x + ",40 " +
                (nvidia ? "--force_high_performance_gpu" : "--force_low_power_gpu") + " --app=" + url;
            try { Process.Start(new ProcessStartInfo(edge, args) { UseShellExecute = false }); }
            catch (Exception ex) { Fehler = "GPU-Last: " + ex.Message; }
        }

        public void NvidiaMessen()
        {
            try
            {
                var psi = new ProcessStartInfo("nvidia-smi", "--query-gpu=utilization.gpu,power.draw --format=csv,noheader,nounits -lms 1000")
                { UseShellExecute = false, RedirectStandardOutput = true, CreateNoWindow = true };
                nvsmi = Process.Start(psi);
                nvsmi.OutputDataReceived += delegate (object s, DataReceivedEventArgs e)
                {
                    if (e.Data == null) return;
                    var t = e.Data.Split(',');
                    double u, p;
                    if (t.Length >= 2 && double.TryParse(t[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out u)) NvAuslastung = u;
                    if (t.Length >= 2 && double.TryParse(t[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out p)) NvLeistung = p;
                };
                nvsmi.BeginOutputReadLine();
            }
            catch { nvsmi = null; }
        }

        public void AllesStoppen()
        {
            cpuAn = false;
            // nur die Edge-Fenster dieses Tools beenden (erkennbar am eigenen Profilordner)
            try
            {
                using (var s = new ManagementObjectSearcher("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='msedge.exe'"))
                    foreach (ManagementObject m in s.Get())
                    {
                        string cl = Convert.ToString(m["CommandLine"]);
                        if (cl.Contains(Path.Combine(ordner, "edge_nvidia")) || cl.Contains(Path.Combine(ordner, "edge_intel")))
                            try { Process.GetProcessById(Convert.ToInt32(m["ProcessId"])).Kill(); } catch { }
                    }
            }
            catch { }
            try { if (nvsmi != null && !nvsmi.HasExited) nvsmi.Kill(); } catch { }
            nvsmi = null;
            NvAuslastung = double.NaN; NvLeistung = double.NaN;
        }
    }

    // ---------------------------------------------------------------- Einstellungen
    public class Einstellungen
    {
        public bool InTray = true;          // Schliessen -> in den Infobereich
        public bool RealImSymbol = true;    // Infobereich zeigt den realistischen Ladestand
        public int KalSchritt;              // Kalibrierung: 0 = aus, 1..3 = Schritt, 4 = fertig
        public long KalVoll;                // volle Kapazitaet vor der Kalibrierung (mWh)
        public string BiosModus = "";       // zuletzt ausgelesene Dell-Ladekonfiguration
        public int BiosStart, BiosStop;
        public bool HinweisOben = true;  public int Obergrenze = 80;
        public bool HinweisUnten = true; public int Untergrenze = 20;
        public string Fenster = "";         // x,y,breite,hoehe,maximiert
        public string Design = "System";    // System / Hell / Dunkel
        public int Seite;                   // zuletzt geoeffnete Seite
        string datei;

        public Einstellungen(string ordner)
        {
            datei = Path.Combine(ordner, "einstellungen.txt");
            try
            {
                if (!File.Exists(datei)) return;
                foreach (var z in File.ReadAllLines(datei))
                {
                    int i = z.IndexOf('='); if (i < 1) continue;
                    string k = z.Substring(0, i).Trim(), v = z.Substring(i + 1).Trim();
                    int n; bool b;
                    if (k == "InTray" && bool.TryParse(v, out b)) InTray = b;
                    if (k == "HinweisOben" && bool.TryParse(v, out b)) HinweisOben = b;
                    if (k == "HinweisUnten" && bool.TryParse(v, out b)) HinweisUnten = b;
                    if (k == "Obergrenze" && int.TryParse(v, out n)) Obergrenze = Math.Max(50, Math.Min(100, n));
                    if (k == "Untergrenze" && int.TryParse(v, out n)) Untergrenze = Math.Max(5, Math.Min(50, n));
                    if (k == "BiosModus") BiosModus = v;
                    if (k == "RealImSymbol" && bool.TryParse(v, out b)) RealImSymbol = b;
                    if (k == "KalSchritt" && int.TryParse(v, out n)) KalSchritt = n;
                    long ln; if (k == "KalVoll" && long.TryParse(v, out ln)) KalVoll = ln;
                    if (k == "BiosStart" && int.TryParse(v, out n)) BiosStart = n;
                    if (k == "BiosStop" && int.TryParse(v, out n)) BiosStop = n;
                    if (k == "Fenster") Fenster = v;
                    if (k == "Design" && (v == "Hell" || v == "Dunkel" || v == "System")) Design = v;
                    if (k == "Seite" && int.TryParse(v, out n)) Seite = n;
                }
            }
            catch { }
        }

        public void Speichern()
        {
            try
            {
                File.WriteAllLines(datei, new string[] {
                    "InTray=" + InTray, "HinweisOben=" + HinweisOben, "Obergrenze=" + Obergrenze,
                    "HinweisUnten=" + HinweisUnten, "Untergrenze=" + Untergrenze,
                    "BiosModus=" + BiosModus, "BiosStart=" + BiosStart, "BiosStop=" + BiosStop,
                    "RealImSymbol=" + RealImSymbol, "KalSchritt=" + KalSchritt, "KalVoll=" + KalVoll,
                    "Fenster=" + Fenster, "Seite=" + Seite, "Design=" + Design });
            }
            catch { }
        }

        // Autostart = Verknuepfung im Autostart-Ordner
        public static string AutostartLink
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Startup), "Akku-Tool.lnk"); }
        }

        public static bool Autostart { get { return File.Exists(AutostartLink); } }

        public static void AutostartSetzen(bool an, string ps1)
        {
            if (!an) { try { File.Delete(AutostartLink); } catch { } return; }
            Type t = Type.GetTypeFromProgID("WScript.Shell");
            object sh = Activator.CreateInstance(t);
            object lnk = t.InvokeMember("CreateShortcut", System.Reflection.BindingFlags.InvokeMethod, null, sh, new object[] { AutostartLink });
            Type lt = lnk.GetType();
            Action<string, object> set = delegate (string n, object v) { lt.InvokeMember(n, System.Reflection.BindingFlags.SetProperty, null, lnk, new object[] { v }); };
            set("TargetPath", Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"));
            set("Arguments", "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File \"" + ps1 + "\" -Minimiert");
            set("WorkingDirectory", Path.GetDirectoryName(ps1));
            set("IconLocation", Path.Combine(Environment.SystemDirectory, "powercpl.dll") + ",0");
            lt.InvokeMember("Save", System.Reflection.BindingFlags.InvokeMethod, null, lnk, null);
        }
    }

    // ---------------------------------------------------------------- Hauptfenster
    public class Hauptfenster : Form
    {
        string ordner;
        Stammdaten sd;
        bool stammLaedt;
        Werte w = new Werte();
        Messung mess = new Messung();
        List<double> liveX = new List<double>(), liveY = new List<double>();
        DateTime letztesLog = DateTime.MinValue;
        string logDatei;

        TabControl tabs;
        Kachel kLadeA, kLadeB, kLadeC, kLadeD, kBtA, kBtB, kBtC, kBtD;
        Kachel kachelGesund, kachelKap, kachelLade, kachelZeit, kLiveU, kLiveP, kLiveI, kLiveZ, kVerlA, kVerlB, kVerl40, kVerl30, kSprA, kSprB, kSprC, kSprD;

        static TableLayoutPanel KachelReihe(params Kachel[] k)
        {
            var t = new TableLayoutPanel { Dock = DockStyle.Top, Height = 118, ColumnCount = k.Length, RowCount = 1 };
            for (int i = 0; i < k.Length; i++) { t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / k.Length)); k[i].Dock = DockStyle.Fill; t.Controls.Add(k[i], i, 0); }
            return t;
        }
        DetailListe details; Hinweise hinweise;
        Ring ring; List<NaviKnopf> navi = new List<NaviKnopf>(); NaviKnopf designKnopf; ComboBox cbDesign;
        Einstellungen ein;
        NotifyIcon tray; ContextMenuStrip trayMenue;
        IntPtr trayHandle = IntPtr.Zero;
        string trayText = "";
        bool beenden, startMinimiert, trayHinweisGezeigt, obenGemeldet, untenGemeldet;
        double maxLadeW;
        public static string Ps1Pfad = "";
        [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr h);
        // Spruenge / Abschaltungen
        List<Sprung> eigeneSpruenge = new List<Sprung>();
        string sprungDatei, standDatei, letzterStand = "";
        Werte vorher;
        ListView lvSpruenge; Label txtSpruenge; int angezeigteSpruenge = -1;
        DateTime letzteSpannungsWarnung = DateTime.MinValue;
        double minZellV = double.NaN;
        TextBox txtSuche; bool sucheBearbeitet;
        List<string> fruehereMessungen = new List<string>();
        List<HistPunkt> eigenerVerlauf = new List<HistPunkt>();
        string messDatei, verlaufDatei;
        Label txtZustand, txtLive, txtVerlauf, status;
        Balken balken;
        Diagramm diaLive, diaVerlauf;
        System.Windows.Forms.Timer timer;
        static readonly CultureInfo de = new CultureInfo("de-DE");

        public Hauptfenster(string ordner)
        {
            this.ordner = ordner;
            // Scharfe Darstellung bei Windows-Skalierung (125 %, 150 % …): alle Pixelmasse unten gelten fuer 96 dpi
            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "Akku-Tool – Akkuzustand selbst berechnet";
            Size = new Size(1010, 760); MinimumSize = new Size(900, 620);
            Font = new Font("Segoe UI", 9.5f);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Stil.AppSymbol(); } catch { try { Icon = Icon.ExtractAssociatedIcon(Path.Combine(Environment.SystemDirectory, "powercpl.dll")); } catch { } }
            logDatei = Path.Combine(ordner, "messung_" + DateTime.Now.ToString("yyyy-MM") + ".csv");
            messDatei = Path.Combine(ordner, "kapazitaetsmessungen.csv");
            verlaufDatei = Path.Combine(ordner, "verlauf_eigen.csv");
            DateienLaden();
            sprungDatei = Path.Combine(ordner, "spruenge.csv");
            standDatei = Path.Combine(ordner, "letzter_stand.txt");
            SpruengeLaden();
            try { if (File.Exists(standDatei)) letzterStand = File.ReadAllText(standDatei).Trim(); } catch { }
            ein = new Einstellungen(ordner);
            FormClosing += delegate (object s, FormClosingEventArgs e)
            {
                FensterMerken();
                if (!beenden && ein.InTray && e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true; Hide();
                    if (!trayHinweisGezeigt)
                    {
                        trayHinweisGezeigt = true;
                        tray.ShowBalloonTip(4000, "Akku-Tool läuft weiter", "Das Tool misst im Infobereich weiter. Beenden: Rechtsklick auf das Symbol.", ToolTipIcon.Info);
                    }
                    return;
                }
                if (bt != null) BtBeenden("Programm beendet");
                LadungAbschliessen();
                MessungSpeichern();
                // sauber beendet (auch beim Herunterfahren) -> spaetere Abstuerze nicht diesem Stand zuordnen
                try { File.WriteAllText(standDatei, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + ";0;0;0;0;Beendet"); } catch { }
                tray.Visible = false; tray.Dispose();
                if (trayHandle != IntPtr.Zero) DestroyIcon(trayHandle);
            };
            tray = new NotifyIcon { Visible = true, Text = "Akku-Tool" };
            var menu = new ContextMenuStrip { ShowImageMargin = false }; trayMenue = menu;
            var kopfzeile = new ToolStripMenuItem("Akku-Tool") { Enabled = false };
            menu.Items.Add(kopfzeile);
            menu.Items.Add(new ToolStripSeparator());
            var oeffnen = new ToolStripMenuItem("Öffnen", null, delegate { Zeigen(); }) { Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
            menu.Items.Add(oeffnen);
            Action<string, string> seite = delegate (string text, string tab)
            {
                menu.Items.Add(text, null, delegate
                {
                    foreach (TabPage tp in tabs.TabPages) if (tp.Text == tab) tabs.SelectedTab = tp;
                    Zeigen();
                });
            };
            seite("Laden", "Laden"); seite("Belastungstest", "Belastungstest"); seite("Sprünge", "Sprünge & Abschaltungen");
            menu.Items.Add("Bericht speichern …", null, delegate { Zeigen(); BerichtSpeichern(); });
            menu.Items.Add("Design wechseln", null, delegate
            {
                ein.Design = Stil.Dunkel ? "Hell" : "Dunkel"; ein.Speichern();
                if (cbDesign != null) cbDesign.SelectedIndex = ein.Design == "Hell" ? 1 : 2; else DesignSetzen();
            });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Beenden", null, delegate { beenden = true; Close(); });
            menu.Opening += delegate
            {
                double gesund = (Design > 0 && w.Vollkap > 0) ? 100.0 * w.Vollkap / Design : double.NaN;
                double proz = (w.Ok && w.Vollkap > 0 && w.Restkap >= 0) ? 100.0 * w.Restkap / w.Vollkap : double.NaN;
                kopfzeile.Text = "Akku " + (double.IsNaN(proz) ? "–" : P(proz, "0") + " %") + (w.Laedt ? " (lädt)" : "") +
                                 "   •   Gesundheit " + (double.IsNaN(gesund) ? "–" : P(gesund, "0") + " %");
            };
            tray.ContextMenuStrip = menu;
            tray.DoubleClick += delegate { Zeigen(); };
            tray.MouseClick += delegate (object s, MouseEventArgs e) { if (e.Button == MouseButtons.Left) Zeigen(); };
            tray.BalloonTipClicked += delegate { Zeigen(); };

            tabs = new TabControl { Dock = DockStyle.Fill };
            var mono = new Font("Consolas", 10f);

            // Tab 1: Zustand
            var t1 = new TabPage("Übersicht");
            balken = new Balken();                       // nur noch intern (Farbe), nicht angezeigt
            txtZustand = new RuhigesLabel { UseMnemonic = false };   // Textfassung fuer Bericht/Zwischenablage
            var kartenReihe = new TableLayoutPanel { Dock = DockStyle.Top, Height = 132, ColumnCount = 4, RowCount = 1, Padding = new Padding(0) };
            for (int i = 0; i < 4; i++) kartenReihe.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
            kachelGesund = new Kachel { Dock = DockStyle.Fill }; kachelKap = new Kachel { Dock = DockStyle.Fill };
            kachelLade = new Kachel { Dock = DockStyle.Fill }; kachelZeit = new Kachel { Dock = DockStyle.Fill };
            kartenReihe.Controls.Add(kachelGesund, 0, 0); kartenReihe.Controls.Add(kachelKap, 1, 0);
            kartenReihe.Controls.Add(kachelLade, 2, 0); kartenReihe.Controls.Add(kachelZeit, 3, 0);
            var mitte = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            mitte.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); mitte.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            details = new DetailListe { Dock = DockStyle.Fill, Titel = "Akku-Details" };
            hinweise = new Hinweise { Dock = DockStyle.Fill, Titel = "Hinweise & Tipps" };
            mitte.Controls.Add(details, 0, 0); mitte.Controls.Add(hinweise, 1, 0);
            var such = new Panel { Dock = DockStyle.Bottom, Height = 138, Padding = new Padding(0, 6, 0, 0) };
            var suchKarte = new KartenPanel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(14, 10, 14, 6) };
            Shown += delegate { such.Padding = new Padding((int)(6 * Skala), (int)(8 * Skala), (int)(6 * Skala), 0); };
            suchKarte.Controls.Add(new RuhigesLabel { UseMnemonic = false, Text = "Ersatzakku & Werkzeuge", Dock = DockStyle.Top, Height = 26, Font = new Font("Segoe UI Semibold", 11f), ForeColor = Stil.Text });
            such.Controls.Add(suchKarte);
            var suchFlow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true };
            suchKarte.Controls.Add(suchFlow); suchFlow.BringToFront();
            txtSuche = new TextBox { Width = 300, Margin = new Padding(3, 6, 6, 3), Font = new Font("Segoe UI", 10f) };
            txtSuche.TextChanged += delegate { sucheBearbeitet = txtSuche.Focused; };
            txtSuche.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Googeln(""); } };
            suchFlow.Controls.Add(txtSuche);
            suchFlow.Controls.Add(Knopf("Google", delegate { Googeln(""); }, true));
            suchFlow.Controls.Add(Knopf("Preise vergleichen", delegate { Googeln("shop"); }));
            suchFlow.Controls.Add(Knopf("Bilder", delegate { Googeln("isch"); }));
            suchFlow.Controls.Add(Knopf("Einbau-Anleitung", delegate { Googeln("anleitung"); }));
            suchFlow.Controls.Add(Knopf("Bericht speichern", delegate { BerichtSpeichern(); }));
            suchFlow.Controls.Add(Knopf("Kopieren", delegate
            {
                try { ZustandZeigen(); Clipboard.SetText(txtZustand.Text); status.Text = "Zusammenfassung in die Zwischenablage kopiert."; } catch { }
            }));
            t1.Controls.Add(mitte); t1.Controls.Add(kartenReihe); t1.Controls.Add(such);
            // Hoehe der unteren Karte passt sich an (1 oder 2 Knopfzeilen)
            EventHandler suchHoehe = delegate
            {
                int b = suchFlow.ClientSize.Width; if (b < 50) return;
                int h = suchFlow.GetPreferredSize(new Size(b, 0)).Height + S(26) + suchKarte.Padding.Vertical + such.Padding.Vertical + 4;
                if (Math.Abs(such.Height - h) > 2) such.Height = h;
            };
            suchFlow.SizeChanged += suchHoehe;

            // Tab 2: Live & eigene Messung
            var t2 = new TabPage("Live & Messung");
            txtLive = new RuhigesLabel { UseMnemonic = false, Dock = DockStyle.Top, Height = 240, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            diaLive = new Diagramm { Dock = DockStyle.Fill, Titel = "Leistung (positiv = Entladen, negativ = Laden), letzte 20 Minuten", Einheit = "W", XUhrzeit = true, NullLinie = true, MinXSpanne = 20.0 / 1440 };
            var leiste2 = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, Padding = new Padding(8, 4, 8, 4) };
            var btnReset = new Button { Text = "Messung neu starten", AutoSize = true };
            btnReset.Click += delegate { mess.Zuruecksetzen(); Aktualisieren(); };
            var btnLog = new Button { Text = "Messprotokoll-Ordner öffnen", AutoSize = true };
            btnLog.Click += delegate { try { Process.Start("explorer.exe", "\"" + ordner + "\""); } catch { } };
            leiste2.Controls.Add(btnReset); leiste2.Controls.Add(btnLog);
            var liveReihe = new TableLayoutPanel { Dock = DockStyle.Top, Height = 118, ColumnCount = 4, RowCount = 1 };
            for (int i = 0; i < 4; i++) liveReihe.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
            kLiveU = new Kachel { Dock = DockStyle.Fill }; kLiveP = new Kachel { Dock = DockStyle.Fill };
            kLiveI = new Kachel { Dock = DockStyle.Fill }; kLiveZ = new Kachel { Dock = DockStyle.Fill };
            liveReihe.Controls.Add(kLiveU, 0, 0); liveReihe.Controls.Add(kLiveP, 1, 0); liveReihe.Controls.Add(kLiveI, 2, 0); liveReihe.Controls.Add(kLiveZ, 3, 0);
            t2.Controls.Add(diaLive); t2.Controls.Add(txtLive); t2.Controls.Add(leiste2); t2.Controls.Add(liveReihe);

            // Tab 3: Verlauf
            var t3 = new TabPage("Verlauf & Prognose");
            txtVerlauf = new RuhigesLabel { UseMnemonic = false, Dock = DockStyle.Top, Height = 170, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            diaVerlauf = new Diagramm { Dock = DockStyle.Fill, Titel = "Volle Ladekapazität laut Windows-Akkubericht", Einheit = "Wh", XDatum = true };
            var leiste3 = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, Padding = new Padding(8, 4, 8, 4) };
            var btnNeu = new Button { Text = "Akkubericht neu einlesen", AutoSize = true };
            btnNeu.Click += delegate { StammdatenStarten(); };
            var btnHtml = new Button { Text = "Windows-Akkubericht (HTML) öffnen", AutoSize = true };
            btnHtml.Click += delegate { HtmlBericht(); };
            leiste3.Controls.Add(btnNeu); leiste3.Controls.Add(btnHtml);
            kVerlA = new Kachel(); kVerlB = new Kachel(); kVerl40 = new Kachel(); kVerl30 = new Kachel();
            t3.Controls.Add(diaVerlauf); t3.Controls.Add(txtVerlauf); t3.Controls.Add(leiste3); t3.Controls.Add(KachelReihe(kVerlA, kVerlB, kVerl40, kVerl30));

            // Tab 4: Einstellungen
            var t4 = new TabPage("Einstellungen");
            var f4 = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Padding = new Padding(16), AutoScroll = true };
            var cbTray = new CheckBox { Text = "Beim Schließen im Infobereich (neben der Uhr) weiterlaufen und messen", AutoSize = true, Checked = ein.InTray };
            cbTray.CheckedChanged += delegate { ein.InTray = cbTray.Checked; ein.Speichern(); };
            var cbAuto = new CheckBox { Text = "Mit Windows starten (im Infobereich, ohne Fenster)", AutoSize = true, Checked = Einstellungen.Autostart, Margin = new Padding(3, 8, 3, 3) };
            cbAuto.CheckedChanged += delegate
            {
                try { Einstellungen.AutostartSetzen(cbAuto.Checked, Ps1Pfad); }
                catch (Exception ex) { MessageBox.Show("Autostart konnte nicht geändert werden: " + ex.Message); }
            };
            f4.Controls.Add(Ueberschrift("Programm"));
            f4.Controls.Add(cbTray); f4.Controls.Add(cbAuto);
            var designZeile = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 6, 0, 0) };
            designZeile.Controls.Add(new Label { Text = "Design:", AutoSize = true, Margin = new Padding(3, 7, 6, 3) });
            cbDesign = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200 };
            cbDesign.Items.AddRange(new object[] { "Wie Windows", "Hell", "Dunkel" });
            cbDesign.SelectedIndex = ein.Design == "Hell" ? 1 : ein.Design == "Dunkel" ? 2 : 0;
            cbDesign.SelectedIndexChanged += delegate
            {
                ein.Design = cbDesign.SelectedIndex == 1 ? "Hell" : cbDesign.SelectedIndex == 2 ? "Dunkel" : "System";
                ein.Speichern(); DesignSetzen();
            };
            designZeile.Controls.Add(cbDesign);
            f4.Controls.Add(designZeile);
            f4.Controls.Add(Ueberschrift("Lade-Erinnerungen (schonen den Akku)"));
            f4.Controls.Add(GrenzZeile("Hinweis beim Laden, wenn der Akku", ein.HinweisOben, ein.Obergrenze, 50, 100, "% erreicht – Netzteil abziehen",
                delegate (bool an, int wert) { ein.HinweisOben = an; ein.Obergrenze = wert; ein.Speichern(); obenGemeldet = false; }));
            f4.Controls.Add(GrenzZeile("Hinweis im Akkubetrieb, wenn der Akku unter", ein.HinweisUnten, ein.Untergrenze, 5, 50, "% fällt – Netzteil anstecken",
                delegate (bool an, int wert) { ein.HinweisUnten = an; ein.Untergrenze = wert; ein.Speichern(); untenGemeldet = false; }));
            f4.Controls.Add(new Label
            {
                AutoSize = true, MaximumSize = new Size(820, 0), ForeColor = Color.DimGray, Margin = new Padding(3, 10, 3, 3),
                Text = "Lithium-Akkus altern am schnellsten bei 100 % Ladung, Hitze und Tiefentladung. Wer meist zwischen " +
                       "20 % und 80 % bleibt, verlängert die Lebensdauer deutlich. Eine feste Ladegrenze im BIOS bzw. in der " +
                       "Hersteller-Software ist noch besser als diese Erinnerung."
            });
            f4.Controls.Add(Ueberschrift("Feste Ladegrenze im Dell-BIOS"));
            f4.Controls.Add(DellGruppe());
            f4.Controls.Add(Ueberschrift("Akku kalibrieren (Prozentanzeige korrigieren)"));
            f4.Controls.Add(KalibrierungGruppe());
            var cbReal = new CheckBox { Text = "Im Infobereich den realistischen Ladestand (aus der Spannung) statt der Windows-Anzeige zeigen", AutoSize = true, Checked = ein.RealImSymbol, Margin = new Padding(3, 8, 3, 3) };
            cbReal.CheckedChanged += delegate { ein.RealImSymbol = cbReal.Checked; ein.Speichern(); trayText = ""; };
            f4.Controls.Add(cbReal);
            f4.Controls.Add(Ueberschrift("Daten"));
            f4.Controls.Add(new Label { AutoSize = true, ForeColor = Color.DimGray, Text = "Alle Messwerte und Einstellungen liegen in:  " + ordner });
            InKartenAufteilen(f4);
            t4.Controls.Add(f4);

            // Tab 5: Spruenge & Abschaltungen
            var t5 = new TabPage("Sprünge & Abschaltungen");
            txtSpruenge = new RuhigesLabel { UseMnemonic = false, Dock = DockStyle.Top, Height = 300, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            lvSpruenge = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = true, Font = new Font("Segoe UI", 9.5f) };
            lvSpruenge.Columns.Add("Zeitpunkt", S(120));
            lvSpruenge.Columns.Add("von", S(50), HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("auf", S(50), HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Spannung/Zelle vorher", S(140), HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Last vorher", S(80), HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Art", S(205));
            lvSpruenge.Columns.Add("Quelle", S(110));
            kSprA = new Kachel(); kSprB = new Kachel(); kSprC = new Kachel(); kSprD = new Kachel();
            t5.Controls.Add(lvSpruenge); t5.Controls.Add(txtSpruenge); t5.Controls.Add(KachelReihe(kSprA, kSprB, kSprC, kSprD));

            var t6 = BelastungstestSeite(mono);
            var t7 = LadenSeite(mono);
            tabs.TabPages.Add(t1); tabs.TabPages.Add(t2); tabs.TabPages.Add(t7); tabs.TabPages.Add(t6); tabs.TabPages.Add(t5); tabs.TabPages.Add(t3); tabs.TabPages.Add(t4);
            status = new Label { Dock = DockStyle.Bottom, Height = 24, ForeColor = Stil.Grau, BackColor = Stil.Hintergrund, Padding = new Padding(8, 4, 0, 0) };
            // Reiter ausblenden – Navigation ueber die Seitenleiste
            tabs.Appearance = TabAppearance.FlatButtons; tabs.ItemSize = new Size(0, 1); tabs.SizeMode = TabSizeMode.Fixed;
            BackColor = Stil.Hintergrund;
            // Rahmen des TabControls abschneiden: es sitzt etwas groesser in einem Container
            var tabHuelle = new Panel { Dock = DockStyle.Fill };
            tabs.Dock = DockStyle.None; tabHuelle.Controls.Add(tabs);
            EventHandler huelle = delegate
            {
                var dr = tabs.DisplayRectangle;
                int rechts = tabs.Width - dr.Right, unten = tabs.Height - dr.Bottom;
                tabs.Bounds = new Rectangle(-dr.X, -dr.Y, tabHuelle.ClientSize.Width + dr.X + rechts, tabHuelle.ClientSize.Height + dr.Y + unten);
            };
            tabHuelle.Resize += huelle; tabs.HandleCreated += huelle;
            Controls.Add(tabHuelle); Controls.Add(status); Controls.Add(Seitenleiste());
            status.Tag = "status";
            DesignSetzen();
            HilfetexteSetzen();
            HandleCreated += delegate { TitelleisteDunkel(Stil.Dunkel); };
            var warMinimiert = false;
            Resize += delegate
            {
                bool min = WindowState == FormWindowState.Minimized;
                if (warMinimiert && !min && Visible) SeiteZeigen();   // nach dem Wiederherstellen sofort aktuell
                warMinimiert = min;
            };
            Microsoft.Win32.UserPreferenceChangedEventHandler wechsel = delegate (object s, Microsoft.Win32.UserPreferenceChangedEventArgs e)
            {
                if (ein.Design == "System" && e.Category == Microsoft.Win32.UserPreferenceCategory.General && Stil.WindowsDunkel() != Stil.Dunkel)
                    try { BeginInvoke((MethodInvoker)DesignSetzen); } catch { }
            };
            Microsoft.Win32.SystemEvents.UserPreferenceChanged += wechsel;
            FormClosed += delegate { Microsoft.Win32.SystemEvents.UserPreferenceChanged -= wechsel; };
            AutoHoehe(txtLive, 260); AutoHoehe(txtVerlauf, 280); AutoHoehe(txtSpruenge, 160); AutoHoehe(txtLaden, 110); AutoHoehe(btText, 220);

            timer = new System.Windows.Forms.Timer { Interval = 2000 };
            timer.Tick += delegate { Aktualisieren(); };
            Load += delegate
            {
                string alt = letzterStand;
                var th = new Thread(delegate () { NotabschaltungPruefen(alt); }) { IsBackground = true };
                th.Start();
                FensterHerstellen();
                AutoGroesseNeu(this);
                StammdatenStarten(); Aktualisieren(); timer.Start();
                if (startMinimiert) BeginInvoke((MethodInvoker)delegate { Hide(); Opacity = 1; });
            };
            ResumeLayout(false);
            PerformLayout();
        }

        static bool imSelbsttest;
        void FensterMerken()
        {
            if (imSelbsttest) return;
            try
            {
                var r = WindowState == FormWindowState.Normal ? Bounds : RestoreBounds;
                ein.Fenster = r.X + "," + r.Y + "," + r.Width + "," + r.Height + "," + (WindowState == FormWindowState.Maximized);
                ein.Seite = tabs.SelectedIndex;
                ein.Speichern();
            }
            catch { }
        }

        void FensterHerstellen()
        {
            if (imSelbsttest) return;
            try
            {
                if (ein.Seite > 0 && ein.Seite < tabs.TabCount) tabs.SelectedIndex = ein.Seite;
                var t = ein.Fenster.Split(','); if (t.Length < 5) return;
                var r = new Rectangle(int.Parse(t[0]), int.Parse(t[1]), int.Parse(t[2]), int.Parse(t[3]));
                bool sichtbar = false;
                foreach (var sc in Screen.AllScreens) if (sc.WorkingArea.IntersectsWith(new Rectangle(r.X + 50, r.Y, Math.Max(1, r.Width - 100), 40))) sichtbar = true;
                if (!sichtbar || r.Width < MinimumSize.Width / 2) return;
                StartPosition = FormStartPosition.Manual; Bounds = r;
                if (t[4] == "True") WindowState = FormWindowState.Maximized;
            }
            catch { }
        }

        // Strg+1 … Strg+7 wechseln die Seite, F5 aktualisiert
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys k = keyData & Keys.KeyCode;
            if ((keyData & Keys.Control) == Keys.Control && k >= Keys.D1 && k <= Keys.D9)
            {
                int i = k - Keys.D1; if (i < tabs.TabCount) { tabs.SelectedIndex = i; return true; }
            }
            if (keyData == Keys.F5) { Aktualisieren(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        public static float Skala = 1f;
        static void DpiEinschalten()
        {
            try { SetProcessDPIAware(); } catch { }
            try { using (var g = Graphics.FromHwnd(IntPtr.Zero)) Skala = Math.Max(1f, g.DpiX / 96f); } catch { }
        }
        static int S(int px) { return (int)Math.Round(px * Skala); }

        public Hauptfenster(string ordner, bool minimiert) : this(ordner)
        {
            startMinimiert = minimiert;
            if (minimiert) { Opacity = 0; ShowInTaskbar = true; }
        }

        static int fehlerAnzahl;
        static void FehlerLoggen(Exception ex)
        {
            if (ex == null) return;
            try
            {
                // hoechstens 50 Eintraege pro Sitzung, damit eine Fehlerschleife die Platte nicht fuellt
                if (++fehlerAnzahl > 50) return;
                File.AppendAllText(Path.Combine(Ordner(), "fehler.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + ex.GetType().Name + ": " + ex.Message + "\r\n" + ex.StackTrace + "\r\n\r\n", Encoding.UTF8);
            }
            catch { }
        }

        void Zeigen()
        {
            Show(); Opacity = 1;
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            Activate();
        }

        // ------------------------------------------------------------ Dell-BIOS-Ladegrenze
        static readonly string[] dellModi = { "Standard", "Express", "PrimAcUse", "Adaptive", "Custom" };
        static readonly string[] dellNamen = {
            "Standard – lädt immer bis 100 %",
            "ExpressCharge – schnell, belastet den Akku mehr",
            "Hauptsächlich Netzbetrieb – Dell begrenzt die Ladung",
            "Adaptiv – Dell passt sich der Nutzung an",
            "Benutzerdefiniert – eigene Start-/Stopp-Grenze" };
        ComboBox cbModus; NumericUpDown nuStart, nuStop; Label lbDell; Button btnLesen, btnSetzen;

        Control DellGruppe()
        {
            var p = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Margin = new Padding(0) };
            var z1 = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            cbModus = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 320, Margin = new Padding(3, 4, 8, 3) };
            cbModus.Items.AddRange(dellNamen);
            nuStart = new NumericUpDown { Minimum = 50, Maximum = 95, Value = 50, Width = 52, Increment = 5 };
            nuStop = new NumericUpDown { Minimum = 55, Maximum = 100, Value = 80, Width = 52, Increment = 5 };
            cbModus.SelectedIndexChanged += delegate { nuStart.Enabled = nuStop.Enabled = cbModus.SelectedIndex == 4; };
            z1.Controls.Add(cbModus);
            z1.Controls.Add(new Label { Text = "Laden ab", AutoSize = true, Margin = new Padding(3, 7, 3, 3) });
            z1.Controls.Add(nuStart);
            z1.Controls.Add(new Label { Text = "% bis", AutoSize = true, Margin = new Padding(3, 7, 3, 3) });
            z1.Controls.Add(nuStop);
            z1.Controls.Add(new Label { Text = "%", AutoSize = true, Margin = new Padding(3, 7, 3, 3) });
            var z2 = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            btnLesen = Knopf("Aktuelle Einstellung auslesen", delegate { DellAusfuehren(null, 0, 0); });
            btnSetzen = Knopf("Übernehmen", delegate
            {
                if (cbModus.SelectedIndex < 0) return;
                int s = (int)nuStart.Value, e = (int)nuStop.Value;
                if (cbModus.SelectedIndex == 4 && e - s < 5) { MessageBox.Show("Die Stopp-Grenze muss mindestens 5 % über der Start-Grenze liegen."); return; }
                if (MessageBox.Show("Ladekonfiguration im BIOS auf\n\n" + dellNamen[cbModus.SelectedIndex] +
                    (cbModus.SelectedIndex == 4 ? "  (" + s + " % – " + e + " %)" : "") +
                    "\n\nsetzen? Windows fragt danach nach Administratorrechten.\nDas lässt sich hier jederzeit wieder ändern.",
                    "Dell-Ladegrenze", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    DellAusfuehren(dellModi[cbModus.SelectedIndex], s, e);
            });
            btnSetzen.Enabled = false;
            z2.Controls.Add(btnLesen); z2.Controls.Add(btnSetzen);
            lbDell = new Label { AutoSize = true, MaximumSize = new Size(820, 0), ForeColor = Color.DimGray, Margin = new Padding(3, 4, 3, 3) };
            lbDell.Text = DellStatusText();
            int idx = Array.IndexOf(dellModi, ein.BiosModus);
            if (idx >= 0) cbModus.SelectedIndex = idx; else cbModus.SelectedIndex = 4;
            if (ein.BiosStart >= 50) nuStart.Value = Math.Min(95, ein.BiosStart);
            if (ein.BiosStop >= 55) nuStop.Value = Math.Min(100, ein.BiosStop);
            p.Controls.Add(z1); p.Controls.Add(z2); p.Controls.Add(lbDell);
            return p;
        }

        string DellStatusText()
        {
            int idx = Array.IndexOf(dellModi, ein.BiosModus);
            string s = idx < 0 ? "Noch nicht ausgelesen. " : "Zuletzt ausgelesen: " + dellNamen[idx] +
                (ein.BiosModus == "Custom" ? " (" + ein.BiosStart + " % – " + ein.BiosStop + " %)" : "") + ". ";
            return s + "Die Grenze gilt dauerhaft, auch ohne dieses Tool. Empfehlung bei viel Netzbetrieb: " +
                   "Benutzerdefiniert 50 % – 80 %. Auslesen und Ändern brauchen Administratorrechte (Windows fragt nach).";
        }

        static string DellStatus(int c)
        {
            switch (c)
            {
                case 0: return "erfolgreich";
                case 1: return "fehlgeschlagen";
                case 2: return "ungültiger Wert";
                case 3: return "Zugriff verweigert – ist ein BIOS-Passwort gesetzt? Dann direkt im BIOS (F2) einstellen";
                case 4: return "von diesem Gerät nicht unterstützt";
                default: return "Fehlercode " + c;
            }
        }

        void DellAusfuehren(string modus, int start, int stop)
        {
            string helfer = Path.Combine(Path.GetDirectoryName(Ps1Pfad == "" ? Application.ExecutablePath : Ps1Pfad), "DellLadegrenze.ps1");
            if (!File.Exists(helfer)) { MessageBox.Show("DellLadegrenze.ps1 fehlt neben AkkuTool.ps1."); return; }
            string aus = Path.Combine(Path.GetTempPath(), "akkutool_dell_" + Guid.NewGuid().ToString("N") + ".txt");
            string args = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + helfer + "\" -Ausgabe \"" + aus + "\"";
            if (modus != null) args += " -Modus " + modus + " -Start " + start + " -Stop " + stop;
            btnLesen.Enabled = btnSetzen.Enabled = false;
            lbDell.Text = "Warte auf Administrator-Bestätigung …";
            var th = new Thread(delegate ()
            {
                string text;
                try
                {
                    var psi = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"), args)
                    { Verb = "runas", UseShellExecute = true, WindowStyle = ProcessWindowStyle.Hidden };
                    using (var pr = Process.Start(psi)) pr.WaitForExit(60000);
                    text = File.Exists(aus) ? File.ReadAllText(aus, Encoding.UTF8) : "FEHLER;Keine Antwort vom Hilfsskript";
                    try { File.Delete(aus); } catch { }
                }
                catch (System.ComponentModel.Win32Exception ex)
                {
                    text = ex.NativeErrorCode == 1223 ? "FEHLER;Abgebrochen – Administratorrechte wurden nicht erteilt" : "FEHLER;" + ex.Message;
                }
                catch (Exception ex) { text = "FEHLER;" + ex.Message; }
                try { BeginInvoke((MethodInvoker)delegate { DellAuswerten(text, modus != null); }); } catch { }
            });
            th.IsBackground = true; th.Start();
        }

        void DellAuswerten(string text, bool gesetzt)
        {
            btnLesen.Enabled = true;
            var meldung = new StringBuilder();
            string modus = null; int s = -1, e = -1; bool fehler = false;
            foreach (var zeile in text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var t = zeile.Split(';');
                if (t[0] == "FEHLER") { meldung.Append("Fehler: " + (t.Length > 1 ? t[1] : "") + " "); fehler = true; }
                if (t[0] == "ENUM" && t.Length > 2 && t[1] == "PrimaryBattChargeCfg") modus = t[2];
                if (t[0] == "INT" && t.Length > 2 && t[1] == "CustomChargeStart") int.TryParse(t[2], out s);
                if (t[0] == "INT" && t.Length > 2 && t[1] == "CustomChargeStop") int.TryParse(t[2], out e);
                if (t[0] == "SET" && t.Length > 3)
                {
                    int c; int.TryParse(t[3], out c);
                    if (c != 0) { meldung.Append(t[1] + " = " + t[2] + ": " + DellStatus(c) + ". "); fehler = true; }
                }
            }
            if (modus != null)
            {
                ein.BiosModus = modus; if (s >= 0) ein.BiosStart = s; if (e >= 0) ein.BiosStop = e; ein.Speichern();
                int idx = Array.IndexOf(dellModi, modus);
                if (idx >= 0) cbModus.SelectedIndex = idx;
                if (s >= 50 && s <= 95) nuStart.Value = s;
                if (e >= 55 && e <= 100) nuStop.Value = e;
                btnSetzen.Enabled = true;
                lbDell.Text = (gesetzt && !fehler ? "✔ Gespeichert. " : "") + meldung + DellStatusText();
                lbDell.ForeColor = fehler ? Color.FromArgb(185, 28, 28) : (gesetzt ? Color.FromArgb(21, 128, 61) : Color.DimGray);
            }
            else
            {
                if (!fehler) meldung.Append("Dieses Gerät bietet keine Dell-Ladekonfiguration über Windows an. ");
                lbDell.Text = meldung.ToString();
                lbDell.ForeColor = Color.FromArgb(185, 28, 28);
            }
            Aktualisieren();
        }

        // ------------------------------------------------------------ Laden
        class Ladung
        {
            public DateTime Start, Ende, LetztesLaden;
            public string Netzteil = "";
            public double Von, Bis, EnergieWh, MaxW;
            public double UnterSek, MaxZuschussW;   // Netzteil steckt, Akku muss trotzdem mithelfen
            public List<double> X = new List<double>(), Proz = new List<double>(), W = new List<double>();
            public double Dauer { get { return (Ende - Start).TotalHours; } }
            public double AvgW { get { return Dauer > 0 ? EnergieWh / Dauer : 0; } }
        }
        Ladung ladung;
        List<string[]> ladungen = new List<string[]>();
        string ladeDatei;
        TextBox txtNetzteil; Label txtLaden; Diagramm diaLadeProz, diaLadeW; ListView lvLadungen;
        int angezeigteLadungen = -1;

        TabPage LadenSeite(Font mono)
        {
            ladeDatei = Path.Combine(ordner, "ladungen.csv");
            try
            {
                if (File.Exists(ladeDatei))
                    foreach (var z in File.ReadAllLines(ladeDatei, Encoding.UTF8))
                        if (z.Length > 0 && char.IsDigit(z[0])) ladungen.Add(z.Split(';'));
            }
            catch { }
            var t = new TabPage("Laden");
            var oben = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 40, Padding = new Padding(8, 6, 8, 0) };
            oben.Controls.Add(new Label { Text = "Netzteil / Kabel dieser Ladung:", AutoSize = true, Margin = new Padding(3, 7, 3, 3) });
            txtNetzteil = new TextBox { Width = 300, Text = ladungen.Count > 0 && ladungen[ladungen.Count - 1].Length > 2 ? ladungen[ladungen.Count - 1][2] : "Original-Netzteil" };
            txtNetzteil.TextChanged += delegate { if (ladung != null) ladung.Netzteil = txtNetzteil.Text.Trim(); };
            oben.Controls.Add(txtNetzteil);
            oben.Controls.Add(new Label { Text = "(eintragen, um Ladegeräte zu vergleichen)", AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(6, 7, 3, 3) });
            txtLaden = new RuhigesLabel { UseMnemonic = false, Dock = DockStyle.Top, Height = 250, Font = mono, Padding = new Padding(12, 4, 12, 0) };
            var grid = new TableLayoutPanel { Dock = DockStyle.Top, Height = 220, ColumnCount = 2 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            diaLadeProz = new Diagramm { Dock = DockStyle.Fill, Titel = "Ladestand dieser Ladung", Einheit = "%", XUhrzeit = true, MinXSpanne = 10.0 / 1440, MinYSpanne = 10 };
            diaLadeW = new Diagramm { Dock = DockStyle.Fill, Titel = "Ladeleistung (unter 0 = Akku muss mithelfen)", Einheit = "W", XUhrzeit = true, NullLinie = true, MinXSpanne = 10.0 / 1440, MinYSpanne = 5, Linie = Color.FromArgb(22, 163, 74) };
            grid.Controls.Add(diaLadeProz, 0, 0); grid.Controls.Add(diaLadeW, 1, 0);
            lvLadungen = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = true };
            foreach (var c in new object[][] { new object[] { "Datum", 110 }, new object[] { "Netzteil / Kabel", 140 }, new object[] { "von → auf", 85 },
                new object[] { "Dauer", 60 }, new object[] { "Energie", 70 }, new object[] { "Ø Leistung", 80 }, new object[] { "Max", 60 }, new object[] { "Bewertung", 175 } })
                lvLadungen.Columns.Add((string)c[0], S((int)c[1]));
            kLadeA = new Kachel(); kLadeB = new Kachel(); kLadeC = new Kachel(); kLadeD = new Kachel();
            t.Controls.Add(lvLadungen); t.Controls.Add(grid); t.Controls.Add(txtLaden); t.Controls.Add(KachelReihe(kLadeA, kLadeB, kLadeC, kLadeD)); t.Controls.Add(oben);
            return t;
        }

        // Bestes bisher gemessenes Maximum = Referenz fuer "volle Ladegeschwindigkeit" dieses Laptops
        double BesteLadeleistung()
        {
            double b = 0;
            foreach (var z in ladungen) if (z.Length >= 8) { double v = D(z[7]); if (v > b) b = v; }
            if (ladung != null) b = Math.Max(b, ladung.MaxW);
            return b;
        }

        static string LadeBewertung(double maxW, double von, double beste, double unterSek, double zuschuss)
        {
            if (unterSek >= 10)
                return "reicht nicht bei hoher Last – Akku half " + (unterSek >= 90 ? P(unterSek / 60, "0") + " min" : P(unterSek, "0") + " s") +
                       " mit (bis " + P(zuschuss, "0") + " W)";
            return LadeBewertung(maxW, von, beste);
        }

        static string LadeBewertung(double maxW, double von, double beste)
        {
            if (maxW <= 0) return "";
            if (von >= 80) return "kaum aussagekräftig (Start über 80 %)";
            if (maxW < 10) return "sehr langsam – Netzteil/Kabel zu schwach?";
            if (beste <= 0) return "";
            double q = maxW / beste;
            if (q >= 0.8) return "volle Geschwindigkeit";
            if (q >= 0.5) return "etwas gedrosselt (" + (q * 100).ToString("0") + " % vom Besten)";
            return "langsam (" + (q * 100).ToString("0") + " % vom Besten) – Netzteil/Kabel prüfen";
        }

        DateTime unterSeit = DateTime.MinValue, letzteUnterWarnung = DateTime.MinValue;
        bool Unterversorgt { get { return w.Ok && w.Netz && w.Entlaedt && w.Leistung > 500; } }

        void LadungVerfolgen(double proz)
        {
            if (!w.Ok || double.IsNaN(proz)) return;
            if (w.Netz && ladung == null)
                ladung = new Ladung { Start = w.Zeit, Von = proz, Bis = proz, Netzteil = txtNetzteil.Text.Trim(), LetztesLaden = w.Zeit, Ende = w.Zeit };
            if (ladung == null) return;
            double dt = (w.Zeit - ladung.Ende).TotalHours;
            bool luecke = !(dt > 0 && dt < 0.02);
            if (w.Laedt && w.Leistung < 0)
            {
                double pw = -w.Leistung / 1000.0;
                if (!luecke) ladung.EnergieWh += pw * dt;
                ladung.LetztesLaden = w.Zeit; ladung.MaxW = Math.Max(ladung.MaxW, pw);
            }
            if (w.Netz)
            {
                ladung.Ende = w.Zeit; ladung.Bis = proz;
                ladung.X.Add(w.Zeit.ToOADate()); ladung.Proz.Add(proz); ladung.W.Add(-w.Leistung / 1000.0);   // negativ = Akku hilft mit
                if (ladung.X.Count > 4000) Ausduennen(ladung.X, ladung.Proz, ladung.W);   // lange am Netz: Speicher begrenzen
            }

            // Netzteil steckt, aber der Akku wird entladen -> Netzteil liefert zu wenig
            if (Unterversorgt)
            {
                double zuschuss = w.Leistung / 1000.0;
                if (!luecke) ladung.UnterSek += dt * 3600;
                ladung.MaxZuschussW = Math.Max(ladung.MaxZuschussW, zuschuss);
                if (unterSeit == DateTime.MinValue) unterSeit = DateTime.Now;
                if ((DateTime.Now - unterSeit).TotalSeconds >= 10 && (DateTime.Now - letzteUnterWarnung).TotalMinutes >= 15)
                {
                    letzteUnterWarnung = DateTime.Now;
                    tray.ShowBalloonTip(10000, "Netzteil reicht nicht",
                        "Trotz Netzteil kommen " + P(zuschuss, "0") + " W aus dem Akku. Bei deinem Akku droht eine Abschaltung – Last senken oder stärkeres Netzteil nutzen.",
                        ToolTipIcon.Warning);
                }
            }
            else unterSeit = DateTime.MinValue;

            if (!w.Netz) LadungAbschliessen();                                  // Netzteil abgezogen
            else if ((DateTime.Now - ladung.LetztesLaden).TotalMinutes > 30 && ladung.UnterSek < 1 && !w.Laedt) LadungAbschliessen();   // lange voll am Netz
        }

        // jeden zweiten Punkt entfernen (Verlauf bleibt erhalten, nur groeber)
        static void Ausduennen(params List<double>[] listen)
        {
            foreach (var l in listen)
            {
                int j = 0;
                for (int i = 0; i < l.Count; i += 2) l[j++] = l[i];
                if (l.Count % 2 == 0 && j > 0) l[j - 1] = l[l.Count - 1];   // letzten Punkt behalten
                l.RemoveRange(j, l.Count - j);
            }
        }

        void LadungAbschliessen()
        {
            var l = ladung; ladung = null;
            if (l == null) return;
            bool geladen = l.EnergieWh >= 0.3 && (l.LetztesLaden - l.Start).TotalMinutes >= 2;
            if (!geladen && l.UnterSek < 30) return;
            if (geladen && l.UnterSek < 1) l.Ende = l.LetztesLaden;
            double ladeStd = (l.LetztesLaden - l.Start).TotalHours;
            var z = new string[] { l.Start.ToString("yyyy-MM-dd HH:mm"), l.Ende.ToString("yyyy-MM-dd HH:mm"), l.Netzteil.Replace(";", ","),
                I(l.Von), I(l.Bis), I(l.EnergieWh), I(ladeStd > 0 ? l.EnergieWh / ladeStd : 0), I(l.MaxW), I(l.UnterSek), I(l.MaxZuschussW) };
            ladungen.Add(z);
            try
            {
                bool neu = !File.Exists(ladeDatei);
                using (var sw = new StreamWriter(ladeDatei, true, Encoding.UTF8))
                {
                    if (neu) sw.WriteLine("Start;Ende;Netzteil;Von_%;Bis_%;Energie_Wh;Avg_W;Max_W;Akku_half_s;Max_Zuschuss_W");
                    sw.WriteLine(string.Join(";", z));
                }
            }
            catch { }
            angezeigteLadungen = -1;
        }

        void LadenKacheln(double proz)
        {
            if (!w.Ok) return;
            if (w.Laedt && w.Leistung < 0)
            {
                double pw = -w.Leistung / 1000.0, rate = w.Vollkap > 0 ? pw / (w.Vollkap / 1000.0) * 100 : 0;
                kLadeA.Setzen("Ladeleistung", P(pw, "0.0") + " W", "in den Akku", Stil.Akzent, Stil.Akzent);
                double bis80 = rate > 0 && proz < 80 ? (80 - proz) / rate : 0;
                kLadeB.Setzen("Bis 80 %", proz >= 80 ? "erreicht" : Dauer(bis80), proz >= 80 ? "schonend: abstecken" : "ca. " + DateTime.Now.AddHours(bis80).ToString("HH:mm") + " Uhr", Stil.Text, Color.Empty);
            }
            else if (Unterversorgt)
            {
                kLadeA.Setzen("Netzteil zu schwach", "−" + P(w.Leistung / 1000.0, "0.0") + " W", "Akku muss mithelfen", Stil.Orange, Stil.Orange);
                kLadeB.Setzen("Bis 80 %", "–", "lädt gerade nicht", Stil.Text, Color.Empty);
            }
            else
            {
                kLadeA.Setzen("Ladeleistung", "–", w.Netz ? "am Netz, lädt nicht" : "Akkubetrieb", Stil.Grau, Color.Empty);
                kLadeB.Setzen("Bis 80 %", double.IsNaN(proz) ? "–" : proz >= 80 ? "erreicht" : "–", w.Netz ? "voll oder Ladestopp" : "Netzteil nicht angesteckt", Stil.Text, Color.Empty);
            }
            if (ladung != null)
                kLadeC.Setzen("Diese Ladung", "+" + P(ladung.EnergieWh, "0.0") + " Wh", "seit " + ladung.Start.ToString("HH:mm") + ", " + P(ladung.Von, "0") + " → " + P(ladung.Bis, "0") + " %", Stil.Text, Color.Empty);
            else kLadeC.Setzen("Diese Ladung", "–", "startet beim Anstecken", Stil.Text, Color.Empty);
            double beste = BesteLadeleistung();
            kLadeD.Setzen("Beste Ladeleistung", beste > 0 ? P(beste, "0.0") + " W" : "–", "bester bisher", Stil.Text, Color.Empty);
        }

        void BtKacheln()
        {
            if (bt != null) return;
            var h = BtHistorie();
            string[] t = h.Count > 0 ? h[h.Count - 1] : null;
            if (t == null || t.Length < 9)
            {
                foreach (var k in new Kachel[] { kBtA, kBtB, kBtC, kBtD }) k.Setzen("Letzter Test", "–", "noch kein Test", Stil.Grau, Color.Empty);
                return;
            }
            // Widerstand/Abschaltgrenze ueber die letzten Tests zusammengefasst (wie in der Uebersicht)
            testCacheZeit = DateTime.MinValue; TestCache();
            double r = double.IsNaN(widerstandCache) ? D(t[3]) : widerstandCache * 1000, umin = D(t[5]), ab = double.IsNaN(abschaltCache) ? D(t[7]) : abschaltCache;
            int anzahl = Math.Min(3, h.Count);
            Color rf = r >= 300 ? Stil.Rot : r >= 150 ? Stil.Orange : Stil.Gruen;
            Color uf = umin < 3.3 ? Stil.Rot : umin < 3.45 ? Stil.Orange : Stil.Gruen;
            Color af = ab >= 15 ? Stil.Rot : ab >= 8 ? Stil.Orange : Stil.Gruen;
            kBtA.Setzen("Innenwiderstand", P(r, "0") + " mΩ", (r >= 300 ? "stark gealtert" : r >= 150 ? "gealtert" : "gut") + (anzahl > 1 ? " (Median " + anzahl + " Tests)" : ""), rf, rf);
            kBtB.Setzen("Tiefste Spannung", Zahl(t[5], "0.00") + " V", "pro Zelle, letzter Test", uf, uf);
            kBtC.Setzen("Abschaltung ab", "~" + P(ab, "0") + " %", anzahl > 1 ? "vorsichtigster Wert" : "Anzeige bei Volllast", af, af);
            kBtD.Setzen("Letzter Test", t[0].Length >= 16 ? t[0].Substring(8, 2) + "." + t[0].Substring(5, 2) + ". " + t[0].Substring(11, 5) : t[0], "Ø " + Zahl(t[2], "0") + " W" + (h.Count > 1 ? ", " + h.Count + " Tests" : ""), Stil.Text, Color.Empty);
        }

        void LadenZeigen(double proz)
        {
            LadenKacheln(proz);
            var sb = new StringBuilder();
            int z = Zellen;
            if (!w.Ok) { txtLaden.Text = "Kein Akku gefunden."; return; }
            double U = w.Spannung / 1000.0;
            if (w.Laedt && w.Leistung < 0)
            {
                double pw = -w.Leistung / 1000.0, rate = w.Vollkap > 0 ? pw / (w.Vollkap / 1000.0) * 100 : 0;   // %/h
                sb.AppendLine("LÄDT   " + P(proz, "0.0") + " %   •   " + (U > 0 ? P(pw / U, "0.00") + " A   •   " + P(U / z, "0.000") + " V/Zelle" : ""));
                if (rate > 0)
                {
                    double bis80 = proz < 80 ? (80 - proz) / rate : 0;
                    double bis100 = bis80 + (100 - Math.Max(80, proz)) / rate * 2.0;     // ab ca. 80 % wird langsamer geladen
                    sb.AppendLine("Bis 100 %:  " + Dauer(bis100) + "  (ca. " + DateTime.Now.AddHours(bis100).ToString("HH:mm") + " Uhr, geschätzt – zum Ende hin langsamer)");
                }
            }
            else if (Unterversorgt)
            {
                double zw = w.Leistung / 1000.0;
                sb.AppendLine("⚠ NETZTEIL ZU SCHWACH   " + P(proz, "0") + " %   – trotz Netzteil kommen " + P(zw, "0.0") + " W aus dem Akku!");
                sb.AppendLine("  Der Laptop braucht gerade mehr, als das Netzteil liefert. Last senken oder stärkeres Netzteil nutzen –");
                sb.AppendLine("  bei einem schwachen Akku kann der Laptop sonst sogar am Netzteil ausgehen.");
            }
            else if (w.Netz)
                sb.AppendLine("AM NETZ, LÄDT NICHT   " + P(proz, "0") + " %   – " +
                    (proz >= 97 ? "Akku voll." : (ein.BiosModus == "Custom" && proz >= ein.BiosStop - 3) || ein.BiosModus == "PrimAcUse" ? "Ladegrenze im BIOS erreicht." :
                     "Laden pausiert (Ladegrenze, Temperatur oder Netzteil zu schwach für Laden + Betrieb)."));
            else sb.AppendLine("AKKUBETRIEB   " + P(proz, "0") + " %   – Netzteil anstecken, um eine Ladung aufzuzeichnen.");

            if (ladung != null)
            {
                double beste = BesteLadeleistung();
                sb.AppendLine();
                sb.AppendLine("Diese Ladung (" + (ladung.Netzteil == "" ? "Netzteil ohne Namen" : ladung.Netzteil) + "):  Ø " + P((ladung.LetztesLaden - ladung.Start).TotalHours > 0 ? ladung.EnergieWh / (ladung.LetztesLaden - ladung.Start).TotalHours : 0, "0.0") + " W,  max " + P(ladung.MaxW, "0.0") + " W");
                if ((ladung.LetztesLaden - ladung.Start).TotalMinutes >= 2)
                {
                    string b = LadeBewertung(ladung.MaxW, ladung.Von, beste, ladung.UnterSek, ladung.MaxZuschussW);
                    if (b != "") sb.AppendLine("Bewertung: " + b + (beste > 0 ? "   (bester Wert bisher: " + P(beste, "0.0") + " W)" : ""));
                }
            }
            sb.AppendLine();
            sb.AppendLine("TIPPS ZUM LADEN");
            sb.AppendLine("• Angezeigt wird nur, was in den Akku fließt – das Netzteil versorgt zusätzlich den Laptop.");
            sb.AppendLine("• Schwaches USB-C-Netzteil + hoher Verbrauch = langsames oder gar kein Laden.");
            sb.AppendLine("• Schonend: zwischen 20 und 80 % laden, nicht unter Volllast, nicht auf weicher Unterlage.");
            if (sd != null && sd.Laptop.StartsWith("Dell", StringComparison.OrdinalIgnoreCase))
                sb.AppendLine("• Dell: Fremde USB-C-Netzteile liefern höchstens 100 W (20 V × 5 A, nur mit 5-A-Kabel) –\n" +
                              "  daher „langsames Netzteil“. Für Volllast das Dell-130-W-Netzteil nutzen.");
            txtLaden.Text = sb.ToString();

            if (ladung != null)
            {
                diaLadeProz.X = new List<double>(ladung.X); diaLadeProz.Y = new List<double>(ladung.Proz);
                diaLadeW.X = new List<double>(ladung.X); diaLadeW.Y = new List<double>(ladung.W);
                diaLadeProz.Invalidate(); diaLadeW.Invalidate();
            }

            if (ladungen.Count != angezeigteLadungen)
            {
                angezeigteLadungen = ladungen.Count;
                double beste = BesteLadeleistung();
                lvLadungen.BeginUpdate(); lvLadungen.Items.Clear();
                for (int i = ladungen.Count - 1; i >= 0; i--)
                {
                    var r = ladungen[i]; if (r.Length < 8) continue;
                    DateTime a, e;
                    DateTime.TryParseExact(r[0], "yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture, DateTimeStyles.None, out a);
                    DateTime.TryParseExact(r[1], "yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture, DateTimeStyles.None, out e);
                    var it = new ListViewItem(a.ToString("dd.MM.yyyy HH:mm"));
                    it.SubItems.Add(r[2]);
                    it.SubItems.Add(Zahl(r[3], "0") + " → " + Zahl(r[4], "0") + " %");
                    it.SubItems.Add(Dauer((e - a).TotalHours));
                    it.SubItems.Add(Zahl(r[5], "0.0") + " Wh");
                    it.SubItems.Add(Zahl(r[6], "0.0") + " W");
                    it.SubItems.Add(Zahl(r[7], "0.0") + " W");
                    it.SubItems.Add(LadeBewertung(D(r[7]), D(r[3]), beste, r.Length > 8 ? D(r[8]) : 0, r.Length > 9 ? D(r[9]) : 0));
                    lvLadungen.Items.Add(it);
                }
                lvLadungen.EndUpdate();
            }
        }

        // ------------------------------------------------------------ Realistischer Ladestand
        double realSoc = double.NaN;               // geglaettet, in %
        DateTime entladenSeit = DateTime.MinValue;

        // Innenwiderstand (Ohm) und Abschalt-Prognose (% Anzeige) aus den letzten Belastungstests
        void LetzterTest(out double r, out double abschalt)
        {
            // die letzten (bis zu) 3 Tests der letzten 60 Tage: Widerstand = Median, Abschaltgrenze = vorsichtigster (hoechster) Wert
            r = double.NaN; abschalt = double.NaN;
            var l = BtHistorie();
            var rs = new List<double>();
            for (int i = l.Count - 1; i >= 0 && rs.Count < 3; i--)
            {
                if (l[i].Length < 8) continue;
                DateTime d;
                if (DateTime.TryParse(l[i][0], CultureInfo.InvariantCulture, DateTimeStyles.None, out d) && (DateTime.Now - d).TotalDays > 60 && rs.Count > 0) break;
                double rr = D(l[i][3]) / 1000.0, ab = D(l[i][7]);
                if (rr > 0.005 && rr < 1.5) rs.Add(rr);
                if (!double.IsNaN(ab)) abschalt = double.IsNaN(abschalt) ? Math.Max(0, ab) : Math.Max(abschalt, ab);
            }
            if (rs.Count > 0) { rs.Sort(); r = rs[rs.Count / 2]; }
        }

        double widerstandCache = double.NaN, abschaltCache = double.NaN; DateTime testCacheZeit = DateTime.MinValue;
        double Widerstand
        {
            get
            {
                TestCache();
                if (!double.IsNaN(widerstandCache)) return widerstandCache;
                double m = mess.MedianWiderstand();
                return double.IsNaN(m) ? 0.15 : m;
            }
        }
        double AbschaltProzent { get { TestCache(); return abschaltCache; } }
        void TestCache()
        {
            if ((DateTime.Now - testCacheZeit).TotalSeconds < 30) return;
            testCacheZeit = DateTime.Now;
            LetzterTest(out widerstandCache, out abschaltCache);
        }

        // Ladestand aus der Spannung: Ruhespannung = Klemmenspannung + Strom x Innenwiderstand -> typische Lithium-Kurve
        void RealistischBerechnen()
        {
            if (!w.Ok || !w.Entlaedt || w.Spannung <= 0) { realSoc = double.NaN; entladenSeit = DateTime.MinValue; return; }
            if (entladenSeit == DateTime.MinValue) entladenSeit = DateTime.Now;
            if ((DateTime.Now - entladenSeit).TotalMinutes < 2) return;     // Spannung muss sich nach dem Laden erst setzen
            double U = w.Spannung / 1000.0, P = w.Leistung / 1000.0;
            if (P > 25) return;                                              // bei hoher Last zu ungenau
            double soc = OcvZuSoc((U + P / U * Widerstand) / Zellen);
            realSoc = double.IsNaN(realSoc) ? soc : realSoc * 0.92 + soc * 0.08;
        }

        // ------------------------------------------------------------ Kalibrierung
        Label kalText; Button kalKnopf;
        static readonly string[] kalSchritte = {
            "",
            "Schritt 1 von 3: Netzteil anstecken und auf 100 % laden.",
            "Schritt 2 von 3: Netzteil abziehen und den Laptop normal benutzen, bis er bei leerem Akku in den Ruhezustand\n" +
            "geht oder ausgeht. Nicht zwischendurch laden. Vorher speichern!",
            "Schritt 3 von 3: Netzteil anstecken und ohne Unterbrechung auf 100 % laden.",
            "Kalibrierung abgeschlossen." };

        Control KalibrierungGruppe()
        {
            var p = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Margin = new Padding(0) };
            kalText = new Label { AutoSize = true, MaximumSize = new Size(820, 0), Margin = new Padding(3, 2, 3, 3), UseMnemonic = false };
            kalKnopf = Knopf("", delegate
            {
                if (ein.KalSchritt == 0 || ein.KalSchritt == 4)
                {
                    bool grenze = ein.BiosModus == "Custom" || ein.BiosModus == "PrimAcUse" || ein.BiosModus == "Adaptive";
                    if (MessageBox.Show("Kalibrierung starten?\n\nDabei wird der Akku einmal ganz voll geladen, ganz leer gefahren und wieder voll geladen. " +
                        "Danach rechnet die Akku-Elektronik oft genauer.\n" +
                        (grenze ? "\nWICHTIG: Die BIOS-Ladegrenze ist aktiv – stelle sie oben vorübergehend auf „Standard“, sonst wird der Akku nicht voll.\n" : "") +
                        "\nGegen den Spannungseinbruch eines alten Akkus hilft die Kalibrierung nicht.", "Akku kalibrieren",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                    ein.KalSchritt = 1; ein.KalVoll = w.Vollkap; ein.Speichern();
                }
                else { ein.KalSchritt = 0; ein.Speichern(); }
                KalibrierungZeigen();
            });
            p.Controls.Add(kalText); p.Controls.Add(kalKnopf);
            KalibrierungZeigen();
            return p;
        }

        void KalibrierungZeigen()
        {
            if (kalText == null) return;
            int s = ein.KalSchritt;
            if (s == 0)
                kalText.Text = "Liegt die Prozentanzeige daneben (z. B. Sprung von 50 % auf 0 %), kann eine Kalibrierung helfen: einmal voll laden,\n" +
                               "komplett entladen, wieder voll laden. Das Tool begleitet dich und erkennt die Schritte automatisch.";
            else if (s == 4)
                kalText.Text = kalSchritte[4] + (ein.KalVoll > 0 && w.Vollkap > 0 ? "  Volle Kapazität vorher " + Wh(ein.KalVoll) + ", jetzt " + Wh(w.Vollkap) + "." : "") +
                               "\nFalls du die BIOS-Ladegrenze ausgeschaltet hattest: jetzt wieder einschalten.";
            else kalText.Text = kalSchritte[s];
            kalText.ForeColor = s >= 1 && s <= 3 ? Color.FromArgb(29, 78, 216) : s == 4 ? Color.FromArgb(21, 128, 61) : Color.DimGray;
            kalKnopf.Text = s >= 1 && s <= 3 ? "Kalibrierung abbrechen" : "Kalibrierung starten";
        }

        void KalibrierungPruefen(double proz)
        {
            int s = ein.KalSchritt;
            if (s < 1 || s > 3 || !w.Ok || double.IsNaN(proz)) return;
            int neu = s;
            if (s == 1 && w.Netz && proz >= 99) neu = 2;
            else if (s == 2 && proz <= 8) neu = 3;   // leer gefahren (auch nach Ruhezustand/Abschaltung)
            else if (s == 2 && w.Laedt && proz > 10 && proz < 95)
            {
                // zu frueh geladen -> Schritt 2 wiederholen (erst ab Laden ueber 99 % neu starten)
                if (!kalUnterbrochenGemeldet)
                {
                    kalUnterbrochenGemeldet = true;
                    tray.ShowBalloonTip(8000, "Kalibrierung unterbrochen", "Der Akku wurde vor dem Leerlaufen geladen. Erst wieder auf 100 % laden, dann Schritt 2 wiederholen.", ToolTipIcon.Warning);
                }
                neu = 1;
            }
            else if (s == 3 && w.Netz && proz >= 99) neu = 4;
            if (neu != s)
            {
                if (neu == 2) kalUnterbrochenGemeldet = false;
                ein.KalSchritt = neu; ein.Speichern();
                if (neu != 1) tray.ShowBalloonTip(10000, "Akku-Kalibrierung", kalSchritte[neu].Replace("\n", " "), ToolTipIcon.Info);
                KalibrierungZeigen();
            }
        }
        bool kalUnterbrochenGemeldet;

        // ------------------------------------------------------------ Bericht
        List<string[]> BtHistorie()
        {
            var l = new List<string[]>();
            try
            {
                string f = Path.Combine(ordner, "belastungstests.csv");
                if (File.Exists(f))
                    foreach (var z in File.ReadAllLines(f, Encoding.UTF8))
                        if (z.Length > 0 && char.IsDigit(z[0])) l.Add(z.Split(';'));
            }
            catch { }
            return l;
        }

        static string Zahl(string s, string fmt)
        {
            double v = D(s);
            return double.IsNaN(v) ? "–" : v.ToString(fmt, de);
        }

        void BerichtSpeichern()
        {
            using (var dlg = new SaveFileDialog
            {
                Filter = "HTML-Datei|*.html", FileName = "Akkubericht_" + DateTime.Now.ToString("yyyy-MM-dd") + ".html",
                InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
            })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    File.WriteAllText(dlg.FileName, BerichtHtml(), new UTF8Encoding(false));
                    Process.Start(dlg.FileName);
                }
                catch (Exception ex) { MessageBox.Show("Bericht konnte nicht gespeichert werden: " + ex.Message); }
            }
        }

        public string BerichtHtml()
        {
            ZustandZeigen(); VerlaufZeigen();
            Func<string, string> H = System.Net.WebUtility.HtmlEncode;
            var sb = new StringBuilder();
            string titel = "Akkubericht" + (sd != null && sd.Laptop != "" ? " – " + sd.Laptop : "");
            sb.Append("<!DOCTYPE html><html lang=\"de\"><head><meta charset=\"utf-8\"><title>" + H(titel) + "</title><style>" +
                "body{font:15px/1.5 'Segoe UI',sans-serif;max-width:960px;margin:24px auto;padding:0 16px;color:#1f2937}" +
                "h1{font-size:26px;margin-bottom:4px}h2{font-size:19px;margin-top:28px;border-bottom:2px solid #e5e7eb;padding-bottom:4px}" +
                "pre{background:#f9fafb;border:1px solid #e5e7eb;padding:12px;font:13px/1.45 Consolas,monospace;white-space:pre-wrap}" +
                "table{border-collapse:collapse;width:100%;font-size:14px}th,td{border:1px solid #e5e7eb;padding:5px 8px;text-align:left}" +
                "th{background:#f3f4f6}.bar{height:28px;background:#e5e7eb;border-radius:4px;overflow:hidden;margin:10px 0}" +
                ".bar div{height:100%;color:#fff;font-weight:bold;padding-left:10px;line-height:28px}img{max-width:100%;border:1px solid #e5e7eb}" +
                ".klein{color:#6b7280;font-size:13px}td{white-space:nowrap}td:last-child{white-space:normal}" +
                ".kacheln{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:16px 0}" +
                ".k{border:1px solid #e5e7eb;border-radius:10px;padding:12px 14px;border-left-width:5px}" +
                ".k .t{font-size:12px;color:#6b7280;text-transform:uppercase}.k .w{font-size:26px;font-weight:600}.k .u{font-size:13px;color:#6b7280}" +
                "@media print{body{margin:0}.k{break-inside:avoid}}</style></head><body>");
            sb.Append("<h1>" + H(titel) + "</h1><div class=\"klein\">Erstellt am " + DateTime.Now.ToString("dd.MM.yyyy HH:mm") + " mit dem Akku-Tool</div>");
            double gesund = (Design > 0 && w.Vollkap > 0) ? 100.0 * w.Vollkap / Design : double.NaN;
            if (!double.IsNaN(gesund))
            {
                var c = Balken.Farbe(gesund);
                sb.Append("<div class=\"bar\"><div style=\"width:" + Math.Max(8, gesund).ToString("0", CultureInfo.InvariantCulture) + "%;background:rgb(" + c.R + "," + c.G + "," + c.B + ")\">" +
                          P(gesund, "0.0") + " % Gesundheit</div></div>");
            }
            // Kacheln wie in der App
            Func<Color, string> css = delegate (Color f) { return "rgb(" + f.R + "," + f.G + "," + f.B + ")"; };
            Action<string, string, string, Color> kachel = delegate (string t, string wert, string u, Color f)
            {
                sb.Append("<div class=\"k\" style=\"border-left-color:" + (f == Color.Empty ? "#e5e7eb" : css(f)) + "\"><div class=\"t\">" + H(t) +
                          "</div><div class=\"w\"" + (f == Color.Empty ? "" : " style=\"color:" + css(f) + "\"") + ">" + H(wert) + "</div><div class=\"u\">" + H(u) + "</div></div>");
            };
            sb.Append("<div class=\"kacheln\">");
            kachel("Gesundheit", double.IsNaN(gesund) ? "–" : P(gesund, "0.0") + " %", double.IsNaN(gesund) ? "" : Bewertung(gesund), double.IsNaN(gesund) ? Color.Empty : Balken.Farbe(gesund));
            kachel("Kapazität", w.Vollkap > 0 ? P(w.Vollkap / 1000.0, "0.0") + " Wh" : "–", Design > 0 ? "von " + P(Design / 1000.0, "0.0") + " Wh ab Werk" : "", Color.Empty);
            double rB = Widerstand;
            kachel("Innenwiderstand", "ca. " + P(rB * 1000, "0") + " mΩ", rB >= 0.3 ? "hoch – stark gealtert" : rB >= 0.15 ? "erhöht – gealtert" : "gut", rB >= 0.3 ? Stil.Rot : rB >= 0.15 ? Stil.Orange : Stil.Gruen);
            double abB = AbschaltProzent;
            kachel("Abschaltgefahr", double.IsNaN(abB) ? "–" : "ab ~" + P(abB, "0") + " %", double.IsNaN(abB) ? "noch kein Belastungstest" : "Anzeige unter Volllast", double.IsNaN(abB) ? Color.Empty : abB >= 15 ? Stil.Rot : Stil.Orange);
            sb.Append("</div>");
            sb.Append("<h2>Zustand</h2><pre>" + H(txtZustand.Text.TrimEnd()) + "</pre>");

            sb.Append("<h2>Kapazitätsverlauf &amp; Prognose</h2><pre>" + H(txtVerlauf.Text.TrimEnd()) + "</pre>");
            try
            {
                using (var bmp = diaVerlauf.AlsBild(900, 380))
                using (var ms = new MemoryStream())
                {
                    bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                    sb.Append("<img alt=\"Kapazitätsverlauf\" src=\"data:image/png;base64," + Convert.ToBase64String(ms.ToArray()) + "\">");
                }
            }
            catch { }

            var spr = AlleSpruenge();
            sb.Append("<h2>Plötzliche Ladestand-Sprünge &amp; Notabschaltungen</h2>");
            if (spr.Count == 0) sb.Append("<p>Keine erkannt.</p>");
            else
            {
                sb.Append("<table><tr><th>Zeitpunkt</th><th>von</th><th>auf</th><th>V/Zelle vorher</th><th>Last vorher</th><th>Art</th><th>Quelle</th></tr>");
                foreach (var s in spr)
                    sb.Append("<tr><td>" + s.Zeit.ToString("dd.MM.yyyy HH:mm") + "</td><td>" + (double.IsNaN(s.Von) ? "" : P(s.Von, "0") + " %") + "</td><td>" +
                        (double.IsNaN(s.Bis) ? "" : P(s.Bis, "0") + " %") + "</td><td>" + (double.IsNaN(s.Spannung) || s.Spannung <= 0 ? "–" : P(s.Spannung / Zellen, "0.00") + " V") +
                        "</td><td>" + (double.IsNaN(s.Leistung) ? "–" : P(s.Leistung, "0.0") + " W") + "</td><td>" + H(s.Art) + "</td><td>" + H(s.Quelle) + "</td></tr>");
                sb.Append("</table>");
            }

            var bth = BtHistorie();
            sb.Append("<h2>Belastungstests</h2>");
            if (bth.Count == 0) sb.Append("<p>Noch kein Belastungstest durchgeführt.</p>");
            else
            {
                sb.Append("<table><tr><th>Datum</th><th>Start-Ladestand</th><th>Last</th><th>Innenwiderstand</th><th>Einbruch/Zelle</th><th>Tiefste V/Zelle</th><th>Ladestand laut Spannung</th><th>Abschalt-Prognose</th><th>Ende</th></tr>");
                foreach (var t in bth)
                {
                    if (t.Length < 9) continue;
                    sb.Append("<tr><td>" + H(t[0]) + "</td><td>" + Zahl(t[1], "0") + " %</td><td>" + Zahl(t[2], "0") + " W</td><td>" + Zahl(t[3], "0") + " mΩ</td><td>" +
                        Zahl(t[4], "0.000") + " V</td><td>" + Zahl(t[5], "0.000") + " V</td><td>" + Zahl(t[6], "0") + " %</td><td>" + Zahl(t[7], "0") + " %</td><td>" + H(t[8]) + "</td></tr>");
                }
                sb.Append("</table>");
                // Kurven des letzten Tests (laufender Test oder gespeichertes Protokoll)
                try
                {
                    if (bt == null) LetztenTestLaden();
                    if (btDiaU.X.Count > 1)
                    {
                        sb.Append("<div style=\"display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px\">");
                        foreach (var dia in new Diagramm[] { btDiaU, btDiaP })
                            using (var bmp = dia.AlsBild(470, 300))
                            using (var ms = new MemoryStream())
                            {
                                bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                                sb.Append("<img alt=\"" + H(dia.Titel) + "\" src=\"data:image/png;base64," + Convert.ToBase64String(ms.ToArray()) + "\">");
                            }
                        sb.Append("</div>");
                    }
                }
                catch { }
            }

            if (ladungen.Count > 0)
            {
                double beste = BesteLadeleistung();
                sb.Append("<h2>Ladevorgänge</h2><table><tr><th>Start</th><th>Netzteil / Kabel</th><th>von → auf</th><th>Energie</th><th>Ø Leistung</th><th>Max</th><th>Bewertung</th></tr>");
                for (int i = ladungen.Count - 1; i >= Math.Max(0, ladungen.Count - 30); i--)
                {
                    var r = ladungen[i]; if (r.Length < 8) continue;
                    sb.Append("<tr><td>" + H(r[0]) + "</td><td>" + H(r[2]) + "</td><td>" + Zahl(r[3], "0") + " → " + Zahl(r[4], "0") + " %</td><td>" + Zahl(r[5], "0.0") +
                        " Wh</td><td>" + Zahl(r[6], "0.0") + " W</td><td>" + Zahl(r[7], "0.0") + " W</td><td>" + H(LadeBewertung(D(r[7]), D(r[3]), beste, r.Length > 8 ? D(r[8]) : 0, r.Length > 9 ? D(r[9]) : 0)) + "</td></tr>");
                }
                sb.Append("</table>");
            }

            if (fruehereMessungen.Count > 0)
            {
                sb.Append("<h2>Eigene Kapazitätsmessungen (Energiezählung)</h2><table><tr><th>Start</th><th>Entladen</th><th>Echte Kapazität</th><th>Gesundheit</th><th>Abweichung Akku-Elektronik</th><th>Genauigkeit</th></tr>");
                foreach (var z in fruehereMessungen)
                {
                    var t = z.Split(';'); if (t.Length < 5) continue;
                    sb.Append("<tr><td>" + H(t[0]) + "</td><td>" + Zahl(t[1], "0.00") + " Wh</td><td>" + Zahl(t[2], "0.00") + " Wh</td><td>" + Zahl(t[3], "0.0") + " %</td><td>" + Zahl(t[4], "+0.0;-0.0") + " %</td><td>" + (Grob(t[1]) != "" ? "grob (kurze Entladung)" : "gut") + "</td></tr>");
                }
                sb.Append("</table>");
            }
            sb.Append("<p class=\"klein\">Datenquellen: Windows (WMI, powercfg-Akkubericht, Ereignisanzeige). Innenwiderstand, Ladestand laut Spannung und Prognosen sind Schätzwerte.</p></body></html>");
            return sb.ToString();
        }

        // ------------------------------------------------------------ Belastungstest
        class BtProbe { public double T, U, P, Proz, Nv; public int Phase; }
        class BtLauf
        {
            public DateTime Start; public int Phase = 1; public double PhaseStart; public double LastStart = double.NaN;
            public List<BtProbe> Proben = new List<BtProbe>();
            public StreamWriter Log; public string Grund = ""; public double EnergieWh;
            public bool Cpu, Intel, Nvidia, Kurz; public int Ziel;
        }
        BtLauf bt;
        Lasterzeuger last;
        System.Windows.Forms.Timer btTimer;
        CheckBox btCpu, btIntel, btNvidia; RadioButton btKurz, btBis; NumericUpDown btZiel; Button btStart;
        Label btText; Diagramm btDiaU, btDiaP;
        const double BtRuhe = 30, BtErholung = 30, BtKurzLast = 180, BtAbbruchV = 3.30, BtAbschaltV = 3.00;

        TabPage BelastungstestSeite(Font mono)
        {
            var t = new TabPage("Belastungstest");
            var oben = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 74, Padding = new Padding(8, 6, 8, 0) };
            btCpu = new CheckBox { Text = "CPU (alle " + Environment.ProcessorCount + " Threads)", Checked = true, AutoSize = true, Margin = new Padding(3, 6, 10, 3) };
            btIntel = new CheckBox { Text = "Intel-Grafik", Checked = true, AutoSize = true, Margin = new Padding(3, 6, 10, 3) };
            btNvidia = new CheckBox { Text = "NVIDIA-Grafikkarte", Checked = true, AutoSize = true, Margin = new Padding(3, 6, 24, 3) };
            btKurz = new RadioButton { Text = "Kurztest (3 Min. Volllast)", Checked = true, AutoSize = true, Margin = new Padding(3, 6, 6, 3) };
            btBis = new RadioButton { Text = "Ausdauertest bis", AutoSize = true, Margin = new Padding(3, 6, 0, 3) };
            btZiel = new NumericUpDown { Minimum = 10, Maximum = 90, Value = 30, Width = 50, Increment = 5 };
            btStart = new Button { Tag = "primaer", Text = "▶ Test starten", AutoSize = true, Font = new Font("Segoe UI", 10f, FontStyle.Bold), Margin = new Padding(12, 2, 3, 3) };
            btStart.Click += delegate { if (bt == null) BtStarten(); else BtBeenden("Vom Benutzer abgebrochen"); };
            oben.Controls.Add(btCpu); oben.Controls.Add(btIntel); oben.Controls.Add(btNvidia); oben.SetFlowBreak(btNvidia, true);
            oben.Controls.Add(btKurz); oben.Controls.Add(btBis); oben.Controls.Add(btZiel);
            oben.Controls.Add(new Label { Text = "%", AutoSize = true, Margin = new Padding(2, 7, 3, 3) });
            oben.Controls.Add(btStart);
            if (!Akku.NvidiaVorhanden()) { btNvidia.Checked = false; btNvidia.Enabled = false; btNvidia.Text = "NVIDIA (nicht gefunden)"; }
            if (Lasterzeuger.Edge() == null) { btIntel.Enabled = btNvidia.Enabled = false; btIntel.Checked = btNvidia.Checked = false; }

            btText = new RuhigesLabel { UseMnemonic = false, Dock = DockStyle.Top, Height = 250, Font = mono, Padding = new Padding(12, 6, 12, 0) };
            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            btDiaU = new Diagramm { Dock = DockStyle.Fill, Titel = "Spannung pro Zelle (x = Sekunden)", Einheit = "V", Referenz = BtAbbruchV, ReferenzText = "Abbruchgrenze 3,30 V" };
            btDiaP = new Diagramm { Dock = DockStyle.Fill, Titel = "Leistung aus dem Akku (x = Sekunden)", Einheit = "W", Linie = Color.FromArgb(220, 38, 38) };
            grid.Controls.Add(btDiaU, 0, 0); grid.Controls.Add(btDiaP, 1, 0);
            kBtA = new Kachel(); kBtB = new Kachel(); kBtC = new Kachel(); kBtD = new Kachel();
            t.Controls.Add(grid); t.Controls.Add(btText); t.Controls.Add(KachelReihe(kBtA, kBtB, kBtC, kBtD)); t.Controls.Add(oben);

            btText.Text = BtEinleitung();
            LetztenTestLaden();

            last = new Lasterzeuger(ordner);
            btTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            btTimer.Tick += delegate { BtSchritt(); };
            return t;
        }

        string BtEinleitung()
        {
            return "Der Test belastet den Laptop im Akkubetrieb mit voller Last und misst jede Sekunde\n" +
                   "Spannung, Strom und Ladestand. Ablauf: 30 s Ruhe → Volllast → 30 s Erholung.\n\n" +
                   "Ergebnis: Innenwiderstand, Spannungseinbruch, tiefste Zellspannung, ob die Prozentanzeige\n" +
                   "stimmt – und ab welchem Ladestand der Akku unter Volllast abschalten würde.\n\n" +
                   "Sicherheit: Abbruch bei unter 3,30 V pro Zelle, bei einem Ladestand-Sprung, beim Anstecken\n" +
                   "des Netzteils und über den Knopf. GPU-Last läuft unsichtbar in kleinen Edge-Fenstern.\n\n" +
                   "⚠ Bei deinem Akku kann der Laptop trotzdem ausgehen – vorher alles speichern!\n" +
                   "   Netzteil abziehen, dann „Test starten“." + BtHistorieText();
        }

        string BtHistorieText()
        {
            var l = BtHistorie();
            if (l.Count == 0) return "";
            var sb = new StringBuilder("\n\nFRÜHERE TESTS");
            for (int i = l.Count - 1; i >= Math.Max(0, l.Count - 5); i--)
            {
                var t = l[i]; if (t.Length < 9) continue;
                sb.Append("\n  " + t[0] + ":  " + Zahl(t[2], "0") + " W,  " + Zahl(t[3], "0") + " mΩ,  tiefste " + Zahl(t[5], "0.00") +
                          " V/Zelle,  Abschaltung bei ca. " + Zahl(t[7], "0") + " %");
            }
            return sb.ToString();
        }

        void BtStarten()
        {
            var w0 = Akku.Lesen();
            if (!w0.Ok) { MessageBox.Show("Kein Akku gefunden."); return; }
            if (w0.Netz || w0.Laedt || !w0.Entlaedt) { MessageBox.Show("Bitte zuerst das Netzteil abziehen – der Test misst den Akku im Akkubetrieb.", "Belastungstest"); return; }
            double proz = w0.Vollkap > 0 ? 100.0 * w0.Restkap / w0.Vollkap : 0;
            if (btBis.Checked && proz <= (double)btZiel.Value + 3) { MessageBox.Show("Der Akku steht schon bei " + P(proz, "0") + " % – Zielwert ist zu hoch."); return; }
            if (proz < 15) { MessageBox.Show("Der Akku ist zu leer für einen Belastungstest (unter 15 %)."); return; }
            if (!btCpu.Checked && !btIntel.Checked && !btNvidia.Checked) { MessageBox.Show("Bitte mindestens eine Lastquelle wählen."); return; }
            if (MessageBox.Show("Belastungstest jetzt starten?\n\nDer Laptop wird heiß und laut. Bei deinem Akku kann er dabei ausgehen –\nbitte vorher alle offenen Dateien speichern.\n\nAbbruch jederzeit über „Test stoppen“.",
                "Belastungstest", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

            bt = new BtLauf { Start = DateTime.Now, Cpu = btCpu.Checked, Intel = btIntel.Checked, Nvidia = btNvidia.Checked, Kurz = btKurz.Checked, Ziel = (int)btZiel.Value };
            try
            {
                string f = Path.Combine(ordner, "belastungstest_" + bt.Start.ToString("yyyyMMdd_HHmmss") + ".csv");
                bt.Log = new StreamWriter(f, false, Encoding.UTF8) { AutoFlush = true };
                bt.Log.WriteLine("Sekunde;Phase;Spannung_V;V_pro_Zelle;Leistung_W;Strom_A;Ladestand_%;NVIDIA_%;NVIDIA_W");
            }
            catch { }
            last.Fehler = "";
            if (bt.Nvidia) last.NvidiaMessen();
            btCpu.Enabled = btIntel.Enabled = btNvidia.Enabled = btKurz.Enabled = btBis.Enabled = btZiel.Enabled = false;
            btStart.Text = "■ Test stoppen";
            btTimer.Start();
            BtSchritt();
        }

        void BtLastAn()
        {
            string html = Path.Combine(Path.GetDirectoryName(Ps1Pfad == "" ? Application.ExecutablePath : Ps1Pfad), "gpulast.html");
            if (bt.Cpu) last.CpuStarten();
            if ((bt.Intel || bt.Nvidia) && !File.Exists(html)) last.Fehler = "gpulast.html fehlt – nur CPU-Last.";
            else
            {
                if (bt.Nvidia) last.GpuStarten(html, true, 0);
                if (bt.Intel) last.GpuStarten(html, false, 440);
            }
            BeginInvoke((MethodInvoker)delegate { Activate(); });
        }

        void BtSchritt()
        {
            if (bt == null) return;
            var a = Akku.Lesen();
            double t = (DateTime.Now - bt.Start).TotalSeconds;
            if (!a.Ok) { BtBeenden("Akku nicht mehr lesbar"); return; }
            double U = a.Spannung / 1000.0, Pw = Math.Max(0, a.Leistung / 1000.0), z = Zellen;
            double proz = a.Vollkap > 0 ? 100.0 * a.Restkap / a.Vollkap : double.NaN;
            var pr = new BtProbe { T = t, U = U, P = Pw, Proz = proz, Phase = bt.Phase, Nv = last.NvAuslastung };
            BtProbe vor = bt.Proben.Count > 0 ? bt.Proben[bt.Proben.Count - 1] : null;
            bt.Proben.Add(pr);
            if (vor != null && bt.Phase == 2) bt.EnergieWh += Pw * (t - vor.T) / 3600.0;
            try
            {
                if (bt.Log != null)
                    bt.Log.WriteLine(string.Join(";", new string[] { t.ToString("0", CultureInfo.InvariantCulture), bt.Phase.ToString(),
                        I(U), I(U / z), I(Pw), I(U > 0 ? Pw / U : double.NaN), I(proz), I(last.NvAuslastung), I(last.NvLeistung) }));
            }
            catch { }

            // Abbruchbedingungen
            if (a.Netz || a.Laedt) { BtBeenden("Netzteil angesteckt"); return; }
            if (bt.Phase == 2 && U > 0 && U / z < BtAbbruchV) { BtBeenden("Sicherheitsabbruch: " + P(U / z, "0.00") + " V pro Zelle"); return; }
            if (vor != null && !double.IsNaN(proz) && vor.Proz - proz >= 5) { BtBeenden("Ladestand-Sprung von " + P(vor.Proz, "0") + " % auf " + P(proz, "0") + " %"); return; }

            // Phasen
            double inPhase = t - bt.PhaseStart;
            if (bt.Phase == 1 && inPhase >= BtRuhe) { bt.Phase = 2; bt.PhaseStart = t; bt.LastStart = t; BtLastAn(); }
            else if (bt.Phase == 2 && ((bt.Kurz && inPhase >= BtKurzLast) || (!bt.Kurz && proz <= bt.Ziel)))
            { last.AllesStoppen(); bt.Phase = 3; bt.PhaseStart = t; }
            else if (bt.Phase == 3 && inPhase >= BtErholung) { BtBeenden(""); return; }

            BtAnzeigen(false);
        }

        void BtBeenden(string grund)
        {
            if (bt == null) return;
            btTimer.Stop();
            last.AllesStoppen();
            bt.Grund = grund;
            try { if (bt.Log != null) bt.Log.Close(); } catch { }
            BtAnzeigen(true);
            bt = null;
            btCpu.Enabled = btKurz.Enabled = btBis.Enabled = btZiel.Enabled = true;
            btIntel.Enabled = Lasterzeuger.Edge() != null;
            btNvidia.Enabled = Akku.NvidiaVorhanden() && Lasterzeuger.Edge() != null;
            btStart.Text = "▶ Test starten";
        }

        // typische Ruhespannung einer Lithium-Zelle je Ladezustand
        static readonly double[,] ocv = { { 0, 3.30 }, { 5, 3.45 }, { 10, 3.55 }, { 20, 3.65 }, { 30, 3.70 }, { 40, 3.74 }, { 50, 3.78 },
                                          { 60, 3.83 }, { 70, 3.89 }, { 80, 3.97 }, { 90, 4.07 }, { 100, 4.18 } };
        static double OcvZuSoc(double v)
        {
            if (v <= ocv[0, 1]) return 0;
            for (int i = 1; i < ocv.GetLength(0); i++)
                if (v <= ocv[i, 1]) return ocv[i - 1, 0] + (v - ocv[i - 1, 1]) / (ocv[i, 1] - ocv[i - 1, 1]) * (ocv[i, 0] - ocv[i - 1, 0]);
            return 100;
        }

        void BtAnzeigen(bool ende)
        {
            var l = bt.Proben; int z = Zellen;
            if (l.Count == 0) { btText.Text = "Test beendet: " + bt.Grund; return; }
            var sb = new StringBuilder();
            string[] phasen = { "", "Ruhephase (Ausgangswerte)", "VOLLLAST", "Erholung" };
            var ak = l[l.Count - 1];
            double tPh = ak.T - bt.PhaseStart;
            if (!ende)
            {
                string rest = bt.Phase == 1 ? P(BtRuhe - tPh, "0") + " s" : bt.Phase == 3 ? P(BtErholung - tPh, "0") + " s" :
                              bt.Kurz ? P(BtKurzLast - tPh, "0") + " s" : "bis " + bt.Ziel + " %";
                sb.AppendLine("Phase: " + phasen[bt.Phase] + "   (noch " + rest + ")      Testdauer " + P(ak.T, "0") + " s");
                // Kacheln zeigen live den laufenden Test
                double zv = ak.U / z;
                Color zf = zv < 3.35 ? Stil.Rot : zv < 3.5 ? Stil.Orange : Stil.Gruen;
                Color pf = bt.Phase == 2 ? Stil.Rot : Stil.Akzent;
                kBtA.Setzen("Phase", bt.Phase == 2 ? "Volllast" : bt.Phase == 1 ? "Ruhe" : "Erholung", "noch " + rest, pf, pf);
                kBtB.Setzen("Je Zelle", P(zv, "0.000") + " V", "Abbruch unter " + P(BtAbbruchV, "0.00") + " V", zf, zf);
                kBtC.Setzen("Leistung", P(ak.P, "0.0") + " W", ak.U > 0 ? P(ak.P / ak.U, "0.00") + " A aus dem Akku" : "", Stil.Text, Color.Empty);
                kBtD.Setzen("Ladestand", P(ak.Proz, "0.0") + " %", "Testdauer " + P(ak.T, "0") + " s", Stil.Text, Color.Empty);
                sb.AppendLine();
                sb.AppendLine("Spannung:   " + P(ak.U, "0.000") + " V  =  " + P(ak.U / z, "0.000") + " V pro Zelle");
                sb.AppendLine("Leistung:   " + P(ak.P, "0.0") + " W        Strom: " + (ak.U > 0 ? P(ak.P / ak.U, "0.00") : "–") + " A");
                sb.AppendLine("Ladestand:  " + P(ak.Proz, "0.0") + " %");
                if (bt.Nvidia) sb.AppendLine("NVIDIA:     " + (double.IsNaN(last.NvAuslastung) ? "–" : P(last.NvAuslastung, "0") + " % Auslastung, " + P(last.NvLeistung, "0.0") + " W"));
                if (last.Fehler != "") sb.AppendLine("Hinweis:    " + last.Fehler);
                sb.AppendLine();
                sb.AppendLine("Hinweis: Die Akku-Elektronik meldet Werte mit einigen Sekunden Verzögerung.");
            }
            else sb.Append(BtErgebnis(z));
            btText.Text = sb.ToString();

            var xs = new List<double>(); var yu = new List<double>(); var yp = new List<double>();
            foreach (var p in l) { xs.Add(p.T); yu.Add(p.U / z); yp.Add(p.P); }
            btDiaU.Titel = BtTitelU; btDiaP.Titel = BtTitelP;
            btDiaU.X = xs; btDiaU.Y = yu; btDiaU.Invalidate();
            btDiaP.X = new List<double>(xs); btDiaP.Y = yp; btDiaP.Invalidate();
        }

        const string BtTitelU = "Spannung pro Zelle (x = Sekunden)", BtTitelP = "Leistung aus dem Akku (x = Sekunden)";

        // Ohne laufenden Test: Kurven des letzten gespeicherten Tests zeigen
        void LetztenTestLaden()
        {
            try
            {
                var dateien = Directory.GetFiles(ordner, "belastungstest_*.csv");
                if (dateien.Length == 0) return;
                Array.Sort(dateien);
                string datei = dateien[dateien.Length - 1];
                var xs = new List<double>(); var yu = new List<double>(); var yp = new List<double>();
                foreach (var z in File.ReadAllLines(datei))
                {
                    var t = z.Split(';'); double s, u, p;
                    if (t.Length < 5 || !double.TryParse(t[0], NumberStyles.Float, CultureInfo.InvariantCulture, out s)) continue;
                    if (!double.TryParse(t[3], NumberStyles.Float, CultureInfo.InvariantCulture, out u) || u <= 0) continue;
                    double.TryParse(t[4], NumberStyles.Float, CultureInfo.InvariantCulture, out p);
                    xs.Add(s); yu.Add(u); yp.Add(p);
                }
                if (xs.Count < 2) return;
                string name = Path.GetFileNameWithoutExtension(datei).Replace("belastungstest_", "");
                DateTime d;
                string wann = DateTime.TryParseExact(name, "yyyyMMdd_HHmmss", CultureInfo.InvariantCulture, DateTimeStyles.None, out d) ? d.ToString("dd.MM. HH:mm") : name;
                btDiaU.Titel = "Spannung pro Zelle – letzter Test " + wann; btDiaP.Titel = "Leistung aus dem Akku – letzter Test " + wann;
                btDiaU.X = xs; btDiaU.Y = yu; btDiaU.Invalidate();
                btDiaP.X = new List<double>(xs); btDiaP.Y = yp; btDiaP.Invalidate();
            }
            catch { }
        }

        string BtErgebnis(int z)
        {
            var l = bt.Proben; var sb = new StringBuilder();
            sb.AppendLine("ERGEBNIS BELASTUNGSTEST " + bt.Start.ToString("dd.MM.yyyy HH:mm") + (bt.Grund != "" ? "   –   Ende: " + bt.Grund : "   –   vollständig"));
            // Ruhe: letzte 15 s der Phase 1
            double ui = 0, pi = 0; int ni = 0;
            foreach (var p in l) if (p.Phase == 1 && p.T >= BtRuhe - 15) { ui += p.U; pi += p.P; ni++; }
            if (ni == 0) { sb.AppendLine("Zu kurz für eine Auswertung."); return sb.ToString(); }
            ui /= ni; pi /= ni;
            double ii = pi / ui, prozRuhe = l[0].Proz;
            foreach (var p in l) if (p.Phase == 1) prozRuhe = p.Proz;
            // Last: 10..40 s nach Laststart (Akku-Elektronik reagiert verzoegert)
            double ul = 0, pl = 0; int nl = 0, n2 = 0; double minU = double.MaxValue, sp = 0, pmax = 0;
            foreach (var p in l)
            {
                if (p.Phase != 2) continue;
                n2++; sp += p.P; minU = Math.Min(minU, p.U); pmax = Math.Max(pmax, p.P);
                double d = p.T - bt.LastStart;
                if (d >= 10 && d <= 40) { ul += p.U; pl += p.P; nl++; }
            }
            if (nl == 0) { sb.AppendLine("Volllast-Phase zu kurz für eine Auswertung (mind. 40 s)."); return sb.ToString(); }
            ul /= nl; pl /= nl;
            double il = pl / ul, r = (il - ii) > 0.3 ? (ui - ul) / (il - ii) : double.NaN;
            double dauer = 0; foreach (var p in l) if (p.Phase == 2) dauer = p.T - bt.LastStart;
            sb.AppendLine();
            sb.AppendLine("Ruhe:     " + P(ui / z, "0.000") + " V/Zelle bei " + P(pi, "0.0") + " W   (" + P(prozRuhe, "0") + " % Anzeige)");
            sb.AppendLine("Volllast: " + P(ul / z, "0.000") + " V/Zelle bei " + P(pl, "0.0") + " W  (Spitze " + P(pmax, "0.0") + " W, Ø " + P(sp / n2, "0.0") + " W, " + P(dauer, "0") + " s)");
            sb.AppendLine("Spannungseinbruch: " + P((ui - ul) / z, "0.000") + " V pro Zelle      tiefster Wert: " + P(minU / z, "0.000") + " V/Zelle");
            string bewR = double.IsNaN(r) ? "nicht messbar (Laststufe zu klein)" : P(r * 1000, "0") + " mΩ – " + (r < 0.15 ? "gut" : r < 0.30 ? "erhöht, gealtert" : "hoch, Akku stark gealtert");
            sb.AppendLine("Innenwiderstand:   " + bewR);

            // Stimmt die Anzeige? Ruhespannung (+ Spannungsabfall bei Ruhestrom) -> Ladezustand laut Spannung
            double ocvZelle = (ui + (double.IsNaN(r) ? 0 : ii * r)) / z;
            double socU = OcvZuSoc(ocvZelle), versatz = prozRuhe - socU;
            sb.AppendLine("Ladestand laut Spannung: ca. " + P(socU, "0") + " %  (Anzeige " + P(prozRuhe, "0") + " %)" +
                (versatz > 15 ? "  → Anzeige ca. " + P(versatz, "0") + " Punkte zu hoch!" : versatz < -15 ? "  → Anzeige zu niedrig" : "  → passt ungefähr"));

            // Wo wuerde der Akku unter dieser Last abschalten?
            double abschalt = double.NaN;
            if (!double.IsNaN(r))
            {
                double ziel = BtAbschaltV + il * r / z;        // noetige Ruhespannung, damit unter Last noch 3,0 V bleiben
                abschalt = OcvZuSoc(ziel) + versatz;
            }
            if (!double.IsNaN(abschalt))
                sb.AppendLine("PROGNOSE: Unter dieser Last (" + P(pl, "0") + " W) schaltet der Akku voraussichtlich bei ca. " + P(Math.Max(0, abschalt), "0") + " % Anzeige ab.");
            sb.AppendLine();
            string fazit;
            if (bt.Grund.StartsWith("Sicherheitsabbruch") || bt.Grund.StartsWith("Ladestand-Sprung") || abschalt >= 25)
                fazit = "FAZIT: Der Akku hält Volllast nicht mehr durch – das erklärt die Sprünge auf 0 %. Ersatzakku empfohlen;\n       bis dahin Rechenlast nur am Netzteil.";
            else if (!double.IsNaN(r) && r >= 0.15 || abschalt >= 10)
                fazit = "FAZIT: Akku gealtert, unter Volllast nur noch eingeschränkt belastbar. Unter ca. " + P(Math.Max(abschalt, 10), "0") + " % keine Volllast.";
            else fazit = "FAZIT: Akku hält Volllast gut stand.";
            sb.AppendLine(fazit);
            sb.AppendLine("Messprotokoll: belastungstest_" + bt.Start.ToString("yyyyMMdd_HHmmss") + ".csv im Datenordner");

            try
            {
                string f = Path.Combine(ordner, "belastungstests.csv");
                bool neu = !File.Exists(f);
                using (var sw = new StreamWriter(f, true, Encoding.UTF8))
                {
                    if (neu) sw.WriteLine("Datum;Ladestand_%;Last_W;R_mOhm;Einbruch_V_Zelle;Min_V_Zelle;Ladestand_laut_Spannung_%;Abschalt_Prognose_%;Ende");
                    sw.WriteLine(string.Join(";", new string[] { bt.Start.ToString("yyyy-MM-dd HH:mm"), I(prozRuhe), I(pl), I(r * 1000), I((ui - ul) / z),
                        I(minU / z), I(socU), I(abschalt), bt.Grund == "" ? "vollständig" : bt.Grund.Replace(";", ",") }));
                }
            }
            catch { }
            return sb.ToString();
        }

        // ------------------------------------------------------------ Spruenge & Abschaltungen
        int Zellen
        {
            get
            {
                if (sd != null && sd.Zellen > 0) return sd.Zellen;
                if (w.Spannung > 0) return Math.Max(1, (int)Math.Round(w.Spannung / 3700.0));
                return 3;
            }
        }

        void SpruengeLaden()
        {
            try
            {
                if (!File.Exists(sprungDatei)) return;
                foreach (var z in File.ReadAllLines(sprungDatei, Encoding.UTF8))
                {
                    var t = z.Split(';'); DateTime d;
                    if (t.Length < 7 || !DateTime.TryParseExact(t[0], "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)) continue;
                    eigeneSpruenge.Add(new Sprung { Zeit = d, Von = D(t[1]), Bis = D(t[2]), Spannung = D(t[3]), Leistung = D(t[4]), Art = t[5], Quelle = t[6] });
                }
            }
            catch { }
        }

        static double D(string s) { double v; return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : double.NaN; }
        static string I(double v) { return double.IsNaN(v) ? "" : v.ToString("0.###", CultureInfo.InvariantCulture); }

        void SprungMelden(Sprung s)
        {
            eigeneSpruenge.Add(s);
            if (ein.KalSchritt == 2 && (s.Art.StartsWith("Notabschaltung") || s.Bis <= 10))
            {
                // Akku ist bei der Kalibrierung leer geworden (auch wenn durch Abschaltung) -> weiter mit Schritt 3
                ein.KalSchritt = 3; ein.Speichern(); KalibrierungZeigen();
            }
            try
            {
                bool neu = !File.Exists(sprungDatei);
                using (var sw = new StreamWriter(sprungDatei, true, Encoding.UTF8))
                {
                    if (neu) sw.WriteLine("Zeit;Von_%;Auf_%;Spannung_V;Leistung_W;Art;Quelle");
                    sw.WriteLine(string.Join(";", new string[] { s.Zeit.ToString("yyyy-MM-dd HH:mm:ss"), I(s.Von), I(s.Bis), I(s.Spannung), I(s.Leistung), s.Art.Replace(";", ","), s.Quelle }));
                }
            }
            catch { }
            tray.ShowBalloonTip(10000, s.Art + " erkannt",
                "Akku fiel von " + P(s.Von, "0") + " % auf " + P(s.Bis, "0") + " %. Details: Seite „Sprünge“.", ToolTipIcon.Warning);
            angezeigteSpruenge = -1;
        }

        // Beim Start: Ging der Laptop beim letzten Mal im Akkubetrieb mit Restladung einfach aus?
        void NotabschaltungPruefen(string stand)
        {
            try
            {
                var t = stand.Split(';'); DateTime zeit;
                if (t.Length < 6 || !DateTime.TryParseExact(t[0], "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out zeit)) return;
                if (t[5] != "Entladen") return;
                double rest = D(t[1]), voll = D(t[2]);
                if (!(voll > 0) || 100 * rest / voll < 5) return;
                if ((DateTime.Now - zeit).TotalDays > 14) return;
                foreach (var s in eigeneSpruenge) if (Math.Abs((s.Zeit - zeit).TotalSeconds) < 5) return;   // schon erfasst
                var ab = Akku.Abschaltungen(zeit.AddSeconds(-5));
                if (ab.Count == 0) return;
                var sp = new Sprung
                {
                    Zeit = zeit, Von = 100 * rest / voll, Bis = 0,
                    Spannung = D(t[3]) / 1000.0, Leistung = D(t[4]) / 1000.0,
                    Art = "Notabschaltung – Laptop ging im Akkubetrieb aus", Quelle = "Akku-Tool + Ereignisanzeige"
                };
                BeginInvoke((MethodInvoker)delegate { SprungMelden(sp); });
            }
            catch { }
        }

        void StandSchreiben()
        {
            if (!w.Ok) return;
            try
            {
                File.WriteAllText(standDatei, string.Join(";", new string[] {
                    w.Zeit.ToString("yyyy-MM-dd HH:mm:ss"), w.Restkap.ToString(), w.Vollkap.ToString(),
                    w.Spannung.ToString(), w.Leistung.ToString(), w.Laedt ? "Laden" : w.Entlaedt ? "Entladen" : "Ruhe" }));
            }
            catch { }
        }

        // Im laufenden Betrieb (auch nach Ruhezustand/Energiesparen): faellt mehr Ladung weg, als verbraucht sein kann?
        void LiveSprungPruefen()
        {
            Werte a = vorher;
            if (w.Ok) vorher = w;
            if (a == null || !a.Ok || !w.Ok || a.Restkap < 0 || w.Restkap < 0 || w.Vollkap <= 0 || a.Vollkap <= 0) return;
            if (a.Laedt || w.Laedt) return;
            double dt = (w.Zeit - a.Zeit).TotalHours;
            if (dt <= 0) return;
            double weg = (a.Restkap - w.Restkap) / 1000.0;                  // Wh
            double erwartet = Math.Max(a.Leistung / 1000.0, 3.0) * dt;      // grosszuegig
            double voll = w.Vollkap / 1000.0;
            if (weg >= 0.05 * voll && weg > 3 * erwartet + 0.02 * voll)
            {
                double pa = 100.0 * a.Restkap / a.Vollkap, pw = 100.0 * w.Restkap / w.Vollkap;
                bool pause = dt * 3600 > 30;
                SprungMelden(new Sprung
                {
                    Zeit = a.Zeit, Von = pa, Bis = pw,
                    Spannung = a.Spannung > 0 ? a.Spannung / 1000.0 : double.NaN, Leistung = a.Leistung / 1000.0,
                    Art = pause ? "Sprung während Ruhezustand/Energiesparen (" + P((w.Zeit - a.Zeit).TotalMinutes, "0") + " min)" : "Sprung im Betrieb",
                    Quelle = "Akku-Tool (live)"
                });
            }
        }

        // Warnt, wenn die Spannung unter Last so tief faellt, dass die Schutzschaltung bald abschalten koennte
        void SpannungsWarnung(double proz)
        {
            if (!w.Ok || !w.Entlaedt || w.Spannung <= 0) return;
            double zv = w.Spannung / 1000.0 / Zellen;
            if (double.IsNaN(minZellV) || zv < minZellV) minZellV = zv;
            if (bt == null && zv < 3.45 && !double.IsNaN(proz) && proz > 15 && (DateTime.Now - letzteSpannungsWarnung).TotalMinutes > 10)
            {
                letzteSpannungsWarnung = DateTime.Now;
                tray.ShowBalloonTip(10000, "Absturzgefahr – jetzt speichern!",
                    "Nur " + P(zv, "0.00") + " V pro Zelle bei " + P(proz, "0") + " % Anzeige. Der Akku hält die Spannung nicht – Netzteil anstecken oder Last senken.",
                    ToolTipIcon.Warning);
            }
        }

        List<Sprung> AlleSpruenge()
        {
            var l = new List<Sprung>(eigeneSpruenge);
            if (sd != null)
                foreach (var h in sd.HistSpruenge)
                {
                    bool doppelt = false;
                    foreach (var e in eigeneSpruenge) if (Math.Abs((e.Zeit - h.Zeit).TotalMinutes) < 30) doppelt = true;
                    if (!doppelt) l.Add(h);
                }
            l.Sort(delegate (Sprung x, Sprung y) { return y.Zeit.CompareTo(x.Zeit); });
            return l;
        }

        void SpruengeZeigen()
        {
            var l = AlleSpruenge();
            var sb = new StringBuilder();
            int z = Zellen;
            sb.AppendLine("Überwachung aktiv: Sprünge im Betrieb, nach Ruhezustand und Notabschaltungen werden erkannt.");
            sb.AppendLine("Bei unter 3,45 V/Zelle trotz Restladung warnt das Tool: „Absturzgefahr – jetzt speichern!“");
            sb.AppendLine();
            if (l.Count == 0)
                sb.AppendLine("Bisher keine Sprünge oder Notabschaltungen erkannt.");
            else
            {
                double sv = 0; int nv = 0; foreach (var s in l) if (!double.IsNaN(s.Von)) { sv += s.Von; nv++; }
                sb.AppendLine("ERKANNT: " + l.Count + (l.Count == 1 ? " Sprung" : " Sprünge") + (nv > 0 ? " – im Schnitt bei ca. " + P(sv / nv, "0") + " % Anzeige" : ""));
                sb.AppendLine();
                sb.AppendLine("WAS DAHINTER STECKT");
                sb.AppendLine("Ein gealterter Akku hat einen hohen Innenwiderstand: Unter Last bricht die Spannung ein.");
                sb.AppendLine("Fällt eine Zelle auf ca. 3,0 V, schaltet die Schutzelektronik ab – obwohl die Anzeige");
                sb.AppendLine("noch 50 % zeigt. Erst dann korrigiert die Akku-Elektronik auf 0 %.");
                sb.AppendLine();
                sb.AppendLine("WAS HILFT");
                sb.AppendLine("1. Dauerhaft nur ein neuer Akku (Seite „Übersicht“ → Preise vergleichen).");
                sb.AppendLine("2. Bis dahin: Im Akkubetrieb „Beste Energieeffizienz“, Spiele/Rechenlast nur am Netz.");
                sb.AppendLine("3. Akku kalibrieren: voll laden (Ladegrenze kurz aus), leer laufen lassen, wieder voll laden.");
                sb.AppendLine("   Hilft, wenn nur die Anzeige falsch rechnet – nicht gegen den Spannungseinbruch.");
            }
            txtSpruenge.Text = sb.ToString();
            {
                double sv2 = 0; int nv2 = 0; foreach (var s in l) if (!double.IsNaN(s.Von)) { sv2 += s.Von; nv2++; }
                kSprA.Setzen("Erkannte Sprünge", l.Count.ToString(), l.Count == 0 ? "alles ruhig" : "insgesamt", l.Count > 0 ? Stil.Rot : Stil.Gruen, l.Count > 0 ? Stil.Rot : Stil.Gruen);
                kSprB.Setzen("Typisch bei", nv2 > 0 ? "~" + P(sv2 / nv2, "0") + " %" : "–", "Anzeige vor dem Sprung", Stil.Text, Color.Empty);
                Sprung letzter = null; foreach (var s in l) if (letzter == null || s.Zeit > letzter.Zeit) letzter = s;
                kSprC.Setzen("Letzter Sprung", letzter == null ? "–" : letzter.Zeit.ToString("dd.MM."), letzter == null ? "" : letzter.Zeit.ToString("HH:mm") + " Uhr" + (double.IsNaN(letzter.Von) ? "" : ", " + P(letzter.Von, "0") + " → " + P(letzter.Bis, "0") + " %"), Stil.Text, Color.Empty);
                double zjetzt = w.Ok && w.Spannung > 0 ? w.Spannung / 1000.0 / z : double.NaN;
                Color zf2 = double.IsNaN(zjetzt) ? Stil.Text : zjetzt < 3.45 ? Stil.Rot : zjetzt < 3.6 ? Stil.Orange : Stil.Gruen;
                kSprD.Setzen("Zellspannung", double.IsNaN(zjetzt) ? "–" : P(zjetzt, "0.00") + " V", double.IsNaN(minZellV) ? "Warnung unter 3,45 V" : "tiefster Wert seit Start " + P(minZellV, "0.00") + " V", zf2, zf2);
            }

            if (l.Count != angezeigteSpruenge)
            {
                angezeigteSpruenge = l.Count;
                lvSpruenge.BeginUpdate(); lvSpruenge.Items.Clear();
                foreach (var s in l)
                {
                    var it = new ListViewItem(s.Zeit.ToString("dd.MM.yyyy HH:mm"));
                    it.SubItems.Add(double.IsNaN(s.Von) ? "" : P(s.Von, "0") + " %");
                    it.SubItems.Add(double.IsNaN(s.Bis) ? "" : P(s.Bis, "0") + " %");
                    it.SubItems.Add(double.IsNaN(s.Spannung) || s.Spannung <= 0 ? "–" : P(s.Spannung / z, "0.00") + " V");
                    it.SubItems.Add(double.IsNaN(s.Leistung) ? "–" : P(s.Leistung, "0.0") + " W");
                    it.SubItems.Add(s.Art);
                    it.SubItems.Add(s.Quelle);
                    if (s.Art.StartsWith("Notabschaltung")) it.ForeColor = Stil.Rot;
                    lvSpruenge.Items.Add(it);
                }
                lvSpruenge.EndUpdate();
            }
        }

        // Durchschnittliche Entladeleistung der letzten Minuten (glaettet Lastspitzen)
        double DurchschnittEntladung(int minuten)
        {
            double grenze = DateTime.Now.AddMinutes(-minuten).ToOADate(), s = 0; int n = 0;
            for (int i = liveX.Count - 1; i >= 0 && liveX[i] >= grenze; i--)
                if (liveY[i] > 0) { s += liveY[i]; n++; }
            return n >= 5 ? s / n : double.NaN;
        }

        // Jede Ueberschrift beginnt eine eigene Karte; die folgenden Elemente wandern hinein
        void InKartenAufteilen(FlowLayoutPanel f)
        {
            var alle = new List<Control>(); foreach (Control c in f.Controls) alle.Add(c);
            f.SuspendLayout(); f.Controls.Clear();
            f.Padding = new Padding(10, 10, 10, 10);
            KartenFlaeche karte = null;
            foreach (var c in alle)
            {
                if ("ueberschrift".Equals(c.Tag) || karte == null)
                {
                    karte = new KartenFlaeche(); f.Controls.Add(karte);
                    if ("ueberschrift".Equals(c.Tag)) { c.Font = new Font("Segoe UI Semibold", 12f); c.Margin = new Padding(0, 2, 3, 8); }
                }
                karte.Controls.Add(c);
            }
            EventHandler breite = delegate
            {
                int b = Math.Max(300, f.ClientSize.Width - f.Padding.Horizontal - 4);
                foreach (Control k in f.Controls)
                {
                    k.MinimumSize = new Size(b, 0); k.MaximumSize = new Size(b, 0);
                    TextBreiteBegrenzen(k, b - k.Padding.Horizontal - 12);
                }
            };
            f.Resize += breite; breite(f, EventArgs.Empty);
            f.ResumeLayout();
        }

        // umbrechende Texte nicht breiter als die Karte
        static void TextBreiteBegrenzen(Control c, int max)
        {
            foreach (Control x in c.Controls)
            {
                if (x is Label && x.MaximumSize.Width > 0) x.MaximumSize = new Size(Math.Max(200, max - x.Left), 0);
                TextBreiteBegrenzen(x, max - x.Left);
            }
        }

        // nach der DPI-Skalierung Groesse automatisch bemessener Elemente neu berechnen (sonst Luecken bei 125 %)
        static void AutoGroesseNeu(Control c)
        {
            foreach (Control x in c.Controls)
            {
                if ((x is Label || x is CheckBox || x is RadioButton) && x.AutoSize) { x.AutoSize = false; x.AutoSize = true; }
                AutoGroesseNeu(x);
            }
        }

        static Label Ueberschrift(string t)
        {
            return new Label { Tag = "ueberschrift", Text = t, AutoSize = true, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), Margin = new Padding(0, 14, 3, 4) };
        }


        static Control GrenzZeile(string text, bool an, int wert, int min, int max, string rest, Action<bool, int> geaendert)
        {
            var p = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 2, 0, 2) };
            var cb = new CheckBox { Text = text, AutoSize = true, Checked = an, Margin = new Padding(3, 5, 3, 3) };
            var nu = new NumericUpDown { Minimum = min, Maximum = max, Value = Math.Max(min, Math.Min(max, wert)), Width = 56, Increment = 5 };
            var lb = new Label { Text = rest, AutoSize = true, Margin = new Padding(3, 6, 3, 3) };
            cb.CheckedChanged += delegate { geaendert(cb.Checked, (int)nu.Value); };
            nu.ValueChanged += delegate { geaendert(cb.Checked, (int)nu.Value); };
            p.Controls.Add(cb); p.Controls.Add(nu); p.Controls.Add(lb);
            return p;
        }

        // Symbol im Infobereich: Ladestand als Zahl, Farbe nach Zustand
        void TrayAktualisieren(double anzeige)
        {
            bool real = ein.RealImSymbol && !double.IsNaN(realSoc) && !double.IsNaN(anzeige);
            double proz = real ? Math.Min(anzeige, realSoc) : anzeige;
            string zahl = double.IsNaN(proz) ? "?" : ((int)Math.Round(proz)).ToString();
            Color farbe = Unterversorgt ? Color.FromArgb(234, 88, 12) : w.Laedt ? Color.FromArgb(37, 99, 235) : (!double.IsNaN(proz) && (proz <= ein.Untergrenze || (w.Entlaedt && proz <= AbschaltGrenzeJetzt + 5))) ? Color.FromArgb(220, 38, 38) : Color.FromArgb(22, 163, 74);
            string key = zahl + farbe.ToArgb();
            if (key != trayText)
            {
                trayText = key;
                using (var bmp = new Bitmap(32, 32))
                using (var g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                    using (var b = new SolidBrush(farbe)) g.FillRectangle(b, 0, 0, 32, 32);
                    float fs = zahl.Length >= 3 ? 13f : 18f;
                    using (var f = new Font("Segoe UI", fs, FontStyle.Bold, GraphicsUnit.Pixel))
                    {
                        var sz = g.MeasureString(zahl, f);
                        g.DrawString(zahl, f, Brushes.White, (32 - sz.Width) / 2, (32 - sz.Height) / 2);
                    }
                    IntPtr h = bmp.GetHicon();
                    tray.Icon = Icon.FromHandle(h);
                    if (trayHandle != IntPtr.Zero) DestroyIcon(trayHandle);
                    trayHandle = h;
                }
            }
            string tip = "Akku " + (double.IsNaN(anzeige) ? "?" : P(anzeige, "0")) + " %" + (real ? " (real ~" + P(realSoc, "0") + " %)" : "") +
                         (w.Laedt ? " – lädt" : w.Entlaedt && !Unterversorgt ? " – Akku" : "");
            if (Unterversorgt) tip += "\nNetzteil zu schwach!";
            else if (w.Laedt && w.Leistung < 0 && w.Vollkap > 0 && !double.IsNaN(anzeige) && anzeige < 80)
                tip += "\nbis 80 %: " + Dauer((80 - anzeige) / 100.0 * w.Vollkap / -w.Leistung);
            else if (w.Entlaedt && w.Leistung > 0)
            {
                double pw = DurchschnittEntladung(5); if (double.IsNaN(pw)) pw = w.Leistung / 1000.0;
                tip += "\nRest ca. " + Dauer(w.Restkap / 1000.0 / pw);
            }
            if (sd != null && Design > 0 && w.Vollkap > 0) tip += "\nGesundheit " + P(100.0 * w.Vollkap / Design, "0") + " %";
            tray.Text = tip.Length > 63 ? tip.Substring(0, 63) : tip;
        }

        bool abschaltGemeldet;
        // Abschaltgrenze (% Anzeige) fuer die aktuelle Last: Testergebnis gilt fuer ~50 W, bei weniger Last tiefer
        double AbschaltGrenzeJetzt
        {
            get
            {
                double ab = AbschaltProzent;
                if (double.IsNaN(ab) || !w.Ok || w.Leistung <= 0) return double.NaN;
                double pw = DurchschnittEntladung(2); if (double.IsNaN(pw)) pw = w.Leistung / 1000.0;
                pw = Math.Max(pw, w.Leistung / 1000.0);   // Lastspitzen zaehlen
                return ab * Math.Min(1.0, pw / 50.0);
            }
        }

        void Erinnerungen(double proz)
        {
            if (double.IsNaN(proz)) return;
            if (!w.Laedt || proz < ein.Obergrenze - 5) obenGemeldet = false;
            if (!w.Entlaedt || proz > ein.Untergrenze + 5) untenGemeldet = false;
            if (ein.HinweisOben && w.Laedt && proz >= ein.Obergrenze && !obenGemeldet)
            {
                obenGemeldet = true;
                tray.ShowBalloonTip(8000, "Akku bei " + P(proz, "0") + " %", "Jetzt das Netzteil abziehen schont den Akku.", ToolTipIcon.Info);
            }
            // Abschaltgefahr: aus den Belastungstests bekannte Grenze (bei aktueller Last) fast erreicht
            double grenze = AbschaltGrenzeJetzt;
            if (!w.Entlaedt || double.IsNaN(grenze) || proz > grenze + 10) abschaltGemeldet = false;
            if (w.Entlaedt && !double.IsNaN(grenze) && grenze >= 3 && proz <= grenze + 5 && !abschaltGemeldet)
            {
                abschaltGemeldet = true;
                tray.ShowBalloonTip(10000, "Abschaltgefahr bei " + P(proz, "0") + " %",
                    "Dein Akku hat bei dieser Last schon um " + P(grenze, "0") + " % abgeschaltet. Jetzt speichern und das Netzteil anstecken.", ToolTipIcon.Warning);
            }
            if (!double.IsNaN(realSoc)) proz = Math.Min(proz, realSoc);   // lieber zu frueh als zu spaet warnen
            if (ein.HinweisUnten && w.Entlaedt && proz <= ein.Untergrenze && !untenGemeldet)
            {
                untenGemeldet = true;
                tray.ShowBalloonTip(8000, "Akku nur noch " + P(proz, "0") + " %", "Bitte bald das Netzteil anstecken – Tiefentladung schadet dem Akku.", ToolTipIcon.Warning);
            }
        }

        public bool StammdatenFertig { get { return sd != null && !stammLaedt; } }

        void StammdatenStarten()
        {
            if (stammLaedt) return;
            stammLaedt = true;
            var th = new Thread(delegate ()
            {
                var s = Akku.StammdatenLesen(ordner);
                try { BeginInvoke((MethodInvoker)delegate { sd = s; stammLaedt = false; Aktualisieren(); }); } catch { }
            });
            th.IsBackground = true; th.Start();
        }

        void HtmlBericht()
        {
            try
            {
                string f = Path.Combine(ordner, "akkubericht.html");
                var psi = new ProcessStartInfo("powercfg", "/batteryreport /output \"" + f + "\"") { CreateNoWindow = true, UseShellExecute = false };
                using (var p = Process.Start(psi)) p.WaitForExit(30000);
                Process.Start(f);
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        static Button Knopf(string text, EventHandler klick) { return Knopf(text, klick, false); }
        static Button Knopf(string text, EventHandler klick, bool primaer)
        {
            var b = new Button { Text = text, AutoSize = true, Margin = new Padding(3, 4, 3, 3), Tag = primaer ? "primaer" : null };
            b.Click += klick;
            return b;
        }

        static void KnopfStil(Button b)
        {
            bool primaer = "primaer".Equals(b.Tag);
            b.FlatStyle = FlatStyle.Flat;
            b.UseVisualStyleBackColor = false;
            b.BackColor = primaer ? Stil.Akzent : Stil.Karte;
            b.ForeColor = primaer ? Color.White : Stil.Text;
            b.FlatAppearance.BorderColor = primaer ? Stil.Akzent : (Stil.Dunkel ? Color.FromArgb(71, 85, 105) : Color.FromArgb(209, 213, 219));
            b.FlatAppearance.MouseOverBackColor = primaer ? Stil.AkzentHover : Stil.Dunkel ? Color.FromArgb(51, 65, 85) : Color.FromArgb(243, 244, 246);
            b.FlatAppearance.MouseDownBackColor = primaer ? Color.FromArgb(30, 64, 175) : Stil.Dunkel ? Color.FromArgb(71, 85, 105) : Color.FromArgb(229, 231, 235);
            b.Padding = new Padding(8, 3, 8, 3);
            b.Cursor = Cursors.Hand;
        }

        // einheitliches Aussehen fuer alle Seiten
        void StilAnwenden(Control c)
        {
            foreach (Control k in c.Controls)
            {
                string rolle = Rolle(k);
                if (rolle == "navi") { k.BackColor = Stil.Navi; foreach (Control x in k.Controls) { x.BackColor = Stil.Navi; x.Invalidate(); foreach (Control y in x.Controls) y.Invalidate(); } StilAnwenden(k); continue; }
                if (k is Button) KnopfStil((Button)k);
                else if (k is TabPage) { ((TabPage)k).UseVisualStyleBackColor = false; k.BackColor = Stil.Hintergrund; k.Padding = new Padding(8); }
                else if (k is ListView) ListeStil((ListView)k);
                else if (k is TextBox || k is NumericUpDown || k is ComboBox) { k.BackColor = Stil.Karte; k.ForeColor = Stil.Text; if (k is ComboBox) ((ComboBox)k).FlatStyle = FlatStyle.Flat; if (k is NumericUpDown) k.Margin = new Padding(3, 4, 3, 3); }
                else if (k is ScrollableControl && ((ScrollableControl)k).AutoScroll) { Fensterthema(k); if (rolle.Contains("text")) k.ForeColor = Stil.Text; }
                else if (k is Diagramm) { k.Margin = new Padding(0); k.BackColor = Stil.Karte; k.Invalidate(); }
                else if (k is Kachel || k is DetailListe || k is Hinweise) k.Invalidate();
                else
                {
                    if (rolle.Contains("karte")) k.BackColor = Stil.Karte;
                    if (rolle.Contains("hg")) k.BackColor = Stil.Hintergrund;
                    if (rolle.Contains("text")) k.ForeColor = Stil.Text;
                    if (rolle.Contains("grau")) k.ForeColor = Stil.Grau;
                }
                StilAnwenden(k);
            }
        }

        // Rolle eines Elements einmalig aus seinen (hellen) Ursprungsfarben ableiten
        Dictionary<Control, string> rollen = new Dictionary<Control, string>();
        string Rolle(Control k)
        {
            string r;
            if (rollen.TryGetValue(k, out r)) return r;
            r = "";
            if ("navi".Equals(k.Tag)) r = "navi";
            else
            {
                Color b = k.BackColor, v = k.ForeColor;
                bool eigenerHg = k.Parent == null || b != k.Parent.BackColor;
                if ((k is Label && k.Font.Name == "Consolas") || (eigenerHg && b.ToArgb() == Color.White.ToArgb())) r += "karte ";
                else if (eigenerHg && b.ToArgb() == Color.FromArgb(243, 244, 246).ToArgb()) r += "hg ";
                int fv = v.ToArgb();
                if (fv == Color.DimGray.ToArgb() || fv == Color.Gray.ToArgb() || fv == Color.FromArgb(107, 114, 128).ToArgb()) r += "grau";
                else if (fv == SystemColors.ControlText.ToArgb() || fv == Color.Black.ToArgb() || fv == Color.FromArgb(17, 24, 39).ToArgb()) r += "text";
            }
            rollen[k] = r;
            return r;
        }

        void ListeStil(ListView lv)
        {
            lv.BorderStyle = BorderStyle.None;
            if (lv.Font.Name != "Segoe UI" || lv.Font.Size != 9.5f) lv.Font = new Font("Segoe UI", 9.5f);
            lv.BackColor = Stil.Karte; lv.ForeColor = Stil.Text; lv.GridLines = !Stil.Dunkel;
            Fensterthema(lv);
            if (!lv.OwnerDraw)
            {
                lv.OwnerDraw = true;
                lv.DrawItem += delegate (object s, DrawListViewItemEventArgs e) { e.DrawDefault = true; };
                lv.DrawSubItem += delegate (object s, DrawListViewSubItemEventArgs e) { e.DrawDefault = true; };
                lv.DrawColumnHeader += delegate (object s, DrawListViewColumnHeaderEventArgs e)
                {
                    using (var b = new SolidBrush(Stil.Dunkel ? Color.FromArgb(51, 65, 85) : Color.FromArgb(243, 244, 246))) e.Graphics.FillRectangle(b, e.Bounds);
                    using (var p = new Pen(Stil.Rand)) e.Graphics.DrawLine(p, e.Bounds.Right - 1, e.Bounds.Top, e.Bounds.Right - 1, e.Bounds.Bottom);
                    var fl = TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.LeftAndRightPadding |
                             (e.Header.TextAlign == HorizontalAlignment.Right ? TextFormatFlags.Right : TextFormatFlags.Left);
                    using (var ft = new Font("Segoe UI Semibold", 9.5f)) TextRenderer.DrawText(e.Graphics, e.Header.Text, ft, e.Bounds, Stil.Text, fl);
                };
            }
            lv.Invalidate();
        }

        // Design umschalten (Hell / Dunkel / wie Windows)
        void DesignSetzen()
        {
            bool dunkel = ein.Design == "Dunkel" || (ein.Design == "System" && Stil.WindowsDunkel());
            Stil.Setzen(dunkel);
            SuspendLayout();
            BackColor = Stil.Hintergrund;
            StilAnwenden(this);
            status.BackColor = Stil.Hintergrund; status.ForeColor = Stil.Grau;
            if (trayMenue != null)
            {
                trayMenue.Renderer = new ToolStripProfessionalRenderer(new MenueFarben());
                trayMenue.BackColor = Stil.Karte;
                foreach (ToolStripItem it in trayMenue.Items) it.ForeColor = Stil.Text;
            }
            if (designKnopf != null) { designKnopf.Text = Stil.Dunkel ? "Helles Design" : "Dunkles Design"; designKnopf.Symbol = Stil.Dunkel ? "\uE706" : "\uE708"; designKnopf.Invalidate(); }
            ResumeLayout();
            TitelleisteDunkel(dunkel);
            angezeigteSpruenge = -1;
            if (tabs.SelectedTab != null) SeiteZeigen();
            Invalidate(true);
        }

        [System.Runtime.InteropServices.DllImport("uxtheme.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        static extern int SetWindowTheme(IntPtr h, string app, string idList);
        // dunkle Bildlaufleisten (Windows 10/11)
        static void Fensterthema(Control c)
        {
            EventHandler setzen = delegate { try { SetWindowTheme(c.Handle, Stil.Dunkel ? "DarkMode_Explorer" : "Explorer", null); } catch { } };
            if (c.IsHandleCreated) setzen(c, EventArgs.Empty); else c.HandleCreated += setzen;
        }

        [System.Runtime.InteropServices.DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int wert, int groesse);
        void TitelleisteDunkel(bool an)
        {
            if (!IsHandleCreated) return;
            int v = an ? 1 : 0;
            try { if (DwmSetWindowAttribute(Handle, 20, ref v, 4) != 0) DwmSetWindowAttribute(Handle, 19, ref v, 4); } catch { }
        }

        // Seitenleiste ersetzt die Registerkarten-Reiter
        Panel Seitenleiste()
        {
            var p = new Panel { Tag = "navi", Dock = DockStyle.Left, Width = 210, BackColor = Stil.Navi, Padding = new Padding(0, 8, 0, 8) };
            var kopf = new Label { Text = "Akku-Tool", Dock = DockStyle.Top, Height = 40, ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 14f), Padding = new Padding(18, 6, 0, 0) };
            ring = new Ring { Dock = DockStyle.Top, Height = 196, BackColor = Stil.Navi };
            var liste = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = Stil.Navi, Padding = new Padding(0, 10, 0, 0) };
            var symbole = new Dictionary<string, string> {
                { "Übersicht", "\uE80F" }, { "Live & Messung", "\uE9D9" }, { "Laden", "\uE945" }, { "Belastungstest", "\uEC4A" },
                { "Sprünge & Abschaltungen", "\uE7BA" }, { "Verlauf & Prognose", "\uE81C" }, { "Einstellungen", "\uE713" } };
            for (int i = 0; i < tabs.TabPages.Count; i++)
            {
                int idx = i;
                string name = tabs.TabPages[i].Text;
                var nk = new NaviKnopf { Text = name == "Sprünge & Abschaltungen" ? "Sprünge" : name == "Verlauf & Prognose" ? "Verlauf" : name,
                    Symbol = symbole.ContainsKey(name) ? symbole[name] : "\uE712", Width = 210, Height = 42, Margin = new Padding(0, 1, 0, 1), Aktiv = i == 0 };
                nk.Click += delegate { tabs.SelectedIndex = idx; };
                navi.Add(nk); liste.Controls.Add(nk);
            }
            tabs.SelectedIndexChanged += delegate
            {
                for (int i = 0; i < navi.Count; i++) { navi[i].Aktiv = i == tabs.SelectedIndex; navi[i].Invalidate(); }
                SeiteZeigen();
            };
            designKnopf = new NaviKnopf { Dock = DockStyle.Bottom, Height = 42, Text = "", Symbol = "\uE708" };
            designKnopf.Click += delegate
            {
                ein.Design = Stil.Dunkel ? "Hell" : "Dunkel"; ein.Speichern();
                if (cbDesign != null) cbDesign.SelectedIndex = ein.Design == "Hell" ? 1 : 2; else DesignSetzen();
            };
            p.Controls.Add(liste); p.Controls.Add(designKnopf); p.Controls.Add(ring); p.Controls.Add(kopf);
            return p;
        }

        void Googeln(string art)
        {
            string q = txtSuche.Text.Trim();
            if (q == "") return;
            string url;
            if (art == "shop") url = "https://www.google.de/search?tbm=shop&q=" + Uri.EscapeDataString(q);
            else if (art == "isch") url = "https://www.google.de/search?tbm=isch&q=" + Uri.EscapeDataString(q);
            else if (art == "anleitung") url = "https://www.google.de/search?q=" + Uri.EscapeDataString((sd != null && sd.Laptop != "" ? sd.Laptop : q) + " Akku wechseln Anleitung");
            else url = "https://www.google.de/search?q=" + Uri.EscapeDataString(q);
            try { Process.Start(url); } catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        // ------------------------------------------------------------ eigene Dateien
        void DateienLaden()
        {
            try
            {
                if (File.Exists(messDatei))
                    foreach (var z in File.ReadAllLines(messDatei, Encoding.UTF8))
                        if (z.Length > 0 && char.IsDigit(z[0])) fruehereMessungen.Add(z);
                if (File.Exists(verlaufDatei))
                    foreach (var z in File.ReadAllLines(verlaufDatei, Encoding.UTF8))
                    {
                        var t = z.Split(';'); DateTime d; long v, ds;
                        if (t.Length >= 3 && DateTime.TryParseExact(t[0], "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)
                            && long.TryParse(t[1], out v) && long.TryParse(t[2], out ds))
                            eigenerVerlauf.Add(new HistPunkt { Datum = d.AddHours(12), Voll = v, Design = ds });
                    }
            }
            catch { }
        }

        void TagesWertSpeichern()
        {
            if (!w.Ok || w.Vollkap <= 0) return;
            if (eigenerVerlauf.Count > 0 && eigenerVerlauf[eigenerVerlauf.Count - 1].Datum.Date == DateTime.Today) return;
            var h = new HistPunkt { Datum = DateTime.Today.AddHours(12), Voll = w.Vollkap, Design = Design };
            eigenerVerlauf.Add(h);
            try { File.AppendAllText(verlaufDatei, DateTime.Today.ToString("yyyy-MM-dd") + ";" + h.Voll + ";" + h.Design + Environment.NewLine, Encoding.UTF8); } catch { }
        }

        bool Ergebnis(out double echtWh, out double faktor)
        {
            echtWh = 0; faktor = 0;
            double gem = mess.GemeldeterVerbrauchWh;
            double noetig = w.Vollkap > 0 ? w.Vollkap / 1000.0 * 0.05 : 2;
            if (gem < noetig || mess.EnergieWh <= 0 || w.Vollkap <= 0) return false;
            faktor = mess.EnergieWh / gem;
            echtWh = w.Vollkap / 1000.0 * faktor;
            return true;
        }

        void MessungSpeichern()
        {
            double echt, faktor;
            if (mess.Gespeichert || !Ergebnis(out echt, out faktor)) return;
            mess.Gespeichert = true;
            double gesund = Design > 0 ? 100 * echt * 1000 / Design : double.NaN;
            string z = string.Format(CultureInfo.InvariantCulture, "{0};{1:0.00};{2:0.00};{3:0.0};{4:0.0}",
                mess.Start.ToString("yyyy-MM-dd HH:mm"), mess.GemeldeterVerbrauchWh, echt, gesund, (faktor - 1) * 100);
            fruehereMessungen.Add(z);
            try
            {
                bool neu = !File.Exists(messDatei);
                using (var sw = new StreamWriter(messDatei, true, Encoding.UTF8))
                {
                    if (neu) sw.WriteLine("Start;Entladen_Wh;Echte_Kapazitaet_Wh;Gesundheit_%;Abweichung_%");
                    sw.WriteLine(z);
                }
            }
            catch { }
        }

        static string Wh(long mwh) { return mwh < 0 ? "–" : (mwh / 1000.0).ToString("0.00", de) + " Wh"; }
        static string Dauer(double h)
        {
            if (double.IsNaN(h) || double.IsInfinity(h) || h < 0 || h > 200) return "–";
            int m = (int)Math.Round(h * 60);
            return (m / 60) + ":" + (m % 60).ToString("00") + " h";
        }
        static string P(double v, string f) { return v.ToString(f, de); }

        public static string Bewertung(double g)
        {
            if (double.IsNaN(g)) return "unbekannt";
            if (g >= 90) return "Sehr gut – wie neu";
            if (g >= 80) return "Gut – normaler Verschleiß";
            if (g >= 60) return "Gebraucht – spürbar weniger Laufzeit";
            if (g >= 40) return "Stark verschlissen – Austausch empfohlen";
            return "Verbraucht – Austausch dringend empfohlen";
        }

        public void Aktualisieren()
        {
            try { w = Akku.Lesen(); } catch { w = new Werte(); }
            LiveSprungPruefen();
            StandSchreiben();
            bool liefVorher = mess.Laeuft;
            mess.Neu(w);
            if (liefVorher && !mess.Laeuft) MessungSpeichern();   // Netzteil angesteckt -> Ergebnis sichern
            TagesWertSpeichern();
            if (sd != null && !sucheBearbeitet && !txtSuche.Focused && txtSuche.Text != sd.Suchbegriff) txtSuche.Text = sd.Suchbegriff;
            if (w.Ok)
            {
                liveX.Add(w.Zeit.ToOADate()); liveY.Add(w.Leistung / 1000.0);
                double grenze = DateTime.Now.AddMinutes(-20).ToOADate();
                while (liveX.Count > 0 && liveX[0] < grenze) { liveX.RemoveAt(0); liveY.RemoveAt(0); }
            }
            Loggen();
            if (w.Laedt && w.Leistung < 0) maxLadeW = Math.Max(maxLadeW, -w.Leistung / 1000.0);
            double proz = (w.Ok && w.Vollkap > 0 && w.Restkap >= 0) ? 100.0 * w.Restkap / w.Vollkap : double.NaN;
            RealistischBerechnen();
            KalibrierungPruefen(proz);
            LadungVerfolgen(proz);
            TrayAktualisieren(proz);
            Erinnerungen(proz);
            SpannungsWarnung(proz);
            if (!Visible || WindowState == FormWindowState.Minimized) return;   // versteckt/minimiert: nur messen, nicht zeichnen
            SeiteZeigen();
            status.Text = (stammLaedt ? "Lese Windows-Akkubericht …   " : "") + "Aktualisiert " + DateTime.Now.ToString("HH:mm:ss") + "   •   Protokoll: " + logDatei;
        }

        long Design { get { return sd != null ? sd.Design : -1; } }

        string RingZeile()
        {
            if (!w.Ok || w.Vollkap <= 0 || w.Restkap < 0) return "";
            string s = "Ladestand " + (100.0 * w.Restkap / w.Vollkap).ToString("0") + " %";
            if (Unterversorgt) return s.Replace("Ladestand ", "") + " · Netzteil schwach";
            if (w.Laedt) return s + " · lädt";
            if (w.Entlaedt) return s + " · Akku";
            return s + " · am Netz";
        }

        // Textbereich so hoch wie sein Inhalt; darunter bleiben mind. "rest" Pixel fuer Diagramme/Listen
        void AutoHoehe(Label l, int rest)
        {
            EventHandler h = delegate
            {
                var p = l.Parent; if (p == null || p.ClientSize.Height < 50) return;
                int andere = 0;
                foreach (Control k in p.Controls) if (k != l && (k.Dock == DockStyle.Top || k.Dock == DockStyle.Bottom)) andere += k.Height;
                int b = Math.Max(200, l.ClientSize.Width - l.Padding.Horizontal);
                int hh = TextRenderer.MeasureText(l.Text, l.Font, new Size(b, 100000), TextFormatFlags.WordBreak).Height + l.Padding.Vertical + 8;
                hh = Math.Min(hh, Math.Max(S(110), p.ClientSize.Height - p.Padding.Vertical - andere - S(rest)));
                if (Math.Abs(l.Height - hh) > 2) l.Height = hh;
            };
            l.TextChanged += h; l.SizeChanged += h;
            if (l.Parent != null) l.Parent.Resize += h;
            h(null, EventArgs.Empty);
        }

        // Erklaerungen beim Darueberfahren
        void HilfetexteSetzen()
        {
            var tt = new ToolTip { AutoPopDelay = 20000, InitialDelay = 400, ReshowDelay = 200 };
            Action<Control, string> h = delegate (Control c, string t) { if (c != null) tt.SetToolTip(c, t); };
            h(ring, "Akku-Gesundheit (volle Kapazität ÷ Werkskapazität)");
            foreach (var k in new Kachel[] { kachelGesund, kachelKap, kachelLade, kachelZeit, kLiveU, kLiveP, kLiveI, kLiveZ, kLadeA, kLadeB, kLadeC, kLadeD,
                kBtA, kBtB, kBtC, kBtD, kVerlA, kVerlB, kVerl40, kVerl30, kSprA, kSprB, kSprC, kSprD })
                h(k, "Klicken für Erklärung und Optimalwert");
            Kachel.InfoQuelle = KachelInfo;
        }

        // Erklaerungen fuer die Kacheln: { was der Wert bedeutet, was optimal waere }
        static Dictionary<string, string[]> kachelInfos;
        string[] KachelInfo(string titel)
        {
            if (kachelInfos == null)
            {
                var d = new Dictionary<string, string[]>();
                Action<string, string, string> a = delegate (string t, string b, string o) { d[t] = new string[] { b, o }; };
                a("gesundheit", "Wie viel von der ursprünglichen Kapazität noch übrig ist: volle Kapazität heute ÷ Kapazität ab Werk. Der wichtigste Wert für den Zustand des Akkus.",
                  "Neu 100 %. Über 80 % gut, 60–80 % deutlich gealtert, unter 60 % verschlissen – dann lohnt sich ein neuer Akku.");
                a("kapazität", "So viel Energie (Wattstunden) passt heute bei voller Ladung in den Akku – laut Akku-Elektronik. Unten steht die Kapazität ab Werk zum Vergleich.",
                  "So nah wie möglich an der Werkskapazität. Pro Jahr sind etwa 5–10 % Verlust normal.");
                a("ladestand", "Wie voll der Akku gerade ist (Prozentanzeige von Windows) und wie viel Energie das ist. Bei alten Akkus ist die Anzeige oft zu optimistisch.",
                  "Für die Lebensdauer am besten zwischen 20 und 80 %. Dauerhaft 100 % oder öfter unter 10 % lassen den Akku schneller altern.");
                a("restlaufzeit", "Wie lange der Akku beim Verbrauch der letzten 5 Minuten noch hält – gerechnet bis zur Grenze, ab der dein Akku unter Last abschalten kann (nicht bis 0 %).",
                  "Je länger, desto besser. Weniger Helligkeit, Energiesparmodus und unnötige Programme schließen verlängern sie.");
                a("lädt mit", "Wie viel Leistung gerade in den Akku fließt und wann er 80 % erreicht.",
                  "Bis ca. 70 % lädt ein Akku schnell, danach immer langsamer – das ist normal. Für eine lange Lebensdauer bei 80 % abstecken.");
                a("netzteil zu schwach", "Der Laptop braucht mehr Leistung, als das Netzteil liefert – der Akku muss trotz Netzteil mithelfen und wird leer.",
                  "0 W aus dem Akku. Abhilfe: Original-Netzteil (Hohlstecker) statt USB-C, ein Kabel für 100 W, oder weniger Last.");
                a("netzbetrieb", "Der Laptop hängt am Netz und lädt gerade nicht – der Akku ist voll oder das Laden ist pausiert.",
                  "Wenn der Laptop meist am Netz hängt: Ladegrenze 80 % im Dell-BIOS setzen (siehe Einstellungen).");
                a("spannung", "Gesamtspannung des Akkus. Er besteht aus mehreren Zellen in Reihe, deren Spannungen sich addieren. Sie sinkt beim Entladen und unter Last.",
                  "Pro Zelle 3,6–4,2 V im normalen Betrieb – siehe Kachel „Je Zelle“.");
                a("leistung", "Wie viele Watt gerade aus dem Akku fließen (Entladen) oder hinein (Laden).",
                  "Akkubetrieb: so wenig wie möglich – im Leerlauf ca. 5–15 W, unter Volllast 50–90 W. Laden: bis 70 % hoch, danach sinkt sie.");
                a("strom", "Stromstärke = Leistung ÷ Spannung. Je höher der Strom, desto stärker sinkt die Spannung eines alten Akkus.",
                  "Im Akkubetrieb möglichst unter 2 A. Über 5 A belasten einen gealterten Akku stark und können zur Abschaltung führen.");
                a("je zelle", "Spannung einer einzelnen Zelle – der wichtigste Wert für die Abschaltgefahr, weil die Schutzelektronik danach entscheidet.",
                  "Voll 4,2 V, halb voll ca. 3,8 V. Unter 3,45 V wird es kritisch, bei ca. 3,0 V schaltet der Laptop ab.");
                d["zellspannung"] = d["je zelle"];
                a("ladeleistung", "Leistung, die gerade in den Akku fließt (ohne den Verbrauch des Laptops).",
                  "Bei niedrigem Ladestand nah an der „Besten Ladeleistung“. Viel weniger heißt: Netzteil oder Kabel bremst. Über 70 % sinkt sie normal.");
                a("bis 80 %", "Geschätzte Zeit, bis der Akku 80 % erreicht.",
                  "Bei 80 % abstecken schont den Akku am meisten – die letzten 20 % belasten ihn am stärksten.");
                a("diese ladung", "Energie, die seit dem Anstecken in den Akku geladen wurde.",
                  "Nur zur Info. Damit kannst du verschiedene Netzteile und Kabel vergleichen.");
                a("beste ladeleistung", "Höchste je gemessene Ladeleistung in den Akku.",
                  "Referenzwert: Ein gutes Netzteil sollte bei niedrigem Ladestand wieder in die Nähe kommen.");
                a("innenwiderstand", "Wie stark sich der Akku gegen hohe Ströme „wehrt“. Je höher, desto mehr bricht die Spannung unter Last ein – und desto früher schaltet der Laptop ab.",
                  "Neu ca. 50–100 mΩ. Ab 150 mΩ gealtert, ab 300 mΩ stark gealtert.");
                a("tiefste spannung", "Niedrigste Zellspannung im letzten Belastungstest unter Volllast.",
                  "Möglichst über 3,5 V. Unter 3,3 V bricht der Test ab, bei ca. 3,0 V schaltet der Laptop aus.");
                a("abschaltung ab", "Ab dieser Prozentanzeige kann der Laptop unter Volllast plötzlich ausgehen – vorsichtigster Wert der letzten 3 Tests. Bei wenig Last liegt die Grenze tiefer.",
                  "0–5 % wie bei einem neuen Akku. Über 15 % ist der Akku unter Last unzuverlässig – dann vorher speichern bzw. Netzteil anstecken.");
                a("letzter test", "Datum und durchschnittliche Last des letzten Belastungstests.",
                  "Alle paar Wochen wiederholen, um zu sehen, wie schnell der Akku nachlässt.");
                a("phase", "Aktueller Abschnitt des Belastungstests: Ruhe → Volllast → Erholung.", "");
                a("erste messung", "Älteste volle Kapazität, die im Windows-Akkubericht gespeichert ist.",
                  "Zum Vergleich mit heute – je kleiner der Unterschied, desto besser.");
                a("kapazitätsverlust", "Wie viel Kapazität der Akku pro Monat verliert (Trend der letzten 6 Monate, dazu die letzten 2 Monate).",
                  "Normal ist unter 1 Wh pro Monat. Deutlich mehr heißt schneller Verschleiß – oft durch Hitze oder Dauerladen auf 100 %.");
                a("40 % gesundheit", "Wann der Akku laut Trend nur noch 40 % seiner Kapazität hat. Nur eine grobe Schätzung.",
                  "So spät wie möglich. Bremsen lässt sich das mit Ladegrenze 80 % und ohne Hitze.");
                d["30 % gesundheit"] = new string[] { d["40 % gesundheit"][0].Replace("40 %", "30 %"), d["40 % gesundheit"][1] };
                a("erkannte sprünge", "Wie oft der Ladestand plötzlich gesprungen ist (z. B. 50 % → 0 %) oder der Laptop notabgeschaltet hat.",
                  "0. Jeder Sprung deutet auf eine schwache Zelle hin.");
                a("typisch bei", "Durchschnittliche Prozentanzeige direkt vor einem Sprung.",
                  "Möglichst niedrig. Im Akkubetrieb nicht unter diesen Wert gehen bzw. vorher speichern.");
                a("letzter sprung", "Zeitpunkt des letzten Sprungs und von wie viel auf wie viel Prozent.",
                  "Je länger her, desto besser.");
                kachelInfos = d;
            }
            string key = titel.ToLowerInvariant();
            if (key.StartsWith("lädt mit")) key = "lädt mit";
            string[] r;
            return kachelInfos.TryGetValue(key, out r) ? r : null;
        }

        // Nur die sichtbare Seite neu aufbauen (spart Rechenzeit und Strom)
        void SeiteZeigen()
        {
            if (!Visible || WindowState == FormWindowState.Minimized || tabs.SelectedTab == null) return;
            double gesund = (Design > 0 && w.Vollkap > 0) ? 100.0 * w.Vollkap / Design : double.NaN;
            ring.Setzen(gesund, "Akku-Gesundheit", RingZeile(), Unterversorgt ? Color.FromArgb(251, 146, 60) : w.Laedt ? Color.FromArgb(96, 165, 250) : Color.FromArgb(229, 231, 235));
            double proz = (w.Ok && w.Vollkap > 0 && w.Restkap >= 0) ? 100.0 * w.Restkap / w.Vollkap : double.NaN;
            switch (tabs.SelectedTab.Text)
            {
                case "Übersicht": ZustandZeigen(); break;
                case "Live & Messung": LiveZeigen(); break;
                case "Laden": LadenZeigen(proz); break;
                case "Belastungstest": BtKacheln(); break;
                case "Sprünge & Abschaltungen": SpruengeZeigen(); break;
                case "Verlauf & Prognose": VerlaufZeigen(); break;
            }
        }

        void ZustandZeigen()
        {
            var sb = new StringBuilder();
            if (!w.Ok) { txtZustand.Text = "Kein Akku gefunden (oder WMI-Zugriff nicht möglich)."; balken.Wert = double.NaN; balken.Invalidate(); return; }
            double gesund = (Design > 0 && w.Vollkap > 0) ? 100.0 * w.Vollkap / Design : double.NaN;
            balken.Wert = gesund; balken.Invalidate();

            if (sd != null)
            {
                if (sd.Laptop != "") sb.AppendLine("Laptop:                  " + sd.Laptop);
                sb.AppendLine(string.Format("Akku:                    {0}{1}{2}", sd.Name,
                    sd.Hersteller != "" ? "  (Hersteller " + sd.Hersteller : "",
                    sd.Hersteller != "" ? (sd.Chemie != "" ? ", " + Chemie(sd.Chemie) : "") + ")" : ""));
                if (sd.Typ != "" && sd.Typ != sd.Name) sb.AppendLine("Akku-Typnummer:          " + sd.Typ + "   (für Ersatzakku-Suche)");
            }
            sb.AppendLine("Kapazität ab Werk:       " + Wh(Design) + (sd == null ? "  (wird gelesen …)" : ""));
            sb.AppendLine("Volle Kapazität jetzt:   " + Wh(w.Vollkap));
            if (!double.IsNaN(gesund))
            {
                sb.AppendLine("Gesundheit:              " + P(gesund, "0.0") + " %   (Verschleiß " + P(100 - gesund, "0.0") + " %)");
                sb.AppendLine("Bewertung:               " + Bewertung(gesund));
                sb.AppendLine("Verlorene Kapazität:     " + Wh(Design - w.Vollkap));
            }
            int z = w.Zyklen > 0 ? w.Zyklen : (sd != null ? sd.Zyklen : -1);
            sb.AppendLine("Ladezyklen:              " + (z > 0 ? z.ToString() : "werden vom Akku nicht gemeldet"));
            sb.AppendLine();
            double proz = (w.Vollkap > 0 && w.Restkap >= 0) ? 100.0 * w.Restkap / w.Vollkap : double.NaN;
            sb.AppendLine("Ladestand:               " + Wh(w.Restkap) + "  =  " + (double.IsNaN(proz) ? "–" : P(proz, "0.0") + " %"));
            if (!double.IsNaN(realSoc))
                sb.AppendLine("Realistisch (Spannung):  ca. " + P(realSoc, "0") + " %" +
                    (proz - realSoc > 10 ? "   ← Anzeige " + P(proz - realSoc, "0") + " Punkte zu hoch!" : "   (Schätzung)"));
            else if (w.Entlaedt)
                sb.AppendLine("Realistisch (Spannung):  wird ermittelt (ab 2 Min. Akkubetrieb, unter 25 W) …");
            string zust = w.Laedt ? "lädt" : Unterversorgt ? "am Netz, aber Akku hilft mit – Netzteil zu schwach!" : w.Entlaedt ? "Akkubetrieb (entlädt)" : w.Netz ? "am Netz, lädt nicht (voll oder Ladestopp)" : "–";
            sb.AppendLine("Zustand:                 " + zust);
            sb.AppendLine();
            if (w.Entlaedt && w.Leistung > 0)
            {
                double pw = w.Leistung / 1000.0;
                double avg = DurchschnittEntladung(5);
                if (!double.IsNaN(avg)) { pw = avg; sb.AppendLine("Bei Ø-Verbrauch der letzten 5 Minuten (" + P(pw, "0.0") + " W, jetzt " + P(w.Leistung / 1000.0, "0.0") + " W):"); }
                else sb.AppendLine("Bei aktuellem Verbrauch von " + P(pw, "0.0") + " W:");
                sb.AppendLine("  Restlaufzeit jetzt:    " + Dauer(w.Restkap / 1000.0 / pw));
                sb.AppendLine("  Laufzeit voll geladen: " + Dauer(w.Vollkap / 1000.0 / pw));
                if (Design > 0) sb.AppendLine("  mit neuem Akku:        " + Dauer(Design / 1000.0 / pw));
                double ab = AbschaltProzent, anz = 100.0 * w.Restkap / Math.Max(1, w.Vollkap);
                if (!double.IsNaN(ab))
                {
                    // Abschalt-Prognose gilt fuer Volllast; bei wenig Last liegt die Grenze tiefer -> linear zwischen 0 W und Testlast
                    double grenze = ab * Math.Min(1.0, pw / 50.0);
                    sb.AppendLine("  sicher (bis ca. " + P(grenze, "0") + " %):  " + Dauer(Math.Max(0, anz - grenze) / 100.0 * w.Vollkap / 1000.0 / pw) +
                                  "   – danach droht Abschaltung");
                }
            }
            else if (w.Laedt && w.Leistung < 0)
            {
                double pw = -w.Leistung / 1000.0;
                sb.AppendLine("Ladeleistung:            " + P(pw, "0.0") + " W");
                sb.AppendLine("Bis voll (geschätzt):    " + Dauer((w.Vollkap - w.Restkap) / 1000.0 / pw) + "  (wird zum Ende hin langsamer)");
            }
            var tipps = Tipps(gesund);
            if (tipps.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine("TIPPS");
                foreach (var t in tipps) sb.AppendLine("• " + t);
            }
            txtZustand.Text = sb.ToString();
            UebersichtKacheln(gesund, proz, z, zust, tipps);
        }

        void UebersichtKacheln(double gesund, double proz, int zyklen, string zust, List<string> tipps)
        {
            // Kachel 1: Gesundheit
            Color gf = double.IsNaN(gesund) ? Stil.Grau : Balken.Farbe(gesund);
            kachelGesund.Setzen("Gesundheit", double.IsNaN(gesund) ? "–" : P(gesund, "0.0") + " %", double.IsNaN(gesund) ? "" : Bewertung(gesund), gf, gf);
            // Kachel 2: Kapazitaet
            kachelKap.Setzen("Kapazität", w.Vollkap > 0 ? P(w.Vollkap / 1000.0, "0.0") + " Wh" : "–",
                Design > 0 ? "von " + P(Design / 1000.0, "0.0") + " Wh ab Werk" : "", Stil.Text, Color.Empty);
            // Kachel 3: Ladestand
            string unter = Wh(w.Restkap);
            Color lf = Stil.Text;
            if (!double.IsNaN(realSoc) && !double.IsNaN(proz) && proz - realSoc > 10) { unter = "realistisch nur ca. " + P(realSoc, "0") + " %"; lf = Stil.Orange; }
            else if (!double.IsNaN(realSoc)) unter += "  •  real ~" + P(realSoc, "0") + " %";
            kachelLade.Setzen("Ladestand", double.IsNaN(proz) ? "–" : P(proz, "0") + " %", unter, lf,
                Unterversorgt ? Stil.Orange : w.Laedt ? Stil.Akzent : (!double.IsNaN(proz) && (proz <= ein.Untergrenze || (w.Entlaedt && proz <= AbschaltGrenzeJetzt + 5)) ? Stil.Rot : Stil.Gruen));
            // Kachel 4: Zeit
            if (w.Laedt && w.Leistung < 0)
            {
                double pw = -w.Leistung / 1000.0, rate = w.Vollkap > 0 ? pw / (w.Vollkap / 1000.0) * 100 : 0;
                double bis80 = rate > 0 && proz < 80 ? (80 - proz) / rate : 0;
                kachelZeit.Setzen("Lädt mit " + P(pw, "0") + " W", proz >= 80 ? "über 80 %" : Dauer(bis80), proz >= 80 ? "schonend: jetzt abstecken" : "bis 80 % (ca. " + DateTime.Now.AddHours(bis80).ToString("HH:mm") + " Uhr)", Stil.Akzent, Color.Empty);
            }
            else if (Unterversorgt)
                kachelZeit.Setzen("Netzteil zu schwach", P(w.Leistung / 1000.0, "0") + " W", "kommen trotz Netzteil aus dem Akku", Stil.Orange, Stil.Orange);
            else if (w.Entlaedt && w.Leistung > 0)
            {
                double pw = DurchschnittEntladung(5); if (double.IsNaN(pw)) pw = w.Leistung / 1000.0;
                double ab = AbschaltProzent, grenze = double.IsNaN(ab) ? 0 : ab * Math.Min(1.0, pw / 50.0);
                double sicher = Math.Max(0, proz - grenze) / 100.0 * w.Vollkap / 1000.0 / pw;
                kachelZeit.Setzen("Restlaufzeit", Dauer(sicher), (grenze > 1 ? "sicher, bis ca. " + P(grenze, "0") + " %" : "bis leer") + " bei Ø " + P(pw, "0.0") + " W", Stil.Text, Color.Empty);
            }
            else kachelZeit.Setzen("Netzbetrieb", w.Netz ? "voll / pausiert" : "–", zust, Stil.Text, Color.Empty);

            // Details
            var z = new List<string[]>(); var c = new List<Color>();
            Action<string, string, Color> add = delegate (string a, string b, Color f) { z.Add(new string[] { a, b }); c.Add(f); };
            if (sd != null)
            {
                if (sd.Laptop != "") add("Laptop", sd.Laptop, Color.Empty);
                add("Akku", sd.Name + (sd.Typ != "" && sd.Name.IndexOf(sd.Typ, StringComparison.OrdinalIgnoreCase) < 0 ? "  (Typ " + sd.Typ + ")" : ""), Color.Empty);
                if (sd.Hersteller != "") add("Hersteller / Chemie", sd.Hersteller + (sd.Chemie != "" ? ", " + Chemie(sd.Chemie) : ""), Color.Empty);
            }
            add("Kapazität ab Werk", Wh(Design), Color.Empty);
            add("Volle Kapazität jetzt", Wh(w.Vollkap), Color.Empty);
            if (!double.IsNaN(gesund)) add("Verschleiß", P(100 - gesund, "0.0") + " %  (" + Wh(Design - w.Vollkap) + " verloren)", gesund < 60 ? Stil.Rot : Color.Empty);
            add("Ladezyklen", zyklen > 0 ? zyklen.ToString() : "vom Akku nicht gemeldet", Color.Empty);
            add("", "", Color.Empty);
            add("Zustand", zust, Unterversorgt ? Stil.Orange : Color.Empty);
            if (w.Spannung > 0) add("Spannung", P(w.Spannung / 1000.0, "0.00") + " V  (" + P(w.Spannung / 1000.0 / Zellen, "0.00") + " V je Zelle)", Color.Empty);
            if (w.Leistung != 0) add(w.Leistung > 0 ? "Verbrauch aus Akku" : "Ladeleistung", P(Math.Abs(w.Leistung) / 1000.0, "0.0") + " W", Color.Empty);
            double r = Widerstand;
            add("Innenwiderstand", "ca. " + P(r * 1000, "0") + " mΩ", r >= 0.3 ? Stil.Rot : r >= 0.15 ? Stil.Orange : Stil.Gruen);
            if (!double.IsNaN(AbschaltProzent)) add("Abschaltgefahr (Volllast)", "ab ca. " + P(AbschaltProzent, "0") + " % Anzeige", AbschaltProzent >= 15 ? Stil.Rot : Color.Empty);
            details.Setzen(z, c);

            // Hinweise: Warnungen rot/orange, sonst blau
            var hf = new List<Color>();
            foreach (var t in tipps)
                hf.Add(t.StartsWith("Achtung") || t.StartsWith("Bei stark") ? Stil.Rot : t.StartsWith("Ladegrenze im BIOS ist aktiv") ? Stil.Gruen : Stil.Akzent);
            hinweise.Setzen(tipps, hf);
        }

        static string Chemie(string c)
        {
            switch ((c ?? "").ToUpperInvariant())
            {
                case "LIP": return "Lithium-Polymer";
                case "LION": case "LI-I": return "Lithium-Ionen";
                case "NIMH": return "Nickel-Metallhydrid";
                default: return c;
            }
        }

        List<string> Tipps(double gesund)
        {
            var l = new List<string>();
            if (sd == null) return l;
            bool dell = sd.Laptop.StartsWith("Dell", StringComparison.OrdinalIgnoreCase);
            double summe = sd.NetzStunden + sd.AkkuStunden;
            int spr = AlleSpruenge().Count;
            if (spr > 0)
                l.Add("Achtung: " + (spr == 1 ? "1 plötzlicher Ladestand-Sprung bzw. eine Abschaltung" : spr + " plötzliche Ladestand-Sprünge bzw. Abschaltungen") +
                      " erkannt (siehe Seite „Sprünge“).\n  Im Akkubetrieb regelmäßig speichern.");
            bool grenzeAktiv = ein.BiosModus == "Custom" || ein.BiosModus == "PrimAcUse" || ein.BiosModus == "Adaptive";
            if (grenzeAktiv)
                l.Add("Ladegrenze im BIOS ist aktiv (" + (ein.BiosModus == "Custom" ? ein.BiosStart + " % – " + ein.BiosStop + " %" :
                      ein.BiosModus == "PrimAcUse" ? "Hauptsächlich Netzbetrieb" : "Adaptiv") + ") – sehr gut für die Lebensdauer.");
            else if (dell)
                l.Add("Tipp: Unter „Einstellungen“ kannst du eine feste Ladegrenze im Dell-BIOS setzen (z. B. 50–80 %).");
            if (summe > 24 && !grenzeAktiv)
            {
                double netz = 100 * sd.NetzStunden / summe;
                if (netz >= 70)
                    l.Add("Der Laptop hängt zu " + P(netz, "0") + " % der Zeit am Netz. Eine Ladegrenze (z. B. 80 %) bremst den\n  Verschleiß deutlich" +
                          (dell ? ": Dell Power Manager/Dell Optimizer → Akku → „Primär Netzbetrieb“\n  oder im BIOS → Battery Charge Configuration." : " (Hersteller-Software oder BIOS)."));
                else l.Add("Netzbetrieb " + P(netz, "0") + " % / Akkubetrieb " + P(100 - netz, "0") + " % der Zeit – ausgewogene Nutzung.");
            }
            if (!double.IsNaN(gesund) && gesund < 60 && Design > 0 && w.Vollkap > 0)
                l.Add("Ein neuer Akku hätte " + P((double)Design / w.Vollkap, "0.0") + "-mal so viel Laufzeit. Unten → „Preise vergleichen“.\n  Auf gleiche Typnummer und Wh-Angabe achten, Original oder Markenhersteller bevorzugen.");
            if (!double.IsNaN(gesund) && gesund < 50 && sd.Chemie.ToUpperInvariant() == "LIP")
                l.Add("Bei stark gealterten Lithium-Polymer-Akkus auf Aufblähen achten: Touchpad hebt sich,\n  Gehäuse wölbt sich oder klemmt → dann sofort nicht mehr laden und Akku tauschen.");
            l.Add("Hitze vermeiden (nicht auf Bett/Sofa nutzen) und möglichst zwischen 20 % und 80 % halten.");
            return l;
        }

        // Groesste CPU-Verbraucher (nur wenn die Live-Seite sichtbar ist, hoechstens alle 10 s)
        Dictionary<int, TimeSpan> cpuVorher = new Dictionary<int, TimeSpan>();
        DateTime cpuZeit = DateTime.MinValue; string cpuText = "";
        string CpuFresser()
        {
            if (cpuText != "" && (DateTime.Now - cpuZeit).TotalSeconds < (cpuText.StartsWith("  wird") ? 3 : 10)) return cpuText;
            double sek = cpuZeit == DateTime.MinValue ? 0 : (DateTime.Now - cpuZeit).TotalSeconds;
            cpuZeit = DateTime.Now;
            var jetzt = new Dictionary<int, TimeSpan>();
            var summe = new Dictionary<string, double>();
            foreach (var p in Process.GetProcesses())
            {
                try
                {
                    if (p.Id == 0 || p.ProcessName == "Idle") continue;
                    var t = p.TotalProcessorTime; jetzt[p.Id] = t;
                    TimeSpan alt;
                    if (sek > 0 && cpuVorher.TryGetValue(p.Id, out alt))
                    {
                        double anteil = (t - alt).TotalSeconds / sek / Environment.ProcessorCount * 100;
                        if (anteil > 0) { double s; summe.TryGetValue(p.ProcessName, out s); summe[p.ProcessName] = s + anteil; }
                    }
                }
                catch { }
                finally { p.Dispose(); }
            }
            cpuVorher = jetzt;
            if (sek <= 0) { cpuText = "  wird gemessen …\n"; return cpuText; }
            var liste = new List<KeyValuePair<string, double>>(summe);
            liste.Sort(delegate (KeyValuePair<string, double> a, KeyValuePair<string, double> b) { return b.Value.CompareTo(a.Value); });
            var sb = new StringBuilder();
            for (int i = 0; i < Math.Min(5, liste.Count); i++)
                if (liste[i].Value >= 0.5) sb.AppendLine("  " + liste[i].Key.PadRight(28) + P(liste[i].Value, "0.0").PadLeft(6) + " %");
            cpuText = sb.Length > 0 ? sb.ToString() : "  Kein Programm verursacht nennenswerte Last.\n";
            return cpuText;
        }

        // Messung aus wenig entladener Energie ist nur eine grobe Hochrechnung
        string Grob(string entladenWh)
        {
            double v;
            if (!double.TryParse(entladenWh, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return "";
            double voll = w.Vollkap > 0 ? w.Vollkap / 1000.0 : 40;
            return v < voll * 0.25 ? "   (grob – nur " + P(v, "0.0") + " Wh entladen)" : "";
        }

        void LiveZeigen()
        {
            var sb = new StringBuilder();
            if (w.Ok)
            {
                double U = w.Spannung / 1000.0, Pw = w.Leistung / 1000.0;
                string richtung = w.Laedt ? "lädt" : w.Entlaedt ? (Unterversorgt ? "Akku hilft am Netz mit" : "aus dem Akku") : "Ruhe";
                double zu = U / Math.Max(1, Zellen);
                kLiveU.Setzen("Spannung", w.Spannung > 0 ? P(U, "0.00") + " V" : "–", Zellen + " Zellen in Reihe", Stil.Text, Color.Empty);
                kLiveP.Setzen("Leistung", P(Math.Abs(Pw), "0.0") + " W", richtung, w.Laedt ? Stil.Akzent : Unterversorgt ? Stil.Orange : Stil.Text,
                    w.Laedt ? Stil.Akzent : Unterversorgt ? Stil.Orange : Color.Empty);
                kLiveI.Setzen("Strom", U > 0 ? P(Math.Abs(Pw) / U, "0.00") + " A" : "–", "aus Leistung ÷ Spannung", Stil.Text, Color.Empty);
                Color zf = zu <= 0 ? Stil.Text : zu < 3.45 ? Stil.Rot : zu < 3.6 ? Stil.Orange : Stil.Gruen;
                kLiveZ.Setzen("Je Zelle", zu > 0 ? P(zu, "0.000") + " V" : "–", zu <= 0 ? "" : zu < 3.45 ? "kritisch niedrig" : zu < 3.6 ? "niedrig" : "in Ordnung", zf, zf);
                if (maxLadeW > 0)
                    sb.AppendLine("Höchste Ladeleistung in den Akku seit Programmstart: " + P(maxLadeW, "0.0") + " W" +
                        (maxLadeW < 15 && w.Vollkap > 0 && w.Restkap < w.Vollkap * 0.7 ? "  – niedrig: schwaches Netzteil/Kabel?" :
                         maxLadeW < 15 ? "  (über 70 % lädt jeder Akku langsamer)" : ""));
            }
            sb.AppendLine();
            sb.AppendLine("EIGENE KAPAZITÄTSMESSUNG (Energiezählung im Akkubetrieb)");
            if (mess.RestStart < 0)
                sb.AppendLine("  Startet automatisch, sobald der Laptop vom Netz getrennt ist.");
            else
            {
                double gem = mess.GemeldeterVerbrauchWh;
                sb.AppendLine("  Seit " + mess.Start.ToString("HH:mm") + (mess.Laeuft ? " (läuft)" : " (beendet)") +
                              ":  selbst gezählt " + P(mess.EnergieWh, "0.00") + " Wh,  Akku meldet " + P(gem, "0.00") + " Wh weniger");
                double noetig = w.Vollkap > 0 ? w.Vollkap / 1000.0 * 0.05 : 2;
                double echt, faktor;
                if (Ergebnis(out echt, out faktor))
                {
                    sb.AppendLine("  Abweichung Akku-Elektronik:  " + P((faktor - 1) * 100, "+0.0;-0.0") + " %");
                    sb.AppendLine("  Hochgerechnete echte Kapazität: " + P(echt, "0.00") + " Wh" +
                        (Design > 0 ? "  =  " + P(100 * echt * 1000 / Design, "0.0") + " % Gesundheit" : ""));
                    sb.AppendLine("  (Je länger die Entladung, desto genauer – ideal: von voll bis ca. 20 %.)");
                }
                else
                    sb.AppendLine("  Noch zu wenig Entladung für ein Ergebnis: mindestens " + P(noetig, "0.0") + " Wh (5 %) nötig.");
            }
            if (fruehereMessungen.Count > 0)
            {
                sb.AppendLine("  Gespeicherte Messungen (neueste zuerst):");
                int ab = Math.Max(0, fruehereMessungen.Count - 3);
                for (int i = fruehereMessungen.Count - 1; i >= ab; i--)
                {
                    var t = fruehereMessungen[i].Split(';');
                    double e, g; DateTime d;
                    if (t.Length >= 4 && double.TryParse(t[2], NumberStyles.Float, CultureInfo.InvariantCulture, out e)
                        && double.TryParse(t[3], NumberStyles.Float, CultureInfo.InvariantCulture, out g))
                        sb.AppendLine("    " + (DateTime.TryParse(t[0], CultureInfo.InvariantCulture, DateTimeStyles.None, out d) ? d.ToString("dd.MM.yyyy HH:mm") : t[0]) +
                                      "   " + P(e, "0.0") + " Wh  =  " + P(g, "0") + " % Gesundheit" + Grob(t[1]));
                }
            }
            sb.AppendLine();
            sb.AppendLine("GRÖSSTE STROMFRESSER (Prozessorlast, letzte 10 s)");
            sb.Append(CpuFresser());
            sb.AppendLine();
            sb.AppendLine("INNENWIDERSTAND (aus Spannungseinbruch bei Lastwechseln, Akkubetrieb)");
            double r = mess.MedianWiderstand();
            TestCache();
            if (double.IsNaN(r) && !double.IsNaN(widerstandCache))
            {
                double rt = widerstandCache;
                string bewT = rt < 0.15 ? "niedrig – gut" : rt < 0.30 ? "erhöht – gealtert" : "hoch – Akku stark gealtert";
                sb.AppendLine("  ca. " + P(rt * 1000, "0") + " mΩ  (aus den Belastungstests)  →  " + bewT);
                sb.AppendLine("  Im Akkubetrieb misst das Tool zusätzlich bei jedem Lastwechsel mit.");
            }
            else if (double.IsNaN(r))
                sb.AppendLine("  Noch keine Lastwechsel erkannt. Tipp: im Akkubetrieb kurz etwas Rechenintensives starten.");
            else
            {
                string bew = r < 0.15 ? "niedrig – gut" : r < 0.30 ? "erhöht – gealtert" : "hoch – Akku stark gealtert";
                sb.AppendLine("  ca. " + P(r * 1000, "0") + " mΩ  (Median aus " + mess.Widerstaende.Count + " Lastwechseln)  →  " + bew);
                sb.AppendLine("  Grobe Orientierung für 3–4-Zellen-Laptopakkus. Die Akku-Elektronik glättet die");
                sb.AppendLine("  Messwerte, daher ist der Wert nur ein Schätzwert; mehr Lastwechsel = genauer.");
            }
            txtLive.Text = sb.ToString();
            diaLive.X = new List<double>(liveX); diaLive.Y = new List<double>(liveY); diaLive.Invalidate();
        }

        void VerlaufZeigen()
        {
            var sb = new StringBuilder();
            if (sd == null) { txtVerlauf.Text = "Windows-Akkubericht wird gelesen …"; return; }
            string kTrend = "–", kTrendU = "zu wenig Daten", k40 = "–", k30 = "–";
            Color kTrendF = Stil.Text;
            if (sd.Fehler != "") sb.AppendLine("Fehler beim Akkubericht: " + sd.Fehler);
            var v = new List<HistPunkt>(sd.Verlauf);
            // eigene Tageswerte ergaenzen (Windows loescht alte Verlaufsdaten irgendwann)
            var tage = new HashSet<DateTime>();
            foreach (var h in v) tage.Add(h.Datum.Date);
            foreach (var h in eigenerVerlauf) if (!tage.Contains(h.Datum.Date) && h.Datum.Date < DateTime.Today) v.Add(h);
            v.Sort(delegate (HistPunkt a, HistPunkt b) { return a.Datum.CompareTo(b.Datum); });
            if (w.Ok && w.Vollkap > 0) v.Add(new HistPunkt { Datum = DateTime.Now, Voll = w.Vollkap, Design = Design });
            var xs = new List<double>(); var ys = new List<double>();
            foreach (var h in v) { xs.Add(h.Datum.ToOADate()); ys.Add(h.Voll / 1000.0); }
            diaVerlauf.X = xs; diaVerlauf.Y = ys;
            diaVerlauf.Referenz = Design > 0 ? Design / 1000.0 : double.NaN;
            diaVerlauf.ReferenzText = "Kapazität ab Werk";
            diaVerlauf.Trend = false;

            if (v.Count >= 3)
            {
                sb.AppendLine("Aufzeichnung von " + v[0].Datum.ToString("dd.MM.yyyy") + " bis heute (" + v.Count + " Messpunkte)");
                sb.AppendLine("Kapazität damals: " + Wh(v[0].Voll) + "   →   heute: " + Wh(v[v.Count - 1].Voll));
                kVerlA.Setzen("Erste Messung", P(v[0].Voll / 1000.0, "0.0") + " Wh", "am " + v[0].Datum.ToString("dd.MM.yyyy") + (Design > 0 ? " (" + P(100.0 * v[0].Voll / Design, "0") + " %)" : ""), Stil.Text, Color.Empty);
                // lineare Regression ueber die letzten 180 Tage
                double grenze = DateTime.Now.AddDays(-180).ToOADate();
                double n = 0, sx = 0, sy = 0, sxx = 0, sxy = 0;
                for (int i = 0; i < xs.Count; i++)
                {
                    if (xs[i] < grenze) continue;
                    n++; sx += xs[i]; sy += ys[i]; sxx += xs[i] * xs[i]; sxy += xs[i] * ys[i];
                }
                double nen = n * sxx - sx * sx;
                if (n >= 3 && Math.Abs(nen) > 1e-9)
                {
                    double b = (n * sxy - sx * sy) / nen, a = (sy - b * sx) / n;
                    double proMonat = b * 30.44;
                    if (b < 0)
                    {
                        kTrend = "−" + P(-proMonat, "0.0") + " Wh"; kTrendU = "pro Monat" + (Design > 0 ? " (" + P(-proMonat * 100000 / Design, "0.0") + " %-Punkte)" : "");
                        kTrendF = -proMonat * 100000 / Math.Max(1, Design) > 2 ? Stil.Rot : Stil.Orange;
                        sb.AppendLine("Trend (letzte 6 Monate): " + P(-proMonat, "0.00") + " Wh Verlust pro Monat" +
                            (Design > 0 ? "  (" + P(-proMonat * 100000 / Design, "0.0") + " %-Punkte/Monat)" : ""));
                        if (Design > 0)
                        {
                            foreach (int ziel in new int[] { 40, 30 })
                            {
                                double zielWh = Design / 1000.0 * ziel / 100;
                                double xz = (zielWh - a) / b;
                                string wann = xz > DateTime.Now.ToOADate() ? DateTime.FromOADate(xz).ToString("MMM yyyy", de) : "erreicht";
                                if (ziel == 40) k40 = wann; else k30 = wann;
                                if (xz > DateTime.Now.ToOADate())
                                    sb.AppendLine("Prognose: " + ziel + " % Gesundheit etwa im " + DateTime.FromOADate(xz).ToString("MMMM yyyy", de));
                                else sb.AppendLine(ziel + " % Gesundheit bereits erreicht oder unterschritten.");
                            }
                            double ende = Math.Min((Design / 1000.0 * 0.3 - a) / b, DateTime.Now.AddDays(365).ToOADate());
                            diaVerlauf.Trend = true; diaVerlauf.TrendA = a; diaVerlauf.TrendB = b;
                            diaVerlauf.TrendBisX = Math.Max(ende, DateTime.Now.ToOADate());
                        }
                        // beschleunigt sich der Verschleiss? Trend der letzten 60 Tage vergleichen
                        double g2 = DateTime.Now.AddDays(-60).ToOADate(), m = 0, mx = 0, my = 0, mxx = 0, mxy = 0;
                        for (int i = 0; i < xs.Count; i++) { if (xs[i] < g2) continue; m++; mx += xs[i]; my += ys[i]; mxx += xs[i] * xs[i]; mxy += xs[i] * ys[i]; }
                        double nen2 = m * mxx - mx * mx;
                        if (m >= 4 && Math.Abs(nen2) > 1e-9)
                        {
                            double b2 = (m * mxy - mx * my) / nen2, pm2 = -b2 * 30.44;
                            if (b2 < 0 && pm2 > -proMonat * 1.4)
                            {
                                sb.AppendLine("Achtung: In den letzten 2 Monaten " + P(pm2, "0.0") + " Wh/Monat – der Verschleiß wird schneller,");
                                sb.AppendLine("die Prognose ist deshalb eher zu optimistisch.");
                                kTrendU = "pro Monat · zuletzt " + P(pm2, "0") + " Wh!"; kTrendF = Stil.Rot;
                            }
                        }
                        sb.AppendLine("(Prognose = gerade Linie durch die Messpunkte; rot gestrichelt im Diagramm)");
                    }
                    else sb.AppendLine("Trend (letzte 6 Monate): kein Kapazitätsverlust messbar.");
                }
            }
            else sb.AppendLine("Noch zu wenig Verlaufsdaten im Windows-Akkubericht.");
            if (v.Count < 3) kVerlA.Setzen("Erste Messung", "–", "", Stil.Text, Color.Empty);
            kVerlB.Setzen("Kapazitätsverlust", kTrend, kTrendU, kTrendF, kTrend == "–" ? Color.Empty : kTrendF);
            kVerl40.Setzen("40 % Gesundheit", k40, "Prognose (Trendlinie)", Stil.Text, Color.Empty);
            kVerl30.Setzen("30 % Gesundheit", k30, "Prognose (Trendlinie)", Stil.Text, Color.Empty);
            txtVerlauf.Text = sb.ToString();
            diaVerlauf.Invalidate();
        }

        void Loggen()
        {
            if (!w.Ok || (DateTime.Now - letztesLog).TotalSeconds < 10) return;
            letztesLog = DateTime.Now;
            try
            {
                bool neu = !File.Exists(logDatei);
                using (var sw = new StreamWriter(logDatei, true, Encoding.UTF8))
                {
                    if (neu) sw.WriteLine("Zeit;Ladestand_mWh;Voll_mWh;Design_mWh;Spannung_mV;Leistung_mW;Zustand");
                    sw.WriteLine(string.Join(";", new string[] {
                        w.Zeit.ToString("yyyy-MM-dd HH:mm:ss"), w.Restkap.ToString(), w.Vollkap.ToString(), Design.ToString(),
                        w.Spannung.ToString(), w.Leistung.ToString(), w.Laedt ? "Laden" : w.Entlaedt ? "Entladen" : "Ruhe" }));
                }
            }
            catch { }
        }

        // ------------------------------------------------------------ Start
        public static string Ordner()
        {
            string o = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "AkkuTool");
            Directory.CreateDirectory(o);
            return o;
        }

        public static void Run(string ps1, bool minimiert)
        {
            Ps1Pfad = ps1;
            // nur eine Instanz
            bool neu;
            var mutex = new Mutex(true, "AkkuTool_einzige_Instanz", out neu);
            var signal = new EventWaitHandle(false, EventResetMode.AutoReset, "AkkuTool_Fenster_zeigen");
            if (!neu)
            {
                // laufende Instanz bitten, ihr Fenster zu zeigen
                if (!minimiert) signal.Set();
                return;
            }
            // unerwartete Fehler protokollieren statt Absturz-Dialog
            try { Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException); } catch { }
            Application.ThreadException += delegate (object s, ThreadExceptionEventArgs e) { FehlerLoggen(e.Exception); };
            AppDomain.CurrentDomain.UnhandledException += delegate (object s, UnhandledExceptionEventArgs e) { FehlerLoggen(e.ExceptionObject as Exception); };
            DpiEinschalten();
            Application.EnableVisualStyles();
            var fenster = new Hauptfenster(Ordner(), minimiert);
            var wartend = new Thread(delegate ()
            {
                while (true)
                {
                    signal.WaitOne();
                    try { fenster.BeginInvoke((MethodInvoker)fenster.Zeigen); } catch { }
                }
            }) { IsBackground = true };
            wartend.Start();
            Application.Run(fenster);
            GC.KeepAlive(mutex); GC.KeepAlive(signal);
        }

        // Ohne Bedienung: Fenster aufbauen, Daten lesen, jede Registerkarte als PNG speichern
        public static void SelfTest(string pngBasis)
        {
            DpiEinschalten();
            Application.EnableVisualStyles();
            imSelbsttest = true;
            var f = new Hauptfenster(Ordner());
            f.ein.Design = "Hell"; f.DesignSetzen();
            f.StartPosition = FormStartPosition.Manual; f.Location = new Point(-4000, 0);
            f.ShowInTaskbar = false;
            f.Show();
            var t0 = DateTime.Now;
            while (!f.StammdatenFertig && (DateTime.Now - t0).TotalSeconds < 40) { Application.DoEvents(); Thread.Sleep(100); }
            for (int i = 0; i < 4; i++) { f.Aktualisieren(); Application.DoEvents(); Thread.Sleep(1500); }
            for (int i = 0; i < f.tabs.TabCount; i++)
            {
                f.tabs.SelectedIndex = i; Application.DoEvents(); f.Refresh();
                using (var bmp = new Bitmap(f.Width, f.Height))
                {
                    f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                    bmp.Save(pngBasis.Replace(".png", "_" + (i + 1) + ".png"), System.Drawing.Imaging.ImageFormat.Png);
                }
            }
            File.WriteAllText(pngBasis.Replace(".png", "_bericht.html"), f.BerichtHtml(), new UTF8Encoding(false));
            // dieselben Seiten im dunklen Design
            f.ein.Design = "Dunkel"; f.DesignSetzen();
            for (int i = 0; i < f.tabs.TabCount; i++)
            {
                f.tabs.SelectedIndex = i; Application.DoEvents();
                if (f.tabs.SelectedTab.Text == "Live & Messung") { Thread.Sleep(3500); f.SeiteZeigen(); Application.DoEvents(); }
                f.Refresh();
                using (var bmp = new Bitmap(f.Width, f.Height))
                {
                    f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                    bmp.Save(pngBasis.Replace(".png", "_d" + (i + 1) + ".png"), System.Drawing.Imaging.ImageFormat.Png);
                }
            }
            // grosses Fenster (wie maximiert auf 1920x1200) pruefen
            f.Size = new Size(1920, 1160); f.tabs.SelectedIndex = 0; Application.DoEvents(); f.SeiteZeigen(); Application.DoEvents(); f.Refresh();
            using (var bmp = new Bitmap(f.Width, f.Height))
            {
                f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                bmp.Save(pngBasis.Replace(".png", "_gross.png"), System.Drawing.Imaging.ImageFormat.Png);
            }
            // Info-Karten (dunkel, dann hell) pruefen
            int nr = 0;
            foreach (var paar in new object[][] { new object[] { f.kachelGesund, "Dunkel" }, new object[] { f.kBtC, "Hell" }, new object[] { f.kachelZeit, "Hell" } })
            {
                f.ein.Design = (string)paar[1]; f.DesignSetzen(); Application.DoEvents();
                ((Kachel)paar[0]).GetType().GetMethod("OnClick", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).Invoke(paar[0], new object[] { EventArgs.Empty });
                Application.DoEvents();
                using (var bmp = InfoKarte.OffenAlsBild()) if (bmp != null) bmp.Save(pngBasis.Replace(".png", "_info" + (++nr) + ".png"), System.Drawing.Imaging.ImageFormat.Png);
                InfoKarte.Schliessen(); Application.DoEvents(); Thread.Sleep(350);
            }
            f.beenden = true;
            f.Close();
        }
    }
}
