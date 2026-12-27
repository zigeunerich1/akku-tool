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

        static ManagementObject Erstes(string klasse)
        {
            try
            {
                using (var s = new ManagementObjectSearcher(@"root\wmi", "SELECT * FROM " + klasse))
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
            var fc = Erstes("BatteryFullChargedCapacity");
            if (fc != null) w.Vollkap = Num(fc["FullChargedCapacity"]);
            var cc = Erstes("BatteryCycleCount");
            if (cc != null) w.Zyklen = (int)Num(cc["CycleCount"]);
            return w;
        }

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

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);
            using (var tf = new Font("Segoe UI", 9.5f, FontStyle.Bold)) g.DrawString(Titel, tf, Brushes.Black, 6, 4);
            var r = new Rectangle(62, 28, Width - 62 - 18, Height - 28 - 26);
            if (r.Width < 50 || r.Height < 30) return;
            if (X.Count == 0) { g.DrawString("Noch keine Daten …", Font, Brushes.Gray, r.X + 10, r.Y + 10); return; }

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
            double pad = (y1 - y0) * 0.08; if (pad < 1e-6) pad = 1;
            y0 -= pad; y1 += pad;
            if (y0 < 0 && !NullLinie) y0 = Math.Max(y0, 0);

            Func<double, float> px = delegate (double v) { return (float)(r.X + (v - x0) / (x1 - x0) * r.Width); };
            Func<double, float> py = delegate (double v) { return (float)(r.Bottom - (v - y0) / (y1 - y0) * r.Height); };

            using (var grid = new Pen(Color.FromArgb(230, 230, 230)))
            {
                for (int i = 0; i <= 5; i++)
                {
                    double v = y0 + (y1 - y0) * i / 5;
                    float yy = py(v);
                    g.DrawLine(grid, r.X, yy, r.Right, yy);
                    string s = v.ToString("0.#") + " " + Einheit;
                    var sz = g.MeasureString(s, Font);
                    g.DrawString(s, Font, Brushes.DimGray, r.X - sz.Width - 2, yy - sz.Height / 2);
                }
                for (int i = 0; i <= 4; i++)
                {
                    double v = x0 + (x1 - x0) * i / 4;
                    float xx = px(v);
                    g.DrawLine(grid, xx, r.Y, xx, r.Bottom);
                    string s = XText(v);
                    var sz = g.MeasureString(s, Font);
                    float lx = Math.Min(Math.Max(xx - sz.Width / 2, r.X - 20), r.Right - sz.Width + 10);
                    g.DrawString(s, Font, Brushes.DimGray, lx, r.Bottom + 4);
                }
            }
            g.DrawRectangle(Pens.Silver, r);
            if (NullLinie) g.DrawLine(Pens.Gray, r.X, py(0), r.Right, py(0));
            if (!double.IsNaN(Referenz))
            {
                using (var p = new Pen(Color.FromArgb(22, 163, 74), 1.5f) { DashStyle = DashStyle.Dash })
                    g.DrawLine(p, r.X, py(Referenz), r.Right, py(Referenz));
                g.DrawString(ReferenzText, Font, new SolidBrush(Color.FromArgb(22, 163, 74)), r.X + 4, py(Referenz) - 16);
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
                using (var p = new Pen(Linie, 2f)) g.DrawLines(p, pts);
            }
            using (var b = new SolidBrush(Linie))
                for (int i = 0; i < X.Count; i++) if (X.Count < 80) g.FillEllipse(b, px(X[i]) - 2.5f, py(Y[i]) - 2.5f, 5, 5);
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
        public string BiosModus = "";       // zuletzt ausgelesene Dell-Ladekonfiguration
        public int BiosStart, BiosStop;
        public bool HinweisOben = true;  public int Obergrenze = 80;
        public bool HinweisUnten = true; public int Untergrenze = 20;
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
                    if (k == "BiosStart" && int.TryParse(v, out n)) BiosStart = n;
                    if (k == "BiosStop" && int.TryParse(v, out n)) BiosStop = n;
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
                    "BiosModus=" + BiosModus, "BiosStart=" + BiosStart, "BiosStop=" + BiosStop });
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
        Einstellungen ein;
        NotifyIcon tray;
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
            Text = "Akku-Tool – Akkuzustand selbst berechnet";
            Size = new Size(920, 760); MinimumSize = new Size(780, 600);
            Font = new Font("Segoe UI", 9.5f);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Path.Combine(Environment.SystemDirectory, "powercpl.dll")); } catch { }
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
                MessungSpeichern();
                // sauber beendet (auch beim Herunterfahren) -> spaetere Abstuerze nicht diesem Stand zuordnen
                try { File.WriteAllText(standDatei, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + ";0;0;0;0;Beendet"); } catch { }
                tray.Visible = false; tray.Dispose();
                if (trayHandle != IntPtr.Zero) DestroyIcon(trayHandle);
            };
            tray = new NotifyIcon { Visible = true, Text = "Akku-Tool" };
            var menu = new ContextMenuStrip();
            menu.Items.Add("Öffnen", null, delegate { Zeigen(); });
            menu.Items.Add("Beenden", null, delegate { beenden = true; Close(); });
            tray.ContextMenuStrip = menu;
            tray.DoubleClick += delegate { Zeigen(); };
            tray.BalloonTipClicked += delegate { Zeigen(); };

            tabs = new TabControl { Dock = DockStyle.Fill };
            var mono = new Font("Consolas", 10.5f);

            // Tab 1: Zustand
            var t1 = new TabPage("Zustand");
            balken = new Balken { Dock = DockStyle.Top, Height = 44, Padding = new Padding(10) };
            var p1 = new Panel { Dock = DockStyle.Top, Height = 54, Padding = new Padding(12, 10, 12, 0) };
            p1.Controls.Add(balken);
            txtZustand = new Label { Dock = DockStyle.Fill, Font = mono, Padding = new Padding(12, 8, 12, 8) };
            var such = new GroupBox { Text = "Akku im Internet suchen", Dock = DockStyle.Bottom, Height = 96, Padding = new Padding(10, 6, 10, 6) };
            var suchFlow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true };
            txtSuche = new TextBox { Width = 380, Margin = new Padding(3, 6, 6, 3) };
            txtSuche.TextChanged += delegate { sucheBearbeitet = txtSuche.Focused; };
            txtSuche.KeyDown += delegate (object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Googeln(""); } };
            suchFlow.Controls.Add(txtSuche);
            suchFlow.Controls.Add(Knopf("Google", delegate { Googeln(""); }));
            suchFlow.Controls.Add(Knopf("Ersatzakku – Preise", delegate { Googeln("shop"); }));
            suchFlow.Controls.Add(Knopf("Bilder (Stecker vergleichen)", delegate { Googeln("isch"); }));
            suchFlow.Controls.Add(Knopf("Einbau-Anleitung", delegate { Googeln("anleitung"); }));
            suchFlow.Controls.Add(Knopf("Zusammenfassung kopieren", delegate
            {
                try { Clipboard.SetText(txtZustand.Text); status.Text = "Zusammenfassung in die Zwischenablage kopiert."; } catch { }
            }));
            such.Controls.Add(suchFlow);
            t1.Controls.Add(txtZustand); t1.Controls.Add(p1); t1.Controls.Add(such);

            // Tab 2: Live & eigene Messung
            var t2 = new TabPage("Live & Messung");
            txtLive = new Label { Dock = DockStyle.Top, Height = 240, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            diaLive = new Diagramm { Dock = DockStyle.Fill, Titel = "Leistung (positiv = Entladen, negativ = Laden), letzte 20 Minuten", Einheit = "W", XUhrzeit = true, NullLinie = true, MinXSpanne = 20.0 / 1440 };
            var leiste2 = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, Padding = new Padding(8, 4, 8, 4) };
            var btnReset = new Button { Text = "Messung neu starten", AutoSize = true };
            btnReset.Click += delegate { mess.Zuruecksetzen(); Aktualisieren(); };
            var btnLog = new Button { Text = "Messprotokoll-Ordner öffnen", AutoSize = true };
            btnLog.Click += delegate { try { Process.Start("explorer.exe", "\"" + ordner + "\""); } catch { } };
            leiste2.Controls.Add(btnReset); leiste2.Controls.Add(btnLog);
            t2.Controls.Add(diaLive); t2.Controls.Add(txtLive); t2.Controls.Add(leiste2);

            // Tab 3: Verlauf
            var t3 = new TabPage("Verlauf & Prognose");
            txtVerlauf = new Label { Dock = DockStyle.Top, Height = 170, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            diaVerlauf = new Diagramm { Dock = DockStyle.Fill, Titel = "Volle Ladekapazität laut Windows-Akkubericht", Einheit = "Wh", XDatum = true };
            var leiste3 = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, Padding = new Padding(8, 4, 8, 4) };
            var btnNeu = new Button { Text = "Akkubericht neu einlesen", AutoSize = true };
            btnNeu.Click += delegate { StammdatenStarten(); };
            var btnHtml = new Button { Text = "Windows-Akkubericht (HTML) öffnen", AutoSize = true };
            btnHtml.Click += delegate { HtmlBericht(); };
            leiste3.Controls.Add(btnNeu); leiste3.Controls.Add(btnHtml);
            t3.Controls.Add(diaVerlauf); t3.Controls.Add(txtVerlauf); t3.Controls.Add(leiste3);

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
            f4.Controls.Add(Ueberschrift("Daten"));
            f4.Controls.Add(new Label { AutoSize = true, ForeColor = Color.DimGray, Text = "Alle Messwerte und Einstellungen liegen in:  " + ordner });
            t4.Controls.Add(f4);

            // Tab 5: Spruenge & Abschaltungen
            var t5 = new TabPage("Sprünge & Abschaltungen");
            txtSpruenge = new Label { Dock = DockStyle.Top, Height = 300, Font = mono, Padding = new Padding(12, 8, 12, 0) };
            lvSpruenge = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = true, Font = new Font("Segoe UI", 9.5f) };
            lvSpruenge.Columns.Add("Zeitpunkt", 120);
            lvSpruenge.Columns.Add("von", 50, HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("auf", 50, HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Spannung/Zelle vorher", 140, HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Last vorher", 80, HorizontalAlignment.Right);
            lvSpruenge.Columns.Add("Art", 300);
            lvSpruenge.Columns.Add("Quelle", 130);
            t5.Controls.Add(lvSpruenge); t5.Controls.Add(txtSpruenge);

            var t6 = BelastungstestSeite(mono);
            tabs.TabPages.Add(t1); tabs.TabPages.Add(t2); tabs.TabPages.Add(t6); tabs.TabPages.Add(t5); tabs.TabPages.Add(t3); tabs.TabPages.Add(t4);
            status = new Label { Dock = DockStyle.Bottom, Height = 24, ForeColor = Color.DimGray, Padding = new Padding(8, 4, 0, 0) };
            Controls.Add(tabs); Controls.Add(status);

            timer = new System.Windows.Forms.Timer { Interval = 2000 };
            timer.Tick += delegate { Aktualisieren(); };
            Load += delegate
            {
                string alt = letzterStand;
                var th = new Thread(delegate () { NotabschaltungPruefen(alt); }) { IsBackground = true };
                th.Start();
                StammdatenStarten(); Aktualisieren(); timer.Start();
                if (startMinimiert) BeginInvoke((MethodInvoker)delegate { Hide(); Opacity = 1; });
            };
        }

        public Hauptfenster(string ordner, bool minimiert) : this(ordner)
        {
            startMinimiert = minimiert;
            if (minimiert) { Opacity = 0; ShowInTaskbar = true; }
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
            cbModus = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 380, Margin = new Padding(3, 4, 8, 3) };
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
            btStart = new Button { Text = "▶ Test starten", AutoSize = true, Font = new Font("Segoe UI", 10f, FontStyle.Bold), Margin = new Padding(12, 2, 3, 3) };
            btStart.Click += delegate { if (bt == null) BtStarten(); else BtBeenden("Vom Benutzer abgebrochen"); };
            oben.Controls.Add(btCpu); oben.Controls.Add(btIntel); oben.Controls.Add(btNvidia); oben.SetFlowBreak(btNvidia, true);
            oben.Controls.Add(btKurz); oben.Controls.Add(btBis); oben.Controls.Add(btZiel);
            oben.Controls.Add(new Label { Text = "%", AutoSize = true, Margin = new Padding(2, 7, 3, 3) });
            oben.Controls.Add(btStart);
            if (!Akku.NvidiaVorhanden()) { btNvidia.Checked = false; btNvidia.Enabled = false; btNvidia.Text = "NVIDIA (nicht gefunden)"; }
            if (Lasterzeuger.Edge() == null) { btIntel.Enabled = btNvidia.Enabled = false; btIntel.Checked = btNvidia.Checked = false; }

            btText = new Label { Dock = DockStyle.Top, Height = 250, Font = mono, Padding = new Padding(12, 6, 12, 0) };
            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            btDiaU = new Diagramm { Dock = DockStyle.Fill, Titel = "Spannung pro Zelle (x = Sekunden)", Einheit = "V", Referenz = BtAbbruchV, ReferenzText = "Abbruchgrenze 3,30 V" };
            btDiaP = new Diagramm { Dock = DockStyle.Fill, Titel = "Leistung aus dem Akku (x = Sekunden)", Einheit = "W", Linie = Color.FromArgb(220, 38, 38) };
            grid.Controls.Add(btDiaU, 0, 0); grid.Controls.Add(btDiaP, 1, 0);
            t.Controls.Add(grid); t.Controls.Add(btText); t.Controls.Add(oben);
            btText.Text = BtEinleitung();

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
                   "des Netzteils und über den Knopf. GPU-Last läuft in kleinen Edge-Fenstern (WebGL).\n\n" +
                   "⚠ Bei deinem Akku kann der Laptop trotzdem ausgehen – vorher alles speichern!\n" +
                   "   Netzteil abziehen, dann „Test starten“.";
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
            btDiaU.X = xs; btDiaU.Y = yu; btDiaU.Invalidate();
            btDiaP.X = new List<double>(xs); btDiaP.Y = yp; btDiaP.Invalidate();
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
                "Akku fiel von " + P(s.Von, "0") + " % auf " + P(s.Bis, "0") + " %. Details: Registerkarte „Sprünge & Abschaltungen“.", ToolTipIcon.Warning);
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
            if (w.Ok && w.Spannung > 0)
                sb.AppendLine("Jetzt: " + P(w.Spannung / 1000.0, "0.00") + " V = " + P(w.Spannung / 1000.0 / z, "0.00") + " V pro Zelle (" + z + " Zellen in Reihe)" +
                    (double.IsNaN(minZellV) ? "" : "   •   tiefster Wert seit Start: " + P(minZellV, "0.00") + " V/Zelle"));
            sb.AppendLine("Überwachung aktiv: Sprünge im Betrieb, nach Ruhezustand und Notabschaltungen werden erkannt.");
            sb.AppendLine("Bei unter 3,45 V/Zelle trotz Restladung warnt das Tool: „Absturzgefahr – jetzt speichern!“");
            sb.AppendLine();
            if (l.Count == 0)
                sb.AppendLine("Bisher keine Sprünge oder Notabschaltungen erkannt.");
            else
            {
                double sv = 0; int nv = 0; foreach (var s in l) if (!double.IsNaN(s.Von)) { sv += s.Von; nv++; }
                sb.AppendLine("ERKANNT: " + l.Count + " Sprung/Sprünge" + (nv > 0 ? " – im Schnitt bei ca. " + P(sv / nv, "0") + " % Anzeige" : ""));
                sb.AppendLine();
                sb.AppendLine("WAS DAHINTER STECKT");
                sb.AppendLine("Ein gealterter Akku hat einen hohen Innenwiderstand: Unter Last bricht die Spannung ein.");
                sb.AppendLine("Fällt eine Zelle auf ca. 3,0 V, schaltet die Schutzelektronik ab – obwohl die Anzeige");
                sb.AppendLine("noch 50 % zeigt. Erst dann korrigiert die Akku-Elektronik auf 0 %.");
                sb.AppendLine();
                sb.AppendLine("WAS HILFT");
                sb.AppendLine("1. Dauerhaft nur ein neuer Akku (Registerkarte „Zustand“ → Ersatzakku suchen).");
                sb.AppendLine("2. Bis dahin: Im Akkubetrieb Energiemodus „Beste Energieeffizienz“, Rechenlast/Spiele nur am Netz.");
                sb.AppendLine("3. Akku kalibrieren: voll laden (Ladegrenze kurz aus), leer laufen lassen, wieder voll laden.");
                sb.AppendLine("   Hilft, wenn nur die Anzeige falsch rechnet – nicht gegen den Spannungseinbruch.");
            }
            txtSpruenge.Text = sb.ToString();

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
                    if (s.Art.StartsWith("Notabschaltung")) it.ForeColor = Color.FromArgb(185, 28, 28);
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

        static Label Ueberschrift(string t)
        {
            return new Label { Text = t, AutoSize = true, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), Margin = new Padding(0, 14, 3, 4) };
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
        void TrayAktualisieren(double proz)
        {
            string zahl = double.IsNaN(proz) ? "?" : ((int)Math.Round(proz)).ToString();
            Color farbe = w.Laedt ? Color.FromArgb(37, 99, 235) : (!double.IsNaN(proz) && proz <= ein.Untergrenze) ? Color.FromArgb(220, 38, 38) : Color.FromArgb(22, 163, 74);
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
            string tip = "Akku " + (double.IsNaN(proz) ? "?" : P(proz, "0")) + " %" + (w.Laedt ? " – lädt" : w.Entlaedt ? " – Akkubetrieb" : "");
            if (sd != null && Design > 0 && w.Vollkap > 0) tip += "\nGesundheit " + P(100.0 * w.Vollkap / Design, "0.0") + " %";
            tray.Text = tip.Length > 63 ? tip.Substring(0, 63) : tip;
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

        static Button Knopf(string text, EventHandler klick)
        {
            var b = new Button { Text = text, AutoSize = true, Margin = new Padding(3, 4, 3, 3) };
            b.Click += klick;
            return b;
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
            TrayAktualisieren(proz);
            Erinnerungen(proz);
            SpannungsWarnung(proz);
            if (!Visible) return;   // im Infobereich: nur messen, nicht zeichnen
            ZustandZeigen(); LiveZeigen(); VerlaufZeigen(); SpruengeZeigen();
            status.Text = (stammLaedt ? "Lese Windows-Akkubericht …   " : "") + "Aktualisiert " + DateTime.Now.ToString("HH:mm:ss") + "   •   Protokoll: " + logDatei;
        }

        long Design { get { return sd != null ? sd.Design : -1; } }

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
            string zust = w.Laedt ? "lädt" : w.Entlaedt ? "Akkubetrieb (entlädt)" : w.Netz ? "am Netz, lädt nicht (voll oder Ladestopp)" : "–";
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
                l.Add("Achtung: " + spr + " plötzliche(r) Ladestand-Sprung/Abschaltung erkannt (siehe „Sprünge & Abschaltungen“).\n  Im Akkubetrieb regelmäßig speichern.");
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
                l.Add("Ein neuer Akku hätte " + P((double)Design / w.Vollkap, "0.0") + "-mal so viel Laufzeit. Suche unten → „Ersatzakku – Preise“.\n  Auf gleiche Typnummer und Wh-Angabe achten, Original oder Markenhersteller bevorzugen.");
            if (!double.IsNaN(gesund) && gesund < 50 && sd.Chemie.ToUpperInvariant() == "LIP")
                l.Add("Bei stark gealterten Lithium-Polymer-Akkus auf Aufblähen achten: Touchpad hebt sich,\n  Gehäuse wölbt sich oder klemmt → dann sofort nicht mehr laden und Akku tauschen.");
            l.Add("Hitze vermeiden (nicht auf Bett/Sofa nutzen) und möglichst zwischen 20 % und 80 % halten.");
            return l;
        }

        void LiveZeigen()
        {
            var sb = new StringBuilder();
            if (w.Ok)
            {
                double U = w.Spannung / 1000.0, Pw = w.Leistung / 1000.0;
                sb.AppendLine("Spannung:   " + (w.Spannung > 0 ? P(U, "0.000") + " V" : "–") +
                              "      Leistung: " + P(Math.Abs(Pw), "0.00") + " W" +
                              "      Strom: " + (U > 0 ? P(Math.Abs(Pw) / U, "0.000") + " A" : "–") +
                              "   (" + (w.Laedt ? "Laden" : w.Entlaedt ? "Entladen" : "Ruhe") + ")");
                if (maxLadeW > 0)
                    sb.AppendLine("Höchste Ladeleistung in den Akku seit Programmstart: " + P(maxLadeW, "0.0") + " W" +
                        (maxLadeW < 15 ? "  – niedrig: schwaches Netzteil/Kabel oder Akku fast voll" : ""));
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
                sb.Append("  Gespeicherte Messungen:");
                int ab = Math.Max(0, fruehereMessungen.Count - 3);
                for (int i = fruehereMessungen.Count - 1; i >= ab; i--)
                {
                    var t = fruehereMessungen[i].Split(';');
                    double e, g;
                    if (t.Length >= 4 && double.TryParse(t[2], NumberStyles.Float, CultureInfo.InvariantCulture, out e)
                        && double.TryParse(t[3], NumberStyles.Float, CultureInfo.InvariantCulture, out g))
                        sb.Append("  " + t[0].Substring(0, 10) + ": " + P(e, "0.0") + " Wh (" + P(g, "0") + " %)");
                }
                sb.AppendLine();
            }
            sb.AppendLine();
            sb.AppendLine("INNENWIDERSTAND (aus Spannungseinbruch bei Lastwechseln, Akkubetrieb)");
            double r = mess.MedianWiderstand();
            if (double.IsNaN(r))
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
                        sb.AppendLine("Trend (letzte 6 Monate): " + P(-proMonat, "0.00") + " Wh Verlust pro Monat" +
                            (Design > 0 ? "  (" + P(-proMonat * 100000 / Design, "0.0") + " %-Punkte/Monat)" : ""));
                        if (Design > 0)
                        {
                            foreach (int ziel in new int[] { 40, 30 })
                            {
                                double zielWh = Design / 1000.0 * ziel / 100;
                                double xz = (zielWh - a) / b;
                                if (xz > DateTime.Now.ToOADate())
                                    sb.AppendLine("Prognose: " + ziel + " % Gesundheit etwa im " + DateTime.FromOADate(xz).ToString("MMMM yyyy", de));
                                else sb.AppendLine(ziel + " % Gesundheit bereits erreicht oder unterschritten.");
                            }
                            double ende = Math.Min((Design / 1000.0 * 0.3 - a) / b, DateTime.Now.AddDays(365).ToOADate());
                            diaVerlauf.Trend = true; diaVerlauf.TrendA = a; diaVerlauf.TrendB = b;
                            diaVerlauf.TrendBisX = Math.Max(ende, DateTime.Now.ToOADate());
                        }
                        sb.AppendLine("(Prognose = gerade Linie durch die Messpunkte; rot gestrichelt im Diagramm)");
                    }
                    else sb.AppendLine("Trend (letzte 6 Monate): kein Kapazitätsverlust messbar.");
                }
            }
            else sb.AppendLine("Noch zu wenig Verlaufsdaten im Windows-Akkubericht.");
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
            if (!neu) { MessageBox.Show("Das Akku-Tool läuft bereits – siehe Symbol im Infobereich neben der Uhr.", "Akku-Tool"); return; }
            Application.EnableVisualStyles();
            Application.Run(new Hauptfenster(Ordner(), minimiert));
            GC.KeepAlive(mutex);
        }

        // Ohne Bedienung: Fenster aufbauen, Daten lesen, jede Registerkarte als PNG speichern
        public static void SelfTest(string pngBasis)
        {
            Application.EnableVisualStyles();
            var f = new Hauptfenster(Ordner());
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
            f.beenden = true;
            f.Close();
        }
    }
}
