// ============================================================================
//  WorkDayTimer — легковесный обратный отсчёт рабочего дня для Windows.
//  Работает в трее. Зависимостей нет: только .NET Framework 4.x (встроен в
//  Windows 10/11). Сборка: запустите build.bat (использует системный csc.exe).
//
//  Возможности:
//   * ВКЛЮЧИТЬ — выбор длительности дня и старт отсчёта; можно ввести время
//     начала: прошлое время — уже отработанное время вычитается и пишется
//     в лог; будущее время — отложенный авто-старт;
//   * ВЫКЛЮЧИТЬ — полная остановка и сброс дня;
//   * ИЗМЕНИТЬ ВРЕМЯ — правка длительности дня или остатка без сброса;
//   * ПЕРЕЗАПУСТИТЬ — старт заново с последней длительностью;
//   * ПАУЗА / ПРОДОЛЖИТЬ;
//   * СМЕНА ДЕЯТЕЛЬНОСТИ — вопрос «что сейчас делаем?» + запись в лог;
//   * блокировка экрана -> авто-пауза, разблокировка -> авто-продолжение
//     и вопрос «что сейчас делаем?» (всё настраивается галочками);
//   * лог событий и интервалов с метками времени (CSV, %APPDATA%\WorkDayTimer),
//     сводка за сегодня по деятельностям.
//
//  Код совместим с C# 5 (компилятор csc.exe из .NET Framework 4.x).
// ============================================================================

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Media;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WorkDayTimer
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            bool createdNew;
            using (var mutex = new System.Threading.Mutex(true, "Local\\WorkDayTimer_SingleInstance", out createdNew))
            {
                if (!createdNew)
                {
                    MessageBox.Show(
                        "WorkDayTimer уже запущен — ищите значок в трее (возле часов).",
                        "WorkDayTimer", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new TrayAppContext());
            }
        }
    }

    internal static class NativeMethods
    {
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool DestroyIcon(IntPtr hIcon);
    }

    internal enum TimerState
    {
        Idle,        // день не начат
        Waiting,     // отложенный старт в назначенное время
        Running,     // идёт отсчёт
        Paused,      // пауза пользователем
        LockedPause, // авто-пауза при блокировке экрана
        Finished     // отсчёт завершён
    }

    // ------------------------------------------------------------------
    // Настройки (простой ini в %APPDATA%\WorkDayTimer\settings.ini)
    // ------------------------------------------------------------------
    internal sealed class Settings
    {
        public int LastDurationMinutes = 480; // 8 часов по умолчанию
        public bool PauseOnLock = true;
        public bool ResumeOnUnlock = true;
        public bool AskOnUnlock = true;
        public string LastActivity = "";

        private readonly string path;

        public Settings(string dir)
        {
            path = Path.Combine(dir, "settings.ini");
        }

        public void Load()
        {
            try
            {
                if (!File.Exists(path)) return;
                foreach (string raw in File.ReadAllLines(path, Encoding.UTF8))
                {
                    string line = raw.Trim();
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();
                    if (key == "LastDurationMinutes")
                    {
                        int v;
                        if (int.TryParse(val, out v) && v > 0 && v <= 24 * 60) LastDurationMinutes = v;
                    }
                    else if (key == "PauseOnLock") PauseOnLock = val == "1";
                    else if (key == "ResumeOnUnlock") ResumeOnUnlock = val == "1";
                    else if (key == "AskOnUnlock") AskOnUnlock = val == "1";
                    else if (key == "LastActivity") LastActivity = val;
                }
            }
            catch { /* повреждённые настройки — не критично */ }
        }

        public void Save()
        {
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("LastDurationMinutes=" + LastDurationMinutes.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("PauseOnLock=" + (PauseOnLock ? "1" : "0"));
                sb.AppendLine("ResumeOnUnlock=" + (ResumeOnUnlock ? "1" : "0"));
                sb.AppendLine("AskOnUnlock=" + (AskOnUnlock ? "1" : "0"));
                sb.AppendLine("LastActivity=" + LastActivity);
                File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
            }
            catch { }
        }
    }

    // ------------------------------------------------------------------
    // Лог: log.csv (события) и segments.csv (интервалы деятельности).
    // Разделитель «;», UTF-8 с BOM — корректно открывается в Excel.
    // ------------------------------------------------------------------
    internal sealed class Logger
    {
        private static readonly Encoding Utf8Bom = new UTF8Encoding(true);
        private readonly string dir;

        public string LogPath { get { return Path.Combine(dir, "log.csv"); } }
        public string SegmentsPath { get { return Path.Combine(dir, "segments.csv"); } }
        public string DirectoryPath { get { return dir; } }

        public Logger(string dir)
        {
            this.dir = dir;
            System.IO.Directory.CreateDirectory(dir);
            if (!File.Exists(LogPath))
                File.AppendAllText(LogPath, "timestamp;event;activity;remaining_seconds" + Environment.NewLine, Utf8Bom);
            if (!File.Exists(SegmentsPath))
                File.AppendAllText(SegmentsPath, "date;start;end;seconds;activity" + Environment.NewLine, Utf8Bom);
        }

        private static string Q(string s)
        {
            return "\"" + (s ?? "").Replace("\"", "\"\"") + "\"";
        }

        public void Event(string name, string activity, int remainingSeconds)
        {
            EventAt(DateTime.Now, name, activity, remainingSeconds);
        }

        // Событие с явной меткой времени (например, старт «задним числом»).
        public void EventAt(DateTime stamp, string name, string activity, int remainingSeconds)
        {
            try
            {
                string line =
                    Q(stamp.ToString("yyyy-MM-dd HH:mm:ss")) + ";" +
                    Q(name) + ";" +
                    Q(activity) + ";" +
                    remainingSeconds.ToString(CultureInfo.InvariantCulture);
                File.AppendAllText(LogPath, line + Environment.NewLine, Utf8Bom);
            }
            catch { }
        }

        public void Segment(DateTime start, DateTime end, string activity)
        {
            try
            {
                int secs = (int)Math.Round((end - start).TotalSeconds);
                if (secs <= 0) return;
                string line =
                    Q(start.ToString("yyyy-MM-dd")) + ";" +
                    Q(start.ToString("yyyy-MM-dd HH:mm:ss")) + ";" +
                    Q(end.ToString("yyyy-MM-dd HH:mm:ss")) + ";" +
                    secs.ToString(CultureInfo.InvariantCulture) + ";" +
                    Q(activity);
                File.AppendAllText(SegmentsPath, line + Environment.NewLine, Utf8Bom);
            }
            catch { }
        }

        // Разбор строки CSV с учётом кавычек (активность может содержать «;»).
        public static List<string> SplitCsv(string line)
        {
            var result = new List<string>();
            var cur = new StringBuilder();
            bool inQuotes = false;
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"') { cur.Append('"'); i++; }
                        else inQuotes = false;
                    }
                    else cur.Append(c);
                }
                else
                {
                    if (c == '"') inQuotes = true;
                    else if (c == ';') { result.Add(cur.ToString()); cur.Length = 0; }
                    else cur.Append(c);
                }
            }
            result.Add(cur.ToString());
            return result;
        }
    }

    // ------------------------------------------------------------------
    // Диалог выбора длительности рабочего дня и времени начала отсчёта
    // ------------------------------------------------------------------
    internal sealed class DurationDialog : Form
    {
        private readonly NumericUpDown hours;
        private readonly NumericUpDown minutes;
        private readonly DateTimePicker startPicker;

        public int TotalMinutes
        {
            get { return (int)hours.Value * 60 + (int)minutes.Value; }
        }

        // Время начала отсчёта сегодня (часы:минуты из поля ввода).
        public DateTime StartTime
        {
            get
            {
                DateTime t = startPicker.Value;
                return DateTime.Today.AddHours(t.Hour).AddMinutes(t.Minute);
            }
        }

        public DurationDialog(int lastMinutes)
        {
            Text = "Рабочий день";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(324, 208);
            ShowInTaskbar = false;
            TopMost = true;

            var lbl = new Label();
            lbl.Text = "Продолжительность рабочего дня:";
            lbl.SetBounds(12, 12, 300, 20);
            Controls.Add(lbl);

            int[] presets = new int[] { 4, 5, 6, 8, 12 };
            for (int i = 0; i < presets.Length; i++)
            {
                int h = presets[i];
                var b = new Button();
                b.Text = h.ToString(CultureInfo.InvariantCulture) + " ч";
                b.SetBounds(12 + i * 60, 38, 56, 28);
                b.Click += delegate { hours.Value = h; minutes.Value = 0; };
                Controls.Add(b);
            }

            hours = new NumericUpDown();
            hours.SetBounds(12, 82, 60, 24);
            hours.Minimum = 0;
            hours.Maximum = 24;
            hours.Value = Math.Min(24, lastMinutes / 60);
            Controls.Add(hours);

            var lblH = new Label();
            lblH.Text = "ч";
            lblH.SetBounds(76, 85, 24, 20);
            Controls.Add(lblH);

            minutes = new NumericUpDown();
            minutes.SetBounds(112, 82, 60, 24);
            minutes.Minimum = 0;
            minutes.Maximum = 59;
            minutes.Increment = 5;
            minutes.Value = lastMinutes % 60;
            Controls.Add(minutes);

            var lblM = new Label();
            lblM.Text = "мин";
            lblM.SetBounds(176, 85, 40, 20);
            Controls.Add(lblM);

            var lblStart = new Label();
            lblStart.Text = "Начало:";
            lblStart.SetBounds(12, 121, 52, 20);
            Controls.Add(lblStart);

            startPicker = new DateTimePicker();
            startPicker.Format = DateTimePickerFormat.Custom;
            startPicker.CustomFormat = "HH:mm";
            startPicker.ShowUpDown = true;
            startPicker.SetBounds(66, 118, 76, 24);
            startPicker.Value = DateTime.Now;
            Controls.Add(startPicker);

            var btnNow = new Button();
            btnNow.Text = "Сейчас";
            btnNow.SetBounds(150, 116, 70, 27);
            btnNow.Click += delegate { startPicker.Value = DateTime.Now; };
            Controls.Add(btnNow);

            var lblHint = new Label();
            lblHint.Text = "";
            lblHint.SetBounds(226, 112, 90, 34);
            lblHint.ForeColor = Color.DimGray;
            lblHint.Text = "прошлое — учтём,\nбудущее — ждём";
            Controls.Add(lblHint);

            var ok = new Button();
            ok.Text = "Начать отсчёт";
            ok.SetBounds(12, 160, 145, 34);
            ok.Click += delegate
            {
                if (TotalMinutes < 1)
                {
                    MessageBox.Show(this, "Укажите длительность больше нуля.",
                        "WorkDayTimer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                DialogResult = DialogResult.OK;
            };
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "Отмена";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.SetBounds(167, 160, 145, 34);
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }
    }

    // ------------------------------------------------------------------
    // Диалог «Что сейчас делаем?» (при старте, разблокировке и смене)
    // ------------------------------------------------------------------
    internal sealed class ActivityDialog : Form
    {
        private readonly TextBox input;

        public string Activity
        {
            get { return input.Text.Trim(); }
        }

        public ActivityDialog(string title, string previous)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(384, 134);
            ShowInTaskbar = false;
            TopMost = true;

            var lbl = new Label();
            lbl.Text = "Что сейчас делаем?";
            lbl.SetBounds(12, 12, 360, 20);
            Controls.Add(lbl);

            input = new TextBox();
            input.SetBounds(12, 36, 360, 24);
            input.Text = previous ?? "";
            Controls.Add(input);

            var ok = new Button();
            ok.Text = "ОК";
            ok.SetBounds(12, 82, 175, 34);
            ok.Click += delegate { DialogResult = DialogResult.OK; };
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "Оставить прежнюю";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.SetBounds(197, 82, 175, 34);
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;

            Shown += delegate { input.Focus(); input.SelectAll(); Activate(); };
        }
    }

    // ------------------------------------------------------------------
    // Диалог правки времени: длительность дня или остаток (без сброса)
    // ------------------------------------------------------------------
    internal sealed class EditTimeDialog : Form
    {
        private readonly RadioButton rbDuration;
        private readonly RadioButton rbRemaining;
        private readonly NumericUpDown durHours;
        private readonly NumericUpDown durMinutes;
        private readonly NumericUpDown remHours;
        private readonly NumericUpDown remMinutes;

        public bool EditDuration { get { return rbDuration.Checked; } }

        public int ValueMinutes
        {
            get
            {
                return EditDuration
                    ? (int)durHours.Value * 60 + (int)durMinutes.Value
                    : (int)remHours.Value * 60 + (int)remMinutes.Value;
            }
        }

        public EditTimeDialog(int totalSeconds, int remainingSeconds)
        {
            Text = "Изменить время отсчёта";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(340, 214);
            ShowInTaskbar = false;
            TopMost = true;

            rbDuration = new RadioButton();
            rbDuration.Text = "Длительность дня (например, короткий день):";
            rbDuration.SetBounds(12, 12, 316, 20);
            rbDuration.Checked = true;
            Controls.Add(rbDuration);

            durHours = MakeNum(30, 36, totalSeconds / 3600, 24, "ч");
            durMinutes = MakeNum(126, 36, (totalSeconds % 3600) / 60, 59, "мин");

            rbRemaining = new RadioButton();
            rbRemaining.Text = "Оставшееся время:";
            rbRemaining.SetBounds(12, 74, 316, 20);
            Controls.Add(rbRemaining);

            remHours = MakeNum(30, 98, remainingSeconds / 3600, 24, "ч");
            remMinutes = MakeNum(126, 98, (remainingSeconds % 3600) / 60, 59, "мин");

            rbDuration.CheckedChanged += delegate { UpdateEnabled(); };
            rbRemaining.CheckedChanged += delegate { UpdateEnabled(); };
            UpdateEnabled();

            var hint = new Label();
            hint.Text = "Отработанное время и лог сохраняются.";
            hint.ForeColor = Color.DimGray;
            hint.SetBounds(12, 134, 316, 20);
            Controls.Add(hint);

            var ok = new Button();
            ok.Text = "Применить";
            ok.SetBounds(12, 164, 150, 34);
            ok.Click += delegate
            {
                if (EditDuration && ValueMinutes < 1)
                {
                    MessageBox.Show(this, "Длительность должна быть больше нуля.",
                        "WorkDayTimer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                DialogResult = DialogResult.OK;
            };
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "Отмена";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.SetBounds(178, 164, 150, 34);
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }

        private NumericUpDown MakeNum(int x, int y, int value, int max, string unit)
        {
            var n = new NumericUpDown();
            n.SetBounds(x, y, 60, 24);
            n.Minimum = 0;
            n.Maximum = max;
            if (unit == "мин") n.Increment = 5;
            n.Value = Math.Max(0, Math.Min(max, value));
            Controls.Add(n);
            var lbl = new Label();
            lbl.Text = unit;
            lbl.SetBounds(x + 64, y + 3, 36, 20);
            Controls.Add(lbl);
            return n;
        }

        private void UpdateEnabled()
        {
            durHours.Enabled = rbDuration.Checked;
            durMinutes.Enabled = rbDuration.Checked;
            remHours.Enabled = !rbDuration.Checked;
            remMinutes.Enabled = !rbDuration.Checked;
        }
    }

    // ------------------------------------------------------------------
    // Главное окно: табло + кнопки + настройки
    // ------------------------------------------------------------------
    internal sealed class MainForm : Form
    {
        private readonly TrayAppContext app;
        private readonly Label lblTime;
        private readonly Label lblState;
        private readonly Label lblActivity;
        private readonly Button btnStart;
        private readonly Button btnStop;
        private readonly Button btnRestart;
        private readonly Button btnPause;
        private readonly Button btnResume;
        private readonly Button btnChange;
        private readonly Button btnEdit;
        private readonly CheckBox chkLock;
        private readonly CheckBox chkUnlock;
        private readonly CheckBox chkAsk;

        public MainForm(TrayAppContext app)
        {
            this.app = app;
            Text = "WorkDayTimer — отсчёт рабочего дня";
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(360, 424);
            Icon = SystemIcons.Application;

            lblTime = new Label();
            lblTime.Font = new Font("Consolas", 30F, FontStyle.Bold);
            lblTime.TextAlign = ContentAlignment.MiddleCenter;
            lblTime.SetBounds(12, 10, 336, 52);
            Controls.Add(lblTime);

            lblState = new Label();
            lblState.TextAlign = ContentAlignment.MiddleCenter;
            lblState.SetBounds(12, 64, 336, 20);
            Controls.Add(lblState);

            lblActivity = new Label();
            lblActivity.TextAlign = ContentAlignment.MiddleCenter;
            lblActivity.ForeColor = Color.DimGray;
            lblActivity.AutoEllipsis = true;
            lblActivity.SetBounds(12, 86, 336, 20);
            Controls.Add(lblActivity);

            btnStart = MakeButton("ВКЛЮЧИТЬ", 12, 116, 164, 36);
            btnStop = MakeButton("ВЫКЛЮЧИТЬ", 184, 116, 164, 36);
            btnPause = MakeButton("ПАУЗА", 12, 160, 164, 36);
            btnResume = MakeButton("ПРОДОЛЖИТЬ", 184, 160, 164, 36);
            btnRestart = MakeButton("ПЕРЕЗАПУСТИТЬ", 12, 204, 164, 36);
            btnChange = MakeButton("СМЕНА ДЕЯТЕЛЬНОСТИ", 184, 204, 164, 36);
            btnEdit = MakeButton("ИЗМЕНИТЬ ВРЕМЯ", 12, 248, 336, 36);
            btnStop.ForeColor = Color.Firebrick;

            btnStart.Click += delegate { app.StartDay(); };
            btnStop.Click += delegate { app.Stop(); };
            btnRestart.Click += delegate { app.RestartDay(); };
            btnPause.Click += delegate { app.Pause(); };
            btnResume.Click += delegate { app.Resume(); };
            btnChange.Click += delegate { app.ChangeActivity(); };
            btnEdit.Click += delegate { app.EditTime(); };

            chkLock = MakeCheck("Останавливать отсчёт при блокировке экрана", 296);
            chkUnlock = MakeCheck("Возобновлять отсчёт при разблокировке", 320);
            chkAsk = MakeCheck("Спрашивать «что делаем» при разблокировке", 344);

            chkLock.Checked = app.Settings.PauseOnLock;
            chkUnlock.Checked = app.Settings.ResumeOnUnlock;
            chkAsk.Checked = app.Settings.AskOnUnlock;

            chkLock.CheckedChanged += delegate
            {
                app.Settings.PauseOnLock = chkLock.Checked;
                app.Settings.Save();
            };
            chkUnlock.CheckedChanged += delegate
            {
                app.Settings.ResumeOnUnlock = chkUnlock.Checked;
                app.Settings.Save();
            };
            chkAsk.CheckedChanged += delegate
            {
                app.Settings.AskOnUnlock = chkAsk.Checked;
                app.Settings.Save();
            };

            var btnLog = MakeButton("Открыть лог", 12, 378, 164, 30);
            var btnSummary = MakeButton("Сводка за сегодня", 184, 378, 164, 30);
            btnLog.Click += delegate { app.OpenLog(); };
            btnSummary.Click += delegate { app.ShowSummary(); };
        }

        private Button MakeButton(string text, int x, int y, int w, int h)
        {
            var b = new Button();
            b.Text = text;
            b.AutoEllipsis = true;
            b.SetBounds(x, y, w, h);
            Controls.Add(b);
            return b;
        }

        private CheckBox MakeCheck(string text, int y)
        {
            var c = new CheckBox();
            c.Text = text;
            c.SetBounds(12, y, 336, 20);
            Controls.Add(c);
            return c;
        }

        public void RefreshView()
        {
            lblTime.Text = TrayAppContext.FormatHms(app.RemainingSeconds);

            string stateText;
            Color color;
            switch (app.State)
            {
                case TimerState.Waiting:
                    stateText = "Отложенный старт в " + app.WaitUntil.ToString("HH:mm");
                    color = Color.FromArgb(29, 78, 216);
                    break;
                case TimerState.Running:
                    stateText = "Идёт отсчёт";
                    color = Color.FromArgb(21, 128, 61);
                    break;
                case TimerState.Paused:
                    stateText = "Пауза";
                    color = Color.FromArgb(180, 83, 9);
                    break;
                case TimerState.LockedPause:
                    stateText = "Пауза (экран заблокирован)";
                    color = Color.FromArgb(180, 83, 9);
                    break;
                case TimerState.Finished:
                    stateText = "Рабочий день завершён!";
                    color = Color.FromArgb(29, 78, 216);
                    break;
                default:
                    stateText = "Готов к старту";
                    color = Color.DimGray;
                    break;
            }
            lblState.Text = stateText;
            lblState.ForeColor = color;
            lblActivity.Text = app.Activity.Length > 0 ? app.Activity : "Деятельность не задана";

            btnStart.Enabled = true;
            btnStop.Enabled = app.State != TimerState.Idle;
            btnRestart.Enabled = app.Settings.LastDurationMinutes > 0;
            btnPause.Enabled = app.State == TimerState.Running;
            btnResume.Enabled = app.State == TimerState.Paused || app.State == TimerState.LockedPause;
            btnChange.Enabled = app.State == TimerState.Running
                || app.State == TimerState.Paused
                || app.State == TimerState.LockedPause
                || app.State == TimerState.Waiting;
            btnEdit.Enabled = app.State != TimerState.Idle && app.State != TimerState.Finished;

            if (chkLock.Checked != app.Settings.PauseOnLock) chkLock.Checked = app.Settings.PauseOnLock;
            if (chkUnlock.Checked != app.Settings.ResumeOnUnlock) chkUnlock.Checked = app.Settings.ResumeOnUnlock;
            if (chkAsk.Checked != app.Settings.AskOnUnlock) chkAsk.Checked = app.Settings.AskOnUnlock;
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!app.Exiting && e.CloseReason == CloseReason.UserClosing)
            {
                // Крестик прячет окно в трей, приложение продолжает работать.
                e.Cancel = true;
                Hide();
                app.NotifyMinimized();
            }
            else if (!app.Exiting && e.CloseReason == CloseReason.WindowsShutDown)
            {
                app.FlushOnShutdown();
            }
            base.OnFormClosing(e);
        }
    }

    // ------------------------------------------------------------------
    // Ядро приложения: трей, состояния, отсчёт, реакция на блокировку
    // ------------------------------------------------------------------
    internal sealed class TrayAppContext : ApplicationContext
    {
        private readonly Settings settings;
        private readonly Logger log;
        private readonly MainForm form;
        private readonly NotifyIcon tray;
        private readonly System.Windows.Forms.Timer tick;

        private ToolStripMenuItem miStop;
        private ToolStripMenuItem miRestart;
        private ToolStripMenuItem miPause;
        private ToolStripMenuItem miResume;
        private ToolStripMenuItem miChange;
        private ToolStripMenuItem miEdit;

        private TimerState state = TimerState.Idle;
        private int remaining;   // оставшиеся секунды
        private int total;       // полная длительность дня в секундах
        private DateTime waitUntil; // момент отложенного старта
        private string activity = "";
        private DateTime segStart;
        private bool segOpen;
        private DateTime lastTickUtc;

        private Icon trayIcon;
        private IntPtr trayIconHandle = IntPtr.Zero;
        private int lastIconPercent = -1;
        private bool minimizedHintShown;

        public bool Exiting { get; private set; }
        public Settings Settings { get { return settings; } }
        public TimerState State { get { return state; } }
        public int RemainingSeconds { get { return remaining; } }
        public DateTime WaitUntil { get { return waitUntil; } }
        public string Activity { get { return activity; } }

        public TrayAppContext()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "WorkDayTimer");
            settings = new Settings(dir);
            settings.Load();
            log = new Logger(dir);
            activity = settings.LastActivity;
            remaining = settings.LastDurationMinutes * 60;
            total = remaining;

            form = new MainForm(this);
            MainForm = form;
            IntPtr forced = form.Handle; // создаём handle заранее для Invoke

            tray = new NotifyIcon();
            tray.Text = "WorkDayTimer";
            tray.ContextMenuStrip = BuildMenu();
            tray.DoubleClick += delegate { ShowWindow(); };
            tray.Visible = true;

            tick = new System.Windows.Forms.Timer();
            tick.Interval = 1000;
            tick.Tick += delegate { OnTick(); };
            tick.Start();

            SystemEvents.SessionSwitch += OnSessionSwitch;

            RefreshAll();
            form.Show();
        }

        public static string FormatHms(int seconds)
        {
            if (seconds < 0) seconds = 0;
            int h = seconds / 3600;
            int m = (seconds % 3600) / 60;
            int s = seconds % 60;
            return string.Format(CultureInfo.InvariantCulture, "{0:D2}:{1:D2}:{2:D2}", h, m, s);
        }

        // ---------------- меню трея ----------------

        private ContextMenuStrip BuildMenu()
        {
            var menu = new ContextMenuStrip();

            var open = new ToolStripMenuItem("Открыть окно");
            open.Font = new Font(open.Font, FontStyle.Bold);
            open.Click += delegate { ShowWindow(); };
            menu.Items.Add(open);
            menu.Items.Add(new ToolStripSeparator());

            var miStart = new ToolStripMenuItem("ВКЛЮЧИТЬ...");
            miStart.Click += delegate { StartDay(); };
            menu.Items.Add(miStart);

            miStop = new ToolStripMenuItem("ВЫКЛЮЧИТЬ");
            miStop.Click += delegate { Stop(); };
            menu.Items.Add(miStop);

            miRestart = new ToolStripMenuItem("ПЕРЕЗАПУСТИТЬ (последние настройки)");
            miRestart.Click += delegate { RestartDay(); };
            menu.Items.Add(miRestart);

            miPause = new ToolStripMenuItem("ПАУЗА");
            miPause.Click += delegate { Pause(); };
            menu.Items.Add(miPause);

            miResume = new ToolStripMenuItem("ПРОДОЛЖИТЬ");
            miResume.Click += delegate { Resume(); };
            menu.Items.Add(miResume);

            miChange = new ToolStripMenuItem("СМЕНА ДЕЯТЕЛЬНОСТИ...");
            miChange.Click += delegate { ChangeActivity(); };
            menu.Items.Add(miChange);

            miEdit = new ToolStripMenuItem("ИЗМЕНИТЬ ВРЕМЯ...");
            miEdit.Click += delegate { EditTime(); };
            menu.Items.Add(miEdit);
            menu.Items.Add(new ToolStripSeparator());

            var miLog = new ToolStripMenuItem("Открыть лог");
            miLog.Click += delegate { OpenLog(); };
            menu.Items.Add(miLog);

            var miSummary = new ToolStripMenuItem("Сводка за сегодня");
            miSummary.Click += delegate { ShowSummary(); };
            menu.Items.Add(miSummary);
            menu.Items.Add(new ToolStripSeparator());

            var miExit = new ToolStripMenuItem("Выход");
            miExit.Click += delegate { ExitApp(); };
            menu.Items.Add(miExit);

            return menu;
        }

        private void ShowWindow()
        {
            form.Show();
            form.WindowState = FormWindowState.Normal;
            form.Activate();
        }

        public void NotifyMinimized()
        {
            if (minimizedHintShown) return;
            minimizedHintShown = true;
            tray.ShowBalloonTip(5000, "WorkDayTimer",
                "Приложение работает в трее. Двойной клик по значку — открыть окно.",
                ToolTipIcon.Info);
        }

        // ---------------- действия кнопок ----------------

        public void StartDay()
        {
            int minutes;
            DateTime startTime;
            using (var d = new DurationDialog(settings.LastDurationMinutes))
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                minutes = d.TotalMinutes;
                startTime = d.StartTime;
            }
            settings.LastDurationMinutes = minutes;
            BeginDay(minutes, "START", startTime);
        }

        public void Stop()
        {
            if (state == TimerState.Idle) return;
            FlushSegment();
            log.Event("STOP", activity, remaining);
            state = TimerState.Idle;
            total = settings.LastDurationMinutes * 60;
            remaining = total;
            RefreshAll();
        }

        public void RestartDay()
        {
            if (settings.LastDurationMinutes <= 0) { StartDay(); return; }
            BeginDay(settings.LastDurationMinutes, "RESTART", DateTime.Now);
        }

        private void BeginDay(int minutes, string evt, DateTime startTime)
        {
            string a = AskActivity("Что сейчас делаем?");
            FlushSegment(); // прежний интервал закрываем со СТАРОЙ деятельностью
            if (a != null) activity = a;
            if (activity.Length == 0) activity = "Работа";

            total = minutes * 60;
            settings.LastActivity = activity;
            settings.Save();

            DateTime now = DateTime.Now;

            // Будущее время — отложенный старт.
            if (startTime > now)
            {
                waitUntil = startTime;
                remaining = total;
                state = TimerState.Waiting;
                log.Event("SCHEDULED", activity, remaining);
                RefreshAll();
                return;
            }

            // Прошлое время — учитываем уже отработанное.
            int elapsed = (int)(now - startTime).TotalSeconds;
            if (elapsed > 0) log.Segment(startTime, now, activity);
            log.EventAt(startTime, evt, activity, total);

            remaining = total - elapsed;
            if (remaining <= 0)
            {
                // По введённому времени рабочий день уже закончился.
                remaining = 0;
                FinishDay();
            }
            else
            {
                state = TimerState.Running;
                StartSegment();
            }
            RefreshAll();
        }

        public void Pause()
        {
            if (state != TimerState.Running) return;
            FlushSegment();
            state = TimerState.Paused;
            log.Event("PAUSE", activity, remaining);
            RefreshAll();
        }

        public void Resume()
        {
            if (state != TimerState.Paused && state != TimerState.LockedPause) return;
            state = TimerState.Running;
            StartSegment();
            log.Event("RESUME", activity, remaining);
            RefreshAll();
        }

        public void ChangeActivity()
        {
            if (state != TimerState.Running && state != TimerState.Paused
                && state != TimerState.LockedPause && state != TimerState.Waiting) return;
            string a = AskActivity("Смена деятельности — что теперь делаем?");
            if (a == null) return;

            FlushSegment();
            activity = a;
            settings.LastActivity = a;
            settings.Save();
            log.Event("CHANGE_ACTIVITY", activity, remaining);
            if (state == TimerState.Running) StartSegment();
            RefreshAll();
        }

        public void EditTime()
        {
            if (state == TimerState.Idle || state == TimerState.Finished) return;
            int worked = total - remaining; // уже отсчитанные секунды
            bool editDuration;
            int valueMinutes;
            using (var d = new EditTimeDialog(total, remaining))
            {
                if (d.ShowDialog() != DialogResult.OK) return;
                editDuration = d.EditDuration;
                valueMinutes = d.ValueMinutes;
            }
            if (editDuration)
            {
                // короткий день: меняем длительность, остаток пересчитывается
                total = valueMinutes * 60;
                remaining = total - worked;
                settings.LastDurationMinutes = valueMinutes;
                settings.Save();
                log.Event("EDIT_DURATION", activity, Math.Max(0, remaining));
            }
            else
            {
                // правка остатка напрямую
                remaining = valueMinutes * 60;
                total = worked + remaining;
                log.Event("EDIT_REMAINING", activity, remaining);
            }
            if (remaining <= 0)
            {
                remaining = 0;
                FinishDay();
            }
            RefreshAll();
        }

        private string AskActivity(string title)
        {
            using (var d = new ActivityDialog(title, activity))
            {
                if (d.ShowDialog() == DialogResult.OK && d.Activity.Length > 0)
                    return d.Activity;
            }
            return null;
        }

        // ---------------- отсчёт ----------------

        private void OnTick()
        {
            if (state == TimerState.Waiting)
            {
                if (DateTime.Now >= waitUntil)
                {
                    state = TimerState.Running;
                    StartSegment();
                    log.EventAt(waitUntil, "START", activity, remaining);
                    RefreshAll();
                }
                return;
            }
            if (state != TimerState.Running) return;
            DateTime now = DateTime.UtcNow;
            int elapsed = (int)((now - lastTickUtc).TotalSeconds);
            if (elapsed <= 0) return;
            lastTickUtc = lastTickUtc.AddSeconds(elapsed);
            remaining -= elapsed;
            if (remaining <= 0)
            {
                remaining = 0;
                FinishDay();
            }
            RefreshAll();
        }

        private void FinishDay()
        {
            FlushSegment();
            state = TimerState.Finished;
            log.Event("DAY_END", activity, 0);
            SystemSounds.Exclamation.Play();
            tray.ShowBalloonTip(10000, "WorkDayTimer",
                "Рабочий день завершён! Можно нажать ПЕРЕЗАПУСТИТЬ или ВКЛЮЧИТЬ заново.",
                ToolTipIcon.Info);
        }

        private void StartSegment()
        {
            segStart = DateTime.Now;
            segOpen = true;
            lastTickUtc = DateTime.UtcNow;
        }

        private void FlushSegment()
        {
            if (!segOpen) return;
            log.Segment(segStart, DateTime.Now, activity);
            segOpen = false;
        }

        // ---------------- блокировка / разблокировка экрана ----------------

        private void OnSessionSwitch(object sender, SessionSwitchEventArgs e)
        {
            // Событие приходит из другого потока — переносим в UI-поток.
            if (!form.IsHandleCreated) return;
            SessionSwitchReason reason = e.Reason;
            try
            {
                form.BeginInvoke((MethodInvoker)delegate { HandleSession(reason); });
            }
            catch { }
        }

        private void HandleSession(SessionSwitchReason reason)
        {
            if (reason == SessionSwitchReason.SessionLock)
            {
                log.Event("SCREEN_LOCK", activity, remaining);
                if (settings.PauseOnLock && state == TimerState.Running)
                {
                    FlushSegment();
                    state = TimerState.LockedPause;
                    log.Event("AUTO_PAUSE", activity, remaining);
                    RefreshAll();
                }
            }
            else if (reason == SessionSwitchReason.SessionUnlock)
            {
                log.Event("SCREEN_UNLOCK", activity, remaining);
                if (state == TimerState.LockedPause)
                {
                    if (settings.ResumeOnUnlock)
                    {
                        if (settings.AskOnUnlock)
                        {
                            string a = AskActivity("Экран разблокирован — что сейчас делаем?");
                            if (a != null)
                            {
                                activity = a;
                                settings.LastActivity = a;
                                settings.Save();
                            }
                        }
                        state = TimerState.Running;
                        StartSegment();
                        log.Event("AUTO_RESUME", activity, remaining);
                    }
                    else
                    {
                        // авто-возобновление выключено — ждём ручного ПРОДОЛЖИТЬ
                        state = TimerState.Paused;
                    }
                    RefreshAll();
                }
            }
        }

        // ---------------- лог и сводка ----------------

        public void OpenLog()
        {
            try
            {
                if (File.Exists(log.LogPath))
                    System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + log.LogPath + "\"");
                else
                    System.Diagnostics.Process.Start("explorer.exe", "\"" + log.DirectoryPath + "\"");
            }
            catch { }
        }

        public void ShowSummary()
        {
            var totals = new Dictionary<string, long>();
            string today = DateTime.Now.ToString("yyyy-MM-dd");
            try
            {
                if (File.Exists(log.SegmentsPath))
                {
                    foreach (string line in File.ReadAllLines(log.SegmentsPath, Encoding.UTF8))
                    {
                        if (line.Length == 0 || line.StartsWith("date;")) continue;
                        List<string> f = Logger.SplitCsv(line);
                        if (f.Count < 5 || f[0] != today) continue;
                        long secs;
                        if (!long.TryParse(f[3], out secs)) continue;
                        string act = f[4].Length > 0 ? f[4] : "(без описания)";
                        long cur;
                        totals.TryGetValue(act, out cur);
                        totals[act] = cur + secs;
                    }
                }
            }
            catch { }

            // учитываем ещё не закрытый текущий интервал
            if (segOpen)
            {
                long secs = (long)(DateTime.Now - segStart).TotalSeconds;
                if (secs > 0)
                {
                    string act = activity.Length > 0 ? activity : "(без описания)";
                    long cur;
                    totals.TryGetValue(act, out cur);
                    totals[act] = cur + secs;
                }
            }

            if (totals.Count == 0)
            {
                MessageBox.Show("За сегодня пока нет записей. Нажмите ВКЛЮЧИТЬ, чтобы начать отсчёт.",
                    "Сводка за сегодня", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var list = new List<KeyValuePair<string, long>>(totals);
            list.Sort(delegate(KeyValuePair<string, long> a, KeyValuePair<string, long> b)
            {
                return b.Value.CompareTo(a.Value);
            });

            long sum = 0;
            var sb = new StringBuilder();
            sb.AppendLine("Сводка за " + DateTime.Now.ToString("dd.MM.yyyy") + ":");
            sb.AppendLine();
            foreach (KeyValuePair<string, long> kv in list)
            {
                sum += kv.Value;
                sb.AppendLine(kv.Key + " — " + FormatHms((int)kv.Value));
            }
            sb.AppendLine();
            sb.AppendLine("Итого: " + FormatHms((int)sum));
            MessageBox.Show(sb.ToString(), "Сводка за сегодня",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // ---------------- обновление UI и трея ----------------

        private void RefreshAll()
        {
            form.RefreshView();
            UpdateTray();
        }

        private void UpdateTray()
        {
            string status;
            switch (state)
            {
                case TimerState.Waiting: status = "старт в " + waitUntil.ToString("HH:mm"); break;
                case TimerState.Running: status = "идёт отсчёт"; break;
                case TimerState.Paused: status = "пауза"; break;
                case TimerState.LockedPause: status = "пауза (экран заблокирован)"; break;
                case TimerState.Finished: status = "день завершён"; break;
                default: status = "готов к старту"; break;
            }
            string text = "WorkDayTimer " + FormatHms(remaining) + " — " + status;
            if (activity.Length > 0) text += " · " + activity;
            if (text.Length > 63) text = text.Substring(0, 63); // лимит NotifyIcon.Text
            tray.Text = text;

            miStop.Enabled = state != TimerState.Idle;
            miRestart.Enabled = settings.LastDurationMinutes > 0;
            miPause.Enabled = state == TimerState.Running;
            miResume.Enabled = state == TimerState.Paused || state == TimerState.LockedPause;
            miChange.Enabled = state == TimerState.Running
                || state == TimerState.Paused
                || state == TimerState.LockedPause
                || state == TimerState.Waiting;
            miEdit.Enabled = state != TimerState.Idle && state != TimerState.Finished;

            int percent = total > 0 ? (int)Math.Round(100.0 * remaining / total) : 100;
            if (percent < 0) percent = 0;
            if (percent > 100) percent = 100;
            if (percent != lastIconPercent)
            {
                lastIconPercent = percent;
                BuildTrayIcon(percent);
            }
        }

        // Иконка трея рисуется на лету: кольцо прогресса оставшегося времени.
        private void BuildTrayIcon(int percent)
        {
            using (var bmp = new Bitmap(32, 32))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.Clear(Color.Transparent);
                    using (var bg = new SolidBrush(Color.FromArgb(30, 41, 59)))
                        g.FillEllipse(bg, 1, 1, 30, 30);
                    using (var ring = new Pen(Color.FromArgb(71, 85, 105), 3f))
                        g.DrawEllipse(ring, 3, 3, 26, 26);
                    if (percent > 0)
                    {
                        Color c = percent > 50
                            ? Color.FromArgb(52, 211, 153)
                            : (percent > 15 ? Color.FromArgb(251, 191, 36) : Color.FromArgb(248, 113, 113));
                        using (var p = new Pen(c, 3.5f))
                        {
                            p.StartCap = LineCap.Round;
                            p.EndCap = LineCap.Round;
                            g.DrawArc(p, 3, 3, 26, 26, -90f, 360f * percent / 100f);
                        }
                    }
                    using (var hand = new Pen(Color.White, 2f))
                    {
                        hand.StartCap = LineCap.Round;
                        hand.EndCap = LineCap.Round;
                        g.DrawLine(hand, 16, 16, 16, 9);
                        g.DrawLine(hand, 16, 16, 21, 16);
                    }
                }
                IntPtr h = bmp.GetHicon();
                Icon ic = Icon.FromHandle(h);
                tray.Icon = ic;
                if (trayIcon != null) trayIcon.Dispose();
                if (trayIconHandle != IntPtr.Zero) NativeMethods.DestroyIcon(trayIconHandle);
                trayIcon = ic;
                trayIconHandle = h;
            }
        }

        // ---------------- завершение ----------------

        public void FlushOnShutdown()
        {
            FlushSegment();
            log.Event("EXIT", activity, remaining);
        }

        public void ExitApp()
        {
            if (Exiting) return;
            Exiting = true;
            FlushOnShutdown();
            SystemEvents.SessionSwitch -= OnSessionSwitch;
            tick.Stop();
            tick.Dispose();
            tray.Visible = false;
            tray.Dispose();
            if (trayIcon != null) { trayIcon.Dispose(); trayIcon = null; }
            if (trayIconHandle != IntPtr.Zero)
            {
                NativeMethods.DestroyIcon(trayIconHandle);
                trayIconHandle = IntPtr.Zero;
            }
            form.Close();
            ExitThread();
        }
    }
}
