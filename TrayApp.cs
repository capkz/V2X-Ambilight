using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace V2XAmbilight;

/// <summary>
/// System tray application: manages the capture timer, device connection loop,
/// and all user-facing settings via the NotifyIcon context menu.
/// </summary>
public sealed class TrayApp : ApplicationContext
{
    // -------------------------------------------------------------------------
    // State
    // -------------------------------------------------------------------------

    private Settings _settings = Settings.Load();
    private readonly KatanaDevice _device;
    private readonly ScreenSampler _sampler;
    private readonly CancellationTokenSource _cts = new();
    private readonly LogWindow _log;
    private byte[] _lastColors = new byte[21];

    private enum Status { Disconnected, Connecting, Connected }
    private Status _status = Status.Disconnected;
    private bool _conflictDialogShown = false;

    // Pre-cached status icons — never recreated mid-session to avoid GDI+ errors
    // when the display is off or the session is locked.
    private readonly Icon _iconGray   = MakeIcon(Color.Gray);
    private readonly Icon _iconOrange = MakeIcon(Color.Orange);
    private readonly Icon _iconLime   = MakeIcon(Color.Lime);

    // -------------------------------------------------------------------------
    // UI controls
    // -------------------------------------------------------------------------

    private readonly NotifyIcon _tray;
    private readonly System.Windows.Forms.Timer _timer;
    private readonly DisplayPowerNotifier _displayPower;
    private readonly ToolStripMenuItem _enabledItem;
    private readonly ToolStripMenuItem _monitorMenu;
    private readonly ToolStripMenuItem _stripMenu;
    private readonly ToolStripMenuItem _brightnessMenu;
    private readonly ToolStripMenuItem _saturationMenu;
    private readonly ToolStripMenuItem _smoothingMenu;
    private readonly ToolStripMenuItem _startupItem;
    private readonly ToolStripMenuItem _updateItem;

    // -------------------------------------------------------------------------
    // Constructor
    // -------------------------------------------------------------------------

    public TrayApp()
    {
        _log    = new LogWindow();
        _device = new KatanaDevice(_log.Append);
        _sampler = new ScreenSampler();

        // --- Tray icon ---
        _tray = new NotifyIcon
        {
            Icon    = MakeIcon(Color.Gray),
            Visible = true,
            Text    = "V2X Ambilight — starting…",
        };

        // --- Menu items ---
        _enabledItem = new ToolStripMenuItem("Enabled", null, OnToggleEnabled)
            { Checked = _settings.Enabled, CheckOnClick = true };

        _monitorMenu = new ToolStripMenuItem("Monitor");
        _stripMenu   = new ToolStripMenuItem("Strip Height");

        _startupItem = new ToolStripMenuItem("Start with Windows", null, OnToggleStartup)
            { Checked = _settings.StartWithWindows, CheckOnClick = true };

        _updateItem     = new ToolStripMenuItem("Update Available!", null, OnUpdateClick)
            { Visible = false };
        _brightnessMenu = new ToolStripMenuItem("Brightness");
        _saturationMenu = new ToolStripMenuItem("Vibrancy");
        _smoothingMenu  = new ToolStripMenuItem("Smoothing");

        BuildMonitorMenu();
        BuildStripMenu();
        BuildBrightnessMenu();
        BuildSaturationMenu();
        BuildSmoothingMenu();

        _tray.ContextMenuStrip = new ContextMenuStrip();
        _tray.ContextMenuStrip.Items.AddRange([
            new ToolStripMenuItem($"Katana V2X Ambilight  v{Updater.CurrentVersion}") { Enabled = false },
            new ToolStripSeparator(),
            _updateItem,
            _enabledItem,
            new ToolStripSeparator(),
            _monitorMenu,
            _stripMenu,
            _brightnessMenu,
            _saturationMenu,
            _smoothingMenu,
            new ToolStripSeparator(),
            _startupItem,
            new ToolStripMenuItem("Check for Updates", null, OnCheckUpdate),
            new ToolStripMenuItem("Show Log",          null, (_, _) => _log.Show()),
            new ToolStripSeparator(),
            new ToolStripMenuItem("Exit", null, OnExit),
        ]);

        // Rebuild monitor list each time menu opens (handles plug/unplug)
        _tray.ContextMenuStrip.Opening += (_, _) => BuildMonitorMenu();

        // --- Capture timer (UI thread) ---
        _timer = new System.Windows.Forms.Timer
        {
            Interval = 1000 / Math.Clamp(_settings.FrameRate, 1, 60),
        };
        _timer.Tick += OnTick;

        // Ensure the app is installed and searchable via Start Menu
        EnsureInstalled();

        // Pause capture when session is locked / screensaver active, resume on unlock
        Microsoft.Win32.SystemEvents.SessionSwitch  += OnSessionSwitch;
        Microsoft.Win32.SystemEvents.PowerModeChanged += OnPowerModeChanged;

        // Pause capture when the monitor is powered off (e.g. physical power button) —
        // SessionSwitch / PowerModeChanged don't fire for display-only power transitions.
        _displayPower = new DisplayPowerNotifier(OnDisplayPowerStateChanged);

        // Start device connection loop in background
        _ = ConnectLoopAsync(_cts.Token);

        // Warn about conflicting apps at startup
        _ = CheckConflictingAppsAsync();

        // Check for updates shortly after startup
        _ = CheckForUpdateAsync();
    }

    // -------------------------------------------------------------------------
    // Capture tick
    // -------------------------------------------------------------------------

    private void OnTick(object? sender, EventArgs e)
    {
        if (!_settings.Enabled) return;

        var screens = Screen.AllScreens;
        int idx = Math.Clamp(_settings.MonitorIndex, 0, screens.Length - 1);

        byte[] colors;
        try
        {
            colors = _sampler.Sample(screens[idx], _settings.StripPercent);
        }
        catch
        {
            // Screen capture failed (display off, screensaver, etc.) — skip frame, keep device
            return;
        }

        try
        {
            ProcessColors(colors, _settings.Brightness, _settings.Saturation);
            ApplySmoothing(colors, _lastColors, _settings.Smoothing);
            _device.SetColors(colors);
        }
        catch (Exception ex)
        {
            // Device disconnected mid-session — stop timer, let connect loop retry
            _log.Append($"Device error: {ex.Message}");
            _device.Disconnect();
            _timer.Stop();
            SetStatus(Status.Disconnected);
        }
    }

    // -------------------------------------------------------------------------
    // Device connection loop (background task)
    // -------------------------------------------------------------------------

    private async Task ConnectLoopAsync(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            if (_device.IsConnected)
            {
                // SerialPort.IsOpen doesn't notice USB removal — poll WMI so we
                // catch unplugs that happen while the timer is stopped (display
                // off, Enabled=false) or before any I/O has had a chance to fail.
                if (!_device.IsDeviceStillPresent())
                {
                    _log.Append("Device disappeared from USB — reconnecting when it returns.");
                    _device.Disconnect();
                    _log.BeginInvoke(_timer.Stop);
                    SetStatus(Status.Disconnected);
                    // Give Windows a moment to release the old handle so the
                    // next Open() doesn't collide with the background close.
                    await Task.Delay(1000, ct).ConfigureAwait(false);
                    continue;
                }

                await Task.Delay(2000, ct).ConfigureAwait(false);
                continue;
            }

            SetStatus(Status.Connecting);
            try
            {
                await _device.ConnectAsync(ct).ConfigureAwait(false);
                SetStatus(Status.Connected);

                // Start timer on UI thread
                _log.Invoke(_timer.Start);
            }
            catch (OperationCanceledException) { break; }
            catch (Exception ex)
            {
                bool denied = ex.Message.Contains("denied", StringComparison.OrdinalIgnoreCase)
                           || ex.Message.Contains("Access", StringComparison.OrdinalIgnoreCase);

                string? blocker = denied ? FindPortBlocker() : null;

                if (blocker != null)
                {
                    _log.Append($"Port blocked by '{blocker}' — close it, then the app will reconnect automatically.");
                    if (!_settings.SuppressConflictWarning && !_conflictDialogShown)
                    {
                        _conflictDialogShown = true;
                        _log.BeginInvoke(() => ShowConflictDialog(blocker));
                    }
                }
                else
                {
                    _log.Append($"Connect failed: {ex.Message} — retrying in 5 s");
                }

                SetStatus(Status.Disconnected);
                await Task.Delay(5000, ct).ConfigureAwait(false);
            }
        }
    }

    // -------------------------------------------------------------------------
    // Status / icon
    // -------------------------------------------------------------------------

    private void SetStatus(Status status)
    {
        if (_status == status) return;
        _status = status;

        // Icon updates must be on the UI thread
        if (_log.InvokeRequired)
            _log.BeginInvoke(() => ApplyStatus(status));
        else
            ApplyStatus(status);
    }

    private void ApplyStatus(Status status)
    {
        (_tray.Icon, _tray.Text) = status switch
        {
            Status.Connected  => (_iconLime,   "V2X Ambilight — Connected"),
            Status.Connecting => (_iconOrange, "V2X Ambilight — Connecting…"),
            _                 => (_iconGray,   "V2X Ambilight — Device not found"),
        };
    }

    private static Icon MakeIcon(Color color)
    {
        using var bmp = new Bitmap(16, 16);
        using var g   = Graphics.FromImage(bmp);
        g.Clear(Color.Transparent);
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        using var brush = new SolidBrush(color);
        g.FillEllipse(brush, 1, 1, 13, 13);
        return Icon.FromHandle(bmp.GetHicon());
    }

    // -------------------------------------------------------------------------
    // Menu handlers
    // -------------------------------------------------------------------------

    private void BuildMonitorMenu()
    {
        _monitorMenu.DropDownItems.Clear();
        var screens = Screen.AllScreens;
        for (int i = 0; i < screens.Length; i++)
        {
            int idx = i;
            var s   = screens[i];
            string label = s.Primary
                ? $"Primary ({s.Bounds.Width}×{s.Bounds.Height})"
                : $"Monitor {i + 1} ({s.Bounds.Width}×{s.Bounds.Height})";

            _monitorMenu.DropDownItems.Add(
                new ToolStripMenuItem(label, null, (_, _) => SelectMonitor(idx))
                    { Checked = _settings.MonitorIndex == i });
        }
    }

    private void BuildStripMenu()
    {
        _stripMenu.DropDownItems.Clear();
        int[] presets = [3, 5, 10, 15];
        foreach (int pct in presets)
        {
            int p = pct;
            _stripMenu.DropDownItems.Add(
                new ToolStripMenuItem($"{pct}%", null, (_, _) => SelectStrip(p))
                    { Checked = _settings.StripPercent == pct });
        }
        // Show custom value if it doesn't match a preset
        bool isCustom = !Array.Exists(presets, p => p == _settings.StripPercent);
        _stripMenu.DropDownItems.Add(new ToolStripSeparator());
        _stripMenu.DropDownItems.Add(
            new ToolStripMenuItem(isCustom ? $"Custom ({_settings.StripPercent}%)…" : "Custom…",
                null, (_, _) =>
                {
                    if (PromptPercent("Strip Height (1–50%)", _settings.StripPercent, 1, 50, out int val))
                        SelectStrip(val);
                }) { Checked = isCustom });
    }

    private void BuildBrightnessMenu()
    {
        _brightnessMenu.DropDownItems.Clear();
        float[] presets = [0.5f, 0.75f, 1.0f, 1.25f, 1.5f, 2.0f];
        foreach (float v in presets)
        {
            float val = v;
            string label = v == 1.0f ? "100% (default)" : $"{(int)(v * 100)}%";
            _brightnessMenu.DropDownItems.Add(
                new ToolStripMenuItem(label, null, (_, _) => SelectBrightness(val))
                    { Checked = Math.Abs(_settings.Brightness - v) < 0.01f });
        }
        bool isCustom = !Array.Exists(presets, p => Math.Abs(p - _settings.Brightness) < 0.01f);
        _brightnessMenu.DropDownItems.Add(new ToolStripSeparator());
        _brightnessMenu.DropDownItems.Add(
            new ToolStripMenuItem(isCustom ? $"Custom ({(int)(_settings.Brightness * 100)}%)…" : "Custom…",
                null, (_, _) =>
                {
                    if (PromptPercent("Brightness (10–500%)", (int)(_settings.Brightness * 100), 10, 500, out int val))
                        SelectBrightness(val / 100f);
                }) { Checked = isCustom });
    }

    private void BuildSaturationMenu()
    {
        _saturationMenu.DropDownItems.Clear();
        float[] presets = [0.5f, 1.0f, 1.5f, 2.0f, 3.0f];
        foreach (float v in presets)
        {
            float val = v;
            string label = v == 1.0f ? "100% (default)" : $"{(int)(v * 100)}%";
            _saturationMenu.DropDownItems.Add(
                new ToolStripMenuItem(label, null, (_, _) => SelectSaturation(val))
                    { Checked = Math.Abs(_settings.Saturation - v) < 0.01f });
        }
        bool isCustom = !Array.Exists(presets, p => Math.Abs(p - _settings.Saturation) < 0.01f);
        _saturationMenu.DropDownItems.Add(new ToolStripSeparator());
        _saturationMenu.DropDownItems.Add(
            new ToolStripMenuItem(isCustom ? $"Custom ({(int)(_settings.Saturation * 100)}%)…" : "Custom…",
                null, (_, _) =>
                {
                    if (PromptPercent("Vibrancy (10–500%)", (int)(_settings.Saturation * 100), 10, 500, out int val))
                        SelectSaturation(val / 100f);
                }) { Checked = isCustom });
    }

    private void BuildSmoothingMenu()
    {
        _smoothingMenu.DropDownItems.Clear();
        // Values are the old-frame weight: higher = more smoothing / slower response.
        // 0 = instant (raw), 0.5 = light, 0.75 = medium, 0.85 = heavy, 0.92 = max.
        (float v, string label)[] presets =
        [
            (0f,    "Off (instant)"),
            (0.5f,  "Light (50%)"),
            (0.75f, "Medium (75%)"),
            (0.85f, "Heavy (85%)"),
            (0.92f, "Max (92%)"),
        ];
        foreach (var (v, label) in presets)
        {
            float val = v;
            _smoothingMenu.DropDownItems.Add(
                new ToolStripMenuItem(label, null, (_, _) => SelectSmoothing(val))
                    { Checked = Math.Abs(_settings.Smoothing - v) < 0.01f });
        }
        bool isCustom = !Array.Exists(presets, p => Math.Abs(p.v - _settings.Smoothing) < 0.01f);
        _smoothingMenu.DropDownItems.Add(new ToolStripSeparator());
        _smoothingMenu.DropDownItems.Add(
            new ToolStripMenuItem(isCustom ? $"Custom ({(int)(_settings.Smoothing * 100)}%)…" : "Custom…",
                null, (_, _) =>
                {
                    if (PromptPercent("Smoothing (0–99%)", (int)(_settings.Smoothing * 100), 0, 99, out int val))
                        SelectSmoothing(val / 100f);
                }) { Checked = isCustom });
    }

    private void SelectBrightness(float v)
    {
        _settings.Brightness = v;
        _settings.Save();
        BuildBrightnessMenu();
    }

    private void SelectSaturation(float v)
    {
        _settings.Saturation = v;
        _settings.Save();
        BuildSaturationMenu();
    }

    private void SelectSmoothing(float v)
    {
        _settings.Smoothing = v;
        _settings.Save();
        BuildSmoothingMenu();
    }

    private static void ProcessColors(byte[] colors, float brightness, float saturation)
    {
        for (int i = 0; i < colors.Length; i += 3)
        {
            float r = colors[i], g = colors[i + 1], b = colors[i + 2];

            // Saturation: interpolate between luminance and original color
            if (Math.Abs(saturation - 1f) > 0.01f)
            {
                float lum = 0.299f * r + 0.587f * g + 0.114f * b;
                r = lum + saturation * (r - lum);
                g = lum + saturation * (g - lum);
                b = lum + saturation * (b - lum);
            }

            // Brightness: scale all channels
            if (Math.Abs(brightness - 1f) > 0.01f)
            {
                r *= brightness;
                g *= brightness;
                b *= brightness;
            }

            colors[i]     = (byte)Math.Clamp(r, 0, 255);
            colors[i + 1] = (byte)Math.Clamp(g, 0, 255);
            colors[i + 2] = (byte)Math.Clamp(b, 0, 255);
        }
    }

    private static void ApplySmoothing(byte[] current, byte[] last, float smoothing)
    {
        if (smoothing < 0.01f) { Array.Copy(current, last, current.Length); return; }
        for (int i = 0; i < current.Length; i++)
        {
            current[i] = (byte)Math.Round(last[i] * smoothing + current[i] * (1f - smoothing));
            last[i] = current[i];
        }
    }

    // Shows a small prompt dialog. Returns true if the user entered a valid value.
    private static bool PromptPercent(string title, int current, int min, int max, out int result)
    {
        result = current;
        using var form = new Form
        {
            Text = title, Width = 260, Height = 120,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition   = FormStartPosition.CenterScreen,
            MinimizeBox = false, MaximizeBox = false,
        };
        var tb  = new TextBox  { Text = current.ToString(), Left = 10, Top = 10, Width = 220 };
        var ok  = new Button   { Text = "OK",     Left = 60,  Top = 42, Width = 80, DialogResult = DialogResult.OK };
        var cancel = new Button{ Text = "Cancel", Left = 150, Top = 42, Width = 80, DialogResult = DialogResult.Cancel };
        form.Controls.AddRange([tb, ok, cancel]);
        form.AcceptButton = ok;
        form.CancelButton = cancel;

        if (form.ShowDialog() != DialogResult.OK) return false;
        if (!int.TryParse(tb.Text.Trim().TrimEnd('%'), out int v) || v < min || v > max)
        {
            MessageBox.Show($"Enter a number between {min} and {max}.", title,
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        result = v;
        return true;
    }

    private void SelectMonitor(int idx)
    {
        _settings.MonitorIndex = idx;
        _settings.Save();
        BuildMonitorMenu();
    }

    private void SelectStrip(int pct)
    {
        _settings.StripPercent = pct;
        _settings.Save();
        BuildStripMenu();
    }

    private void OnToggleEnabled(object? sender, EventArgs e)
    {
        _settings.Enabled = _enabledItem.Checked;
        _settings.Save();

        if (!_settings.Enabled)
            _device.SetColors(new byte[21]); // turn LEDs off
    }

    private void OnToggleStartup(object? sender, EventArgs e)
    {
        _settings.StartWithWindows = _startupItem.Checked;
        _settings.Save();
        ApplyAutoStart(_settings.StartWithWindows);
    }

    static readonly string InstallPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "V2XAmbilight", "V2XAmbilight.exe");

    private static void EnsureInstalled()
    {
        try
        {
            // Copy exe to permanent location so the shortcut target never goes stale
            string current = Application.ExecutablePath;
            if (!string.Equals(current, InstallPath, StringComparison.OrdinalIgnoreCase))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(InstallPath)!);
                File.Copy(current, InstallPath, overwrite: true);
            }

            // Create Start Menu shortcut so the app is searchable via Windows key
            string shortcutPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                "V2X Ambilight.lnk");

            if (!File.Exists(shortcutPath))
            {
                Type? t = Type.GetTypeFromProgID("WScript.Shell");
                if (t != null)
                {
                    dynamic shell    = Activator.CreateInstance(t)!;
                    dynamic shortcut = shell.CreateShortcut(shortcutPath);
                    shortcut.TargetPath  = InstallPath;
                    shortcut.Description = "V2X Ambilight — Katana V2X LED sync";
                    shortcut.Save();
                }
            }
        }
        catch { }
    }

    private static void ApplyAutoStart(bool enable)
    {
        using var key = Registry.CurrentUser.OpenSubKey(
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run", writable: true)!;

        if (enable)
        {
            // Copy exe to permanent location if not already there
            string current = Application.ExecutablePath;
            if (!string.Equals(current, InstallPath, StringComparison.OrdinalIgnoreCase))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(InstallPath)!);
                File.Copy(current, InstallPath, overwrite: true);
            }
            key.SetValue("V2XAmbilight", $"\"{InstallPath}\"");
        }
        else
        {
            key.DeleteValue("V2XAmbilight", throwOnMissingValue: false);
        }
    }

    private async Task CheckForUpdateAsync(bool silent = true)
    {
        if (silent) await Task.Delay(3000).ConfigureAwait(false);
        _log.Append("Checking for updates…");
        var (hasUpdate, tag, url) = await Updater.CheckAsync().ConfigureAwait(false);

        _log.Invoke(() =>
        {
            if (hasUpdate)
            {
                _log.Append($"Update available: {tag} (current: v{Updater.CurrentVersion})");
                _updateItem.Text    = $"Update to {tag}";
                _updateItem.Tag     = url;
                _updateItem.Visible = true;

                if (!silent)
                {
                    var result = MessageBox.Show(
                        $"Version {tag} is available.\n\nInstall now? The app will restart automatically.",
                        "V2X Ambilight — Update Available",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Information);

                    if (result == DialogResult.Yes)
                        _ = Updater.ApplyAsync(url, _log.Append);
                }
                else
                {
                    _tray.ShowBalloonTip(6000, "V2X Ambilight Update",
                        $"Version {tag} is available. Click the tray menu to update.", ToolTipIcon.Info);
                }
            }
            else
            {
                _log.Append($"Up to date (v{Updater.CurrentVersion})");
                if (!silent)
                    MessageBox.Show(
                        $"You're up to date!\n\nCurrent version: v{Updater.CurrentVersion}",
                        "V2X Ambilight — No Updates",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        });
    }

    private void OnCheckUpdate(object? sender, EventArgs e)
        => _ = CheckForUpdateAsync(silent: false);

    private void OnUpdateClick(object? sender, EventArgs e)
    {
        string url = _updateItem.Tag as string ?? "";
        if (string.IsNullOrEmpty(url)) return;
        _ = Updater.ApplyAsync(url, _log.Append);
    }

    private static string? FindPortBlocker()
    {
        // Known Creative Sound Blaster processes that may hold the COM port
        string[] candidates = ["SBCommand", "CTAudSvc", "V2XBridge", "SBConsole", "Creative.App"];
        foreach (string name in candidates)
        {
            if (System.Diagnostics.Process.GetProcessesByName(name).Length > 0)
                return name;
        }
        return null;
    }

    // -------------------------------------------------------------------------
    // Proactive conflict detection
    // -------------------------------------------------------------------------

    private async Task CheckConflictingAppsAsync()
    {
        await Task.Delay(1500).ConfigureAwait(false); // let the app settle
        if (_settings.SuppressConflictWarning || _conflictDialogShown) return;

        string? blocker = FindPortBlocker();
        if (blocker == null) return;

        _conflictDialogShown = true;
        _log.BeginInvoke(() => ShowConflictDialog(blocker));
    }

    private void ShowConflictDialog(string processName)
    {
        string? startupKey = FindStartupKey(processName);
        bool hasStartup    = startupKey != null;

        int formHeight = hasStartup ? 255 : 225;
        using var form = new Form
        {
            Text            = "V2X Ambilight — Conflicting App Detected",
            Width           = 450,
            Height          = formHeight,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition   = FormStartPosition.CenterScreen,
            MinimizeBox     = false,
            MaximizeBox     = false,
        };

        var icon = new PictureBox
        {
            Image    = SystemIcons.Warning.ToBitmap(),
            SizeMode = PictureBoxSizeMode.StretchImage,
            Left = 14, Top = 14, Width = 36, Height = 36,
        };

        var label = new Label
        {
            Text     = $"'{processName}' is currently running and may prevent\n"
                     + $"V2X Ambilight from accessing the Katana V2X.\n\n"
                     + $"Close or quit '{processName}' — V2X Ambilight will\n"
                     + $"reconnect automatically once it is gone.",
            Left = 60, Top = 12, Width = 365, Height = 88,
            AutoSize = false,
        };

        int nextY = 106;

        var killBtn = new Button
        {
            Text   = $"Close '{processName}'",
            Left   = 60, Top = nextY, Width = 190, Height = 26,
        };
        killBtn.Click += (_, _) =>
        {
            bool needsElevation = false;
            foreach (var p in System.Diagnostics.Process.GetProcessesByName(processName))
            {
                try { p.Kill(); }
                catch (System.ComponentModel.Win32Exception) { needsElevation = true; }
                catch { }
            }

            if (needsElevation)
            {
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(
                        Application.ExecutablePath, $"--kill {processName}")
                    {
                        UseShellExecute = true,
                        Verb            = "runas",
                    });
                }
                catch { return; } // user cancelled UAC
            }

            killBtn.Enabled = false;
            killBtn.Text    = "Closed";
        };
        nextY += 36;

        Button? disableBtn = null;
        if (hasStartup)
        {
            disableBtn = new Button
            {
                Text   = $"Disable '{processName}' autostart",
                Left   = 60, Top = nextY, Width = 230, Height = 26,
            };
            disableBtn.Click += (_, _) =>
            {
                DisableStartupKey(startupKey!);
                disableBtn.Enabled = false;
                disableBtn.Text    = "Autostart disabled";
            };
            nextY += 36;
        }

        var suppress = new CheckBox
        {
            Text = "Don't show this warning again",
            Left = 14, Top = nextY, Width = 240, Height = 22,
        };

        var ok = new Button
        {
            Text         = "OK",
            Left         = 344, Top = nextY - 2, Width = 80, Height = 26,
            DialogResult = DialogResult.OK,
        };

        form.Controls.Add(icon);
        form.Controls.Add(label);
        form.Controls.Add(killBtn);
        if (disableBtn != null) form.Controls.Add(disableBtn);
        form.Controls.Add(suppress);
        form.Controls.Add(ok);
        form.AcceptButton = ok;

        form.ShowDialog();

        if (suppress.Checked)
        {
            _settings.SuppressConflictWarning = true;
            _settings.Save();
        }
    }

    /// <summary>
    /// Finds a startup entry (registry Run key or Task Scheduler task) whose exe path
    /// contains processName. Returns a prefixed key: bare = HKCU, "HKLM:" = HKLM, "TASK:" = scheduled task.
    /// </summary>
    private static string? FindStartupKey(string processName)
    {
        const string runPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run";

        using var hkcu = Registry.CurrentUser.OpenSubKey(runPath);
        if (hkcu != null)
        {
            foreach (string name in hkcu.GetValueNames())
            {
                string? val = hkcu.GetValue(name) as string;
                if (val != null && val.Contains(processName, StringComparison.OrdinalIgnoreCase))
                    return name;
            }
        }

        using var hklm = Registry.LocalMachine.OpenSubKey(runPath);
        if (hklm != null)
        {
            foreach (string name in hklm.GetValueNames())
            {
                string? val = hklm.GetValue(name) as string;
                if (val != null && val.Contains(processName, StringComparison.OrdinalIgnoreCase))
                    return "HKLM:" + name;
            }
        }

        // Fall back to Task Scheduler scan
        string? taskPath = FindScheduledTask(processName);
        if (taskPath != null)
            return "TASK:" + taskPath;

        return null;
    }

    private static void DisableStartupKey(string key)
    {
        const string runPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run";
        if (key.StartsWith("TASK:"))
        {
            DisableScheduledTask(key[5..]);
        }
        else if (key.StartsWith("HKLM:"))
        {
            using var regKey = Registry.LocalMachine.OpenSubKey(runPath, writable: true);
            regKey?.DeleteValue(key[5..], throwOnMissingValue: false);
        }
        else
        {
            using var regKey = Registry.CurrentUser.OpenSubKey(runPath, writable: true);
            regKey?.DeleteValue(key, throwOnMissingValue: false);
        }
    }

    /// <summary>Scans Task Scheduler for a logon task whose action exe contains processName.</summary>
    private static string? FindScheduledTask(string processName)
    {
        try
        {
            Type? t = Type.GetTypeFromProgID("Schedule.Service");
            if (t == null) return null;
            dynamic svc = Activator.CreateInstance(t)!;
            svc.Connect();
            return ScanTaskFolder(svc.GetFolder("\\"), processName);
        }
        catch { return null; }
    }

    private static string? ScanTaskFolder(dynamic folder, string processName)
    {
        try
        {
            foreach (dynamic task in folder.GetTasks(0))
            {
                try
                {
                    foreach (dynamic action in task.Definition.Actions)
                    {
                        try
                        {
                            string? exePath = action.Path as string;
                            if (exePath != null && exePath.Contains(processName, StringComparison.OrdinalIgnoreCase))
                                return (string)task.Path;
                        }
                        catch { }
                    }
                }
                catch { }
            }
            foreach (dynamic sub in folder.GetFolders(0))
            {
                string? found = ScanTaskFolder(sub, processName);
                if (found != null) return found;
            }
        }
        catch { }
        return null;
    }

    private static void DisableScheduledTask(string taskPath)
    {
        try
        {
            var psi = new System.Diagnostics.ProcessStartInfo(
                "schtasks", $"/change /tn \"{taskPath}\" /disable")
            {
                UseShellExecute = false,
                CreateNoWindow  = true,
            };
            using var p = System.Diagnostics.Process.Start(psi);
            p?.WaitForExit(5000);
        }
        catch { }
    }

    private void OnPowerModeChanged(object sender, Microsoft.Win32.PowerModeChangedEventArgs e)
    {
        switch (e.Mode)
        {
            case Microsoft.Win32.PowerModes.Suspend:
                _timer.Stop();
                _log.Append("System suspending — capture paused.");
                break;
            case Microsoft.Win32.PowerModes.Resume:
                if (_settings.Enabled && _device.IsConnected)
                {
                    _timer.Start();
                    _log.Append("System resumed — capture resumed.");
                }
                break;
        }
    }

    private void OnDisplayPowerStateChanged(int state)
    {
        // 0 = off, 1 = on, 2 = dimmed. Runs on the UI thread (WM_POWERBROADCAST recipient).
        if (state == 0)
        {
            if (!_timer.Enabled) return;
            _timer.Stop();
            try { _device.SetColors(new byte[21]); } catch { }
            _log.Append("Display powered off — capture paused.");
        }
        else if (state == 1)
        {
            if (!_settings.Enabled || !_device.IsConnected || _timer.Enabled) return;
            _timer.Start();
            _log.Append("Display powered on — capture resumed.");
        }
    }

    private void OnSessionSwitch(object sender, Microsoft.Win32.SessionSwitchEventArgs e)
    {
        switch (e.Reason)
        {
            case Microsoft.Win32.SessionSwitchReason.SessionLock:
            case Microsoft.Win32.SessionSwitchReason.ConsoleDisconnect:
                _timer.Stop();
                _log.Append("Session locked — capture paused.");
                break;

            case Microsoft.Win32.SessionSwitchReason.SessionUnlock:
            case Microsoft.Win32.SessionSwitchReason.ConsoleConnect:
                if (_settings.Enabled && _device.IsConnected)
                {
                    _timer.Start();
                    _log.Append("Session unlocked — capture resumed.");
                }
                break;
        }
    }

    private void OnExit(object? sender, EventArgs e)
    {
        _cts.Cancel();
        _timer.Stop();

        try { _device.SetColors(new byte[21]); } catch { } // LEDs off
        _tray.Visible = false;
        _log.AllowClose();
        Application.Exit();
    }

    // -------------------------------------------------------------------------
    // Display power notifications (WM_POWERBROADCAST / GUID_CONSOLE_DISPLAY_STATE)
    // -------------------------------------------------------------------------

    /// <summary>
    /// Receives WM_POWERBROADCAST messages for display-power transitions and forwards
    /// them as state values (0=off, 1=on, 2=dimmed) to a callback on the UI thread.
    /// Necessary because SystemEvents has no equivalent for monitor power events.
    /// </summary>
    private sealed class DisplayPowerNotifier : NativeWindow, IDisposable
    {
        private const int WM_POWERBROADCAST     = 0x0218;
        private const int PBT_POWERSETTINGCHANGE = 0x8013;
        private static readonly IntPtr HWND_MESSAGE = new(-3);

        // GUID_CONSOLE_DISPLAY_STATE — fires when the user's session display turns on/off/dim.
        private static readonly Guid ConsoleDisplayState =
            new("6FE69556-704A-47A0-8F24-C28D936FDA47");

        [DllImport("user32.dll")]
        private static extern IntPtr RegisterPowerSettingNotification(
            IntPtr hRecipient, ref Guid PowerSettingGuid, uint Flags);

        [DllImport("user32.dll")]
        private static extern bool UnregisterPowerSettingNotification(IntPtr Handle);

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct POWERBROADCAST_SETTING
        {
            public Guid PowerSetting;
            public uint DataLength;
            public byte Data;
        }

        private readonly Action<int> _onStateChange;
        private IntPtr _registration;

        public DisplayPowerNotifier(Action<int> onStateChange)
        {
            _onStateChange = onStateChange;
            CreateHandle(new CreateParams { Parent = HWND_MESSAGE });
            Guid guid = ConsoleDisplayState;
            _registration = RegisterPowerSettingNotification(Handle, ref guid, 0);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_POWERBROADCAST
                && (int)m.WParam == PBT_POWERSETTINGCHANGE
                && m.LParam != IntPtr.Zero)
            {
                var setting = Marshal.PtrToStructure<POWERBROADCAST_SETTING>(m.LParam);
                if (setting.PowerSetting == ConsoleDisplayState)
                    _onStateChange(setting.Data);
            }
            base.WndProc(ref m);
        }

        public void Dispose()
        {
            if (_registration != IntPtr.Zero)
            {
                UnregisterPowerSettingNotification(_registration);
                _registration = IntPtr.Zero;
            }
            if (Handle != IntPtr.Zero) DestroyHandle();
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            Microsoft.Win32.SystemEvents.SessionSwitch    -= OnSessionSwitch;
            Microsoft.Win32.SystemEvents.PowerModeChanged -= OnPowerModeChanged;
            _displayPower.Dispose();
            _cts.Cancel();
            _cts.Dispose();
            _timer.Dispose();
            _device.Dispose();
            _sampler.Dispose();
            _iconGray.Dispose();
            _iconOrange.Dispose();
            _iconLime.Dispose();
            _tray.Dispose();
            _log.Dispose();
        }
        base.Dispose(disposing);
    }
}
