using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.Win32;

namespace NextMeetingOverlay;

public enum DockMode { Free, TopLeft, TopCenter, TopRight }

public enum CalendarKind { Outlook, Ics }

/// <summary>One calendar: the classic Outlook default calendar (COM) or a published ICS link.</summary>
public sealed class CalendarSource
{
    public string Name { get; set; } = "Kalender";
    public CalendarKind Kind { get; set; } = CalendarKind.Ics;
    public bool Enabled { get; set; } = true;
    public string? UrlProtected { get; set; }

    [JsonIgnore]
    public string? Url
    {
        get => Settings.Unprotect(UrlProtected);
        set => UrlProtected = Settings.Protect(value);
    }

    [JsonIgnore]
    public string KindLabel => Kind == CalendarKind.Outlook ? "klassisches Outlook" : "Kalender-Link";

    public CalendarSource Copy() => (CalendarSource)MemberwiseClone();
}

/// <summary>What happens with JohnnyAI when a meeting begins.</summary>
public enum JohnnyStartMode { Off, Ask, Auto }

/// <summary>Persisted in %APPDATA%\NextMeetingOverlay\settings.json.</summary>
public sealed class Settings
{
    public DockMode Dock { get; set; } = DockMode.TopRight;
    public string? ScreenDevice { get; set; }
    public double Left { get; set; } = 100;
    public double Top { get; set; } = 100;
    public double Opacity { get; set; } = 0.95;

    // Filters
    public bool HideFree { get; set; } = true;
    public bool HideKeywordMatches { get; set; } = true;
    public List<string> ExcludeKeywords { get; set; } = new()
    {
        "Brunch", "Mittag", "Lunch", "Pause", "Blocker", "Fokuszeit", "Focus time"
    };
    public bool HideAllDay { get; set; } = true;
    public bool HideTentative { get; set; } = false;
    public bool HideDeclined { get; set; } = true;
    public bool HidePrivate { get; set; } = false;

    // Display
    public bool ShowFollowUp { get; set; } = true;
    public bool Compact { get; set; } = false;
    /// <summary>Title of the next meeting after the time in the small pill (cut with "…").</summary>
    public bool ShowMiniTitle { get; set; } = true;
    public bool DetectJoinLink { get; set; } = true;
    public bool ShowJohnnyButton { get; set; } = true;
    public bool ShowDayOverview { get; set; } = true;
    public bool ShowOverlaps { get; set; } = true;

    // Todos
    public bool ShowTodos { get; set; } = true;
    public bool TodoOutlookPrivate { get; set; } = true;
    public bool TodoOutlookFree { get; set; } = true;

    // TMetric (optional, off by default): shows today's tracked time and the running timer, read-only.
    /// <summary>Master switch: off = no TMetric request at all, nothing shown. The two switches below only matter when it is on.</summary>
    public bool TmetricEnabled { get; set; } = false;
    /// <summary>Second line of the collapsed pill: what is tracked right now.</summary>
    public bool TmetricShowMiniTitle { get; set; } = true;
    /// <summary>The running entry as a green row in the details.</summary>
    public bool TmetricShowRunningRow { get; set; } = true;
    /// <summary>Write the TMetric entries to a CSV file per month (folder "TMetric-Log" next to the settings). Off by default.</summary>
    public bool TmetricLogEnabled { get; set; } = false;
    /// <summary>Month ("yyyy-MM") for which the log was filled with all entries of that month so far; once per month, automatically.</summary>
    public string? TmetricLogBackfilledMonth { get; set; }
    /// <summary>The history (see <see cref="TmetricLogHistoryYears"/>) was loaded once, month by month. Reset = load it again.</summary>
    public bool TmetricLogHistoryLoaded { get; set; } = false;
    /// <summary>How many years back the one-time history load goes (TMetric has nothing before the account existed).</summary>
    public int TmetricLogHistoryYears { get; set; } = 5;
    /// <summary>Personal API token, DPAPI-protected (current user + PC).</summary>
    public string? TmetricTokenProtected { get; set; }

    [JsonIgnore]
    public string? TmetricToken
    {
        get => Unprotect(TmetricTokenProtected);
        set => TmetricTokenProtected = Protect(value);
    }

    // Backup of settings.json and todos.json (folder "Sicherungen"), see ConfigBackup.
    public bool AutoBackup { get; set; } = true;
    /// <summary>File name of the backup whose TMetric token the user declined to restore - the start-up warning stays quiet for it.</summary>
    public string? BackupTokenAck { get; set; }

    // Mini mode: small traffic-light pill, details on hover/click
    public bool MiniMode { get; set; } = true;
    public bool AutoExpandAtStart { get; set; } = true;
    public int YellowMinutes { get; set; } = 120;
    public int RedMinutes { get; set; } = 15;

    /// <summary>"Beitreten" appears this many minutes before a meeting starts (and stays until it ends).</summary>
    public int JoinLeadMinutes { get; set; } = 15;
    public int LookaheadDays { get; set; } = 7;
    public int RefreshSeconds { get; set; } = 60;

    // JohnnyAI
    public JohnnyStartMode JohnnyStart { get; set; } = JohnnyStartMode.Ask;
    public bool JohnnyOnlyOnlineMeetings { get; set; } = true;

    // Visibility & behaviour
    public bool HideFromScreenShare { get; set; } = true;
    public bool HideInFullscreen { get; set; } = true;
    public bool ClickThrough { get; set; } = false;
    public bool HotkeysEnabled { get; set; } = true;

    /// <summary>
    /// Meetings the user clicked away ("nicht teilnehmen"), as <see cref="Meeting.Key"/>.
    /// Only hidden in the overlay - Outlook is not touched and no decline is sent.
    /// </summary>
    public List<string> SkippedMeetings { get; set; } = new();

    /// <summary>All calendars whose meetings are merged into one view.</summary>
    public List<CalendarSource> Calendars { get; set; } = new();
    public int IcsRefreshMinutes { get; set; } = 5;

    /// <summary>Single ICS link of versions ≤ 1.2.1 - only read to migrate it into <see cref="Calendars"/>.</summary>
    public string? IcsUrlProtected { get; set; }

    private void Migrate()
    {
        if (Calendars.Count == 0)
        {
            Calendars.Add(string.IsNullOrEmpty(IcsUrlProtected)
                ? new CalendarSource { Name = "Outlook", Kind = CalendarKind.Outlook }
                : new CalendarSource { Name = "Kalender", Kind = CalendarKind.Ics, UrlProtected = IcsUrlProtected });
        }
        IcsUrlProtected = null;

        // Forget skipped meetings that are long over (key starts with the ISO start time).
        SkippedMeetings.RemoveAll(key =>
        {
            var start = key.Split('|')[0];
            return !DateTime.TryParse(start, null, System.Globalization.DateTimeStyles.RoundtripKind, out var when)
                   || when < DateTime.Now.AddDays(-2);
        });
    }

    /// <summary>Calendar links are secrets (anyone with one can read the calendar) -> DPAPI, current user.</summary>
    internal static string? Protect(string? plain) =>
        string.IsNullOrWhiteSpace(plain)
            ? null
            : Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(plain.Trim()), null, DataProtectionScope.CurrentUser));

    internal static string? Unprotect(string? protectedValue)
    {
        if (string.IsNullOrEmpty(protectedValue)) return null;
        try
        {
            var bytes = ProtectedData.Unprotect(Convert.FromBase64String(protectedValue), null, DataProtectionScope.CurrentUser);
            return Encoding.UTF8.GetString(bytes);
        }
        catch { return null; }   // e.g. settings copied from another PC/user
    }

    /// <summary>"--profile name" runs a separate instance with its own settings (testing).</summary>
    public static string? Profile { get; set; }

    private static string Dir => Path.Combine(BaseDir.Value, Profile == null ? "" : "profiles\\" + Profile);

    /// <summary>Folder of settings.json - other data files (todos.json) live next to it.</summary>
    internal static string DataDirectory => Dir;

    /// <summary>
    /// Portable build: settings live in a folder next to the exe so they travel with it
    /// (USB stick, network share). Falls back to %APPDATA% when that folder isn't writable.
    /// </summary>
    private static readonly Lazy<string> BaseDir = new(() =>
    {
        var appData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "NextMeetingOverlay");
#if PORTABLE
        var portable = Path.Combine(AppContext.BaseDirectory, "NextMeetingOverlay-Daten");
        try
        {
            Directory.CreateDirectory(portable);
            var probe = Path.Combine(portable, ".write-test");
            File.WriteAllText(probe, "");
            File.Delete(probe);
            return portable;
        }
        catch { return appData; }
#else
        return appData;
#endif
    });
    private static string FilePath => Path.Combine(Dir, "settings.json");

    private static readonly JsonSerializerOptions Options = new()
    {
        WriteIndented = true,
        Converters = { new JsonStringEnumConverter() }
    };

    public static Settings Load()
    {
        Settings? settings = null;
        try
        {
            if (File.Exists(FilePath))
                settings = JsonSerializer.Deserialize<Settings>(File.ReadAllText(FilePath), Options);
        }
        catch { /* corrupt file -> defaults */ }
        settings ??= new Settings();
        settings.Migrate();
        ConfigBackup.Enabled = settings.AutoBackup;
        return settings;
    }

    internal static string Serialize(Settings settings) => JsonSerializer.Serialize(settings, Options);

    internal static Settings? Deserialize(string json) => JsonSerializer.Deserialize<Settings>(json, Options);

    public void Save()
    {
        if (ConfigBackup.Frozen) return;   // restarting after a restore/import: the files on disk are the truth now
        try
        {
            Directory.CreateDirectory(Dir);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, Options));
        }
        catch { return; /* not critical */ }
        ConfigBackup.Enabled = AutoBackup;
        ConfigBackup.Snapshot("settings");
    }

    /// <summary>Snapshot handed to the Outlook thread so UI toggles can't race with a running read.</summary>
    public Settings Clone() => JsonSerializer.Deserialize<Settings>(JsonSerializer.Serialize(this, Options), Options)!;
}

/// <summary>
/// "Start with Windows" = a Run entry plus an "enabled" mark in Explorer's StartupApproved list
/// (the list behind Settings → Apps → Startup). Newer Windows 11 builds skip Run entries that
/// have no mark there - observed 2026-10-09 on 26H2: the entry existed but was never launched.
/// </summary>
public static class Autostart
{
    private const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string ApprovedKey = @"Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run";
    private const string ValueName = "NextMeetingOverlay";

    // First byte 02 = enabled, 03 = disabled by the user; remaining 11 bytes = timestamp (0 = none).
    private static readonly byte[] EnabledMark = { 0x02, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 };

    private static string Command => $"\"{Environment.ProcessPath}\"";

    public static bool IsEnabled
    {
        get
        {
            using var run = Registry.CurrentUser.OpenSubKey(RunKey);
            if (run?.GetValue(ValueName) is not string) return false;
            using var approved = Registry.CurrentUser.OpenSubKey(ApprovedKey);
            return !(approved?.GetValue(ValueName) is byte[] mark && mark.Length > 0 && (mark[0] & 1) == 1);
        }
    }

    public static void Set(bool enabled)
    {
        using var run = Registry.CurrentUser.CreateSubKey(RunKey);
        using var approved = Registry.CurrentUser.CreateSubKey(ApprovedKey);
        if (enabled)
        {
            run.SetValue(ValueName, Command);
            approved.SetValue(ValueName, EnabledMark, RegistryValueKind.Binary);
        }
        else
        {
            run.DeleteValue(ValueName, false);
            approved.DeleteValue(ValueName, false);
        }
    }

    /// <summary>
    /// At startup: if autostart is on but points to another location (portable exe was moved),
    /// follow the exe; and add the missing approval mark for entries created by older versions.
    /// Never re-enables an entry the user switched off in Windows settings.
    /// </summary>
    public static void Repair()
    {
        try
        {
            using var run = Registry.CurrentUser.OpenSubKey(RunKey, writable: true);
            if (run?.GetValue(ValueName) is not string current) return;
            if (!string.Equals(current, Command, StringComparison.OrdinalIgnoreCase))
                run.SetValue(ValueName, Command);

            using var approved = Registry.CurrentUser.CreateSubKey(ApprovedKey);
            if (approved.GetValue(ValueName) is not byte[])
                approved.SetValue(ValueName, EnabledMark, RegistryValueKind.Binary);
        }
        catch { /* not critical */ }
    }
}
