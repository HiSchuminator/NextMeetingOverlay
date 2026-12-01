using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace NextMeetingOverlay;

/// <summary>One saved copy of settings.json ("settings") or todos.json ("todos").</summary>
public sealed record BackupFile(string Path, DateTime Time, string Kind);

/// <summary>
/// Safety net for the configuration.
/// 1) Automatic copies of settings.json and todos.json in the folder "Sicherungen" next to them - whenever something
///    meaningful changed (moving the window or hiding a meeting does not count). The newest 10, the first and last of every
///    day of the last 14 days and the newest copy that still contained the TMetric token are kept.
/// 2) A password-protected export file (AES-256-GCM, key from the password via PBKDF2) that also works on another PC:
///    the token and the calendar links are taken out of their Windows-account binding (DPAPI) for it.
/// </summary>
public static class ConfigBackup
{
    /// <summary>Set while the app restarts after a restore/import: nothing may overwrite the restored files any more.</summary>
    public static bool Frozen { get; set; }

    /// <summary>The setting "automatically back up" (Settings.AutoBackup), kept here so the todo store can read it too.</summary>
    public static bool Enabled { get; set; } = true;

    private const int KeepNewest = 10;
    private const int KeepDays = 14;
    private static readonly TimeSpan TodoInterval = TimeSpan.FromMinutes(10);
    private const string Stamp = "yyyy-MM-dd_HH-mm-ss";
    private static readonly object Gate = new();
    private static DateTime _lastTodos = DateTime.MinValue;

    // Parts of settings.json that change all the time without being "configuration".
    private static readonly string[] Volatile = { "Left", "Top", "ScreenDevice", "SkippedMeetings" };

    public static string Folder => Path.Combine(Settings.DataDirectory, "Sicherungen");

    private static string SourceFor(string kind) => Path.Combine(Settings.DataDirectory, kind + ".json");

    // ───────────────────────── Automatic copies ─────────────────────────

    /// <summary>All copies of a kind ("settings" or "todos"), newest first.</summary>
    public static List<BackupFile> List(string kind)
    {
        var result = new List<BackupFile>();
        if (!Directory.Exists(Folder)) return result;
        foreach (var file in Directory.GetFiles(Folder, kind + "_*.json"))
        {
            var name = Path.GetFileNameWithoutExtension(file)[(kind.Length + 1)..];
            if (DateTime.TryParseExact(name, Stamp, CultureInfo.InvariantCulture, DateTimeStyles.None, out var time))
                result.Add(new BackupFile(file, time, kind));
        }
        return result.OrderByDescending(b => b.Time).ToList();
    }

    /// <summary>Copies the current file if it changed meaningfully since the newest copy. Never throws - a backup must not get in the way.</summary>
    public static void Snapshot(string kind, bool force = false, bool always = false)
    {
        if (Frozen || (!Enabled && !always) || Settings.Profile == "demo") return;
        lock (Gate)
        {
            try
            {
                var source = SourceFor(kind);
                if (!File.Exists(source)) return;
                if (kind == "todos" && !force && DateTime.Now - _lastTodos < TodoInterval) return;
                var text = File.ReadAllText(source);
                if (string.IsNullOrWhiteSpace(text)) return;

                var existing = List(kind);
                if (existing.Count > 0 && Normalize(kind, text) == Normalize(kind, File.ReadAllText(existing[0].Path)))
                {
                    if (kind == "todos") _lastTodos = DateTime.Now;
                    return;
                }

                Directory.CreateDirectory(Folder);
                var now = DateTime.Now;
                File.WriteAllText(Path.Combine(Folder, $"{kind}_{now.ToString(Stamp, CultureInfo.InvariantCulture)}.json"), text, new UTF8Encoding(false));
                if (kind == "todos") _lastTodos = now;
                Prune(kind);
            }
            catch { /* ignore */ }
        }
    }

    private static string Normalize(string kind, string json)
    {
        if (kind != "settings") return json;
        try
        {
            if (JsonNode.Parse(json) is not JsonObject o) return json;
            foreach (var key in Volatile) o.Remove(key);
            return o.ToJsonString();
        }
        catch { return json; }
    }

    private static void Prune(string kind)
    {
        var files = List(kind);
        var keep = new HashSet<string>(files.Take(KeepNewest).Select(f => f.Path));
        var since = DateTime.Now.Date.AddDays(-KeepDays);
        foreach (var day in files.Where(f => f.Time >= since).GroupBy(f => f.Time.Date))
        {
            keep.Add(day.First().Path);   // newest of the day
            keep.Add(day.Last().Path);    // oldest of the day: the state the day started with
        }
        if (kind == "settings" && files.FirstOrDefault(f => HasToken(Read(f.Path))) is { } withToken)
            keep.Add(withToken.Path);     // last known state with a working TMetric token
        foreach (var f in files.Where(f => !keep.Contains(f.Path)))
            try { File.Delete(f.Path); } catch { }
    }

    private static string Read(string path)
    {
        try { return File.ReadAllText(path); } catch { return ""; }
    }

    private static bool HasToken(string json)
    {
        try { return JsonNode.Parse(json) is JsonObject o && !string.IsNullOrEmpty(o["TmetricTokenProtected"]?.GetValue<string>()); }
        catch { return false; }
    }

    /// <summary>The newest copy of the settings that still had a TMetric token, or null.</summary>
    public static BackupFile? LatestWithToken() => List("settings").FirstOrDefault(b => HasToken(Read(b.Path)));

    /// <summary>One line for the picker: "01.12.2026 08:12 – 2 Kalender, TMetric an, Token vorhanden".</summary>
    public static string Describe(BackupFile backup)
    {
        var when = backup.Time.ToString("dd.MM.yyyy HH:mm", new CultureInfo("de-DE"));
        try
        {
            var node = JsonNode.Parse(File.ReadAllText(backup.Path));
            if (backup.Kind == "todos") return $"{when} – {(node as JsonArray)?.Count ?? 0} Einträge";
            var o = node as JsonObject;
            if (o == null) return when;
            bool tmetric = o["TmetricEnabled"]?.GetValue<bool>() == true;
            int calendars = (o["Calendars"] as JsonArray)?.Count ?? 0;
            return $"{when} – {calendars} Kalender, TMetric {(tmetric ? "an" : "aus")}{(HasToken(o.ToJsonString()) ? ", Token vorhanden" : "")}";
        }
        catch { return when; }
    }

    // ───────────────────────── Restore ─────────────────────────

    /// <summary>Puts a copy back in place of the live file (the current state is saved first). The caller restarts the app afterwards.</summary>
    public static void RestoreFile(BackupFile backup)
    {
        Snapshot(backup.Kind, force: true, always: true);
        File.Copy(backup.Path, SourceFor(backup.Kind), overwrite: true);
    }

    /// <summary>Takes only the TMetric settings (switch, token, log) from a copy into the running settings.</summary>
    public static void RestoreTmetric(Settings current, BackupFile backup)
    {
        var old = Settings.Deserialize(File.ReadAllText(backup.Path));
        if (old == null) return;
        current.TmetricEnabled = old.TmetricEnabled;
        current.TmetricShowMiniTitle = old.TmetricShowMiniTitle;
        current.TmetricShowRunningRow = old.TmetricShowRunningRow;
        current.TmetricLogEnabled = old.TmetricLogEnabled;
        current.TmetricLogHistoryLoaded = old.TmetricLogHistoryLoaded;
        current.TmetricLogHistoryYears = old.TmetricLogHistoryYears;
        current.TmetricLogBackfilledMonth = null;   // fetch this month again once
        current.TmetricTokenProtected = old.TmetricTokenProtected;
    }

    // ───────────────────────── Password-protected export ─────────────────────────

    private static readonly byte[] Magic = Encoding.ASCII.GetBytes("NMOCFG01");
    private const int SaltSize = 16, NonceSize = 12, TagSize = 16, Iterations = 600_000;
    private const string FormatName = "NextMeetingOverlay-Konfiguration";

    /// <summary>Settings, calendar links, TMetric token and todos as one JSON text - secrets in plain text, so only ever stored encrypted.</summary>
    public static string BuildExport(Settings s)
    {
        var node = JsonNode.Parse(Settings.Serialize(s))!.AsObject();
        node.Remove("TmetricTokenProtected");
        var calendars = node["Calendars"] as JsonArray;
        var urls = new JsonArray();
        for (int i = 0; i < s.Calendars.Count; i++)
        {
            urls.Add(s.Calendars[i].Url);
            (calendars?[i] as JsonObject)?.Remove("UrlProtected");
        }
        var todosPath = SourceFor("todos");
        JsonNode? todos = null;
        try { if (File.Exists(todosPath)) todos = JsonNode.Parse(File.ReadAllText(todosPath)); } catch { }
        var root = new JsonObject
        {
            ["Format"] = FormatName,
            ["Version"] = 1,
            ["Erstellt"] = DateTime.Now.ToString("s", CultureInfo.InvariantCulture),
            ["Settings"] = node,
            ["TmetricToken"] = s.TmetricToken,
            ["CalendarUrls"] = urls,
            ["Todos"] = todos ?? new JsonArray(),
        };
        return Indent(root.ToJsonString());
    }

    /// <summary>Pretty-printed copy of a JSON text (via JsonDocument - needs no serializer options).</summary>
    private static string Indent(string json)
    {
        using var doc = JsonDocument.Parse(json);
        return JsonSerializer.Serialize(doc.RootElement, new JsonSerializerOptions { WriteIndented = true });
    }

    /// <summary>Reads an export text back into settings (token and links protected for THIS Windows account) plus the todos JSON.</summary>
    public static (Settings Settings, string TodosJson) ParseExport(string json)
    {
        if (JsonNode.Parse(json) is not JsonObject root || root["Format"]?.GetValue<string>() != FormatName)
            throw new InvalidDataException("Das ist keine Konfigurationsdatei des Overlays.");
        var settings = Settings.Deserialize(root["Settings"]!.ToJsonString())
                       ?? throw new InvalidDataException("Die Einstellungen in der Datei sind nicht lesbar.");
        settings.TmetricToken = root["TmetricToken"]?.GetValue<string>();
        var urls = root["CalendarUrls"] as JsonArray;
        for (int i = 0; i < settings.Calendars.Count; i++)
            if (urls != null && i < urls.Count) settings.Calendars[i].Url = urls[i]?.GetValue<string>();
        var todos = Indent(root["Todos"]?.ToJsonString() ?? "[]");
        return (settings, todos);
    }

    /// <summary>Writes imported settings and todos into the data folder (the current state is saved first). The caller restarts the app afterwards.</summary>
    public static void ApplyImport(Settings imported, string todosJson)
    {
        Snapshot("settings", force: true, always: true);
        Snapshot("todos", force: true, always: true);
        Directory.CreateDirectory(Settings.DataDirectory);
        File.WriteAllText(SourceFor("todos"), todosJson, new UTF8Encoding(false));
        imported.Save();
    }

    /// <summary>File layout: "NMOCFG01" | salt | nonce | tag | ciphertext. The header is authenticated as well.</summary>
    public static byte[] Encrypt(string text, string password)
    {
        var salt = RandomNumberGenerator.GetBytes(SaltSize);
        var nonce = RandomNumberGenerator.GetBytes(NonceSize);
        var key = Rfc2898DeriveBytes.Pbkdf2(password, salt, Iterations, HashAlgorithmName.SHA256, 32);
        var plain = Encoding.UTF8.GetBytes(text);
        var cipher = new byte[plain.Length];
        var tag = new byte[TagSize];
        using (var aes = new AesGcm(key, TagSize))
            aes.Encrypt(nonce, plain, cipher, tag, Magic);
        return Magic.Concat(salt).Concat(nonce).Concat(tag).Concat(cipher).ToArray();
    }

    /// <summary>Throws <see cref="InvalidDataException"/> with a readable message for a wrong password or a damaged file.</summary>
    public static string Decrypt(byte[] file, string password)
    {
        int header = Magic.Length + SaltSize + NonceSize + TagSize;
        if (file.Length < header || !file.AsSpan(0, Magic.Length).SequenceEqual(Magic))
            throw new InvalidDataException("Das ist keine Konfigurationsdatei des Overlays.");
        var salt = file.AsSpan(Magic.Length, SaltSize).ToArray();
        var nonce = file.AsSpan(Magic.Length + SaltSize, NonceSize).ToArray();
        var tag = file.AsSpan(Magic.Length + SaltSize + NonceSize, TagSize).ToArray();
        var cipher = file.AsSpan(header).ToArray();
        var key = Rfc2898DeriveBytes.Pbkdf2(password, salt, Iterations, HashAlgorithmName.SHA256, 32);
        var plain = new byte[cipher.Length];
        try
        {
            using var aes = new AesGcm(key, TagSize);
            aes.Decrypt(nonce, cipher, tag, plain, Magic);
        }
        catch (CryptographicException)
        {
            throw new InvalidDataException("Passwort falsch oder Datei beschädigt.");
        }
        return Encoding.UTF8.GetString(plain);
    }
}
