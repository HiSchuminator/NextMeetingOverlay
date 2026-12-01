using System;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace NextMeetingOverlay;

/// <summary>Menu "Sicherung": automatic copies of the configuration, restore, password-protected export/import (see <see cref="ConfigBackup"/>).</summary>
public partial class MainWindow
{
    private const string BackupTitle = "Nächster Termin – Sicherung";

    /// <summary>At start: take a copy if something changed, and - a moment later - warn if the TMetric token got lost.</summary>
    private void StartBackupChecks()
    {
        ConfigBackup.Snapshot("settings", force: true);
        ConfigBackup.Snapshot("todos", force: true);
        var timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(4) };
        timer.Tick += (_, _) => { timer.Stop(); CheckLostTmetricToken(); };
        timer.Start();
    }

    /// <summary>The token is gone but an older copy still has it: offer to bring the TMetric settings back (once per copy).</summary>
    private void CheckLostTmetricToken()
    {
        if (!_s.AutoBackup || !string.IsNullOrEmpty(_s.TmetricTokenProtected)) return;
        var good = ConfigBackup.LatestWithToken();
        if (good == null || Path.GetFileName(good.Path) == _s.BackupTokenAck) return;

        var answer = MessageBox.Show(
            $"Der TMetric-Token fehlt in den aktuellen Einstellungen. In der Sicherung vom {good.Time:dd.MM.yyyy HH:mm} war er noch vorhanden.\n\n" +
            "TMetric-Einstellungen (Anbindung, Token, Log) aus dieser Sicherung wiederherstellen?\n\n" +
            "„Nein“ lässt alles so; für diese Sicherung wird dann nicht mehr gefragt.",
            BackupTitle, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.Yes);
        if (answer == MessageBoxResult.Yes)
        {
            ConfigBackup.RestoreTmetric(_s, good);
            _s.BackupTokenAck = null;
            _tmetric.Reset();
            _s.Save();
            UpdateDisplay();
            _ = RefreshTmetricAsync();
            ShowInfo("TMetric-Einstellungen wiederhergestellt.");
        }
        else
        {
            _s.BackupTokenAck = Path.GetFileName(good.Path);
            _s.Save();
        }
    }

    private void RestoreSettingsDialog() => RestoreFromBackup("settings", "Einstellungen wiederherstellen",
        "Zu welchem Stand sollen die Einstellungen (Kalender, Filter, TMetric …) zurückkehren?");

    private void RestoreTodosDialog() => RestoreFromBackup("todos", "Todos wiederherstellen",
        "Zu welchem Stand sollen die Todos zurückkehren?");

    private void RestoreFromBackup(string kind, string title, string intro)
    {
        var pick = PickBackup(kind, title, intro);
        if (pick == null) return;
        var answer = MessageBox.Show(
            $"Stand vom {pick.Time:dd.MM.yyyy HH:mm} wiederherstellen?\n\nDer jetzige Stand wird vorher gesichert. Das Overlay startet danach neu.",
            title, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No);
        if (answer != MessageBoxResult.Yes) return;
        try { ConfigBackup.RestoreFile(pick); }
        catch (Exception ex)
        {
            MessageBox.Show("Wiederherstellen nicht möglich: " + ex.Message, title, MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        RestartApp();
    }

    /// <summary>Starts a new instance that waits for this one to end, then quits. Nothing may be saved on the way out.</summary>
    private void RestartApp()
    {
        ConfigBackup.Frozen = true;
        try
        {
            var exe = Environment.ProcessPath;
            if (exe != null)
            {
                var args = "--wait-pid " + Environment.ProcessId + (Settings.Profile != null ? " --profile " + Settings.Profile : "");
                Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(exe)! });
            }
        }
        catch { ShowInfo("Bitte das Overlay von Hand neu starten."); }
        ExitApp();
    }

    private void OpenBackupFolder()
    {
        try { Directory.CreateDirectory(ConfigBackup.Folder); } catch { }
        if (!TryStart(ConfigBackup.Folder)) ShowInfo("Der Sicherungsordner konnte nicht geöffnet werden.");
    }

    private static BackupFile? PickBackup(string kind, string title, string intro)
    {
        var list = ConfigBackup.List(kind);
        if (list.Count == 0)
        {
            MessageBox.Show("Es gibt noch keine Sicherungen.", title, MessageBoxButton.OK, MessageBoxImage.Information);
            return null;
        }
        var box = new ListBox { Height = 240, Margin = new Thickness(0, 8, 0, 10) };
        foreach (var backup in list) box.Items.Add(new ListBoxItem { Content = ConfigBackup.Describe(backup), Tag = backup });
        box.SelectedIndex = 0;

        var ok = new Button { Content = "Wiederherstellen", Width = 130, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
        var cancel = new Button { Content = "Abbrechen", Width = 90, IsCancel = true };
        var footer = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        footer.Children.Add(ok);
        footer.Children.Add(cancel);
        var panel = new StackPanel { Margin = new Thickness(14) };
        panel.Children.Add(new TextBlock { Text = intro, TextWrapping = TextWrapping.Wrap });
        panel.Children.Add(box);
        panel.Children.Add(footer);

        var dialog = new Window
        {
            Title = title, Content = panel, Width = 520, SizeToContent = SizeToContent.Height,
            WindowStartupLocation = WindowStartupLocation.CenterScreen, ResizeMode = ResizeMode.NoResize, Topmost = true,
        };
        ok.Click += (_, _) => { if (box.SelectedItem != null) dialog.DialogResult = true; };
        box.MouseDoubleClick += (_, _) => { if (box.SelectedItem != null) dialog.DialogResult = true; };
        dialog.Loaded += (_, _) => { dialog.Activate(); box.Focus(); };
        return dialog.ShowDialog() == true ? (box.SelectedItem as ListBoxItem)?.Tag as BackupFile : null;
    }

    // ───────────────────────── Password-protected export / import ─────────────────────────

    private void ExportConfig()
    {
        var file = new SaveFileDialog
        {
            Title = "Konfiguration exportieren",
            Filter = "Overlay-Konfiguration (*.nmocfg)|*.nmocfg",
            FileName = $"NextMeetingOverlay-Konfiguration-{DateTime.Now:yyyy-MM-dd}.nmocfg",
            OverwritePrompt = true,
        };
        if (file.ShowDialog() != true) return;
        var password = AskPassword("Konfiguration exportieren",
            "Passwort für die Datei (mindestens 8 Zeichen). Sie enthält Einstellungen, Kalender-Links, TMetric-Token und Todos – nur mit diesem Passwort lesbar. " +
            "Das Passwort wird nirgends gespeichert; ohne es lässt sich die Datei nicht mehr öffnen.", confirm: true);
        if (password == null) return;
        try
        {
            File.WriteAllBytes(file.FileName, ConfigBackup.Encrypt(ConfigBackup.BuildExport(_s), password));
            ShowInfo("Konfiguration exportiert: " + Path.GetFileName(file.FileName));
        }
        catch (Exception ex)
        {
            MessageBox.Show("Export nicht möglich: " + ex.Message, BackupTitle, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void ImportConfig()
    {
        var file = new OpenFileDialog { Title = "Konfiguration importieren", Filter = "Overlay-Konfiguration (*.nmocfg)|*.nmocfg|Alle Dateien|*.*" };
        if (file.ShowDialog() != true) return;
        var password = AskPassword("Konfiguration importieren", "Passwort der Datei:", confirm: false);
        if (password == null) return;

        Settings imported;
        string todos;
        try { (imported, todos) = ConfigBackup.ParseExport(ConfigBackup.Decrypt(File.ReadAllBytes(file.FileName), password)); }
        catch (Exception ex) when (ex is InvalidDataException or System.Text.Json.JsonException or IOException)
        {
            MessageBox.Show(ex.Message, BackupTitle, MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        var answer = MessageBox.Show(
            "Einstellungen und Todos werden durch den Inhalt der Datei ersetzt. Der jetzige Stand wird vorher gesichert. Das Overlay startet danach neu.\n\nFortfahren?",
            BackupTitle, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No);
        if (answer != MessageBoxResult.Yes) return;
        try { ConfigBackup.ApplyImport(imported, todos); }
        catch (Exception ex)
        {
            MessageBox.Show("Import nicht möglich: " + ex.Message, BackupTitle, MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        RestartApp();
    }

    /// <summary>Hidden password input; with <paramref name="confirm"/> twice, at least 8 characters.</summary>
    private static string? AskPassword(string title, string intro, bool confirm)
    {
        var first = new PasswordBox { Margin = new Thickness(0, 8, 0, 4), Padding = new Thickness(3) };
        var second = confirm ? new PasswordBox { Margin = new Thickness(0, 0, 0, 4), Padding = new Thickness(3) } : null;
        var status = new TextBlock { Foreground = Brushes.Firebrick, FontSize = 11, TextWrapping = TextWrapping.Wrap, MinHeight = 16, Margin = new Thickness(0, 0, 0, 8) };
        var ok = new Button { Content = "OK", Width = 90, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
        var cancel = new Button { Content = "Abbrechen", Width = 90, IsCancel = true };
        var footer = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        footer.Children.Add(ok);
        footer.Children.Add(cancel);

        var panel = new StackPanel { Margin = new Thickness(14) };
        panel.Children.Add(new TextBlock { Text = intro, TextWrapping = TextWrapping.Wrap });
        panel.Children.Add(first);
        if (second != null)
        {
            panel.Children.Add(new TextBlock { Text = "Zur Kontrolle noch einmal:", FontSize = 11, Foreground = Brushes.DimGray });
            panel.Children.Add(second);
        }
        panel.Children.Add(status);
        panel.Children.Add(footer);

        var dialog = new Window
        {
            Title = title, Content = panel, Width = 460, SizeToContent = SizeToContent.Height,
            WindowStartupLocation = WindowStartupLocation.CenterScreen, ResizeMode = ResizeMode.NoResize, Topmost = true,
        };
        ok.Click += (_, _) =>
        {
            if (second != null)
            {
                if (first.Password.Length < 8) { status.Text = "Bitte mindestens 8 Zeichen."; return; }
                if (first.Password != second.Password) { status.Text = "Die beiden Eingaben sind nicht gleich."; return; }
            }
            else if (first.Password.Length == 0) return;
            dialog.DialogResult = true;
        };
        dialog.Loaded += (_, _) => { dialog.Activate(); first.Focus(); };
        return dialog.ShowDialog() == true ? first.Password : null;
    }
}
