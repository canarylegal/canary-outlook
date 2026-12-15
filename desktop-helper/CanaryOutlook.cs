using System;
using System.Diagnostics;
using System.ComponentModel;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: System.Reflection.AssemblyVersion("1.1.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.1.0.0")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

namespace CanaryOutlook
{
    public sealed class HelperException : Exception
    {
        public HelperException(string message) : base(message) { }
    }

    public static class Failure
    {
        public static string Describe(string stage, Exception error)
        {
            if (error is HelperException) return error.Message;
            string advice;
            if (stage == "download")
                advice = "The helper could not download the email. Check this PC's connection, proxy and security software, then try again from Canary.";
            else if (stage == "Outlook launch")
                advice = "The email downloaded, but Windows could not open the email in your selected Outlook. Open Outlook normally, then check the Outlook choice in the helper setup.";
            else if (stage == "email protection")
                advice = "The email downloaded, but Windows could not mark it as an Internet file. Check access to the Canary cache folder. Outlook has not been started.";
            else
                advice = "The helper could not read its settings or prepare its cache. Run the helper setup again and check access to your local application data folder.";
            // Only allowlisted type names and numeric codes; never exception messages, URLs or tokens.
            string code = "HRESULT 0x" + error.HResult.ToString("X8");
            for (Exception cause = error; cause != null; cause = cause.InnerException)
            {
                var network = cause as WebException;
                if (network != null) code += "; network " + network.Status;
                var windows = cause as Win32Exception;
                if (windows != null) code += "; Windows " + windows.NativeErrorCode;
                if (cause is OperationCanceledException) code += "; timed out";
                if (cause is System.Security.Authentication.AuthenticationException) code += "; TLS authentication failed";
            }
            return advice + "\r\n\r\nStep: " + stage + " (" + code + ").";
        }
    }

    public static class Handoff
    {
        public const long MaxBytes = 100L * 1024 * 1024;
        public static string Origin(string value)
        {
            Uri u;
            if (!Uri.TryCreate(value, UriKind.Absolute, out u) || u.Scheme != "https" ||
                u.UserInfo != "" || u.Query != "" || u.Fragment != "" || u.AbsolutePath != "/")
                throw new HelperException("Enter the HTTPS address of your Canary site, without a path.");
            return u.GetLeftPart(UriPartial.Authority);
        }

        public static Uri DownloadUri(string argument, string configuredOrigin)
        {
            // Restrict the wire format before URL decoding; quoted command arguments cannot be injected.
            if (argument == null || argument.Length > 16000 ||
                !Regex.IsMatch(argument, @"\Acanary-outlook://open/\?url=[A-Za-z0-9%_.!~*'()-]+\z"))
                throw new HelperException("Invalid Canary opening link.");
            string raw = Uri.UnescapeDataString(argument.Substring("canary-outlook://open/?url=".Length));
            Uri u;
            if (!Uri.TryCreate(raw, UriKind.Absolute, out u) || u.Scheme != "https" ||
                u.UserInfo != "" || u.Fragment != "" ||
                !String.Equals(u.GetLeftPart(UriPartial.Authority), Origin(configuredOrigin), StringComparison.OrdinalIgnoreCase))
                throw new HelperException("This opening link is not from your configured Canary site.");
            // Compare raw URL too: reject normalization tricks, encoded path separators and extra queries.
            string uuid = @"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}";
            string endpoint = @"/api/cases/" + uuid + @"/files/" + uuid + @"/eml-open\?token=[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+";
            string authority = u.GetLeftPart(UriPartial.Authority);
            if (!Regex.IsMatch(raw, @"\A" + Regex.Escape(authority) + endpoint + @"\z"))
                throw new HelperException("This is not a saved-email opening link.");
            return u;
        }

        public static async Task Download(HttpClient http, Uri url, string destination)
        {
            bool created = false;
            try
            {
                using (var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(120)))
                using (HttpResponseMessage response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, deadline.Token))
                {
                    if (response.StatusCode != HttpStatusCode.OK)
                        throw new HelperException("The email download was refused (HTTP " + (int)response.StatusCode + "). Reopen it in Canary and try again.");
                    if (response.Content.Headers.ContentType == null ||
                        response.Content.Headers.ContentType.MediaType != "message/rfc822" ||
                        response.Content.Headers.ContentLength > MaxBytes)
                        throw new HelperException("Canary did not return a supported email file (maximum 100 MB).");
                    using (Stream input = await response.Content.ReadAsStreamAsync())
                    using (FileStream output = new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        created = true;
                        byte[] buffer = new byte[65536];
                        long total = 0;
                        int count;
                        while ((count = await input.ReadAsync(buffer, 0, buffer.Length, deadline.Token)) != 0)
                        {
                            total += count;
                            if (total > MaxBytes) throw new HelperException("The email exceeds the 100 MB opening limit.");
                            await output.WriteAsync(buffer, 0, count, deadline.Token);
                        }
                        if (total == 0) throw new HelperException("Canary returned an empty email file.");
                    }
                }
            }
            catch { if (created && File.Exists(destination)) File.Delete(destination); throw; }
        }

        public static string InternetZonePath(string file)
        {
            string full = Path.GetFullPath(file);
            // Device syntax supports NTFS streams without treating the second colon as a drive.
            return (full.StartsWith(@"\\") ? @"\\?\UNC\" + full.Substring(2) : @"\\?\" + full) + ":Zone.Identifier";
        }

        public static void MarkInternetFile(string file)
        {
            File.WriteAllText(InternetZonePath(file), "[ZoneTransfer]\r\nZoneId=3\r\n");
        }

        public static ProcessStartInfo LaunchInfo(string outlook, string eml)
        {
            if (!Path.IsPathRooted(outlook) || !String.Equals(Path.GetFileName(outlook), "OUTLOOK.EXE", StringComparison.OrdinalIgnoreCase) ||
                !Path.IsPathRooted(eml) || !eml.EndsWith(".eml", StringComparison.OrdinalIgnoreCase) ||
                outlook.IndexOf('"') >= 0 || eml.IndexOf('"') >= 0)
                throw new HelperException("Invalid classic Outlook installation or email path.");
            return new ProcessStartInfo(outlook, "/eml \"" + eml + "\"") { UseShellExecute = false };
        }
    }

    // Use the installed package's file activation contract, never an arbitrary executable,
    // a version-specific WindowsApps path, or the user's default .eml association.
    public static class NewOutlook
    {
        public const string PackageFamily = "Microsoft.OutlookForWindows_8wekyb3d8bbwe";
        public const string AppId = PackageFamily + "!Microsoft.OutlookforWindows";

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        static extern int GetPackagesByPackageFamily(string family, ref uint count, IntPtr names, ref uint length, IntPtr buffer);
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct FileActivation
        {
            public uint cbSize, fMask;
            public IntPtr hwnd;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpVerb;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpFile;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpParameters;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpDirectory;
            public int nShow;
            public IntPtr hInstApp, lpIDList;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpClass;
            public IntPtr hkeyClass;
            public uint dwHotKey;
            public IntPtr hIcon, hProcess;
        }
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        static extern bool ShellExecuteEx(ref FileActivation info);

        static string RegisteredClass()
        {
            using (RegistryKey choices = Registry.ClassesRoot.OpenSubKey(@".eml\OpenWithProgids"))
            {
                if (choices == null) return null;
                foreach (string name in choices.GetValueNames())
                {
                    if (!Regex.IsMatch(name, @"\AAppX[a-zA-Z0-9]+\z")) continue;
                    using (RegistryKey app = Registry.ClassesRoot.OpenSubKey(name + @"\Application"))
                        if (app != null && String.Equals(Convert.ToString(app.GetValue("AppUserModelID")), AppId, StringComparison.Ordinal)) return name;
                }
            }
            return null;
        }

        public static bool IsInstalled()
        {
            uint count = 0, length = 0;
            int result = GetPackagesByPackageFamily(PackageFamily, ref count, IntPtr.Zero, ref length, IntPtr.Zero);
            if (result != 0 && result != 122) throw new Win32Exception(result);
            return count > 0 && RegisteredClass() != null;
        }

        public static string EmailPath(string path)
        {
            // Only a local regular .eml, not a URL, UNC share, NTFS stream or device path.
            if (String.IsNullOrEmpty(path) || !Regex.IsMatch(path, @"\A[A-Za-z]:\\") ||
                path.Substring(2).IndexOf(':') >= 0 || path.IndexOf('"') >= 0 ||
                path.IndexOf('\r') >= 0 || path.IndexOf('\n') >= 0 ||
                !path.EndsWith(".eml", StringComparison.OrdinalIgnoreCase))
                throw new HelperException("Invalid saved-email path.");
            return Path.GetFullPath(path);
        }

        public static FileActivation Request(string progId, string appId, string path)
        {
            if (appId != AppId || progId == null || !Regex.IsMatch(progId, @"\AAppX[a-zA-Z0-9]+\z"))
                throw new HelperException("New Outlook's email file registration is unavailable. Repair New Outlook or select Classic Outlook in helper setup.");
            return new FileActivation {
                cbSize = (uint)Marshal.SizeOf(typeof(FileActivation)),
                // Explicit class + synchronous dispatch + our own error reporting. Security
                // prompts and Internet-zone checks remain enabled. No command interpreter.
                fMask = 0x00000001 | 0x00000100 | 0x00000400,
                lpClass = progId, lpVerb = "open", lpFile = EmailPath(path), nShow = 1
            };
        }

        public static void Open(string path)
        {
            path = EmailPath(path);
            if (!File.Exists(path)) throw new HelperException("The saved email could not be found. Reopen it from Canary.");
            if (!IsInstalled()) throw new HelperException("New Outlook with .eml support is not installed for this Windows account. Install it or select Classic Outlook in helper setup.");
            FileActivation request = Request(RegisteredClass(), AppId, path);
            if (!ShellExecuteEx(ref request)) throw new Win32Exception(Marshal.GetLastWin32Error());
        }
    }

    public static class ClientChoice
    {
        public static string Parse(string value)
        {
            if (value == null) return "classic"; // Existing installations keep their behaviour.
            value = value.Trim();
            if (value != "classic" && value != "new") throw new HelperException("Invalid Outlook choice. Run the helper setup again.");
            return value;
        }
    }

    public static class Program
    {
        static readonly string Root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Canary", "ClassicOutlook");
        static readonly string Exe = Path.Combine(Root, "CanaryOutlook.exe");
        static string stage = "setup";
        const string Protocol = @"Software\Classes\canary-outlook";

        [STAThread]
        public static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            try
            {
                if (args.Length == 0) { Setup(); return 0; }
                if (args.Length == 2 && args[0] == "--install-new") { Install(args[1], "new", ""); return 0; }
                if (args.Length == 1 && args[0] == "--uninstall") { Uninstall(); return 0; }
                if (args.Length != 1) throw new HelperException("Invalid opening request.");
                Open(args[0]).GetAwaiter().GetResult();
                return 0;
            }
            catch (Exception e)
            {
                // Never display/log request URLs, signed tokens, or raw HTTP exceptions.
                string detail = Failure.Describe(stage, e);
                MessageBox.Show(detail, "Canary — Open in Outlook", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }
        }

        static string FindOutlook()
        {
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
            using (RegistryKey key = root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"))
            {
                string candidate = key == null ? "" : Convert.ToString(key.GetValue("")).Trim('"');
                if (File.Exists(candidate)) return candidate;
            }
            return "";
        }

        static string ReadClient()
        {
            string file = Path.Combine(Root, "client.txt");
            return ClientChoice.Parse(File.Exists(file) ? File.ReadAllText(file) : null);
        }

        static void Install(string origin, string client, string outlook)
        {
            string site = Handoff.Origin(origin.Trim());
            client = ClientChoice.Parse(client);
            string app = "";
            if (client == "new")
            {
                if (!NewOutlook.IsInstalled()) throw new HelperException("New Outlook is not installed for this Windows account.");
            }
            else
            {
                app = Path.GetFullPath(outlook.Trim().Trim('"'));
                Handoff.LaunchInfo(app, Path.Combine(Root, "message.eml"));
                if (!File.Exists(app)) throw new HelperException("Select the installed classic OUTLOOK.EXE.");
            }
            using (RegistryKey existing = Registry.CurrentUser.OpenSubKey(Protocol + @"\shell\open\command"))
            {
                string command = existing == null ? "" : Convert.ToString(existing.GetValue(""));
                if (command != "" && command != "\"" + Exe + "\" \"%1\"")
                    throw new HelperException("Another application owns canary-outlook links. Remove its registration before installing this helper.");
            }
            Directory.CreateDirectory(Root);
            string current = Application.ExecutablePath;
            if (!String.Equals(current, Exe, StringComparison.OrdinalIgnoreCase)) File.Copy(current, Exe, true);
            File.WriteAllText(Path.Combine(Root, "origin.txt"), site);
            // Retain the previous Classic executable when switching to New Outlook.
            if (client == "classic") File.WriteAllText(Path.Combine(Root, "outlook.txt"), app);
            File.WriteAllText(Path.Combine(Root, "client.txt"), client);
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Protocol))
            {
                key.SetValue("", "URL:Canary Outlook opener");
                key.SetValue("URL Protocol", "");
                using (RegistryKey command = key.CreateSubKey(@"shell\open\command")) command.SetValue("", "\"" + Exe + "\" \"%1\"");
            }
        }

        static void Setup()
        {
            using (Form form = new Form { Text = "Canary — Outlook setup", Width = 590, Height = 365, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, StartPosition = FormStartPosition.CenterScreen })
            {
                Label help = new Label { Left = 20, Top = 15, Width = 540, Height = 50, Text = "Open saved Canary emails in Classic or New Outlook. Install once for this Windows account. Your default email application is not changed." };
                Label label = new Label { Left = 20, Top = 75, Width = 300, Text = "Canary site address (HTTPS)" };
                TextBox origin = new TextBox { Left = 20, Top = 100, Width = 530 };
                Label choiceLabel = new Label { Left = 20, Top = 140, Width = 300, Text = "Open saved emails with" };
                ComboBox choice = new ComboBox { Left = 20, Top = 165, Width = 530, DropDownStyle = ComboBoxStyle.DropDownList };
                choice.Items.AddRange(new object[] { "Classic Outlook", "New Outlook" });
                choice.SelectedIndex = ReadClient() == "new" ? 1 : 0;
                Label ol = new Label { Left = 20, Top = 205, Width = 300, Text = "Classic Outlook executable" };
                TextBox outlook = new TextBox { Left = 20, Top = 230, Width = 530, Text = FindOutlook() };
                string savedOutlook = Path.Combine(Root, "outlook.txt");
                if (File.Exists(savedOutlook)) outlook.Text = File.ReadAllText(savedOutlook);
                EventHandler updateChoice = delegate { ol.Visible = outlook.Visible = choice.SelectedIndex == 0; };
                choice.SelectedIndexChanged += updateChoice;
                updateChoice(null, EventArgs.Empty);
                if (File.Exists(Path.Combine(Root, "origin.txt"))) origin.Text = File.ReadAllText(Path.Combine(Root, "origin.txt"));
                Button install = new Button { Left = 430, Top = 280, Width = 120, Text = "Install helper" };
                install.Click += delegate
                {
                    try
                    {
                        Install(origin.Text, choice.SelectedIndex == 1 ? "new" : "classic", outlook.Text);
                        MessageBox.Show("Installed. Return to Canary and choose Open in Outlook. Allow the browser to open the helper when prompted.", "Canary");
                        form.Close();
                    }
                    catch (Exception e) { MessageBox.Show(Failure.Describe("setup", e), "Canary setup"); }
                };
                form.Controls.AddRange(new Control[] { help, label, origin, choiceLabel, choice, ol, outlook, install });
                Application.Run(form);
            }
        }

        static void Uninstall()
        {
            if (MessageBox.Show("Remove the Canary Outlook link registration and cached email copies?", "Canary", MessageBoxButtons.YesNo) != DialogResult.Yes) return;
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Protocol + @"\shell\open\command"))
            {
                if (key != null && Convert.ToString(key.GetValue("")) != "\"" + Exe + "\" \"%1\"")
                    throw new HelperException("The protocol is now owned by another application; it has not been removed.");
            }
            Registry.CurrentUser.DeleteSubKeyTree(Protocol, false);
            foreach (string name in new[] { "origin.txt", "outlook.txt", "client.txt" }) File.Delete(Path.Combine(Root, name));
            string cache = Path.Combine(Root, "Cache");
            if (Directory.Exists(cache)) foreach (string file in Directory.GetFiles(cache, "*.eml")) { try { File.Delete(file); } catch (IOException) { } }
            MessageBox.Show("Unregistered. You may now delete the ClassicOutlook folder in your local Canary application data.", "Canary");
        }

        static async Task Open(string argument)
        {
            if (!File.Exists(Path.Combine(Root, "origin.txt"))) throw new HelperException("Run CanaryOutlook.exe first to set up this Windows computer.");
            Uri url = Handoff.DownloadUri(argument, File.ReadAllText(Path.Combine(Root, "origin.txt")));
            string client = ReadClient();
            string outlook = client == "classic" ? File.ReadAllText(Path.Combine(Root, "outlook.txt")).Trim() : "";
            if (client == "new" && !NewOutlook.IsInstalled()) throw new HelperException("New Outlook is not installed. Run the helper setup again.");
            if (client == "classic" && !File.Exists(outlook)) throw new HelperException("Classic Outlook was not found. Run the helper setup again.");
            string cache = Path.Combine(Root, "Cache");
            Directory.CreateDirectory(cache);
            foreach (string old in Directory.GetFiles(cache, "*.eml"))
                if (File.GetLastWriteTimeUtc(old) < DateTime.UtcNow.AddDays(-1)) { try { File.Delete(old); } catch (IOException) { } }
            string file = Path.Combine(cache, Guid.NewGuid().ToString("N") + ".eml");
            stage = "download";
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            using (HttpClientHandler handler = new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false, UseDefaultCredentials = false })
            using (HttpClient http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(120) })
            {
                http.DefaultRequestHeaders.UserAgent.ParseAdd("Canary-Outlook-Helper/1.1");
                await Handoff.Download(http, url, file).ConfigureAwait(false);
            }
            // Retain Internet-zone handling instead of treating server content as a local trusted document.
            stage = "email protection";
            Handoff.MarkInternetFile(file);
            stage = "Outlook launch";
            if (client == "classic") Process.Start(Handoff.LaunchInfo(outlook, file));
            else
            {
                Exception failure = null;
                Thread launch = new Thread(delegate() { try { NewOutlook.Open(file); } catch (Exception error) { failure = error; } });
                launch.SetApartmentState(ApartmentState.STA);
                launch.Start();
                launch.Join();
                if (failure != null) throw failure;
            }
        }
    }
}
