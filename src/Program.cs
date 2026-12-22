using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OCSigInstaller
{
    static class Program
    {
        private const int ATTACH_PARENT_PROCESS = -1;

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AttachConsole(int dwProcessId);

        [STAThread]
        static int Main(string[] args)
        {
            if (args != null && args.Length > 0)
            {
                // Attach to parent console only when stdout is not redirected to a pipe/file
                try
                {
                    if (!IsStdoutRedirected())
                    {
                        AttachConsole(ATTACH_PARENT_PROCESS);
                    }
                }
                catch
                {
                    // Continue even if console attach fails
                }

                return RunCli(args);
            }

            try
            {
                SetProcessDPIAware();
            }
            catch
            {
                // Ignore on older OS
            }

            try
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm());
                return 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "OC Sig Installer failed to start:\r\n\r\n" + ex.Message + "\r\n\r\n" + ex.ToString(),
                    "OC Sig Installer - Startup Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return 1;
            }
        }

        private static bool IsStdoutRedirected()
        {
            try
            {
                int test = Console.WindowHeight;
                return test <= 0;
            }
            catch
            {
                return true;
            }
        }

        private static int RunCli(string[] args)
        {
            try
            {
                string cmd = args[0].ToLowerInvariant();
                if (cmd == "--help" || cmd == "-h" || cmd == "/?")
                {
                    PrintHelp();
                    return 0;
                }

                OutlookEnvironmentInfo env = OutlookRegistryService.GetEnvironmentInfo();

                if (cmd == "--info")
                {
                    Console.WriteLine("OfficeVersion: " + env.OfficeVersion);
                    Console.WriteLine("DetectedProduct: " + env.DetectedProduct);
                    Console.WriteLine("OutlookBuildVersion: " + env.OutlookBuildVersion);
                    Console.WriteLine("SignaturesPath: " + env.SignaturesPath);
                    Console.WriteLine("DefaultProfile: " + env.DefaultProfile);
                    Console.WriteLine("IsOutlookRunning: " + env.IsOutlookRunning);
                    Console.WriteLine("DisableRoamingSignatures: " + env.DisableRoamingSignatures);
                    Console.WriteLine("HasGlobalMailSettingsOverride: " + env.HasGlobalMailSettingsOverride);
                    if (env.HasGlobalMailSettingsOverride)
                    {
                        Console.WriteLine("GlobalNewSignature: " + env.GlobalNewSignature);
                        Console.WriteLine("GlobalReplySignature: " + env.GlobalReplySignature);
                    }
                    return 0;
                }

                if (cmd == "--list-profiles")
                {
                    List<OutlookProfile> profiles = OutlookRegistryService.GetProfiles(env.OfficeVersion);
                    for (int i = 0; i < profiles.Count; i++)
                    {
                        OutlookProfile p = profiles[i];
                        Console.WriteLine(string.Format("{0}{1} ({2} account(s))",
                            p.Name,
                            p.IsDefault ? " [Default]" : "",
                            p.Accounts.Count));
                    }
                    return 0;
                }

                if (cmd == "--list-accounts")
                {
                    string profileFilter = GetOptionValue(args, "--profile");
                    OutlookProfile profile = FindTargetProfile(env, profileFilter);
                    if (profile == null)
                    {
                        Console.Error.WriteLine("No matching Outlook profile found.");
                        return 1;
                    }
                    Console.WriteLine("Profile: " + profile.Name);
                    for (int i = 0; i < profile.Accounts.Count; i++)
                    {
                        OutlookAccount a = profile.Accounts[i];
                        Console.WriteLine(string.Format("  [{0}] {1} | Display='{2}' | Type={3} | New='{4}' | Reply='{5}'",
                            a.SubkeyName, a.EffectiveEmail, a.DisplayName, a.AccountType, a.NewSignature, a.ReplyForwardSignature));
                    }
                    return 0;
                }

                if (cmd == "--list-signatures")
                {
                    string outDir = GetOptionValue(args, "--dir");
                    string dir = string.IsNullOrEmpty(outDir) ? env.SignaturesPath : outDir;
                    List<SignatureInfo> sigs = SignatureFileService.ListSignatures(dir);
                    Console.WriteLine("SignaturesDir: " + dir);
                    for (int i = 0; i < sigs.Count; i++)
                    {
                        SignatureInfo s = sigs[i];
                        Console.WriteLine(string.Format("  {0} [{1}] ({2} bytes){3}",
                            s.Name, s.FormatsSummary, s.SizeBytes, s.IsRoamingNamed ? " [RoamingNamed]" : ""));
                    }
                    return 0;
                }

                if (cmd == "--install")
                {
                    if (args.Length < 2)
                    {
                        Console.Error.WriteLine("Usage: --install <file.htm> [--name <SigName>] [--out-dir <dir>] [--no-autogen]");
                        return 1;
                    }
                    string sourceFile = args[1];
                    string name = GetOptionValue(args, "--name");
                    if (string.IsNullOrEmpty(name))
                    {
                        name = Path.GetFileNameWithoutExtension(sourceFile);
                    }
                    string outDir = GetOptionValue(args, "--out-dir");
                    string targetDir = string.IsNullOrEmpty(outDir) ? env.SignaturesPath : outDir;
                    bool autoGen = !HasFlag(args, "--no-autogen");

                    SignatureInfo installed = SignatureFileService.InstallSignature(sourceFile, name, targetDir, autoGen);
                    Console.WriteLine(string.Format("Installed '{0}' to '{1}' [{2}]",
                        installed.Name, targetDir, installed.FormatsSummary));
                    return 0;
                }

                if (cmd == "--assign")
                {
                    string email = GetOptionValue(args, "--email");
                    if (string.IsNullOrEmpty(email))
                    {
                        Console.Error.WriteLine("Usage: --assign --email <email> [--profile <name>] [--new <SigName>] [--reply <SigName>]");
                        return 1;
                    }
                    string profileFilter = GetOptionValue(args, "--profile");
                    bool hasNew = HasFlag(args, "--new");
                    bool hasReply = HasFlag(args, "--reply");
                    if (!hasNew && !hasReply)
                    {
                        Console.Error.WriteLine("Specify at least --new <SigName> or --reply <SigName>.");
                        return 1;
                    }

                    OutlookProfile profile = FindTargetProfile(env, profileFilter);
                    if (profile == null)
                    {
                        Console.Error.WriteLine("No matching Outlook profile found.");
                        return 1;
                    }

                    OutlookAccount target = null;
                    for (int i = 0; i < profile.Accounts.Count; i++)
                    {
                        if (string.Equals(profile.Accounts[i].EffectiveEmail, email, StringComparison.OrdinalIgnoreCase))
                        {
                            target = profile.Accounts[i];
                            break;
                        }
                    }

                    if (target == null)
                    {
                        Console.Error.WriteLine(string.Format("Account '{0}' not found in profile '{1}'.", email, profile.Name));
                        return 1;
                    }

                    if (hasNew)
                    {
                        OutlookRegistryService.SetAccountNewSignature(target, GetOptionValue(args, "--new"));
                    }
                    if (hasReply)
                    {
                        OutlookRegistryService.SetAccountReplySignature(target, GetOptionValue(args, "--reply"));
                    }
                    Console.WriteLine(string.Format("Updated '{0}' in profile '{1}': New='{2}', Reply='{3}'",
                        target.EffectiveEmail, profile.Name, target.NewSignature, target.ReplyForwardSignature));
                    return 0;
                }

                if (cmd == "--assign-all")
                {
                    string profileFilter = GetOptionValue(args, "--profile");
                    bool hasNew = HasFlag(args, "--new");
                    bool hasReply = HasFlag(args, "--reply");
                    if (!hasNew && !hasReply)
                    {
                        Console.Error.WriteLine("Specify at least --new <SigName> or --reply <SigName>.");
                        return 1;
                    }

                    OutlookProfile profile = FindTargetProfile(env, profileFilter);
                    if (profile == null)
                    {
                        Console.Error.WriteLine("No matching Outlook profile found.");
                        return 1;
                    }

                    for (int i = 0; i < profile.Accounts.Count; i++)
                    {
                        OutlookAccount a = profile.Accounts[i];
                        if (hasNew)
                        {
                            OutlookRegistryService.SetAccountNewSignature(a, GetOptionValue(args, "--new"));
                        }
                        if (hasReply)
                        {
                            OutlookRegistryService.SetAccountReplySignature(a, GetOptionValue(args, "--reply"));
                        }
                        Console.WriteLine(string.Format("Updated '{0}': New='{1}', Reply='{2}'",
                            a.EffectiveEmail, a.NewSignature, a.ReplyForwardSignature));
                    }
                    return 0;
                }

                if (cmd == "--disable-roaming")
                {
                    if (args.Length < 2)
                    {
                        Console.Error.WriteLine("Usage: --disable-roaming <true|false>");
                        return 1;
                    }
                    bool disable;
                    if (!bool.TryParse(args[1], out disable))
                    {
                        Console.Error.WriteLine("Invalid boolean value. Use true or false.");
                        return 1;
                    }
                    OutlookRegistryService.SetDisableRoamingSignatures(env.OfficeVersion, disable);
                    Console.WriteLine("Set DisableRoamingSignatures to " + disable);
                    return 0;
                }

                Console.Error.WriteLine("Unknown command: " + args[0]);
                PrintHelp();
                return 1;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error: " + ex.Message);
                return 1;
            }
        }

        private static OutlookProfile FindTargetProfile(OutlookEnvironmentInfo env, string profileName)
        {
            List<OutlookProfile> profiles = OutlookRegistryService.GetProfiles(env.OfficeVersion);
            if (profiles.Count == 0) return null;

            if (!string.IsNullOrEmpty(profileName))
            {
                for (int i = 0; i < profiles.Count; i++)
                {
                    if (string.Equals(profiles[i].Name, profileName, StringComparison.OrdinalIgnoreCase))
                    {
                        return profiles[i];
                    }
                }
                return null;
            }

            // Default profile is already sorted first
            return profiles[0];
        }

        private static bool HasFlag(string[] args, string flag)
        {
            for (int i = 0; i < args.Length; i++)
            {
                if (string.Equals(args[i], flag, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private static string GetOptionValue(string[] args, string flag)
        {
            for (int i = 0; i < args.Length - 1; i++)
            {
                if (string.Equals(args[i], flag, StringComparison.OrdinalIgnoreCase))
                {
                    return args[i + 1];
                }
            }
            return "";
        }

        private static void PrintHelp()
        {
            Console.WriteLine("OC Sig Installer - Outlook Classic Signature Manager (2016-2024 / M365)");
            Console.WriteLine();
            Console.WriteLine("Run with no arguments to launch the GUI.");
            Console.WriteLine();
            Console.WriteLine("CLI Commands:");
            Console.WriteLine("  --info");
            Console.WriteLine("  --list-profiles");
            Console.WriteLine("  --list-accounts [--profile <name>]");
            Console.WriteLine("  --list-signatures [--dir <path>]");
            Console.WriteLine("  --install <file.htm> [--name <SigName>] [--out-dir <dir>] [--no-autogen]");
            Console.WriteLine("  --assign --email <email> [--profile <name>] [--new <SigName>] [--reply <SigName>]");
            Console.WriteLine("  --assign-all [--profile <name>] [--new <SigName>] [--reply <SigName>]");
            Console.WriteLine("  --disable-roaming <true|false>");
            Console.WriteLine("  --help");
        }
    }
}
