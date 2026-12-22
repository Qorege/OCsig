using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Win32;

namespace OCSigInstaller
{
    public static class OutlookRegistryService
    {
        public const string AccountProfilesGuid = "9375CFF0413111d3B88A00104B2A6676";
        public const string NoneSignatureLabel = "(none)";

        public static string DetectOfficeVersion()
        {
            List<Version> candidates = new List<Version>();
            using (RegistryKey officeKey = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office", false))
            {
                if (officeKey != null)
                {
                    string[] subkeys = officeKey.GetSubKeyNames();
                    for (int i = 0; i < subkeys.Length; i++)
                    {
                        string name = subkeys[i];
                        Version ver;
                        if (Version.TryParse(name, out ver) && ver.Major >= 16)
                        {
                            using (RegistryKey profilesKey = officeKey.OpenSubKey(name + @"\Outlook\Profiles", false))
                            {
                                if (profilesKey != null)
                                {
                                    candidates.Add(ver);
                                }
                            }
                        }
                    }
                }
            }

            if (candidates.Count == 0)
            {
                return "16.0";
            }

            candidates.Sort();
            Version latest = candidates[candidates.Count - 1];
            return string.Format(CultureInfo.InvariantCulture, "{0}.{1}", latest.Major, latest.Minor);
        }

        public static OutlookEnvironmentInfo GetEnvironmentInfo()
        {
            OutlookEnvironmentInfo info = new OutlookEnvironmentInfo();
            info.OfficeVersion = DetectOfficeVersion();
            info.SignaturesPath = GetSignaturesPath(info.OfficeVersion);
            info.DefaultProfile = GetDefaultProfile(info.OfficeVersion);
            info.IsOutlookRunning = IsOutlookRunning();
            info.DisableRoamingSignatures = GetDisableRoamingSignatures(info.OfficeVersion);

            string globalNew;
            string globalReply;
            ReadGlobalMailSettings(info.OfficeVersion, out globalNew, out globalReply);
            info.GlobalNewSignature = globalNew;
            info.GlobalReplySignature = globalReply;
            info.HasGlobalMailSettingsOverride = !string.IsNullOrEmpty(globalNew) || !string.IsNullOrEmpty(globalReply);

            DetectProductAndBuild(info);
            return info;
        }

        private static void DetectProductAndBuild(OutlookEnvironmentInfo info)
        {
            string buildVersion = "";
            string productIds = "";
            string exePath = "";

            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };
            for (int v = 0; v < views.Length; v++)
            {
                try
                {
                    using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, views[v]))
                    {
                        if (string.IsNullOrEmpty(buildVersion))
                        {
                            using (RegistryKey ctr = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", false))
                            {
                                if (ctr != null)
                                {
                                    object verObj = ctr.GetValue("VersionToReport");
                                    if (verObj != null)
                                    {
                                        buildVersion = verObj.ToString().Trim();
                                    }
                                    object prodObj = ctr.GetValue("ProductReleaseIds");
                                    if (prodObj != null)
                                    {
                                        productIds = prodObj.ToString().Trim();
                                    }
                                }
                            }
                        }

                        if (string.IsNullOrEmpty(exePath))
                        {
                            using (RegistryKey appPath = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE", false))
                            {
                                if (appPath != null)
                                {
                                    object pathObj = appPath.GetValue("");
                                    if (pathObj != null)
                                    {
                                        string candidate = pathObj.ToString().Trim().Trim('"');
                                        if (!string.IsNullOrEmpty(candidate) && File.Exists(candidate))
                                        {
                                            exePath = candidate;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                catch
                {
                    // Ignore inaccessible registry views
                }
            }

            if (string.IsNullOrEmpty(buildVersion) && !string.IsNullOrEmpty(exePath))
            {
                try
                {
                    FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(exePath);
                    if (!string.IsNullOrEmpty(fvi.ProductVersion))
                    {
                        buildVersion = fvi.ProductVersion.Trim();
                    }
                    else if (!string.IsNullOrEmpty(fvi.FileVersion))
                    {
                        buildVersion = fvi.FileVersion.Trim();
                    }
                }
                catch
                {
                    // Ignore version read failures
                }
            }

            info.OutlookBuildVersion = buildVersion;
            info.OutlookExePath = exePath;

            string friendly = "Outlook Classic";
            if (!string.IsNullOrEmpty(productIds))
            {
                string upper = productIds.ToUpperInvariant();
                if (upper.Contains("O365") || upper.Contains("365"))
                {
                    friendly = "Microsoft 365 / Outlook Classic";
                }
                else if (upper.Contains("2024"))
                {
                    friendly = "Outlook 2024 Classic";
                }
                else if (upper.Contains("2021"))
                {
                    friendly = "Outlook 2021 Classic";
                }
                else if (upper.Contains("2019"))
                {
                    friendly = "Outlook 2019 Classic";
                }
                else if (upper.Contains("2016"))
                {
                    friendly = "Outlook 2016 Classic";
                }
                else
                {
                    friendly = "Outlook Classic (Office " + info.OfficeVersion + ")";
                }
            }
            else if (!string.IsNullOrEmpty(buildVersion))
            {
                friendly = "Outlook Classic (Office " + info.OfficeVersion + ")";
            }
            else
            {
                friendly = "Outlook Classic (2016-2024 / M365)";
            }

            if (!string.IsNullOrEmpty(buildVersion))
            {
                info.DetectedProduct = string.Format("{0} ({1})", friendly, buildVersion);
            }
            else
            {
                info.DetectedProduct = friendly;
            }
        }

        public static string GetSignaturesPath(string officeVersion)
        {
            string folderValue = "Signatures";
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Common\General", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath, false))
            {
                if (key != null)
                {
                    string read = ReadOutlookString(key, "Signatures");
                    if (!string.IsNullOrEmpty(read))
                    {
                        folderValue = read;
                    }
                }
            }

            if (Path.IsPathRooted(folderValue))
            {
                return folderValue;
            }

            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(Path.Combine(appData, "Microsoft"), folderValue);
        }

        public static string GetDefaultProfile(string officeVersion)
        {
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Outlook", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath, false))
            {
                if (key != null)
                {
                    return ReadOutlookString(key, "DefaultProfile");
                }
            }
            return "";
        }

        public static bool IsOutlookRunning()
        {
            try
            {
                Process[] procs = Process.GetProcessesByName("OUTLOOK");
                return procs != null && procs.Length > 0;
            }
            catch
            {
                return false;
            }
        }

        public static bool GetDisableRoamingSignatures(string officeVersion)
        {
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Outlook\Setup", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath, false))
            {
                if (key != null)
                {
                    object val1 = key.GetValue("DisableRoamingSignatures");
                    object val2 = key.GetValue("DisableRoamingSignaturesTemporaryToggle");
                    if (IsDwordOne(val1) || IsDwordOne(val2))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        public static void SetDisableRoamingSignatures(string officeVersion, bool disable)
        {
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Outlook\Setup", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(regPath))
            {
                if (key == null)
                {
                    throw new InvalidOperationException("Unable to open Outlook Setup registry key.");
                }
                int dwordVal = disable ? 1 : 0;
                key.SetValue("DisableRoamingSignatures", dwordVal, RegistryValueKind.DWord);
                key.SetValue("DisableRoamingSignaturesTemporaryToggle", dwordVal, RegistryValueKind.DWord);
            }
        }

        private static bool IsDwordOne(object value)
        {
            if (value == null) return false;
            if (value is int) return ((int)value) == 1;
            int parsed;
            if (int.TryParse(value.ToString(), out parsed))
            {
                return parsed == 1;
            }
            return false;
        }

        public static void ReadGlobalMailSettings(string officeVersion, out string newSignature, out string replySignature)
        {
            newSignature = "";
            replySignature = "";
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Common\MailSettings", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath, false))
            {
                if (key != null)
                {
                    newSignature = ReadOutlookString(key, "NewSignature");
                    replySignature = ReadOutlookString(key, "ReplySignature");
                }
            }
        }

        public static void ClearGlobalMailSettingsOverride(string officeVersion)
        {
            string regPath = string.Format(@"Software\Microsoft\Office\{0}\Common\MailSettings", officeVersion);
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath, true))
            {
                if (key != null)
                {
                    key.DeleteValue("NewSignature", false);
                    key.DeleteValue("ReplySignature", false);
                }
            }
        }

        public static List<OutlookProfile> GetProfiles(string officeVersion)
        {
            List<OutlookProfile> profiles = new List<OutlookProfile>();
            string defaultProfile = GetDefaultProfile(officeVersion);
            string profilesRoot = string.Format(@"Software\Microsoft\Office\{0}\Outlook\Profiles", officeVersion);

            using (RegistryKey rootKey = Registry.CurrentUser.OpenSubKey(profilesRoot, false))
            {
                if (rootKey == null)
                {
                    return profiles;
                }

                string[] profileNames = rootKey.GetSubKeyNames();
                Array.Sort(profileNames, StringComparer.OrdinalIgnoreCase);

                for (int i = 0; i < profileNames.Length; i++)
                {
                    string profileName = profileNames[i];
                    OutlookProfile profile = new OutlookProfile();
                    profile.Name = profileName;
                    profile.IsDefault = !string.IsNullOrEmpty(defaultProfile) &&
                                        string.Equals(profileName, defaultProfile, StringComparison.OrdinalIgnoreCase);
                    profile.Accounts = ReadProfileAccounts(officeVersion, profileName);
                    profiles.Add(profile);
                }
            }

            // Put default profile first
            profiles.Sort(delegate(OutlookProfile a, OutlookProfile b)
            {
                if (a.IsDefault != b.IsDefault)
                {
                    return a.IsDefault ? -1 : 1;
                }
                return string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            });

            return profiles;
        }

        private class RawAccountEntry
        {
            public string SubkeyName;
            public string RegistryPath;
            public string AccountName;
            public string Email;
            public string DisplayName;
            public string ServiceName;
            public string ImapServer;
            public string Pop3Server;
            public string SmtpServer;
            public string NewSignature;
            public string ReplyForwardSignature;
        }

        private static List<OutlookAccount> ReadProfileAccounts(string officeVersion, string profileName)
        {
            List<OutlookAccount> accounts = new List<OutlookAccount>();
            string accountsRegPath = string.Format(@"Software\Microsoft\Office\{0}\Outlook\Profiles\{1}\{2}",
                officeVersion, profileName, AccountProfilesGuid);

            List<RawAccountEntry> rawEntries = new List<RawAccountEntry>();
            HashSet<string> emailsWithExplicitField = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            using (RegistryKey accountsKey = Registry.CurrentUser.OpenSubKey(accountsRegPath, false))
            {
                if (accountsKey == null)
                {
                    return accounts;
                }

                string[] subkeys = accountsKey.GetSubKeyNames();
                Array.Sort(subkeys, StringComparer.OrdinalIgnoreCase);

                for (int i = 0; i < subkeys.Length; i++)
                {
                    string subkeyName = subkeys[i];
                    using (RegistryKey sub = accountsKey.OpenSubKey(subkeyName, false))
                    {
                        if (sub == null) continue;

                        RawAccountEntry entry = new RawAccountEntry();
                        entry.SubkeyName = subkeyName;
                        entry.RegistryPath = accountsRegPath + "\\" + subkeyName;
                        entry.AccountName = ReadOutlookString(sub, "Account Name");
                        entry.Email = ReadOutlookString(sub, "Email");
                        entry.DisplayName = ReadOutlookString(sub, "Display Name");
                        entry.ServiceName = ReadOutlookString(sub, "Service Name");
                        entry.ImapServer = ReadOutlookString(sub, "IMAP Server");
                        entry.Pop3Server = ReadOutlookString(sub, "POP3 Server");
                        entry.SmtpServer = ReadOutlookString(sub, "SMTP Server");
                        entry.NewSignature = ReadOutlookString(sub, "New Signature");
                        entry.ReplyForwardSignature = ReadOutlookString(sub, "Reply-Forward Signature");

                        if (!string.IsNullOrEmpty(entry.Email) && entry.Email.Contains("@"))
                        {
                            emailsWithExplicitField.Add(entry.Email.Trim());
                        }

                        rawEntries.Add(entry);
                    }
                }
            }

            HashSet<string> addedExchangeFallbackEmails = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < rawEntries.Count; i++)
            {
                RawAccountEntry e = rawEntries[i];
                bool hasExplicitEmail = !string.IsNullOrEmpty(e.Email) && e.Email.Contains("@");
                bool isExchangeService = string.Equals(e.ServiceName, "MSEMS", StringComparison.OrdinalIgnoreCase) ||
                                         string.Equals(e.ServiceName, "EMSMDB", StringComparison.OrdinalIgnoreCase);
                bool isExchangeFallback = !hasExplicitEmail &&
                                          isExchangeService &&
                                          !string.IsNullOrEmpty(e.AccountName) &&
                                          e.AccountName.Contains("@") &&
                                          !emailsWithExplicitField.Contains(e.AccountName.Trim()) &&
                                          !addedExchangeFallbackEmails.Contains(e.AccountName.Trim());

                if (!hasExplicitEmail && !isExchangeFallback)
                {
                    continue;
                }

                if (isExchangeFallback)
                {
                    addedExchangeFallbackEmails.Add(e.AccountName.Trim());
                }

                OutlookAccount acct = new OutlookAccount();
                acct.ProfileName = profileName;
                acct.SubkeyName = e.SubkeyName;
                acct.RegistryPath = e.RegistryPath;
                acct.AccountName = e.AccountName;
                acct.Email = hasExplicitEmail ? e.Email.Trim() : e.AccountName.Trim();
                acct.DisplayName = e.DisplayName;
                acct.AccountType = DetermineAccountType(e);
                acct.NewSignature = e.NewSignature;
                acct.ReplyForwardSignature = e.ReplyForwardSignature;
                accounts.Add(acct);
            }

            return accounts;
        }

        private static string DetermineAccountType(RawAccountEntry e)
        {
            if (string.Equals(e.ServiceName, "MSEMS", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(e.ServiceName, "EMSMDB", StringComparison.OrdinalIgnoreCase))
            {
                return "Exchange / M365";
            }
            if (!string.IsNullOrEmpty(e.ImapServer))
            {
                return !string.IsNullOrEmpty(e.SmtpServer) ? "IMAP/SMTP" : "IMAP";
            }
            if (!string.IsNullOrEmpty(e.Pop3Server))
            {
                return !string.IsNullOrEmpty(e.SmtpServer) ? "POP3/SMTP" : "POP3";
            }
            if (!string.IsNullOrEmpty(e.ServiceName))
            {
                return e.ServiceName;
            }
            return "Mail";
        }

        public static void SetAccountSignatures(OutlookAccount account, string newSignature, string replyForwardSignature)
        {
            if (account == null)
            {
                throw new ArgumentNullException("account");
            }

            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(account.RegistryPath, true))
            {
                if (key == null)
                {
                    throw new InvalidOperationException("Account registry key not found: " + account.RegistryPath);
                }

                WriteSignatureValue(key, "New Signature", newSignature);
                WriteSignatureValue(key, "Reply-Forward Signature", replyForwardSignature);
            }

            account.NewSignature = NormalizeSignatureValue(newSignature);
            account.ReplyForwardSignature = NormalizeSignatureValue(replyForwardSignature);
        }

        public static void SetAccountNewSignature(OutlookAccount account, string newSignature)
        {
            if (account == null) throw new ArgumentNullException("account");
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(account.RegistryPath, true))
            {
                if (key == null) throw new InvalidOperationException("Account registry key not found: " + account.RegistryPath);
                WriteSignatureValue(key, "New Signature", newSignature);
            }
            account.NewSignature = NormalizeSignatureValue(newSignature);
        }

        public static void SetAccountReplySignature(OutlookAccount account, string replySignature)
        {
            if (account == null) throw new ArgumentNullException("account");
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(account.RegistryPath, true))
            {
                if (key == null) throw new InvalidOperationException("Account registry key not found: " + account.RegistryPath);
                WriteSignatureValue(key, "Reply-Forward Signature", replySignature);
            }
            account.ReplyForwardSignature = NormalizeSignatureValue(replySignature);
        }

        private static string NormalizeSignatureValue(string sigName)
        {
            if (string.IsNullOrEmpty(sigName)) return "";
            string trimmed = sigName.Trim();
            if (string.Equals(trimmed, NoneSignatureLabel, StringComparison.OrdinalIgnoreCase))
            {
                return "";
            }
            return trimmed;
        }

        private static void WriteSignatureValue(RegistryKey key, string valueName, string signatureName)
        {
            string normalized = NormalizeSignatureValue(signatureName);
            if (string.IsNullOrEmpty(normalized))
            {
                key.DeleteValue(valueName, false);
            }
            else
            {
                key.SetValue(valueName, normalized, RegistryValueKind.String);
            }
        }

        public static string ReadOutlookString(RegistryKey key, string valueName)
        {
            if (key == null) return "";
            object raw = key.GetValue(valueName);
            if (raw == null) return "";

            byte[] bytes = raw as byte[];
            if (bytes != null)
            {
                if (bytes.Length == 0) return "";
                string decoded = Encoding.Unicode.GetString(bytes);
                return decoded.TrimEnd('\0').Trim();
            }

            return raw.ToString().TrimEnd('\0').Trim();
        }
    }
}
