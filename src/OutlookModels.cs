using System;
using System.Collections.Generic;

namespace OCSigInstaller
{
    public class OutlookEnvironmentInfo
    {
        public string OfficeVersion { get; set; }
        public string DetectedProduct { get; set; }
        public string OutlookBuildVersion { get; set; }
        public string OutlookExePath { get; set; }
        public string SignaturesPath { get; set; }
        public string DefaultProfile { get; set; }
        public bool IsOutlookRunning { get; set; }
        public bool DisableRoamingSignatures { get; set; }
        public bool HasGlobalMailSettingsOverride { get; set; }
        public string GlobalNewSignature { get; set; }
        public string GlobalReplySignature { get; set; }

        public OutlookEnvironmentInfo()
        {
            OfficeVersion = "16.0";
            DetectedProduct = "Outlook Classic (2016-2024 / M365)";
            OutlookBuildVersion = "";
            OutlookExePath = "";
            SignaturesPath = "";
            DefaultProfile = "";
            GlobalNewSignature = "";
            GlobalReplySignature = "";
        }
    }

    public class OutlookProfile
    {
        public string Name { get; set; }
        public bool IsDefault { get; set; }
        public List<OutlookAccount> Accounts { get; set; }

        public OutlookProfile()
        {
            Name = "";
            Accounts = new List<OutlookAccount>();
        }

        public override string ToString()
        {
            return IsDefault ? Name + " (Default)" : Name;
        }
    }

    public class OutlookAccount
    {
        public string ProfileName { get; set; }
        public string SubkeyName { get; set; }
        public string RegistryPath { get; set; }
        public string AccountName { get; set; }
        public string Email { get; set; }
        public string DisplayName { get; set; }
        public string AccountType { get; set; }
        public string NewSignature { get; set; }
        public string ReplyForwardSignature { get; set; }

        public OutlookAccount()
        {
            ProfileName = "";
            SubkeyName = "";
            RegistryPath = "";
            AccountName = "";
            Email = "";
            DisplayName = "";
            AccountType = "Mail";
            NewSignature = "";
            ReplyForwardSignature = "";
        }

        public string EffectiveEmail
        {
            get
            {
                if (!string.IsNullOrEmpty(Email))
                {
                    return Email;
                }
                return AccountName;
            }
        }
    }

    public class SignatureInfo
    {
        public string Name { get; set; }
        public string HtmPath { get; set; }
        public string RtfPath { get; set; }
        public string TxtPath { get; set; }
        public string FilesFolderPath { get; set; }
        public bool HasHtm { get; set; }
        public bool HasRtf { get; set; }
        public bool HasTxt { get; set; }
        public bool HasFilesFolder { get; set; }
        public DateTime LastModified { get; set; }
        public long SizeBytes { get; set; }
        public bool IsRoamingNamed { get; set; }

        public SignatureInfo()
        {
            Name = "";
            HtmPath = "";
            RtfPath = "";
            TxtPath = "";
            FilesFolderPath = "";
        }

        public string FormatsSummary
        {
            get
            {
                List<string> parts = new List<string>();
                if (HasHtm) parts.Add("HTM");
                if (HasRtf) parts.Add("RTF");
                if (HasTxt) parts.Add("TXT");
                if (HasFilesFolder) parts.Add("+Files");
                return string.Join(", ", parts.ToArray());
            }
        }
    }
}
