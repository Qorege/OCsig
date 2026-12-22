using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace OCSigInstaller
{
    public class MainForm : Form
    {
        private const string GitHubRepoUrl = "https://github.com/Qorege/OCsig";

        private static readonly Color PrimaryNavy = Color.FromArgb(27, 54, 93);
        private static readonly Color AccentBlue = Color.FromArgb(1, 154, 209);
        private static readonly Color SurfaceBg = Color.FromArgb(245, 247, 250);
        private static readonly Color CardBorder = Color.FromArgb(214, 222, 232);
        private static readonly Color TextDark = Color.FromArgb(35, 45, 60);
        private static readonly Color TextMuted = Color.FromArgb(95, 108, 125);
        private static readonly Color GreenBg = Color.FromArgb(224, 246, 234);
        private static readonly Color GreenFg = Color.FromArgb(21, 120, 68);
        private static readonly Color AmberBg = Color.FromArgb(255, 243, 214);
        private static readonly Color AmberFg = Color.FromArgb(148, 92, 0);
        private static readonly Color RedBg = Color.FromArgb(253, 231, 231);
        private static readonly Color RedFg = Color.FromArgb(165, 36, 36);

        private OutlookEnvironmentInfo _env;
        private List<OutlookProfile> _profiles;
        private List<SignatureInfo> _signatures;
        private string _stagedHtmPath = "";
        private string _currentPreviewHtml = "";
        private string _currentPreviewText = "";
        private bool _previewPlainText = false;
        private bool _suppressEvents = false;

        // Header controls
        private Label _lblVersion;
        private Label _lblOutlookStatusPill;
        private Label _lblRoamingPill;
        private Button _btnRefresh;
        private Button _btnGitHub;
        private ToolTip _toolTip;

        // Tab control
        private TabControl _tabs;

        // Tab 1: Accounts & Assignments
        private ComboBox _cboProfiles;
        private Label _lblAccountCount;
        private DataGridView _gridAccounts;
        private DataGridViewComboBoxColumn _colNewSig;
        private DataGridViewComboBoxColumn _colReplySig;
        private ComboBox _cboQuickSig;
        private CheckBox _chkQuickNew;
        private CheckBox _chkQuickReply;
        private Button _btnQuickApply;
        private Button _btnSaveAssignments;
        private CheckBox _chkDisableRoaming;
        private Panel _pnlGlobalOverrideWarning;
        private Label _lblGlobalOverride;
        private Button _btnClearGlobalOverride;

        // Tab 2: Install & Manage Signatures
        private SplitContainer _splitSignatures;
        private Panel _pnlDropZone;
        private Label _lblDropHint;
        private TextBox _txtSourceFile;
        private Button _btnBrowse;
        private TextBox _txtSigName;
        private CheckBox _chkAutoGen;
        private CheckBox _chkAssignAfterInstall;
        private Button _btnInstall;
        private ListView _lvSignatures;
        private Button _btnDeleteSig;
        private Button _btnOpenFolder;
        private Button _btnPreviewHtml;
        private Button _btnPreviewText;
        private Label _lblPreviewTitle;
        private WebBrowser _webPreview;
        private TextBox _txtPreview;

        // Status strip
        private StatusStrip _statusStrip;
        private ToolStripStatusLabel _lblStatusPath;
        private ToolStripStatusLabel _lblStatusMsg;

        public MainForm()
        {
            _profiles = new List<OutlookProfile>();
            _signatures = new List<SignatureInfo>();

            InitializeComponent();
            LoadAllData(true);
        }

        private void InitializeComponent()
        {
            this.Text = "OC Sig Installer — Outlook Classic Signature Manager";
            this.Size = new Size(1060, 700);
            this.MinimumSize = new Size(920, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = SurfaceBg;
            this.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);

            try
            {
                string exeIconPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "logo.png");
                if (File.Exists(exeIconPath))
                {
                    using (Bitmap bmp = new Bitmap(exeIconPath))
                    {
                        IntPtr hIcon = bmp.GetHicon();
                        this.Icon = Icon.FromHandle(hIcon);
                    }
                }
            }
            catch
            {
                // Ignore icon load errors
            }

            // Status strip
            _statusStrip = new StatusStrip();
            _statusStrip.BackColor = Color.White;
            _statusStrip.SizingGrip = true;
            _lblStatusMsg = new ToolStripStatusLabel();
            _lblStatusMsg.Spring = true;
            _lblStatusMsg.TextAlign = ContentAlignment.MiddleLeft;
            _lblStatusMsg.Text = "Ready.";
            _lblStatusMsg.ForeColor = TextDark;
            _lblStatusPath = new ToolStripStatusLabel();
            _lblStatusPath.TextAlign = ContentAlignment.MiddleRight;
            _lblStatusPath.ForeColor = TextMuted;
            _lblStatusPath.Text = "";
            _statusStrip.Items.Add(_lblStatusMsg);
            _statusStrip.Items.Add(_lblStatusPath);

            // Header panel
            Panel pnlHeader = new Panel();
            pnlHeader.Dock = DockStyle.Top;
            pnlHeader.Height = 76;
            pnlHeader.BackColor = PrimaryNavy;
            pnlHeader.Padding = new Padding(18, 12, 18, 12);

            Label lblTitle = new Label();
            lblTitle.Text = "OC Sig Installer";
            lblTitle.Font = new Font("Segoe UI", 15f, FontStyle.Bold);
            lblTitle.ForeColor = Color.White;
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(18, 10);

            _lblVersion = new Label();
            _lblVersion.Text = "Detecting Outlook Classic...";
            _lblVersion.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            _lblVersion.ForeColor = Color.FromArgb(200, 218, 240);
            _lblVersion.AutoSize = true;
            _lblVersion.Location = new Point(20, 42);

            _toolTip = new ToolTip();

            _btnGitHub = new Button();
            _btnGitHub.Size = new Size(34, 32);
            _btnGitHub.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnGitHub.FlatStyle = FlatStyle.Flat;
            _btnGitHub.FlatAppearance.BorderColor = Color.FromArgb(130, 165, 210);
            _btnGitHub.BackColor = Color.FromArgb(37, 68, 114);
            _btnGitHub.ForeColor = Color.White;
            _btnGitHub.Image = CreateGitHubIconBitmap(18, Color.White);
            _btnGitHub.ImageAlign = ContentAlignment.MiddleCenter;
            _btnGitHub.Cursor = Cursors.Hand;
            _btnGitHub.AccessibleName = "GitHub Repository";
            _btnGitHub.Click += new EventHandler(BtnGitHub_Click);
            _toolTip.SetToolTip(_btnGitHub, "GitHub Repository: Qorege/OCsig");

            _btnRefresh = new Button();
            _btnRefresh.Text = "Refresh";
            _btnRefresh.Size = new Size(88, 32);
            _btnRefresh.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnRefresh.FlatStyle = FlatStyle.Flat;
            _btnRefresh.FlatAppearance.BorderColor = Color.FromArgb(130, 165, 210);
            _btnRefresh.BackColor = Color.FromArgb(37, 68, 114);
            _btnRefresh.ForeColor = Color.White;
            _btnRefresh.Cursor = Cursors.Hand;
            _btnRefresh.Click += new EventHandler(BtnRefresh_Click);

            _lblRoamingPill = CreateStatusPill("Roaming: --", AmberBg, AmberFg);
            _lblRoamingPill.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _lblOutlookStatusPill = CreateStatusPill("Outlook: --", GreenBg, GreenFg);
            _lblOutlookStatusPill.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            pnlHeader.Controls.Add(lblTitle);
            pnlHeader.Controls.Add(_lblVersion);
            pnlHeader.Controls.Add(_lblOutlookStatusPill);
            pnlHeader.Controls.Add(_lblRoamingPill);
            pnlHeader.Controls.Add(_btnRefresh);
            pnlHeader.Controls.Add(_btnGitHub);

            Action layoutHeader = delegate()
            {
                _btnGitHub.Location = new Point(pnlHeader.ClientSize.Width - _btnGitHub.Width - 18, 22);
                _btnRefresh.Location = new Point(_btnGitHub.Left - _btnRefresh.Width - 8, 22);
                _lblRoamingPill.Location = new Point(_btnRefresh.Left - _lblRoamingPill.Width - 12, 26);
                _lblOutlookStatusPill.Location = new Point(_lblRoamingPill.Left - _lblOutlookStatusPill.Width - 10, 26);
            };
            layoutHeader();
            pnlHeader.Resize += delegate(object sender, EventArgs e)
            {
                layoutHeader();
            };

            // Main tab control
            _tabs = new TabControl();
            _tabs.Dock = DockStyle.Fill;
            _tabs.Padding = new Point(14, 7);
            _tabs.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);

            TabPage tabAccounts = new TabPage("Accounts && Assignments");
            tabAccounts.BackColor = SurfaceBg;
            tabAccounts.Padding = new Padding(14);
            BuildAccountsTab(tabAccounts);

            TabPage tabSignatures = new TabPage("Install && Manage Signatures");
            tabSignatures.BackColor = SurfaceBg;
            tabSignatures.Padding = new Padding(14);
            BuildSignaturesTab(tabSignatures);

            _tabs.TabPages.Add(tabAccounts);
            _tabs.TabPages.Add(tabSignatures);

            // Add controls in docking order
            this.Controls.Add(_tabs);
            this.Controls.Add(pnlHeader);
            this.Controls.Add(_statusStrip);

            this.Load += new EventHandler(MainForm_Load);
        }

        private void MainForm_Load(object sender, EventArgs e)
        {
            if (_splitSignatures == null) return;
            int w = _splitSignatures.ClientSize.Width;
            if (w <= 0)
            {
                w = this.ClientSize.Width - 40;
            }
            if (w > 740)
            {
                _splitSignatures.Panel1MinSize = 360;
                _splitSignatures.Panel2MinSize = 300;
                int dist = Math.Min(470, w - 320);
                if (dist < _splitSignatures.Panel1MinSize)
                {
                    dist = _splitSignatures.Panel1MinSize;
                }
                _splitSignatures.SplitterDistance = dist;
            }
        }

        private Label CreateStatusPill(string text, Color backColor, Color foreColor)
        {
            Label lbl = new Label();
            lbl.Text = text;
            lbl.BackColor = backColor;
            lbl.ForeColor = foreColor;
            lbl.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            lbl.TextAlign = ContentAlignment.MiddleCenter;
            lbl.Padding = new Padding(8, 3, 8, 3);
            lbl.AutoSize = false;
            lbl.Size = new Size(155, 25);
            return lbl;
        }

        private void BuildAccountsTab(TabPage page)
        {
            // Top bar: profile selector
            Panel pnlTop = new Panel();
            pnlTop.Dock = DockStyle.Top;
            pnlTop.Height = 46;
            pnlTop.BackColor = Color.White;
            pnlTop.BorderStyle = BorderStyle.FixedSingle;
            pnlTop.Padding = new Padding(12, 8, 12, 8);

            Label lblProfile = new Label();
            lblProfile.Text = "Outlook Profile:";
            lblProfile.AutoSize = true;
            lblProfile.Location = new Point(12, 13);
            lblProfile.ForeColor = TextDark;
            lblProfile.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);

            _cboProfiles = new ComboBox();
            _cboProfiles.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboProfiles.Width = 260;
            _cboProfiles.Location = new Point(125, 10);
            _cboProfiles.SelectedIndexChanged += new EventHandler(CboProfiles_SelectedIndexChanged);

            _lblAccountCount = new Label();
            _lblAccountCount.Text = "0 accounts";
            _lblAccountCount.AutoSize = true;
            _lblAccountCount.ForeColor = TextMuted;
            _lblAccountCount.Location = new Point(400, 13);

            pnlTop.Controls.Add(lblProfile);
            pnlTop.Controls.Add(_cboProfiles);
            pnlTop.Controls.Add(_lblAccountCount);

            // Bottom compatibility panel
            Panel pnlCompat = new Panel();
            pnlCompat.Dock = DockStyle.Bottom;
            pnlCompat.Height = 82;
            pnlCompat.BackColor = Color.White;
            pnlCompat.BorderStyle = BorderStyle.FixedSingle;
            pnlCompat.Padding = new Padding(12, 8, 12, 8);

            _chkDisableRoaming = new CheckBox();
            _chkDisableRoaming.Text = "Disable Cloud Roaming Signatures (recommended for Outlook 2021 / 2024 / 365)";
            _chkDisableRoaming.AutoSize = true;
            _chkDisableRoaming.Location = new Point(12, 10);
            _chkDisableRoaming.ForeColor = TextDark;
            _chkDisableRoaming.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            _chkDisableRoaming.CheckedChanged += new EventHandler(ChkDisableRoaming_CheckedChanged);

            Label lblRoamingNote = new Label();
            lblRoamingNote.Text = "Keeps signatures stored locally in %APPDATA%\\Microsoft\\Signatures and enables reliable per-account registry assignments.";
            lblRoamingNote.AutoSize = true;
            lblRoamingNote.ForeColor = TextMuted;
            lblRoamingNote.Font = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            lblRoamingNote.Location = new Point(32, 32);

            _pnlGlobalOverrideWarning = new Panel();
            _pnlGlobalOverrideWarning.Location = new Point(12, 52);
            _pnlGlobalOverrideWarning.Size = new Size(940, 26);
            _pnlGlobalOverrideWarning.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _pnlGlobalOverrideWarning.BackColor = AmberBg;
            _pnlGlobalOverrideWarning.Visible = false;

            _lblGlobalOverride = new Label();
            _lblGlobalOverride.Text = "Global MailSettings override detected.";
            _lblGlobalOverride.ForeColor = AmberFg;
            _lblGlobalOverride.AutoSize = true;
            _lblGlobalOverride.Location = new Point(8, 5);
            _lblGlobalOverride.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);

            _btnClearGlobalOverride = new Button();
            _btnClearGlobalOverride.Text = "Clear Global Override";
            _btnClearGlobalOverride.Size = new Size(145, 22);
            _btnClearGlobalOverride.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnClearGlobalOverride.Location = new Point(_pnlGlobalOverrideWarning.Width - 150, 2);
            _btnClearGlobalOverride.FlatStyle = FlatStyle.Flat;
            _btnClearGlobalOverride.BackColor = Color.White;
            _btnClearGlobalOverride.ForeColor = AmberFg;
            _btnClearGlobalOverride.FlatAppearance.BorderColor = AmberFg;
            _btnClearGlobalOverride.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
            _btnClearGlobalOverride.Cursor = Cursors.Hand;
            _btnClearGlobalOverride.Click += new EventHandler(BtnClearGlobalOverride_Click);

            _pnlGlobalOverrideWarning.Controls.Add(_lblGlobalOverride);
            _pnlGlobalOverrideWarning.Controls.Add(_btnClearGlobalOverride);
            _pnlGlobalOverrideWarning.Resize += delegate(object sender, EventArgs e)
            {
                _btnClearGlobalOverride.Left = _pnlGlobalOverrideWarning.ClientSize.Width - _btnClearGlobalOverride.Width - 4;
            };

            pnlCompat.Controls.Add(_chkDisableRoaming);
            pnlCompat.Controls.Add(lblRoamingNote);
            pnlCompat.Controls.Add(_pnlGlobalOverrideWarning);

            // Action bar (Quick Assign + Save)
            Panel pnlActions = new Panel();
            pnlActions.Dock = DockStyle.Bottom;
            pnlActions.Height = 52;
            pnlActions.BackColor = SurfaceBg;
            pnlActions.Padding = new Padding(0, 8, 0, 8);

            Label lblQuick = new Label();
            lblQuick.Text = "Quick Assign to All:";
            lblQuick.AutoSize = true;
            lblQuick.Location = new Point(2, 16);
            lblQuick.ForeColor = TextDark;
            lblQuick.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

            _cboQuickSig = new ComboBox();
            _cboQuickSig.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboQuickSig.Width = 190;
            _cboQuickSig.Location = new Point(132, 13);

            _chkQuickNew = new CheckBox();
            _chkQuickNew.Text = "New";
            _chkQuickNew.Checked = true;
            _chkQuickNew.AutoSize = true;
            _chkQuickNew.Location = new Point(332, 15);

            _chkQuickReply = new CheckBox();
            _chkQuickReply.Text = "Replies";
            _chkQuickReply.Checked = true;
            _chkQuickReply.AutoSize = true;
            _chkQuickReply.Location = new Point(390, 15);

            _btnQuickApply = CreateSecondaryButton("Apply to All", new Size(106, 32));
            _btnQuickApply.Location = new Point(468, 10);
            _btnQuickApply.Click += new EventHandler(BtnQuickApply_Click);

            _btnSaveAssignments = CreatePrimaryButton("Save Assignments", new Size(156, 34));
            _btnSaveAssignments.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnSaveAssignments.Location = new Point(pnlActions.Width - 156, 9);
            _btnSaveAssignments.Click += new EventHandler(BtnSaveAssignments_Click);

            pnlActions.Controls.Add(lblQuick);
            pnlActions.Controls.Add(_cboQuickSig);
            pnlActions.Controls.Add(_chkQuickNew);
            pnlActions.Controls.Add(_chkQuickReply);
            pnlActions.Controls.Add(_btnQuickApply);
            pnlActions.Controls.Add(_btnSaveAssignments);
            pnlActions.Resize += delegate(object sender, EventArgs e)
            {
                _btnSaveAssignments.Left = pnlActions.ClientSize.Width - _btnSaveAssignments.Width;
            };

            // Accounts DataGridView
            _gridAccounts = new DataGridView();
            _gridAccounts.Dock = DockStyle.Fill;
            _gridAccounts.BackgroundColor = Color.White;
            _gridAccounts.BorderStyle = BorderStyle.FixedSingle;
            _gridAccounts.AllowUserToAddRows = false;
            _gridAccounts.AllowUserToDeleteRows = false;
            _gridAccounts.AllowUserToResizeRows = false;
            _gridAccounts.RowHeadersVisible = false;
            _gridAccounts.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _gridAccounts.MultiSelect = false;
            _gridAccounts.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            _gridAccounts.EditMode = DataGridViewEditMode.EditOnEnter;
            _gridAccounts.EnableHeadersVisualStyles = false;
            _gridAccounts.ColumnHeadersHeight = 36;
            _gridAccounts.RowTemplate.Height = 34;
            _gridAccounts.GridColor = Color.FromArgb(230, 236, 244);

            _gridAccounts.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(238, 243, 249);
            _gridAccounts.ColumnHeadersDefaultCellStyle.ForeColor = PrimaryNavy;
            _gridAccounts.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            _gridAccounts.ColumnHeadersDefaultCellStyle.Padding = new Padding(6, 0, 0, 0);

            _gridAccounts.DefaultCellStyle.Padding = new Padding(6, 0, 0, 0);
            _gridAccounts.DefaultCellStyle.SelectionBackColor = Color.FromArgb(228, 241, 252);
            _gridAccounts.DefaultCellStyle.SelectionForeColor = TextDark;

            DataGridViewTextBoxColumn colEmail = new DataGridViewTextBoxColumn();
            colEmail.HeaderText = "Account / Email";
            colEmail.ReadOnly = true;
            colEmail.FillWeight = 28;

            DataGridViewTextBoxColumn colDisplay = new DataGridViewTextBoxColumn();
            colDisplay.HeaderText = "Display Name";
            colDisplay.ReadOnly = true;
            colDisplay.FillWeight = 20;

            DataGridViewTextBoxColumn colType = new DataGridViewTextBoxColumn();
            colType.HeaderText = "Type";
            colType.ReadOnly = true;
            colType.FillWeight = 12;

            _colNewSig = new DataGridViewComboBoxColumn();
            _colNewSig.HeaderText = "New Messages";
            _colNewSig.FlatStyle = FlatStyle.Flat;
            _colNewSig.FillWeight = 20;

            _colReplySig = new DataGridViewComboBoxColumn();
            _colReplySig.HeaderText = "Replies / Forwards";
            _colReplySig.FlatStyle = FlatStyle.Flat;
            _colReplySig.FillWeight = 20;

            _gridAccounts.Columns.Add(colEmail);
            _gridAccounts.Columns.Add(colDisplay);
            _gridAccounts.Columns.Add(colType);
            _gridAccounts.Columns.Add(_colNewSig);
            _gridAccounts.Columns.Add(_colReplySig);

            _gridAccounts.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e)
            {
                e.ThrowException = false;
            };

            // Add spacer panels for crisp layout
            Panel pnlSpacerTop = new Panel();
            pnlSpacerTop.Dock = DockStyle.Top;
            pnlSpacerTop.Height = 10;

            Panel pnlSpacerBottom = new Panel();
            pnlSpacerBottom.Dock = DockStyle.Bottom;
            pnlSpacerBottom.Height = 8;

            page.Controls.Add(_gridAccounts);
            page.Controls.Add(pnlSpacerTop);
            page.Controls.Add(pnlTop);
            page.Controls.Add(pnlActions);
            page.Controls.Add(pnlSpacerBottom);
            page.Controls.Add(pnlCompat);
        }

        private void BuildSignaturesTab(TabPage page)
        {
            _splitSignatures = new SplitContainer();
            _splitSignatures.Size = new Size(980, 540);
            _splitSignatures.Dock = DockStyle.Fill;
            _splitSignatures.SplitterWidth = 10;
            _splitSignatures.BackColor = SurfaceBg;
            SplitContainer split = _splitSignatures;

            // Left panel: Install box (Top) + Installed list (Fill)
            GroupBox grpInstall = new GroupBox();
            grpInstall.Text = "Install Signature";
            grpInstall.Dock = DockStyle.Top;
            grpInstall.AutoSize = true;
            grpInstall.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            grpInstall.BackColor = Color.White;
            grpInstall.ForeColor = PrimaryNavy;
            grpInstall.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            grpInstall.Padding = new Padding(12, 8, 12, 10);

            TableLayoutPanel tblInstall = new TableLayoutPanel();
            tblInstall.Dock = DockStyle.Top;
            tblInstall.AutoSize = true;
            tblInstall.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            tblInstall.ColumnCount = 1;
            tblInstall.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            tblInstall.RowCount = 6;
            for (int r = 0; r < 6; r++)
            {
                tblInstall.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            tblInstall.BackColor = Color.White;
            tblInstall.Margin = new Padding(0);
            tblInstall.Padding = new Padding(0);

            _pnlDropZone = new Panel();
            _pnlDropZone.Dock = DockStyle.Fill;
            _pnlDropZone.Height = 52;
            _pnlDropZone.Margin = new Padding(0, 4, 0, 8);
            _pnlDropZone.BackColor = Color.FromArgb(242, 248, 253);
            _pnlDropZone.BorderStyle = BorderStyle.FixedSingle;
            _pnlDropZone.AllowDrop = true;
            _pnlDropZone.DragEnter += new DragEventHandler(DropZone_DragEnter);
            _pnlDropZone.DragDrop += new DragEventHandler(DropZone_DragDrop);

            _lblDropHint = new Label();
            _lblDropHint.Text = "Drag && drop an .htm / .html signature file here, or click Browse";
            _lblDropHint.Dock = DockStyle.Fill;
            _lblDropHint.TextAlign = ContentAlignment.MiddleCenter;
            _lblDropHint.Padding = new Padding(8, 0, 8, 0);
            _lblDropHint.ForeColor = Color.FromArgb(28, 92, 148);
            _lblDropHint.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            _lblDropHint.AllowDrop = true;
            _lblDropHint.DragEnter += new DragEventHandler(DropZone_DragEnter);
            _lblDropHint.DragDrop += new DragEventHandler(DropZone_DragDrop);
            _pnlDropZone.Controls.Add(_lblDropHint);

            TableLayoutPanel tblFile = new TableLayoutPanel();
            tblFile.Dock = DockStyle.Fill;
            tblFile.AutoSize = true;
            tblFile.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            tblFile.ColumnCount = 2;
            tblFile.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            tblFile.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblFile.RowCount = 1;
            tblFile.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tblFile.Margin = new Padding(0, 0, 0, 8);

            _txtSourceFile = new TextBox();
            _txtSourceFile.Dock = DockStyle.Fill;
            _txtSourceFile.Margin = new Padding(0, 2, 8, 0);
            _txtSourceFile.ReadOnly = true;
            _txtSourceFile.Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            _btnBrowse = CreateSecondaryButton("Browse...", new Size(92, 26));
            _btnBrowse.Margin = new Padding(0);
            _btnBrowse.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            _btnBrowse.Click += new EventHandler(BtnBrowse_Click);

            tblFile.Controls.Add(_txtSourceFile, 0, 0);
            tblFile.Controls.Add(_btnBrowse, 1, 0);

            TableLayoutPanel tblName = new TableLayoutPanel();
            tblName.Dock = DockStyle.Fill;
            tblName.AutoSize = true;
            tblName.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            tblName.ColumnCount = 2;
            tblName.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblName.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            tblName.RowCount = 1;
            tblName.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tblName.Margin = new Padding(0, 0, 0, 8);

            Label lblSigName = new Label();
            lblSigName.Text = "Signature Name:";
            lblSigName.AutoSize = true;
            lblSigName.Anchor = AnchorStyles.Left;
            lblSigName.Margin = new Padding(0, 4, 8, 0);
            lblSigName.ForeColor = TextDark;
            lblSigName.Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            _txtSigName = new TextBox();
            _txtSigName.Dock = DockStyle.Fill;
            _txtSigName.Margin = new Padding(0);
            _txtSigName.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);

            tblName.Controls.Add(lblSigName, 0, 0);
            tblName.Controls.Add(_txtSigName, 1, 0);

            _chkAutoGen = new CheckBox();
            _chkAutoGen.Text = "Auto-generate missing .txt and .rtf files";
            _chkAutoGen.Checked = true;
            _chkAutoGen.AutoSize = true;
            _chkAutoGen.Margin = new Padding(0, 0, 0, 4);
            _chkAutoGen.ForeColor = TextDark;
            _chkAutoGen.Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            _chkAssignAfterInstall = new CheckBox();
            _chkAssignAfterInstall.Text = "Assign to all accounts in current profile after install";
            _chkAssignAfterInstall.Checked = false;
            _chkAssignAfterInstall.AutoSize = true;
            _chkAssignAfterInstall.Margin = new Padding(0, 0, 0, 8);
            _chkAssignAfterInstall.ForeColor = TextDark;
            _chkAssignAfterInstall.Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            FlowLayoutPanel pnlInstallBtn = new FlowLayoutPanel();
            pnlInstallBtn.Dock = DockStyle.Fill;
            pnlInstallBtn.AutoSize = true;
            pnlInstallBtn.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            pnlInstallBtn.FlowDirection = FlowDirection.RightToLeft;
            pnlInstallBtn.WrapContents = false;
            pnlInstallBtn.Margin = new Padding(0);

            _btnInstall = CreatePrimaryButton("Install Signature", new Size(156, 34));
            _btnInstall.Margin = new Padding(0);
            _btnInstall.Click += new EventHandler(BtnInstall_Click);
            pnlInstallBtn.Controls.Add(_btnInstall);

            tblInstall.Controls.Add(_pnlDropZone, 0, 0);
            tblInstall.Controls.Add(tblFile, 0, 1);
            tblInstall.Controls.Add(tblName, 0, 2);
            tblInstall.Controls.Add(_chkAutoGen, 0, 3);
            tblInstall.Controls.Add(_chkAssignAfterInstall, 0, 4);
            tblInstall.Controls.Add(pnlInstallBtn, 0, 5);

            grpInstall.Controls.Add(tblInstall);

            // Installed signatures list
            GroupBox grpInstalled = new GroupBox();
            grpInstalled.Text = "Installed Signatures";
            grpInstalled.Dock = DockStyle.Fill;
            grpInstalled.BackColor = Color.White;
            grpInstalled.ForeColor = PrimaryNavy;
            grpInstalled.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            grpInstalled.Padding = new Padding(12);

            _lvSignatures = new ListView();
            _lvSignatures.Dock = DockStyle.Fill;
            _lvSignatures.View = View.Details;
            _lvSignatures.FullRowSelect = true;
            _lvSignatures.GridLines = true;
            _lvSignatures.MultiSelect = false;
            _lvSignatures.HideSelection = false;
            _lvSignatures.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            _lvSignatures.Columns.Add("Name", 200);
            _lvSignatures.Columns.Add("Formats", 115);
            _lvSignatures.Columns.Add("Modified", 115);
            _lvSignatures.SelectedIndexChanged += new EventHandler(LvSignatures_SelectedIndexChanged);

            Panel pnlListActions = new Panel();
            pnlListActions.Dock = DockStyle.Bottom;
            pnlListActions.Height = 40;
            pnlListActions.Padding = new Padding(0, 8, 0, 0);

            _btnDeleteSig = CreateSecondaryButton("Delete Selected", new Size(126, 30));
            _btnDeleteSig.ForeColor = RedFg;
            _btnDeleteSig.Location = new Point(0, 8);
            _btnDeleteSig.Click += new EventHandler(BtnDeleteSig_Click);

            _btnOpenFolder = CreateSecondaryButton("Open Signatures Folder", new Size(170, 30));
            _btnOpenFolder.Location = new Point(136, 8);
            _btnOpenFolder.Click += new EventHandler(BtnOpenFolder_Click);

            pnlListActions.Controls.Add(_btnDeleteSig);
            pnlListActions.Controls.Add(_btnOpenFolder);

            grpInstalled.Controls.Add(_lvSignatures);
            grpInstalled.Controls.Add(pnlListActions);

            Panel pnlLeftSpacer = new Panel();
            pnlLeftSpacer.Dock = DockStyle.Top;
            pnlLeftSpacer.Height = 10;

            split.Panel1.Controls.Add(grpInstalled);
            split.Panel1.Controls.Add(pnlLeftSpacer);
            split.Panel1.Controls.Add(grpInstall);

            // Right panel: Preview
            GroupBox grpPreview = new GroupBox();
            grpPreview.Text = "Signature Preview";
            grpPreview.Dock = DockStyle.Fill;
            grpPreview.BackColor = Color.White;
            grpPreview.ForeColor = PrimaryNavy;
            grpPreview.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            grpPreview.Padding = new Padding(12);

            Panel pnlPreviewHeader = new Panel();
            pnlPreviewHeader.Dock = DockStyle.Top;
            pnlPreviewHeader.Height = 36;

            _lblPreviewTitle = new Label();
            _lblPreviewTitle.Text = "Select a signature or browse an HTML file to preview.";
            _lblPreviewTitle.AutoSize = true;
            _lblPreviewTitle.ForeColor = TextMuted;
            _lblPreviewTitle.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            _lblPreviewTitle.Location = new Point(2, 8);

            _btnPreviewHtml = new Button();
            _btnPreviewHtml.Text = "HTML";
            _btnPreviewHtml.Size = new Size(64, 26);
            _btnPreviewHtml.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnPreviewHtml.Location = new Point(pnlPreviewHeader.Width - 144, 3);
            _btnPreviewHtml.FlatStyle = FlatStyle.Flat;
            _btnPreviewHtml.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _btnPreviewHtml.Cursor = Cursors.Hand;
            _btnPreviewHtml.Click += delegate(object sender, EventArgs e)
            {
                _previewPlainText = false;
                UpdatePreviewMode();
            };

            _btnPreviewText = new Button();
            _btnPreviewText.Text = "Plain Text";
            _btnPreviewText.Size = new Size(76, 26);
            _btnPreviewText.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnPreviewText.Location = new Point(pnlPreviewHeader.Width - 76, 3);
            _btnPreviewText.FlatStyle = FlatStyle.Flat;
            _btnPreviewText.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _btnPreviewText.Cursor = Cursors.Hand;
            _btnPreviewText.Click += delegate(object sender, EventArgs e)
            {
                _previewPlainText = true;
                UpdatePreviewMode();
            };

            pnlPreviewHeader.Controls.Add(_lblPreviewTitle);
            pnlPreviewHeader.Controls.Add(_btnPreviewHtml);
            pnlPreviewHeader.Controls.Add(_btnPreviewText);
            pnlPreviewHeader.Resize += delegate(object sender, EventArgs e)
            {
                _btnPreviewText.Left = pnlPreviewHeader.ClientSize.Width - _btnPreviewText.Width;
                _btnPreviewHtml.Left = _btnPreviewText.Left - _btnPreviewHtml.Width - 4;
            };

            Panel pnlPreviewBorder = new Panel();
            pnlPreviewBorder.Dock = DockStyle.Fill;
            pnlPreviewBorder.BorderStyle = BorderStyle.FixedSingle;
            pnlPreviewBorder.BackColor = Color.White;

            _webPreview = new WebBrowser();
            _webPreview.Dock = DockStyle.Fill;
            _webPreview.ScriptErrorsSuppressed = true;
            _webPreview.AllowWebBrowserDrop = false;
            _webPreview.IsWebBrowserContextMenuEnabled = false;

            _txtPreview = new TextBox();
            _txtPreview.Dock = DockStyle.Fill;
            _txtPreview.Multiline = true;
            _txtPreview.ReadOnly = true;
            _txtPreview.ScrollBars = ScrollBars.Both;
            _txtPreview.BorderStyle = BorderStyle.None;
            _txtPreview.BackColor = Color.White;
            _txtPreview.ForeColor = TextDark;
            _txtPreview.Font = new Font("Consolas", 9.5f, FontStyle.Regular);
            _txtPreview.Visible = false;

            pnlPreviewBorder.Controls.Add(_webPreview);
            pnlPreviewBorder.Controls.Add(_txtPreview);

            grpPreview.Controls.Add(pnlPreviewBorder);
            grpPreview.Controls.Add(pnlPreviewHeader);

            split.Panel2.Controls.Add(grpPreview);

            page.Controls.Add(split);
            UpdatePreviewMode();
        }

        private Button CreatePrimaryButton(string text, Size size)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Size = size;
            btn.BackColor = AccentBlue;
            btn.ForeColor = Color.White;
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderSize = 0;
            btn.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            btn.Cursor = Cursors.Hand;
            return btn;
        }

        private Button CreateSecondaryButton(string text, Size size)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Size = size;
            btn.BackColor = Color.White;
            btn.ForeColor = TextDark;
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderColor = CardBorder;
            btn.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            btn.Cursor = Cursors.Hand;
            return btn;
        }

        private void LoadAllData(bool preserveProfileSelection)
        {
            _suppressEvents = true;
            try
            {
                string previousProfile = "";
                if (preserveProfileSelection && _cboProfiles.SelectedItem != null)
                {
                    OutlookProfile prev = _cboProfiles.SelectedItem as OutlookProfile;
                    if (prev != null) previousProfile = prev.Name;
                }

                _env = OutlookRegistryService.GetEnvironmentInfo();
                _profiles = OutlookRegistryService.GetProfiles(_env.OfficeVersion);
                _signatures = SignatureFileService.ListSignatures(_env.SignaturesPath);

                // Update header
                _lblVersion.Text = string.Format("{0}  |  Office {1}  |  Default Profile: {2}",
                    _env.DetectedProduct,
                    _env.OfficeVersion,
                    string.IsNullOrEmpty(_env.DefaultProfile) ? "(none)" : _env.DefaultProfile);

                if (_env.IsOutlookRunning)
                {
                    _lblOutlookStatusPill.Text = "Outlook: Running";
                    _lblOutlookStatusPill.BackColor = AmberBg;
                    _lblOutlookStatusPill.ForeColor = AmberFg;
                }
                else
                {
                    _lblOutlookStatusPill.Text = "Outlook: Closed";
                    _lblOutlookStatusPill.BackColor = GreenBg;
                    _lblOutlookStatusPill.ForeColor = GreenFg;
                }

                if (_env.DisableRoamingSignatures)
                {
                    _lblRoamingPill.Text = "Roaming: Disabled";
                    _lblRoamingPill.BackColor = GreenBg;
                    _lblRoamingPill.ForeColor = GreenFg;
                }
                else
                {
                    _lblRoamingPill.Text = "Roaming: Enabled";
                    _lblRoamingPill.BackColor = AmberBg;
                    _lblRoamingPill.ForeColor = AmberFg;
                }

                _chkDisableRoaming.Checked = _env.DisableRoamingSignatures;

                _pnlGlobalOverrideWarning.Visible = _env.HasGlobalMailSettingsOverride;
                if (_env.HasGlobalMailSettingsOverride)
                {
                    _lblGlobalOverride.Text = string.Format(
                        "Global MailSettings override active (New: '{0}', Reply: '{1}'). Per-account assignments may be ignored.",
                        _env.GlobalNewSignature, _env.GlobalReplySignature);
                }

                _lblStatusPath.Text = _env.SignaturesPath;

                // Populate signature dropdowns
                PopulateSignatureDropdowns();

                // Populate profiles dropdown
                _cboProfiles.Items.Clear();
                int selectedIndex = -1;
                for (int i = 0; i < _profiles.Count; i++)
                {
                    _cboProfiles.Items.Add(_profiles[i]);
                    if (!string.IsNullOrEmpty(previousProfile) &&
                        string.Equals(_profiles[i].Name, previousProfile, StringComparison.OrdinalIgnoreCase))
                    {
                        selectedIndex = i;
                    }
                }
                if (selectedIndex < 0 && _profiles.Count > 0)
                {
                    selectedIndex = 0;
                }
                if (selectedIndex >= 0)
                {
                    _cboProfiles.SelectedIndex = selectedIndex;
                }

                PopulateAccountsGrid();
                PopulateInstalledSignaturesList();

                SetStatus(string.Format("Loaded {0} profile(s) and {1} installed signature(s).", _profiles.Count, _signatures.Count));
            }
            catch (Exception ex)
            {
                SetStatus("Error loading data: " + ex.Message);
                MessageBox.Show("Failed to read Outlook configuration:\r\n\r\n" + ex.Message,
                    "OC Sig Installer", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                _suppressEvents = false;
            }
        }

        private void PopulateSignatureDropdowns()
        {
            _cboQuickSig.Items.Clear();
            _cboQuickSig.Items.Add(OutlookRegistryService.NoneSignatureLabel);

            _colNewSig.Items.Clear();
            _colReplySig.Items.Clear();
            _colNewSig.Items.Add(OutlookRegistryService.NoneSignatureLabel);
            _colReplySig.Items.Add(OutlookRegistryService.NoneSignatureLabel);

            for (int i = 0; i < _signatures.Count; i++)
            {
                string name = _signatures[i].Name;
                _cboQuickSig.Items.Add(name);
                _colNewSig.Items.Add(name);
                _colReplySig.Items.Add(name);
            }

            if (_cboQuickSig.Items.Count > 0)
            {
                _cboQuickSig.SelectedIndex = _cboQuickSig.Items.Count > 1 ? 1 : 0;
            }
        }

        private void EnsureComboContains(DataGridViewComboBoxColumn col, string value)
        {
            if (string.IsNullOrEmpty(value)) return;
            if (!col.Items.Contains(value))
            {
                col.Items.Add(value);
            }
        }

        private void PopulateAccountsGrid()
        {
            _gridAccounts.Rows.Clear();
            OutlookProfile selected = _cboProfiles.SelectedItem as OutlookProfile;
            if (selected == null)
            {
                _lblAccountCount.Text = "No Outlook profiles found";
                return;
            }

            _lblAccountCount.Text = string.Format("{0} email account(s)", selected.Accounts.Count);

            for (int i = 0; i < selected.Accounts.Count; i++)
            {
                OutlookAccount acct = selected.Accounts[i];
                string newVal = string.IsNullOrEmpty(acct.NewSignature)
                    ? OutlookRegistryService.NoneSignatureLabel
                    : acct.NewSignature;
                string repVal = string.IsNullOrEmpty(acct.ReplyForwardSignature)
                    ? OutlookRegistryService.NoneSignatureLabel
                    : acct.ReplyForwardSignature;

                EnsureComboContains(_colNewSig, newVal);
                EnsureComboContains(_colReplySig, repVal);

                int rowIdx = _gridAccounts.Rows.Add(
                    acct.EffectiveEmail,
                    acct.DisplayName,
                    acct.AccountType,
                    newVal,
                    repVal);
                _gridAccounts.Rows[rowIdx].Tag = acct;
            }
        }

        private void PopulateInstalledSignaturesList()
        {
            string prevSelected = "";
            if (_lvSignatures.SelectedItems.Count > 0)
            {
                prevSelected = _lvSignatures.SelectedItems[0].Text;
            }

            _lvSignatures.Items.Clear();
            for (int i = 0; i < _signatures.Count; i++)
            {
                SignatureInfo sig = _signatures[i];
                ListViewItem item = new ListViewItem(sig.Name);
                item.SubItems.Add(sig.FormatsSummary);
                item.SubItems.Add(sig.LastModified == DateTime.MinValue ? "" : sig.LastModified.ToString("yyyy-MM-dd HH:mm"));
                item.Tag = sig;
                if (sig.IsRoamingNamed)
                {
                    item.ToolTipText = "This signature name includes an email suffix (typical of Outlook Roaming Signatures).";
                }
                _lvSignatures.Items.Add(item);

                if (!string.IsNullOrEmpty(prevSelected) &&
                    string.Equals(sig.Name, prevSelected, StringComparison.OrdinalIgnoreCase))
                {
                    item.Selected = true;
                }
            }
        }

        private void UpdatePreviewMode()
        {
            if (_previewPlainText)
            {
                _btnPreviewText.BackColor = PrimaryNavy;
                _btnPreviewText.ForeColor = Color.White;
                _btnPreviewText.FlatAppearance.BorderColor = PrimaryNavy;

                _btnPreviewHtml.BackColor = Color.White;
                _btnPreviewHtml.ForeColor = TextDark;
                _btnPreviewHtml.FlatAppearance.BorderColor = CardBorder;

                _webPreview.Visible = false;
                _txtPreview.Visible = true;
                _txtPreview.Text = _currentPreviewText;
            }
            else
            {
                _btnPreviewHtml.BackColor = PrimaryNavy;
                _btnPreviewHtml.ForeColor = Color.White;
                _btnPreviewHtml.FlatAppearance.BorderColor = PrimaryNavy;

                _btnPreviewText.BackColor = Color.White;
                _btnPreviewText.ForeColor = TextDark;
                _btnPreviewText.FlatAppearance.BorderColor = CardBorder;

                _txtPreview.Visible = false;
                _webPreview.Visible = true;
                _webPreview.DocumentText = string.IsNullOrEmpty(_currentPreviewHtml)
                    ? "<html><body style='font-family:Segoe UI,Arial,sans-serif;color:#8896a6;padding:24px;'>No HTML preview available.</body></html>"
                    : _currentPreviewHtml;
            }
        }

        private void LoadPreviewFromSignature(SignatureInfo sig)
        {
            if (sig == null) return;
            _lblPreviewTitle.Text = "Previewing installed signature: " + sig.Name;
            _currentPreviewHtml = "";
            _currentPreviewText = "";

            try
            {
                if (sig.HasHtm && File.Exists(sig.HtmPath))
                {
                    string html = File.ReadAllText(sig.HtmPath, Encoding.UTF8);
                    _currentPreviewHtml = html;
                }
                if (sig.HasTxt && File.Exists(sig.TxtPath))
                {
                    _currentPreviewText = File.ReadAllText(sig.TxtPath, Encoding.UTF8);
                }
                else if (!string.IsNullOrEmpty(_currentPreviewHtml))
                {
                    _currentPreviewText = SignatureFileService.ConvertHtmlToPlainText(_currentPreviewHtml);
                }
            }
            catch (Exception ex)
            {
                _currentPreviewText = "Error loading preview: " + ex.Message;
            }

            UpdatePreviewMode();
        }

        private void LoadPreviewFromStagedFile(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath)) return;
            _lblPreviewTitle.Text = "Previewing staged file: " + Path.GetFileName(filePath);
            try
            {
                string html = File.ReadAllText(filePath, Encoding.UTF8);
                _currentPreviewHtml = html;
                _currentPreviewText = SignatureFileService.ConvertHtmlToPlainText(html);
            }
            catch (Exception ex)
            {
                _currentPreviewHtml = "";
                _currentPreviewText = "Error loading file: " + ex.Message;
            }
            UpdatePreviewMode();
        }

        private void SetStagedFile(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath)) return;
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext != ".htm" && ext != ".html")
            {
                MessageBox.Show("Please select an .htm or .html signature file.",
                    "Unsupported File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _stagedHtmPath = filePath;
            _txtSourceFile.Text = filePath;
            _txtSigName.Text = Path.GetFileNameWithoutExtension(filePath);
            _lblDropHint.Text = "Staged: " + Path.GetFileName(filePath);
            LoadPreviewFromStagedFile(filePath);
            SetStatus("Staged signature file: " + filePath);
        }

        private void SetStatus(string message)
        {
            _lblStatusMsg.Text = message;
        }

        // Event handlers
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            LoadAllData(true);
        }

        private void BtnGitHub_Click(object sender, EventArgs e)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(GitHubRepoUrl);
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open GitHub repository:\r\n" + GitHubRepoUrl + "\r\n\r\n" + ex.Message,
                    "OC Sig Installer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static Bitmap CreateGitHubIconBitmap(int size, Color color)
        {
            Bitmap bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                float s = size / 24.0f;
                using (Brush bg = new SolidBrush(color))
                using (Brush cut = new SolidBrush(Color.FromArgb(37, 68, 114)))
                {
                    // Outer circle
                    g.FillEllipse(bg, 1.0f * s, 1.0f * s, 22.0f * s, 22.0f * s);

                    // Head
                    g.FillEllipse(cut, 6.2f * s, 6.2f * s, 11.6f * s, 8.6f * s);

                    // Left ear
                    PointF[] leftEar = new PointF[]
                    {
                        new PointF(7.2f * s, 8.5f * s),
                        new PointF(6.5f * s, 4.5f * s),
                        new PointF(10.2f * s, 6.6f * s)
                    };
                    g.FillPolygon(cut, leftEar);

                    // Right ear
                    PointF[] rightEar = new PointF[]
                    {
                        new PointF(16.8f * s, 8.5f * s),
                        new PointF(17.5f * s, 4.5f * s),
                        new PointF(13.8f * s, 6.6f * s)
                    };
                    g.FillPolygon(cut, rightEar);

                    // Torso / shoulders
                    g.FillEllipse(cut, 8.2f * s, 13.6f * s, 7.6f * s, 9.8f * s);

                    // Tail
                    using (Pen tailPen = new Pen(cut, 2.0f * s))
                    {
                        tailPen.StartCap = LineCap.Round;
                        tailPen.EndCap = LineCap.Round;
                        g.DrawBezier(tailPen,
                            new PointF(9.0f * s, 18.0f * s),
                            new PointF(5.6f * s, 18.2f * s),
                            new PointF(5.6f * s, 15.6f * s),
                            new PointF(4.4f * s, 15.4f * s));
                    }

                    // Bottom mask (keep circle silhouette clean)
                    using (Pen ringPen = new Pen(color, 1.4f * s))
                    {
                        g.DrawEllipse(ringPen, 1.0f * s, 1.0f * s, 22.0f * s, 22.0f * s);
                    }
                }
            }
            return bmp;
        }

        private void CboProfiles_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            PopulateAccountsGrid();
        }

        private void BtnQuickApply_Click(object sender, EventArgs e)
        {
            if (_cboQuickSig.SelectedItem == null) return;
            if (!_chkQuickNew.Checked && !_chkQuickReply.Checked)
            {
                MessageBox.Show("Check 'New' and/or 'Replies' before applying.",
                    "OC Sig Installer", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string targetSig = _cboQuickSig.SelectedItem.ToString();
            EnsureComboContains(_colNewSig, targetSig);
            EnsureComboContains(_colReplySig, targetSig);

            for (int i = 0; i < _gridAccounts.Rows.Count; i++)
            {
                DataGridViewRow row = _gridAccounts.Rows[i];
                if (_chkQuickNew.Checked)
                {
                    row.Cells[3].Value = targetSig;
                }
                if (_chkQuickReply.Checked)
                {
                    row.Cells[4].Value = targetSig;
                }
            }

            SetStatus(string.Format("Staged '{0}' for all accounts in the grid. Click 'Save Assignments' to write changes.", targetSig));
        }

        private void BtnSaveAssignments_Click(object sender, EventArgs e)
        {
            if (_gridAccounts.Rows.Count == 0)
            {
                MessageBox.Show("There are no accounts to update in the selected profile.",
                    "OC Sig Installer", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            _gridAccounts.EndEdit();

            try
            {
                int updated = 0;
                for (int i = 0; i < _gridAccounts.Rows.Count; i++)
                {
                    DataGridViewRow row = _gridAccounts.Rows[i];
                    OutlookAccount acct = row.Tag as OutlookAccount;
                    if (acct == null) continue;

                    string newSig = row.Cells[3].Value != null ? row.Cells[3].Value.ToString() : "";
                    string repSig = row.Cells[4].Value != null ? row.Cells[4].Value.ToString() : "";
                    OutlookRegistryService.SetAccountSignatures(acct, newSig, repSig);
                    updated++;
                }

                string msg = string.Format("Saved signature assignments for {0} account(s).", updated);
                if (OutlookRegistryService.IsOutlookRunning())
                {
                    msg += " Restart Outlook Classic for changes to take full effect.";
                }
                SetStatus(msg);
                MessageBox.Show(msg, "Assignments Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                SetStatus("Save failed: " + ex.Message);
                MessageBox.Show("Failed to save signature assignments:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ChkDisableRoaming_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            try
            {
                bool disable = _chkDisableRoaming.Checked;
                OutlookRegistryService.SetDisableRoamingSignatures(_env.OfficeVersion, disable);
                _env.DisableRoamingSignatures = disable;

                if (disable)
                {
                    _lblRoamingPill.Text = "Roaming: Disabled";
                    _lblRoamingPill.BackColor = GreenBg;
                    _lblRoamingPill.ForeColor = GreenFg;
                    SetStatus("Cloud Roaming Signatures disabled in Outlook Setup registry.");
                }
                else
                {
                    _lblRoamingPill.Text = "Roaming: Enabled";
                    _lblRoamingPill.BackColor = AmberBg;
                    _lblRoamingPill.ForeColor = AmberFg;
                    SetStatus("Cloud Roaming Signatures re-enabled in Outlook Setup registry.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to update Roaming Signatures setting:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnClearGlobalOverride_Click(object sender, EventArgs e)
        {
            DialogResult dr = MessageBox.Show(
                "Remove global NewSignature and ReplySignature values from MailSettings so per-account assignments work cleanly?",
                "Clear Global Override",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (dr != DialogResult.Yes) return;

            try
            {
                OutlookRegistryService.ClearGlobalMailSettingsOverride(_env.OfficeVersion);
                LoadAllData(true);
                SetStatus("Cleared global MailSettings signature override.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to clear global override:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DropZone_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0)
                {
                    string ext = Path.GetExtension(files[0]).ToLowerInvariant();
                    if (ext == ".htm" || ext == ".html")
                    {
                        e.Effect = DragDropEffects.Copy;
                        return;
                    }
                }
            }
            e.Effect = DragDropEffects.None;
        }

        private void DropZone_DragDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0)
                {
                    SetStagedFile(files[0]);
                }
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Select HTML Signature File";
                ofd.Filter = "HTML Signature Files (*.htm;*.html)|*.htm;*.html|All Files (*.*)|*.*";
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    SetStagedFile(ofd.FileName);
                }
            }
        }

        private void BtnInstall_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_stagedHtmPath) || !File.Exists(_stagedHtmPath))
            {
                MessageBox.Show("Please choose or drag-and-drop an .htm / .html signature file first.",
                    "No File Selected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string name = SignatureFileService.SanitizeSignatureName(_txtSigName.Text);
            if (string.IsNullOrEmpty(name))
            {
                MessageBox.Show("Please enter a valid signature name.",
                    "Invalid Name", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SignatureInfo installed = SignatureFileService.InstallSignature(
                    _stagedHtmPath, name, _env.SignaturesPath, _chkAutoGen.Checked);

                string assignSummary = "";
                if (_chkAssignAfterInstall.Checked)
                {
                    OutlookProfile profile = _cboProfiles.SelectedItem as OutlookProfile;
                    if (profile != null && profile.Accounts.Count > 0)
                    {
                        for (int i = 0; i < profile.Accounts.Count; i++)
                        {
                            OutlookRegistryService.SetAccountSignatures(profile.Accounts[i], installed.Name, installed.Name);
                        }
                        assignSummary = string.Format(" Assigned to {0} account(s) in profile '{1}'.",
                            profile.Accounts.Count, profile.Name);
                    }
                }

                LoadAllData(true);

                // Select newly installed signature in list
                for (int i = 0; i < _lvSignatures.Items.Count; i++)
                {
                    if (string.Equals(_lvSignatures.Items[i].Text, installed.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        _lvSignatures.Items[i].Selected = true;
                        _lvSignatures.EnsureVisible(i);
                        break;
                    }
                }

                string msg = string.Format("Installed signature '{0}' ({1}).{2}",
                    installed.Name, installed.FormatsSummary, assignSummary);
                if (OutlookRegistryService.IsOutlookRunning())
                {
                    msg += "\r\n\r\nNote: Restart Outlook Classic to see the updated signature.";
                }
                SetStatus(msg.Replace("\r\n\r\n", " "));
                MessageBox.Show(msg, "Signature Installed", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                SetStatus("Install failed: " + ex.Message);
                MessageBox.Show("Failed to install signature:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LvSignatures_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvSignatures.SelectedItems.Count == 0) return;
            SignatureInfo sig = _lvSignatures.SelectedItems[0].Tag as SignatureInfo;
            if (sig != null)
            {
                LoadPreviewFromSignature(sig);
            }
        }

        private void BtnDeleteSig_Click(object sender, EventArgs e)
        {
            if (_lvSignatures.SelectedItems.Count == 0)
            {
                MessageBox.Show("Select a signature to delete.",
                    "OC Sig Installer", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SignatureInfo sig = _lvSignatures.SelectedItems[0].Tag as SignatureInfo;
            if (sig == null) return;

            DialogResult dr = MessageBox.Show(
                string.Format("Delete signature '{0}' and all its associated files (.htm, .rtf, .txt, _files) from:\r\n{1}?",
                    sig.Name, _env.SignaturesPath),
                "Confirm Delete",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) return;

            try
            {
                SignatureFileService.DeleteSignature(sig.Name, _env.SignaturesPath);
                LoadAllData(true);
                _currentPreviewHtml = "";
                _currentPreviewText = "";
                _lblPreviewTitle.Text = "Select a signature or browse an HTML file to preview.";
                UpdatePreviewMode();
                SetStatus(string.Format("Deleted signature '{0}'.", sig.Name));
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to delete signature:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnOpenFolder_Click(object sender, EventArgs e)
        {
            try
            {
                if (!Directory.Exists(_env.SignaturesPath))
                {
                    Directory.CreateDirectory(_env.SignaturesPath);
                }
                Process.Start("explorer.exe", "\"" + _env.SignaturesPath + "\"");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open Signatures folder:\r\n\r\n" + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
