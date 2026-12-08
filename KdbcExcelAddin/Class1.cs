using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;

namespace KdbcExcelAddin
{
    [ComVisible(true)]
    public class KdbcTaskPane : UserControl
    {
        private const string ProjectDir = @"D:\Anirban\Projects\KDBC PivotGen";
        private const string ServerUrl = "http://127.0.0.1:5055";
        private const string PlaceholderText = "Ask KDBC PivotGen...";
        private static Process? _serverProcess;

        private readonly Panel chatViewport;
        private readonly Panel chatContent;
        private readonly RoundedPanel welcomeCard;
        private Label welcomeSubLabel = null!;
        private readonly List<PillButton> quickButtons = new List<PillButton>();
        private readonly List<ChatBubble> bubbles = new List<ChatBubble>();
        private readonly List<(string Role, string Text)> _chatHistory = new List<(string Role, string Text)>();

        private readonly TextBox promptInput;
        private readonly PillButton sendBtn;
        private readonly PillButton refBtn;
        private readonly Panel statusBar;
        private readonly StatusDot statusDot;
        private bool _isPlaceholder = true;
        private string? _referenceFilePath;

        private static string GetAppDir()
        {
            string xllDir = Path.GetDirectoryName(ExcelDna.Integration.ExcelDnaUtil.XllPath)
                            ?? AppDomain.CurrentDomain.BaseDirectory;
            return File.Exists(Path.Combine(xllDir, "KDBC_Bridge.exe")) ? xllDir : ProjectDir;
        }

        private static string GetConfigPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string configDir = Path.Combine(appData, "KDBC_PivotGen");
            Directory.CreateDirectory(configDir);
            return Path.Combine(configDir, "config.json");
        }

        private static bool HasSavedApiKey()
        {
            try
            {
                string cfg = GetConfigPath();
                return File.Exists(cfg) && File.ReadAllText(cfg).Contains("AIza");
            }
            catch
            {
                return false;
            }
        }

        // Intercept Ctrl+C and Ctrl+A before Excel's worksheet accelerator steals them
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (this.ActiveControl is TextBox tb)
            {
                if (keyData == (Keys.Control | Keys.C))
                {
                    if (tb.SelectionLength > 0)
                        tb.Copy();
                    else if (!string.IsNullOrEmpty(tb.Text))
                        Clipboard.SetText(tb.Text);
                    return true;
                }
                if (keyData == (Keys.Control | Keys.A))
                {
                    tb.SelectAll();
                    return true;
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        public KdbcTaskPane()
        {
            this.BackColor = Color.FromArgb(27, 27, 29);
            this.ForeColor = Color.FromArgb(236, 236, 241);
            this.Font = new Font("Segoe UI", 9.5f);

            // 1. Compact Toolbar Header (Logo + Status Dot on left; Ref / Clear / Key on right)
            var header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 42,
                BackColor = Color.FromArgb(37, 37, 40),
                Padding = new Padding(10, 7, 10, 7)
            };
            header.Paint += (s, e) =>
            {
                using var pen = new Pen(Color.FromArgb(52, 52, 58));
                e.Graphics.DrawLine(pen, 0, header.Height - 1, header.Width, header.Height - 1);
            };

            var keyBtn = new PillButton("Key", Color.FromArgb(50, 50, 56), Color.FromArgb(64, 64, 72), Color.White)
            {
                Dock = DockStyle.Right,
                Width = 44,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold)
            };
            keyBtn.Click += (s, e) => OpenApiKeyDialog();

            var spacer1 = new Panel { Dock = DockStyle.Right, Width = 5 };

            var clearBtn = new PillButton("Clear", Color.FromArgb(44, 44, 50), Color.FromArgb(58, 58, 66), Color.Gainsboro)
            {
                Dock = DockStyle.Right,
                Width = 50,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Regular)
            };
            clearBtn.Click += (s, e) => ResetChat();

            var spacer2 = new Panel { Dock = DockStyle.Right, Width = 5 };

            refBtn = new PillButton("Ref", Color.FromArgb(44, 44, 50), Color.FromArgb(58, 58, 66), Color.FromArgb(147, 197, 253))
            {
                Dock = DockStyle.Right,
                Width = 46,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold)
            };
            refBtn.Click += (s, e) => SelectReferenceTemplate();

            header.Controls.Add(keyBtn);
            header.Controls.Add(spacer1);
            header.Controls.Add(clearBtn);
            header.Controls.Add(spacer2);
            header.Controls.Add(refBtn);

            var brandPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.Transparent
            };

            int dotX = 2;
            string logoPath = Path.Combine(GetAppDir(), "logo.png");
            if (File.Exists(logoPath))
            {
                using var tempImg = Image.FromFile(logoPath);
                var logoBox = new PictureBox
                {
                    Image = new Bitmap(tempImg),
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Location = new Point(0, 2),
                    Size = new Size(24, 24)
                };
                brandPanel.Controls.Add(logoBox);
                dotX = 30;
            }

            statusDot = new StatusDot(HasSavedApiKey())
            {
                Location = new Point(dotX, 9)
            };
            brandPanel.Controls.Add(statusDot);

            header.Controls.Add(brandPanel);
            brandPanel.BringToFront();

            // 2. Bottom Input Container
            var inputFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 56,
                BackColor = Color.FromArgb(37, 37, 40),
                Padding = new Padding(10, 8, 10, 8)
            };
            inputFooter.Paint += (s, e) =>
            {
                using var pen = new Pen(Color.FromArgb(52, 52, 58));
                e.Graphics.DrawLine(pen, 0, 0, inputFooter.Width, 0);
            };

            var inputBoxFrame = new RoundedPanel(9, Color.FromArgb(27, 27, 29), Color.FromArgb(58, 58, 66))
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 7, 6, 6)
            };

            sendBtn = new PillButton("Send", Color.FromArgb(0, 120, 212), Color.FromArgb(16, 132, 221), Color.White)
            {
                Dock = DockStyle.Right,
                Width = 58,
                Font = new Font("Segoe UI", 8.8f, FontStyle.Bold)
            };
            sendBtn.Click += (s, e) => SendPrompt();

            var inputGap = new Panel { Dock = DockStyle.Right, Width = 6 };

            promptInput = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                BorderStyle = BorderStyle.None,
                BackColor = Color.FromArgb(27, 27, 29),
                ForeColor = Color.FromArgb(140, 140, 152),
                Font = new Font("Segoe UI", 9.2f),
                Text = PlaceholderText
            };
            promptInput.GotFocus += (s, e) =>
            {
                if (_isPlaceholder)
                {
                    _isPlaceholder = false;
                    promptInput.Text = "";
                    promptInput.ForeColor = Color.White;
                }
            };
            promptInput.LostFocus += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(promptInput.Text))
                {
                    _isPlaceholder = true;
                    promptInput.Text = PlaceholderText;
                    promptInput.ForeColor = Color.FromArgb(140, 140, 152);
                }
            };
            promptInput.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter && !e.Shift)
                {
                    e.SuppressKeyPress = true;
                    SendPrompt();
                }
            };

            inputBoxFrame.Controls.Add(promptInput);
            inputBoxFrame.Controls.Add(inputGap);
            inputBoxFrame.Controls.Add(sendBtn);
            inputFooter.Controls.Add(inputBoxFrame);

            // 3. Thinking Status Strip
            statusBar = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 24,
                BackColor = Color.FromArgb(27, 27, 29),
                Visible = false
            };
            var statusText = new Label
            {
                Text = "●  Thinking and building in Excel...",
                UseMnemonic = false,
                Dock = DockStyle.Fill,
                ForeColor = Color.FromArgb(0, 200, 180),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Italic),
                Padding = new Padding(14, 2, 10, 0)
            };
            statusBar.Controls.Add(statusText);

            // 4. Scrollable Chat Area + Welcome Card
            chatViewport = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.FromArgb(27, 27, 29)
            };
            chatContent = new Panel
            {
                Location = new Point(0, 0),
                Size = new Size(340, 400),
                BackColor = Color.FromArgb(27, 27, 29)
            };
            chatViewport.Controls.Add(chatContent);

            welcomeCard = BuildWelcomeCard();
            chatContent.Controls.Add(welcomeCard);

            chatViewport.Resize += (s, e) => LayoutMessages(scrollToBottom: false);

            this.Controls.Add(chatViewport);
            this.Controls.Add(statusBar);
            this.Controls.Add(inputFooter);
            this.Controls.Add(header);

            LayoutMessages(scrollToBottom: false);
            Task.Run(() => EnsureServerRunning());
        }

        private void SelectReferenceTemplate()
        {
            if (!string.IsNullOrEmpty(_referenceFilePath))
            {
                var choice = MessageBox.Show(
                    $"Active reference:\n{Path.GetFileName(_referenceFilePath)}\n\nClick YES to choose a different file/image, or NO to clear it.",
                    "Dashboard Reference Preference",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question);

                if (choice == DialogResult.No)
                {
                    _referenceFilePath = null;
                    refBtn.LabelText = "Ref";
                    AppendChat("KDBC", "Reference template cleared.");
                    return;
                }
                if (choice != DialogResult.Yes) return;
            }

            using var ofd = new OpenFileDialog
            {
                Title = "Upload Reference Excel Template or Dashboard Image",
                Filter = "Dashboard Reference (*.xlsx;*.xlsm;*.xls;*.png;*.jpg;*.jpeg;*.webp)|*.xlsx;*.xlsm;*.xls;*.png;*.jpg;*.jpeg;*.webp|Excel Workbooks (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Dashboard Images (*.png;*.jpg;*.jpeg;*.webp)|*.png;*.jpg;*.jpeg;*.webp"
            };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                _referenceFilePath = ofd.FileName;
                refBtn.LabelText = "Ref*";
                AppendChat("KDBC", $"Reference loaded: {Path.GetFileName(_referenceFilePath)}. Ask me to build a dashboard and I'll match its layout, KPIs, and charts.");
            }
        }

        private RoundedPanel BuildWelcomeCard()
        {
            var card = new RoundedPanel(10, Color.FromArgb(36, 36, 40), Color.FromArgb(52, 52, 58))
            {
                Size = new Size(316, 265)
            };

            var heading = new Label
            {
                Text = "AI Dashboard & Pivot Assistant",
                UseMnemonic = false,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 200, 180),
                Location = new Point(12, 12),
                AutoSize = true
            };

            welcomeSubLabel = new Label
            {
                Text = "Auto-builds 5 executive dashboard layouts with live formula KPIs on any data—or upload a Ref file/image.",
                UseMnemonic = false,
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(170, 170, 184),
                Location = new Point(12, 36),
                Size = new Size(292, 42)
            };

            card.Controls.Add(heading);
            card.Controls.Add(welcomeSubLabel);

            string[] prompts =
            {
                "Build an Executive Dashboard with KPI cards, charts & slicer",
                "Build a Spotlight Dashboard with wide charts & doughnut panel",
                "Create a Financial Scorecard dashboard with 6 live KPI cards",
                "Build a Split-KPI Dashboard with left KPI stack & trend chart"
            };

            foreach (string qp in prompts)
            {
                string captured = qp;
                var chip = new PillButton(captured, Color.FromArgb(44, 44, 50), Color.FromArgb(55, 62, 74), Color.FromArgb(195, 226, 255))
                {
                    Size = new Size(292, 32),
                    Font = new Font("Segoe UI", 8.3f),
                    AlignLeft = true
                };
                chip.Click += (s, e) =>
                {
                    _isPlaceholder = false;
                    promptInput.ForeColor = Color.White;
                    promptInput.Text = captured;
                    SendPrompt();
                };
                quickButtons.Add(chip);
                card.Controls.Add(chip);
            }

            return card;
        }

        private void LayoutMessages(bool scrollToBottom)
        {
            for (int pass = 0; pass < 2; pass++)
            {
                int prevClientW = chatViewport.ClientSize.Width;
                int availWidth = Math.Max(220, prevClientW - 26);
                int y = 12;

                if (welcomeCard.Visible)
                {
                    welcomeCard.Location = new Point(12, y);
                    welcomeCard.Width = availWidth;

                    int innerW = availWidth - 24;
                    Size subMeasured = TextRenderer.MeasureText(
                        welcomeSubLabel.Text,
                        welcomeSubLabel.Font,
                        new Size(innerW, int.MaxValue),
                        TextFormatFlags.WordBreak);
                    welcomeSubLabel.Size = new Size(innerW, subMeasured.Height + 4);

                    int chipY = welcomeSubLabel.Bottom + 10;
                    foreach (var btn in quickButtons)
                    {
                        btn.Location = new Point(12, chipY);
                        btn.Width = innerW;
                        chipY += btn.Height + 7;
                    }

                    welcomeCard.Height = chipY + 7;
                    y += welcomeCard.Height + 12;
                }

                foreach (var bubble in bubbles)
                {
                    bubble.UpdateLayout(availWidth);
                    int x = bubble.IsUser ? (12 + availWidth - bubble.Width) : 12;
                    bubble.Location = new Point(x, y);
                    y += bubble.Height + 10;
                }

                int totalHeight = Math.Max(y + 12, chatViewport.ClientSize.Height);
                chatContent.Size = new Size(Math.Max(100, chatViewport.ClientSize.Width - 2), totalHeight);

                if (chatViewport.ClientSize.Width == prevClientW)
                    break;
            }

            chatViewport.AutoScrollPosition = scrollToBottom
                ? new Point(0, chatContent.Height)
                : new Point(0, -chatViewport.AutoScrollPosition.Y);
        }

        public void AppendChat(string sender, string message)
        {
            welcomeCard.Visible = false;
            bool isUser = sender == "You";
            var bubble = new ChatBubble(sender, message, isUser);
            bubbles.Add(bubble);
            chatContent.Controls.Add(bubble);
            LayoutMessages(scrollToBottom: true);
        }

        private void ResetChat()
        {
            foreach (var b in bubbles)
            {
                chatContent.Controls.Remove(b);
                b.Dispose();
            }
            bubbles.Clear();
            _chatHistory.Clear();
            welcomeCard.Visible = true;
            LayoutMessages(scrollToBottom: false);
        }

        private static bool IsServerAlive()
        {
            try
            {
                var req = (HttpWebRequest)WebRequest.Create($"{ServerUrl}/health");
                req.Timeout = 800;
                using var resp = (HttpWebResponse)req.GetResponse();
                return resp.StatusCode == HttpStatusCode.OK;
            }
            catch
            {
                return false;
            }
        }

        private static void EnsureServerRunning()
        {
            if (IsServerAlive()) return;

            try
            {
                if (_serverProcess == null || _serverProcess.HasExited)
                {
                    string appDir = GetAppDir();
                    string exePath = Path.Combine(appDir, "KDBC_Bridge.exe");

                    var psi = File.Exists(exePath)
                        ? new ProcessStartInfo
                        {
                            FileName = exePath,
                            Arguments = "--server",
                            WorkingDirectory = appDir,
                            UseShellExecute = false,
                            CreateNoWindow = true
                        }
                        : new ProcessStartInfo
                        {
                            FileName = "python",
                            Arguments = "cli_bridge.py --server",
                            WorkingDirectory = ProjectDir,
                            UseShellExecute = false,
                            CreateNoWindow = true
                        };

                    _serverProcess = Process.Start(psi);
                }

                for (int i = 0; i < 16; i++)
                {
                    if (IsServerAlive()) return;
                    System.Threading.Thread.Sleep(500);
                }
            }
            catch { }
        }

        private static string EscapeJson(string text)
        {
            return text
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"")
                .Replace("\r", "")
                .Replace("\n", "\\n")
                .Replace("\t", "\\t");
        }

        private async void SendPrompt()
        {
            if (_isPlaceholder) return;
            string text = promptInput.Text.Trim();
            if (string.IsNullOrEmpty(text)) return;

            var historySnapshot = new List<(string Role, string Text)>(_chatHistory);
            string refSnapshot = _referenceFilePath ?? "";

            promptInput.Clear();
            AppendChat("You", text);

            sendBtn.Enabled = false;
            sendBtn.LabelText = "...";
            promptInput.Enabled = false;
            statusBar.Visible = true;

            string result = await Task.Run(() => AskWarmServer(text, historySnapshot, refSnapshot));

            _chatHistory.Add(("user", text));
            _chatHistory.Add(("assistant", result));
            while (_chatHistory.Count > 10)
            {
                _chatHistory.RemoveAt(0);
            }

            statusBar.Visible = false;
            AppendChat("KDBC", result);

            sendBtn.Enabled = true;
            sendBtn.LabelText = "Send";
            promptInput.Enabled = true;
            promptInput.Focus();
        }

        private string AskWarmServer(string prompt, List<(string Role, string Text)> history, string referenceFile)
        {
            try
            {
                EnsureServerRunning();

                var sb = new StringBuilder();
                sb.Append("{\"prompt\": \"").Append(EscapeJson(prompt))
                  .Append("\", \"reference_file\": \"").Append(EscapeJson(referenceFile))
                  .Append("\", \"history\": [");
                for (int i = 0; i < history.Count; i++)
                {
                    if (i > 0) sb.Append(", ");
                    sb.Append("{\"role\": \"")
                      .Append(EscapeJson(history[i].Role))
                      .Append("\", \"text\": \"")
                      .Append(EscapeJson(history[i].Text))
                      .Append("\"}");
                }
                sb.Append("]}");

                byte[] data = Encoding.UTF8.GetBytes(sb.ToString());

                var req = (HttpWebRequest)WebRequest.Create($"{ServerUrl}/ask");
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.ContentLength = data.Length;
                req.Timeout = 45000;

                using (var stream = req.GetRequestStream())
                {
                    stream.Write(data, 0, data.Length);
                }

                using var resp = (HttpWebResponse)req.GetResponse();
                using var reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8);
                string json = reader.ReadToEnd();

                var match = Regex.Match(json, "\"reply\"\\s*:\\s*\"((?:\\\\.|[^\"\\\\])*)\"");
                if (match.Success)
                {
                    return Regex.Unescape(match.Groups[1].Value);
                }
                return json;
            }
            catch (Exception ex)
            {
                return $"Bridge error: {ex.Message}";
            }
        }

        private void OpenApiKeyDialog()
        {
            using var dialog = new Form
            {
                Text = "Gemini API Key",
                Width = 400,
                Height = 165,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent,
                BackColor = Color.FromArgb(30, 30, 34),
                ForeColor = Color.White,
                MaximizeBox = false,
                MinimizeBox = false
            };

            var label = new Label
            {
                Text = "Paste your Gemini API Key (saved locally in AppData):",
                UseMnemonic = false,
                Left = 16,
                Top = 15,
                Width = 355,
                ForeColor = Color.Gainsboro
            };

            var keyBox = new TextBox
            {
                Left = 16,
                Top = 42,
                Width = 352,
                BackColor = Color.FromArgb(45, 45, 50),
                ForeColor = Color.White,
                UseSystemPasswordChar = true
            };

            var saveBtn = new Button
            {
                Text = "Save Key",
                Left = 278,
                Top = 82,
                Width = 90,
                Height = 30,
                BackColor = Color.FromArgb(0, 120, 212),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                DialogResult = DialogResult.OK
            };
            saveBtn.FlatAppearance.BorderSize = 0;

            dialog.Controls.Add(label);
            dialog.Controls.Add(keyBox);
            dialog.Controls.Add(saveBtn);
            dialog.AcceptButton = saveBtn;

            if (dialog.ShowDialog() == DialogResult.OK)
            {
                string newKey = keyBox.Text.Trim();
                if (!string.IsNullOrEmpty(newKey))
                {
                    string safeKey = newKey.Replace("\\", "\\\\").Replace("\"", "\\\"");
                    File.WriteAllText(GetConfigPath(), $"{{\"api_key\": \"{safeKey}\"}}");
                    statusDot.SetReady(true);
                    AppendChat("KDBC", "Gemini API key updated and saved.");
                }
            }
        }

        // --- Custom Modern GDI+ Controls ---

        private sealed class StatusDot : Control
        {
            private bool _ready;
            public StatusDot(bool ready)
            {
                _ready = ready;
                this.Size = new Size(10, 10);
                this.SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            }

            public void SetReady(bool ready)
            {
                _ready = ready;
                this.Invalidate();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                Color c = _ready ? Color.FromArgb(34, 197, 94) : Color.FromArgb(234, 179, 8);
                using var brush = new SolidBrush(c);
                e.Graphics.FillEllipse(brush, 1, 1, 7, 7);
            }
        }

        private sealed class RoundedPanel : Panel
        {
            private readonly int _radius;
            private readonly Color _fill;
            private readonly Color _border;

            public RoundedPanel(int radius, Color fill, Color border)
            {
                _radius = radius;
                _fill = fill;
                _border = border;
                this.SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                var rect = new Rectangle(0, 0, this.Width - 1, this.Height - 1);
                using var path = CreateRoundRect(rect, _radius);
                using var brush = new SolidBrush(_fill);
                using var pen = new Pen(_border);
                e.Graphics.FillPath(brush, path);
                e.Graphics.DrawPath(pen, path);
            }
        }

        private sealed class PillButton : Control
        {
            private readonly Color _normal;
            private readonly Color _hover;
            private readonly Color _fg;
            private bool _hovered;
            private string _label;

            public bool AlignLeft { get; set; }

            public string LabelText
            {
                get => _label;
                set { _label = value; this.Invalidate(); }
            }

            public PillButton(string text, Color normal, Color hover, Color fg)
            {
                _label = text;
                _normal = normal;
                _hover = hover;
                _fg = fg;
                this.Cursor = Cursors.Hand;
                this.SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            }

            protected override void OnMouseEnter(EventArgs e) { _hovered = true; this.Invalidate(); base.OnMouseEnter(e); }
            protected override void OnMouseLeave(EventArgs e) { _hovered = false; this.Invalidate(); base.OnMouseLeave(e); }

            protected override void OnPaint(PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                var rect = new Rectangle(0, 0, this.Width - 1, this.Height - 1);
                using var path = CreateRoundRect(rect, 7);
                Color fill = !this.Enabled ? Color.FromArgb(55, 55, 62) : (_hovered ? _hover : _normal);
                using var brush = new SolidBrush(fill);
                using var pen = new Pen(Color.FromArgb(66, 66, 74));
                e.Graphics.FillPath(brush, path);
                e.Graphics.DrawPath(pen, path);

                var flags = TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis |
                            (AlignLeft ? TextFormatFlags.Left : TextFormatFlags.HorizontalCenter);
                var textRect = AlignLeft ? new Rectangle(10, 0, this.Width - 16, this.Height) : rect;
                TextRenderer.DrawText(e.Graphics, _label, this.Font, textRect, _fg, flags);
            }
        }

        private sealed class ChatBubble : Panel
        {
            private readonly string _sender;
            private readonly string _message;
            private readonly TextBox _selectableText;
            private readonly Label? _copyTag;
            public bool IsUser { get; }

            private static readonly Font TagFont = new Font("Segoe UI", 7.8f, FontStyle.Bold);
            private static readonly Font CopyFont = new Font("Segoe UI", 7.5f, FontStyle.Regular);
            private static readonly Font BodyFont = new Font("Segoe UI", 9.3f, FontStyle.Regular);

            public ChatBubble(string sender, string message, bool isUser)
            {
                _sender = sender;
                _message = message;
                IsUser = isUser;
                this.SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

                Color fill = IsUser ? Color.FromArgb(14, 74, 123) : Color.FromArgb(38, 38, 42);
                Color fg = IsUser ? Color.White : Color.FromArgb(236, 236, 241);

                _selectableText = new TextBox
                {
                    Multiline = true,
                    ReadOnly = true,
                    BorderStyle = BorderStyle.None,
                    WordWrap = true,
                    ScrollBars = ScrollBars.None,
                    TabStop = true,
                    ShortcutsEnabled = true,
                    Cursor = Cursors.IBeam,
                    Font = BodyFont,
                    Text = message.Replace("\r\n", "\n").Replace("\n", "\r\n"),
                    BackColor = fill,
                    ForeColor = fg
                };

                _selectableText.MouseDown += (s, e) => _selectableText.Focus();
                this.MouseDown += (s, e) => _selectableText.Focus();

                var menu = new ContextMenuStrip();
                menu.Items.Add("Copy", null, (s, e) =>
                {
                    if (_selectableText.SelectionLength > 0)
                        _selectableText.Copy();
                    else
                        Clipboard.SetText(_message);
                });
                menu.Items.Add("Select All", null, (s, e) =>
                {
                    _selectableText.Focus();
                    _selectableText.SelectAll();
                });
                _selectableText.ContextMenuStrip = menu;

                if (!IsUser)
                {
                    _copyTag = new Label
                    {
                        Text = "Copy",
                        Font = CopyFont,
                        ForeColor = Color.FromArgb(150, 150, 165),
                        BackColor = fill,
                        AutoSize = true,
                        Cursor = Cursors.Hand
                    };
                    _copyTag.MouseEnter += (s, e) => _copyTag.ForeColor = Color.White;
                    _copyTag.MouseLeave += (s, e) => _copyTag.ForeColor = Color.FromArgb(150, 150, 165);
                    _copyTag.Click += async (s, e) =>
                    {
                        Clipboard.SetText(_message);
                        _copyTag.Text = "Copied!";
                        _copyTag.ForeColor = Color.FromArgb(0, 200, 180);
                        await Task.Delay(1400);
                        if (!_copyTag.IsDisposed)
                        {
                            _copyTag.Text = "Copy";
                            _copyTag.ForeColor = Color.FromArgb(150, 150, 165);
                        }
                    };
                    this.Controls.Add(_copyTag);
                }

                this.Controls.Add(_selectableText);
            }

            public void UpdateLayout(int containerWidth)
            {
                int maxBubbleWidth = (int)(containerWidth * (IsUser ? 0.84 : 0.90));
                int maxTextWidth = Math.Max(120, maxBubbleWidth - 24);

                Size measured = TextRenderer.MeasureText(
                    _message,
                    BodyFont,
                    new Size(maxTextWidth, int.MaxValue),
                    TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl);

                int width = IsUser
                    ? Math.Min(maxBubbleWidth, Math.Max(70, measured.Width + 28))
                    : maxBubbleWidth;
                int topOffset = IsUser ? 9 : 25;
                int textWidth = Math.Max(46, width - 22);
                int textHeight = measured.Height + 6;
                int height = topOffset + textHeight + 8;

                this.Size = new Size(width, height);
                _selectableText.Location = new Point(11, topOffset);
                _selectableText.Size = new Size(textWidth, textHeight);

                if (_copyTag != null)
                {
                    _copyTag.Location = new Point(width - _copyTag.Width - 11, 7);
                }
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                var rect = new Rectangle(0, 0, this.Width - 1, this.Height - 1);
                using var path = CreateRoundRect(rect, 10);

                Color fill = IsUser ? Color.FromArgb(14, 74, 123) : Color.FromArgb(38, 38, 42);
                Color border = IsUser ? Color.FromArgb(24, 98, 158) : Color.FromArgb(54, 54, 60);
                using var brush = new SolidBrush(fill);
                using var pen = new Pen(border);
                e.Graphics.FillPath(brush, path);
                e.Graphics.DrawPath(pen, path);

                if (!IsUser)
                {
                    TextRenderer.DrawText(
                        e.Graphics,
                        _sender,
                        TagFont,
                        new Point(11, 7),
                        Color.FromArgb(0, 200, 180));
                }
            }
        }

        private static GraphicsPath CreateRoundRect(Rectangle r, int radius)
        {
            int d = radius * 2;
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    [ComVisible(true)]
    public class RibbonController : ExcelRibbon
    {
        private static string LogoPath
        {
            get
            {
                string xllDir = Path.GetDirectoryName(ExcelDna.Integration.ExcelDnaUtil.XllPath)
                                ?? AppDomain.CurrentDomain.BaseDirectory;
                string localLogo = Path.Combine(xllDir, "logo.png");
                return File.Exists(localLogo) ? localLogo : @"D:\Anirban\Projects\KDBC PivotGen\logo.png";
            }
        }

        private readonly Dictionary<long, CustomTaskPane> _taskPanes = new Dictionary<long, CustomTaskPane>();

        private static long GetActiveExcelHwnd()
        {
            object app = ExcelDna.Integration.ExcelDnaUtil.Application;
            object? hwndObj = app.GetType().InvokeMember(
                "Hwnd",
                System.Reflection.BindingFlags.GetProperty,
                null,
                app,
                null);
            return hwndObj != null ? Convert.ToInt64(hwndObj) : 0;
        }

        public override string GetCustomUI(string RibbonID)
        {
            return @"
            <customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' loadImage='LoadImage'>
              <ribbon>
                <tabs>
                  <tab idMso='TabHome'>
                    <group id='KdbcGroup' label=' '>
                      <button id='OpenKdbcBtn'
                              label='KDBC PivotGen'
                              size='large'
                              image='KdbcLogo'
                              onAction='OnOpenKdbcClick' />
                    </group>
                  </tab>
                </tabs>
              </ribbon>
            </customUI>";
        }

        public override object? LoadImage(string imageId)
        {
            try
            {
                if (imageId == "KdbcLogo" && File.Exists(LogoPath))
                {
                    using var original = new Bitmap(LogoPath);
                    return new Bitmap(original, new Size(32, 32));
                }
            }
            catch { }
            return null;
        }

        public void OnOpenKdbcClick(IRibbonControl control)
        {
            try
            {
                long hwnd = GetActiveExcelHwnd();

                if (_taskPanes.TryGetValue(hwnd, out var pane))
                {
                    try
                    {
                        bool isVisible = pane.Visible;
                        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                        pane.Visible = !isVisible;
                        return;
                    }
                    catch
                    {
                        _taskPanes.Remove(hwnd);
                    }
                }

                var newPane = CustomTaskPaneFactory.CreateCustomTaskPane(new KdbcTaskPane(), "KDBC PivotGen");
                newPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                newPane.Width = 370;
                newPane.Visible = true;
                _taskPanes[hwnd] = newPane;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "KDBC PivotGen Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}