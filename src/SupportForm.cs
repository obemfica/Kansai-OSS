using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace Kansai
{
    public class SupportForm : Form
    {
        public static readonly string UrlPixNubank = "https://nubank.com.br/cobrar/ao7f0k/6b23d212-8c9e-43cf-a2c1-ca16ca1f7a30";
        public static readonly string UrlGithubSponsors = "https://github.com/sponsors/obemfica";
        public static readonly string ResourceQrPix = "Kansai.pix_qr.png";

        private Image _qrImage;
        private Label _lblPixStatus;

        public SupportForm()
        {
            InicializarLayout();
        }

        private void InicializarLayout()
        {
            Text = "Kansai — Apoie este projeto";
            Size = new Size(492, 492);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = UiTheme.BgCanvas;
            Font = new Font("Segoe UI", 9f);
            UiTheme.AplicarIcone(this);

            // Cabecalho elegante
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 68;
            header.BackColor = UiTheme.NavyDeep;
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(16, 13, 40, 40));
            };

            Label lblTitle = new Label();
            lblTitle.UseMnemonic = false;
            lblTitle.Text = "Apoie o Kansai";
            lblTitle.ForeColor = Color.White;
            lblTitle.Font = new Font("Segoe UI", 14.5f, FontStyle.Bold);
            lblTitle.SetBounds(68, 10, 380, 26);
            header.Controls.Add(lblTitle);

            Label lblSub = new Label();
            lblSub.UseMnemonic = false;
            lblSub.Text = "Projeto independente de suporte técnico em campo";
            lblSub.ForeColor = Color.FromArgb(196, 214, 240);
            lblSub.Font = new Font("Segoe UI", 8.8f);
            lblSub.SetBounds(69, 39, 380, 18);
            header.Controls.Add(lblSub);
            Controls.Add(header);

            // Mensagem introdutoria limpa e profissional
            Label lblIntro = new Label();
            lblIntro.UseMnemonic = false;
            lblIntro.Text = "O Kansai é mantido de forma independente para agilizar o dia a dia em campo. Se a ferramenta te ajuda, qualquer contribuição ajuda a manter o projeto ativo e evoluindo.";
            lblIntro.ForeColor = UiTheme.TextPrimary;
            lblIntro.Font = new Font("Segoe UI", 8.6f);
            lblIntro.SetBounds(16, 76, 444, 42);
            Controls.Add(lblIntro);

            // Card 1: Pix + QR Code embutido (100% offline)
            Panel cardPix = UiTheme.CriarCard(16, 124, 444, 190, "Doação via Pix (QR Code ou Link)");

            Panel frameQr = new Panel();
            frameQr.BackColor = Color.White;
            frameQr.BorderStyle = BorderStyle.FixedSingle;
            frameQr.SetBounds(16, 38, 138, 138);

            PictureBox picQr = new PictureBox();
            picQr.Dock = DockStyle.Fill;
            picQr.BackColor = Color.White;
            picQr.SizeMode = PictureBoxSizeMode.Zoom;
            _qrImage = CarregarQrCodeEmbutido();
            if (_qrImage != null)
            {
                picQr.Image = _qrImage;
            }
            frameQr.Controls.Add(picQr);
            cardPix.Controls.Add(frameQr);

            Label lblPixDesc = new Label();
            lblPixDesc.UseMnemonic = false;
            lblPixDesc.Text = "Aponte a câmera do app do seu banco para o QR Code e informe o valor que desejar.";
            lblPixDesc.ForeColor = UiTheme.TextPrimary;
            lblPixDesc.Font = new Font("Segoe UI", 8.5f);
            lblPixDesc.SetBounds(168, 38, 260, 40);
            cardPix.Controls.Add(lblPixDesc);

            Button btnAbrirPix = new Button();
            btnAbrirPix.Text = "Abrir link Pix (Nubank)";
            btnAbrirPix.Font = new Font("Segoe UI", 8.8f, FontStyle.Bold);
            btnAbrirPix.BackColor = UiTheme.AccentBlue;
            btnAbrirPix.ForeColor = Color.White;
            btnAbrirPix.FlatStyle = FlatStyle.Flat;
            btnAbrirPix.FlatAppearance.BorderSize = 0;
            btnAbrirPix.Cursor = Cursors.Hand;
            btnAbrirPix.SetBounds(168, 84, 260, 30);
            btnAbrirPix.Click += delegate(object s, EventArgs e)
            {
                AbrirUrlExterna(UrlPixNubank);
            };
            cardPix.Controls.Add(btnAbrirPix);

            Button btnCopiarPix = new Button();
            btnCopiarPix.Text = "Copiar link Pix";
            btnCopiarPix.Font = new Font("Segoe UI", 8.6f, FontStyle.Bold);
            btnCopiarPix.BackColor = UiTheme.SoftBlueBg;
            btnCopiarPix.ForeColor = UiTheme.NavyDeep;
            btnCopiarPix.FlatStyle = FlatStyle.Flat;
            btnCopiarPix.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnCopiarPix.Cursor = Cursors.Hand;
            btnCopiarPix.SetBounds(168, 120, 260, 28);
            btnCopiarPix.Click += delegate(object s, EventArgs e)
            {
                if (FloatingBarForm.DefinirClipboardSeguro(UrlPixNubank))
                {
                    _lblPixStatus.Text = "Link Pix copiado para a área de transferência!";
                    _lblPixStatus.ForeColor = UiTheme.SuccessGreen;
                }
            };
            cardPix.Controls.Add(btnCopiarPix);

            _lblPixStatus = new Label();
            _lblPixStatus.UseMnemonic = false;
            _lblPixStatus.Text = "QR Code embutido (funciona mesmo sem internet).";
            _lblPixStatus.ForeColor = UiTheme.TextMuted;
            _lblPixStatus.Font = new Font("Segoe UI", 8f);
            _lblPixStatus.SetBounds(168, 155, 260, 20);
            cardPix.Controls.Add(_lblPixStatus);

            Controls.Add(cardPix);

            // Card 2: GitHub Sponsors
            Panel cardGh = UiTheme.CriarCard(16, 324, 444, 78, "GitHub Sponsors");

            Label lblGhDesc = new Label();
            lblGhDesc.UseMnemonic = false;
            lblGhDesc.Text = "Apoie também pelo GitHub com contribuição avulsa ou mensal.";
            lblGhDesc.ForeColor = UiTheme.TextMuted;
            lblGhDesc.Font = new Font("Segoe UI", 8.4f);
            lblGhDesc.SetBounds(16, 37, 232, 32);
            cardGh.Controls.Add(lblGhDesc);

            Button btnGh = new Button();
            btnGh.Text = "♥  GitHub Sponsors";
            btnGh.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            btnGh.BackColor = Color.FromArgb(36, 41, 47);
            btnGh.ForeColor = Color.White;
            btnGh.FlatStyle = FlatStyle.Flat;
            btnGh.FlatAppearance.BorderSize = 0;
            btnGh.Cursor = Cursors.Hand;
            btnGh.SetBounds(258, 36, 170, 32);
            btnGh.Click += delegate(object s, EventArgs e)
            {
                AbrirUrlExterna(UrlGithubSponsors);
            };
            cardGh.Controls.Add(btnGh);

            Controls.Add(cardGh);

            // Rodape do modal
            Label lblObrigado = new Label();
            lblObrigado.UseMnemonic = false;
            lblObrigado.Text = "Obrigado por utilizar o Kansai!";
            lblObrigado.ForeColor = UiTheme.TextMuted;
            lblObrigado.Font = new Font("Segoe UI", 8.5f, FontStyle.Italic);
            lblObrigado.SetBounds(16, 417, 260, 20);
            Controls.Add(lblObrigado);

            Button btnFechar = new Button();
            btnFechar.Text = "Fechar";
            btnFechar.BackColor = Color.White;
            btnFechar.ForeColor = UiTheme.TextPrimary;
            btnFechar.FlatStyle = FlatStyle.Flat;
            btnFechar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnFechar.Font = new Font("Segoe UI", 9f);
            btnFechar.SetBounds(356, 411, 104, 30);
            btnFechar.Click += delegate(object s, EventArgs e) { Close(); };
            Controls.Add(btnFechar);

            CancelButton = btnFechar;
        }

        public static Image CarregarQrCodeEmbutido()
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream st = asm.GetManifestResourceStream(ResourceQrPix))
                {
                    if (st == null) return null;
                    using (Image raw = Image.FromStream(st))
                    {
                        return new Bitmap(raw);
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        public static Panel CriarRodapeApoio(Form owner, string textoEsquerda)
        {
            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 30;
            footer.BackColor = Color.FromArgb(248, 250, 253);
            footer.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(UiTheme.CardBorder, 1f))
                {
                    pe.Graphics.DrawLine(p, 0, 0, footer.Width, 0);
                }
            };

            Label lblEsq = new Label();
            lblEsq.UseMnemonic = false;
            lblEsq.Text = textoEsquerda ?? "";
            lblEsq.ForeColor = UiTheme.TextMuted;
            lblEsq.Font = new Font("Segoe UI", 8f);
            lblEsq.AutoSize = true;
            lblEsq.Location = new Point(16, 8);
            footer.Controls.Add(lblEsq);

            LinkLabel lnkApoie = new LinkLabel();
            lnkApoie.UseMnemonic = false;
            lnkApoie.Text = "♥ Apoie este projeto";
            lnkApoie.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            lnkApoie.LinkColor = Color.FromArgb(190, 24, 93);
            lnkApoie.ActiveLinkColor = UiTheme.AccentBlue;
            lnkApoie.VisitedLinkColor = Color.FromArgb(190, 24, 93);
            lnkApoie.LinkBehavior = LinkBehavior.HoverUnderline;
            lnkApoie.AutoSize = true;
            lnkApoie.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            lnkApoie.Cursor = Cursors.Hand;
            lnkApoie.LinkClicked += delegate(object s, LinkLabelLinkClickedEventArgs e)
            {
                using (SupportForm sf = new SupportForm())
                {
                    if (owner != null && owner.TopMost) sf.TopMost = true;
                    sf.ShowDialog(owner);
                }
            };
            footer.Controls.Add(lnkApoie);

            EventHandler reposicionar = delegate(object s, EventArgs e)
            {
                lnkApoie.Location = new Point(Math.Max(180, footer.ClientSize.Width - lnkApoie.Width - 16), 7);
            };
            footer.Resize += reposicionar;
            reposicionar(footer, EventArgs.Empty);

            return footer;
        }

        private static void AbrirUrlExterna(string url)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(url);
                psi.UseShellExecute = true;
                using (Process p = Process.Start(psi)) { }
            }
            catch { }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _qrImage != null)
            {
                _qrImage.Dispose();
                _qrImage = null;
            }
            base.Dispose(disposing);
        }
    }
}
