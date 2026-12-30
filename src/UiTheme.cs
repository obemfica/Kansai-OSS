using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace Kansai
{
    public static class UiTheme
    {
        public static readonly Color NavyDeep = Color.FromArgb(16, 36, 74);
        public static readonly Color NavyMid = Color.FromArgb(24, 54, 108);
        public static readonly Color AccentBlue = Color.FromArgb(37, 99, 235);
        public static readonly Color AccentCyan = Color.FromArgb(56, 189, 248);
        public static readonly Color SuccessGreen = Color.FromArgb(22, 138, 76);
        public static readonly Color WarningAmber = Color.FromArgb(202, 108, 12);
        public static readonly Color DangerRed = Color.FromArgb(196, 43, 43);
        public static readonly Color BgCanvas = Color.FromArgb(241, 245, 250);
        public static readonly Color CardBg = Color.White;
        public static readonly Color CardBorder = Color.FromArgb(214, 224, 236);
        public static readonly Color TextPrimary = Color.FromArgb(24, 34, 52);
        public static readonly Color TextMuted = Color.FromArgb(92, 106, 128);
        public static readonly Color SoftBlueBg = Color.FromArgb(234, 242, 254);

        // Fontes e icones cacheados estaticamente para evitar vazamento de handles GDI (HFONT / HICON / HBITMAP)
        public static readonly Font FontGridIndiceBold = new Font("Segoe UI", 8.2f, FontStyle.Bold);
        public static readonly Font FontToggleBold10 = new Font("Segoe UI", 10f, FontStyle.Bold);
        public static readonly Font FontToggleReg10 = new Font("Segoe UI", 10f, FontStyle.Regular);
        public static readonly Font FontAlertaBold82 = new Font("Segoe UI", 8.2f, FontStyle.Bold);
        public static readonly Font FontAlertaBold80 = new Font("Segoe UI", 8f, FontStyle.Bold);
        public static readonly Font FontProgPct = new Font("Segoe UI", 9.5f, FontStyle.Bold);
        public static readonly Font FontProgSub = new Font("Segoe UI", 8.5f, FontStyle.Regular);

        private static readonly object _cacheLock = new object();
        private static Icon _iconeAppCache;
        private static Bitmap _iconePastaCache;
        private static Bitmap _iconeAtualizarCache;

        public static Icon ObterIconeApp()
        {
            if (_iconeAppCache != null) return _iconeAppCache;
            lock (_cacheLock)
            {
                if (_iconeAppCache != null) return _iconeAppCache;
                try
                {
                    _iconeAppCache = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                }
                catch { }
                return _iconeAppCache;
            }
        }

        public static Bitmap ObterIconePastaCache()
        {
            if (_iconePastaCache != null) return _iconePastaCache;
            lock (_cacheLock)
            {
                if (_iconePastaCache == null) _iconePastaCache = CriarIconePasta(15);
                return _iconePastaCache;
            }
        }

        public static Bitmap ObterIconeAtualizarCache()
        {
            if (_iconeAtualizarCache != null) return _iconeAtualizarCache;
            lock (_cacheLock)
            {
                if (_iconeAtualizarCache == null) _iconeAtualizarCache = CriarIconeAtualizar(16, NavyDeep);
                return _iconeAtualizarCache;
            }
        }

        public static void AplicarIcone(Form form)
        {
            try
            {
                Icon ic = ObterIconeApp();
                if (ic != null) form.Icon = ic;
            }
            catch { }
        }

        public static Panel CriarCard(int x, int y, int w, int h, string titulo)
        {
            Panel card = new Panel();
            card.BackColor = CardBg;
            card.SetBounds(x, y, w, h);
            card.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(CardBorder, 1f))
                {
                    e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1);
                }
            };

            if (!string.IsNullOrEmpty(titulo))
            {
                Label lbl = new Label();
                lbl.UseMnemonic = false;
                lbl.Text = titulo;
                lbl.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                lbl.ForeColor = NavyDeep;
                lbl.SetBounds(16, 10, w - 32, 20);
                card.Controls.Add(lbl);

                Panel line = new Panel();
                line.BackColor = Color.FromArgb(232, 238, 246);
                line.SetBounds(16, 33, w - 32, 1);
                card.Controls.Add(line);
            }

            return card;
        }

        public static void DesenharEmblemaK(Graphics g, Rectangle rect)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float r = rect.Width * 0.24f;
            float d = r * 2f;
            using (GraphicsPath path = new GraphicsPath())
            {
                path.AddArc(rect.X, rect.Y, d, d, 180, 90);
                path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
                path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
                path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
                path.CloseFigure();

                using (LinearGradientBrush bg = new LinearGradientBrush(rect, Color.FromArgb(24, 58, 122), Color.FromArgb(37, 99, 235), 45f))
                {
                    g.FillPath(bg, path);
                }
                using (Pen border = new Pen(Color.FromArgb(110, 165, 225, 255), 1f))
                {
                    g.DrawPath(border, path);
                }
            }

            float u = rect.Width / 100f;
            float ox = rect.X;
            float oy = rect.Y;
            using (SolidBrush white = new SolidBrush(Color.White))
            using (SolidBrush cyan = new SolidBrush(AccentCyan))
            {
                g.FillRectangle(white, ox + 25 * u, oy + 20 * u, 14 * u, 60 * u);
                g.FillPolygon(white, new PointF[]
                {
                    new PointF(ox + 39 * u, oy + 50 * u),
                    new PointF(ox + 63 * u, oy + 20 * u),
                    new PointF(ox + 79 * u, oy + 20 * u),
                    new PointF(ox + 52 * u, oy + 52 * u)
                });
                g.FillPolygon(cyan, new PointF[]
                {
                    new PointF(ox + 45 * u, oy + 47 * u),
                    new PointF(ox + 57 * u, oy + 47 * u),
                    new PointF(ox + 80 * u, oy + 80 * u),
                    new PointF(ox + 63 * u, oy + 80 * u)
                });
            }
        }

        public static Bitmap CriarIconePasta(int tamanho)
        {
            Bitmap bmp = new Bitmap(tamanho, tamanho);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                float u = tamanho / 16f;

                // Aba traseira da pasta (ambar escuro)
                using (GraphicsPath backPath = new GraphicsPath())
                {
                    backPath.AddPolygon(new PointF[]
                    {
                        new PointF(1.4f * u, 3.2f * u),
                        new PointF(6.2f * u, 3.2f * u),
                        new PointF(7.6f * u, 4.9f * u),
                        new PointF(14.6f * u, 4.9f * u),
                        new PointF(14.6f * u, 13.0f * u),
                        new PointF(1.4f * u, 13.0f * u)
                    });
                    using (SolidBrush brBack = new SolidBrush(Color.FromArgb(217, 119, 6)))
                        g.FillPath(brBack, backPath);
                }

                // Corpo frontal da pasta (dourado vibrante estilo Windows 11)
                RectangleF frontRect = new RectangleF(1.4f * u, 5.6f * u, 13.2f * u, 7.6f * u);
                using (LinearGradientBrush brFront = new LinearGradientBrush(
                    frontRect,
                    Color.FromArgb(251, 191, 36),
                    Color.FromArgb(245, 158, 11),
                    90f))
                {
                    g.FillRectangle(brFront, frontRect);
                }

                // Borda sutil para nitidez em fundo claro
                using (Pen penBorda = new Pen(Color.FromArgb(180, 146, 64, 14), 1.0f))
                {
                    g.DrawLine(penBorda, 1.4f * u, 5.6f * u, 14.6f * u, 5.6f * u);
                    g.DrawRectangle(penBorda, 1.4f * u, 5.6f * u, 13.2f * u, 7.5f * u);
                }
            }
            return bmp;
        }

        public static Bitmap CriarIconeAtualizar(int tamanho, Color cor)
        {
            Bitmap bmp = new Bitmap(tamanho, tamanho);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                float u = tamanho / 16f;
                RectangleF arcRect = new RectangleF(2.8f * u, 2.8f * u, 10.4f * u, 10.4f * u);

                using (Pen p = new Pen(cor, 1.85f * u))
                {
                    p.StartCap = LineCap.Round;
                    p.EndCap = LineCap.Flat;
                    // Arco classico de Refresh: comeca as 4h30 (45°) e percorre 275° horario ate 1h30 (320°)
                    g.DrawArc(p, arcRect, 45f, 275f);
                }

                // Ponta da seta perfeitamente encaixada no final do arco (topo-direito, apontando horario)
                PointF[] seta = new PointF[]
                {
                    new PointF(13.6f * u, 2.2f * u),
                    new PointF(13.8f * u, 6.7f * u),
                    new PointF(9.3f * u, 6.0f * u)
                };
                using (SolidBrush br = new SolidBrush(cor))
                {
                    g.FillPolygon(br, seta);
                }
            }
            return bmp;
        }
    }

    /// <summary>
    /// Barra de progresso customizada onde a propria palavra "Kyoto" preenche da esquerda (K = 0%)
    /// ate a direita (o = 100%), mudando suavemente de branco para azul luminoso.
    /// </summary>
    public class KyotoProgressControl : Control
    {
        private float _alvo = 0f;
        private float _exibido = 0f;
        private string _texto = "Kansai";
        private string _subtexto = "";
        private bool _mostrarPercentual = true;
        private bool _fundoEscuro = true;
        private System.Windows.Forms.Timer _animTimer;

        public string PalavraProgresso
        {
            get { return _texto; }
            set { _texto = string.IsNullOrEmpty(value) ? "Kansai" : value; Invalidate(); }
        }

        public string Subtexto
        {
            get { return _subtexto; }
            set { _subtexto = value ?? ""; Invalidate(); }
        }

        public bool MostrarPercentual
        {
            get { return _mostrarPercentual; }
            set { _mostrarPercentual = value; Invalidate(); }
        }

        public bool FundoEscuro
        {
            get { return _fundoEscuro; }
            set { _fundoEscuro = value; Invalidate(); }
        }

        public int Progresso
        {
            get { return (int)Math.Round(_alvo); }
            set
            {
                float clamped = Math.Max(0f, Math.Min(100f, (float)value));
                _alvo = clamped;
                if (!IsDisposed && _animTimer != null && !_animTimer.Enabled) _animTimer.Start();
                if (!IsDisposed) Invalidate();
            }
        }

        public void DefinirInstantaneo(int valor)
        {
            float clamped = Math.Max(0f, Math.Min(100f, (float)valor));
            _alvo = clamped;
            _exibido = clamped;
            Invalidate();
        }

        public KyotoProgressControl()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
            Font = new Font("Segoe UI", 22f, FontStyle.Bold);
            BackColor = UiTheme.NavyDeep;
            Size = new Size(260, 46);

            _animTimer = new System.Windows.Forms.Timer();
            _animTimer.Interval = 30;
            _animTimer.Tick += delegate(object s, EventArgs e)
            {
                float diff = _alvo - _exibido;
                if (Math.Abs(diff) < 0.4f)
                {
                    _exibido = _alvo;
                    _animTimer.Stop();
                }
                else
                {
                    _exibido += diff * 0.22f;
                }
                Invalidate();
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _animTimer != null)
            {
                try { _animTimer.Stop(); _animTimer.Dispose(); } catch { }
                _animTimer = null;
            }
            base.Dispose(disposing);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

            using (SolidBrush bg = new SolidBrush(BackColor))
            {
                g.FillRectangle(bg, ClientRectangle);
            }

            using (StringFormat sf = new StringFormat(StringFormat.GenericTypographic))
            {
                sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                SizeF szWord = g.MeasureString(_texto, Font, 1000, sf);

                float wordX = 4f;
                float wordY = Math.Max(0f, (Height - szWord.Height) / 2f - (_subtexto.Length > 0 ? 5f : 1f));

                // 1) Palavra base: branco (no fundo escuro) ou cinza bem claro (no fundo claro)
                Color corBase = _fundoEscuro ? Color.FromArgb(245, 255, 255, 255) : Color.FromArgb(255, 210, 218, 232);
                using (SolidBrush bBase = new SolidBrush(corBase))
                {
                    g.DrawString(_texto, Font, bBase, wordX, wordY, sf);
                }

                // 2) Preenchimento progressivo da esquerda (inicio do 'K' = 0%) ate a direita (fim do 'o' = 100%)
                float frac = Math.Max(0f, Math.Min(1f, _exibido / 100f));
                if (frac > 0.001f)
                {
                    float clipW = szWord.Width * frac;
                    GraphicsState st = g.Save();
                    try
                    {
                        g.SetClip(new RectangleF(wordX, 0f, clipW, Height));
                        RectangleF gradRect = new RectangleF(wordX, wordY, Math.Max(1f, szWord.Width), Math.Max(1f, szWord.Height));
                        Color cIni = _fundoEscuro ? Color.FromArgb(255, 56, 189, 248) : Color.FromArgb(255, 37, 99, 235);
                        Color cFim = _fundoEscuro ? Color.FromArgb(255, 59, 130, 246) : Color.FromArgb(255, 29, 78, 216);
                        using (LinearGradientBrush bFill = new LinearGradientBrush(gradRect, cIni, cFim, 0f))
                        {
                            g.DrawString(_texto, Font, bFill, wordX, wordY, sf);
                        }
                    }
                    finally
                    {
                        g.Restore(st);
                    }
                }

                // Trilha sutil de 2px logo abaixo da palavra "Kyoto" acompanhando exatamente K -> o
                float barY = wordY + szWord.Height + 1f;
                if (barY + 3f <= Height)
                {
                    Color trackCol = _fundoEscuro ? Color.FromArgb(55, 255, 255, 255) : Color.FromArgb(220, 228, 240);
                    using (SolidBrush bTr = new SolidBrush(trackCol))
                    {
                        g.FillRectangle(bTr, wordX, barY, szWord.Width, 2.5f);
                    }
                    if (frac > 0.001f)
                    {
                        using (SolidBrush bAct = new SolidBrush(UiTheme.AccentCyan))
                        {
                            g.FillRectangle(bAct, wordX, barY, szWord.Width * frac, 2.5f);
                        }
                    }
                }

                // Percentual + subtexto elegante a direita da palavra "Kansai" (usando Fontes cacheadas sem churn GDI!)
                float rightX = wordX + szWord.Width + 12f;
                if (_mostrarPercentual && rightX + 36f < Width)
                {
                    string pct = string.Format("{0}%", (int)Math.Round(_exibido));
                    using (SolidBrush bPct = new SolidBrush(_fundoEscuro ? UiTheme.AccentCyan : UiTheme.AccentBlue))
                    {
                        g.DrawString(pct, UiTheme.FontProgPct, bPct, rightX, wordY + (szWord.Height - 18f) / 2f);
                    }
                    rightX += 42f;
                }

                if (!string.IsNullOrEmpty(_subtexto) && rightX + 30f < Width)
                {
                    using (SolidBrush bSub = new SolidBrush(_fundoEscuro ? Color.FromArgb(210, 224, 246) : UiTheme.TextMuted))
                    {
                        RectangleF subRect = new RectangleF(rightX, wordY + (szWord.Height - 16f) / 2f, Width - rightX - 4f, 18f);
                        using (StringFormat sfSub = new StringFormat())
                        {
                            sfSub.Trimming = StringTrimming.EllipsisCharacter;
                            sfSub.FormatFlags = StringFormatFlags.NoWrap;
                            g.DrawString(_subtexto, UiTheme.FontProgSub, bSub, subRect, sfSub);
                        }
                    }
                }
            }
        }
    }

    public enum KansaiDialogTipo
    {
        Info,
        Sucesso,
        Aviso,
        Erro,
        Confirmacao
    }

    /// <summary>
    /// Dialogo modal nativo do Kansai (estilo Opcao B Clean com faixa de status no topo e botoes em portugues).
    /// Substitui MessageBox.Show em todo o aplicativo.
    /// </summary>
    public class KansaiDialog : Form
    {
        private readonly Color _corFaixa;
        private readonly Color _corCirculo;
        private readonly string _simbolo;

        private KansaiDialog(
            string titulo,
            string mensagem,
            KansaiDialogTipo tipo,
            string btnPrimarioTexto,
            DialogResult btnPrimarioRes,
            Color btnPrimarioCor,
            string btnSecundarioTexto,
            DialogResult btnSecundarioRes,
            bool secundarioPerigoso,
            string btnTerciarioTexto,
            DialogResult btnTerciarioRes)
        {
            Text = string.IsNullOrWhiteSpace(titulo) ? "Kansai" : titulo;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.2f);
            UiTheme.AplicarIcone(this);

            switch (tipo)
            {
                case KansaiDialogTipo.Sucesso:
                    _corFaixa = UiTheme.SuccessGreen;
                    _corCirculo = Color.FromArgb(220, 252, 231);
                    _simbolo = "✓";
                    break;
                case KansaiDialogTipo.Aviso:
                    _corFaixa = UiTheme.WarningAmber;
                    _corCirculo = Color.FromArgb(254, 243, 199);
                    _simbolo = "!";
                    break;
                case KansaiDialogTipo.Erro:
                    _corFaixa = UiTheme.DangerRed;
                    _corCirculo = Color.FromArgb(254, 226, 226);
                    _simbolo = "✕";
                    break;
                case KansaiDialogTipo.Confirmacao:
                    _corFaixa = UiTheme.AccentBlue;
                    _corCirculo = UiTheme.SoftBlueBg;
                    _simbolo = "?";
                    break;
                default:
                    _corFaixa = UiTheme.AccentBlue;
                    _corCirculo = UiTheme.SoftBlueBg;
                    _simbolo = "i";
                    break;
            }

            int larguraForm = 458;
            int larguraTexto = larguraForm - 108;

            string tituloCorpo = (titulo ?? "Kansai").Replace("Kansai — ", "").Trim();
            if (string.IsNullOrEmpty(tituloCorpo) || string.Equals(tituloCorpo, "Kansai", StringComparison.OrdinalIgnoreCase))
            {
                switch (tipo)
                {
                    case KansaiDialogTipo.Sucesso: tituloCorpo = "Concluído"; break;
                    case KansaiDialogTipo.Aviso: tituloCorpo = "Atenção"; break;
                    case KansaiDialogTipo.Erro: tituloCorpo = "Erro"; break;
                    case KansaiDialogTipo.Confirmacao: tituloCorpo = "Confirmar ação"; break;
                    default: tituloCorpo = "Kansai"; break;
                }
            }

            string msgSegura = mensagem ?? "";
            Size szMsg;
            using (Font fMsg = new Font("Segoe UI", 9.2f))
            {
                szMsg = TextRenderer.MeasureText(
                    msgSegura,
                    fMsg,
                    new Size(larguraTexto, 0),
                    TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl);
            }
            int alturaMsg = Math.Max(34, Math.Min(300, szMsg.Height + 10));
            int alturaCorpo = Math.Max(104, 52 + alturaMsg + 18);
            int alturaRodape = 58;
            ClientSize = new Size(larguraForm, 6 + alturaCorpo + alturaRodape);

            // Faixa colorida superior (6px)
            Panel faixaTopo = new Panel();
            faixaTopo.Dock = DockStyle.Top;
            faixaTopo.Height = 6;
            faixaTopo.BackColor = _corFaixa;

            // Rodape com botoes alinhados a direita
            Panel rodape = new Panel();
            rodape.Dock = DockStyle.Bottom;
            rodape.Height = alturaRodape;
            rodape.BackColor = Color.FromArgb(248, 250, 252);
            rodape.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(UiTheme.CardBorder, 1f))
                    pe.Graphics.DrawLine(p, 0, 0, rodape.Width, 0);
            };

            // Area central (icone circular + titulo + mensagem)
            Panel corpo = new Panel();
            corpo.Dock = DockStyle.Fill;
            corpo.BackColor = Color.White;
            corpo.Paint += delegate(object s, PaintEventArgs pe)
            {
                pe.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                pe.Graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                Rectangle rc = new Rectangle(22, 22, 46, 46);
                using (SolidBrush br = new SolidBrush(_corCirculo))
                    pe.Graphics.FillEllipse(br, rc);
                using (Font fSimb = new Font("Segoe UI", 17f, FontStyle.Bold))
                using (SolidBrush brTxt = new SolidBrush(_corFaixa))
                using (StringFormat sf = new StringFormat())
                {
                    sf.Alignment = StringAlignment.Center;
                    sf.LineAlignment = StringAlignment.Center;
                    pe.Graphics.DrawString(_simbolo, fSimb, brTxt, rc, sf);
                }
            };

            Label lblTitulo = new Label();
            lblTitulo.UseMnemonic = false;
            lblTitulo.Text = tituloCorpo;
            lblTitulo.Font = new Font("Segoe UI", 11.2f, FontStyle.Bold);
            lblTitulo.ForeColor = UiTheme.TextPrimary;
            lblTitulo.SetBounds(82, 20, larguraTexto, 24);
            corpo.Controls.Add(lblTitulo);

            if (szMsg.Height > 300)
            {
                TextBox txtMsg = new TextBox();
                txtMsg.Multiline = true;
                txtMsg.ReadOnly = true;
                txtMsg.BorderStyle = BorderStyle.None;
                txtMsg.BackColor = Color.White;
                txtMsg.ForeColor = Color.FromArgb(62, 76, 98);
                txtMsg.Font = new Font("Segoe UI", 9.2f);
                txtMsg.ScrollBars = ScrollBars.Vertical;
                txtMsg.TabStop = false;
                txtMsg.Text = msgSegura;
                txtMsg.SetBounds(82, 48, larguraTexto, alturaMsg);
                corpo.Controls.Add(txtMsg);
            }
            else
            {
                Label lblMsg = new Label();
                lblMsg.UseMnemonic = false;
                lblMsg.Text = msgSegura;
                lblMsg.Font = new Font("Segoe UI", 9.2f);
                lblMsg.ForeColor = Color.FromArgb(62, 76, 98);
                lblMsg.SetBounds(82, 48, larguraTexto, alturaMsg);
                corpo.Controls.Add(lblMsg);
            }

            // Monta botoes no rodape da direita para a esquerda
            int rightX = larguraForm - 18;
            int btnY = 12;
            int btnH = 34;

            if (!string.IsNullOrEmpty(btnTerciarioTexto))
            {
                int w3 = CalcularLarguraBotao(btnTerciarioTexto, 96);
                rightX -= w3;
                Button b3 = CriarBotaoDialogo(btnTerciarioTexto, Color.White, UiTheme.TextPrimary, UiTheme.CardBorder, false, btnTerciarioRes);
                b3.SetBounds(rightX, btnY, w3, btnH);
                rodape.Controls.Add(b3);
                CancelButton = b3;
                rightX -= 10;
            }

            if (!string.IsNullOrEmpty(btnSecundarioTexto))
            {
                int w2 = CalcularLarguraBotao(btnSecundarioTexto, 100);
                rightX -= w2;
                Color bg2 = secundarioPerigoso ? Color.FromArgb(254, 242, 242) : Color.White;
                Color fg2 = secundarioPerigoso ? UiTheme.DangerRed : UiTheme.TextPrimary;
                Color bd2 = secundarioPerigoso ? Color.FromArgb(245, 190, 190) : UiTheme.CardBorder;
                Button b2 = CriarBotaoDialogo(btnSecundarioTexto, bg2, fg2, bd2, secundarioPerigoso, btnSecundarioRes);
                b2.SetBounds(rightX, btnY, w2, btnH);
                rodape.Controls.Add(b2);
                if (CancelButton == null) CancelButton = b2;
                rightX -= 10;
            }

            int w1 = CalcularLarguraBotao(btnPrimarioTexto, 108);
            rightX -= w1;
            Button b1 = CriarBotaoDialogo(btnPrimarioTexto, btnPrimarioCor, Color.White, btnPrimarioCor, true, btnPrimarioRes);
            b1.SetBounds(rightX, btnY, w1, btnH);
            rodape.Controls.Add(b1);
            AcceptButton = b1;
            if (CancelButton == null) CancelButton = b1;

            Controls.Add(corpo);
            Controls.Add(rodape);
            Controls.Add(faixaTopo);
        }

        private static int CalcularLarguraBotao(string texto, int minimo)
        {
            using (Font f = new Font("Segoe UI", 9f, FontStyle.Bold))
            {
                Size sz = TextRenderer.MeasureText(texto ?? "", f);
                return Math.Max(minimo, sz.Width + 32);
            }
        }

        private Button CriarBotaoDialogo(string texto, Color bg, Color fg, Color border, bool bold, DialogResult dr)
        {
            Button b = new Button();
            b.Text = texto;
            b.Font = new Font("Segoe UI", 9f, bold ? FontStyle.Bold : FontStyle.Regular);
            b.BackColor = bg;
            b.ForeColor = fg;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = (bg == border) ? 0 : 1;
            b.FlatAppearance.BorderColor = border;
            b.Cursor = Cursors.Hand;
            b.DialogResult = dr;
            return b;
        }

        private static DialogResult ExibirInterno(IWin32Window owner, KansaiDialog dlg)
        {
            using (dlg)
            {
                if (owner != null)
                {
                    dlg.StartPosition = FormStartPosition.CenterParent;
                    return dlg.ShowDialog(owner);
                }
                dlg.StartPosition = FormStartPosition.CenterScreen;
                return dlg.ShowDialog();
            }
        }

        public static void Sucesso(IWin32Window owner, string titulo, string mensagem)
        {
            ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, KansaiDialogTipo.Sucesso,
                "OK", DialogResult.OK, UiTheme.SuccessGreen,
                null, DialogResult.None, false,
                null, DialogResult.None));
        }

        public static void Info(IWin32Window owner, string titulo, string mensagem)
        {
            ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, KansaiDialogTipo.Info,
                "OK", DialogResult.OK, UiTheme.AccentBlue,
                null, DialogResult.None, false,
                null, DialogResult.None));
        }

        public static void Aviso(IWin32Window owner, string titulo, string mensagem)
        {
            ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, KansaiDialogTipo.Aviso,
                "Entendi", DialogResult.OK, UiTheme.WarningAmber,
                null, DialogResult.None, false,
                null, DialogResult.None));
        }

        public static void Erro(IWin32Window owner, string titulo, string mensagem)
        {
            ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, KansaiDialogTipo.Erro,
                "Fechar", DialogResult.OK, UiTheme.DangerRed,
                null, DialogResult.None, false,
                null, DialogResult.None));
        }

        public static bool Confirmar(
            IWin32Window owner,
            string titulo,
            string mensagem,
            string textoSim,
            string textoNao,
            bool perigoso)
        {
            Color corPrim = perigoso ? UiTheme.DangerRed : UiTheme.SuccessGreen;
            KansaiDialogTipo tipo = perigoso ? KansaiDialogTipo.Aviso : KansaiDialogTipo.Confirmacao;
            DialogResult dr = ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, tipo,
                string.IsNullOrEmpty(textoSim) ? "Sim" : textoSim, DialogResult.Yes, corPrim,
                string.IsNullOrEmpty(textoNao) ? "Não" : textoNao, DialogResult.No, false,
                null, DialogResult.None));
            return dr == DialogResult.Yes;
        }

        public static DialogResult ConfirmarAlteracoesNaoSalvas(IWin32Window owner, string titulo, string mensagem)
        {
            return ExibirInterno(owner, new KansaiDialog(
                titulo, mensagem, KansaiDialogTipo.Aviso,
                "Salvar e Continuar", DialogResult.Yes, UiTheme.SuccessGreen,
                "Descartar", DialogResult.No, true,
                "Cancelar", DialogResult.Cancel));
        }
    }
}
