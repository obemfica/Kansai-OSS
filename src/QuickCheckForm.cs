using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public enum AcaoPopupRapido
    {
        Cancelar = 0,
        Confirmado = 1,
        AbrirConfiguracoes = 2,
        AbrirRelatoriosBusca = 3
    }

    public class QuickCheckForm : Form
    {
        private readonly string _pastaBase;
        private readonly string _pastaRelatorios;
        private readonly AppConfig _config;
        private readonly bool _modoApenasCsvPontual;
        private EscolaConfig _escola;
        private readonly ManualResetEvent _coletaPronta = new ManualResetEvent(false);
        private EquipamentoInfo _equipInfo;
        private ToolTip _ttQuick;

        private ComboBox _cboEscolaRapida;
        private bool _carregandoEscolaRapida;
        private Label _lblHost;
        private Label _lblModelo;
        private Label _lblArm;
        private Label _lblEspaco;
        private Label _lblModo;
        private Label _lblTempo;
        private Label _lblContadorDia;
        private Label _lblPlanilhaOficial;
        private bool _instaladorDisponivel;
        private Label _lblVerHeader;
        private Action<string> _handlerUpdatePronto;
        private CheckBox _chkMultiplo;
        private Label _lblMultiploInfo;

        private Button _btnOk;
        private Button _btnF;
        private Button _btnT;
        private Button _btnW;
        private Button _btnD;
        private Button _btnI;
        private Button _btnX;
        private Panel _pnlObsLivre;
        private TextBox _txtObsLivre;
        private Button _btnTagUltima;

        private bool _selF;
        private bool _selT;
        private bool _selW;
        private bool _selD;
        private bool _selI;
        private bool _obsLivreAtiva;
        private static string _ultimaObsLivre = "";
        private readonly object _coletaLock = new object();
        private bool _coletaConcluida;
        private bool _disposedFlag;
        private bool _aguardandoFinalizacao;
        private string _estadoPendenteFinalizacao;
        private System.Windows.Forms.Timer _timerFallbackColeta;

        public AcaoPopupRapido AcaoEscolhida { get; private set; }
        public string EstadoFisicoSelecionado { get; private set; }
        public EquipamentoInfo EquipamentoColetado { get { return _equipInfo; } }
        public EscolaConfig EscolaSelecionada { get { return _escola; } }

        public QuickCheckForm(string pastaBase, AppConfig config, EscolaConfig escola, EquipamentoInfo infoPrevia)
            : this(pastaBase, config, escola, infoPrevia, false)
        {
        }

        public QuickCheckForm(string pastaBase, AppConfig config, EscolaConfig escola, EquipamentoInfo infoPrevia, bool modoApenasCsvPontual)
        {
            _pastaBase = pastaBase;
            _pastaRelatorios = System.IO.Path.Combine(Program.NormalizarPastaBase(pastaBase), "relatorios");
            _config = config;
            _modoApenasCsvPontual = modoApenasCsvPontual;
            _escola = escola;
            _instaladorDisponivel = InstallerResolver.Resolver(_pastaBase, _config).Encontrado;
            AcaoEscolhida = AcaoPopupRapido.Cancelar;
            EstadoFisicoSelecionado = "";

            if (infoPrevia != null)
            {
                _equipInfo = infoPrevia;
                _coletaConcluida = true;
                _coletaPronta.Set();
            }
            else
            {
                _equipInfo = new EquipamentoInfo();
                _equipInfo.EspacoLivreMb = HardwareService.ObterEspacoLivreMb(_equipInfo.UnidadeSistema);
                _equipInfo.UnidadePendrive = HardwareService.ObterUnidadePendrive(_pastaBase);
            }

            InicializarLayout();

            if (infoPrevia != null)
            {
                AtualizarDadosEquipamento();
            }
            else
            {
                Shown += delegate(object s, EventArgs e) { IniciarColetaAsync(); };
            }
        }

        private bool EhSomenteInventario
        {
            get { return _modoApenasCsvPontual || (_config != null && _config.ModoSomenteInventario); }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { UpdateService.AtualizacaoProntaNoDisco -= _handlerUpdatePronto; } catch { }
                if (_ttQuick != null)
                {
                    try { _ttQuick.Dispose(); } catch { }
                    _ttQuick = null;
                }
                if (_timerFallbackColeta != null)
                {
                    try { _timerFallbackColeta.Stop(); _timerFallbackColeta.Dispose(); } catch { }
                    _timerFallbackColeta = null;
                }
                lock (_coletaLock)
                {
                    _disposedFlag = true;
                    if (_coletaConcluida && _coletaPronta != null)
                    {
                        try { _coletaPronta.Close(); } catch { }
                    }
                }
            }
            base.Dispose(disposing);
        }

        private void InicializarLayout()
        {
            Text = EhSomenteInventario
                ? "Kansai — Apenas Inventário (CSV + .xlsx)"
                : "Kansai — Verificação do Equipamento";
            ClientSize = new Size(576, 622);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            Font = new Font("Segoe UI", 9.5f);
            BackColor = UiTheme.BgCanvas;
            KeyPreview = true;
            KeyDown += QuickCheckForm_KeyDown;
            UiTheme.AplicarIcone(this);
            _ttQuick = new ToolTip { AutoPopDelay = 12000, InitialDelay = 400, ReshowDelay = 150, ShowAlways = true };

            // Cabecalho elegante limpo com emblema K e seletor rapido de escola
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 72;
            header.BackColor = UiTheme.NavyDeep;
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(16, 15, 40, 40));
            };

            Label lblBrand = new Label();
            lblBrand.UseMnemonic = false;
            lblBrand.Text = EhSomenteInventario ? "Kansai — Apenas Inventário" : "Kansai — Verificação";
            lblBrand.ForeColor = Color.White;
            lblBrand.Font = new Font("Segoe UI", 12.6f, FontStyle.Bold);
            lblBrand.SetBounds(66, 10, 260, 24);
            header.Controls.Add(lblBrand);

            _lblVerHeader = new Label();
            _lblVerHeader.UseMnemonic = false;
            _lblVerHeader.TextAlign = ContentAlignment.MiddleRight;
            _lblVerHeader.Text = FormatarTextoVersaoHeader(UpdateService.VersaoPendenteDetectada);
            _lblVerHeader.ForeColor = string.IsNullOrEmpty(UpdateService.VersaoPendenteDetectada)
                ? UiTheme.AccentCyan
                : Color.FromArgb(110, 231, 183);
            _lblVerHeader.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _lblVerHeader.SetBounds(328, 14, 232, 18);
            header.Controls.Add(_lblVerHeader);

            _handlerUpdatePronto = delegate(string novaVer)
            {
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            _lblVerHeader.Text = FormatarTextoVersaoHeader(novaVer);
                            _lblVerHeader.ForeColor = Color.FromArgb(110, 231, 183);
                        });
                    }
                }
                catch { }
            };
            UpdateService.AtualizacaoProntaNoDisco += _handlerUpdatePronto;
            FormClosed += delegate(object s, FormClosedEventArgs e)
            {
                UpdateService.AtualizacaoProntaNoDisco -= _handlerUpdatePronto;
            };

            Label lblEscSub = new Label();
            lblEscSub.UseMnemonic = false;
            lblEscSub.Text = "Escola:";
            lblEscSub.ForeColor = UiTheme.AccentCyan;
            lblEscSub.Font = new Font("Segoe UI", 8.8f, FontStyle.Bold);
            lblEscSub.SetBounds(68, 42, 50, 20);
            header.Controls.Add(lblEscSub);

            _cboEscolaRapida = new ComboBox();
            _cboEscolaRapida.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboEscolaRapida.Font = new Font("Segoe UI", 8.8f, FontStyle.Bold);
            _cboEscolaRapida.BackColor = Color.White;
            _cboEscolaRapida.ForeColor = UiTheme.NavyDeep;
            _cboEscolaRapida.SetBounds(118, 39, 442, 24);
            _carregandoEscolaRapida = true;
            try
            {
                if (_config != null && _config.Escolas != null)
                {
                    int idxSel = 0;
                    for (int i = 0; i < _config.Escolas.Count; i++)
                    {
                        EscolaConfig ec = _config.Escolas[i];
                        if (ec == null) continue;
                        _cboEscolaRapida.Items.Add(ec);
                        if (_escola != null && string.Equals(ec.Chave, _escola.Chave, StringComparison.OrdinalIgnoreCase))
                            idxSel = _cboEscolaRapida.Items.Count - 1;
                    }
                    if (_cboEscolaRapida.Items.Count > 0)
                        _cboEscolaRapida.SelectedIndex = idxSel;
                }
            }
            finally { _carregandoEscolaRapida = false; }
            _cboEscolaRapida.SelectedIndexChanged += delegate(object s, EventArgs e)
            {
                if (_carregandoEscolaRapida) return;
                EscolaConfig nova = _cboEscolaRapida.SelectedItem as EscolaConfig;
                if (nova == null) return;
                _escola = nova;
                if (_config != null)
                {
                    _config.EscolaAtiva = nova.Chave;
                    if (!ConfigStore.UltimaLeituraFalhouPorCriptografia)
                    {
                        try { ConfigStore.Salvar(_pastaBase, _config); } catch { }
                    }
                }
                AtualizarStatusConferenciaECounter();
                if (_btnOk != null) _btnOk.Focus();
            };
            _ttQuick.SetToolTip(_cboEscolaRapida, "Troque rapidamente a escola ativa deste equipamento antes de confirmar.");
            header.Controls.Add(_cboEscolaRapida);

            Controls.Add(header);

            // Cartao branco de resumo rapido + modelo + tempo estimado + contador diario + planilha oficial .xlsx
            Panel cardInfo = UiTheme.CriarCard(16, 80, 544, 134, "");

            _lblHost = new Label();
            _lblHost.UseMnemonic = false;
            _lblHost.Text = "PC: " + _equipInfo.Hostname;
            _lblHost.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _lblHost.ForeColor = UiTheme.TextPrimary;
            _lblHost.SetBounds(12, 8, 178, 18);
            cardInfo.Controls.Add(_lblHost);

            _lblArm = new Label();
            _lblArm.UseMnemonic = false;
            _lblArm.Text = "Disco: lendo...";
            _lblArm.Font = new Font("Segoe UI", 8.2f);
            _lblArm.ForeColor = UiTheme.TextMuted;
            _lblArm.SetBounds(194, 8, 198, 18);
            _ttQuick.SetToolTip(_lblArm, "Capacidade do disco e saúde estimada da bateria (capacidade máxima atual vs. de fábrica). Verde ≥ 60% | Amarelo 40–59% | Vermelho < 40% (desgaste alto).");
            cardInfo.Controls.Add(_lblArm);

            _lblEspaco = new Label();
            _lblEspaco.UseMnemonic = false;
            _lblEspaco.Text = FormatarTextoEspaco();
            _lblEspaco.TextAlign = ContentAlignment.MiddleRight;
            _lblEspaco.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            _lblEspaco.ForeColor = CorEspacoLivre();
            _lblEspaco.SetBounds(394, 8, 140, 18);
            _ttQuick.SetToolTip(_lblEspaco, "Espaço livre na unidade do Windows. Fica vermelho quando está abaixo do limite configurado para limpeza automática.");
            cardInfo.Controls.Add(_lblEspaco);

            _lblModelo = new Label();
            _lblModelo.UseMnemonic = false;
            _lblModelo.Text = string.IsNullOrWhiteSpace(_equipInfo.Modelo) ? "Modelo: lendo..." : ("Modelo: " + _equipInfo.Modelo);
            _lblModelo.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _lblModelo.ForeColor = UiTheme.NavyMid;
            _lblModelo.SetBounds(12, 29, 520, 18);
            cardInfo.Controls.Add(_lblModelo);

            _lblModo = new Label();
            _lblModo.UseMnemonic = false;
            if (_modoApenasCsvPontual)
            {
                _lblModo.Text = "Modo pontual (Apenas Cadastrar): grava CSV + .xlsx sem limpeza, Wi-Fi ou instalador.";
                _lblModo.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
                _lblModo.ForeColor = UiTheme.AccentBlue;
            }
            else if (_config.ModoSomenteInventario)
            {
                _lblModo.Text = "MODO SÓ INVENTÁRIO ativo (CSV + .xlsx" + (_config.EjetarPendriveAuto ? " + Ejetar USB)" : ")") + " — sem limpeza/instalador.";
                _lblModo.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
                _lblModo.ForeColor = UiTheme.AccentBlue;
            }
            else if (_config.InstalarBlueMonitorPadrao && !_instaladorDisponivel)
            {
                _lblModo.Text = "Aviso: sem instalador na pasta — rodará apenas manutenção/inventário";
                _lblModo.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
                _lblModo.ForeColor = UiTheme.WarningAmber;
            }
            else
            {
                _lblModo.Text = "Padrão: " + _config.DescreverModoSalvo();
                _lblModo.Font = new Font("Segoe UI", 8f);
                _lblModo.ForeColor = UiTheme.TextMuted;
            }
            _lblModo.SetBounds(12, 50, 520, 18);
            _ttQuick.SetToolTip(_lblModo, "Resumo do que o Kansai fará após você escolher o estado físico do equipamento abaixo.");
            cardInfo.Controls.Add(_lblModo);

            _lblTempo = new Label();
            _lblTempo.UseMnemonic = false;
            _lblTempo.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
            _lblTempo.ForeColor = UiTheme.AccentBlue;
            _lblTempo.SetBounds(12, 71, 520, 17);
            cardInfo.Controls.Add(_lblTempo);
            AtualizarTextoTempo();

            _lblContadorDia = new Label();
            _lblContadorDia.UseMnemonic = false;
            _lblContadorDia.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
            _lblContadorDia.ForeColor = UiTheme.TextPrimary;
            _lblContadorDia.SetBounds(12, 91, 520, 17);
            cardInfo.Controls.Add(_lblContadorDia);

            _lblPlanilhaOficial = new Label();
            _lblPlanilhaOficial.UseMnemonic = false;
            _lblPlanilhaOficial.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
            _lblPlanilhaOficial.ForeColor = UiTheme.TextMuted;
            _lblPlanilhaOficial.SetBounds(12, 111, 520, 18);
            cardInfo.Controls.Add(_lblPlanilhaOficial);
            AtualizarStatusConferenciaECounter();

            Controls.Add(cardInfo);

            // Modo multiplos defeitos
            _chkMultiplo = new CheckBox();
            _chkMultiplo.Text = "[M] Marcar múltiplos defeitos (combinar F, T, W, D, I, X)";
            _chkMultiplo.Font = new Font("Segoe UI", 8.4f, FontStyle.Bold);
            _chkMultiplo.ForeColor = UiTheme.NavyMid;
            _chkMultiplo.SetBounds(18, 222, 376, 22);
            _chkMultiplo.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (!_chkMultiplo.Checked)
                {
                    _selF = false; _selT = false; _selW = false; _selD = false; _selI = false;
                    _obsLivreAtiva = false;
                    if (_txtObsLivre != null) _txtObsLivre.Clear();
                    if (_pnlObsLivre != null) _pnlObsLivre.Visible = false;
                    if (_btnX != null)
                    {
                        _btnX.Visible = true;
                        _btnX.Text = "[X]   Outra observação (digitar texto livre)";
                        _btnX.BackColor = Color.White;
                        _btnX.ForeColor = UiTheme.NavyMid;
                        _btnX.FlatAppearance.BorderColor = UiTheme.CardBorder;
                    }
                }
                AtualizarVisualBotoes();
            };
            _ttQuick.SetToolTip(_chkMultiplo, "Ative para combinar vários defeitos (ex.: Falta tecla + Mancha na tela) antes de confirmar com Enter.");
            Controls.Add(_chkMultiplo);

            _lblMultiploInfo = new Label();
            _lblMultiploInfo.UseMnemonic = false;
            _lblMultiploInfo.Text = "1 toque = avança direto";
            _lblMultiploInfo.Font = new Font("Segoe UI", 8f);
            _lblMultiploInfo.ForeColor = UiTheme.TextMuted;
            _lblMultiploInfo.TextAlign = ContentAlignment.MiddleRight;
            _lblMultiploInfo.SetBounds(396, 222, 164, 22);
            Controls.Add(_lblMultiploInfo);

            // Botoes grandes clicaveis + atalhos (Enter, F, T, W, D, I, X)
            int y = 248;
            int passo = 38;

            _btnOk = CriarBotaoOpcao("[Enter]   Equipamento OK (tudo normal)", y, UiTheme.SuccessGreen, Color.White, true);
            _btnOk.Click += delegate(object s, EventArgs e) { ConfirmarOkOuMultiplos(); };
            _ttQuick.SetToolTip(_btnOk, EhSomenteInventario ? "Registra o equipamento como OK no CSV e na planilha .xlsx." : "Registra como OK e executa o atendimento configurado.");
            Controls.Add(_btnOk);
            y += passo;

            _btnF = CriarBotaoOpcao("[F]   Falta tecla(s)", y, Color.White, UiTheme.TextPrimary, false);
            _btnF.Click += delegate(object s, EventArgs e) { AcionarDefeito('F'); };
            Controls.Add(_btnF);
            y += passo;

            _btnT = CriarBotaoOpcao("[T]   Problema no teclado", y, Color.White, UiTheme.TextPrimary, false);
            _btnT.Click += delegate(object s, EventArgs e) { AcionarDefeito('T'); };
            Controls.Add(_btnT);
            y += passo;

            _btnW = CriarBotaoOpcao("[W]   Webcam com problema / sem webcam", y, Color.White, UiTheme.TextPrimary, false);
            _btnW.Click += delegate(object s, EventArgs e) { AcionarDefeito('W'); };
            Controls.Add(_btnW);
            y += passo;

            _btnD = CriarBotaoOpcao("[D]   Mancha na tela", y, Color.White, UiTheme.TextPrimary, false);
            _btnD.Click += delegate(object s, EventArgs e) { AcionarDefeito('D'); };
            Controls.Add(_btnD);
            y += passo;

            _btnI = CriarBotaoOpcao("[I]   Equipamento Inservível (danos severos / sucata)", y, Color.FromArgb(254, 242, 242), UiTheme.DangerRed, true);
            _btnI.FlatAppearance.BorderColor = Color.FromArgb(245, 180, 180);
            _btnI.FlatAppearance.MouseOverBackColor = Color.FromArgb(254, 226, 226);
            _btnI.Click += delegate(object s, EventArgs e) { AcionarDefeito('I'); };
            _ttQuick.SetToolTip(_btnI, "Marca como Inservível para destaque na planilha .xlsx e inclusão automática do S/N na O.S.");
            Controls.Add(_btnI);
            y += passo;

            // [X] Outra observacao (clique ou aperte X para abrir a caixa com tags rapidas!)
            _btnX = CriarBotaoOpcao("[X]   Outra observação (digitar texto livre)", y, Color.White, UiTheme.NavyMid, false);
            _btnX.Click += delegate(object s, EventArgs e) { AtivarCaixaObservacaoLivre(); };
            _ttQuick.SetToolTip(_btnX, "Abre campo livre com etiquetas rápidas (Dobradiça, Carcaça, Touchpad, Bateria, etc.).");
            Controls.Add(_btnX);

            _pnlObsLivre = new Panel();
            _pnlObsLivre.BackColor = UiTheme.SoftBlueBg;
            _pnlObsLivre.Visible = false;
            _pnlObsLivre.SetBounds(16, y, 544, 64);
            _pnlObsLivre.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(UiTheme.AccentBlue, 1.5f))
                    pe.Graphics.DrawRectangle(p, 0, 0, _pnlObsLivre.Width - 1, _pnlObsLivre.Height - 1);
            };

            Label lblTagX = new Label();
            lblTagX.Text = "[X]";
            lblTagX.TextAlign = ContentAlignment.MiddleCenter;
            lblTagX.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            lblTagX.ForeColor = UiTheme.AccentBlue;
            lblTagX.SetBounds(6, 7, 34, 22);
            _pnlObsLivre.Controls.Add(lblTagX);

            _txtObsLivre = new TextBox();
            _txtObsLivre.Font = new Font("Segoe UI", 9.5f);
            _txtObsLivre.ForeColor = UiTheme.TextPrimary;
            _txtObsLivre.BackColor = Color.White;
            _txtObsLivre.SetBounds(44, 6, 386, 24);
            _txtObsLivre.KeyDown += TxtObsLivre_KeyDown;
            _pnlObsLivre.Controls.Add(_txtObsLivre);

            Button btnOkObs = new Button();
            btnOkObs.Text = "OK (Enter)";
            btnOkObs.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnOkObs.BackColor = UiTheme.AccentBlue;
            btnOkObs.ForeColor = Color.White;
            btnOkObs.FlatStyle = FlatStyle.Flat;
            btnOkObs.FlatAppearance.BorderSize = 0;
            btnOkObs.SetBounds(436, 4, 102, 27);
            btnOkObs.Click += delegate(object s, EventArgs e) { ConfirmarObservacaoLivre(); };
            _pnlObsLivre.Controls.Add(btnOkObs);

            // Tags rapidas clicaveis (1 clique preenche a observacao)
            string[] tagsRapidas = new string[] { "Dobradiça", "Carcaça", "Touchpad", "Bateria", "Carregador", "Não liga" };
            int tx = 8;
            for (int i = 0; i < tagsRapidas.Length; i++)
            {
                string tagVal = tagsRapidas[i];
                Button btnTag = new Button();
                btnTag.Text = tagVal;
                btnTag.Font = new Font("Segoe UI", 7.4f, FontStyle.Bold);
                btnTag.BackColor = Color.White;
                btnTag.ForeColor = UiTheme.NavyMid;
                btnTag.FlatStyle = FlatStyle.Flat;
                btnTag.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
                btnTag.Cursor = Cursors.Hand;
                int bw = tagVal.Length * 7 + 16;
                btnTag.SetBounds(tx, 35, bw, 22);
                btnTag.Click += delegate(object s, EventArgs e) { InserirTagRapida(tagVal); };
                _pnlObsLivre.Controls.Add(btnTag);
                tx += bw + 4;
            }

            _btnTagUltima = new Button();
            _btnTagUltima.Font = new Font("Segoe UI", 7.3f, FontStyle.Bold);
            _btnTagUltima.BackColor = Color.FromArgb(254, 249, 195);
            _btnTagUltima.ForeColor = Color.FromArgb(133, 77, 14);
            _btnTagUltima.FlatStyle = FlatStyle.Flat;
            _btnTagUltima.FlatAppearance.BorderColor = Color.FromArgb(234, 179, 8);
            _btnTagUltima.Cursor = Cursors.Hand;
            _btnTagUltima.SetBounds(tx, 35, Math.Max(40, 536 - tx), 22);
            _btnTagUltima.Visible = false;
            _btnTagUltima.Click += delegate(object s, EventArgs e)
            {
                if (!string.IsNullOrEmpty(_ultimaObsLivre)) InserirTagRapida(_ultimaObsLivre);
            };
            _pnlObsLivre.Controls.Add(_btnTagUltima);

            Controls.Add(_pnlObsLivre);

            // Rodape
            int yRodape = y + 74;
            Button btnConfig = new Button();
            btnConfig.Text = "Configurar / Trocar Escola...";
            btnConfig.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnConfig.ForeColor = UiTheme.NavyDeep;
            btnConfig.BackColor = UiTheme.SoftBlueBg;
            btnConfig.FlatStyle = FlatStyle.Flat;
            btnConfig.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnConfig.SetBounds(16, yRodape, 206, 34);
            btnConfig.Click += delegate(object s, EventArgs e)
            {
                AcaoEscolhida = AcaoPopupRapido.AbrirConfiguracoes;
                DialogResult = DialogResult.Retry;
                Close();
            };
            _ttQuick.SetToolTip(btnConfig, "Abre o Painel completo para ajustar opções, cadastrar escolas ou ver relatórios.");
            Controls.Add(btnConfig);

            Button btnApenasCadastrar = new Button();
            btnApenasCadastrar.Text = "Apenas Cadastrar...";
            btnApenasCadastrar.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnApenasCadastrar.ForeColor = Color.White;
            btnApenasCadastrar.BackColor = UiTheme.AccentBlue;
            btnApenasCadastrar.FlatStyle = FlatStyle.Flat;
            btnApenasCadastrar.FlatAppearance.BorderSize = 0;
            btnApenasCadastrar.Cursor = Cursors.Hand;
            btnApenasCadastrar.SetBounds(232, yRodape, 198, 34);
            btnApenasCadastrar.Click += delegate(object s, EventArgs e) { AbrirModalApenasCadastrar(); };
            _ttQuick.SetToolTip(btnApenasCadastrar, "Coleta S/N, Hostname e Modelo e abre a ficha completa (Sala/Descrição, Status, Observação) para cadastrar direto no CSV + .xlsx sem limpeza/Wi-Fi.");
            Controls.Add(btnApenasCadastrar);

            Button btnCancelar = new Button();
            btnCancelar.Text = "Cancelar (Esc)";
            btnCancelar.Font = new Font("Segoe UI", 8.5f);
            btnCancelar.BackColor = Color.White;
            btnCancelar.ForeColor = UiTheme.TextMuted;
            btnCancelar.FlatStyle = FlatStyle.Flat;
            btnCancelar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnCancelar.SetBounds(440, yRodape, 120, 34);
            btnCancelar.Click += delegate(object s, EventArgs e)
            {
                AcaoEscolhida = AcaoPopupRapido.Cancelar;
                DialogResult = DialogResult.Cancel;
                Close();
            };
            Controls.Add(btnCancelar);

            Panel footer = SupportForm.CriarRodapeApoio(this, "Kansai v" + UpdateConfig.VersaoAtual + " — Suporte técnico em campo");
            Controls.Add(footer);

            Shown += delegate(object s, EventArgs e)
            {
                Activate();
                _btnOk.Focus();
            };
        }

        private void InserirTagRapida(string texto)
        {
            string atual = (_txtObsLivre.Text ?? "").Trim();
            if (string.IsNullOrEmpty(atual))
            {
                _txtObsLivre.Text = texto;
            }
            else if (atual.IndexOf(texto, StringComparison.OrdinalIgnoreCase) < 0)
            {
                _txtObsLivre.Text = atual + "; " + texto;
            }
            _txtObsLivre.Focus();
            _txtObsLivre.SelectionStart = _txtObsLivre.Text.Length;
        }

        private void AtivarCaixaObservacaoLivre()
        {
            _obsLivreAtiva = true;
            if (_btnTagUltima != null)
            {
                bool temUlt = !string.IsNullOrWhiteSpace(_ultimaObsLivre);
                _btnTagUltima.Visible = temUlt;
                if (temUlt)
                {
                    string curta = _ultimaObsLivre.Length > 18 ? (_ultimaObsLivre.Substring(0, 15) + "...") : _ultimaObsLivre;
                    _btnTagUltima.Text = "↺ " + curta;
                }
            }
            _btnX.Visible = false;
            _pnlObsLivre.Visible = true;
            _pnlObsLivre.BringToFront();
            _txtObsLivre.Focus();
            _txtObsLivre.SelectionStart = _txtObsLivre.Text.Length;
            _lblMultiploInfo.Text = "Digite ou clique numa tag";
            _lblMultiploInfo.ForeColor = UiTheme.AccentBlue;
        }

        private void FecharCaixaObservacaoLivre()
        {
            _obsLivreAtiva = false;
            _pnlObsLivre.Visible = false;
            _btnX.Visible = true;
            string atual = (_txtObsLivre.Text ?? "").Trim();
            _btnX.Text = string.IsNullOrEmpty(atual)
                ? "[X]   Outra observação (digitar texto livre)"
                : ("✓  [X]   " + atual);
            _btnOk.Focus();
            AtualizarVisualBotoes();
        }

        private void TxtObsLivre_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                ConfirmarObservacaoLivre();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                FecharCaixaObservacaoLivre();
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.F))
            {
                AcaoEscolhida = AcaoPopupRapido.AbrirRelatoriosBusca;
                DialogResult = DialogResult.Retry;
                Close();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void ConfirmarObservacaoLivre()
        {
            string digitado = (_txtObsLivre.Text ?? "").Trim();
            if (!string.IsNullOrEmpty(digitado))
                _ultimaObsLivre = digitado;

            if (!_chkMultiplo.Checked)
            {
                FinalizarSelecao(digitado);
                return;
            }

            List<string> itens = ColetarListaMultiplos();
            if (!string.IsNullOrEmpty(digitado)) itens.Add(digitado);
            FinalizarSelecao(string.Join("; ", itens.ToArray()));
        }

        private Button CriarBotaoOpcao(string texto, int y, Color fundo, Color corTexto, bool negrito)
        {
            Button btn = new Button();
            btn.Text = texto;
            btn.TextAlign = ContentAlignment.MiddleLeft;
            btn.Padding = new Padding(14, 0, 0, 0);
            btn.Font = new Font("Segoe UI", 9.6f, negrito ? FontStyle.Bold : FontStyle.Regular);
            btn.BackColor = fundo;
            btn.ForeColor = corTexto;
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderColor = negrito ? fundo : UiTheme.CardBorder;
            btn.FlatAppearance.MouseOverBackColor = negrito ? Color.FromArgb(18, 118, 64) : UiTheme.SoftBlueBg;
            btn.SetBounds(16, y, 544, 33);
            return btn;
        }

        private void IniciarColetaAsync()
        {
            Thread t = new Thread(delegate()
            {
                try
                {
                    _equipInfo = HardwareService.ColetarInfo(_pastaBase, 6);
                }
                catch { }
                finally
                {
                    bool deveFecharEvento = false;
                    lock (_coletaLock)
                    {
                        _coletaConcluida = true;
                        if (!_disposedFlag)
                        {
                            try { _coletaPronta.Set(); } catch { }
                        }
                        else
                        {
                            deveFecharEvento = true;
                        }
                    }
                    if (deveFecharEvento)
                    {
                        try { _coletaPronta.Close(); } catch { }
                    }
                    else
                    {
                        try
                        {
                            if (!IsDisposed && IsHandleCreated)
                            {
                                BeginInvoke((MethodInvoker)delegate()
                                {
                                    if (IsDisposed || Disposing) return;
                                    AtualizarDadosEquipamento();
                                    if (_aguardandoFinalizacao)
                                        ConcluirSelecaoAgora(_estadoPendenteFinalizacao);
                                });
                            }
                        }
                        catch { }
                    }
                }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void AtualizarDadosEquipamento()
        {
            _lblHost.Text = "PC: " + _equipInfo.Hostname;
            _lblArm.Text = "Disco: " + _equipInfo.Armazenamento;
            if (_lblModelo != null)
            {
                string mod = string.IsNullOrWhiteSpace(_equipInfo.Modelo) ? "OUTRO" : _equipInfo.Modelo;
                if (_equipInfo.BootNoEmmcComSsd)
                {
                    _lblModelo.Text = string.Format("Modelo: {0}   |   [!] BOOT NO eMMC (SSD {1}GB DETECTADO)", mod, _equipInfo.TamanhoSsdGb > 0 ? _equipInfo.TamanhoSsdGb : 128);
                    _lblModelo.ForeColor = UiTheme.DangerRed;
                }
                else if (_equipInfo.BootNoSsdComEmmc)
                {
                    _lblModelo.Text = "Modelo: " + mod + "   |   Boot no SSD + eMMC secundário";
                    _lblModelo.ForeColor = UiTheme.NavyMid;
                }
                else
                {
                    _lblModelo.Text = "Modelo: " + mod;
                    _lblModelo.ForeColor = UiTheme.NavyMid;
                }
            }
            if (_equipInfo.BootNoEmmcComSsd)
            {
                _lblModo.Text = string.Format("ALERTA: S.O. rodando no eMMC mesmo com SSD {0}GB instalado! Será anotado no CSV.", _equipInfo.TamanhoSsdGb > 0 ? _equipInfo.TamanhoSsdGb : 128);
                _lblModo.Font = UiTheme.FontAlertaBold82;
                _lblModo.ForeColor = UiTheme.DangerRed;
            }
            else if (_equipInfo.BootNoSsdComEmmc && _config.LimparEmmcSecundarioPadrao && !_equipInfo.SsdTemParticaoBootEfi)
            {
                _lblModo.Text = "Aviso: boot EFI ainda está no eMMC — formatação do eMMC será pulada por segurança.";
                _lblModo.Font = UiTheme.FontAlertaBold80;
                _lblModo.ForeColor = UiTheme.WarningAmber;
            }
            else if (_equipInfo.DiscoComAlertaSaude)
            {
                _lblModo.Text = "ALERTA DISCO: " + _equipInfo.DetalheSaudeDisco + " (risco de falha!)";
                _lblModo.Font = UiTheme.FontAlertaBold82;
                _lblModo.ForeColor = UiTheme.DangerRed;
            }
            else if (_equipInfo.RelogioDesatualizado)
            {
                string desvTxt = _equipInfo.DesvioRelogioMinutos >= 9999 ? "ano inválido" : (_equipInfo.DesvioRelogioMinutos + " min");
                _lblModo.Text = string.Format("Aviso: relógio errado ({0} — pilha CMOS fraca?). Será ajustado no modo Admin.", desvTxt);
                _lblModo.Font = UiTheme.FontAlertaBold80;
                _lblModo.ForeColor = UiTheme.WarningAmber;
            }
            else if (_modoApenasCsvPontual)
            {
                _lblModo.Text = "Modo pontual (Apenas Cadastrar): grava CSV + .xlsx sem limpeza, Wi-Fi ou instalador.";
                _lblModo.Font = UiTheme.FontAlertaBold80;
                _lblModo.ForeColor = UiTheme.AccentBlue;
            }
            else if (_config.ModoSomenteInventario)
            {
                _lblModo.Text = "MODO SÓ INVENTÁRIO ativo (CSV + .xlsx" + (_config.EjetarPendriveAuto ? " + Ejetar USB)" : ")") + " — sem limpeza/instalador.";
                _lblModo.Font = UiTheme.FontAlertaBold80;
                _lblModo.ForeColor = UiTheme.AccentBlue;
            }

            if (_equipInfo.SaudeBateriaPct >= 0 && _lblArm != null)
            {
                _lblArm.Text = string.Format("Disco: {0} | Saúde Bat: {1}%", _equipInfo.Armazenamento, _equipInfo.SaudeBateriaPct);
                _lblArm.ForeColor = _equipInfo.SaudeBateriaPct < 40
                    ? UiTheme.DangerRed
                    : (_equipInfo.SaudeBateriaPct < 60 ? UiTheme.WarningAmber : UiTheme.SuccessGreen);
                _lblArm.Font = _equipInfo.SaudeBateriaPct < 60 ? UiTheme.FontAlertaBold80 : new Font("Segoe UI", 8.0f, FontStyle.Bold);
                if (_ttQuick != null)
                {
                    string statusBat = _equipInfo.SaudeBateriaPct < 40
                        ? "DESGASTE ALTO (abaixo de 40%)"
                        : (_equipInfo.SaudeBateriaPct < 60 ? "desgaste moderado (40–59%)" : "saudável (≥ 60%)");
                    _ttQuick.SetToolTip(_lblArm, string.Format("Disco: {0}\r\nSaúde da bateria: {1}% — {2}.\r\n(Capacidade máxima atual vs. capacidade original de fábrica; não é o nível de carga.)",
                        _equipInfo.Armazenamento, _equipInfo.SaudeBateriaPct, statusBat));
                }
            }
            _lblEspaco.Text = FormatarTextoEspaco();
            _lblEspaco.ForeColor = CorEspacoLivre();
            AtualizarTextoTempo();
            AtualizarStatusConferenciaECounter();
        }

        private void AtualizarStatusConferenciaECounter()
        {
            if (_lblContadorDia == null || _lblPlanilhaOficial == null) return;
            string chave = _escola != null ? _escola.Chave : "";
            string sn = _equipInfo != null ? (_equipInfo.SerialNumber ?? "").Trim() : "";

            int hoje = 0, total = 0;
            CsvLinha existente = null;
            CsvService.ObterResumoDiaEscola(_pastaRelatorios, chave, sn, out hoje, out total, out existente);

            if (existente != null)
            {
                string dtCurta = (existente.DataColeta ?? "").Trim();
                if (dtCurta.Length > 10) dtCurta = dtCurta.Substring(0, 10);
                string statusAnt = string.IsNullOrWhiteSpace(existente.Problema) ? "OK" : existente.Problema;
                _lblContadorDia.Text = string.Format("Hoje: {0}  •  Total CSV: {1}  •  Já registrado em {2} ({3})", hoje, total, dtCurta, statusAnt);
                _lblContadorDia.ForeColor = UiTheme.WarningAmber;
            }
            else
            {
                _lblContadorDia.Text = string.Format("Hoje: {0} atendido(s)  •  Total na escola (CSV): {1}", hoje, total);
                _lblContadorDia.ForeColor = UiTheme.TextPrimary;
            }

            if (string.IsNullOrWhiteSpace(chave) || !ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave))
            {
                _lblPlanilhaOficial.Text = "Planilha oficial (.xlsx): não vinculada (vincule na aba Relatórios)";
                _lblPlanilhaOficial.ForeColor = UiTheme.TextMuted;
                return;
            }

            if (!HardwareService.SerialEhValido(sn))
            {
                _lblPlanilhaOficial.Text = "Planilha oficial (.xlsx) vinculada — aguardando leitura do S/N...";
                _lblPlanilhaOficial.ForeColor = UiTheme.AccentBlue;
                return;
            }

            RegistroPlanilhaOficial reg = ExcelSyncService.BuscarPorSerial(_pastaRelatorios, chave, sn);
            if (reg != null)
            {
                string sala = string.IsNullOrWhiteSpace(reg.Descricao) ? (reg.Ambiente ?? "-") : reg.Descricao.Trim();
                if (sala.Length > 24) sala = sala.Substring(0, 21) + "...";
                string idTxt = string.IsNullOrWhiteSpace(reg.IdControle) ? "" : (" • ID " + reg.IdControle.Trim());
                string hostAtual = _equipInfo != null ? (_equipInfo.Hostname ?? "").Trim() : "";
                bool hostMudou = !string.IsNullOrWhiteSpace(reg.Hostname) && !string.IsNullOrWhiteSpace(hostAtual)
                    && !string.Equals(reg.Hostname.Trim(), hostAtual, StringComparison.OrdinalIgnoreCase);

                _lblPlanilhaOficial.Text = string.Format("Oficial (L{0}): {1}{2} • Antes: {3}/{4}{5}",
                    reg.NumeroLinhaExcel,
                    sala,
                    idTxt,
                    string.IsNullOrWhiteSpace(reg.StatusEquipamento) ? "-" : reg.StatusEquipamento,
                    string.IsNullOrWhiteSpace(reg.AvaliacaoTecnica) ? "-" : reg.AvaliacaoTecnica,
                    hostMudou ? " [HOST MUDOU]" : "");
                _lblPlanilhaOficial.ForeColor = hostMudou ? UiTheme.WarningAmber : UiTheme.SuccessGreen;
            }
            else
            {
                _lblPlanilhaOficial.Text = "Planilha oficial (.xlsx): NOVO S/N — será adicionado e grifado em azul";
                _lblPlanilhaOficial.ForeColor = UiTheme.AccentBlue;
            }
        }

        private void AtualizarTextoTempo()
        {
            if (EhSomenteInventario)
            {
                _lblTempo.Text = "Tempo médio estimado: ~2s a 4s (gravação rápida de inventário)";
                return;
            }
            TimeEstimator.EstimativaTempo est = TimeEstimator.Calcular(
                _equipInfo,
                _config.InstalarBlueMonitorPadrao && _instaladorDisponivel,
                _config.ObterModoLimpeza(),
                _config.RemoverPerfisPadrao,
                _config.InstalarTarefaSemanal,
                _config.ForcarWifiPadrao,
                _config.EjetarPendriveAuto,
                _config.EspacoMinimoGb);
            _lblTempo.Text = "Tempo médio estimado: " + est.ResumoCurto;
        }

        private string FormatarTextoEspaco()
        {
            if (_equipInfo.EspacoLivreMb < 0) return "Livre C:\\: --";
            double gb = Math.Round(_equipInfo.EspacoLivreMb / 1024.0, 2);
            return string.Format(CultureInfo.InvariantCulture, "Livre {0}:\\: {1:0.00} GB", _equipInfo.UnidadeSistema, gb);
        }

        private Color CorEspacoLivre()
        {
            if (_equipInfo.EspacoLivreMb < 0) return UiTheme.TextMuted;
            return (_equipInfo.EspacoLivreMb < (_config.EspacoMinimoGb * 1024.0))
                ? UiTheme.DangerRed
                : UiTheme.SuccessGreen;
        }

        private void QuickCheckForm_KeyDown(object sender, KeyEventArgs e)
        {
            // Se o usuario esta digitando dentro da caixa [X] ou escolhendo escola no dropdown, nao intercepta atalhos!
            if (_obsLivreAtiva && ActiveControl == _txtObsLivre)
                return;
            if (_cboEscolaRapida != null && (_cboEscolaRapida.DroppedDown || ActiveControl == _cboEscolaRapida))
                return;

            if (e.KeyCode == Keys.F1)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                using (HelpGuideForm h = new HelpGuideForm(TopicoAjudaKansai.Atendimento))
                {
                    h.TopMost = true;
                    h.ShowDialog(this);
                }
                return;
            }
            if (e.KeyCode == Keys.Escape)
            {
                AcaoEscolhida = AcaoPopupRapido.Cancelar;
                DialogResult = DialogResult.Cancel;
                Close();
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                // Se o foco esta num checkbox ou outro botao que nao seja o OK, respeita o controle focado!
                if (ActiveControl == _chkMultiplo || (ActiveControl is Button && ActiveControl != _btnOk))
                {
                    return;
                }
                ConfirmarOkOuMultiplos();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.M)
            {
                _chkMultiplo.Checked = !_chkMultiplo.Checked;
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.X)
            {
                AtivarCaixaObservacaoLivre();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.F)
            {
                AcionarDefeito('F');
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.T)
            {
                AcionarDefeito('T');
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.W)
            {
                AcionarDefeito('W');
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.D)
            {
                AcionarDefeito('D');
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.I)
            {
                AcionarDefeito('I');
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void AcionarDefeito(char codigo)
        {
            if (_chkMultiplo.Checked)
            {
                if (codigo == 'F') _selF = !_selF;
                else if (codigo == 'T') _selT = !_selT;
                else if (codigo == 'W') _selW = !_selW;
                else if (codigo == 'D') _selD = !_selD;
                else if (codigo == 'I') _selI = !_selI;
                AtualizarVisualBotoes();
                return;
            }

            string texto = "";
            if (codigo == 'F') texto = "Falta teclas";
            else if (codigo == 'T') texto = "Problema no teclado";
            else if (codigo == 'W') texto = "Webcam com problema/sem webcam";
            else if (codigo == 'D') texto = "Mancha na tela";
            else if (codigo == 'I') texto = "Inservível";

            FinalizarSelecao(texto);
        }

        private void ConfirmarOkOuMultiplos()
        {
            if (_obsLivreAtiva)
            {
                ConfirmarObservacaoLivre();
                return;
            }

            string obsLivre = (_txtObsLivre.Text ?? "").Trim();
            if (!_chkMultiplo.Checked)
            {
                FinalizarSelecao(obsLivre);
                return;
            }

            List<string> itens = ColetarListaMultiplos();
            if (!string.IsNullOrEmpty(obsLivre))
            {
                _ultimaObsLivre = obsLivre;
                itens.Add(obsLivre);
            }
            FinalizarSelecao(string.Join("; ", itens.ToArray()));
        }

        private List<string> ColetarListaMultiplos()
        {
            List<string> itens = new List<string>();
            if (_selF) itens.Add("Falta teclas");
            if (_selT) itens.Add("Problema no teclado");
            if (_selW) itens.Add("Webcam com problema/sem webcam");
            if (_selD) itens.Add("Mancha na tela");
            if (_selI) itens.Add("Inservível");
            return itens;
        }

        private string MontarTextoMultiplos()
        {
            List<string> itens = ColetarListaMultiplos();
            string obsLivre = (_txtObsLivre != null) ? (_txtObsLivre.Text ?? "").Trim() : "";
            if (!string.IsNullOrEmpty(obsLivre)) itens.Add(obsLivre);
            return string.Join("; ", itens.ToArray());
        }

        private void AtualizarVisualBotoes()
        {
            AplicarEstiloToggle(_btnF, _selF, "[F]   Falta tecla(s)");
            AplicarEstiloToggle(_btnT, _selT, "[T]   Problema no teclado");
            AplicarEstiloToggle(_btnW, _selW, "[W]   Webcam com problema / sem webcam");
            AplicarEstiloToggle(_btnD, _selD, "[D]   Mancha na tela");
            if (_btnI != null)
            {
                if (_selI)
                {
                    _btnI.Text = "✓  [I]   Equipamento Inservível (danos severos / sucata)";
                    _btnI.BackColor = Color.FromArgb(254, 226, 226);
                    _btnI.ForeColor = Color.FromArgb(153, 27, 27);
                    _btnI.Font = UiTheme.FontToggleBold10;
                    _btnI.FlatAppearance.BorderColor = UiTheme.DangerRed;
                }
                else
                {
                    _btnI.Text = "[I]   Equipamento Inservível (danos severos / sucata)";
                    _btnI.BackColor = Color.FromArgb(254, 242, 242);
                    _btnI.ForeColor = UiTheme.DangerRed;
                    _btnI.Font = UiTheme.FontToggleBold10;
                    _btnI.FlatAppearance.BorderColor = Color.FromArgb(245, 180, 180);
                }
            }

            string mult = MontarTextoMultiplos();
            if (_chkMultiplo.Checked && !string.IsNullOrEmpty(mult))
            {
                _btnOk.Text = "[Enter]   Confirmar selecionados";
                _lblMultiploInfo.Text = "Marcados: " + ContarMarcados();
                _lblMultiploInfo.ForeColor = UiTheme.DangerRed;
            }
            else if (_chkMultiplo.Checked)
            {
                _btnOk.Text = "[Enter]   Equipamento OK (nenhum marcado)";
                _lblMultiploInfo.Text = "Marque F/T/W/D/I/X e Enter";
                _lblMultiploInfo.ForeColor = UiTheme.AccentBlue;
            }
            else
            {
                _btnOk.Text = "[Enter]   Equipamento OK (tudo normal)";
                _lblMultiploInfo.Text = "1 toque = avança direto";
                _lblMultiploInfo.ForeColor = UiTheme.TextMuted;
            }
        }

        private int ContarMarcados()
        {
            int c = 0;
            if (_selF) c++;
            if (_selT) c++;
            if (_selW) c++;
            if (_selD) c++;
            if (_selI) c++;
            if (_txtObsLivre != null && !string.IsNullOrWhiteSpace(_txtObsLivre.Text)) c++;
            return c;
        }

        private static void AplicarEstiloToggle(Button btn, bool marcado, string textoBase)
        {
            if (marcado)
            {
                btn.Text = "✓  " + textoBase;
                btn.BackColor = Color.FromArgb(255, 240, 218);
                btn.ForeColor = Color.FromArgb(145, 52, 0);
                btn.Font = UiTheme.FontToggleBold10;
                btn.FlatAppearance.BorderColor = Color.FromArgb(215, 120, 20);
            }
            else
            {
                btn.Text = textoBase;
                btn.BackColor = Color.White;
                btn.ForeColor = UiTheme.TextPrimary;
                btn.Font = UiTheme.FontToggleReg10;
                btn.FlatAppearance.BorderColor = UiTheme.CardBorder;
            }
        }

        private void FinalizarSelecao(string estadoFisico)
        {
            if (_aguardandoFinalizacao) return;
            bool pronta;
            lock (_coletaLock) { pronta = _coletaConcluida; }

            if (!pronta)
            {
                _aguardandoFinalizacao = true;
                _estadoPendenteFinalizacao = estadoFisico ?? "";
                _lblModo.Text = "Aguardando leitura do Serial Number / Armazenamento (até 6s)...";
                _lblModo.ForeColor = UiTheme.AccentBlue;
                Enabled = false;
                Cursor = Cursors.WaitCursor;

                _timerFallbackColeta = new System.Windows.Forms.Timer();
                _timerFallbackColeta.Interval = 7000;
                _timerFallbackColeta.Tick += delegate(object s, EventArgs e)
                {
                    if (_timerFallbackColeta != null)
                    {
                        _timerFallbackColeta.Stop();
                        _timerFallbackColeta.Dispose();
                        _timerFallbackColeta = null;
                    }
                    if (!IsDisposed && _aguardandoFinalizacao)
                        ConcluirSelecaoAgora(_estadoPendenteFinalizacao);
                };
                _timerFallbackColeta.Start();
                return;
            }

            ConcluirSelecaoAgora(estadoFisico ?? "");
        }

        private void ConcluirSelecaoAgora(string estadoFisico)
        {
            _aguardandoFinalizacao = false;
            if (_timerFallbackColeta != null)
            {
                try { _timerFallbackColeta.Stop(); _timerFallbackColeta.Dispose(); } catch { }
                _timerFallbackColeta = null;
            }
            if (IsDisposed || Disposing) return;
            EstadoFisicoSelecionado = estadoFisico ?? "";
            AcaoEscolhida = AcaoPopupRapido.Confirmado;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void AbrirModalApenasCadastrar()
        {
            EscolaConfig esc = (_cboEscolaRapida != null ? (_cboEscolaRapida.SelectedItem as EscolaConfig) : null) ?? _escola;
            if (esc == null || string.IsNullOrWhiteSpace(esc.Chave))
            {
                KansaiDialog.Aviso(this, "Kansai — Selecione a Escola", "Selecione uma escola antes de cadastrar o equipamento.");
                return;
            }
            string chave = esc.Chave.Trim();
            string pastaRelatorios = _pastaRelatorios;
            string snVal = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.SerialNumber)) ? _equipInfo.SerialNumber.Trim() : "";
            string hostVal = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.Hostname)) ? _equipInfo.Hostname.Trim() : Environment.MachineName;
            string modVal = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.Modelo)) ? _equipInfo.Modelo.Trim() : "OUTRO";
            string discoVal = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.Armazenamento)) ? _equipInfo.Armazenamento.Trim() : "NAO_IDENTIFICADO";

            bool temXlsx = ExcelSyncService.PossuiPlanilhaVinculada(pastaRelatorios, chave);
            RegistroPlanilhaOficial regOficial = (temXlsx && HardwareService.SerialEhValido(snVal))
                ? ExcelSyncService.BuscarPorSerial(pastaRelatorios, chave, snVal)
                : null;

            string idVal = regOficial != null ? (regOficial.IdControle ?? "") : "";
            string salaVal = regOficial != null ? (regOficial.Descricao ?? "") : "";
            string statusEquipAtual = (regOficial != null && !string.IsNullOrWhiteSpace(regOficial.StatusEquipamento))
                ? regOficial.StatusEquipamento.Trim()
                : "Disponível";

            string[] statusOficiais = new string[]
            {
                "Disponível",
                "Chamado aberto",
                "Danificado",
                "Inservível",
                "Em manutenção",
                "Aguardando peça",
                "Não localizado"
            };

            using (Form dlg = new Form())
            {
                dlg.Text = "Kansai — Apenas Cadastrar (" + chave + ")";
                dlg.ClientSize = new Size(476, 444);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = UiTheme.BgCanvas;
                dlg.Font = new Font("Segoe UI", 9f);
                UiTheme.AplicarIcone(dlg);

                Panel hdr = new Panel { Dock = DockStyle.Top, Height = 52, BackColor = UiTheme.NavyDeep };
                Label lHdr = new Label
                {
                    UseMnemonic = false,
                    Text = string.Format("S/N: {0}  •  {1}", string.IsNullOrEmpty(snVal) ? "(não lido)" : snVal, regOficial != null ? "Na planilha oficial" : "Novo equipamento"),
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9.6f, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lHdr.SetBounds(14, 7, 448, 20);
                Label lSub = new Label
                {
                    UseMnemonic = false,
                    Text = string.Format("{0}  •  {1}  •  {2}", modVal, hostVal, discoVal),
                    ForeColor = UiTheme.AccentCyan,
                    Font = new Font("Segoe UI", 8.2f),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lSub.SetBounds(14, 28, 448, 18);
                hdr.Controls.AddRange(new Control[] { lHdr, lSub });
                dlg.Controls.Add(hdr);

                int y = 62;
                Label lId = new Label { Text = "ID Controle:", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lId.SetBounds(16, y, 100, 16);
                TextBox txtId = new TextBox { Text = idVal, Font = new Font("Segoe UI", 9f) };
                txtId.SetBounds(16, y + 18, 104, 24);

                Label lSala = new Label { Text = "Sala / Descrição (ex.: Secretaria — Fulana):", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lSala.SetBounds(128, y, 330, 16);
                TextBox txtSala = new TextBox { Text = salaVal, Font = new Font("Segoe UI", 9f) };
                txtSala.SetBounds(128, y + 18, 332, 24);
                y += 48;

                Label lMod = new Label { Text = "Modelo:", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lMod.SetBounds(16, y, 210, 16);
                TextBox txtMod = new TextBox { Text = modVal, Font = new Font("Segoe UI", 9f) };
                txtMod.SetBounds(16, y + 18, 216, 24);

                Label lHost = new Label { Text = "Hostname:", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lHost.SetBounds(240, y, 210, 16);
                TextBox txtHost = new TextBox { Text = hostVal, Font = new Font("Segoe UI", 9f) };
                txtHost.SetBounds(240, y + 18, 220, 24);
                y += 50;

                Label lSt = new Label { Text = "Status Oficial (coluna da planilha):", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lSt.SetBounds(16, y, 300, 16);
                ComboBox cboStatus = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 9.2f) };
                cboStatus.Items.AddRange(statusOficiais);
                int idxSt = 0;
                for (int i = 0; i < statusOficiais.Length; i++)
                {
                    if (string.Equals(statusOficiais[i], statusEquipAtual, StringComparison.OrdinalIgnoreCase))
                    {
                        idxSt = i;
                        break;
                    }
                }
                cboStatus.SelectedIndex = idxSt;
                cboStatus.SetBounds(16, y + 19, 444, 25);
                y += 52;

                Label lDef = new Label { Text = "Defeito / Condição (gravado em Observação R — aceita digitar):", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lDef.SetBounds(16, y, 444, 16);
                ComboBox cboDef = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDown,
                    Font = new Font("Segoe UI", 9.2f),
                    AutoCompleteMode = AutoCompleteMode.SuggestAppend,
                    AutoCompleteSource = AutoCompleteSource.ListItems
                };
                cboDef.Items.AddRange(new object[]
                {
                    "",
                    "Falta teclas",
                    "Problema no teclado",
                    "Webcam com problema/sem webcam",
                    "Mancha na tela",
                    "Dano físico na carcaça",
                    "Não liga",
                    "Bateria viciada / sem carga",
                    "Tela quebrada / trincada",
                    "Sem carregador",
                    "Outro defeito"
                });
                cboDef.Text = "";
                cboDef.SetBounds(16, y + 19, 444, 25);
                y += 52;

                Label lObs = new Label { Text = "Observação extra (anexada atrás do texto existente em R):", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyMid };
                lObs.SetBounds(16, y, 444, 16);
                TextBox txtObs = new TextBox { Font = new Font("Segoe UI", 9f), Multiline = true, ScrollBars = ScrollBars.Vertical };
                txtObs.SetBounds(16, y + 19, 444, 62);
                y += 88;

                CheckBox chkCsv = new CheckBox
                {
                    Text = temXlsx ? "Gravar no CSV da escola e atualizar/grifar na planilha .xlsx" : "Gravar este equipamento no CSV da escola",
                    Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                    ForeColor = UiTheme.NavyDeep,
                    Checked = true,
                    Enabled = false
                };
                chkCsv.SetBounds(16, y, 444, 22);
                y += 32;

                Button btnSalvar = new Button
                {
                    UseMnemonic = false,
                    Text = temXlsx ? "Cadastrar & Grifar" : "Cadastrar no CSV",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSalvar.FlatAppearance.BorderSize = 0;
                btnSalvar.SetBounds(212, y, 156, 34);

                Button btnCancelarDlg = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextMuted,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f)
                };
                btnCancelarDlg.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCancelarDlg.SetBounds(376, y, 84, 34);
                btnCancelarDlg.Click += delegate(object cs, EventArgs ce) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                btnSalvar.Click += delegate(object ss, EventArgs se)
                {
                    string statusEsc = (cboStatus.Text ?? "Disponível").Trim();
                    string defEsc = (cboDef.Text ?? "").Trim();
                    string obsEsc = (txtObs.Text ?? "").Trim();
                    string modDigit = (txtMod.Text ?? "").Trim();
                    string hostDigit = (txtHost.Text ?? "").Trim();
                    string idDigit = (txtId.Text ?? "").Trim();
                    string salaDigit = (txtSala.Text ?? "").Trim();

                    string probCsv = !string.IsNullOrEmpty(defEsc) ? defEsc : (string.Equals(statusEsc, "Disponível", StringComparison.OrdinalIgnoreCase) ? "" : statusEsc);
                    string obsCsv = string.IsNullOrEmpty(salaDigit)
                        ? obsEsc
                        : (string.IsNullOrEmpty(obsEsc) ? salaDigit : (salaDigit + " | " + obsEsc));

                    try
                    {
                        CsvService.Registrar(pastaRelatorios, chave, modDigit, hostDigit, snVal, discoVal, probCsv, obsCsv);
                    }
                    catch (Exception exCsv)
                    {
                        KansaiDialog.Erro(dlg, "Kansai — Erro ao Gravar CSV", "Não foi possível gravar no CSV:\r\n\r\n" + exCsv.Message);
                        return;
                    }

                    string resumoXlsx = "";
                    if (temXlsx && HardwareService.SerialEhValido(snVal))
                    {
                        List<EdicaoManualXlsx> listaEd = new List<EdicaoManualXlsx>();
                        listaEd.Add(new EdicaoManualXlsx
                        {
                            SerialNumber = snVal,
                            IdControle = idDigit,
                            SalaDescricao = salaDigit,
                            Modelo = modDigit,
                            Hostname = hostDigit,
                            StatusOficial = statusEsc,
                            DefeitoObs = defEsc,
                            ObsExtra = obsEsc
                        });
                        int at, er;
                        string errX;
                        ExcelSyncService.AtualizarLoteManualPlanilhaOficialLocal(pastaRelatorios, chave, listaEd, out at, out er, out errX);
                        if (at > 0)
                            resumoXlsx = "\r\n• Planilha oficial (" + chave + ".xlsx) atualizada e marcada na coluna S (KANSAI)!";
                        else if (!string.IsNullOrEmpty(errX))
                            resumoXlsx = "\r\n• Aviso (.xlsx): " + errX;
                    }

                    dlg.DialogResult = DialogResult.OK;
                    dlg.Close();
                    KansaiDialog.Sucesso(this, "Kansai — Equipamento Cadastrado",
                        string.Format("Cadastro salvo com sucesso em '{0}.csv'!\r\n\r\n• Hostname: {1}\r\n• S/N: {2}\r\n• Sala/Descrição: {3}{4}",
                            chave, hostDigit, string.IsNullOrEmpty(snVal) ? "(vazio)" : snVal, string.IsNullOrEmpty(salaDigit) ? "-" : salaDigit, resumoXlsx));
                    AcaoEscolhida = AcaoPopupRapido.Cancelar;
                    DialogResult = DialogResult.Cancel;
                    Close();
                };

                dlg.Controls.AddRange(new Control[] { lId, txtId, lSala, txtSala, lMod, txtMod, lHost, txtHost, lSt, cboStatus, lDef, cboDef, lObs, txtObs, chkCsv, btnSalvar, btnCancelarDlg });
                dlg.AcceptButton = btnSalvar;
                dlg.CancelButton = btnCancelarDlg;
                dlg.Shown += delegate(object shs, EventArgs she) { txtSala.Focus(); };
                dlg.ShowDialog(this);
            }
        }

        private static string FormatarTextoVersaoHeader(string versaoPendente)
        {
            if (string.IsNullOrWhiteSpace(versaoPendente))
                return "v" + UpdateConfig.VersaoAtual;
            return "v" + versaoPendente.TrimStart('v', 'V') + " pronta — atualiza ao fechar";
        }
    }
}
