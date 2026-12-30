using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public class CsvLinhaComPlanilha
    {
        public string Planilha { get; set; }
        public string Modelo { get; set; }
        public string Hostname { get; set; }
        public string SerialNumber { get; set; }
        public string Armazenamento { get; set; }
        public string Problema { get; set; }
        public string DataColeta { get; set; }
        public string Observacao { get; set; }
    }

    public class MainForm : Form
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);
        private const int EM_SETCUEBANNER = 0x1501;
        private readonly string _pastaBase;
        private readonly string _pastaInstaladores;
        private readonly string _pastaRelatorios;
        private AppConfig _config;
        private EquipamentoInfo _equipInfo;
        private bool _carregandoUi;
        private bool _ignorandoFechamento;

        // Snapshot de baseline para comparacao real (evita falso-positivo ao apagar texto)
        private string _escolaBaseChave = "";
        private string _escolaBaseNome = "";
        private string _escolaBaseEmail = "";
        private Label _lblStatusSalvoEscola;
        private Label _lblStatusSalvoConfig;

        // Navegacao elegante (sem TabControl cinzento)
        private Label _lblVerHeader;
        private Button _btnAtualizarHeader;
        private bool _popupUpdateExibido;
        private Action<string> _handlerUpdatePronto;
        private readonly List<Button> _navButtons = new List<Button>();
        private readonly List<Panel> _navPages = new List<Panel>();
        private Panel _navUnderline;
        private int _abaAtual = -1;

        // Aba 0: Painel
        private ComboBox _cboEscolaAtiva;
        private Label _lblHost;
        private Label _lblSerial;
        private Label _lblArm;
        private Label _lblEspaco;
        private Label _lblPendriveStatus;
        private RadioButton _radLimpezaAuto;
        private RadioButton _radLimpezaForcar;
        private RadioButton _radLimpezaNao;
        private CheckBox _chkInstalarBm;
        private CheckBox _chkRemoverPerfis;
        private CheckBox _chkForcarWifi;
        private CheckBox _chkTentarLocalAuto;
        private CheckBox _chkTarefaSemanal;
        private CheckBox _chkEjetarPendrive;
        private CheckBox _chkDesativarWidgets;
        private CheckBox _chkDesativarCopilot;
        private CheckBox _chkLimparEmmcSec;
        private CheckBox _chkModoSoInventario;
        private Label _lblTempoResumo;
        private Label _lblTempoDetalhe;
        private Label _lblStatusSalvoPainel;

        // Aba 1: Escolas
        private ListView _lvEscolas;
        private TextBox _txtChave;
        private TextBox _txtNomeCompleto;
        private TextBox _txtEmail;
        private TextBox _txtSenha;
        private Label _lblSenhaEscolaDica;
        private EscolaConfig _escolaEmEdicao;
        private bool _escolaEditandoNovaSenha;

        // Aba 2: Configuracoes
        private TextBox _txtNomeInstalador;
        private Label _lblInstDica;
        private bool _instManualUi;
        private double _espacoMinSelecionadoGb = 4.0;
        private TextBox _txtEspacoMinGb;
        private readonly List<Button> _botoesPresetGb = new List<Button>();
        private TextBox _txtWifiSsid;
        private TextBox _txtWifiNovaSenha;
        private CheckBox _chkWifiMostrarNova;
        private TextBox _txtLocalUsuario;
        private TextBox _txtLocalNovaSenha;
        private CheckBox _chkLocalMostrarNova;
        private TextBox _txtLocalUsuario2;
        private TextBox _txtLocalNovaSenha2;
        private CheckBox _chkLocalMostrarNova2;
        private Label _lblWifiStatusSenha;
        private bool _wifiEditandoNovaSenha;
        private bool _localEditandoNovaSenha;
        private bool _local2EditandoNovaSenha;
        private bool _focarBuscaRelatorioAoAbrir;
        private const string MascaraWifiFake = "****************";
        private Label _lblLicencaInfo;

        // Aba 3: Relatorios (Dashboard Moderno — Opcao B)
        private enum FiltroKpiRelatorio
        {
            Todos,
            Ok,
            Defeitos,
            Alertas,
            Novos
        }

        private ComboBox _cboRelatorioEscola;
        private string _ultimaEscolaAtivaRelatorio = "";
        private TextBox _txtBuscaRelatorio;
        private Button _btnLimparBusca;
        private ComboBox _cboPeriodoRelatorio;
        private ComboBox _cboOrdenacaoRelatorio;
        private CheckBox _chkBuscarTodas;
        private Button _btnModoCsv;
        private Button _btnModoConferencia;
        private Button _btnMenuXlsx;
        private ContextMenuStrip _menuXlsx;
        private ToolStripMenuItem _miVincularXlsx;
        private ToolStripMenuItem _miSincronizarCsvXlsx;
        private ToolStripMenuItem _miAbrirXlsx;
        private ToolStripMenuItem _miExportarXlsx;
        private ToolStripMenuItem _miRestaurarOrigXlsx;
        private Panel _pnlLegendaConf;
        private readonly Rectangle[] _rectLegendaSwatches = new Rectangle[4];
        private ComboBox _cboSalaConferencia;
        private Button _btnGerarOs;
        private Button _btnAbrirCsv;
        private Button _btnResumoWpp;
        private bool _modoConferenciaXlsx;
        private ResumoConferenciaXlsx _cacheConferenciaXlsx = new ResumoConferenciaXlsx();
        private DataGridView _dgvRelatorio;
        private Label _lblRelResumo;
        private Label _lblRelSelecao;
        private Button _btnAtualizarLoteXlsx;
        private Button _btnCopiarSelecao;
        private FiltroKpiRelatorio _filtroKpiAtivo = FiltroKpiRelatorio.Todos;
        private readonly Panel[] _kpiCards = new Panel[4];
        private readonly Label[] _kpiTitulos = new Label[4];
        private readonly Label[] _kpiValores = new Label[4];
        private readonly Color[] _kpiCores = new Color[]
        {
            UiTheme.NavyDeep,
            UiTheme.SuccessGreen,
            UiTheme.WarningAmber,
            UiTheme.DangerRed
        };
        private List<CsvLinha> _cacheLinhasAtual = new List<CsvLinha>();
        private List<CsvLinhaComPlanilha> _cacheLinhasTodas = new List<CsvLinhaComPlanilha>();
        private int _totalArquivosCsvRelatorio = 0;
        private bool _hardwareColetado;
        private bool _carregandoRelatorio;
        private ToolTip _ttGeral;
        private ToolTip _ttRel;
        private System.Windows.Forms.Timer _timerBuscaDebounce;
        private System.Windows.Forms.Timer _timerResetCopiar;
        private System.Windows.Forms.Timer _timerResetWpp;
        private int _colObsIdx = -1;
        private int _colProbIdx = -1;
        private int _colStatusConfIdx = -1;

        public MainForm(string pastaBase, AppConfig config, EquipamentoInfo equipInfo, int abaInicial)
            : this(pastaBase, config, equipInfo, abaInicial, false)
        {
        }

        public MainForm(string pastaBase, AppConfig config, EquipamentoInfo equipInfo, int abaInicial, bool focarBuscaRelatorio)
        {
            _pastaBase = Program.NormalizarPastaBase(pastaBase);
            _pastaInstaladores = Path.Combine(_pastaBase, "instalador");
            _pastaRelatorios = Path.Combine(_pastaBase, "relatorios");
            _config = config ?? ConfigStore.Carregar(_pastaBase);
            _hardwareColetado = (equipInfo != null);
            _equipInfo = equipInfo ?? new EquipamentoInfo();
            _focarBuscaRelatorioAoAbrir = focarBuscaRelatorio;

            InicializarJanela();
            CarregarDadosNaInterface();

            if (_hardwareColetado)
            {
                AtualizarCardHardware();
            }

            Shown += delegate(object s, EventArgs e)
            {
                if (!_hardwareColetado) IniciarColetaHardwareAsync();
                if (!_hardwareColetado && ConfigStore.UltimaLeituraFalhouPorCriptografia)
                {
                    KansaiDialog.Aviso(this,
                        "Kansai — Falha ao ler config.dat",
                        "Não foi possível descriptografar o arquivo config.dat existente (pode estar vinculado a outro pendrive ou o WMI do Windows falhou momentaneamente).\r\n\r\nPor segurança, o Kansai bloqueia sobrescritas automáticas e pedirá sua confirmação antes de gravar um novo config.dat (preservando backup com data/hora).");
                }
                if (_focarBuscaRelatorioAoAbrir && _txtBuscaRelatorio != null)
                {
                    _focarBuscaRelatorioAoAbrir = false;
                    _txtBuscaRelatorio.Clear();
                    _txtBuscaRelatorio.Focus();
                }

                // Verificacao leve e unica de nova versao no GitHub Releases (sem auto-download)
                if (!_popupUpdateExibido)
                {
                    UpdateService.VerificarSilenciosoUmaVezAsync(delegate(InfoAtualizacaoDisponivel info)
                    {
                        if (info == null || !info.Sucesso || !info.TemAtualizacao) return;
                        try
                        {
                            if (!IsDisposed && IsHandleCreated)
                            {
                                BeginInvoke((MethodInvoker)delegate()
                                {
                                    if (IsDisposed || Disposing) return;
                                    AtualizarVisualBotaoUpdateHeader(info.Versao);
                                    if (!_popupUpdateExibido)
                                    {
                                        _popupUpdateExibido = true;
                                        ExibirPopupNovaVersao(info);
                                    }
                                });
                            }
                        }
                        catch { }
                    });
                }
            };

            SelecionarAba((abaInicial >= 0 && abaInicial < _navPages.Count) ? abaInicial : 0);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { UpdateService.AtualizacaoProntaNoDisco -= _handlerUpdatePronto; } catch { }
                if (_ttGeral != null) { try { _ttGeral.Dispose(); } catch { } _ttGeral = null; }
                if (_ttRel != null) { try { _ttRel.Dispose(); } catch { } _ttRel = null; }
                if (_menuXlsx != null) { try { _menuXlsx.Dispose(); } catch { } _menuXlsx = null; }
                if (_timerBuscaDebounce != null) { try { _timerBuscaDebounce.Stop(); _timerBuscaDebounce.Dispose(); } catch { } _timerBuscaDebounce = null; }
                if (_timerResetCopiar != null) { try { _timerResetCopiar.Stop(); _timerResetCopiar.Dispose(); } catch { } _timerResetCopiar = null; }
                if (_timerResetWpp != null) { try { _timerResetWpp.Stop(); _timerResetWpp.Dispose(); } catch { } _timerResetWpp = null; }
                if (_dgvRelatorio != null)
                {
                    DataTable dtAnt = _dgvRelatorio.DataSource as DataTable;
                    _dgvRelatorio.DataSource = null;
                    if (dtAnt != null) { try { dtAnt.Dispose(); } catch { } }
                }
            }
            base.Dispose(disposing);
        }

        private void InicializarJanela()
        {
            Text = "Kansai — Configuração & Atendimento";
            Size = new Size(816, 724);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9f);
            BackColor = UiTheme.BgCanvas;
            UiTheme.AplicarIcone(this);
            _ttGeral = new ToolTip { AutoPopDelay = 12000, InitialDelay = 450, ReshowDelay = 150, ShowAlways = true };
            KeyPreview = true;
            KeyDown += MainForm_KeyDown;
            FormClosing += MainForm_FormClosing;

            // Cabecalho elegante limpo (sem 100% fixo — a barra animada Kansai aparece somente durante execucao real!)
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 68;
            header.BackColor = UiTheme.NavyDeep;
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(18, 13, 42, 42));
            };

            Label lblBrand = new Label();
            lblBrand.UseMnemonic = false;
            lblBrand.Text = "Kansai";
            lblBrand.ForeColor = Color.White;
            lblBrand.Font = new Font("Segoe UI", 16f, FontStyle.Bold);
            lblBrand.SetBounds(72, 10, 120, 28);
            header.Controls.Add(lblBrand);

            _lblVerHeader = new Label();
            _lblVerHeader.UseMnemonic = false;
            _lblVerHeader.Text = FormatarTextoVersaoHeader(UpdateService.VersaoPendenteDetectada);
            _lblVerHeader.ForeColor = string.IsNullOrEmpty(UpdateService.VersaoPendenteDetectada) ? UiTheme.AccentCyan : Color.FromArgb(110, 231, 183);
            _lblVerHeader.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _lblVerHeader.SetBounds(194, 18, 390, 18);
            header.Controls.Add(_lblVerHeader);

            _handlerUpdatePronto = delegate(string novaVer)
            {
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            if (IsDisposed || Disposing) return;
                            _lblVerHeader.Text = FormatarTextoVersaoHeader(novaVer);
                            _lblVerHeader.ForeColor = Color.FromArgb(110, 231, 183);
                        });
                    }
                }
                catch { }
            };
            UpdateService.AtualizacaoProntaNoDisco += _handlerUpdatePronto;

            Label lblSub = new Label();
            lblSub.UseMnemonic = false;
            lblSub.Text = "Inventário portátil, limpeza inteligente, Wi-Fi e manutenção de campo";
            lblSub.ForeColor = Color.FromArgb(196, 214, 240);
            lblSub.Font = new Font("Segoe UI", 8.8f);
            lblSub.SetBounds(74, 40, 510, 18);
            header.Controls.Add(lblSub);

            _btnAtualizarHeader = new Button();
            _btnAtualizarHeader.Text = "Atualizar";
            _btnAtualizarHeader.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            _btnAtualizarHeader.BackColor = Color.FromArgb(28, 52, 92);
            _btnAtualizarHeader.ForeColor = Color.FromArgb(203, 213, 225);
            _btnAtualizarHeader.FlatStyle = FlatStyle.Flat;
            _btnAtualizarHeader.FlatAppearance.BorderColor = Color.FromArgb(71, 85, 105);
            _btnAtualizarHeader.Cursor = Cursors.Hand;
            _btnAtualizarHeader.SetBounds(596, 19, 94, 28);
            _btnAtualizarHeader.Click += delegate { VerificarAtualizacaoManual(); };
            _ttGeral.SetToolTip(_btnAtualizarHeader, "Verificar se existe uma nova versão oficial no GitHub Releases.");
            header.Controls.Add(_btnAtualizarHeader);
            _btnAtualizarHeader.BringToFront();
            if (!string.IsNullOrEmpty(UpdateService.VersaoPendenteDetectada))
                AtualizarVisualBotaoUpdateHeader(UpdateService.VersaoPendenteDetectada);

            Button btnAjuda = new Button();
            btnAjuda.Text = "? Ajuda";
            btnAjuda.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnAjuda.BackColor = Color.FromArgb(28, 52, 92);
            btnAjuda.ForeColor = Color.White;
            btnAjuda.FlatStyle = FlatStyle.Flat;
            btnAjuda.FlatAppearance.BorderColor = UiTheme.AccentCyan;
            btnAjuda.Cursor = Cursors.Hand;
            btnAjuda.SetBounds(698, 19, 86, 28);
            btnAjuda.Click += delegate { AbrirAjudaContextual(); };
            _ttGeral.SetToolTip(btnAjuda, "Abrir Central de Ajuda interativa com demonstração animada (F1).");
            header.Controls.Add(btnAjuda);

            // Barra de navegacao moderna
            Panel navBar = new Panel();
            navBar.Dock = DockStyle.Top;
            navBar.Height = 42;
            navBar.BackColor = Color.White;
            navBar.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(UiTheme.CardBorder, 1f))
                {
                    pe.Graphics.DrawLine(p, 0, navBar.Height - 1, navBar.Width, navBar.Height - 1);
                }
            };

            string[] nomesAbas = new string[] { "Painel", "Escolas", "Configurações", "Relatórios" };
            int nx = 16;
            for (int i = 0; i < nomesAbas.Length; i++)
            {
                int idx = i;
                Button bNav = new Button();
                bNav.Text = nomesAbas[i];
                bNav.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                bNav.FlatStyle = FlatStyle.Flat;
                bNav.FlatAppearance.BorderSize = 0;
                bNav.FlatAppearance.MouseOverBackColor = UiTheme.SoftBlueBg;
                bNav.BackColor = Color.White;
                bNav.ForeColor = UiTheme.TextMuted;
                bNav.SetBounds(nx, 0, 128, 39);
                bNav.Click += delegate(object s, EventArgs e) { SelecionarAba(idx); };
                navBar.Controls.Add(bNav);
                _navButtons.Add(bNav);
                nx += 132;
            }

            _navUnderline = new Panel();
            _navUnderline.BackColor = UiTheme.AccentBlue;
            _navUnderline.SetBounds(16, 39, 128, 3);
            navBar.Controls.Add(_navUnderline);
            _navUnderline.BringToFront();

            // Area de conteudo das paginas
            Panel contentHost = new Panel();
            contentHost.Dock = DockStyle.Fill;
            contentHost.BackColor = UiTheme.BgCanvas;

            Panel pPainel = CriarPaginaBase();
            Panel pEscolas = CriarPaginaBase();
            Panel pConfig = CriarPaginaBase();
            Panel pRel = CriarPaginaBase();

            ConstruirAbaPainel(pPainel);
            ConstruirAbaEscolas(pEscolas);
            ConstruirAbaConfiguracoes(pConfig);
            ConstruirAbaRelatorios(pRel);

            _navPages.Add(pPainel);
            _navPages.Add(pEscolas);
            _navPages.Add(pConfig);
            _navPages.Add(pRel);

            for (int i = 0; i < _navPages.Count; i++)
                contentHost.Controls.Add(_navPages[i]);

            Panel footer = SupportForm.CriarRodapeApoio(this, "Kansai v" + UpdateConfig.VersaoAtual + " — Ferramenta independente de suporte em campo");

            Controls.Add(contentHost);
            Controls.Add(footer);
            Controls.Add(navBar);
            Controls.Add(header);
        }

        private Panel CriarBannerExpiracaoLicenca()
        {
            return null;
        }

        private static string FormatarTextoVersaoHeader(string versaoPendente)
        {
            if (!string.IsNullOrWhiteSpace(versaoPendente))
                return string.Format("v{0}  •  v{1} pronta (atualiza ao fechar)", UpdateConfig.VersaoAtual, versaoPendente);
            return "v" + UpdateConfig.VersaoAtual;
        }

        private Panel CriarPaginaBase()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.BackColor = UiTheme.BgCanvas;
            p.Visible = false;
            return p;
        }

        private void SelecionarAba(int idx)
        {
            if (idx < 0 || idx >= _navPages.Count) return;
            if (_abaAtual >= 0 && idx != _abaAtual)
            {
                if (!VerificarAlteracoesNaoSalvas(_abaAtual, false))
                    return;
            }
            _abaAtual = idx;
            for (int i = 0; i < _navPages.Count; i++)
            {
                bool ativa = (i == idx);
                _navPages[i].Visible = ativa;
                _navButtons[i].ForeColor = ativa ? UiTheme.AccentBlue : UiTheme.TextMuted;
            }
            _navUnderline.Left = _navButtons[idx].Left;
            _navUnderline.Width = _navButtons[idx].Width;

            if (idx == 3) AtualizarAbaRelatorios();
        }

        private void MainForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                AbrirAjudaContextual();
            }
        }

        private void AbrirAjudaContextual()
        {
            TopicoAjudaKansai topico = TopicoAjudaKansai.Atendimento;
            if (_abaAtual == 1 || _abaAtual == 2) topico = TopicoAjudaKansai.EscolasEConfig;
            else if (_abaAtual == 3) topico = TopicoAjudaKansai.RelatoriosXlsx;
            using (HelpGuideForm h = new HelpGuideForm(topico))
                h.ShowDialog(this);
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (_ignorandoFechamento) return;
            if (!VerificarAlteracoesNaoSalvas(-1, true))
            {
                e.Cancel = true;
            }
        }

        public bool TemAlteracaoNaoSalvaPainel()
        {
            if (_config == null || _cboEscolaAtiva == null) return false;
            EscolaConfig sel = _cboEscolaAtiva.SelectedItem as EscolaConfig;
            string chaveTela = sel != null ? (sel.Chave ?? "").Trim() : "";
            string chaveSalva = (_config.EscolaAtiva ?? "").Trim();
            if (!string.Equals(chaveTela, chaveSalva, StringComparison.OrdinalIgnoreCase)) return true;
            if (ObterModoSelecionadoNaTela() != _config.ObterModoLimpeza()) return true;
            if (_chkInstalarBm.Checked != _config.InstalarBlueMonitorPadrao) return true;
            if (_chkRemoverPerfis.Checked != _config.RemoverPerfisPadrao) return true;
            if (_chkForcarWifi.Checked != _config.ForcarWifiPadrao) return true;
            if (_chkTentarLocalAuto.Checked != _config.TentarContaLocalAuto) return true;
            if (_chkEjetarPendrive.Checked != _config.EjetarPendriveAuto) return true;
            if (_chkTarefaSemanal.Checked != _config.InstalarTarefaSemanal) return true;
            if (_chkDesativarWidgets.Checked != _config.DesativarWidgetsPadrao) return true;
            if (_chkDesativarCopilot.Checked != _config.DesativarCopilotPadrao) return true;
            if (_chkLimparEmmcSec.Checked != _config.LimparEmmcSecundarioPadrao) return true;
            if (_chkModoSoInventario != null && _chkModoSoInventario.Checked != _config.ModoSomenteInventario) return true;
            return false;
        }

        public bool TemAlteracaoNaoSalvaEscolas()
        {
            if (_txtChave == null) return false;
            string ch = (_txtChave.Text ?? "").Trim();
            string nm = (_txtNomeCompleto.Text ?? "").Trim();
            string em = (_txtEmail.Text ?? "").Trim();
            bool senhaAlterada = false;
            if (_escolaEmEdicao != null)
            {
                senhaAlterada = _escolaEditandoNovaSenha && !string.IsNullOrEmpty(_txtSenha.Text);
            }
            else
            {
                senhaAlterada = !string.IsNullOrEmpty(_txtSenha.Text);
            }
            return !string.Equals(ch, _escolaBaseChave ?? "", StringComparison.Ordinal)
                || !string.Equals(nm, _escolaBaseNome ?? "", StringComparison.Ordinal)
                || !string.Equals(em, _escolaBaseEmail ?? "", StringComparison.Ordinal)
                || senhaAlterada;
        }

        public bool TemAlteracaoNaoSalvaConfig()
        {
            if (_config == null || _txtNomeInstalador == null) return false;
            string instTela = _instManualUi ? (_txtNomeInstalador.Text ?? "").Trim() : (string.IsNullOrWhiteSpace(_txtNomeInstalador.Text) ? "Verificador.exe" : _txtNomeInstalador.Text.Trim());
            string instSalvo = _config.InstaladorManual ? (_config.NomeInstalador ?? "").Trim() : (string.IsNullOrWhiteSpace(_config.NomeInstalador) ? "Verificador.exe" : _config.NomeInstalador.Trim());
            if (!string.Equals(instTela, instSalvo, StringComparison.Ordinal)) return true;
            if (_instManualUi != _config.InstaladorManual) return true;

            double espTela = _espacoMinSelecionadoGb;
            if (_txtEspacoMinGb != null)
            {
                string raw = (_txtEspacoMinGb.Text ?? "").Trim().Replace("GB", "").Replace("gb", "").Trim().Replace(',', '.');
                double parsed;
                if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out parsed) && parsed >= 0.5 && parsed <= 100.0)
                    espTela = Math.Max(0.5, Math.Min(100.0, Math.Round(parsed * 2.0) / 2.0));
            }
            if (Math.Abs(espTela - _config.EspacoMinimoGb) >= 0.01) return true;

            string ssidTela = (_txtWifiSsid.Text ?? "").Trim();
            if (string.IsNullOrEmpty(ssidTela)) ssidTela = WifiService.SsidPadrao;
            if (!string.Equals(ssidTela, WifiService.ObterSsidEfetivo(_config), StringComparison.Ordinal)) return true;
            if (_wifiEditandoNovaSenha && !string.IsNullOrEmpty(_txtWifiNovaSenha.Text)) return true;

            string usrTela = (_txtLocalUsuario.Text ?? "").Trim();
            if (string.IsNullOrEmpty(usrTela)) usrTela = LocalAdminService.UsuarioPadrao;
            if (!string.Equals(usrTela, LocalAdminService.ObterUsuarioEfetivo(_config), StringComparison.Ordinal)) return true;
            if (_localEditandoNovaSenha && !string.IsNullOrEmpty(_txtLocalNovaSenha.Text)) return true;

            if (_txtLocalUsuario2 != null)
            {
                string usr2Tela = (_txtLocalUsuario2.Text ?? "").Trim();
                if (string.IsNullOrEmpty(usr2Tela)) usr2Tela = LocalAdminService.UsuarioPadrao2;
                if (!string.Equals(usr2Tela, LocalAdminService.ObterUsuario2Efetivo(_config), StringComparison.Ordinal)) return true;
                if (_local2EditandoNovaSenha && !string.IsNullOrEmpty(_txtLocalNovaSenha2.Text)) return true;
            }

            return false;
        }

        private void AtualizarStatusBarrasSalvar()
        {
            if (_lblStatusSalvoPainel != null)
            {
                bool dp = TemAlteracaoNaoSalvaPainel();
                _lblStatusSalvoPainel.Text = dp
                    ? "● Alterações pendentes no Painel — clique em Salvar Alterações para aplicar."
                    : "● Padrão salvo em config.dat (usado automaticamente nos próximos notebooks).";
                _lblStatusSalvoPainel.ForeColor = dp ? UiTheme.WarningAmber : UiTheme.SuccessGreen;
            }
            if (_lblStatusSalvoEscola != null)
            {
                bool de = TemAlteracaoNaoSalvaEscolas();
                _lblStatusSalvoEscola.Text = de
                    ? "● Alterações pendentes no formulário — clique em Salvar Escola para gravar."
                    : "● Cadastro de escolas sincronizado e criptografado em config.dat.";
                _lblStatusSalvoEscola.ForeColor = de ? UiTheme.WarningAmber : UiTheme.SuccessGreen;
            }
            if (_lblStatusSalvoConfig != null)
            {
                bool dc = TemAlteracaoNaoSalvaConfig();
                _lblStatusSalvoConfig.Text = dc
                    ? "● Alterações pendentes em Configurações — clique em Salvar Configurações."
                    : "● Configurações gerais criptografadas e sincronizadas em config.dat.";
                _lblStatusSalvoConfig.ForeColor = dc ? UiTheme.WarningAmber : UiTheme.SuccessGreen;
            }
        }

        private Panel CriarBarraSalvarPadrao(string textoBotao, EventHandler onSalvar, out Label lblStatus)
        {
            Panel barra = new Panel();
            barra.BackColor = Color.White;
            barra.SetBounds(16, 472, 768, 52);
            barra.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(UiTheme.CardBorder, 1f))
                    pe.Graphics.DrawRectangle(p, 0, 0, barra.Width - 1, barra.Height - 1);
            };

            lblStatus = new Label();
            lblStatus.UseMnemonic = false;
            lblStatus.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            lblStatus.ForeColor = UiTheme.SuccessGreen;
            lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            lblStatus.SetBounds(16, 8, 540, 36);
            barra.Controls.Add(lblStatus);

            Button btnSalvar = new Button();
            btnSalvar.Text = textoBotao;
            btnSalvar.BackColor = UiTheme.SuccessGreen;
            btnSalvar.ForeColor = Color.White;
            btnSalvar.FlatStyle = FlatStyle.Flat;
            btnSalvar.FlatAppearance.BorderSize = 0;
            btnSalvar.Font = new Font("Segoe UI", 9.3f, FontStyle.Bold);
            btnSalvar.Cursor = Cursors.Hand;
            btnSalvar.SetBounds(568, 8, 186, 36);
            btnSalvar.Click += onSalvar;
            barra.Controls.Add(btnSalvar);

            return barra;
        }

        private bool VerificarAlteracoesNaoSalvas(int abaEspecifica, bool aoFechar)
        {
            bool chkPainel = (abaEspecifica == 0 || abaEspecifica < 0) && TemAlteracaoNaoSalvaPainel();
            bool chkEscola = (abaEspecifica == 1 || abaEspecifica < 0) && TemAlteracaoNaoSalvaEscolas();
            bool chkConfig = (abaEspecifica == 2 || abaEspecifica < 0) && TemAlteracaoNaoSalvaConfig();
            if (!chkPainel && !chkEscola && !chkConfig) return true;

            List<string> nomesAbas = new List<string>();
            if (chkPainel) nomesAbas.Add("Painel");
            if (chkEscola) nomesAbas.Add("Escolas");
            if (chkConfig) nomesAbas.Add("Configurações");

            string acaoTexto = aoFechar ? "fechar o Kansai" : "trocar de guia";
            string msg = string.Format(
                "Você modificou dados na aba {0} que ainda não foram salvos.\r\n" +
                "Escolha o que deseja fazer antes de {1}:",
                string.Join(", ", nomesAbas.ToArray()),
                acaoTexto);

            DialogResult dr = KansaiDialog.ConfirmarAlteracoesNaoSalvas(this, "Kansai — Salvar alterações antes de sair?", msg);
            if (dr == DialogResult.Cancel) return false;

            if (dr == DialogResult.Yes)
            {
                if (chkPainel && !SalvarPainelInterno(false)) return false;
                if (chkEscola && !SalvarEscolaInterno(false)) return false;
                if (chkConfig && !SalvarConfigInterno(false)) return false;
                return true;
            }

            // Descartar alteracoes
            CarregarDadosNaInterface();
            if (chkEscola) LimparCamposEscola();
            AtualizarStatusBarrasSalvar();
            return true;
        }

        private void ConstruirAbaPainel(Panel page)
        {
            // Bloco 1: Destaque exclusivo para ESCOLA ATIVA
            Panel cardEscola = new Panel();
            cardEscola.BackColor = UiTheme.SoftBlueBg;
            cardEscola.SetBounds(16, 8, 768, 72);
            cardEscola.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(Color.FromArgb(164, 194, 240), 1f))
                    pe.Graphics.DrawRectangle(p, 0, 0, cardEscola.Width - 1, cardEscola.Height - 1);
                using (SolidBrush br = new SolidBrush(UiTheme.AccentBlue))
                    pe.Graphics.FillRectangle(br, 0, 0, 6, cardEscola.Height);
            };

            Label badgeEscola = new Label();
            badgeEscola.Text = "ESCOLA ATIVA";
            badgeEscola.TextAlign = ContentAlignment.MiddleCenter;
            badgeEscola.Font = new Font("Segoe UI", 7.5f, FontStyle.Bold);
            badgeEscola.BackColor = UiTheme.NavyDeep;
            badgeEscola.ForeColor = Color.White;
            badgeEscola.SetBounds(18, 9, 96, 18);
            cardEscola.Controls.Add(badgeEscola);

            Label lblHintEscola = CriarLabelInfo("Escola selecionada para o atendimento e gravação do CSV", 122, 9, 460);
            lblHintEscola.Font = new Font("Segoe UI", 8.2f);
            lblHintEscola.ForeColor = UiTheme.NavyMid;
            cardEscola.Controls.Add(lblHintEscola);

            _cboEscolaAtiva = new ComboBox();
            _cboEscolaAtiva.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboEscolaAtiva.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            _cboEscolaAtiva.ForeColor = UiTheme.NavyDeep;
            _cboEscolaAtiva.BackColor = Color.White;
            _cboEscolaAtiva.SetBounds(18, 34, 556, 28);
            _cboEscolaAtiva.SelectedIndexChanged += delegate(object s, EventArgs e)
            {
                if (!_carregandoUi) _ultimaEscolaAtivaRelatorio = "";
                MarcarAlteracaoPendente();
            };
            cardEscola.Controls.Add(_cboEscolaAtiva);

            Button btnNovaEsc = new Button();
            btnNovaEsc.Text = "Gerenciar Escolas...";
            btnNovaEsc.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnNovaEsc.BackColor = UiTheme.NavyDeep;
            btnNovaEsc.ForeColor = Color.White;
            btnNovaEsc.FlatStyle = FlatStyle.Flat;
            btnNovaEsc.FlatAppearance.BorderSize = 0;
            btnNovaEsc.Cursor = Cursors.Hand;
            btnNovaEsc.SetBounds(586, 33, 166, 30);
            btnNovaEsc.Click += delegate(object s, EventArgs e) { SelecionarAba(1); };
            cardEscola.Controls.Add(btnNovaEsc);
            page.Controls.Add(cardEscola);

            // Barra compacta de telemetria do equipamento
            Panel cardHw = UiTheme.CriarCard(16, 86, 768, 44, "");

            _lblHost = CriarLabelInfo("PC: " + Environment.MachineName, 14, 4, 232);
            _lblHost.Height = 18;
            _lblHost.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            _lblSerial = CriarLabelInfo("S/N: lendo...", 252, 4, 250);
            _lblSerial.Height = 18;
            _lblSerial.Font = new Font("Segoe UI", 8.3f);
            _lblPendriveStatus = CriarLabelInfo("Origem: verificando...", 508, 4, 246);
            _lblPendriveStatus.Height = 18;
            _lblPendriveStatus.Font = new Font("Segoe UI", 8.3f);
            _lblArm = CriarLabelInfo("Armazenamento: lendo...", 14, 23, 232);
            _lblArm.Height = 18;
            _lblArm.Font = new Font("Segoe UI", 8.3f);
            _lblEspaco = CriarLabelInfo("Espaço livre C:\\: lendo...", 252, 23, 502);
            _lblEspaco.Height = 18;
            _lblEspaco.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);

            cardHw.Controls.AddRange(new Control[] { _lblHost, _lblSerial, _lblPendriveStatus, _lblArm, _lblEspaco });
            page.Controls.Add(cardHw);

            // Card 2: Padrao de Execucao + Calculadora de Tempo Medio
            Panel cardModo = UiTheme.CriarCard(16, 136, 768, 278, "Padrão de Execução em Campo (fica salvo para os próximos notebooks)");

            _radLimpezaAuto = new RadioButton();
            _radLimpezaAuto.Text = "Limpeza automática (somente se C:\\ < 4 GB livres)";
            _radLimpezaAuto.Font = new Font("Segoe UI", 9f);
            _radLimpezaAuto.SetBounds(16, 38, 430, 20);
            _radLimpezaAuto.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_radLimpezaAuto, "Só executa a limpeza de disco se o espaço livre em C:\\ estiver abaixo do limite definido em Configurações.");
            cardModo.Controls.Add(_radLimpezaAuto);

            _radLimpezaForcar = new RadioButton();
            _radLimpezaForcar.Text = "Forçar limpeza completa sempre";
            _radLimpezaForcar.Font = new Font("Segoe UI", 9f);
            _radLimpezaForcar.SetBounds(458, 38, 294, 20);
            _radLimpezaForcar.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_radLimpezaForcar, "Executa limpeza completa (arquivos temporários e cache) em todos os equipamentos atendidos, mesmo com espaço livre.");
            cardModo.Controls.Add(_radLimpezaForcar);

            _radLimpezaNao = new RadioButton();
            _radLimpezaNao.Text = "Não fazer limpeza agora (apenas instalador / Wi-Fi)";
            _radLimpezaNao.Font = new Font("Segoe UI", 9f);
            _radLimpezaNao.SetBounds(16, 61, 430, 20);
            _radLimpezaNao.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_radLimpezaNao, "Pula a limpeza de disco para acelerar o atendimento, mantendo apenas instalador, Wi-Fi e inventário.");
            cardModo.Controls.Add(_radLimpezaNao);

            Panel sep1 = new Panel();
            sep1.BackColor = Color.FromArgb(232, 238, 246);
            sep1.SetBounds(16, 86, 736, 1);
            cardModo.Controls.Add(sep1);

            _chkInstalarBm = new CheckBox();
            _chkInstalarBm.Text = "Copiar e executar instalador (Verificador.exe)";
            _chkInstalarBm.Font = new Font("Segoe UI", 9f);
            _chkInstalarBm.SetBounds(16, 92, 372, 22);
            _chkInstalarBm.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkInstalarBm, "Copia o programa configurado (.exe ou .msi) para a Área de Trabalho e inicia automaticamente.");
            cardModo.Controls.Add(_chkInstalarBm);

            _chkEjetarPendrive = new CheckBox();
            _chkEjetarPendrive.Text = "Ejetar pendrive automaticamente";
            _chkEjetarPendrive.Font = new Font("Segoe UI", 9f);
            _chkEjetarPendrive.SetBounds(398, 92, 354, 22);
            _chkEjetarPendrive.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkEjetarPendrive, "Após copiar os arquivos necessários e salvar o CSV, tenta remover o pendrive com segurança (com novas tentativas automáticas).");
            cardModo.Controls.Add(_chkEjetarPendrive);

            _chkRemoverPerfis = new CheckBox();
            _chkRemoverPerfis.Text = "Remover perfis de alunos não-admin na limpeza";
            _chkRemoverPerfis.Font = new Font("Segoe UI", 9f);
            _chkRemoverPerfis.SetBounds(16, 115, 372, 22);
            _chkRemoverPerfis.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkRemoverPerfis, "Durante a limpeza, exclui perfis antigos de contas não-administrativas (preservando contas admin e o usuário atual).");
            cardModo.Controls.Add(_chkRemoverPerfis);

            _chkTarefaSemanal = new CheckBox();
            _chkTarefaSemanal.Text = "Tarefa semanal removida (somente execução manual)";
            _chkTarefaSemanal.Font = new Font("Segoe UI", 8.4f);
            _chkTarefaSemanal.ForeColor = UiTheme.TextMuted;
            _chkTarefaSemanal.Enabled = false;
            _chkTarefaSemanal.Checked = false;
            _chkTarefaSemanal.SetBounds(398, 115, 354, 22);
            _ttGeral.SetToolTip(_chkTarefaSemanal, "Removida a pedido para manter o Kansai mais leve e sem persistência automática no sistema.");
            cardModo.Controls.Add(_chkTarefaSemanal);

            _chkForcarWifi = new CheckBox();
            _chkForcarWifi.Text = "Forçar Wi-Fi (SEDUC-MAQ) e limpar redes";
            _chkForcarWifi.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _chkForcarWifi.ForeColor = UiTheme.NavyDeep;
            _chkForcarWifi.SetBounds(16, 138, 372, 22);
            _chkForcarWifi.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkForcarWifi, "Remove perfis Wi-Fi antigos e conecta automaticamente na rede configurada na aba Configurações.");
            cardModo.Controls.Add(_chkForcarWifi);

            _chkTentarLocalAuto = new CheckBox();
            _chkTentarLocalAuto.Text = "Tentar conta local automática (.\\suporte)";
            _chkTentarLocalAuto.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _chkTentarLocalAuto.ForeColor = UiTheme.NavyDeep;
            _chkTentarLocalAuto.SetBounds(398, 138, 354, 22);
            _chkTentarLocalAuto.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkTentarLocalAuto, "Tenta elevar usando a conta local criptografada no config.dat antes de pedir outro usuário/senha.");
            cardModo.Controls.Add(_chkTentarLocalAuto);

            _chkDesativarWidgets = new CheckBox();
            _chkDesativarWidgets.Text = "Desativar Widgets do Windows (todos usuários)";
            _chkDesativarWidgets.Font = new Font("Segoe UI", 9f);
            _chkDesativarWidgets.ForeColor = UiTheme.TextPrimary;
            _chkDesativarWidgets.SetBounds(16, 161, 372, 22);
            _chkDesativarWidgets.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkDesativarWidgets, "Desativa os Widgets da barra de tarefas via política do Windows para economizar RAM e CPU.");
            cardModo.Controls.Add(_chkDesativarWidgets);

            _chkDesativarCopilot = new CheckBox();
            _chkDesativarCopilot.Text = "Desativar Copilot do Windows (todos usuários)";
            _chkDesativarCopilot.Font = new Font("Segoe UI", 9f);
            _chkDesativarCopilot.ForeColor = UiTheme.TextPrimary;
            _chkDesativarCopilot.SetBounds(398, 161, 354, 22);
            _chkDesativarCopilot.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkDesativarCopilot, "Desativa o botão e recurso Copilot do Windows via política local.");
            cardModo.Controls.Add(_chkDesativarCopilot);

            _chkLimparEmmcSec = new CheckBox();
            _chkLimparEmmcSec.Text = "Alertar se eMMC secundário tiver dados (limpeza manual)";
            _chkLimparEmmcSec.Font = new Font("Segoe UI", 8.6f, FontStyle.Bold);
            _chkLimparEmmcSec.ForeColor = Color.FromArgb(146, 64, 14);
            _chkLimparEmmcSec.SetBounds(16, 185, 514, 22);
            _chkLimparEmmcSec.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkLimparEmmcSec, "Em modelos com SSD + eMMC (ex.: N1110): apenas detecta e alerta sem formatar automaticamente. Se precisar limpar o eMMC, use Ferramentas de Campo -> Gerenciamento de Disco.");
            cardModo.Controls.Add(_chkLimparEmmcSec);

            _chkModoSoInventario = new CheckBox();
            _chkModoSoInventario.Text = "Modo Só Inventário (1 clique)";
            _chkModoSoInventario.Font = new Font("Segoe UI", 8.6f, FontStyle.Bold);
            _chkModoSoInventario.ForeColor = UiTheme.AccentBlue;
            _chkModoSoInventario.SetBounds(538, 185, 214, 22);
            _chkModoSoInventario.CheckedChanged += delegate(object s, EventArgs e) { AoAlterarOpcaoPainel(); };
            _ttGeral.SetToolTip(_chkModoSoInventario, "Salva no pendrive: quando marcado, até 'Iniciar Atendimento' grava apenas CSV + .xlsx (+ ejeção USB) sem limpeza, Wi-Fi ou instalador.");
            cardModo.Controls.Add(_chkModoSoInventario);

            // Faixa elegante de Tempo Medio Estimado
            Panel cardTempo = new Panel();
            cardTempo.BackColor = UiTheme.SoftBlueBg;
            cardTempo.SetBounds(16, 214, 736, 48);
            cardTempo.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen p = new Pen(Color.FromArgb(182, 206, 244), 1f))
                    pe.Graphics.DrawRectangle(p, 0, 0, cardTempo.Width - 1, cardTempo.Height - 1);
            };

            _lblTempoResumo = new Label();
            _lblTempoResumo.Text = "Tempo médio estimado: calculando...";
            _lblTempoResumo.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _lblTempoResumo.ForeColor = UiTheme.NavyDeep;
            _lblTempoResumo.SetBounds(12, 6, 712, 18);
            cardTempo.Controls.Add(_lblTempoResumo);

            _lblTempoDetalhe = new Label();
            _lblTempoDetalhe.Text = "Estimativa apenas do Kansai (sem contar a execução do Verificador.exe).";
            _lblTempoDetalhe.Font = new Font("Segoe UI", 8f);
            _lblTempoDetalhe.ForeColor = UiTheme.TextMuted;
            _lblTempoDetalhe.SetBounds(12, 26, 712, 16);
            cardTempo.Controls.Add(_lblTempoDetalhe);
            cardModo.Controls.Add(cardTempo);

            page.Controls.Add(cardModo);

            // Botoes principais de acao em campo
            Button btnIniciar = new Button();
            btnIniciar.Text = "Iniciar Atendimento (OK / F / T / W / D / I / X)";
            btnIniciar.BackColor = UiTheme.AccentBlue;
            btnIniciar.ForeColor = Color.White;
            btnIniciar.FlatStyle = FlatStyle.Flat;
            btnIniciar.FlatAppearance.BorderSize = 0;
            btnIniciar.Font = new Font("Segoe UI", 9.8f, FontStyle.Bold);
            btnIniciar.Cursor = Cursors.Hand;
            btnIniciar.SetBounds(16, 422, 396, 42);
            btnIniciar.Click += BtnIniciarAtendimento_Click;
            _ttGeral.SetToolTip(btnIniciar, "Inicia o atendimento completo deste notebook: grava CSV + .xlsx e executa as opções marcadas acima (ou apenas inventário se 'Modo Só Inventário' estiver ativo).");
            page.Controls.Add(btnIniciar);

            Button btnApenasCsv = new Button();
            btnApenasCsv.Text = "Apenas Cadastrar";
            btnApenasCsv.Font = new Font("Segoe UI", 8.8f, FontStyle.Bold);
            btnApenasCsv.BackColor = Color.White;
            btnApenasCsv.ForeColor = UiTheme.TextPrimary;
            btnApenasCsv.FlatStyle = FlatStyle.Flat;
            btnApenasCsv.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnApenasCsv.Cursor = Cursors.Hand;
            btnApenasCsv.SetBounds(420, 422, 134, 42);
            btnApenasCsv.Click += BtnApenasCsv_Click;
            _ttGeral.SetToolTip(btnApenasCsv, "Ação pontual: abre a tela de verificação apenas para cadastrar ESTE equipamento no CSV + .xlsx (sem limpeza, Wi-Fi, instalador ou UAC).");
            page.Controls.Add(btnApenasCsv);

            Button btnFerramentas = new Button();
            btnFerramentas.Text = "Ferramentas (Backup / Rede)";
            btnFerramentas.Font = new Font("Segoe UI", 9.1f, FontStyle.Bold);
            btnFerramentas.BackColor = UiTheme.NavyDeep;
            btnFerramentas.ForeColor = Color.White;
            btnFerramentas.FlatStyle = FlatStyle.Flat;
            btnFerramentas.FlatAppearance.BorderSize = 0;
            btnFerramentas.Cursor = Cursors.Hand;
            btnFerramentas.SetBounds(562, 422, 222, 42);
            btnFerramentas.Click += delegate(object s, EventArgs e)
            {
                using (FieldToolsForm ft = new FieldToolsForm(_pastaRelatorios, ObterChaveEscolaAtivaAtual()))
                    ft.ShowDialog(this);
            };
            _ttGeral.SetToolTip(btnFerramentas, "Backup/restauração assistida (sem senhas do navegador), limpeza de Spooler/impressoras e diagnóstico simples de rede/Windows.");
            page.Controls.Add(btnFerramentas);

            // Barra fixa unificada de Salvar (Verde Esmeralda, mesma posicao em todas as abas)
            Panel barraSalvar = CriarBarraSalvarPadrao("Salvar Alterações", BtnSalvarPadraoPainel_Click, out _lblStatusSalvoPainel);
            page.Controls.Add(barraSalvar);
        }

        private void ConstruirAbaEscolas(Panel page)
        {
            Panel cardLista = UiTheme.CriarCard(16, 8, 768, 238, "Escolas Cadastradas (criptografadas em config.dat)");

            _lvEscolas = new ListView();
            _lvEscolas.View = View.Details;
            _lvEscolas.FullRowSelect = true;
            _lvEscolas.GridLines = true;
            _lvEscolas.BorderStyle = BorderStyle.FixedSingle;
            _lvEscolas.SetBounds(16, 42, 736, 182);
            _lvEscolas.Columns.Add("Apelido (Nome CSV)", 140);
            _lvEscolas.Columns.Add("Nome Completo", 252);
            _lvEscolas.Columns.Add("E-mail / Usuário Admin", 262);
            _lvEscolas.Columns.Add("Senha", 72);
            _lvEscolas.SelectedIndexChanged += LvEscolas_SelectedIndexChanged;
            cardLista.Controls.Add(_lvEscolas);
            page.Controls.Add(cardLista);

            Panel cardForm = UiTheme.CriarCard(16, 254, 768, 210, "Adicionar / Editar Escola");

            cardForm.Controls.Add(CriarLabelInfo("Como chamar (Apelido / nome do CSV):", 16, 40, 230));
            _txtChave = new TextBox();
            _txtChave.Font = new Font("Segoe UI", 9.5f);
            _txtChave.SetBounds(16, 62, 224, 24);
            _txtChave.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardForm.Controls.Add(_txtChave);

            cardForm.Controls.Add(CriarLabelInfo("Nome Completo da Escola:", 256, 40, 230));
            _txtNomeCompleto = new TextBox();
            _txtNomeCompleto.Font = new Font("Segoe UI", 9.5f);
            _txtNomeCompleto.SetBounds(256, 62, 496, 24);
            _txtNomeCompleto.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardForm.Controls.Add(_txtNomeCompleto);

            cardForm.Controls.Add(CriarLabelInfo("E-mail / Usuário Administrador:", 16, 94, 260));
            _txtEmail = new TextBox();
            _txtEmail.Font = new Font("Segoe UI", 9.5f);
            _txtEmail.SetBounds(16, 116, 384, 24);
            _txtEmail.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardForm.Controls.Add(_txtEmail);

            cardForm.Controls.Add(CriarLabelInfo("Senha do Administrador:", 416, 94, 200));
            _txtSenha = new TextBox();
            _txtSenha.Font = new Font("Segoe UI", 9.5f);
            _txtSenha.UseSystemPasswordChar = true;
            _txtSenha.SetBounds(416, 116, 336, 24);
            _txtSenha.Enter += delegate(object s, EventArgs e)
            {
                if (_escolaEmEdicao != null && !_escolaEditandoNovaSenha)
                {
                    bool ant = _carregandoUi;
                    _carregandoUi = true;
                    try
                    {
                        _escolaEditandoNovaSenha = true;
                        _txtSenha.UseSystemPasswordChar = true;
                        _txtSenha.ForeColor = UiTheme.TextPrimary;
                        _txtSenha.Text = "";
                    }
                    finally { _carregandoUi = ant; }
                    if (_lblSenhaEscolaDica != null)
                        _lblSenhaEscolaDica.Text = "Digite a nova senha (deixe em branco para manter a atual).";
                    AtualizarStatusBarrasSalvar();
                }
            };
            _txtSenha.Leave += delegate(object s, EventArgs e)
            {
                if (_escolaEmEdicao != null && _escolaEditandoNovaSenha && string.IsNullOrEmpty(_txtSenha.Text))
                {
                    AplicarMascaraSenhaEscola(!string.IsNullOrEmpty(_escolaEmEdicao.SenhaAdmin));
                    AtualizarStatusBarrasSalvar();
                }
            };
            _txtSenha.TextChanged += delegate(object s, EventArgs e)
            {
                if (!_carregandoUi)
                {
                    if (_escolaEmEdicao != null) _escolaEditandoNovaSenha = true;
                    AtualizarStatusBarrasSalvar();
                }
            };
            cardForm.Controls.Add(_txtSenha);

            _lblSenhaEscolaDica = new Label();
            _lblSenhaEscolaDica.UseMnemonic = false;
            _lblSenhaEscolaDica.Text = "A senha salva fica oculta e protegida (modo somente escrita).";
            _lblSenhaEscolaDica.Font = new Font("Segoe UI", 7.8f);
            _lblSenhaEscolaDica.ForeColor = UiTheme.TextMuted;
            _lblSenhaEscolaDica.SetBounds(416, 143, 336, 18);
            cardForm.Controls.Add(_lblSenhaEscolaDica);

            Button btnNovo = new Button();
            btnNovo.Text = "Limpar Campos";
            btnNovo.Font = new Font("Segoe UI", 9f);
            btnNovo.BackColor = Color.White;
            btnNovo.FlatStyle = FlatStyle.Flat;
            btnNovo.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnNovo.Cursor = Cursors.Hand;
            btnNovo.SetBounds(16, 166, 144, 32);
            btnNovo.Click += delegate(object s, EventArgs e) { LimparCamposEscola(); };
            cardForm.Controls.Add(btnNovo);

            Button btnExcluir = new Button();
            btnExcluir.Text = "Excluir Selecionada";
            btnExcluir.ForeColor = UiTheme.DangerRed;
            btnExcluir.BackColor = Color.White;
            btnExcluir.FlatStyle = FlatStyle.Flat;
            btnExcluir.FlatAppearance.BorderColor = Color.FromArgb(235, 190, 190);
            btnExcluir.Font = new Font("Segoe UI", 9f);
            btnExcluir.Cursor = Cursors.Hand;
            btnExcluir.SetBounds(596, 166, 156, 32);
            btnExcluir.Click += BtnExcluirEscola_Click;
            cardForm.Controls.Add(btnExcluir);

            page.Controls.Add(cardForm);

            // Barra fixa unificada de Salvar (Verde Esmeralda, mesma posicao em todas as abas)
            Panel barraSalvar = CriarBarraSalvarPadrao("Salvar Escola", BtnSalvarEscola_Click, out _lblStatusSalvoEscola);
            page.Controls.Add(barraSalvar);
        }

        private void ConstruirAbaConfiguracoes(Panel page)
        {
            // Card 1: Instalador aberto (qualquer .exe ou .msi) & Espaco minimo
            Panel cardGeral = UiTheme.CriarCard(16, 4, 768, 158, "Programa / Instalador (.exe ou .msi) & Limite de Espaço em C:\\");

            Label lblInstCap = CriarLabelInfo("Arquivo para executar no atendimento (qualquer .exe ou .msi — opcional):", 16, 31, 650);
            lblInstCap.Height = 16;
            cardGeral.Controls.Add(lblInstCap);
            _txtNomeInstalador = new TextBox();
            _txtNomeInstalador.Font = new Font("Segoe UI", 9.5f);
            _txtNomeInstalador.SetBounds(16, 49, 324, 24);
            _txtNomeInstalador.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            _ttGeral.SetToolTip(_txtNomeInstalador, "Nome do arquivo .exe ou .msi que será copiado e aberto na Área de Trabalho. Deixe em modo Auto ou use 'Limpar' para não executar nenhum.");
            cardGeral.Controls.Add(_txtNomeInstalador);

            Button btnEscolherInst = new Button();
            btnEscolherInst.Text = "Procurar...";
            btnEscolherInst.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnEscolherInst.BackColor = UiTheme.SoftBlueBg;
            btnEscolherInst.ForeColor = UiTheme.NavyDeep;
            btnEscolherInst.FlatStyle = FlatStyle.Flat;
            btnEscolherInst.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnEscolherInst.Cursor = Cursors.Hand;
            btnEscolherInst.SetBounds(346, 48, 104, 26);
            btnEscolherInst.Click += BtnProcurarInstalador_Click;
            _ttGeral.SetToolTip(btnEscolherInst, "Escolher manualmente qualquer executável (.exe) ou instalador Windows (.msi) — mesmo com outro nome.");
            cardGeral.Controls.Add(btnEscolherInst);

            Button btnAutoInst = new Button();
            btnAutoInst.Text = "Auto (Maior Versão)";
            btnAutoInst.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            btnAutoInst.BackColor = Color.White;
            btnAutoInst.ForeColor = UiTheme.SuccessGreen;
            btnAutoInst.FlatStyle = FlatStyle.Flat;
            btnAutoInst.FlatAppearance.BorderColor = Color.FromArgb(165, 214, 185);
            btnAutoInst.Cursor = Cursors.Hand;
            btnAutoInst.SetBounds(456, 48, 156, 26);
            btnAutoInst.Click += delegate(object s, EventArgs e)
            {
                _instManualUi = false;
                AtualizarResumoInstaladorUi();
                if (!_carregandoUi) AtualizarStatusBarrasSalvar();
            };
            _ttGeral.SetToolTip(btnAutoInst, "Detecta automaticamente qualquer .exe ou .msi em 'instalador\\' (priorizando a maior versão ou data mais recente).");
            cardGeral.Controls.Add(btnAutoInst);

            Button btnLimparInst = new Button();
            btnLimparInst.Text = "Limpar";
            btnLimparInst.Font = new Font("Segoe UI", 8.4f, FontStyle.Bold);
            btnLimparInst.BackColor = Color.White;
            btnLimparInst.ForeColor = UiTheme.TextMuted;
            btnLimparInst.FlatStyle = FlatStyle.Flat;
            btnLimparInst.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnLimparInst.Cursor = Cursors.Hand;
            btnLimparInst.SetBounds(618, 48, 74, 26);
            btnLimparInst.Click += delegate(object s, EventArgs e)
            {
                _txtNomeInstalador.Text = "";
                _instManualUi = true;
                AtualizarResumoInstaladorUi();
                if (!_carregandoUi) AtualizarStatusBarrasSalvar();
            };
            _ttGeral.SetToolTip(btnLimparInst, "Desativa a execução automática de instalador até você selecionar outro ou clicar em 'Auto'.");
            cardGeral.Controls.Add(btnLimparInst);

            _lblInstDica = new Label();
            _lblInstDica.UseMnemonic = false;
            _lblInstDica.Font = new Font("Segoe UI", 7.8f);
            _lblInstDica.ForeColor = UiTheme.TextMuted;
            _lblInstDica.SetBounds(16, 76, 736, 26);
            cardGeral.Controls.Add(_lblInstDica);

            Label lblEspCap = CriarLabelInfo("Espaço mínimo livre em C:\\ para disparar limpeza automática:", 16, 104, 560);
            lblEspCap.Height = 16;
            cardGeral.Controls.Add(lblEspCap);

            double[] presets = new double[] { 1, 2, 3, 4, 6, 8 };
            int px = 16;
            for (int i = 0; i < presets.Length; i++)
            {
                double val = presets[i];
                Button btnPreset = new Button();
                btnPreset.Text = val.ToString("0", CultureInfo.InvariantCulture) + " GB";
                btnPreset.Tag = val;
                btnPreset.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
                btnPreset.FlatStyle = FlatStyle.Flat;
                btnPreset.Cursor = Cursors.Hand;
                btnPreset.SetBounds(px, 123, 64, 28);
                btnPreset.Click += delegate(object s, EventArgs e) { DefinirEspacoMinimoGb(val); };
                cardGeral.Controls.Add(btnPreset);
                _botoesPresetGb.Add(btnPreset);
                px += 70;
            }

            int cx = px + 22;
            Button btnMenos = new Button();
            btnMenos.Text = "−";
            btnMenos.Font = new Font("Segoe UI", 12f, FontStyle.Bold);
            btnMenos.FlatStyle = FlatStyle.Flat;
            btnMenos.BackColor = Color.White;
            btnMenos.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnMenos.Cursor = Cursors.Hand;
            btnMenos.SetBounds(cx, 123, 36, 28);
            btnMenos.Click += delegate(object s, EventArgs e) { DefinirEspacoMinimoGb(_espacoMinSelecionadoGb - 0.5); };
            cardGeral.Controls.Add(btnMenos);

            _txtEspacoMinGb = new TextBox();
            _txtEspacoMinGb.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            _txtEspacoMinGb.TextAlign = HorizontalAlignment.Center;
            _txtEspacoMinGb.SetBounds(cx + 42, 124, 64, 26);
            _txtEspacoMinGb.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            _txtEspacoMinGb.Leave += delegate(object s, EventArgs e) { LerEspacoDigitado(); };
            cardGeral.Controls.Add(_txtEspacoMinGb);

            Label lblGb = CriarLabelInfo("GB", cx + 112, 128, 28);
            lblGb.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            cardGeral.Controls.Add(lblGb);

            Button btnMais = new Button();
            btnMais.Text = "+";
            btnMais.Font = new Font("Segoe UI", 12f, FontStyle.Bold);
            btnMais.FlatStyle = FlatStyle.Flat;
            btnMais.BackColor = Color.White;
            btnMais.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnMais.Cursor = Cursors.Hand;
            btnMais.SetBounds(cx + 144, 123, 36, 28);
            btnMais.Click += delegate(object s, EventArgs e) { DefinirEspacoMinimoGb(_espacoMinSelecionadoGb + 0.5); };
            cardGeral.Controls.Add(btnMais);

            page.Controls.Add(cardGeral);

            // Card 2: Rede Wi-Fi Padrao & Contas Locais Automaticas (criptografadas e mascaradas)
            Panel cardWifi = UiTheme.CriarCard(16, 166, 768, 212, "Wi-Fi Padrão & Contas Locais Automáticas (Criptografadas — 2x cada)");

            Label lblW1 = CriarLabelInfo("Rede Wi-Fi (SSID):", 16, 30, 220);
            lblW1.Height = 16;
            cardWifi.Controls.Add(lblW1);
            _txtWifiSsid = new TextBox();
            _txtWifiSsid.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _txtWifiSsid.SetBounds(16, 46, 234, 23);
            _txtWifiSsid.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardWifi.Controls.Add(_txtWifiSsid);

            Label lblW2 = CriarLabelInfo("Senha Wi-Fi (clique para alterar):", 266, 30, 250);
            lblW2.Height = 16;
            cardWifi.Controls.Add(lblW2);
            _txtWifiNovaSenha = new TextBox();
            _txtWifiNovaSenha.Font = new Font("Segoe UI", 9f);
            _txtWifiNovaSenha.SetBounds(266, 46, 258, 23);
            _txtWifiNovaSenha.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            _txtWifiNovaSenha.Enter += delegate(object s, EventArgs e)
            {
                if (!_wifiEditandoNovaSenha)
                {
                    _wifiEditandoNovaSenha = true;
                    _txtWifiNovaSenha.Text = "";
                    _txtWifiNovaSenha.ForeColor = UiTheme.TextPrimary;
                    _txtWifiNovaSenha.UseSystemPasswordChar = !_chkWifiMostrarNova.Checked;
                    _chkWifiMostrarNova.Enabled = true;
                }
            };
            _txtWifiNovaSenha.Leave += delegate(object s, EventArgs e)
            {
                if (_wifiEditandoNovaSenha && string.IsNullOrEmpty(_txtWifiNovaSenha.Text))
                {
                    AplicarMascaraWifi();
                    AtualizarStatusBarrasSalvar();
                }
            };
            cardWifi.Controls.Add(_txtWifiNovaSenha);

            _chkWifiMostrarNova = new CheckBox();
            _chkWifiMostrarNova.Text = "Ver nova senha";
            _chkWifiMostrarNova.Font = new Font("Segoe UI", 8.3f);
            _chkWifiMostrarNova.Enabled = false;
            _chkWifiMostrarNova.SetBounds(534, 48, 210, 20);
            _chkWifiMostrarNova.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_wifiEditandoNovaSenha)
                {
                    _txtWifiNovaSenha.UseSystemPasswordChar = !_chkWifiMostrarNova.Checked;
                }
            };
            cardWifi.Controls.Add(_chkWifiMostrarNova);

            // Linha 2: Conta Local 1 (.\suporte)
            Label lblL1 = CriarLabelInfo("Conta Local 1 (ex.: .\\suporte):", 16, 73, 238);
            lblL1.Height = 16;
            cardWifi.Controls.Add(lblL1);
            _txtLocalUsuario = new TextBox();
            _txtLocalUsuario.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _txtLocalUsuario.SetBounds(16, 89, 234, 23);
            _txtLocalUsuario.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardWifi.Controls.Add(_txtLocalUsuario);

            Label lblL2 = CriarLabelInfo("Senha Conta Local 1 (clique para alterar):", 266, 73, 256);
            lblL2.Height = 16;
            cardWifi.Controls.Add(lblL2);
            _txtLocalNovaSenha = new TextBox();
            _txtLocalNovaSenha.Font = new Font("Segoe UI", 9f);
            _txtLocalNovaSenha.SetBounds(266, 89, 258, 23);
            _txtLocalNovaSenha.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            _txtLocalNovaSenha.Enter += delegate(object s, EventArgs e)
            {
                if (!_localEditandoNovaSenha)
                {
                    _localEditandoNovaSenha = true;
                    _txtLocalNovaSenha.Text = "";
                    _txtLocalNovaSenha.ForeColor = UiTheme.TextPrimary;
                    _txtLocalNovaSenha.UseSystemPasswordChar = !_chkLocalMostrarNova.Checked;
                    _chkLocalMostrarNova.Enabled = true;
                }
            };
            _txtLocalNovaSenha.Leave += delegate(object s, EventArgs e)
            {
                if (_localEditandoNovaSenha && string.IsNullOrEmpty(_txtLocalNovaSenha.Text))
                {
                    AplicarMascaraLocal();
                    AtualizarStatusBarrasSalvar();
                }
            };
            cardWifi.Controls.Add(_txtLocalNovaSenha);

            _chkLocalMostrarNova = new CheckBox();
            _chkLocalMostrarNova.Text = "Ver nova senha";
            _chkLocalMostrarNova.Font = new Font("Segoe UI", 8.3f);
            _chkLocalMostrarNova.Enabled = false;
            _chkLocalMostrarNova.SetBounds(534, 91, 210, 20);
            _chkLocalMostrarNova.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_localEditandoNovaSenha)
                {
                    _txtLocalNovaSenha.UseSystemPasswordChar = !_chkLocalMostrarNova.Checked;
                }
            };
            cardWifi.Controls.Add(_chkLocalMostrarNova);

            // Linha 3: Conta Local 2 / Fallback (.\administrador)
            Label lblL2U = CriarLabelInfo("Conta Local 2 (ex.: .\\administrador):", 16, 116, 246);
            lblL2U.Height = 16;
            cardWifi.Controls.Add(lblL2U);
            _txtLocalUsuario2 = new TextBox();
            _txtLocalUsuario2.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _txtLocalUsuario2.SetBounds(16, 132, 234, 23);
            _txtLocalUsuario2.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            cardWifi.Controls.Add(_txtLocalUsuario2);

            Label lblL2P = CriarLabelInfo("Senha Conta Local 2 (clique para alterar):", 266, 116, 256);
            lblL2P.Height = 16;
            cardWifi.Controls.Add(lblL2P);
            _txtLocalNovaSenha2 = new TextBox();
            _txtLocalNovaSenha2.Font = new Font("Segoe UI", 9f);
            _txtLocalNovaSenha2.SetBounds(266, 132, 258, 23);
            _txtLocalNovaSenha2.TextChanged += delegate(object s, EventArgs e) { if (!_carregandoUi) AtualizarStatusBarrasSalvar(); };
            _txtLocalNovaSenha2.Enter += delegate(object s, EventArgs e)
            {
                if (!_local2EditandoNovaSenha)
                {
                    _local2EditandoNovaSenha = true;
                    _txtLocalNovaSenha2.Text = "";
                    _txtLocalNovaSenha2.ForeColor = UiTheme.TextPrimary;
                    _txtLocalNovaSenha2.UseSystemPasswordChar = !_chkLocalMostrarNova2.Checked;
                    _chkLocalMostrarNova2.Enabled = true;
                }
            };
            _txtLocalNovaSenha2.Leave += delegate(object s, EventArgs e)
            {
                if (_local2EditandoNovaSenha && string.IsNullOrEmpty(_txtLocalNovaSenha2.Text))
                {
                    AplicarMascaraLocal2();
                    AtualizarStatusBarrasSalvar();
                }
            };
            cardWifi.Controls.Add(_txtLocalNovaSenha2);

            _chkLocalMostrarNova2 = new CheckBox();
            _chkLocalMostrarNova2.Text = "Ver nova senha";
            _chkLocalMostrarNova2.Font = new Font("Segoe UI", 8.3f);
            _chkLocalMostrarNova2.Enabled = false;
            _chkLocalMostrarNova2.SetBounds(534, 134, 210, 20);
            _chkLocalMostrarNova2.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_local2EditandoNovaSenha)
                {
                    _txtLocalNovaSenha2.UseSystemPasswordChar = !_chkLocalMostrarNova2.Checked;
                }
            };
            cardWifi.Controls.Add(_chkLocalMostrarNova2);

            _lblWifiStatusSenha = new Label();
            _lblWifiStatusSenha.UseMnemonic = false;
            _lblWifiStatusSenha.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _lblWifiStatusSenha.ForeColor = UiTheme.SuccessGreen;
            _lblWifiStatusSenha.SetBounds(16, 159, 736, 17);
            cardWifi.Controls.Add(_lblWifiStatusSenha);

            Button btnResetWifi = new Button();
            btnResetWifi.Text = "Limpar Senha Wi-Fi";
            btnResetWifi.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            btnResetWifi.BackColor = UiTheme.SoftBlueBg;
            btnResetWifi.ForeColor = UiTheme.NavyDeep;
            btnResetWifi.FlatStyle = FlatStyle.Flat;
            btnResetWifi.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnResetWifi.Cursor = Cursors.Hand;
            btnResetWifi.SetBounds(16, 179, 156, 24);
            btnResetWifi.Click += BtnResetarWifiPadrao_Click;
            cardWifi.Controls.Add(btnResetWifi);

            Button btnResetLocal = new Button();
            btnResetLocal.Text = "Limpar .\\suporte";
            btnResetLocal.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            btnResetLocal.BackColor = UiTheme.SoftBlueBg;
            btnResetLocal.ForeColor = UiTheme.NavyDeep;
            btnResetLocal.FlatStyle = FlatStyle.Flat;
            btnResetLocal.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnResetLocal.Cursor = Cursors.Hand;
            btnResetLocal.SetBounds(178, 179, 152, 24);
            btnResetLocal.Click += BtnResetarLocalPadrao_Click;
            cardWifi.Controls.Add(btnResetLocal);

            Button btnResetLocal2 = new Button();
            btnResetLocal2.Text = "Limpar .\\administrador";
            btnResetLocal2.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            btnResetLocal2.BackColor = UiTheme.SoftBlueBg;
            btnResetLocal2.ForeColor = UiTheme.NavyDeep;
            btnResetLocal2.FlatStyle = FlatStyle.Flat;
            btnResetLocal2.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnResetLocal2.Cursor = Cursors.Hand;
            btnResetLocal2.SetBounds(336, 179, 184, 24);
            btnResetLocal2.Click += BtnResetarLocal2Padrao_Click;
            cardWifi.Controls.Add(btnResetLocal2);

            page.Controls.Add(cardWifi);

            // Card 3: Migracao & Sobre (Open Source)
            Panel cardExtra = UiTheme.CriarCard(16, 382, 768, 86, "Migração & Sobre (v" + UpdateConfig.VersaoAtual + ")");

            cardExtra.Controls.Add(CriarLabelInfo("Importar escolas.json antigo (V1–V4):", 16, 33, 228));
            Button btnImport = new Button();
            btnImport.Text = "Importar escolas.json...";
            btnImport.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            btnImport.BackColor = Color.White;
            btnImport.ForeColor = UiTheme.TextPrimary;
            btnImport.FlatStyle = FlatStyle.Flat;
            btnImport.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnImport.Cursor = Cursors.Hand;
            btnImport.SetBounds(250, 29, 166, 25);
            btnImport.Click += BtnImportarJson_Click;
            cardExtra.Controls.Add(btnImport);

            Button btnCfgOs = new Button();
            btnCfgOs.Text = "Configurar O.S....";
            btnCfgOs.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            btnCfgOs.BackColor = Color.White;
            btnCfgOs.ForeColor = UiTheme.NavyDeep;
            btnCfgOs.FlatStyle = FlatStyle.Flat;
            btnCfgOs.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnCfgOs.Cursor = Cursors.Hand;
            btnCfgOs.SetBounds(424, 29, 162, 25);
            btnCfgOs.Click += BtnConfigurarOs_Click;
            _ttGeral.SetToolTip(btnCfgOs, "Configurar dados do cabeçalho da O.S. (empresa, cliente, CNPJ, objetivo e técnico) ou desabilitar o botão Gerar O.S.");
            cardExtra.Controls.Add(btnCfgOs);

            _lblLicencaInfo = CriarLabelInfo("", 16, 59, 736);
            _lblLicencaInfo.Height = 22;
            _lblLicencaInfo.Font = new Font("Segoe UI", 8.2f);
            _lblLicencaInfo.ForeColor = UiTheme.TextMuted;
            cardExtra.Controls.Add(_lblLicencaInfo);
            AtualizarInfoLicencaUi();

            page.Controls.Add(cardExtra);

            // Barra fixa unificada de Salvar (Verde Esmeralda, mesma posicao em todas as abas)
            Panel barraSalvar = CriarBarraSalvarPadrao("Salvar Configurações", BtnSalvarConfig_Click, out _lblStatusSalvoConfig);
            page.Controls.Add(barraSalvar);
        }

        private void BtnProcurarInstalador_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.InitialDirectory = Directory.Exists(_pastaInstaladores) ? _pastaInstaladores : _pastaBase;
                ofd.Filter = "Executáveis (*.exe;*.msi)|*.exe;*.msi|Todos (*.*)|*.*";
                if (ofd.ShowDialog(this) != DialogResult.OK) return;

                string dirEscolhido = (Path.GetDirectoryName(ofd.FileName) ?? "").TrimEnd('\\');
                string nomeArq = Path.GetFileName(ofd.FileName);
                bool naBase = string.Equals(dirEscolhido, _pastaBase.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);
                bool naSub = string.Equals(dirEscolhido, _pastaInstaladores.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);

                if (!naBase && !naSub)
                {
                    if (!KansaiDialog.Confirmar(this,
                        "Kansai — Copiar Instalador",
                        "Este arquivo está fora da pasta do Kansai.\r\nDeseja copiá-lo agora para 'instalador\\" + nomeArq + "'?",
                        "Copiar agora", "Cancelar", false))
                    {
                        return;
                    }
                    try
                    {
                        if (!Directory.Exists(_pastaInstaladores)) Directory.CreateDirectory(_pastaInstaladores);
                        File.Copy(ofd.FileName, Path.Combine(_pastaInstaladores, nomeArq), true);
                    }
                    catch (Exception ex)
                    {
                        KansaiDialog.Erro(this, "Kansai — Erro ao copiar", "Não foi possível copiar o instalador:\r\n" + ex.Message);
                        return;
                    }
                }

                _txtNomeInstalador.Text = nomeArq;
                _instManualUi = true;
                AtualizarResumoInstaladorUi();
                AtualizarStatusBarrasSalvar();
            }
        }

        private void AtualizarResumoInstaladorUi()
        {
            AppConfig tmpCfg = new AppConfig
            {
                NomeInstalador = string.IsNullOrWhiteSpace(_txtNomeInstalador.Text) ? _config.NomeInstalador : _txtNomeInstalador.Text.Trim(),
                InstaladorManual = _instManualUi
            };
            InstaladorResolvido res = InstallerResolver.Resolver(_pastaBase, tmpCfg);

            if (_lblInstDica != null)
            {
                string linhaStatus;
                if (res.Encontrado)
                {
                    string vTxt = string.IsNullOrEmpty(res.VersaoDetectada) ? "" : (" (v" + res.VersaoDetectada + ")");
                    linhaStatus = res.ModoManual
                        ? string.Format("Seleção manual ativa: {0}{1} em {2}.", res.NomeArquivo, vTxt, res.LocalDescricao)
                        : string.Format("Detecção automática: {0}{1} em {2}.", res.NomeArquivo, vTxt, res.LocalDescricao);
                    _lblInstDica.ForeColor = res.ModoManual ? UiTheme.AccentBlue : UiTheme.SuccessGreen;
                }
                else if (_instManualUi && string.IsNullOrWhiteSpace(_txtNomeInstalador.Text))
                {
                    linhaStatus = "Nenhum instalador configurado (modo opcional limpo manualmente).";
                    _lblInstDica.ForeColor = UiTheme.TextMuted;
                }
                else
                {
                    linhaStatus = "Nenhum instalador (.exe ou .msi) encontrado na pasta do executável.";
                    _lblInstDica.ForeColor = UiTheme.WarningAmber;
                }

                _lblInstDica.Text = linhaStatus + "\r\nPara executar um programa junto ao atendimento, mantenha-o na mesma pasta do Kansai ou selecione em 'Procurar...'.";
            }

            if (_chkInstalarBm != null)
            {
                if (res.Encontrado)
                {
                    string modoTag = res.ModoManual ? "manual" : "auto";
                    _chkInstalarBm.Text = string.Format("Copiar e executar instalador ({0} — {1})", res.NomeArquivo, modoTag);
                }
                else
                {
                    _chkInstalarBm.Text = "Copiar e executar instalador (nenhum .exe/.msi na pasta)";
                }
            }
        }

        private void ConstruirAbaRelatorios(Panel page)
        {
            // Linha 1: 4 Cards KPI clicaveis (alternam entre modo CSV e modo Conferencia .xlsx)
            string[] titulosKpi = new string[]
            {
                "TOTAL EQUIPAMENTOS",
                "SEM DEFEITO (OK)",
                "COM DEFEITO",
                "COM ALERTA / OBS"
            };
            FiltroKpiRelatorio[] filtrosKpi = new FiltroKpiRelatorio[]
            {
                FiltroKpiRelatorio.Todos,
                FiltroKpiRelatorio.Ok,
                FiltroKpiRelatorio.Defeitos,
                FiltroKpiRelatorio.Alertas
            };

            int kx = 16;
            for (int i = 0; i < 4; i++)
            {
                int idx = i;
                FiltroKpiRelatorio filtro = filtrosKpi[i];
                Color cor = _kpiCores[i];

                Panel kCard = new Panel();
                kCard.BackColor = Color.White;
                kCard.Cursor = Cursors.Hand;
                kCard.SetBounds(kx, 8, 184, 62);
                kCard.Paint += delegate(object s, PaintEventArgs pe)
                {
                    bool ativo = (_filtroKpiAtivo == filtro);
                    using (SolidBrush brTop = new SolidBrush(cor))
                        pe.Graphics.FillRectangle(brTop, 0, 0, kCard.Width, 4);
                    using (Pen p = new Pen(ativo ? cor : UiTheme.CardBorder, ativo ? 2f : 1f))
                        pe.Graphics.DrawRectangle(p, ativo ? 1 : 0, ativo ? 1 : 0, kCard.Width - (ativo ? 2 : 1), kCard.Height - (ativo ? 2 : 1));
                };

                Label lblKTitle = new Label();
                lblKTitle.UseMnemonic = false;
                lblKTitle.Text = titulosKpi[i];
                lblKTitle.Font = new Font("Segoe UI", 7.3f, FontStyle.Bold);
                lblKTitle.ForeColor = UiTheme.TextMuted;
                lblKTitle.BackColor = Color.Transparent;
                lblKTitle.Cursor = Cursors.Hand;
                lblKTitle.SetBounds(10, 9, 164, 15);

                Label lblKVal = new Label();
                lblKVal.UseMnemonic = false;
                lblKVal.Text = "0";
                lblKVal.Font = new Font("Segoe UI", 17f, FontStyle.Bold);
                lblKVal.ForeColor = cor;
                lblKVal.BackColor = Color.Transparent;
                lblKVal.Cursor = Cursors.Hand;
                lblKVal.SetBounds(10, 25, 86, 30);

                Label lblKHint = new Label();
                lblKHint.UseMnemonic = false;
                lblKHint.Text = "clique p/ filtrar";
                lblKHint.Font = new Font("Segoe UI", 7.2f);
                lblKHint.ForeColor = Color.FromArgb(148, 163, 184);
                lblKHint.BackColor = Color.Transparent;
                lblKHint.TextAlign = ContentAlignment.BottomRight;
                lblKHint.Cursor = Cursors.Hand;
                lblKHint.SetBounds(94, 37, 80, 16);

                EventHandler onClickKpi = delegate(object s, EventArgs e)
                {
                    SelecionarFiltroKpiRelatorio(filtro);
                };
                kCard.Click += onClickKpi;
                lblKTitle.Click += onClickKpi;
                lblKVal.Click += onClickKpi;
                lblKHint.Click += onClickKpi;

                kCard.Controls.Add(lblKTitle);
                kCard.Controls.Add(lblKVal);
                kCard.Controls.Add(lblKHint);

                _kpiCards[idx] = kCard;
                _kpiTitulos[idx] = lblKTitle;
                _kpiValores[idx] = lblKVal;
                page.Controls.Add(kCard);
                kx += 194;
            }

            // Card principal da tabela + 2 barras de ferramentas + barra Navy inferior
            Panel cardRel = UiTheme.CriarCard(16, 76, 768, 448, "");

            _ttRel = new ToolTip();

            // --- Linha 1 da toolbar (y = 8) ---
            _cboRelatorioEscola = new ComboBox();
            _cboRelatorioEscola.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboRelatorioEscola.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _cboRelatorioEscola.SetBounds(10, 8, 114, 24);
            _cboRelatorioEscola.SelectedIndexChanged += delegate(object s, EventArgs e)
            {
                if (_carregandoRelatorio) return;
                if (_chkBuscarTodas == null || !_chkBuscarTodas.Checked)
                    CarregarTabelaRelatorio();
            };
            cardRel.Controls.Add(_cboRelatorioEscola);

            _timerBuscaDebounce = new System.Windows.Forms.Timer();
            _timerBuscaDebounce.Interval = 180;
            _timerBuscaDebounce.Tick += delegate(object s, EventArgs e)
            {
                _timerBuscaDebounce.Stop();
                AplicarFiltroRelatorio();
            };

            _txtBuscaRelatorio = new TextBox();
            _txtBuscaRelatorio.Font = new Font("Segoe UI", 8.5f);
            _txtBuscaRelatorio.SetBounds(128, 8, 122, 24);
            _txtBuscaRelatorio.HandleCreated += delegate(object s, EventArgs e)
            {
                try { SendMessage(_txtBuscaRelatorio.Handle, EM_SETCUEBANNER, (IntPtr)1, "Buscar S/N, Host..."); } catch { }
            };
            _txtBuscaRelatorio.TextChanged += delegate(object s, EventArgs e)
            {
                if (_timerBuscaDebounce != null)
                {
                    _timerBuscaDebounce.Stop();
                    _timerBuscaDebounce.Start();
                }
                else
                {
                    AplicarFiltroRelatorio();
                }
            };
            _txtBuscaRelatorio.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape && !string.IsNullOrEmpty(_txtBuscaRelatorio.Text))
                {
                    _txtBuscaRelatorio.Clear();
                    e.SuppressKeyPress = true;
                }
            };
            cardRel.Controls.Add(_txtBuscaRelatorio);

            _btnLimparBusca = new Button();
            _btnLimparBusca.Text = "✕";
            _btnLimparBusca.Font = new Font("Segoe UI", 7.8f, FontStyle.Bold);
            _btnLimparBusca.BackColor = Color.White;
            _btnLimparBusca.ForeColor = UiTheme.TextMuted;
            _btnLimparBusca.FlatStyle = FlatStyle.Flat;
            _btnLimparBusca.FlatAppearance.BorderColor = UiTheme.CardBorder;
            _btnLimparBusca.Cursor = Cursors.Hand;
            _btnLimparBusca.SetBounds(252, 8, 22, 23);
            _btnLimparBusca.Click += delegate(object s, EventArgs e)
            {
                _txtBuscaRelatorio.Clear();
                _txtBuscaRelatorio.Focus();
            };
            cardRel.Controls.Add(_btnLimparBusca);

            Button btnEstePc = new Button();
            btnEstePc.Text = "Este PC";
            btnEstePc.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            btnEstePc.BackColor = UiTheme.SoftBlueBg;
            btnEstePc.ForeColor = UiTheme.NavyDeep;
            btnEstePc.FlatStyle = FlatStyle.Flat;
            btnEstePc.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnEstePc.Cursor = Cursors.Hand;
            btnEstePc.SetBounds(278, 8, 64, 24);
            btnEstePc.Click += delegate(object s, EventArgs e) { LocalizarEstePcNoRelatorio(); };
            _ttRel.SetToolTip(btnEstePc, "Localizar e selecionar automaticamente a linha deste computador (por S/N ou Hostname)");
            cardRel.Controls.Add(btnEstePc);

            _cboPeriodoRelatorio = new ComboBox();
            _cboPeriodoRelatorio.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboPeriodoRelatorio.Font = new Font("Segoe UI", 8.2f);
            _cboPeriodoRelatorio.Items.AddRange(new object[] { "Todos", "Hoje", "7 dias" });
            _cboPeriodoRelatorio.SelectedIndex = 0;
            _cboPeriodoRelatorio.SetBounds(346, 8, 68, 24);
            _cboPeriodoRelatorio.SelectedIndexChanged += delegate(object s, EventArgs e) { AplicarFiltroRelatorio(); };
            cardRel.Controls.Add(_cboPeriodoRelatorio);

            _cboOrdenacaoRelatorio = new ComboBox();
            _cboOrdenacaoRelatorio.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboOrdenacaoRelatorio.Font = new Font("Segoe UI", 8.2f);
            _cboOrdenacaoRelatorio.Items.AddRange(new object[]
            {
                "Ordem original",
                "Modelo (A → Z)",
                "Hostname (A → Z)",
                "Serial (A → Z)",
                "Data (Recentes)",
                "Defeitos primeiro",
                "Sala (A → Z)"
            });
            _cboOrdenacaoRelatorio.SelectedIndex = 0;
            _cboOrdenacaoRelatorio.SetBounds(418, 8, 100, 24);
            _cboOrdenacaoRelatorio.SelectedIndexChanged += delegate(object s, EventArgs e) { AplicarFiltroRelatorio(); };
            cardRel.Controls.Add(_cboOrdenacaoRelatorio);

            _chkBuscarTodas = new CheckBox();
            _chkBuscarTodas.Text = "Todas";
            _chkBuscarTodas.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _chkBuscarTodas.ForeColor = UiTheme.NavyDeep;
            _chkBuscarTodas.SetBounds(522, 10, 58, 20);
            _chkBuscarTodas.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_chkBuscarTodas.Checked && _modoConferenciaXlsx)
                    _modoConferenciaXlsx = false;
                _cboRelatorioEscola.Enabled = !_chkBuscarTodas.Checked;
                AtualizarBotoesXlsxRelatorio();
                CarregarTabelaRelatorio();
            };
            cardRel.Controls.Add(_chkBuscarTodas);

            Button btnManual = new Button();
            btnManual.Text = "+ Manual";
            btnManual.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            btnManual.BackColor = UiTheme.SuccessGreen;
            btnManual.ForeColor = Color.White;
            btnManual.FlatStyle = FlatStyle.Flat;
            btnManual.FlatAppearance.BorderSize = 0;
            btnManual.Cursor = Cursors.Hand;
            btnManual.SetBounds(582, 8, 68, 24);
            btnManual.Click += BtnManualRelatorio_Click;
            _ttRel.SetToolTip(btnManual, "Cadastrar manualmente notebook morto / que não liga");
            cardRel.Controls.Add(btnManual);

            Button btnAbrirPasta = new Button();
            btnAbrirPasta.Text = " Pasta";
            btnAbrirPasta.Image = UiTheme.ObterIconePastaCache();
            btnAbrirPasta.TextImageRelation = TextImageRelation.ImageBeforeText;
            btnAbrirPasta.ImageAlign = ContentAlignment.MiddleCenter;
            btnAbrirPasta.TextAlign = ContentAlignment.MiddleCenter;
            btnAbrirPasta.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            btnAbrirPasta.BackColor = UiTheme.SoftBlueBg;
            btnAbrirPasta.ForeColor = UiTheme.NavyDeep;
            btnAbrirPasta.FlatStyle = FlatStyle.Flat;
            btnAbrirPasta.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnAbrirPasta.Cursor = Cursors.Hand;
            btnAbrirPasta.SetBounds(654, 8, 64, 24);
            btnAbrirPasta.Click += delegate(object s, EventArgs e)
            {
                if (!Directory.Exists(_pastaRelatorios)) Directory.CreateDirectory(_pastaRelatorios);
                using (Process pExp = Process.Start("explorer.exe", _pastaRelatorios)) { }
            };
            _ttRel.SetToolTip(btnAbrirPasta, "Abrir pasta relatorios\\ no Explorer");
            cardRel.Controls.Add(btnAbrirPasta);

            Button btnAtualizar = new Button();
            btnAtualizar.Text = "";
            btnAtualizar.Image = UiTheme.ObterIconeAtualizarCache();
            btnAtualizar.ImageAlign = ContentAlignment.MiddleCenter;
            btnAtualizar.BackColor = Color.White;
            btnAtualizar.FlatStyle = FlatStyle.Flat;
            btnAtualizar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnAtualizar.FlatAppearance.MouseOverBackColor = UiTheme.SoftBlueBg;
            btnAtualizar.Cursor = Cursors.Hand;
            btnAtualizar.SetBounds(722, 8, 34, 24);
            btnAtualizar.Click += delegate(object s, EventArgs e) { AtualizarAbaRelatorios(); };
            _ttRel.SetToolTip(btnAtualizar, "Atualizar planilhas (F5)");
            cardRel.Controls.Add(btnAtualizar);

            // --- Linha 2 da toolbar (y = 37): Alternador CSV | Conferência .xlsx + Menu Planilha .xlsx ▾ + Sala + O.S. ---
            _btnModoCsv = new Button();
            _btnModoCsv.Text = "CSV";
            _btnModoCsv.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnModoCsv.FlatStyle = FlatStyle.Flat;
            _btnModoCsv.Cursor = Cursors.Hand;
            _btnModoCsv.SetBounds(10, 37, 52, 25);
            _btnModoCsv.Click += delegate(object s, EventArgs e)
            {
                if (!_modoConferenciaXlsx) return;
                _modoConferenciaXlsx = false;
                _filtroKpiAtivo = FiltroKpiRelatorio.Todos;
                AtualizarBotoesXlsxRelatorio();
                AplicarFiltroRelatorio();
            };
            _ttRel.SetToolTip(_btnModoCsv, "Exibir registros coletados no relatório CSV da escola");
            cardRel.Controls.Add(_btnModoCsv);

            _btnModoConferencia = new Button();
            _btnModoConferencia.Text = "Conferência .xlsx";
            _btnModoConferencia.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnModoConferencia.FlatStyle = FlatStyle.Flat;
            _btnModoConferencia.Cursor = Cursors.Hand;
            _btnModoConferencia.SetBounds(62, 37, 118, 25);
            _btnModoConferencia.Click += delegate(object s, EventArgs e)
            {
                if (_chkBuscarTodas != null && _chkBuscarTodas.Checked) return;
                string chave = ObterChaveEscolaRelatorioAtual();
                if (!ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave))
                {
                    BtnVincularXlsx_Click(s, e);
                    return;
                }
                if (_modoConferenciaXlsx) return;
                _modoConferenciaXlsx = true;
                _filtroKpiAtivo = FiltroKpiRelatorio.Todos;
                AtualizarBotoesXlsxRelatorio();
                AplicarFiltroRelatorio();
            };
            _ttRel.SetToolTip(_btnModoConferencia, "Exibir conferência oficial (.xlsx) com grifos verdes, amarelos, azuis e pendentes");
            cardRel.Controls.Add(_btnModoConferencia);

            _menuXlsx = new ContextMenuStrip();
            _menuXlsx.Font = new Font("Segoe UI", 8.8f);
            _miVincularXlsx = new ToolStripMenuItem("Vincular / Trocar planilha oficial (.xlsx)...", null, BtnVincularXlsx_Click);
            _miSincronizarCsvXlsx = new ToolStripMenuItem("Sincronizar CSV atual → Planilha .xlsx", null, BtnSincronizarCsvXlsx_Click);
            _miAbrirXlsx = new ToolStripMenuItem("Abrir planilha .xlsx no Excel", null, BtnAbrirXlsx_Click);
            _miExportarXlsx = new ToolStripMenuItem("Exportar cópia .xlsx grifada...", null, BtnExportarXlsx_Click);
            _miRestaurarOrigXlsx = new ToolStripMenuItem("Restaurar backup original (.orig.xlsx)", null, BtnRestaurarOrigXlsx_Click);
            _menuXlsx.Items.AddRange(new ToolStripItem[]
            {
                _miVincularXlsx,
                _miSincronizarCsvXlsx,
                new ToolStripSeparator(),
                _miAbrirXlsx,
                _miExportarXlsx,
                new ToolStripSeparator(),
                _miRestaurarOrigXlsx
            });

            _btnMenuXlsx = new Button();
            _btnMenuXlsx.Text = "Planilha .xlsx ▾";
            _btnMenuXlsx.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnMenuXlsx.BackColor = UiTheme.SoftBlueBg;
            _btnMenuXlsx.ForeColor = UiTheme.NavyDeep;
            _btnMenuXlsx.FlatStyle = FlatStyle.Flat;
            _btnMenuXlsx.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            _btnMenuXlsx.Cursor = Cursors.Hand;
            _btnMenuXlsx.SetBounds(185, 37, 120, 25);
            _btnMenuXlsx.Click += delegate(object s, EventArgs e)
            {
                AtualizarBotoesXlsxRelatorio();
                _menuXlsx.Show(_btnMenuXlsx, new Point(0, _btnMenuXlsx.Height + 1));
            };
            _ttRel.SetToolTip(_btnMenuXlsx, "Vincular, sincronizar CSV → .xlsx, abrir, exportar ou restaurar backup original");
            cardRel.Controls.Add(_btnMenuXlsx);

            _cboSalaConferencia = new ComboBox();
            _cboSalaConferencia.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboSalaConferencia.Font = new Font("Segoe UI", 8.0f);
            _cboSalaConferencia.SetBounds(310, 38, 128, 24);
            _cboSalaConferencia.Visible = false;
            _cboSalaConferencia.SelectedIndexChanged += delegate(object s, EventArgs e)
            {
                if (_carregandoRelatorio) return;
                AplicarFiltroRelatorio();
            };
            _ttRel.SetToolTip(_cboSalaConferencia, "Filtrar equipamentos pendentes/conferidos por sala");
            cardRel.Controls.Add(_cboSalaConferencia);

            _btnGerarOs = new Button();
            _btnGerarOs.Text = "Gerar O.S.";
            _btnGerarOs.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnGerarOs.BackColor = UiTheme.NavyDeep;
            _btnGerarOs.ForeColor = Color.White;
            _btnGerarOs.FlatStyle = FlatStyle.Flat;
            _btnGerarOs.FlatAppearance.BorderSize = 0;
            _btnGerarOs.Cursor = Cursors.Hand;
            _btnGerarOs.SetBounds(444, 37, 82, 25);
            _btnGerarOs.Click += BtnGerarOs_Click;
            _ttRel.SetToolTip(_btnGerarOs, "Gerar Relatório de Visita Técnica (O.S.) em texto formal e .docx");
            cardRel.Controls.Add(_btnGerarOs);

            _btnAbrirCsv = new Button();
            _btnAbrirCsv.Text = "Abrir CSV";
            _btnAbrirCsv.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnAbrirCsv.BackColor = Color.White;
            _btnAbrirCsv.ForeColor = UiTheme.TextPrimary;
            _btnAbrirCsv.FlatStyle = FlatStyle.Flat;
            _btnAbrirCsv.FlatAppearance.BorderColor = UiTheme.CardBorder;
            _btnAbrirCsv.Cursor = Cursors.Hand;
            _btnAbrirCsv.SetBounds(530, 37, 68, 25);
            _btnAbrirCsv.Click += BtnAbrirCsv_Click;
            _ttRel.SetToolTip(_btnAbrirCsv, "Abrir o arquivo CSV selecionado no Excel / app padrão");
            cardRel.Controls.Add(_btnAbrirCsv);

            _btnResumoWpp = new Button();
            _btnResumoWpp.Text = "WhatsApp";
            _btnResumoWpp.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnResumoWpp.BackColor = Color.FromArgb(18, 140, 126);
            _btnResumoWpp.ForeColor = Color.White;
            _btnResumoWpp.FlatStyle = FlatStyle.Flat;
            _btnResumoWpp.FlatAppearance.BorderSize = 0;
            _btnResumoWpp.Cursor = Cursors.Hand;
            _btnResumoWpp.SetBounds(602, 37, 78, 25);
            _btnResumoWpp.Click += BtnResumoWhatsApp_Click;
            _ttRel.SetToolTip(_btnResumoWpp, "Copiar resumo completo do dia/escola pronto para colar no WhatsApp");
            cardRel.Controls.Add(_btnResumoWpp);

            Button btnExportarZip = new Button();
            btnExportarZip.Text = "ZIP";
            btnExportarZip.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            btnExportarZip.BackColor = UiTheme.AccentBlue;
            btnExportarZip.ForeColor = Color.White;
            btnExportarZip.FlatStyle = FlatStyle.Flat;
            btnExportarZip.FlatAppearance.BorderSize = 0;
            btnExportarZip.Cursor = Cursors.Hand;
            btnExportarZip.SetBounds(684, 37, 72, 25);
            btnExportarZip.Click += BtnExportarZipRelatorios_Click;
            _ttRel.SetToolTip(btnExportarZip, "Exportar todos os CSVs e planilhas .xlsx em um arquivo .zip");
            cardRel.Controls.Add(btnExportarZip);

            // Faixa de progresso e legenda de cores (visivel apenas no modo Conferencia .xlsx)
            _pnlLegendaConf = new Panel();
            _pnlLegendaConf.BackColor = Color.FromArgb(248, 250, 252);
            _pnlLegendaConf.Visible = false;
            _pnlLegendaConf.Cursor = Cursors.Hand;
            _pnlLegendaConf.SetBounds(12, 67, 744, 24);
            _pnlLegendaConf.Paint += PnlLegendaConf_Paint;
            _pnlLegendaConf.MouseClick += PnlLegendaConf_MouseClick;
            cardRel.Controls.Add(_pnlLegendaConf);

            _dgvRelatorio = new LiveResizeDataGridView();
            _dgvRelatorio.SetBounds(12, 68, 744, 326);
            _dgvRelatorio.ReadOnly = true;
            _dgvRelatorio.BackgroundColor = Color.White;
            _dgvRelatorio.BorderStyle = BorderStyle.FixedSingle;
            _dgvRelatorio.GridColor = Color.FromArgb(228, 234, 242);
            _dgvRelatorio.AllowUserToAddRows = false;
            _dgvRelatorio.AllowUserToDeleteRows = false;
            _dgvRelatorio.AllowUserToResizeRows = false;
            _dgvRelatorio.RowHeadersVisible = false;
            _dgvRelatorio.MultiSelect = true;
            _dgvRelatorio.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _dgvRelatorio.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            _dgvRelatorio.AllowUserToResizeColumns = true;
            _dgvRelatorio.ScrollBars = ScrollBars.Both;
            _dgvRelatorio.EnableHeadersVisualStyles = false;
            _dgvRelatorio.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            _dgvRelatorio.ColumnHeadersHeight = 30;
            _dgvRelatorio.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _dgvRelatorio.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            _dgvRelatorio.ColumnHeadersDefaultCellStyle.ForeColor = UiTheme.NavyDeep;
            _dgvRelatorio.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _dgvRelatorio.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            _dgvRelatorio.ColumnDividerDoubleClick += delegate(object s, DataGridViewColumnDividerDoubleClickEventArgs e)
            {
                if (e.ColumnIndex >= 0 && e.ColumnIndex < _dgvRelatorio.Columns.Count)
                {
                    try { _dgvRelatorio.AutoResizeColumn(e.ColumnIndex, DataGridViewAutoSizeColumnMode.AllCells); } catch { }
                    e.Handled = true;
                }
            };
            _dgvRelatorio.DefaultCellStyle.Font = new Font("Segoe UI", 8.4f);
            _dgvRelatorio.DefaultCellStyle.ForeColor = UiTheme.TextPrimary;
            _dgvRelatorio.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            _dgvRelatorio.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            _dgvRelatorio.RowTemplate.Height = 24;
            _dgvRelatorio.SelectionChanged += delegate(object s, EventArgs e) { AtualizarContadorSelecaoRelatorio(); };
            _dgvRelatorio.Sorted += delegate(object s, EventArgs e)
            {
                RenumerarColunaIndiceRelatorio();
                AtualizarContadorSelecaoRelatorio();
            };
            _dgvRelatorio.CellFormatting += DgvRelatorio_CellFormatting;
            _dgvRelatorio.CellDoubleClick += DgvRelatorio_CellDoubleClick;
            ((LiveResizeDataGridView)_dgvRelatorio).ColunaRedimensionada += SalvarLargurasColunasRelatorio;

            ContextMenuStrip ctxRel = new ContextMenuStrip();
            ToolStripMenuItem miCopiarLinhas = new ToolStripMenuItem("Copiar linhas selecionadas");
            miCopiarLinhas.Click += BtnCopiarSelecaoRelatorio_Click;
            ToolStripMenuItem miCopiarSeriais = new ToolStripMenuItem("Copiar só S/Ns (separados por vírgula)");
            miCopiarSeriais.Click += delegate(object s, EventArgs e) { CopiarSomenteSeriaisRelatorio(); };
            ToolStripMenuItem miAtualizarLote = new ToolStripMenuItem("Atualizar seleção na planilha (.xlsx)...");
            miAtualizarLote.Click += delegate(object s, EventArgs e)
            {
                if (!_modoConferenciaXlsx) return;
                string chave = ObterChaveEscolaRelatorioAtual();
                if (string.IsNullOrWhiteSpace(chave)) return;
                List<DataGridViewRow> sel = ObterLinhasSelecionadasRelatorio();
                if (sel.Count > 0) AbrirModalEditarConferenciaXlsx(chave, sel);
            };
            ctxRel.Opening += delegate(object s, System.ComponentModel.CancelEventArgs ce)
            {
                List<DataGridViewRow> sel = ObterLinhasSelecionadasRelatorio();
                bool temSel = sel.Count > 0;
                miCopiarLinhas.Enabled = temSel;
                miCopiarSeriais.Enabled = temSel;
                miAtualizarLote.Visible = _modoConferenciaXlsx && (_chkBuscarTodas == null || !_chkBuscarTodas.Checked);
                miAtualizarLote.Enabled = temSel;
            };
            ctxRel.Items.AddRange(new ToolStripItem[] { miCopiarLinhas, miCopiarSeriais, new ToolStripSeparator(), miAtualizarLote });
            _dgvRelatorio.ContextMenuStrip = ctxRel;
            cardRel.Controls.Add(_dgvRelatorio);

            // Barra Navy escura de resumo + contador de selecao + Copiar Selecao
            Panel barraNavy = new Panel();
            barraNavy.BackColor = UiTheme.NavyDeep;
            barraNavy.SetBounds(12, 400, 744, 36);

            _lblRelResumo = new Label();
            _lblRelResumo.UseMnemonic = false;
            _lblRelResumo.Text = "Nenhum relatório carregado.";
            _lblRelResumo.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _lblRelResumo.ForeColor = Color.White;
            _lblRelResumo.TextAlign = ContentAlignment.MiddleLeft;
            _lblRelResumo.SetBounds(12, 6, 260, 24);
            barraNavy.Controls.Add(_lblRelResumo);

            _lblRelSelecao = new Label();
            _lblRelSelecao.UseMnemonic = false;
            _lblRelSelecao.Text = "0 linhas selecionadas";
            _lblRelSelecao.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            _lblRelSelecao.ForeColor = Color.FromArgb(203, 213, 225);
            _lblRelSelecao.BackColor = Color.FromArgb(30, 58, 102);
            _lblRelSelecao.TextAlign = ContentAlignment.MiddleCenter;
            _lblRelSelecao.SetBounds(278, 5, 220, 26);
            barraNavy.Controls.Add(_lblRelSelecao);

            _btnAtualizarLoteXlsx = new Button();
            _btnAtualizarLoteXlsx.UseMnemonic = false;
            _btnAtualizarLoteXlsx.Text = "Atualizar (0)";
            _btnAtualizarLoteXlsx.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            _btnAtualizarLoteXlsx.BackColor = UiTheme.SuccessGreen;
            _btnAtualizarLoteXlsx.ForeColor = Color.White;
            _btnAtualizarLoteXlsx.FlatStyle = FlatStyle.Flat;
            _btnAtualizarLoteXlsx.FlatAppearance.BorderSize = 0;
            _btnAtualizarLoteXlsx.Cursor = Cursors.Hand;
            _btnAtualizarLoteXlsx.Visible = false;
            _btnAtualizarLoteXlsx.SetBounds(504, 5, 108, 26);
            _btnAtualizarLoteXlsx.Click += delegate(object s, EventArgs e)
            {
                if (!_modoConferenciaXlsx) return;
                string chave = ObterChaveEscolaRelatorioAtual();
                if (string.IsNullOrWhiteSpace(chave)) return;
                List<DataGridViewRow> sel = ObterLinhasSelecionadasRelatorio();
                if (sel.Count == 0) return;
                AbrirModalEditarConferenciaXlsx(chave, sel);
            };
            barraNavy.Controls.Add(_btnAtualizarLoteXlsx);

            _btnCopiarSelecao = new Button();
            _btnCopiarSelecao.Text = "Copiar Seleção";
            _btnCopiarSelecao.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
            _btnCopiarSelecao.BackColor = Color.FromArgb(2, 132, 199);
            _btnCopiarSelecao.ForeColor = Color.White;
            _btnCopiarSelecao.FlatStyle = FlatStyle.Flat;
            _btnCopiarSelecao.FlatAppearance.BorderSize = 0;
            _btnCopiarSelecao.Cursor = Cursors.Hand;
            _btnCopiarSelecao.SetBounds(618, 5, 118, 26);
            _btnCopiarSelecao.Click += BtnCopiarSelecaoRelatorio_Click;
            barraNavy.Controls.Add(_btnCopiarSelecao);

            cardRel.Controls.Add(barraNavy);
            page.Controls.Add(cardRel);
        }

        private void SelecionarFiltroKpiRelatorio(FiltroKpiRelatorio filtro)
        {
            _filtroKpiAtivo = (_filtroKpiAtivo == filtro && filtro != FiltroKpiRelatorio.Todos)
                ? FiltroKpiRelatorio.Todos
                : filtro;
            AtualizarVisualKpiCards();
            AplicarFiltroRelatorio();
        }

        private void AtualizarVisualKpiCards()
        {
            FiltroKpiRelatorio[] filtros = new FiltroKpiRelatorio[]
            {
                FiltroKpiRelatorio.Todos,
                FiltroKpiRelatorio.Ok,
                FiltroKpiRelatorio.Defeitos,
                FiltroKpiRelatorio.Alertas
            };
            Color[] fundosAtivos = new Color[]
            {
                Color.FromArgb(241, 245, 255),
                Color.FromArgb(240, 253, 244),
                Color.FromArgb(255, 251, 235),
                Color.FromArgb(254, 242, 242)
            };
            for (int i = 0; i < 4; i++)
            {
                if (_kpiCards[i] != null)
                {
                    _kpiCards[i].BackColor = (_filtroKpiAtivo == filtros[i]) ? fundosAtivos[i] : Color.White;
                    _kpiCards[i].Invalidate();
                }
            }
        }

        private void DgvRelatorio_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvRelatorio == null || e.RowIndex < 0 || e.RowIndex >= _dgvRelatorio.Rows.Count
                || e.ColumnIndex < 0 || e.ColumnIndex >= _dgvRelatorio.Columns.Count) return;

            DataGridViewRow row = _dgvRelatorio.Rows[e.RowIndex];
            if (_modoConferenciaXlsx && _colStatusConfIdx >= 0 && _colStatusConfIdx < row.Cells.Count)
            {
                string st = Convert.ToString(row.Cells[_colStatusConfIdx].Value) ?? "";
                if (st == "Conferido") e.CellStyle.BackColor = Color.FromArgb(220, 252, 231);
                else if (st == "Mudou") e.CellStyle.BackColor = Color.FromArgb(254, 249, 195);
                else if (st == "Novo") e.CellStyle.BackColor = Color.FromArgb(219, 234, 254);
                else e.CellStyle.BackColor = Color.FromArgb(248, 250, 252);
                return;
            }

            string obs = (_colObsIdx >= 0 && _colObsIdx < row.Cells.Count) ? Convert.ToString(row.Cells[_colObsIdx].Value) : "";
            string prob = (_colProbIdx >= 0 && _colProbIdx < row.Cells.Count) ? Convert.ToString(row.Cells[_colProbIdx].Value) : "";

            if (!string.IsNullOrWhiteSpace(obs))
            {
                e.CellStyle.BackColor = Color.FromArgb(254, 242, 242);
            }
            else if (!string.IsNullOrWhiteSpace(prob))
            {
                e.CellStyle.BackColor = Color.FromArgb(255, 251, 235);
            }
            else if (e.RowIndex % 2 == 1)
            {
                e.CellStyle.BackColor = Color.FromArgb(248, 250, 252);
            }
            else
            {
                e.CellStyle.BackColor = Color.White;
            }
        }

        private void RenumerarColunaIndiceRelatorio()
        {
            if (_dgvRelatorio == null || !_dgvRelatorio.Columns.Contains("#")) return;
            for (int i = 0; i < _dgvRelatorio.Rows.Count; i++)
            {
                _dgvRelatorio.Rows[i].Cells["#"].Value = i + 1;
            }
        }

        public static string FormatarResumoSelecaoLinhas(List<int> indicesBase1)
        {
            if (indicesBase1 == null || indicesBase1.Count == 0)
                return "0 linhas selecionadas";

            indicesBase1.Sort();
            int total = indicesBase1.Count;
            if (total == 1)
                return string.Format("✓ 1 linha selecionada (L{0})", indicesBase1[0]);

            bool contiguo = true;
            for (int i = 1; i < indicesBase1.Count; i++)
            {
                if (indicesBase1[i] != indicesBase1[i - 1] + 1)
                {
                    contiguo = false;
                    break;
                }
            }

            if (contiguo)
                return string.Format("✓ {0} linhas selecionadas (L{1}–L{2})", total, indicesBase1[0], indicesBase1[total - 1]);

            return string.Format("✓ {0} linhas selecionadas (L{1}..L{2})", total, indicesBase1[0], indicesBase1[total - 1]);
        }

        private void AtualizarContadorSelecaoRelatorio()
        {
            if (_lblRelSelecao == null || _dgvRelatorio == null) return;

            HashSet<int> linhasUnicas = new HashSet<int>();
            foreach (DataGridViewRow r in _dgvRelatorio.SelectedRows)
            {
                if (r.Index >= 0) linhasUnicas.Add(r.Index + 1);
            }
            if (linhasUnicas.Count == 0 && _dgvRelatorio.SelectedCells.Count > 0)
            {
                foreach (DataGridViewCell c in _dgvRelatorio.SelectedCells)
                {
                    if (c.RowIndex >= 0) linhasUnicas.Add(c.RowIndex + 1);
                }
            }

            List<int> lista = new List<int>(linhasUnicas);
            _lblRelSelecao.Text = FormatarResumoSelecaoLinhas(lista);
            if (lista.Count > 0)
            {
                _lblRelSelecao.BackColor = UiTheme.SuccessGreen;
                _lblRelSelecao.ForeColor = Color.White;
            }
            else
            {
                _lblRelSelecao.BackColor = Color.FromArgb(30, 58, 102);
                _lblRelSelecao.ForeColor = Color.FromArgb(203, 213, 225);
            }

            if (_btnAtualizarLoteXlsx != null)
            {
                bool mostrarLote = _modoConferenciaXlsx && lista.Count > 0 && (_chkBuscarTodas == null || !_chkBuscarTodas.Checked);
                _btnAtualizarLoteXlsx.Visible = mostrarLote;
                if (mostrarLote)
                    _btnAtualizarLoteXlsx.Text = lista.Count == 1 ? "Atualizar (1)" : string.Format("Atualizar ({0})", lista.Count);
            }
        }

        private List<DataGridViewRow> ObterLinhasSelecionadasRelatorio()
        {
            List<DataGridViewRow> res = new List<DataGridViewRow>();
            if (_dgvRelatorio == null) return res;
            HashSet<int> vistos = new HashSet<int>();
            foreach (DataGridViewRow r in _dgvRelatorio.SelectedRows)
            {
                if (r.Index >= 0 && vistos.Add(r.Index))
                    res.Add(r);
            }
            if (res.Count == 0 && _dgvRelatorio.SelectedCells.Count > 0)
            {
                foreach (DataGridViewCell c in _dgvRelatorio.SelectedCells)
                {
                    if (c.RowIndex >= 0 && vistos.Add(c.RowIndex))
                        res.Add(_dgvRelatorio.Rows[c.RowIndex]);
                }
            }
            res.Sort(delegate(DataGridViewRow a, DataGridViewRow b) { return a.Index.CompareTo(b.Index); });
            return res;
        }

        private void RecarregarTabelaRelatorioPreservandoPosicao(string serialFoco)
        {
            if (_dgvRelatorio == null)
            {
                CarregarTabelaRelatorio();
                return;
            }
            int firstRow = (_dgvRelatorio.FirstDisplayedScrollingRowIndex >= 0) ? _dgvRelatorio.FirstDisplayedScrollingRowIndex : 0;
            int hOffset = _dgvRelatorio.HorizontalScrollingOffset;

            CarregarTabelaRelatorio();

            try
            {
                if (_dgvRelatorio.Rows.Count > 0)
                {
                    int target = Math.Max(0, Math.Min(firstRow, _dgvRelatorio.Rows.Count - 1));
                    _dgvRelatorio.FirstDisplayedScrollingRowIndex = target;
                }
                if (hOffset >= 0)
                    _dgvRelatorio.HorizontalScrollingOffset = hOffset;

                if (!string.IsNullOrWhiteSpace(serialFoco) && _dgvRelatorio.Columns.Contains("SerialNumber"))
                {
                    for (int i = 0; i < _dgvRelatorio.Rows.Count; i++)
                    {
                        string snRow = Convert.ToString(_dgvRelatorio.Rows[i].Cells["SerialNumber"].Value) ?? "";
                        if (string.Equals(snRow.Trim(), serialFoco.Trim(), StringComparison.OrdinalIgnoreCase))
                        {
                            _dgvRelatorio.ClearSelection();
                            _dgvRelatorio.Rows[i].Selected = true;
                            break;
                        }
                    }
                }
            }
            catch { }
            AtualizarContadorSelecaoRelatorio();
        }

        private void BtnCopiarSelecaoRelatorio_Click(object sender, EventArgs e)
        {
            if (_dgvRelatorio == null || _dgvRelatorio.Rows.Count == 0)
            {
                KansaiDialog.Info(this, "Kansai — Relatórios", "Nenhuma linha carregada para copiar.");
                return;
            }

            List<int> indices = new List<int>();
            HashSet<int> vistos = new HashSet<int>();
            foreach (DataGridViewRow r in _dgvRelatorio.SelectedRows)
            {
                if (r.Index >= 0 && vistos.Add(r.Index)) indices.Add(r.Index);
            }
            if (indices.Count == 0)
            {
                foreach (DataGridViewCell c in _dgvRelatorio.SelectedCells)
                {
                    if (c.RowIndex >= 0 && vistos.Add(c.RowIndex)) indices.Add(c.RowIndex);
                }
            }

            if (indices.Count == 0)
            {
                KansaiDialog.Aviso(this, "Kansai — Copiar Seleção", "Selecione uma ou mais linhas na tabela antes de copiar.");
                return;
            }

            indices.Sort();
            StringBuilder sb = new StringBuilder();
            for (int r = 0; r < indices.Count; r++)
            {
                DataGridViewRow row = _dgvRelatorio.Rows[indices[r]];
                bool primeiro = true;
                for (int c = 0; c < _dgvRelatorio.Columns.Count; c++)
                {
                    if (_dgvRelatorio.Columns[c].Name == "#") continue;
                    if (!primeiro) sb.Append('\t');
                    string val = Convert.ToString(row.Cells[c].Value) ?? "";
                    sb.Append(val.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' '));
                    primeiro = false;
                }
                if (r < indices.Count - 1) sb.AppendLine();
            }

            try
            {
                if (!FloatingBarForm.DefinirClipboardSeguro(sb.ToString()))
                    Clipboard.SetText(sb.ToString());
                if (_btnCopiarSelecao != null)
                {
                    _btnCopiarSelecao.Text = string.Format("✓ Copiadas ({0})", indices.Count);
                    _btnCopiarSelecao.BackColor = UiTheme.SuccessGreen;
                    if (_timerResetCopiar == null)
                    {
                        _timerResetCopiar = new System.Windows.Forms.Timer();
                        _timerResetCopiar.Interval = 1800;
                        _timerResetCopiar.Tick += delegate(object ts, EventArgs te)
                        {
                            if (_timerResetCopiar != null) _timerResetCopiar.Stop();
                            if (_btnCopiarSelecao != null && !_btnCopiarSelecao.IsDisposed)
                            {
                                _btnCopiarSelecao.Text = "Copiar Seleção";
                                _btnCopiarSelecao.BackColor = Color.FromArgb(2, 132, 199);
                            }
                        };
                    }
                    _timerResetCopiar.Stop();
                    _timerResetCopiar.Start();
                }
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao copiar", "Não foi possível copiar para a área de transferência:\r\n" + ex.Message);
            }
        }

        private void CopiarSomenteSeriaisRelatorio()
        {
            if (_dgvRelatorio == null || !_dgvRelatorio.Columns.Contains("SerialNumber")) return;
            List<DataGridViewRow> sel = ObterLinhasSelecionadasRelatorio();
            if (sel.Count == 0)
            {
                KansaiDialog.Info(this, "Kansai — Copiar S/Ns", "Selecione uma ou mais linhas na tabela primeiro.");
                return;
            }
            List<string> seriais = new List<string>();
            HashSet<string> vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sel.Count; i++)
            {
                string sn = (Convert.ToString(sel[i].Cells["SerialNumber"].Value) ?? "").Trim();
                if (!string.IsNullOrEmpty(sn) && vistos.Add(sn))
                    seriais.Add(sn);
            }
            if (seriais.Count == 0)
            {
                KansaiDialog.Info(this, "Kansai — Copiar S/Ns", "As linhas selecionadas não possuem Número de Série preenchido.");
                return;
            }
            string texto = string.Join(", ", seriais.ToArray());
            try
            {
                FloatingBarForm.DefinirClipboardSeguro(texto);
                if (_btnCopiarSelecao != null)
                {
                    _btnCopiarSelecao.Text = string.Format("✓ {0} S/N(s)!", seriais.Count);
                    _btnCopiarSelecao.BackColor = UiTheme.SuccessGreen;
                    if (_timerResetCopiar != null) { _timerResetCopiar.Stop(); _timerResetCopiar.Start(); }
                }
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao copiar", "Não foi possível copiar os S/Ns:\r\n" + ex.Message);
            }
        }

        private void ExcluirLinhaSelecionadaAtalho()
        {
            if (_dgvRelatorio == null || (_chkBuscarTodas != null && _chkBuscarTodas.Checked)) return;
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave)) return;
            List<DataGridViewRow> sel = ObterLinhasSelecionadasRelatorio();
            if (sel.Count != 1) return;
            DataGridViewRow row = sel[0];

            string sn = _dgvRelatorio.Columns.Contains("SerialNumber") ? (Convert.ToString(row.Cells["SerialNumber"].Value) ?? "").Trim() : "";
            string host = _dgvRelatorio.Columns.Contains("Hostname") ? (Convert.ToString(row.Cells["Hostname"].Value) ?? "").Trim() : "";
            string data = _dgvRelatorio.Columns.Contains("DataColeta") ? (Convert.ToString(row.Cells["DataColeta"].Value) ?? "").Trim() : "";

            if (_modoConferenciaXlsx)
            {
                if (!HardwareService.SerialEhValido(sn)) return;
                bool sim = KansaiDialog.Confirmar(this,
                    "Kansai — Excluir / Desmarcar",
                    string.Format("Deseja remover/desmarcar o equipamento S/N '{0}'?\r\n\r\n• Se for NOVO: a linha será excluída do .xlsx.\r\n• Se for oficial da escola: volta para Pendente (sem apagar a linha oficial).\r\n• Também remove do CSV da escola, se existir.", sn),
                    "Excluir / Desmarcar", "Cancelar", true);
                if (!sim) return;

                bool remNovo; string errX;
                ExcelSyncService.RemoverOuDesmarcarNoXlsx(_pastaRelatorios, chave, sn, out remNovo, out errX);
                CsvService.AtualizarOuExcluirLinha(_pastaRelatorios, chave, sn, host, "", "", "", true);
                RecarregarTabelaRelatorioPreservandoPosicao("");
            }
            else
            {
                bool temXlsx = ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave) && HardwareService.SerialEhValido(sn);
                string msg = temXlsx
                    ? string.Format("Deseja excluir permanentemente o equipamento '{0}' (S/N: {1}) do CSV?\r\n\r\nA marcação dele na planilha .xlsx vinculada também será removida/desmarcada.", host, sn)
                    : string.Format("Deseja excluir permanentemente o equipamento '{0}' (S/N: {1}) do CSV?", host, sn);
                if (!KansaiDialog.Confirmar(this, "Kansai — Excluir Registro", msg, "Excluir", "Cancelar", true)) return;

                if (CsvService.AtualizarOuExcluirLinha(_pastaRelatorios, chave, sn, host, data, "", "", true))
                {
                    if (temXlsx)
                    {
                        bool remNovo; string errX;
                        ExcelSyncService.RemoverOuDesmarcarNoXlsx(_pastaRelatorios, chave, sn, out remNovo, out errX);
                    }
                    RecarregarTabelaRelatorioPreservandoPosicao("");
                }
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.F))
            {
                if (_abaAtual != 3)
                    SelecionarAba(3);
                if (_abaAtual == 3 && _txtBuscaRelatorio != null)
                {
                    _txtBuscaRelatorio.Focus();
                    _txtBuscaRelatorio.SelectAll();
                }
                return true;
            }
            if (keyData == Keys.F5 && _abaAtual == 3)
            {
                RecarregarTabelaRelatorioPreservandoPosicao("");
                return true;
            }
            if (keyData == Keys.Delete && _abaAtual == 3 && _dgvRelatorio != null && _dgvRelatorio.Focused)
            {
                ExcluirLinhaSelecionadaAtalho();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private Label CriarLabelInfo(string texto, int x, int y, int w)
        {
            Label lbl = new Label();
            lbl.UseMnemonic = false;
            lbl.Text = texto;
            lbl.Font = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            lbl.ForeColor = UiTheme.TextPrimary;
            lbl.SetBounds(x, y, w, 20);
            return lbl;
        }

        private void DefinirEspacoMinimoGb(double valor)
        {
            double clamped = Math.Max(0.5, Math.Min(100.0, Math.Round(valor * 2.0) / 2.0));
            _espacoMinSelecionadoGb = clamped;
            _txtEspacoMinGb.Text = clamped.ToString("0.0", new CultureInfo("pt-BR"));
            if (!_carregandoUi) AtualizarStatusBarrasSalvar();

            for (int i = 0; i < _botoesPresetGb.Count; i++)
            {
                Button b = _botoesPresetGb[i];
                double bv = (double)b.Tag;
                bool ativo = Math.Abs(bv - clamped) < 0.01;
                if (ativo)
                {
                    b.BackColor = UiTheme.AccentBlue;
                    b.ForeColor = Color.White;
                    b.FlatAppearance.BorderColor = UiTheme.AccentBlue;
                }
                else
                {
                    b.BackColor = Color.White;
                    b.ForeColor = UiTheme.TextPrimary;
                    b.FlatAppearance.BorderColor = UiTheme.CardBorder;
                }
            }
        }

        private void LerEspacoDigitado()
        {
            string raw = (_txtEspacoMinGb.Text ?? "").Trim().Replace("GB", "").Replace("gb", "").Trim().Replace(',', '.');
            double parsed;
            if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out parsed) && parsed >= 0.5 && parsed <= 100.0)
            {
                DefinirEspacoMinimoGb(parsed);
            }
            else
            {
                DefinirEspacoMinimoGb(_espacoMinSelecionadoGb);
            }
        }

        private void AoAlterarOpcaoPainel()
        {
            AtualizarEstimativaTempo();
            MarcarAlteracaoPendente();
        }

        private void AtualizarEstimativaTempo()
        {
            if (_lblTempoResumo == null) return;
            TimeEstimator.EstimativaTempo est = TimeEstimator.Calcular(
                _equipInfo,
                _chkInstalarBm.Checked,
                ObterModoSelecionadoNaTela(),
                _chkRemoverPerfis.Checked,
                _chkTarefaSemanal.Checked,
                _chkForcarWifi.Checked,
                _chkEjetarPendrive.Checked,
                _config.EspacoMinimoGb);

            _lblTempoResumo.Text = "Tempo médio estimado: " + est.ResumoCurto;
            _lblTempoDetalhe.Text = est.Detalhe;
        }

        private void MarcarAlteracaoPendente()
        {
            if (_carregandoUi) return;
            AtualizarStatusBarrasSalvar();
        }

        private void AplicarMascaraWifi()
        {
            _wifiEditandoNovaSenha = false;
            _txtWifiNovaSenha.UseSystemPasswordChar = false;
            _txtWifiNovaSenha.ForeColor = UiTheme.TextMuted;
            _txtWifiNovaSenha.Text = MascaraWifiFake;
            _chkWifiMostrarNova.Checked = false;
            _chkWifiMostrarNova.Enabled = false;
        }

        private void AplicarMascaraLocal()
        {
            _localEditandoNovaSenha = false;
            _txtLocalNovaSenha.UseSystemPasswordChar = false;
            _txtLocalNovaSenha.ForeColor = UiTheme.TextMuted;
            _txtLocalNovaSenha.Text = MascaraWifiFake;
            _chkLocalMostrarNova.Checked = false;
            _chkLocalMostrarNova.Enabled = false;
        }

        private void AplicarMascaraLocal2()
        {
            if (_txtLocalNovaSenha2 == null) return;
            _local2EditandoNovaSenha = false;
            _txtLocalNovaSenha2.UseSystemPasswordChar = false;
            _txtLocalNovaSenha2.ForeColor = UiTheme.TextMuted;
            _txtLocalNovaSenha2.Text = MascaraWifiFake;
            _chkLocalMostrarNova2.Checked = false;
            _chkLocalMostrarNova2.Enabled = false;
        }

        private void AtualizarStatusWifiUi()
        {
            string ssid = WifiService.ObterSsidEfetivo(_config);
            string usrLocal = LocalAdminService.ObterUsuarioEfetivo(_config);
            string usrLocal2 = LocalAdminService.ObterUsuario2Efetivo(_config);
            _chkForcarWifi.Text = "Forçar Wi-Fi (" + ssid + ") e limpar redes";
            _chkTentarLocalAuto.Text = LocalAdminService.TemSenha2Configurada(_config)
                ? ("Tentar conta local auto (" + usrLocal + " / " + usrLocal2 + ")")
                : ("Tentar conta local automática (" + usrLocal + ")");
            _txtWifiSsid.Text = ssid;
            _txtLocalUsuario.Text = usrLocal;
            if (_txtLocalUsuario2 != null) _txtLocalUsuario2.Text = usrLocal2;
            AplicarMascaraWifi();
            AplicarMascaraLocal();
            AplicarMascaraLocal2();
            AtualizarLabelStatusCredenciais();
        }

        private void AtualizarLabelStatusCredenciais()
        {
            string ssid = WifiService.ObterSsidEfetivo(_config);
            string usrLocal = LocalAdminService.ObterUsuarioEfetivo(_config);
            string usrLocal2 = LocalAdminService.ObterUsuario2Efetivo(_config);
            bool temWifi = WifiService.TemSenhaConfigurada(_config);
            bool temLocal = LocalAdminService.TemSenhaConfigurada(_config);
            bool temLocal2 = LocalAdminService.TemSenha2Configurada(_config);
            string sWifi = temWifi ? ("Wi-Fi '" + ssid + "' OK") : ("Wi-Fi '" + ssid + "' sem senha");
            string sLoc1 = temLocal ? (usrLocal + " OK") : (usrLocal + " sem senha");
            string sLoc2 = temLocal2 ? (usrLocal2 + " OK") : (usrLocal2 + " sem senha");
            _lblWifiStatusSenha.Text = "Cofre (config.dat — zero senhas no .exe): " + sWifi + "  |  " + sLoc1 + "  |  " + sLoc2;
            _lblWifiStatusSenha.ForeColor = (temWifi || temLocal || temLocal2) ? UiTheme.SuccessGreen : UiTheme.WarningAmber;
        }

        private void CarregarDadosNaInterface()
        {
            _carregandoUi = true;
            try
            {
                _cboEscolaAtiva.Items.Clear();
                _lvEscolas.Items.Clear();

                EscolaConfig selecionada = null;
                for (int i = 0; i < _config.Escolas.Count; i++)
                {
                    EscolaConfig esc = _config.Escolas[i];
                    _cboEscolaAtiva.Items.Add(esc);
                    if (string.Equals(esc.Chave, _config.EscolaAtiva, StringComparison.OrdinalIgnoreCase))
                        selecionada = esc;

                    ListViewItem lvi = new ListViewItem(esc.Chave);
                    lvi.SubItems.Add(esc.NomeCompleto);
                    lvi.SubItems.Add(esc.UsuarioAdmin);
                    lvi.SubItems.Add(string.IsNullOrEmpty(esc.SenhaAdmin) ? "(vazia)" : "••••••");
                    lvi.Tag = esc;
                    _lvEscolas.Items.Add(lvi);
                }

                if (selecionada != null) _cboEscolaAtiva.SelectedItem = selecionada;
                else if (_cboEscolaAtiva.Items.Count > 0) _cboEscolaAtiva.SelectedIndex = 0;

                ModoLimpeza modo = _config.ObterModoLimpeza();
                _radLimpezaAuto.Checked = (modo == ModoLimpeza.Automatica);
                _radLimpezaForcar.Checked = (modo == ModoLimpeza.ForcarCompleta);
                _radLimpezaNao.Checked = (modo == ModoLimpeza.NaoLimpar);

                _chkInstalarBm.Checked = _config.InstalarBlueMonitorPadrao;
                _chkRemoverPerfis.Checked = _config.RemoverPerfisPadrao;
                _chkForcarWifi.Checked = _config.ForcarWifiPadrao;
                _chkTentarLocalAuto.Checked = _config.TentarContaLocalAuto;
                _chkEjetarPendrive.Checked = _config.EjetarPendriveAuto;
                _chkTarefaSemanal.Checked = false;
                _chkDesativarWidgets.Checked = _config.DesativarWidgetsPadrao;
                _chkDesativarCopilot.Checked = _config.DesativarCopilotPadrao;
                _chkLimparEmmcSec.Checked = _config.LimparEmmcSecundarioPadrao;
                if (_chkModoSoInventario != null) _chkModoSoInventario.Checked = _config.ModoSomenteInventario;
                if (_btnGerarOs != null) _btnGerarOs.Visible = _config.HabilitarGeradorOs;

                _txtNomeInstalador.Text = _config.NomeInstalador;
                _instManualUi = _config.InstaladorManual;
                DefinirEspacoMinimoGb(_config.EspacoMinimoGb);
                AtualizarStatusWifiUi();
                AtualizarResumoInstaladorUi();

                _radLimpezaAuto.Text = string.Format("Limpeza automática (somente se C:\\ < {0:0.#} GB livres)", _config.EspacoMinimoGb);
            }
            finally
            {
                _carregandoUi = false;
            }
            AtualizarStatusBarrasSalvar();
            AtualizarEstimativaTempo();
        }

        private void IniciarColetaHardwareAsync()
        {
            Thread t = new Thread(delegate()
            {
                try
                {
                    EquipamentoInfo info = HardwareService.ColetarInfo(_pastaBase, 6);
                    _equipInfo = info;
                    _hardwareColetado = true;
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            if (IsDisposed || Disposing) return;
                            AtualizarCardHardware();
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void AtualizarCardHardware()
        {
            _lblHost.Text = "PC: " + _equipInfo.Hostname;
            if (string.IsNullOrWhiteSpace(_equipInfo.SerialNumber))
            {
                _lblSerial.Text = "S/N: (não retornou — será anotado)";
                _lblSerial.ForeColor = UiTheme.WarningAmber;
            }
            else
            {
                _lblSerial.Text = "S/N: " + _equipInfo.SerialNumber;
                _lblSerial.ForeColor = UiTheme.TextPrimary;
            }

            _lblArm.Text = "Armazenamento: " + _equipInfo.Armazenamento;

            double minMb = _config.EspacoMinimoGb * 1024.0;
            if (_equipInfo.EspacoLivreMb >= 0)
            {
                double gbLivre = Math.Round(_equipInfo.EspacoLivreMb / 1024.0, 2);
                _lblEspaco.Text = string.Format(CultureInfo.InvariantCulture, "Espaço livre {0}:\\: {1:0.0} MB ({2:0.00} GB)", _equipInfo.UnidadeSistema, _equipInfo.EspacoLivreMb, gbLivre);
                _lblEspaco.ForeColor = (_equipInfo.EspacoLivreMb < minMb) ? UiTheme.DangerRed : UiTheme.SuccessGreen;
            }
            else
            {
                _lblEspaco.Text = "Espaço livre C:\\: indisponível";
            }

            _lblPendriveStatus.Text = string.IsNullOrEmpty(_equipInfo.UnidadePendrive)
                ? "Origem: Disco local/rede"
                : ("Origem: Pendrive " + _equipInfo.UnidadePendrive);

            AtualizarEstimativaTempo();
        }

        private ModoLimpeza ObterModoSelecionadoNaTela()
        {
            if (_radLimpezaForcar.Checked) return ModoLimpeza.ForcarCompleta;
            if (_radLimpezaNao.Checked) return ModoLimpeza.NaoLimpar;
            return ModoLimpeza.Automatica;
        }

        private bool TentarSalvarConfigSeguro()
        {
            if (ConfigStore.UltimaLeituraFalhouPorCriptografia && File.Exists(ConfigStore.ObterCaminhoConfig(_pastaBase)))
            {
                bool confirmar = KansaiDialog.Confirmar(
                    this,
                    "Kansai — Proteger config.dat existente",
                    "O arquivo config.dat atual não pôde ser lido neste hardware.\r\n\r\nDeseja criar um backup de recuperação (config.dat.bak_recovery_...) e gravar uma nova configuração vinculada a este dispositivo?",
                    "Criar Backup e Salvar",
                    "Cancelar",
                    true);
                if (!confirmar) return false;
                ConfigStore.AutorizarSobrescritaAposFalha();
            }
            try
            {
                ConfigStore.Salvar(_pastaBase, _config);
                return true;
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao Salvar", "Não foi possível salvar config.dat:\r\n" + ex.Message);
                return false;
            }
        }

        private void BtnSalvarPadraoPainel_Click(object sender, EventArgs e)
        {
            SalvarPainelInterno(true);
        }

        private bool SalvarPainelInterno(bool mostrarPopup)
        {
            EscolaConfig sel = _cboEscolaAtiva.SelectedItem as EscolaConfig;
            if (sel != null) _config.EscolaAtiva = sel.Chave;
            _config.ModoLimpezaPadrao = (int)ObterModoSelecionadoNaTela();
            _config.InstalarBlueMonitorPadrao = _chkInstalarBm.Checked;
            _config.RemoverPerfisPadrao = _chkRemoverPerfis.Checked;
            _config.ForcarWifiPadrao = _chkForcarWifi.Checked;
            _config.TentarContaLocalAuto = _chkTentarLocalAuto.Checked;
            _config.EjetarPendriveAuto = _chkEjetarPendrive.Checked;
            _config.InstalarTarefaSemanal = _chkTarefaSemanal.Checked;
            _config.DesativarWidgetsPadrao = _chkDesativarWidgets.Checked;
            _config.DesativarCopilotPadrao = _chkDesativarCopilot.Checked;
            _config.LimparEmmcSecundarioPadrao = _chkLimparEmmcSec.Checked;
            if (_chkModoSoInventario != null) _config.ModoSomenteInventario = _chkModoSoInventario.Checked;

            if (!TentarSalvarConfigSeguro()) return false;
            _ultimaEscolaAtivaRelatorio = "";
            CarregarDadosNaInterface();

            _lblStatusSalvoPainel.Text = "● Salvo! Próxima abertura já inicia com '" + (_config.EscolaAtiva ?? "") + "' e este padrão.";
            _lblStatusSalvoPainel.ForeColor = UiTheme.SuccessGreen;
            if (mostrarPopup)
                KansaiDialog.Sucesso(this, "Kansai — Configurações Salvas", "Configurações salvas com sucesso!\r\nAs próximas execuções já abrirão com este padrão salvo.");
            return true;
        }

        private void BtnSalvarConfig_Click(object sender, EventArgs e)
        {
            SalvarConfigInterno(true);
        }

        private bool SalvarConfigInterno(bool mostrarPopup)
        {
            LerEspacoDigitado();
            _config.NomeInstalador = _instManualUi
                ? (_txtNomeInstalador.Text ?? "").Trim()
                : (string.IsNullOrWhiteSpace(_txtNomeInstalador.Text) ? "Verificador.exe" : _txtNomeInstalador.Text.Trim());
            _config.InstaladorManual = _instManualUi;
            _config.EspacoMinimoGb = _espacoMinSelecionadoGb;

            string ssidDigitado = (_txtWifiSsid.Text ?? "").Trim();
            _config.WifiSsid = string.IsNullOrEmpty(ssidDigitado) ? WifiService.SsidPadrao : ssidDigitado;

            // Se o usuario digitou uma NOVA senha Wi-Fi, salva criptografada e volta para a mascara falsa!
            if (_wifiEditandoNovaSenha && !string.IsNullOrEmpty(_txtWifiNovaSenha.Text))
            {
                _config.WifiUsarSenhaPadrao = false;
                _config.WifiSenhaCustom = _txtWifiNovaSenha.Text;
            }

            string usrLocalDigitado = (_txtLocalUsuario.Text ?? "").Trim();
            _config.LocalAdminUsuario = string.IsNullOrEmpty(usrLocalDigitado) ? LocalAdminService.UsuarioPadrao : usrLocalDigitado;

            if (_localEditandoNovaSenha && !string.IsNullOrEmpty(_txtLocalNovaSenha.Text))
            {
                _config.LocalAdminUsarSenhaPadrao = false;
                _config.LocalAdminSenhaCustom = _txtLocalNovaSenha.Text;
            }

            if (_txtLocalUsuario2 != null)
            {
                string usrLocal2Digitado = (_txtLocalUsuario2.Text ?? "").Trim();
                _config.LocalAdminUsuario2 = string.IsNullOrEmpty(usrLocal2Digitado) ? LocalAdminService.UsuarioPadrao2 : usrLocal2Digitado;
                if (_local2EditandoNovaSenha && !string.IsNullOrEmpty(_txtLocalNovaSenha2.Text))
                {
                    _config.LocalAdminSenha2Custom = _txtLocalNovaSenha2.Text;
                }
            }

            if (!TentarSalvarConfigSeguro()) return false;
            _ultimaEscolaAtivaRelatorio = "";
            CarregarDadosNaInterface();
            AtualizarCardHardware();
            if (mostrarPopup)
                KansaiDialog.Sucesso(this, "Kansai — Configurações Salvas", "Configurações gerais salvas e criptografadas em config.dat!");
            return true;
        }

        private void BtnResetarWifiPadrao_Click(object sender, EventArgs e)
        {
            string ssidAtual = WifiService.ObterSsidEfetivo(_config);
            if (!KansaiDialog.Confirmar(
                this,
                "Kansai — Limpar Senha Wi-Fi",
                "Deseja realmente remover a senha salva da rede Wi-Fi '" + ssidAtual + "'?\r\n\r\nSerá necessário digitá-la novamente para reativar o Wi-Fi automático.",
                "Limpar Senha",
                "Cancelar",
                true))
            {
                return;
            }
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _config.WifiSsid = WifiService.SsidPadrao;
                _config.WifiUsarSenhaPadrao = false;
                _config.WifiSenhaCustom = "";
                if (!TentarSalvarConfigSeguro()) return;
                _txtWifiSsid.Text = _config.WifiSsid;
                AplicarMascaraWifi();
                _chkForcarWifi.Text = "Forçar Wi-Fi (" + _config.WifiSsid + ") e limpar redes";
                AtualizarLabelStatusCredenciais();
            }
            finally { _carregandoUi = ant; }
            AtualizarStatusBarrasSalvar();
            KansaiDialog.Sucesso(this, "Kansai — Senha Wi-Fi Removida", "A senha de Wi-Fi salva no pendrive foi limpa e o SSID voltou para '" + WifiService.SsidPadrao + "'.\r\nDigite uma nova senha e clique em 'Salvar Configurações' se quiser reativar o Wi-Fi automático.");
        }

        private void BtnResetarLocalPadrao_Click(object sender, EventArgs e)
        {
            string usrAtual = LocalAdminService.ObterUsuarioEfetivo(_config);
            if (!KansaiDialog.Confirmar(
                this,
                "Kansai — Limpar Senha " + usrAtual,
                "Deseja realmente remover a senha salva da conta '" + usrAtual + "'?\r\n\r\nSerá necessário digitá-la novamente para reativar o login automático.",
                "Limpar Senha",
                "Cancelar",
                true))
            {
                return;
            }
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _config.LocalAdminUsuario = LocalAdminService.UsuarioPadrao;
                _config.LocalAdminUsarSenhaPadrao = false;
                _config.LocalAdminSenhaCustom = "";
                if (!TentarSalvarConfigSeguro()) return;
                _txtLocalUsuario.Text = _config.LocalAdminUsuario;
                AplicarMascaraLocal();
                AtualizarStatusWifiUi();
            }
            finally { _carregandoUi = ant; }
            AtualizarStatusBarrasSalvar();
            KansaiDialog.Sucesso(this, "Kansai — Senha Removida", "A senha da conta '" + usrAtual + "' salva no pendrive foi limpa e o usuário voltou para '" + LocalAdminService.UsuarioPadrao + "'.\r\nDigite uma nova senha e clique em 'Salvar Configurações' se quiser reativar.");
        }

        private void BtnResetarLocal2Padrao_Click(object sender, EventArgs e)
        {
            string usr2Atual = LocalAdminService.ObterUsuario2Efetivo(_config);
            if (!KansaiDialog.Confirmar(
                this,
                "Kansai — Limpar Senha " + usr2Atual,
                "Deseja realmente remover a senha salva da conta '" + usr2Atual + "'?\r\n\r\nSerá necessário digitá-la novamente para reativar o fallback automático.",
                "Limpar Senha",
                "Cancelar",
                true))
            {
                return;
            }
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _config.LocalAdminUsuario2 = LocalAdminService.UsuarioPadrao2;
                _config.LocalAdminSenha2Custom = "";
                if (!TentarSalvarConfigSeguro()) return;
                if (_txtLocalUsuario2 != null) _txtLocalUsuario2.Text = _config.LocalAdminUsuario2;
                AplicarMascaraLocal2();
                AtualizarStatusWifiUi();
            }
            finally { _carregandoUi = ant; }
            AtualizarStatusBarrasSalvar();
            KansaiDialog.Sucesso(this, "Kansai — Senha Removida", "A senha da conta '" + usr2Atual + "' salva no pendrive foi limpa e o usuário voltou para '" + LocalAdminService.UsuarioPadrao2 + "'.\r\nDigite uma nova senha e clique em 'Salvar Configurações' se quiser reativar.");
        }

        private void BtnIniciarAtendimento_Click(object sender, EventArgs e)
        {
            EscolaConfig escola = _cboEscolaAtiva.SelectedItem as EscolaConfig;
            if (escola == null)
            {
                KansaiDialog.Aviso(this, "Kansai — Nenhuma Escola Cadastrada", "Nenhuma escola cadastrada. Vá até a aba 'Escolas' e cadastre uma escola primeiro.");
                SelecionarAba(1);
                return;
            }

            AppConfig configSessao = new AppConfig
            {
                EscolaAtiva = escola.Chave,
                NomeInstalador = _config.NomeInstalador,
                InstaladorManual = _config.InstaladorManual,
                EspacoMinimoGb = _config.EspacoMinimoGb,
                ModoLimpezaPadrao = (int)ObterModoSelecionadoNaTela(),
                InstalarBlueMonitorPadrao = _chkInstalarBm.Checked,
                RemoverPerfisPadrao = _chkRemoverPerfis.Checked,
                ForcarWifiPadrao = _chkForcarWifi.Checked,
                WifiSsid = _config.WifiSsid,
                WifiUsarSenhaPadrao = _config.WifiUsarSenhaPadrao,
                WifiSenhaCustom = _config.WifiSenhaCustom,
                TentarContaLocalAuto = _chkTentarLocalAuto.Checked,
                LocalAdminUsuario = _config.LocalAdminUsuario,
                LocalAdminUsarSenhaPadrao = _config.LocalAdminUsarSenhaPadrao,
                LocalAdminSenhaCustom = _config.LocalAdminSenhaCustom,
                EjetarPendriveAuto = _chkEjetarPendrive.Checked,
                InstalarTarefaSemanal = _chkTarefaSemanal.Checked,
                DesativarWidgetsPadrao = _chkDesativarWidgets.Checked,
                DesativarCopilotPadrao = _chkDesativarCopilot.Checked,
                LimparEmmcSecundarioPadrao = _chkLimparEmmcSec.Checked,
                ModoSomenteInventario = _chkModoSoInventario != null && _chkModoSoInventario.Checked,
                Escolas = _config.Escolas
            };

            Hide();
            using (QuickCheckForm popup = new QuickCheckForm(_pastaBase, configSessao, escola, _hardwareColetado ? _equipInfo : null))
            {
                popup.ShowDialog();
                _equipInfo = popup.EquipamentoColetado;
                _hardwareColetado = (_equipInfo != null);
                if (popup.EscolaSelecionada != null && !string.Equals(popup.EscolaSelecionada.Chave, escola.Chave, StringComparison.OrdinalIgnoreCase))
                {
                    escola = popup.EscolaSelecionada;
                    configSessao.EscolaAtiva = escola.Chave;
                    _config.EscolaAtiva = escola.Chave;
                    _ultimaEscolaAtivaRelatorio = "";
                }

                if (popup.AcaoEscolhida == AcaoPopupRapido.Confirmado)
                {
                    bool ok = AttendanceRunner.ExecutarAtendimento(
                        this,
                        _pastaBase,
                        configSessao,
                        escola,
                        _equipInfo,
                        popup.EstadoFisicoSelecionado,
                        configSessao.InstalarBlueMonitorPadrao,
                        configSessao.ObterModoLimpeza(),
                        configSessao.RemoverPerfisPadrao,
                        configSessao.InstalarTarefaSemanal,
                        configSessao.ForcarWifiPadrao,
                        configSessao.EjetarPendriveAuto);

                    if (ok)
                    {
                        _ignorandoFechamento = true;
                        Close();
                        return;
                    }
                }
            }
            Show();
            Activate();
        }

        private void BtnApenasCsv_Click(object sender, EventArgs e)
        {
            EscolaConfig escola = _cboEscolaAtiva.SelectedItem as EscolaConfig;
            if (escola == null)
            {
                KansaiDialog.Aviso(this, "Kansai — Nenhuma Escola Selecionada", "Cadastre e selecione uma escola primeiro na aba 'Escolas'.");
                SelecionarAba(1);
                return;
            }

            Hide();
            using (QuickCheckForm popup = new QuickCheckForm(_pastaBase, _config, escola, _hardwareColetado ? _equipInfo : null, true))
            {
                popup.ShowDialog();
                _equipInfo = popup.EquipamentoColetado;
                _hardwareColetado = (_equipInfo != null);
                if (popup.EscolaSelecionada != null && !string.Equals(popup.EscolaSelecionada.Chave, escola.Chave, StringComparison.OrdinalIgnoreCase))
                {
                    escola = popup.EscolaSelecionada;
                    _config.EscolaAtiva = escola.Chave;
                    _ultimaEscolaAtivaRelatorio = "";
                    CarregarDadosNaInterface();
                }

                if (popup.AcaoEscolhida == AcaoPopupRapido.Confirmado)
                {
                    try
                    {
                        ResultadoCsv res = AttendanceRunner.GravarCsv(_pastaRelatorios, escola, _equipInfo, popup.EstadoFisicoSelecionado);
                        Show();
                        Activate();
                        string extraXlsx = "";
                        if (!string.IsNullOrEmpty(res.XlsxResumo))
                            extraXlsx = "\r\nPlanilha oficial (.xlsx): " + res.XlsxResumo;
                        else if (!string.IsNullOrEmpty(res.XlsxErro))
                            extraXlsx = "\r\nAviso (.xlsx não atualizado): " + res.XlsxErro;
                        KansaiDialog.Sucesso(this, "Kansai — Inventário Salvo", "Registro salvo no CSV (" + res.Motivo + ")!\r\nArquivo: " + res.CaminhoCsv + extraXlsx);
                        return;
                    }
                    catch (Exception exCsv)
                    {
                        Show();
                        Activate();
                        KansaiDialog.Erro(this, "Kansai — Erro ao gravar CSV", "Não foi possível gravar no CSV (verifique se não está aberto no Excel):\r\n\r\n" + exCsv.Message);
                        return;
                    }
                }
            }
            Show();
            Activate();
        }

        private void AplicarMascaraSenhaEscola(bool possuiSenhaSalva)
        {
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _escolaEditandoNovaSenha = false;
                if (possuiSenhaSalva)
                {
                    _txtSenha.UseSystemPasswordChar = false;
                    _txtSenha.ForeColor = UiTheme.TextMuted;
                    _txtSenha.Text = MascaraWifiFake;
                    if (_lblSenhaEscolaDica != null)
                        _lblSenhaEscolaDica.Text = "Senha salva protegida — clique para substituir por uma nova.";
                }
                else
                {
                    _txtSenha.UseSystemPasswordChar = true;
                    _txtSenha.ForeColor = UiTheme.TextPrimary;
                    _txtSenha.Text = "";
                    if (_lblSenhaEscolaDica != null)
                        _lblSenhaEscolaDica.Text = "Nenhuma senha salva — digite para definir.";
                }
            }
            finally { _carregandoUi = ant; }
        }

        private void LvEscolas_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvEscolas.SelectedItems.Count == 0) return;
            EscolaConfig esc = _lvEscolas.SelectedItems[0].Tag as EscolaConfig;
            if (esc == null) return;
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _escolaEmEdicao = esc;
                _txtChave.Text = esc.Chave ?? "";
                _txtNomeCompleto.Text = esc.NomeCompleto ?? "";
                _txtEmail.Text = esc.UsuarioAdmin ?? "";
                _escolaBaseChave = (_txtChave.Text ?? "").Trim();
                _escolaBaseNome = (_txtNomeCompleto.Text ?? "").Trim();
                _escolaBaseEmail = (_txtEmail.Text ?? "").Trim();
            }
            finally { _carregandoUi = ant; }
            AplicarMascaraSenhaEscola(!string.IsNullOrEmpty(esc.SenhaAdmin));
            AtualizarStatusBarrasSalvar();
        }

        private void LimparCamposEscola()
        {
            bool ant = _carregandoUi;
            _carregandoUi = true;
            try
            {
                _escolaEmEdicao = null;
                _escolaEditandoNovaSenha = false;
                _txtChave.Text = "";
                _txtNomeCompleto.Text = "";
                _txtEmail.Text = "";
                _txtSenha.UseSystemPasswordChar = true;
                _txtSenha.ForeColor = UiTheme.TextPrimary;
                _txtSenha.Text = "";
                _escolaBaseChave = "";
                _escolaBaseNome = "";
                _escolaBaseEmail = "";
                if (_lblSenhaEscolaDica != null)
                    _lblSenhaEscolaDica.Text = "A senha salva fica oculta e protegida (modo somente escrita).";
                if (_lvEscolas != null && _lvEscolas.SelectedItems.Count > 0)
                    _lvEscolas.SelectedItems.Clear();
            }
            finally { _carregandoUi = ant; }
            AtualizarStatusBarrasSalvar();
            _txtChave.Focus();
        }

        private void BtnSalvarEscola_Click(object sender, EventArgs e)
        {
            SalvarEscolaInterno(true);
        }

        private bool SalvarEscolaInterno(bool mostrarPopup)
        {
            string chave = (_txtChave.Text ?? "").Trim();
            string nome = (_txtNomeCompleto.Text ?? "").Trim();
            string email = (_txtEmail.Text ?? "").Trim();
            string senhaDigitada = _txtSenha.Text ?? "";

            if (string.IsNullOrEmpty(chave))
            {
                KansaiDialog.Aviso(this, "Kansai — Apelido Obrigatório", "Informe o apelido da escola (ex.: Andre, Stefan).");
                return false;
            }
            if (chave.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                KansaiDialog.Aviso(this, "Kansai — Apelido Inválido", "O apelido não pode conter caracteres inválidos para nome de arquivo (\\ / : * ? \" < > |).");
                return false;
            }
            if (string.IsNullOrEmpty(nome)) nome = chave;

            // Atualiza a escola selecionada em edicao (evita criar duplicata ao alterar Apelido/E-mail/Senha!)
            EscolaConfig existente = _escolaEmEdicao;
            if (existente == null && !string.IsNullOrEmpty(_escolaBaseChave))
            {
                for (int i = 0; i < _config.Escolas.Count; i++)
                {
                    if (string.Equals(_config.Escolas[i].Chave, _escolaBaseChave, StringComparison.OrdinalIgnoreCase))
                    {
                        existente = _config.Escolas[i];
                        break;
                    }
                }
            }
            if (existente == null)
            {
                for (int i = 0; i < _config.Escolas.Count; i++)
                {
                    if (string.Equals(_config.Escolas[i].Chave, chave, StringComparison.OrdinalIgnoreCase))
                    {
                        existente = _config.Escolas[i];
                        break;
                    }
                }
            }

            // Impede renomear uma escola para o apelido de OUTRA escola ja existente
            for (int i = 0; i < _config.Escolas.Count; i++)
            {
                if (_config.Escolas[i] != existente
                    && string.Equals(_config.Escolas[i].Chave, chave, StringComparison.OrdinalIgnoreCase))
                {
                    KansaiDialog.Aviso(this, "Kansai — Apelido Já Existe", "Já existe outra escola cadastrada com o apelido '" + chave + "'. Escolha outro apelido.");
                    return false;
                }
            }

            if (existente == null)
            {
                _config.Escolas.Add(new EscolaConfig
                {
                    Chave = chave,
                    NomeCompleto = nome,
                    UsuarioAdmin = email,
                    SenhaAdmin = senhaDigitada
                });
            }
            else
            {
                string chaveAntiga = existente.Chave;
                existente.Chave = chave;
                existente.NomeCompleto = nome;
                existente.UsuarioAdmin = email;
                // Modo somente escrita: so substitui a senha se o usuario realmente digitou uma nova!
                if (_escolaEditandoNovaSenha && !string.IsNullOrEmpty(senhaDigitada))
                {
                    existente.SenhaAdmin = senhaDigitada;
                }
                if (string.Equals(_config.EscolaAtiva, chaveAntiga, StringComparison.OrdinalIgnoreCase))
                    _config.EscolaAtiva = chave;
            }

            if (string.IsNullOrEmpty(_config.EscolaAtiva))
                _config.EscolaAtiva = chave;

            if (!TentarSalvarConfigSeguro()) return false;
            _ultimaEscolaAtivaRelatorio = "";
            CarregarDadosNaInterface();
            LimparCamposEscola();
            if (mostrarPopup)
                KansaiDialog.Sucesso(this, "Kansai — Escola Salva", "Escola salva com criptografia em config.dat!");
            return true;
        }

        private void BtnExcluirEscola_Click(object sender, EventArgs e)
        {
            if (_lvEscolas.SelectedItems.Count == 0) return;
            EscolaConfig esc = _lvEscolas.SelectedItems[0].Tag as EscolaConfig;
            if (esc == null) return;

            if (!KansaiDialog.Confirmar(this, "Kansai — Excluir Escola", "Excluir a escola '" + esc.Chave + "' do cadastro?", "Excluir", "Cancelar", true))
                return;

            _config.Escolas.Remove(esc);
            if (string.Equals(_config.EscolaAtiva, esc.Chave, StringComparison.OrdinalIgnoreCase))
                _config.EscolaAtiva = _config.Escolas.Count > 0 ? _config.Escolas[0].Chave : "";

            if (!TentarSalvarConfigSeguro()) return;
            _ultimaEscolaAtivaRelatorio = "";
            CarregarDadosNaInterface();
            LimparCamposEscola();
        }

        private void AtualizarInfoLicencaUi()
        {
            if (_lblLicencaInfo == null) return;
            _lblLicencaInfo.Text = "Open Source (Licença MIT)  •  github.com/obemfica/Kansai-OSS";
        }

        private void AtualizarVisualBotaoUpdateHeader(string novaVersao)
        {
            if (_btnAtualizarHeader == null || string.IsNullOrWhiteSpace(novaVersao)) return;
            _btnAtualizarHeader.Text = "↑ v" + novaVersao;
            _btnAtualizarHeader.BackColor = Color.FromArgb(16, 185, 129);
            _btnAtualizarHeader.ForeColor = Color.White;
            _btnAtualizarHeader.FlatAppearance.BorderColor = Color.FromArgb(110, 231, 183);
            if (_ttGeral != null)
                _ttGeral.SetToolTip(_btnAtualizarHeader, "Nova versão v" + novaVersao + " disponível! Clique para baixar no GitHub Releases.");
        }

        private void VerificarAtualizacaoManual()
        {
            if (_btnAtualizarHeader != null)
            {
                _btnAtualizarHeader.Enabled = false;
                _btnAtualizarHeader.Text = "Verificando...";
            }

            Thread t = new Thread(delegate()
            {
                InfoAtualizacaoDisponivel info = UpdateService.VerificarNovaVersaoAgora();
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            if (IsDisposed || Disposing) return;
                            if (_btnAtualizarHeader != null)
                            {
                                _btnAtualizarHeader.Enabled = true;
                                if (info.Sucesso && info.TemAtualizacao)
                                    AtualizarVisualBotaoUpdateHeader(info.Versao);
                                else
                                    _btnAtualizarHeader.Text = "Atualizar";
                            }

                            if (!info.Sucesso)
                            {
                                KansaiDialog.Aviso(this, "Kansai — Atualizações", info.Erro ?? "Não foi possível verificar atualizações agora.");
                            }
                            else if (info.TemAtualizacao)
                            {
                                _popupUpdateExibido = true;
                                ExibirPopupNovaVersao(info);
                            }
                            else
                            {
                                KansaiDialog.Sucesso(this,
                                    "Kansai — Atualizações",
                                    "Você já está na versão mais recente (v" + UpdateConfig.VersaoAtual + ")!");
                            }
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void ExibirPopupNovaVersao(InfoAtualizacaoDisponivel info)
        {
            if (info == null || string.IsNullOrWhiteSpace(info.Versao)) return;
            bool abrir = KansaiDialog.Confirmar(
                this,
                "Kansai — Nova Versão Disponível",
                string.Format("A versão v{0} já está disponível no GitHub Releases (você está na v{1}).\r\n\r\nDeseja abrir a página oficial para baixar?",
                    info.Versao, UpdateConfig.VersaoAtual),
                "Baixar Agora",
                "Agora não",
                false);
            if (abrir)
            {
                string url = !string.IsNullOrWhiteSpace(info.UrlPaginaRelease)
                    ? info.UrlPaginaRelease
                    : UpdateService.ObterUrlReleasesPadrao();
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo(url);
                    psi.UseShellExecute = true;
                    Process.Start(psi);
                }
                catch { }
            }
        }

        private void BtnImportarJson_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Arquivo escolas.json (*.json)|*.json";
                if (ofd.ShowDialog() != DialogResult.OK) return;

                try
                {
                    int qtd = ConfigStore.ImportarEscolasJsonLegado(ofd.FileName, _config);
                    if (!TentarSalvarConfigSeguro()) return;
                    CarregarDadosNaInterface();
                    KansaiDialog.Sucesso(this, "Kansai — Importação Concluída", qtd + " escola(s) importada(s) e criptografada(s) com sucesso!");
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro ao Importar", "Erro ao importar:\r\n" + ex.Message);
                }
            }
        }

        private string ObterChaveEscolaAtivaAtual()
        {
            if (_cboEscolaAtiva != null)
            {
                EscolaConfig sel = _cboEscolaAtiva.SelectedItem as EscolaConfig;
                if (sel != null && !string.IsNullOrWhiteSpace(sel.Chave))
                    return sel.Chave.Trim();
            }
            EscolaConfig escCfg = _config != null ? _config.ObterEscolaAtiva() : null;
            return (escCfg != null && !string.IsNullOrWhiteSpace(escCfg.Chave)) ? escCfg.Chave.Trim() : "";
        }

        private int EncontrarItemRelatorioIgnoreCase(string nomeArquivoEsperado)
        {
            if (string.IsNullOrWhiteSpace(nomeArquivoEsperado) || _cboRelatorioEscola == null) return -1;
            for (int i = 0; i < _cboRelatorioEscola.Items.Count; i++)
            {
                string item = _cboRelatorioEscola.Items[i] as string;
                if (string.Equals(item, nomeArquivoEsperado, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return -1;
        }

        private void PnlLegendaConf_Paint(object sender, PaintEventArgs pe)
        {
            Graphics g = pe.Graphics;
            int w = _pnlLegendaConf.Width;
            int h = _pnlLegendaConf.Height;
            using (Pen border = new Pen(UiTheme.CardBorder, 1f))
                g.DrawRectangle(border, 0, 0, w - 1, h - 1);

            int totalWin = _cacheConferenciaXlsx != null ? _cacheConferenciaXlsx.TotalOficialWindows : 0;
            int feitos = _cacheConferenciaXlsx != null ? (_cacheConferenciaXlsx.Conferidos + _cacheConferenciaXlsx.Mudaram) : 0;
            int novos = _cacheConferenciaXlsx != null ? _cacheConferenciaXlsx.Novos : 0;
            int pct = totalWin > 0 ? (int)Math.Round((feitos * 100.0) / totalWin) : 0;

            // Barra de progresso compacta
            Rectangle barBg = new Rectangle(8, 6, 108, 12);
            using (SolidBrush brBg = new SolidBrush(Color.FromArgb(226, 232, 240)))
                g.FillRectangle(brBg, barBg);
            if (pct > 0)
            {
                int fillW = Math.Max(4, Math.Min(barBg.Width, (barBg.Width * pct) / 100));
                using (SolidBrush brFill = new SolidBrush(UiTheme.SuccessGreen))
                    g.FillRectangle(brFill, barBg.X, barBg.Y, fillW, barBg.Height);
            }
            using (Pen pBar = new Pen(Color.FromArgb(148, 163, 184), 1f))
                g.DrawRectangle(pBar, barBg);

            using (Font f = new Font("Segoe UI", 7.6f, FontStyle.Bold))
            using (SolidBrush brTxt = new SolidBrush(UiTheme.NavyDeep))
            {
                string txtProg = novos > 0
                    ? string.Format("Conferidos: {0}/{1} ({2}%) • +{3} {4}", feitos, totalWin, pct, novos, novos == 1 ? "novo" : "novos")
                    : string.Format("Conferidos: {0}/{1} ({2}%)", feitos, totalWin, pct);
                g.DrawString(txtProg, f, brTxt, 122, 5);
            }

            // Legenda das cores + dica de duplo clique
            int lx = 330;
            Color[] swatchCores = new Color[]
            {
                Color.FromArgb(220, 252, 231),
                Color.FromArgb(254, 249, 195),
                Color.FromArgb(219, 234, 254),
                Color.FromArgb(241, 245, 249)
            };
            Color[] swatchBordas = new Color[]
            {
                Color.FromArgb(22, 163, 74),
                Color.FromArgb(202, 138, 4),
                Color.FromArgb(37, 99, 235),
                Color.FromArgb(148, 163, 184)
            };
            string[] swatchTextos = new string[] { "Conferido", "Mudou", "Novo", "Pendente" };
            FiltroKpiRelatorio[] swatchFiltros = new FiltroKpiRelatorio[]
            {
                FiltroKpiRelatorio.Ok,
                FiltroKpiRelatorio.Defeitos,
                FiltroKpiRelatorio.Novos,
                FiltroKpiRelatorio.Alertas
            };
            using (Font fLeg = new Font("Segoe UI", 7.6f, FontStyle.Regular))
            using (Font fLegAtivo = new Font("Segoe UI", 7.6f, FontStyle.Bold))
            using (SolidBrush brLeg = new SolidBrush(UiTheme.TextPrimary))
            {
                for (int i = 0; i < 4; i++)
                {
                    bool ativo = (_filtroKpiAtivo == swatchFiltros[i]);
                    int itemW = swatchTextos[i].Length * 6 + 22;
                    _rectLegendaSwatches[i] = new Rectangle(lx - 2, 2, itemW, 20);
                    if (ativo)
                    {
                        using (SolidBrush bf = new SolidBrush(swatchCores[i]))
                            g.FillRectangle(bf, _rectLegendaSwatches[i]);
                        using (Pen pa = new Pen(swatchBordas[i], 1.5f))
                            g.DrawRectangle(pa, _rectLegendaSwatches[i]);
                    }
                    using (SolidBrush bs = new SolidBrush(swatchCores[i]))
                        g.FillRectangle(bs, lx, 6, 12, 12);
                    using (Pen ps = new Pen(swatchBordas[i], 1f))
                        g.DrawRectangle(ps, lx, 6, 12, 12);
                    g.DrawString(swatchTextos[i], ativo ? fLegAtivo : fLeg, brLeg, lx + 15, 5);
                    lx += swatchTextos[i].Length * 6 + 28;
                }
            }
            using (Font fTip = new Font("Segoe UI", 7.4f, FontStyle.Italic))
            using (SolidBrush brTip = new SolidBrush(UiTheme.TextMuted))
            {
                g.DrawString("duplo clique atualiza", fTip, brTip, w - 122, 6);
            }
        }

        private void PnlLegendaConf_MouseClick(object sender, MouseEventArgs e)
        {
            FiltroKpiRelatorio[] swatchFiltros = new FiltroKpiRelatorio[]
            {
                FiltroKpiRelatorio.Ok,
                FiltroKpiRelatorio.Defeitos,
                FiltroKpiRelatorio.Novos,
                FiltroKpiRelatorio.Alertas
            };
            for (int i = 0; i < 4; i++)
            {
                if (_rectLegendaSwatches[i].Contains(e.Location))
                {
                    SelecionarFiltroKpiRelatorio(swatchFiltros[i]);
                    if (_pnlLegendaConf != null) _pnlLegendaConf.Invalidate();
                    return;
                }
            }
        }

        private string ObterChaveEscolaRelatorioAtual()
        {
            string item = (_cboRelatorioEscola != null) ? (_cboRelatorioEscola.SelectedItem as string) : null;
            if (!string.IsNullOrWhiteSpace(item))
                return item.EndsWith(".csv", StringComparison.OrdinalIgnoreCase) ? Path.GetFileNameWithoutExtension(item) : item.Trim();
            return ObterChaveEscolaAtivaAtual();
        }

        private void AtualizarBotoesXlsxRelatorio()
        {
            bool modoTodas = (_chkBuscarTodas != null && _chkBuscarTodas.Checked);
            string chave = ObterChaveEscolaRelatorioAtual();
            bool temXlsx = !modoTodas && !string.IsNullOrWhiteSpace(chave) && ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave);
            bool temCsv = !modoTodas && !string.IsNullOrWhiteSpace(chave) && File.Exists(Path.Combine(_pastaRelatorios, chave + ".csv"));
            bool temOrig = temXlsx && File.Exists(ExcelSyncService.ObterCaminhoBackupOriginal(_pastaRelatorios, chave));

            if (_btnModoCsv != null)
            {
                bool csvAtivo = !_modoConferenciaXlsx || modoTodas;
                _btnModoCsv.BackColor = csvAtivo ? UiTheme.NavyDeep : Color.White;
                _btnModoCsv.ForeColor = csvAtivo ? Color.White : UiTheme.NavyMid;
                _btnModoCsv.FlatAppearance.BorderColor = csvAtivo ? UiTheme.NavyDeep : UiTheme.CardBorder;
            }
            if (_btnModoConferencia != null)
            {
                _btnModoConferencia.Enabled = !modoTodas && !string.IsNullOrWhiteSpace(chave);
                bool confAtivo = !modoTodas && _modoConferenciaXlsx && temXlsx;
                _btnModoConferencia.BackColor = confAtivo ? UiTheme.NavyDeep : Color.White;
                _btnModoConferencia.ForeColor = confAtivo ? Color.White : (temXlsx ? UiTheme.NavyMid : UiTheme.TextMuted);
                _btnModoConferencia.FlatAppearance.BorderColor = confAtivo ? UiTheme.NavyDeep : UiTheme.CardBorder;
            }
            if (_btnMenuXlsx != null)
            {
                _btnMenuXlsx.Enabled = !modoTodas && !string.IsNullOrWhiteSpace(chave);
                if (temXlsx)
                {
                    _btnMenuXlsx.Text = "Planilha .xlsx ▾";
                    _btnMenuXlsx.BackColor = Color.FromArgb(236, 253, 245);
                    _btnMenuXlsx.ForeColor = Color.FromArgb(6, 95, 70);
                    _btnMenuXlsx.FlatAppearance.BorderColor = Color.FromArgb(52, 211, 153);
                    if (_ttRel != null)
                        _ttRel.SetToolTip(_btnMenuXlsx, "Planilha vinculada (" + chave + ".xlsx) — clique para sincronizar, abrir, exportar, trocar ou restaurar backup.");
                }
                else
                {
                    _btnMenuXlsx.Text = "Vincular .xlsx ▾";
                    _btnMenuXlsx.BackColor = UiTheme.SoftBlueBg;
                    _btnMenuXlsx.ForeColor = UiTheme.NavyDeep;
                    _btnMenuXlsx.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
                    if (_ttRel != null)
                        _ttRel.SetToolTip(_btnMenuXlsx, "Vincular planilha oficial (.xlsx) desta escola para conferência e grifo automático.");
                }
            }
            if (_miVincularXlsx != null)
            {
                _miVincularXlsx.Text = temXlsx ? "Trocar planilha oficial (.xlsx)..." : "Vincular planilha oficial (.xlsx)...";
                _miVincularXlsx.Enabled = !modoTodas && !string.IsNullOrWhiteSpace(chave);
            }
            if (_miSincronizarCsvXlsx != null)
                _miSincronizarCsvXlsx.Enabled = temXlsx && temCsv;
            if (_miAbrirXlsx != null)
                _miAbrirXlsx.Enabled = temXlsx;
            if (_miExportarXlsx != null)
                _miExportarXlsx.Enabled = temXlsx;
            if (_miRestaurarOrigXlsx != null)
                _miRestaurarOrigXlsx.Enabled = temOrig;

            if (_btnAbrirCsv != null) _btnAbrirCsv.Enabled = temCsv;
            if (_btnGerarOs != null) _btnGerarOs.Visible = _config.HabilitarGeradorOs;

            // Ajusta altura da grade e visibilidade do filtro de salas
            bool mostrarLegenda = !modoTodas && _modoConferenciaXlsx && temXlsx;
            if (_cboSalaConferencia != null) _cboSalaConferencia.Visible = mostrarLegenda;
            if (_pnlLegendaConf != null)
            {
                _pnlLegendaConf.Visible = mostrarLegenda;
                if (mostrarLegenda) _pnlLegendaConf.Invalidate();
            }
            if (_dgvRelatorio != null)
            {
                if (mostrarLegenda)
                {
                    _dgvRelatorio.Top = 94;
                    _dgvRelatorio.Height = 300;
                }
                else
                {
                    _dgvRelatorio.Top = 68;
                    _dgvRelatorio.Height = 326;
                }
            }

            string[] titulos = (mostrarLegenda)
                ? new string[] { "OFICIAL WINDOWS", "CONFERIDOS", "MUDOU STATUS/HOST", "PENDENTES" }
                : new string[] { "TOTAL EQUIPAMENTOS", "SEM DEFEITO (OK)", "COM DEFEITO", "COM ALERTA / OBS" };
            for (int i = 0; i < 4; i++)
            {
                if (_kpiTitulos[i] != null) _kpiTitulos[i].Text = titulos[i];
            }
        }

        private void BtnConfigurarOs_Click(object sender, EventArgs e)
        {
            using (Form dlg = new Form())
            {
                dlg.Text = "Kansai — Configurar Cabeçalho da O.S.";
                dlg.ClientSize = new Size(480, 344);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = UiTheme.BgCanvas;
                dlg.Font = new Font("Segoe UI", 9f);
                UiTheme.AplicarIcone(dlg);

                Panel hdr = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = UiTheme.NavyDeep };
                Label lh = new Label
                {
                    UseMnemonic = false,
                    Text = "Dados locais da O.S. (salvos somente no seu pendrive)",
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lh.SetBounds(14, 10, 452, 26);
                hdr.Controls.Add(lh);
                dlg.Controls.Add(hdr);

                CheckBox chkHab = new CheckBox
                {
                    Text = "Mostrar botão 'Gerar O.S.' na aba Relatórios",
                    Checked = _config.HabilitarGeradorOs,
                    Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
                    ForeColor = UiTheme.NavyDeep
                };
                chkHab.SetBounds(16, 56, 440, 22);

                Label lEmp = CriarLabelInfo("Empresa Prestadora:", 16, 86, 220);
                TextBox tEmp = new TextBox { Text = _config.OsEmpresa ?? "" };
                tEmp.SetBounds(16, 105, 250, 23);

                Label lCnpjEmp = CriarLabelInfo("CNPJ Prestadora:", 278, 86, 180);
                TextBox tCnpjEmp = new TextBox { Text = _config.OsEmpresaCnpj ?? "" };
                tCnpjEmp.SetBounds(278, 105, 186, 23);

                Label lCli = CriarLabelInfo("Cliente / Diretoria / URE:", 16, 134, 220);
                TextBox tCli = new TextBox { Text = _config.OsCliente ?? "" };
                tCli.SetBounds(16, 153, 250, 23);

                Label lCnpjCli = CriarLabelInfo("CNPJ Cliente:", 278, 134, 180);
                TextBox tCnpjCli = new TextBox { Text = _config.OsClienteCnpj ?? "" };
                tCnpjCli.SetBounds(278, 153, 186, 23);

                Label lTec = CriarLabelInfo("Nome do Técnico Responsável:", 16, 182, 320);
                TextBox tTec = new TextBox { Text = _config.OsTecnicoNome ?? "" };
                tTec.SetBounds(16, 201, 448, 23);

                Label lObj = CriarLabelInfo("Objetivo padrão da visita:", 16, 230, 320);
                TextBox tObj = new TextBox { Text = _config.OsObjetivo ?? "" };
                tObj.SetBounds(16, 249, 448, 23);

                Button btnSalvar = new Button
                {
                    Text = "Salvar Dados da O.S.",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSalvar.FlatAppearance.BorderSize = 0;
                btnSalvar.SetBounds(216, 292, 156, 34);

                Button btnCancelar = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextMuted,
                    FlatStyle = FlatStyle.Flat
                };
                btnCancelar.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCancelar.SetBounds(380, 292, 84, 34);
                btnCancelar.Click += delegate(object cs, EventArgs ce) { dlg.Close(); };

                btnSalvar.Click += delegate(object ss, EventArgs se)
                {
                    _config.HabilitarGeradorOs = chkHab.Checked;
                    _config.OsEmpresa = (tEmp.Text ?? "").Trim();
                    _config.OsEmpresaCnpj = (tCnpjEmp.Text ?? "").Trim();
                    _config.OsCliente = (tCli.Text ?? "").Trim();
                    _config.OsClienteCnpj = (tCnpjCli.Text ?? "").Trim();
                    _config.OsTecnicoNome = (tTec.Text ?? "").Trim();
                    _config.OsObjetivo = (tObj.Text ?? "").Trim();
                    if (TentarSalvarConfigSeguro())
                    {
                        if (_btnGerarOs != null) _btnGerarOs.Visible = _config.HabilitarGeradorOs;
                        dlg.Close();
                        KansaiDialog.Sucesso(this, "Kansai — O.S. Configurada", "Configurações da O.S. salvas no seu config.dat!");
                    }
                };

                dlg.Controls.AddRange(new Control[] { chkHab, lEmp, tEmp, lCnpjEmp, tCnpjEmp, lCli, tCli, lCnpjCli, tCnpjCli, lTec, tTec, lObj, tObj, btnSalvar, btnCancelar });
                dlg.ShowDialog(this);
            }
        }

        private void BtnGerarOs_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave))
            {
                KansaiDialog.Aviso(this, "Kansai — O.S.", "Selecione uma escola primeiro.");
                return;
            }
            string nomeExib = chave;
            if (_config != null && _config.Escolas != null)
            {
                for (int i = 0; i < _config.Escolas.Count; i++)
                {
                    if (string.Equals(_config.Escolas[i].Chave, chave, StringComparison.OrdinalIgnoreCase))
                    {
                        nomeExib = string.IsNullOrWhiteSpace(_config.Escolas[i].NomeCompleto) ? chave : _config.Escolas[i].NomeCompleto;
                        break;
                    }
                }
            }
            List<CsvLinha> linhasSelOs = null;
            if (!_modoConferenciaXlsx && (_chkBuscarTodas == null || !_chkBuscarTodas.Checked))
            {
                List<DataGridViewRow> rowsSel = ObterLinhasSelecionadasRelatorio();
                if (rowsSel.Count > 0)
                {
                    linhasSelOs = new List<CsvLinha>();
                    for (int i = 0; i < rowsSel.Count; i++)
                    {
                        DataGridViewRow r = rowsSel[i];
                        linhasSelOs.Add(new CsvLinha
                        {
                            Modelo = _dgvRelatorio.Columns.Contains("Modelo") ? (Convert.ToString(r.Cells["Modelo"].Value) ?? "") : "",
                            Hostname = _dgvRelatorio.Columns.Contains("Hostname") ? (Convert.ToString(r.Cells["Hostname"].Value) ?? "") : "",
                            SerialNumber = _dgvRelatorio.Columns.Contains("SerialNumber") ? (Convert.ToString(r.Cells["SerialNumber"].Value) ?? "") : "",
                            Armazenamento = _dgvRelatorio.Columns.Contains("Disco") ? (Convert.ToString(r.Cells["Disco"].Value) ?? "") : (_dgvRelatorio.Columns.Contains("Armazenamento") ? (Convert.ToString(r.Cells["Armazenamento"].Value) ?? "") : ""),
                            Problema = _dgvRelatorio.Columns.Contains("Problema") ? (Convert.ToString(r.Cells["Problema"].Value) ?? "") : "",
                            DataColeta = _dgvRelatorio.Columns.Contains("DataColeta") ? (Convert.ToString(r.Cells["DataColeta"].Value) ?? "") : "",
                            Observacao = _dgvRelatorio.Columns.Contains("Observacao") ? (Convert.ToString(r.Cells["Observacao"].Value) ?? "") : ""
                        });
                    }
                }
            }
            using (VisitReportForm vrf = new VisitReportForm(_pastaRelatorios, _config, chave, nomeExib, _cacheLinhasAtual, linhasSelOs))
                vrf.ShowDialog(this);
        }

        private void BtnSincronizarCsvXlsx_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave)) return;
            SincronizarCsvAtualParaXlsx(chave, false);
        }

        private void SincronizarCsvAtualParaXlsx(string chave, bool automaticoAoVincular)
        {
            string caminhoCsv = Path.Combine(_pastaRelatorios, chave + ".csv");
            if (!File.Exists(caminhoCsv))
            {
                if (!automaticoAoVincular)
                    KansaiDialog.Aviso(this, "Kansai — CSV Não Encontrado", "Não há arquivo CSV registrado para '" + chave + "' ainda.\r\n\r\nVerifique a aba CSV ou passe o pendrive nos equipamentos primeiro.");
                return;
            }
            char delim;
            List<CsvLinha> linhas = CsvService.LerLinhas(caminhoCsv, out delim);
            if (linhas.Count == 0)
            {
                if (!automaticoAoVincular)
                    KansaiDialog.Aviso(this, "Kansai — CSV Vazio", "Não há equipamentos registrados no CSV de '" + chave + "' para sincronizar com a planilha oficial.\r\n\r\nVerifique a aba CSV ou passe o pendrive nos equipamentos primeiro.");
                return;
            }

            if (automaticoAoVincular)
            {
                bool sim = KansaiDialog.Confirmar(this,
                    "Kansai — Sincronizar CSV existente?",
                    string.Format("Já existem {0} equipamento(s) salvos no relatório CSV de '{1}'.\r\n\r\nDeseja transferir todos eles agora para a planilha oficial (.xlsx), atualizando datas, observações (sem sobrescrever o texto antigo) e grifos?", linhas.Count, chave),
                    "Sincronizar Agora", "Agora Não", false);
                if (!sim) return;
            }

            ResultadoLoteSyncXlsx lote = ExcelSyncService.SincronizarLoteCsvParaXlsx(_pastaRelatorios, chave, linhas);
            if (!string.IsNullOrEmpty(lote.Erro))
            {
                KansaiDialog.Erro(this, "Kansai — Erro na Sincronização", "Não foi possível sincronizar o CSV para o .xlsx (verifique se o arquivo está aberto no Excel):\r\n\r\n" + lote.Erro);
                return;
            }

            AtualizarBotoesXlsxRelatorio();
            CarregarTabelaRelatorio();
            string semSn = lote.IgnoradosSemSerial > 0 ? string.Format("\r\n• Ignorados (sem S/N válido): {0}", lote.IgnoradosSemSerial) : "";
            KansaiDialog.Sucesso(this,
                "Kansai — Sincronização Concluída",
                string.Format("CSV sincronizado para relatorios\\base\\{0}.xlsx!\r\n\r\n• Conferidos (verde): {1}\r\n• Mudaram status/host (amarelo): {2}\r\n• Novos adicionados (azul): {3}{4}",
                    chave, lote.Conferidos, lote.Alterados, lote.Novos, semSn));
        }

        private void BtnRestaurarOrigXlsx_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave)) return;
            if (!KansaiDialog.Confirmar(this,
                "Kansai — Restaurar Backup Original",
                string.Format("Isso desfará todas as alterações e grifos feitos em relatorios\\base\\{0}.xlsx, voltando exatamente ao arquivo original (.orig.xlsx) importado.\r\n\r\nO arquivo CSV não será alterado. Deseja continuar?", chave),
                "Restaurar Original", "Cancelar", true))
                return;

            if (ExcelSyncService.RestaurarBackupOriginal(_pastaRelatorios, chave))
            {
                AtualizarBotoesXlsxRelatorio();
                CarregarTabelaRelatorio();
                KansaiDialog.Sucesso(this, "Kansai — Backup Restaurado", "A planilha oficial .xlsx voltou ao estado original importado.");
            }
            else
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao Restaurar", "Não foi possível restaurar (verifique se o .xlsx está aberto no Excel).");
            }
        }

        private void BtnVincularXlsx_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave))
            {
                KansaiDialog.Aviso(this, "Kansai — Selecione uma Escola", "Selecione ou cadastre uma escola primeiro.");
                return;
            }
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Selecionar planilha oficial (.xlsx) para '" + chave + "'";
                ofd.Filter = "Planilha Excel (*.xlsx)|*.xlsx";
                if (ofd.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    int qtd = ExcelSyncService.VincularPlanilhaOficial(_pastaRelatorios, chave, ofd.FileName);
                    _modoConferenciaXlsx = true;
                    _filtroKpiAtivo = FiltroKpiRelatorio.Todos;
                    _ultimaEscolaAtivaRelatorio = chave;
                    AtualizarAbaRelatorios();

                    string caminhoCsv = Path.Combine(_pastaRelatorios, chave + ".csv");
                    bool temCsvExistente = false;
                    if (File.Exists(caminhoCsv))
                    {
                        char dIgn;
                        temCsvExistente = CsvService.LerLinhas(caminhoCsv, out dIgn).Count > 0;
                    }

                    if (temCsvExistente)
                    {
                        SincronizarCsvAtualParaXlsx(chave, true);
                    }
                    else
                    {
                        KansaiDialog.Sucesso(this,
                            "Kansai — Planilha Oficial Vinculada",
                            string.Format("Planilha vinculada à escola '{0}'!\r\nTotal de linhas lidas: {1}\r\n\r\nBackup original salvo em relatorios\\base\\{0}.orig.xlsx.\r\nCada atendimento atualizará e grifará automaticamente relatorios\\base\\{0}.xlsx.", chave, qtd));
                    }
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro ao Vincular .xlsx", "Não foi possível ler a planilha .xlsx:\r\n" + ex.Message);
                }
            }
        }

        private void BtnAbrirXlsx_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            string caminho = ExcelSyncService.ObterCaminhoXlsxEscola(_pastaRelatorios, chave);
            if (!File.Exists(caminho)) return;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(caminho);
                psi.UseShellExecute = true;
                using (Process p = Process.Start(psi)) { }
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao Abrir", "Não foi possível abrir o arquivo .xlsx:\r\n" + ex.Message);
            }
        }

        private void BtnExportarXlsx_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            string origem = ExcelSyncService.ObterCaminhoXlsxEscola(_pastaRelatorios, chave);
            if (!File.Exists(origem)) return;
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Exportar cópia da planilha oficial grifada (.xlsx)";
                sfd.Filter = "Planilha Excel (*.xlsx)|*.xlsx";
                sfd.FileName = string.Format("{0}_Conferido_{1:yyyy-MM-dd}.xlsx", chave, DateTime.Now);
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    File.Copy(origem, sfd.FileName, true);
                    bool abrir = KansaiDialog.Confirmar(this,
                        "Kansai — Exportação Concluída",
                        "Planilha .xlsx grifada exportada com sucesso para:\r\n" + sfd.FileName,
                        "Abrir Pasta", "Fechar", false);
                    if (abrir)
                    {
                        try { Process.Start("explorer.exe", "/select,\"" + sfd.FileName + "\""); } catch { }
                    }
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro ao Exportar", "Não foi possível exportar o arquivo .xlsx:\r\n" + ex.Message);
                }
            }
        }

        private void BtnAbrirCsv_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave)) return;
            string caminho = Path.Combine(_pastaRelatorios, chave + ".csv");
            if (!File.Exists(caminho)) return;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(caminho);
                psi.UseShellExecute = true;
                using (Process p = Process.Start(psi)) { }
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao Abrir", "Não foi possível abrir o arquivo CSV:\r\n" + ex.Message);
            }
        }

        private void BtnManualRelatorio_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave))
            {
                KansaiDialog.Aviso(this, "Kansai — Selecione uma Escola", "Cadastre ou selecione uma escola primeiro.");
                return;
            }

            using (Form dlg = new Form())
            {
                dlg.Text = "Kansai — Cadastro Manual (" + chave + ")";
                dlg.ClientSize = new Size(440, 326);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = UiTheme.BgCanvas;
                dlg.Font = new Font("Segoe UI", 9f);
                UiTheme.AplicarIcone(dlg);

                Panel hdr = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = UiTheme.NavyDeep };
                Label lHdr = new Label
                {
                    UseMnemonic = false,
                    Text = "Cadastrar equipamento manual (ex.: não liga)",
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 10.2f, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lHdr.SetBounds(14, 10, 412, 26);
                hdr.Controls.Add(lHdr);
                dlg.Controls.Add(hdr);

                Label lMod = CriarLabelInfo("Modelo oficial:", 16, 58, 190);
                ComboBox cboMod = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 9f) };
                cboMod.Items.AddRange(HardwareService.ModelosOficiais);
                cboMod.SelectedIndex = 0;
                cboMod.SetBounds(16, 78, 260, 24);

                Label lArm = CriarLabelInfo("Armazenamento:", 290, 58, 130);
                TextBox txtArm = new TextBox { Font = new Font("Segoe UI", 9f), Text = "64eMMC" };
                txtArm.SetBounds(290, 78, 134, 24);
                cboMod.SelectedIndexChanged += delegate(object ms, EventArgs me)
                {
                    string m = Convert.ToString(cboMod.SelectedItem) ?? "";
                    if (m.Contains("128")) txtArm.Text = "128SSD";
                    else if (m.Contains("64")) txtArm.Text = "64eMMC";
                    else if (m.Contains("32")) txtArm.Text = "32eMMC";
                };

                Label lSn = CriarLabelInfo("Número de Série (S/N) *:", 16, 112, 200);
                TextBox txtSn = new TextBox { Font = new Font("Consolas", 9.5f, FontStyle.Bold) };
                txtSn.SetBounds(16, 132, 200, 24);

                Label lHost = CriarLabelInfo("Hostname (opcional):", 228, 112, 196);
                TextBox txtHost = new TextBox { Font = new Font("Segoe UI", 9f) };
                txtHost.SetBounds(228, 132, 196, 24);

                Label lProb = CriarLabelInfo("Condição / Problema:", 16, 166, 220);
                ComboBox cboProb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Font = new Font("Segoe UI", 9f) };
                cboProb.Items.AddRange(new object[]
                {
                    "Não liga",
                    "Inservível",
                    "Tela quebrada",
                    "Dano físico na carcaça",
                    "Falta teclas",
                    "Problema no teclado",
                    "Webcam com problema/sem webcam",
                    "Mancha na tela",
                    ""
                });
                cboProb.Text = "Não liga";
                cboProb.SetBounds(16, 186, 408, 24);

                Label lObs = CriarLabelInfo("Observação (opcional):", 16, 220, 220);
                TextBox txtObs = new TextBox { Font = new Font("Segoe UI", 9f) };
                txtObs.SetBounds(16, 240, 408, 24);

                Button btnSalvar = new Button
                {
                    Text = "Salvar Registro",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSalvar.FlatAppearance.BorderSize = 0;
                btnSalvar.SetBounds(196, 278, 132, 34);

                Button btnCancelar = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextMuted,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f)
                };
                btnCancelar.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCancelar.SetBounds(336, 278, 88, 34);
                btnCancelar.Click += delegate(object cs, EventArgs ce) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                btnSalvar.Click += delegate(object ss, EventArgs se)
                {
                    string sn = (txtSn.Text ?? "").Trim().ToUpperInvariant();
                    if (string.IsNullOrWhiteSpace(sn))
                    {
                        KansaiDialog.Aviso(dlg, "Kansai — S/N Obrigatório", "Informe o Número de Série (S/N) da etiqueta física.");
                        return;
                    }
                    try
                    {
                        EquipamentoInfo infoMan = new EquipamentoInfo
                        {
                            Modelo = Convert.ToString(cboMod.SelectedItem) ?? "OUTRO",
                            SerialNumber = sn,
                            Hostname = (txtHost.Text ?? "").Trim().ToUpperInvariant(),
                            Armazenamento = (txtArm.Text ?? "").Trim()
                        };
                        EscolaConfig escAlvo = new EscolaConfig { Chave = chave };
                        string probVal = (cboProb.Text ?? "").Trim();
                        string obsVal = (txtObs.Text ?? "").Trim();

                        ResultadoCsv res = CsvService.Registrar(
                            _pastaRelatorios, chave, infoMan.Modelo, infoMan.Hostname, infoMan.SerialNumber,
                            infoMan.Armazenamento, probVal, obsVal);
                        ResultadoSyncXlsx sx = ExcelSyncService.AtualizarPlanilhaOficialLocal(
                            _pastaRelatorios, chave, infoMan.Modelo, infoMan.Hostname, infoMan.SerialNumber,
                            probVal, obsVal);

                        dlg.DialogResult = DialogResult.OK;
                        dlg.Close();
                        AtualizarAbaRelatorios();

                        string extra = (sx != null && sx.PlanilhaVinculada)
                            ? ("\r\nPlanilha oficial (.xlsx): " + (string.IsNullOrEmpty(sx.Erro) ? sx.ResumoMudanca : sx.Erro))
                            : "";
                        KansaiDialog.Sucesso(this, "Kansai — Registro Manual Salvo", "Equipamento salvo com sucesso (" + res.Motivo + ")!" + extra);
                    }
                    catch (Exception ex)
                    {
                        KansaiDialog.Erro(dlg, "Kansai — Erro ao Salvar", ex.Message);
                    }
                };

                dlg.Controls.AddRange(new Control[] { lMod, cboMod, lArm, txtArm, lSn, txtSn, lHost, txtHost, lProb, cboProb, lObs, txtObs, btnSalvar, btnCancelar });
                dlg.AcceptButton = btnSalvar;
                dlg.CancelButton = btnCancelar;
                dlg.ShowDialog(this);
            }
        }

        private void AbrirModalEditarConferenciaXlsx(string chave, DataGridViewRow row)
        {
            List<DataGridViewRow> lista = new List<DataGridViewRow>();
            if (row != null) lista.Add(row);
            AbrirModalEditarConferenciaXlsx(chave, lista);
        }

        private void AbrirModalEditarConferenciaXlsx(string chave, List<DataGridViewRow> linhasAlvo)
        {
            if (linhasAlvo == null || linhasAlvo.Count == 0) return;
            bool ehLote = (linhasAlvo.Count > 1);

            List<DataGridViewRow> linhasValidas = new List<DataGridViewRow>();
            for (int i = 0; i < linhasAlvo.Count; i++)
            {
                DataGridViewRow r = linhasAlvo[i];
                string sn = _dgvRelatorio.Columns.Contains("SerialNumber") ? Convert.ToString(r.Cells["SerialNumber"].Value) : "";
                if (HardwareService.SerialEhValido(sn))
                    linhasValidas.Add(r);
            }

            if (linhasValidas.Count == 0)
            {
                KansaiDialog.Info(this, "Kansai — Conferência .xlsx", "Nenhum dos equipamentos selecionados possui S/N válido na planilha oficial para atualização automática.");
                return;
            }

            DataGridViewRow r0 = linhasValidas[0];
            string idVal = _dgvRelatorio.Columns.Contains("ID") ? Convert.ToString(r0.Cells["ID"].Value) : "";
            string salaVal = _dgvRelatorio.Columns.Contains("Sala / Descrição") ? Convert.ToString(r0.Cells["Sala / Descrição"].Value) : "";
            string modVal = _dgvRelatorio.Columns.Contains("Modelo") ? Convert.ToString(r0.Cells["Modelo"].Value) : "";
            string hostVal = _dgvRelatorio.Columns.Contains("Hostname") ? Convert.ToString(r0.Cells["Hostname"].Value) : "";
            string snVal = _dgvRelatorio.Columns.Contains("SerialNumber") ? Convert.ToString(r0.Cells["SerialNumber"].Value) : "";
            string stAtual = _dgvRelatorio.Columns.Contains("Status") ? Convert.ToString(r0.Cells["Status"].Value) : "";

            string statusEquipAtual = "Disponível";
            if (!ehLote && _cacheConferenciaXlsx != null && _cacheConferenciaXlsx.Itens != null)
            {
                for (int i = 0; i < _cacheConferenciaXlsx.Itens.Count; i++)
                {
                    if (string.Equals((_cacheConferenciaXlsx.Itens[i].SerialNumber ?? "").Trim(), snVal.Trim(), StringComparison.OrdinalIgnoreCase))
                    {
                        if (string.IsNullOrEmpty(idVal))
                            idVal = (_cacheConferenciaXlsx.Itens[i].IdControle ?? "").Trim();
                        string stIt = (_cacheConferenciaXlsx.Itens[i].StatusAtual ?? "").Trim();
                        if (string.IsNullOrEmpty(stIt)) stIt = (_cacheConferenciaXlsx.Itens[i].StatusAntes ?? "").Trim();
                        if (!string.IsNullOrEmpty(stIt)) statusEquipAtual = stIt;
                        break;
                    }
                }
            }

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
                dlg.Text = ehLote
                    ? string.Format("Kansai — Atualizar {0} Equipamentos ({1})", linhasValidas.Count, chave)
                    : ("Kansai — Atualizar na Planilha Oficial (" + chave + ")");
                int dlgH = ehLote ? 386 : 444;
                dlg.ClientSize = new Size(476, dlgH);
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
                    Text = ehLote
                        ? string.Format("Atualização em Lote — {0} equipamento(s) selecionado(s)", linhasValidas.Count)
                        : string.Format("S/N: {0}  •  ID: {1}  ({2})", snVal, string.IsNullOrEmpty(idVal) ? "-" : idVal, stAtual),
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9.6f, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lHdr.SetBounds(14, 7, 448, 20);
                Label lSub = new Label
                {
                    UseMnemonic = false,
                    Text = ehLote
                        ? "Os dados escolhidos abaixo serão aplicados a todos os itens selecionados."
                        : string.Format("{0}  —  {1}", modVal, string.IsNullOrEmpty(salaVal) ? "Sem sala definida" : salaVal),
                    ForeColor = UiTheme.AccentCyan,
                    Font = new Font("Segoe UI", 8.2f),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lSub.SetBounds(14, 28, 448, 18);
                hdr.Controls.AddRange(new Control[] { lHdr, lSub });
                dlg.Controls.Add(hdr);

                int y = 62;
                TextBox txtId = null;
                TextBox txtSala = null;
                TextBox txtMod = null;
                TextBox txtHost = null;

                if (!ehLote)
                {
                    Label lId = CriarLabelInfo("ID Controle:", 16, y, 100);
                    txtId = new TextBox { Text = idVal, Font = new Font("Segoe UI", 9f) };
                    txtId.SetBounds(16, y + 18, 104, 24);

                    Label lSala = CriarLabelInfo("Sala / Descrição:", 128, y, 330);
                    txtSala = new TextBox { Text = salaVal, Font = new Font("Segoe UI", 9f) };
                    txtSala.SetBounds(128, y + 18, 332, 24);
                    dlg.Controls.AddRange(new Control[] { lId, txtId, lSala, txtSala });
                    y += 48;

                    Label lMod = CriarLabelInfo("Modelo:", 16, y, 210);
                    txtMod = new TextBox { Text = modVal, Font = new Font("Segoe UI", 9f) };
                    txtMod.SetBounds(16, y + 18, 216, 24);

                    Label lHost = CriarLabelInfo("Hostname:", 240, y, 210);
                    txtHost = new TextBox { Text = hostVal, Font = new Font("Segoe UI", 9f) };
                    txtHost.SetBounds(240, y + 18, 220, 24);
                    dlg.Controls.AddRange(new Control[] { lMod, txtMod, lHost, txtHost });
                    y += 50;
                }
                else
                {
                    Label lSalaLote = CriarLabelInfo("Sala / Descrição (opcional — deixe vazio para manter a atual):", 16, y, 444);
                    txtSala = new TextBox { Text = "", Font = new Font("Segoe UI", 9f) };
                    txtSala.SetBounds(16, y + 18, 444, 24);
                    dlg.Controls.AddRange(new Control[] { lSalaLote, txtSala });
                    y += 50;
                }

                Label lSt = CriarLabelInfo("Status Oficial (coluna da planilha):", 16, y, 300);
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

                Label lDef = CriarLabelInfo("Defeito / Condição (gravado em Observação R — aceita digitar):", 16, y, 444);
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

                Label lObs = CriarLabelInfo("Observação extra (será anexada atrás do texto existente em R):", 16, y, 444);
                TextBox txtObs = new TextBox { Font = new Font("Segoe UI", 9f), Multiline = true, ScrollBars = ScrollBars.Vertical };
                txtObs.SetBounds(16, y + 19, 444, 62);
                y += 88;

                CheckBox chkCsv = new CheckBox
                {
                    Text = ehLote
                        ? "Também gravar/atualizar estes equipamentos no CSV da escola"
                        : "Também gravar/atualizar este equipamento no CSV da escola",
                    Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                    ForeColor = UiTheme.NavyDeep,
                    Checked = !string.Equals(cboStatus.Text, "Não localizado", StringComparison.OrdinalIgnoreCase)
                };
                chkCsv.SetBounds(16, y, 444, 22);
                y += 32;

                cboStatus.SelectedIndexChanged += delegate(object cs, EventArgs ce)
                {
                    string selTxt = (cboStatus.Text ?? "").Trim();
                    chkCsv.Checked = !string.Equals(selTxt, "Não localizado", StringComparison.OrdinalIgnoreCase);
                };

                Button btnExcluirXlsx = null;
                if (!ehLote)
                {
                    btnExcluirXlsx = new Button
                    {
                        Text = "Excluir / Desmarcar",
                        BackColor = Color.White,
                        ForeColor = UiTheme.DangerRed,
                        FlatStyle = FlatStyle.Flat,
                        Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                        Cursor = Cursors.Hand
                    };
                    btnExcluirXlsx.FlatAppearance.BorderColor = Color.FromArgb(235, 190, 190);
                    btnExcluirXlsx.SetBounds(16, y, 138, 34);
                    btnExcluirXlsx.Click += delegate(object es, EventArgs ee)
                    {
                        bool sim = KansaiDialog.Confirmar(dlg,
                            "Kansai — Excluir / Desmarcar",
                            string.Format("Deseja remover/desmarcar o equipamento S/N '{0}'?\r\n\r\n• Se for NOVO: a linha será excluída do .xlsx.\r\n• Se for oficial da escola: volta para Pendente (sem apagar a linha oficial).\r\n• Também remove do CSV da escola, se existir.", snVal),
                            "Excluir / Desmarcar", "Cancelar", true);
                        if (!sim) return;
                        bool remNovo; string errX;
                        if (!ExcelSyncService.RemoverOuDesmarcarNoXlsx(_pastaRelatorios, chave, snVal, out remNovo, out errX) && !string.IsNullOrEmpty(errX))
                        {
                            KansaiDialog.Erro(dlg, "Kansai — Erro", "Não foi possível atualizar o .xlsx:\r\n" + errX);
                            return;
                        }
                        CsvService.AtualizarOuExcluirLinha(_pastaRelatorios, chave, snVal, hostVal, "", "", "", true);
                        dlg.DialogResult = DialogResult.OK;
                        dlg.Close();
                        RecarregarTabelaRelatorioPreservandoPosicao("");
                    };
                    dlg.Controls.Add(btnExcluirXlsx);
                }

                Button btnSalvar = new Button
                {
                    UseMnemonic = false,
                    Text = ehLote ? string.Format("Atualizar {0} itens", linhasValidas.Count) : "Atualizar & Grifar",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSalvar.FlatAppearance.BorderSize = 0;
                btnSalvar.SetBounds(216, y, 152, 34);

                Button btnCancelar = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextMuted,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f)
                };
                btnCancelar.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCancelar.SetBounds(376, y, 84, 34);
                btnCancelar.Click += delegate(object cs, EventArgs ce) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                btnSalvar.Click += delegate(object ss, EventArgs se)
                {
                    string statusEsc = (cboStatus.Text ?? "Disponível").Trim();
                    string defEsc = (cboDef.Text ?? "").Trim();
                    string obsEsc = (txtObs.Text ?? "").Trim();
                    string salaDigit = (txtSala != null) ? (txtSala.Text ?? "").Trim() : "";

                    List<EdicaoManualXlsx> edicoes = new List<EdicaoManualXlsx>();
                    for (int i = 0; i < linhasValidas.Count; i++)
                    {
                        DataGridViewRow r = linhasValidas[i];
                        string snR = _dgvRelatorio.Columns.Contains("SerialNumber") ? Convert.ToString(r.Cells["SerialNumber"].Value) : "";
                        string modR = _dgvRelatorio.Columns.Contains("Modelo") ? Convert.ToString(r.Cells["Modelo"].Value) : "";
                        string hostR = _dgvRelatorio.Columns.Contains("Hostname") ? Convert.ToString(r.Cells["Hostname"].Value) : "";

                        EdicaoManualXlsx ed = new EdicaoManualXlsx
                        {
                            SerialNumber = snR,
                            StatusOficial = statusEsc,
                            DefeitoObs = defEsc,
                            ObsExtra = obsEsc
                        };
                        if (!ehLote)
                        {
                            ed.IdControle = (txtId != null) ? (txtId.Text ?? "").Trim() : null;
                            ed.SalaDescricao = salaDigit;
                            ed.Modelo = (txtMod != null) ? (txtMod.Text ?? "").Trim() : modR;
                            ed.Hostname = (txtHost != null) ? (txtHost.Text ?? "").Trim() : hostR;
                        }
                        else if (!string.IsNullOrEmpty(salaDigit))
                        {
                            ed.SalaDescricao = salaDigit;
                        }
                        edicoes.Add(ed);
                    }

                    int atualizados, erros;
                    string ultimoErro;
                    ExcelSyncService.AtualizarLoteManualPlanilhaOficialLocal(_pastaRelatorios, chave, edicoes, out atualizados, out erros, out ultimoErro);
                    if (atualizados == 0)
                    {
                        KansaiDialog.Erro(dlg, "Kansai — Erro ao Atualizar .xlsx", string.IsNullOrEmpty(ultimoErro) ? "Nenhum item foi atualizado." : ultimoErro);
                        return;
                    }

                    if (chkCsv.Checked)
                    {
                        string probCsv = !string.IsNullOrEmpty(defEsc) ? defEsc : (string.Equals(statusEsc, "Disponível", StringComparison.OrdinalIgnoreCase) ? "" : statusEsc);
                        for (int i = 0; i < edicoes.Count; i++)
                        {
                            try
                            {
                                EdicaoManualXlsx ed = edicoes[i];
                                string modCsv = ed.Modelo ?? (_dgvRelatorio.Columns.Contains("Modelo") ? Convert.ToString(linhasValidas[i].Cells["Modelo"].Value) : "");
                                string hostCsv = ed.Hostname ?? (_dgvRelatorio.Columns.Contains("Hostname") ? Convert.ToString(linhasValidas[i].Cells["Hostname"].Value) : "");
                                string armInfer = modCsv.Contains("128") ? "128SSD" : (modCsv.Contains("64") ? "64eMMC" : "NAO_IDENTIFICADO");
                                CsvService.Registrar(_pastaRelatorios, chave, modCsv, hostCsv, ed.SerialNumber, armInfer, probCsv, obsEsc);
                            }
                            catch { }
                        }
                    }

                    dlg.DialogResult = DialogResult.OK;
                    dlg.Close();
                    RecarregarTabelaRelatorioPreservandoPosicao(ehLote ? "" : snVal);
                    if (ehLote)
                    {
                        KansaiDialog.Sucesso(this, "Kansai — Atualização em Lote Concluída",
                            string.Format("Atualizados na planilha: {0}\r\nErros/ignorados: {1}", atualizados, erros));
                    }
                };

                dlg.Controls.AddRange(new Control[] { lSt, cboStatus, lDef, cboDef, lObs, txtObs, chkCsv, btnSalvar, btnCancelar });
                dlg.AcceptButton = btnSalvar;
                dlg.CancelButton = btnCancelar;
                dlg.ShowDialog(this);
            }
        }

        private void DgvRelatorio_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvRelatorio.Rows.Count) return;
            if (_chkBuscarTodas != null && _chkBuscarTodas.Checked) return;

            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave)) return;

            DataGridViewRow row = _dgvRelatorio.Rows[e.RowIndex];
            if (_modoConferenciaXlsx)
            {
                AbrirModalEditarConferenciaXlsx(chave, row);
                return;
            }
            string modOrig = _dgvRelatorio.Columns.Contains("Modelo") ? Convert.ToString(row.Cells["Modelo"].Value) : "";
            string hostOrig = _dgvRelatorio.Columns.Contains("Hostname") ? Convert.ToString(row.Cells["Hostname"].Value) : "";
            string snOrig = _dgvRelatorio.Columns.Contains("SerialNumber") ? Convert.ToString(row.Cells["SerialNumber"].Value) : "";
            string discoOrig = _dgvRelatorio.Columns.Contains("Disco") ? Convert.ToString(row.Cells["Disco"].Value) : "";
            string probOrig = _dgvRelatorio.Columns.Contains("Problema") ? Convert.ToString(row.Cells["Problema"].Value) : "";
            string dataOrig = _dgvRelatorio.Columns.Contains("DataColeta") ? Convert.ToString(row.Cells["DataColeta"].Value) : "";
            string obsOrig = _dgvRelatorio.Columns.Contains("Observacao") ? Convert.ToString(row.Cells["Observacao"].Value) : "";

            using (Form dlg = new Form())
            {
                dlg.Text = "Kansai — Editar Registro";
                dlg.ClientSize = new Size(460, 366);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = UiTheme.BgCanvas;
                dlg.Font = new Font("Segoe UI", 9f);
                UiTheme.AplicarIcone(dlg);

                Panel hdr = new Panel { Dock = DockStyle.Top, Height = 44, BackColor = UiTheme.NavyDeep };
                Label lHdr = new Label
                {
                    UseMnemonic = false,
                    Text = string.Format("{0}  •  S/N: {1}", string.IsNullOrEmpty(hostOrig) ? modOrig : hostOrig, snOrig),
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9.6f, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleLeft
                };
                lHdr.SetBounds(14, 9, 432, 26);
                hdr.Controls.Add(lHdr);
                dlg.Controls.Add(hdr);

                Label lMod = CriarLabelInfo("Modelo:", 16, 56, 200);
                TextBox txtMod = new TextBox { Font = new Font("Segoe UI", 9f), Text = modOrig ?? "" };
                txtMod.SetBounds(16, 74, 286, 24);

                Label lDisco = CriarLabelInfo("Disco:", 312, 56, 120);
                TextBox txtDisco = new TextBox { Font = new Font("Segoe UI", 9f), Text = discoOrig ?? "" };
                txtDisco.SetBounds(312, 74, 132, 24);

                Label lHost = CriarLabelInfo("Hostname:", 16, 106, 200);
                TextBox txtHost = new TextBox { Font = new Font("Segoe UI", 9f), Text = hostOrig ?? "" };
                txtHost.SetBounds(16, 124, 208, 24);

                Label lSn = CriarLabelInfo("SerialNumber:", 234, 106, 200);
                TextBox txtSn = new TextBox { Font = new Font("Segoe UI", 9f), Text = snOrig ?? "" };
                txtSn.SetBounds(234, 124, 210, 24);

                Label lProb = CriarLabelInfo("Problema (vazio = OK):", 16, 156, 240);
                ComboBox cboProb = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDown,
                    Font = new Font("Segoe UI", 9f),
                    AutoCompleteMode = AutoCompleteMode.SuggestAppend,
                    AutoCompleteSource = AutoCompleteSource.ListItems
                };
                cboProb.Items.AddRange(new object[]
                {
                    "",
                    "Falta teclas",
                    "Problema no teclado",
                    "Webcam com problema/sem webcam",
                    "Mancha na tela",
                    "Inservível",
                    "Não liga",
                    "Dobradiça",
                    "Carcaça"
                });
                cboProb.Text = probOrig ?? "";
                cboProb.SetBounds(16, 176, 428, 24);

                Label lObs = CriarLabelInfo("Observação:", 16, 210, 220);
                TextBox txtObs = new TextBox { Font = new Font("Segoe UI", 9f), Multiline = true, ScrollBars = ScrollBars.Vertical, Text = obsOrig ?? "" };
                txtObs.SetBounds(16, 230, 428, 68);

                Button btnExcluir = new Button
                {
                    Text = "Excluir Linha",
                    BackColor = Color.White,
                    ForeColor = UiTheme.DangerRed,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnExcluir.FlatAppearance.BorderColor = Color.FromArgb(235, 190, 190);
                btnExcluir.SetBounds(16, 314, 112, 34);

                Button btnSalvar = new Button
                {
                    Text = "Salvar Alteração",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSalvar.FlatAppearance.BorderSize = 0;
                btnSalvar.SetBounds(218, 314, 134, 34);

                Button btnCancelar = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextMuted,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 9f)
                };
                btnCancelar.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCancelar.SetBounds(360, 314, 84, 34);
                btnCancelar.Click += delegate(object cs, EventArgs ce) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                btnExcluir.Click += delegate(object es, EventArgs ee)
                {
                    bool temXlsx = ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave) && HardwareService.SerialEhValido(snOrig);
                    string msgEx = temXlsx
                        ? "Deseja excluir permanentemente esta linha do CSV?\r\n\r\nA marcação deste equipamento na planilha .xlsx vinculada também será removida/desmarcada."
                        : "Deseja excluir permanentemente esta linha do CSV?";
                    if (!KansaiDialog.Confirmar(dlg, "Kansai — Excluir Registro", msgEx, "Excluir", "Cancelar", true))
                        return;
                    if (CsvService.AtualizarOuExcluirLinha(_pastaRelatorios, chave, snOrig, hostOrig, dataOrig, "", "", true))
                    {
                        if (temXlsx)
                        {
                            bool remNovo; string errX;
                            ExcelSyncService.RemoverOuDesmarcarNoXlsx(_pastaRelatorios, chave, snOrig, out remNovo, out errX);
                        }
                        dlg.DialogResult = DialogResult.OK;
                        dlg.Close();
                        RecarregarTabelaRelatorioPreservandoPosicao("");
                    }
                    else
                    {
                        KansaiDialog.Erro(dlg, "Kansai — Erro", "Não foi possível localizar a linha para exclusão.");
                    }
                };

                btnSalvar.Click += delegate(object ss, EventArgs se)
                {
                    string novoMod = (txtMod.Text ?? "").Trim();
                    string novoDisco = (txtDisco.Text ?? "").Trim();
                    string novoHost = (txtHost.Text ?? "").Trim();
                    string novoSn = (txtSn.Text ?? "").Trim();
                    string novoP = (cboProb.Text ?? "").Trim();
                    string novaO = (txtObs.Text ?? "").Trim();
                    if (CsvService.AtualizarOuExcluirLinha(_pastaRelatorios, chave, snOrig, hostOrig, dataOrig, novoMod, novoHost, novoSn, novoDisco, novoP, novaO, false))
                    {
                        if (ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave) && HardwareService.SerialEhValido(novoSn))
                        {
                            ExcelSyncService.AtualizarPlanilhaOficialLocal(_pastaRelatorios, chave, novoMod, novoHost, novoSn, novoP, novaO);
                        }
                        dlg.DialogResult = DialogResult.OK;
                        dlg.Close();
                        RecarregarTabelaRelatorioPreservandoPosicao(novoSn);
                    }
                    else
                    {
                        KansaiDialog.Erro(dlg, "Kansai — Erro", "Não foi possível salvar a alteração (verifique se o CSV está aberto no Excel).");
                    }
                };

                dlg.Controls.AddRange(new Control[] { lMod, txtMod, lDisco, txtDisco, lHost, txtHost, lSn, txtSn, lProb, cboProb, lObs, txtObs, btnExcluir, btnSalvar, btnCancelar });
                dlg.AcceptButton = btnSalvar;
                dlg.CancelButton = btnCancelar;
                dlg.ShowDialog(this);
            }
        }

        private void BtnResumoWhatsApp_Click(object sender, EventArgs e)
        {
            string chave = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrWhiteSpace(chave) || _cacheLinhasAtual == null)
            {
                KansaiDialog.Info(this, "Kansai — Resumo WhatsApp", "Selecione uma escola com relatório carregado primeiro.");
                return;
            }

            string hojePrefixo = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            int total = _cacheLinhasAtual.Count;
            int hoje = 0, ok = 0, def = 0, al = 0;
            Dictionary<string, int> modelos = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, int> problemas = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < total; i++)
            {
                CsvLinha l = _cacheLinhasAtual[i];
                string dt = (l.DataColeta ?? "").Trim();
                if (!dt.StartsWith("~") && dt.StartsWith(hojePrefixo, StringComparison.Ordinal)) hoje++;

                bool tDef = !string.IsNullOrWhiteSpace(l.Problema);
                bool tAl = !string.IsNullOrWhiteSpace(l.Observacao);
                if (!tDef && !tAl) ok++;
                if (tDef)
                {
                    def++;
                    string pk = l.Problema.Trim();
                    problemas[pk] = problemas.ContainsKey(pk) ? (problemas[pk] + 1) : 1;
                }
                if (tAl) al++;

                string mk = string.IsNullOrWhiteSpace(l.Modelo) ? "OUTRO" : l.Modelo.Trim();
                modelos[mk] = modelos.ContainsKey(mk) ? (modelos[mk] + 1) : 1;
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendFormat("*Resumo Kansai — {0} ({1:dd/MM/yyyy})*", chave, DateTime.Now);
            sb.AppendLine();
            sb.AppendFormat("• Atendidos hoje: *{0}*", hoje);
            sb.AppendLine();
            sb.AppendFormat("• Total coletado: *{0}* (OK: {1} | Defeitos: {2} | Alertas: {3})", total, ok, def, al);
            sb.AppendLine();

            if (modelos.Count > 0)
            {
                List<KeyValuePair<string, int>> listaMod = new List<KeyValuePair<string, int>>(modelos);
                listaMod.Sort(delegate(KeyValuePair<string, int> a, KeyValuePair<string, int> b) { return b.Value.CompareTo(a.Value); });
                sb.AppendLine();
                sb.AppendLine("*Por modelo:*");
                for (int i = 0; i < listaMod.Count; i++)
                    sb.AppendFormat("- {0}: {1}", listaMod[i].Key, listaMod[i].Value).AppendLine();
            }

            if (problemas.Count > 0)
            {
                List<KeyValuePair<string, int>> listaProb = new List<KeyValuePair<string, int>>(problemas);
                listaProb.Sort(delegate(KeyValuePair<string, int> a, KeyValuePair<string, int> b) { return b.Value.CompareTo(a.Value); });
                sb.AppendLine();
                sb.AppendLine("*Principais defeitos:*");
                int lim = Math.Min(5, listaProb.Count);
                for (int i = 0; i < lim; i++)
                    sb.AppendFormat("- {0}: {1}", listaProb[i].Key, listaProb[i].Value).AppendLine();
            }

            if (ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chave))
            {
                ResumoConferenciaXlsx conf = ExcelSyncService.ConciliarEscola(_pastaRelatorios, chave, _cacheLinhasAtual);
                sb.AppendLine();
                sb.AppendLine("*Conferência Planilha Oficial (.xlsx):*");
                sb.AppendFormat("- Conferidos: {0} | Mudou: {1} | Novos: {2} | Pendentes: {3}",
                    conf.Conferidos, conf.Mudaram, conf.Novos, conf.Pendentes).AppendLine();
            }

            try
            {
                if (!FloatingBarForm.DefinirClipboardSeguro(sb.ToString()))
                    Clipboard.SetText(sb.ToString());
                if (_btnResumoWpp != null)
                {
                    _btnResumoWpp.Text = "✓ Resumo copiado!";
                    _btnResumoWpp.BackColor = UiTheme.SuccessGreen;
                    if (_timerResetWpp == null)
                    {
                        _timerResetWpp = new System.Windows.Forms.Timer();
                        _timerResetWpp.Interval = 2000;
                        _timerResetWpp.Tick += delegate(object ts, EventArgs te)
                        {
                            if (_timerResetWpp != null) _timerResetWpp.Stop();
                            if (_btnResumoWpp != null && !_btnResumoWpp.IsDisposed)
                            {
                                _btnResumoWpp.Text = "Resumo WhatsApp";
                                _btnResumoWpp.BackColor = Color.FromArgb(18, 140, 126);
                            }
                        };
                    }
                    _timerResetWpp.Stop();
                    _timerResetWpp.Start();
                }
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao copiar", ex.Message);
            }
        }

        private void AtualizarAbaRelatorios()
        {
            string anterior = _cboRelatorioEscola.SelectedItem as string;
            string chaveAtiva = ObterChaveEscolaAtivaAtual();
            bool escolaAtivaMudou = !string.Equals(chaveAtiva, _ultimaEscolaAtivaRelatorio, StringComparison.OrdinalIgnoreCase);

            _cboRelatorioEscola.Items.Clear();
            _cacheLinhasAtual = new List<CsvLinha>();
            _cacheLinhasTodas = new List<CsvLinhaComPlanilha>();
            _totalArquivosCsvRelatorio = 0;

            HashSet<string> escolasUnicas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (Directory.Exists(_pastaRelatorios))
            {
                string[] csvs = Directory.GetFiles(_pastaRelatorios, "*.csv");
                _totalArquivosCsvRelatorio = csvs.Length;
                for (int i = 0; i < csvs.Length; i++)
                {
                    string k = Path.GetFileNameWithoutExtension(csvs[i]);
                    if (!string.IsNullOrWhiteSpace(k)) escolasUnicas.Add(k);
                }
            }
            List<string> comXlsx = ExcelSyncService.ObterEscolasComPlanilhaVinculada(_pastaRelatorios);
            for (int i = 0; i < comXlsx.Count; i++)
                escolasUnicas.Add(comXlsx[i]);

            if (escolasUnicas.Count == 0 && !string.IsNullOrWhiteSpace(chaveAtiva))
                escolasUnicas.Add(chaveAtiva);

            List<string> ordenadas = new List<string>(escolasUnicas);
            ordenadas.Sort(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < ordenadas.Count; i++)
                _cboRelatorioEscola.Items.Add(ordenadas[i]);

            _ultimaEscolaAtivaRelatorio = chaveAtiva;

            if (_cboRelatorioEscola.Items.Count > 0)
            {
                int idxEscolaAtiva = !string.IsNullOrEmpty(chaveAtiva)
                    ? EncontrarItemRelatorioIgnoreCase(chaveAtiva)
                    : -1;
                int idxAnterior = !string.IsNullOrEmpty(anterior)
                    ? EncontrarItemRelatorioIgnoreCase(anterior.EndsWith(".csv", StringComparison.OrdinalIgnoreCase) ? Path.GetFileNameWithoutExtension(anterior) : anterior)
                    : -1;

                _carregandoRelatorio = true;
                try
                {
                    if ((escolaAtivaMudou || idxAnterior < 0) && idxEscolaAtiva >= 0)
                        _cboRelatorioEscola.SelectedIndex = idxEscolaAtiva;
                    else if (idxAnterior >= 0)
                        _cboRelatorioEscola.SelectedIndex = idxAnterior;
                    else if (idxEscolaAtiva >= 0)
                        _cboRelatorioEscola.SelectedIndex = idxEscolaAtiva;
                    else
                        _cboRelatorioEscola.SelectedIndex = 0;
                }
                finally { _carregandoRelatorio = false; }

                AtualizarBotoesXlsxRelatorio();
                CarregarTabelaRelatorio();
            }
            else
            {
                _dgvRelatorio.DataSource = null;
                AtualizarValoresKpi(0, 0, 0, 0);
                _lblRelResumo.Text = "Nenhum relatório CSV ou planilha .xlsx vinculada ainda.";
                AtualizarBotoesXlsxRelatorio();
                AtualizarContadorSelecaoRelatorio();
            }
        }

        private void AtualizarValoresKpi(int total, int ok, int defeitos, int alertas)
        {
            if (_kpiValores[0] != null) _kpiValores[0].Text = total.ToString(CultureInfo.InvariantCulture);
            if (_kpiValores[1] != null) _kpiValores[1].Text = ok.ToString(CultureInfo.InvariantCulture);
            if (_kpiValores[2] != null) _kpiValores[2].Text = defeitos.ToString(CultureInfo.InvariantCulture);
            if (_kpiValores[3] != null) _kpiValores[3].Text = alertas.ToString(CultureInfo.InvariantCulture);
            AtualizarVisualKpiCards();
        }

        private static bool PassaFiltroKpi(FiltroKpiRelatorio filtro, string problema, string observacao)
        {
            bool temDefeito = !string.IsNullOrWhiteSpace(problema);
            bool temAlerta = !string.IsNullOrWhiteSpace(observacao);
            switch (filtro)
            {
                case FiltroKpiRelatorio.Ok: return !temDefeito && !temAlerta;
                case FiltroKpiRelatorio.Defeitos: return temDefeito;
                case FiltroKpiRelatorio.Alertas: return temAlerta;
                default: return true;
            }
        }

        private static DateTime ExtrairDataOrdenacao(string dataColeta)
        {
            if (string.IsNullOrWhiteSpace(dataColeta)) return DateTime.MinValue;
            string limpa = dataColeta.Trim().TrimStart('~').Trim();
            string[] formatos = new string[] { "dd/MM/yyyy HH:mm", "dd/MM/yyyy", "yyyy-MM-dd HH:mm", "yyyy-MM-dd" };
            DateTime dt;
            if (DateTime.TryParseExact(limpa, formatos, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                return dt;
            return DateTime.MinValue;
        }

        private static int CompararPorOrdenacao(int modoOrd, string m1, string h1, string s1, string p1, string d1, string m2, string h2, string s2, string p2, string d2)
        {
            switch (modoOrd)
            {
                case 1: return string.Compare(m1 ?? "", m2 ?? "", StringComparison.CurrentCultureIgnoreCase);
                case 2: return string.Compare(h1 ?? "", h2 ?? "", StringComparison.CurrentCultureIgnoreCase);
                case 3: return string.Compare(s1 ?? "", s2 ?? "", StringComparison.CurrentCultureIgnoreCase);
                case 4: return ExtrairDataOrdenacao(d2).CompareTo(ExtrairDataOrdenacao(d1));
                case 5:
                    int dA = string.IsNullOrWhiteSpace(p1) ? 1 : 0;
                    int dB = string.IsNullOrWhiteSpace(p2) ? 1 : 0;
                    int cmp = dA.CompareTo(dB);
                    return cmp != 0 ? cmp : string.Compare(p1 ?? "", p2 ?? "", StringComparison.CurrentCultureIgnoreCase);
                default:
                    return 0;
            }
        }

        private static bool PassaFiltroPeriodo(int modoPeriodo, string dataColeta)
        {
            if (modoPeriodo <= 0) return true;
            DateTime dt = ExtrairDataOrdenacao(dataColeta);
            if (dt == DateTime.MinValue) return false;
            if (modoPeriodo == 1) return dt.Date == DateTime.Today;
            if (modoPeriodo == 2) return dt.Date >= DateTime.Today.AddDays(-6);
            return true;
        }

        private void ConfigurarColunasGridRelatorio(bool incluirPlanilha)
        {
            if (_dgvRelatorio == null || _dgvRelatorio.Columns.Count == 0) return;
            _colObsIdx = _dgvRelatorio.Columns.Contains("Observacao") ? _dgvRelatorio.Columns["Observacao"].Index : (_dgvRelatorio.Columns.Contains("Observacoes") ? _dgvRelatorio.Columns["Observacoes"].Index : -1);
            _colProbIdx = _dgvRelatorio.Columns.Contains("Problema") ? _dgvRelatorio.Columns["Problema"].Index : -1;
            _colStatusConfIdx = _dgvRelatorio.Columns.Contains("Status") ? _dgvRelatorio.Columns["Status"].Index : -1;

            foreach (DataGridViewColumn col in _dgvRelatorio.Columns)
            {
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                col.Resizable = DataGridViewTriState.True;
            }

            if (_dgvRelatorio.Columns.Contains("#"))
            {
                DataGridViewColumn colIdx = _dgvRelatorio.Columns["#"];
                colIdx.Width = 38;
                colIdx.SortMode = DataGridViewColumnSortMode.NotSortable;
                colIdx.DefaultCellStyle.ForeColor = UiTheme.TextMuted;
                colIdx.DefaultCellStyle.Font = UiTheme.FontGridIndiceBold;
                colIdx.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
            if (incluirPlanilha && _dgvRelatorio.Columns.Contains("Planilha"))
                _dgvRelatorio.Columns["Planilha"].Width = 110;
            if (_dgvRelatorio.Columns.Contains("Status"))
                _dgvRelatorio.Columns["Status"].Width = 82;
            if (_dgvRelatorio.Columns.Contains("ID"))
                _dgvRelatorio.Columns["ID"].Width = 54;
            if (_dgvRelatorio.Columns.Contains("Sala / Descrição"))
                _dgvRelatorio.Columns["Sala / Descrição"].Width = 185;
            if (_dgvRelatorio.Columns.Contains("Modelo"))
                _dgvRelatorio.Columns["Modelo"].Width = 148;
            if (_dgvRelatorio.Columns.Contains("Hostname"))
                _dgvRelatorio.Columns["Hostname"].Width = 132;
            if (_dgvRelatorio.Columns.Contains("SerialNumber"))
                _dgvRelatorio.Columns["SerialNumber"].Width = 128;
            if (_dgvRelatorio.Columns.Contains("Armazenamento"))
            {
                _dgvRelatorio.Columns["Armazenamento"].HeaderText = "Disco";
                _dgvRelatorio.Columns["Armazenamento"].Width = 76;
            }
            if (_dgvRelatorio.Columns.Contains("Problema"))
                _dgvRelatorio.Columns["Problema"].Width = 140;
            if (_dgvRelatorio.Columns.Contains("DataColeta"))
                _dgvRelatorio.Columns["DataColeta"].Width = 118;
            if (_dgvRelatorio.Columns.Contains("Antes → Agora"))
                _dgvRelatorio.Columns["Antes → Agora"].Width = 145;
            if (_dgvRelatorio.Columns.Contains("Observacao"))
                _dgvRelatorio.Columns["Observacao"].Width = 220;
            if (_dgvRelatorio.Columns.Contains("Observacoes"))
                _dgvRelatorio.Columns["Observacoes"].Width = 240;

            AplicarLargurasSalvasColunasRelatorio();
        }

        private void SalvarLargurasColunasRelatorio()
        {
            if (_dgvRelatorio == null || _dgvRelatorio.Columns.Count == 0 || _config == null) return;
            try
            {
                List<string> pares = new List<string>();
                for (int i = 0; i < _dgvRelatorio.Columns.Count; i++)
                {
                    DataGridViewColumn col = _dgvRelatorio.Columns[i];
                    if (col == null || string.IsNullOrEmpty(col.Name)) continue;
                    int w = Math.Max(40, Math.Min(900, col.Width));
                    pares.Add(col.Name + "=" + w.ToString(CultureInfo.InvariantCulture));
                }
                string serializado = string.Join(";", pares.ToArray());
                if (_modoConferenciaXlsx)
                {
                    if (string.Equals(_config.LargurasColunasXlsx, serializado, StringComparison.Ordinal)) return;
                    _config.LargurasColunasXlsx = serializado;
                }
                else
                {
                    if (string.Equals(_config.LargurasColunasCsv, serializado, StringComparison.Ordinal)) return;
                    _config.LargurasColunasCsv = serializado;
                }
                ConfigStore.Salvar(_pastaBase, _config);
            }
            catch { }
        }

        private void AplicarLargurasSalvasColunasRelatorio()
        {
            if (_dgvRelatorio == null || _config == null) return;
            string salvo = _modoConferenciaXlsx ? _config.LargurasColunasXlsx : _config.LargurasColunasCsv;
            if (string.IsNullOrWhiteSpace(salvo)) return;
            string[] partes = salvo.Split(new char[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < partes.Length; i++)
            {
                int eq = partes[i].IndexOf('=');
                if (eq <= 0 || eq >= partes[i].Length - 1) continue;
                string nome = partes[i].Substring(0, eq);
                int w;
                if (!int.TryParse(partes[i].Substring(eq + 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out w)) continue;
                if (w < 40 || w > 900) continue;
                if (_dgvRelatorio.Columns.Contains(nome))
                {
                    try { _dgvRelatorio.Columns[nome].Width = w; } catch { }
                }
            }
        }

        private void CarregarTabelaRelatorio()
        {
            if (_chkBuscarTodas != null && _chkBuscarTodas.Checked)
            {
                _cacheLinhasTodas = new List<CsvLinhaComPlanilha>();
                _totalArquivosCsvRelatorio = 0;
                if (Directory.Exists(_pastaRelatorios))
                {
                    string[] csvs = Directory.GetFiles(_pastaRelatorios, "*.csv");
                    Array.Sort(csvs);
                    _totalArquivosCsvRelatorio = csvs.Length;
                    for (int f = 0; f < csvs.Length; f++)
                    {
                        string nomeArq = Path.GetFileName(csvs[f]);
                        char delim;
                        List<CsvLinha> linhas = CsvService.LerLinhas(csvs[f], out delim);
                        for (int i = 0; i < linhas.Count; i++)
                        {
                            _cacheLinhasTodas.Add(new CsvLinhaComPlanilha
                            {
                                Planilha = nomeArq,
                                Modelo = linhas[i].Modelo,
                                Hostname = linhas[i].Hostname,
                                SerialNumber = linhas[i].SerialNumber,
                                Armazenamento = linhas[i].Armazenamento,
                                Problema = linhas[i].Problema,
                                DataColeta = linhas[i].DataColeta,
                                Observacao = linhas[i].Observacao
                            });
                        }
                    }
                }
                AplicarFiltroRelatorio();
                return;
            }

            string chaveSel = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrEmpty(chaveSel))
            {
                _cacheLinhasAtual = new List<CsvLinha>();
                _dgvRelatorio.DataSource = null;
                AtualizarValoresKpi(0, 0, 0, 0);
                _lblRelResumo.Text = "Nenhum relatório CSV ou planilha .xlsx vinculada ainda.";
                AtualizarBotoesXlsxRelatorio();
                AtualizarContadorSelecaoRelatorio();
                return;
            }

            string caminho = Path.Combine(_pastaRelatorios, chaveSel + ".csv");
            if (File.Exists(caminho))
            {
                char delimAtual;
                _cacheLinhasAtual = CsvService.LerLinhas(caminho, out delimAtual);
            }
            else
            {
                _cacheLinhasAtual = new List<CsvLinha>();
            }
            if (!ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, chaveSel))
                _modoConferenciaXlsx = false;
            AtualizarBotoesXlsxRelatorio();
            AplicarFiltroRelatorio();
        }

        private void AplicarFiltroRelatorio()
        {
            string termoBruto = (_txtBuscaRelatorio != null ? _txtBuscaRelatorio.Text : "").Trim();
            string[] tokens = TokenizarBusca(termoBruto);
            bool temFiltroTexto = tokens.Length > 0;
            int modoPeriodo = (_cboPeriodoRelatorio != null && _cboPeriodoRelatorio.SelectedIndex > 0)
                ? _cboPeriodoRelatorio.SelectedIndex
                : 0;
            int modoOrd = (_cboOrdenacaoRelatorio != null && _cboOrdenacaoRelatorio.SelectedIndex > 0)
                ? _cboOrdenacaoRelatorio.SelectedIndex
                : 0;

            if (_chkBuscarTodas != null && _chkBuscarTodas.Checked)
            {
                int totalKpi = _cacheLinhasTodas.Count;
                int okKpi = 0, defKpi = 0, alertKpi = 0;
                List<CsvLinhaComPlanilha> filtradas = new List<CsvLinhaComPlanilha>();

                for (int i = 0; i < _cacheLinhasTodas.Count; i++)
                {
                    CsvLinhaComPlanilha item = _cacheLinhasTodas[i];
                    if (!PassaFiltroPeriodo(modoPeriodo, item.DataColeta)) continue;
                    bool temDef = !string.IsNullOrWhiteSpace(item.Problema);
                    bool temAl = !string.IsNullOrWhiteSpace(item.Observacao);
                    if (!temDef && !temAl) okKpi++;
                    if (temDef) defKpi++;
                    if (temAl) alertKpi++;

                    if (PassaFiltroKpi(_filtroKpiAtivo, item.Problema, item.Observacao)
                        && (!temFiltroTexto || CorrespondeBusca(tokens, item.Planilha, item.Modelo, item.Hostname, item.SerialNumber, item.Armazenamento, item.Problema, item.DataColeta, item.Observacao)))
                    {
                        filtradas.Add(item);
                    }
                }
                if (modoPeriodo > 0) totalKpi = okKpi + defKpi + alertKpi;

                if (modoOrd > 0)
                {
                    filtradas.Sort(delegate(CsvLinhaComPlanilha a, CsvLinhaComPlanilha b)
                    {
                        return CompararPorOrdenacao(modoOrd, a.Modelo, a.Hostname, a.SerialNumber, a.Problema, a.DataColeta, b.Modelo, b.Hostname, b.SerialNumber, b.Problema, b.DataColeta);
                    });
                }

                AtualizarValoresKpi(totalKpi, okKpi, defKpi, alertKpi);

                DataTable dtTodas = new DataTable();
                dtTodas.Columns.Add("#", typeof(int));
                dtTodas.Columns.Add("Planilha", typeof(string));
                dtTodas.Columns.Add("Modelo", typeof(string));
                dtTodas.Columns.Add("Hostname", typeof(string));
                dtTodas.Columns.Add("SerialNumber", typeof(string));
                dtTodas.Columns.Add("Armazenamento", typeof(string));
                dtTodas.Columns.Add("Problema", typeof(string));
                dtTodas.Columns.Add("DataColeta", typeof(string));
                dtTodas.Columns.Add("Observacao", typeof(string));

                for (int i = 0; i < filtradas.Count; i++)
                {
                    CsvLinhaComPlanilha item = filtradas[i];
                    dtTodas.Rows.Add(i + 1, item.Planilha, item.Modelo, item.Hostname, item.SerialNumber, item.Armazenamento, item.Problema, item.DataColeta, item.Observacao);
                }

                DataTable dtAntTodas = _dgvRelatorio.DataSource as DataTable;
                _dgvRelatorio.DataSource = null;
                if (dtAntTodas != null) { try { dtAntTodas.Dispose(); } catch { } }
                _dgvRelatorio.DataSource = dtTodas;
                ConfigurarColunasGridRelatorio(true);
                _dgvRelatorio.ClearSelection();

                _lblRelResumo.Text = string.Format("Todas ({0}) • Exibindo {1} de {2}",
                    _totalArquivosCsvRelatorio, dtTodas.Rows.Count, totalKpi);
                AtualizarContadorSelecaoRelatorio();
                return;
            }

            string arq = ObterChaveEscolaRelatorioAtual();
            if (string.IsNullOrEmpty(arq))
            {
                _dgvRelatorio.DataSource = null;
                AtualizarValoresKpi(0, 0, 0, 0);
                _lblRelResumo.Text = "Nenhum relatório CSV ou planilha .xlsx vinculada ainda.";
                AtualizarContadorSelecaoRelatorio();
                return;
            }

            // Modo Conferencia Oficial .xlsx (grifos verde/amarelo/azul + pendentes Windows + filtro por Sala)
            if (_modoConferenciaXlsx && ExcelSyncService.PossuiPlanilhaVinculada(_pastaRelatorios, arq))
            {
                string chaveConf = arq;
                _cacheConferenciaXlsx = ExcelSyncService.ConciliarEscola(_pastaRelatorios, chaveConf, _cacheLinhasAtual);
                AtualizarValoresKpi(_cacheConferenciaXlsx.TotalOficialWindows, _cacheConferenciaXlsx.Conferidos, _cacheConferenciaXlsx.Mudaram, _cacheConferenciaXlsx.Pendentes);
                if (_kpiTitulos[0] != null)
                {
                    _kpiTitulos[0].Text = _cacheConferenciaXlsx.Novos > 0
                        ? string.Format("OFICIAL WINDOWS (+{0} {1})", _cacheConferenciaXlsx.Novos, _cacheConferenciaXlsx.Novos == 1 ? "novo" : "novos")
                        : "OFICIAL WINDOWS";
                }
                if (_pnlLegendaConf != null) _pnlLegendaConf.Invalidate();

                // Popula dropdown de salas preservando selecao atual
                string salaSel = (_cboSalaConferencia != null && _cboSalaConferencia.SelectedIndex > 0)
                    ? Convert.ToString(_cboSalaConferencia.SelectedItem)
                    : "";
                if (_cboSalaConferencia != null)
                {
                    HashSet<string> salasSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < _cacheConferenciaXlsx.Itens.Count; i++)
                    {
                        string sl = (_cacheConferenciaXlsx.Itens[i].SalaDescricao ?? "").Trim();
                        if (!string.IsNullOrEmpty(sl)) salasSet.Add(sl);
                    }
                    List<string> salasOrd = new List<string>(salasSet);
                    salasOrd.Sort(StringComparer.CurrentCultureIgnoreCase);
                    bool antCar = _carregandoRelatorio;
                    _carregandoRelatorio = true;
                    try
                    {
                        _cboSalaConferencia.Items.Clear();
                        _cboSalaConferencia.Items.Add("Todas as salas");
                        int idxSala = 0;
                        for (int i = 0; i < salasOrd.Count; i++)
                        {
                            _cboSalaConferencia.Items.Add(salasOrd[i]);
                            if (!string.IsNullOrEmpty(salaSel) && string.Equals(salasOrd[i], salaSel, StringComparison.OrdinalIgnoreCase))
                                idxSala = i + 1;
                        }
                        _cboSalaConferencia.SelectedIndex = idxSala;
                        salaSel = idxSala > 0 ? salasOrd[idxSala - 1] : "";
                    }
                    finally { _carregandoRelatorio = antCar; }
                }

                List<ItemConferenciaXlsx> itensConf = new List<ItemConferenciaXlsx>();
                for (int i = 0; i < _cacheConferenciaXlsx.Itens.Count; i++)
                {
                    ItemConferenciaXlsx it = _cacheConferenciaXlsx.Itens[i];
                    if (_filtroKpiAtivo == FiltroKpiRelatorio.Ok && it.Status != StatusConferenciaXlsx.Conferido) continue;
                    if (_filtroKpiAtivo == FiltroKpiRelatorio.Defeitos && it.Status != StatusConferenciaXlsx.MudouStatusOuHost) continue;
                    if (_filtroKpiAtivo == FiltroKpiRelatorio.Alertas && it.Status != StatusConferenciaXlsx.Pendente) continue;
                    if (_filtroKpiAtivo == FiltroKpiRelatorio.Novos && it.Status != StatusConferenciaXlsx.Novo) continue;
                    if (!string.IsNullOrEmpty(salaSel) && !string.Equals((it.SalaDescricao ?? "").Trim(), salaSel, StringComparison.OrdinalIgnoreCase)) continue;
                    if (temFiltroTexto && !CorrespondeBusca(tokens, it.StatusRotulo, it.IdControle, it.SalaDescricao, it.Modelo, it.Hostname, it.SerialNumber, it.AvaliacaoAntes, it.AvaliacaoAtual, it.Observacoes))
                        continue;
                    itensConf.Add(it);
                }

                if (modoOrd == 6)
                {
                    itensConf.Sort(delegate(ItemConferenciaXlsx a, ItemConferenciaXlsx b)
                    {
                        int cSala = string.Compare(a.SalaDescricao ?? "", b.SalaDescricao ?? "", StringComparison.CurrentCultureIgnoreCase);
                        return cSala != 0 ? cSala : string.Compare(a.Modelo ?? "", b.Modelo ?? "", StringComparison.CurrentCultureIgnoreCase);
                    });
                }
                else if (modoOrd > 0)
                {
                    itensConf.Sort(delegate(ItemConferenciaXlsx a, ItemConferenciaXlsx b)
                    {
                        return CompararPorOrdenacao(modoOrd, a.Modelo, a.Hostname, a.SerialNumber, a.ProblemaCsv, a.DataColeta, b.Modelo, b.Hostname, b.SerialNumber, b.ProblemaCsv, b.DataColeta);
                    });
                }

                DataTable dtConf = new DataTable();
                dtConf.Columns.Add("#", typeof(int));
                dtConf.Columns.Add("Status", typeof(string));
                dtConf.Columns.Add("Sala / Descrição", typeof(string));
                dtConf.Columns.Add("Modelo", typeof(string));
                dtConf.Columns.Add("Hostname", typeof(string));
                dtConf.Columns.Add("SerialNumber", typeof(string));
                dtConf.Columns.Add("Antes → Agora", typeof(string));
                dtConf.Columns.Add("Observacoes", typeof(string));

                for (int i = 0; i < itensConf.Count; i++)
                {
                    ItemConferenciaXlsx it = itensConf[i];
                    string transicao = it.Status == StatusConferenciaXlsx.Novo
                        ? ("NOVO → " + it.AvaliacaoAtual)
                        : (it.Status == StatusConferenciaXlsx.Pendente
                            ? (string.IsNullOrEmpty(it.AvaliacaoAntes) ? "-" : it.AvaliacaoAntes)
                            : (it.AvaliacaoAntes + " → " + it.AvaliacaoAtual));
                    dtConf.Rows.Add(i + 1, it.StatusRotulo, it.SalaDescricao, it.Modelo, it.Hostname, it.SerialNumber, transicao, it.Observacoes);
                }

                DataTable dtAntConf = _dgvRelatorio.DataSource as DataTable;
                _dgvRelatorio.DataSource = null;
                if (dtAntConf != null) { try { dtAntConf.Dispose(); } catch { } }
                _dgvRelatorio.DataSource = dtConf;
                ConfigurarColunasGridRelatorio(false);
                _dgvRelatorio.ClearSelection();

                string txtObsol = _cacheConferenciaXlsx.ObsoletosIgnorados > 0
                    ? string.Format(" • Obsol.: {0}", _cacheConferenciaXlsx.ObsoletosIgnorados)
                    : "";
                _lblRelResumo.Text = string.Format("{0}.xlsx • Novos: {1}{2} • Exib. {3}",
                    chaveConf, _cacheConferenciaXlsx.Novos, txtObsol, dtConf.Rows.Count);
                AtualizarContadorSelecaoRelatorio();
                return;
            }

            int totalUnica = 0;
            int okUnica = 0, defUnica = 0, alertUnica = 0;
            List<CsvLinha> filtradasUnica = new List<CsvLinha>();

            for (int i = 0; i < _cacheLinhasAtual.Count; i++)
            {
                CsvLinha item = _cacheLinhasAtual[i];
                if (!PassaFiltroPeriodo(modoPeriodo, item.DataColeta)) continue;
                totalUnica++;
                bool temDef = !string.IsNullOrWhiteSpace(item.Problema);
                bool temAl = !string.IsNullOrWhiteSpace(item.Observacao);
                if (!temDef && !temAl) okUnica++;
                if (temDef) defUnica++;
                if (temAl) alertUnica++;

                if (PassaFiltroKpi(_filtroKpiAtivo, item.Problema, item.Observacao)
                    && (!temFiltroTexto || CorrespondeBusca(tokens, "", item.Modelo, item.Hostname, item.SerialNumber, item.Armazenamento, item.Problema, item.DataColeta, item.Observacao)))
                {
                    filtradasUnica.Add(item);
                }
            }

            if (modoOrd > 0)
            {
                filtradasUnica.Sort(delegate(CsvLinha a, CsvLinha b)
                {
                    return CompararPorOrdenacao(modoOrd, a.Modelo, a.Hostname, a.SerialNumber, a.Problema, a.DataColeta, b.Modelo, b.Hostname, b.SerialNumber, b.Problema, b.DataColeta);
                });
            }

            AtualizarValoresKpi(totalUnica, okUnica, defUnica, alertUnica);

            DataTable dtUnica = new DataTable();
            dtUnica.Columns.Add("#", typeof(int));
            dtUnica.Columns.Add("Modelo", typeof(string));
            dtUnica.Columns.Add("Hostname", typeof(string));
            dtUnica.Columns.Add("SerialNumber", typeof(string));
            dtUnica.Columns.Add("Armazenamento", typeof(string));
            dtUnica.Columns.Add("Problema", typeof(string));
            dtUnica.Columns.Add("DataColeta", typeof(string));
            dtUnica.Columns.Add("Observacao", typeof(string));

            for (int i = 0; i < filtradasUnica.Count; i++)
            {
                CsvLinha item = filtradasUnica[i];
                dtUnica.Rows.Add(i + 1, item.Modelo, item.Hostname, item.SerialNumber, item.Armazenamento, item.Problema, item.DataColeta, item.Observacao);
            }

            DataTable dtAntUnica = _dgvRelatorio.DataSource as DataTable;
            _dgvRelatorio.DataSource = null;
            if (dtAntUnica != null) { try { dtAntUnica.Dispose(); } catch { } }
            _dgvRelatorio.DataSource = dtUnica;
            ConfigurarColunasGridRelatorio(false);
            _dgvRelatorio.ClearSelection();

            _lblRelResumo.Text = totalUnica == 0
                ? string.Format("{0} • Nenhum registro CSV ainda (use + Manual ou Planilha .xlsx ▾)", arq)
                : string.Format("{0}.csv • Exibindo {1} de {2} (duplo clique edita)", arq, dtUnica.Rows.Count, totalUnica);
            AtualizarContadorSelecaoRelatorio();
        }

        public static string NormalizarTextoBusca(string texto)
        {
            if (string.IsNullOrEmpty(texto)) return "";
            string decomp = texto.Normalize(NormalizationForm.FormD);
            StringBuilder sb = new StringBuilder(decomp.Length);
            for (int i = 0; i < decomp.Length; i++)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(decomp[i]) != UnicodeCategory.NonSpacingMark)
                    sb.Append(char.ToLowerInvariant(decomp[i]));
            }
            return sb.ToString();
        }

        public static string[] TokenizarBusca(string consulta)
        {
            string norm = NormalizarTextoBusca(consulta);
            if (string.IsNullOrWhiteSpace(norm)) return new string[0];
            return norm.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        }

        public static bool CorrespondeBusca(string[] tokens, params string[] campos)
        {
            if (tokens == null || tokens.Length == 0) return true;
            StringBuilder combinado = new StringBuilder();
            if (campos != null)
            {
                for (int i = 0; i < campos.Length; i++)
                {
                    if (!string.IsNullOrEmpty(campos[i]))
                    {
                        if (combinado.Length > 0) combinado.Append(' ');
                        combinado.Append(NormalizarTextoBusca(campos[i]));
                    }
                }
            }
            string haystack = combinado.ToString();
            for (int t = 0; t < tokens.Length; t++)
            {
                if (haystack.IndexOf(tokens[t], StringComparison.Ordinal) < 0)
                    return false;
            }
            return true;
        }

        private void LocalizarEstePcNoRelatorio()
        {
            if (_dgvRelatorio == null) return;
            string sn = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.SerialNumber))
                ? _equipInfo.SerialNumber.Trim() : "";
            string host = (_equipInfo != null && !string.IsNullOrWhiteSpace(_equipInfo.Hostname))
                ? _equipInfo.Hostname.Trim() : (Environment.MachineName ?? "").Trim();

            if (string.IsNullOrEmpty(sn) && string.IsNullOrEmpty(host))
            {
                KansaiDialog.Info(this, "Kansai — Este PC", "Não foi possível identificar o S/N nem o Hostname deste equipamento.");
                return;
            }

            int idx = BuscarLinhaEstePcNaGrade(sn, host);
            if (idx < 0)
            {
                // Se houver algum filtro ativo (busca, KPI, periodo ou sala), limpa filtros e tenta novamente
                bool tinhaFiltro = (_txtBuscaRelatorio != null && !string.IsNullOrEmpty(_txtBuscaRelatorio.Text))
                    || _filtroKpiAtivo != FiltroKpiRelatorio.Todos
                    || (_cboPeriodoRelatorio != null && _cboPeriodoRelatorio.SelectedIndex > 0)
                    || (_cboSalaConferencia != null && _cboSalaConferencia.Visible && _cboSalaConferencia.SelectedIndex > 0);

                if (tinhaFiltro)
                {
                    if (_txtBuscaRelatorio != null) _txtBuscaRelatorio.Text = "";
                    _filtroKpiAtivo = FiltroKpiRelatorio.Todos;
                    if (_cboPeriodoRelatorio != null) _cboPeriodoRelatorio.SelectedIndex = 0;
                    if (_cboSalaConferencia != null && _cboSalaConferencia.Visible && _cboSalaConferencia.Items.Count > 0)
                        _cboSalaConferencia.SelectedIndex = 0;
                    AtualizarVisualKpiCards();
                    AplicarFiltroRelatorio();
                    idx = BuscarLinhaEstePcNaGrade(sn, host);
                }
            }

            if (idx >= 0 && idx < _dgvRelatorio.Rows.Count)
            {
                _dgvRelatorio.ClearSelection();
                DataGridViewRow row = _dgvRelatorio.Rows[idx];
                row.Selected = true;
                for (int c = 0; c < _dgvRelatorio.Columns.Count; c++)
                {
                    if (_dgvRelatorio.Columns[c].Visible)
                    {
                        try { _dgvRelatorio.CurrentCell = row.Cells[c]; } catch { }
                        break;
                    }
                }
                try { _dgvRelatorio.FirstDisplayedScrollingRowIndex = Math.Max(0, idx - 2); } catch { }
                _dgvRelatorio.Focus();
                return;
            }

            string idTxt = !string.IsNullOrEmpty(sn) ? ("S/N " + sn + " (" + host + ")") : host;
            KansaiDialog.Info(this,
                "Kansai — Este PC não encontrado",
                "O equipamento atual (" + idTxt + ") ainda não aparece na lista exibida.\r\n\r\nVerifique se a escola selecionada está correta ou marque 'Todas' para buscar em todas as escolas.");
        }

        private int BuscarLinhaEstePcNaGrade(string sn, string host)
        {
            if (_dgvRelatorio == null || _dgvRelatorio.Rows.Count == 0) return -1;
            int colSn = -1;
            int colHost = -1;
            for (int c = 0; c < _dgvRelatorio.Columns.Count; c++)
            {
                string nm = (_dgvRelatorio.Columns[c].Name ?? "").Trim();
                string ht = (_dgvRelatorio.Columns[c].HeaderText ?? "").Trim();
                if (string.Equals(nm, "SerialNumber", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(ht, "SerialNumber", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(ht, "S/N", StringComparison.OrdinalIgnoreCase))
                    colSn = c;
                else if (string.Equals(nm, "Hostname", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(ht, "Hostname", StringComparison.OrdinalIgnoreCase))
                    colHost = c;
            }

            if (colSn >= 0 && !string.IsNullOrEmpty(sn))
            {
                for (int r = 0; r < _dgvRelatorio.Rows.Count; r++)
                {
                    string val = (_dgvRelatorio.Rows[r].Cells[colSn].Value ?? "").ToString().Trim();
                    if (!string.IsNullOrEmpty(val) && string.Equals(val, sn, StringComparison.OrdinalIgnoreCase))
                        return r;
                }
            }
            if (colHost >= 0 && !string.IsNullOrEmpty(host))
            {
                for (int r = 0; r < _dgvRelatorio.Rows.Count; r++)
                {
                    string val = (_dgvRelatorio.Rows[r].Cells[colHost].Value ?? "").ToString().Trim();
                    if (!string.IsNullOrEmpty(val) && string.Equals(val, host, StringComparison.OrdinalIgnoreCase))
                        return r;
                }
            }
            return -1;
        }

        public static int ExportarRelatoriosParaZip(string pastaRelatorios, string caminhoZipDestino)
        {
            if (string.IsNullOrWhiteSpace(pastaRelatorios))
                return 0;

            string pastaBase = "";
            try { pastaBase = Path.GetDirectoryName(pastaRelatorios.TrimEnd('\\', '/')) ?? ""; } catch { }

            string[] csvs = Directory.Exists(pastaRelatorios)
                ? Directory.GetFiles(pastaRelatorios, "*.csv")
                : new string[0];
            Array.Sort(csvs);

            string pastaBaseXlsx = ExcelSyncService.ObterPastaBaseXlsx(pastaRelatorios);
            List<string> xlsxsOrig = new List<string>();
            List<string> xlsxsConf = new List<string>();
            if (Directory.Exists(pastaBaseXlsx))
            {
                string[] todosXlsx = Directory.GetFiles(pastaBaseXlsx, "*.xlsx");
                Array.Sort(todosXlsx);
                for (int i = 0; i < todosXlsx.Length; i++)
                {
                    if (todosXlsx[i].EndsWith(".orig.xlsx", StringComparison.OrdinalIgnoreCase))
                        xlsxsOrig.Add(todosXlsx[i]);
                    else
                        xlsxsConf.Add(todosXlsx[i]);
                }
            }

            List<string> arquivosOs = new List<string>();
            string pastaOs = !string.IsNullOrWhiteSpace(pastaBase) ? Path.Combine(pastaBase, "O.S") : "";
            if (!string.IsNullOrWhiteSpace(pastaOs) && Directory.Exists(pastaOs))
            {
                try
                {
                    string[] docs = Directory.GetFiles(pastaOs, "*.docx", SearchOption.AllDirectories);
                    Array.Sort(docs);
                    arquivosOs.AddRange(docs);
                }
                catch { }
            }

            int total = csvs.Length + xlsxsOrig.Count + xlsxsConf.Count + arquivosOs.Count;
            if (total == 0) return 0;

            string dirDest = Path.GetDirectoryName(caminhoZipDestino);
            if (!string.IsNullOrWhiteSpace(dirDest) && !Directory.Exists(dirDest))
                Directory.CreateDirectory(dirDest);

            if (File.Exists(caminhoZipDestino))
                File.Delete(caminhoZipDestino);

            using (ZipArchive zip = ZipFile.Open(caminhoZipDestino, ZipArchiveMode.Create))
            {
                for (int i = 0; i < csvs.Length; i++)
                {
                    string nome = "csv/" + Path.GetFileName(csvs[i]);
                    zip.CreateEntryFromFile(csvs[i], nome, CompressionLevel.Optimal);
                }
                for (int i = 0; i < xlsxsOrig.Count; i++)
                {
                    string fn = Path.GetFileName(xlsxsOrig[i]);
                    if (fn.EndsWith(".orig.xlsx", StringComparison.OrdinalIgnoreCase))
                        fn = fn.Substring(0, fn.Length - ".orig.xlsx".Length) + ".xlsx";
                    zip.CreateEntryFromFile(xlsxsOrig[i], "base/" + fn, CompressionLevel.Optimal);
                }
                for (int i = 0; i < xlsxsConf.Count; i++)
                {
                    string nome = "conferencia/" + Path.GetFileName(xlsxsConf[i]);
                    zip.CreateEntryFromFile(xlsxsConf[i], nome, CompressionLevel.Optimal);
                }
                for (int i = 0; i < arquivosOs.Count; i++)
                {
                    string rel = arquivosOs[i].Substring(pastaOs.Length).TrimStart('\\', '/').Replace('\\', '/');
                    if (string.IsNullOrWhiteSpace(rel)) continue;
                    zip.CreateEntryFromFile(arquivosOs[i], "os/" + rel, CompressionLevel.Optimal);
                }
            }
            return total;
        }

        private void BtnExportarZipRelatorios_Click(object sender, EventArgs e)
        {
            bool temCsv = Directory.Exists(_pastaRelatorios) && Directory.GetFiles(_pastaRelatorios, "*.csv").Length > 0;
            bool temXlsx = ExcelSyncService.ObterEscolasComPlanilhaVinculada(_pastaRelatorios).Count > 0;
            string pastaOs = Path.Combine(_pastaBase, "O.S");
            bool temOs = Directory.Exists(pastaOs) && Directory.GetFiles(pastaOs, "*.docx", SearchOption.AllDirectories).Length > 0;
            if (!temCsv && !temXlsx && !temOs)
            {
                KansaiDialog.Info(this, "Kansai — Exportar ZIP", "Nenhuma planilha (.csv / .xlsx) nem O.S. (.docx) encontrada para exportar.");
                return;
            }

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Exportar relatórios e O.S. organizados (.zip)";
                sfd.Filter = "Arquivo ZIP (*.zip)|*.zip";
                sfd.FileName = string.Format("Relatorios_Kansai_{0:yyyy-MM-dd}.zip", DateTime.Now);
                try
                {
                    string desk = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                    if (Directory.Exists(desk)) sfd.InitialDirectory = desk;
                }
                catch { }

                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    int qtd = ExportarRelatoriosParaZip(_pastaRelatorios, sfd.FileName);
                    bool abrir = KansaiDialog.Confirmar(this,
                        "Kansai — Exportação Concluída",
                        string.Format("{0} arquivo(s) exportado(s) em pastas organizadas (csv/, base/, conferencia/ e os/) para:\r\n{1}\r\n\r\nDeseja abrir a pasta onde o arquivo ZIP foi salvo?", qtd, sfd.FileName),
                        "Abrir Pasta", "Fechar", false);
                    if (abrir)
                    {
                        try { Process.Start("explorer.exe", "/select,\"" + sfd.FileName + "\""); } catch { }
                    }
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro na Exportação", "Não foi possível gerar o arquivo ZIP:\r\n" + ex.Message);
                }
            }
        }
    }

    /// <summary>
    /// DataGridView com DoubleBuffered + redimensionamento de colunas ao vivo (elimina o arrasto XOR invisível do WinForms).
    /// </summary>
    internal class LiveResizeDataGridView : DataGridView
    {
        public event Action ColunaRedimensionada;
        private bool _resizingCol;
        private int _resizeColIndex = -1;
        private int _resizeStartX;
        private int _resizeStartWidth;

        public LiveResizeDataGridView()
        {
            DoubleBuffered = true;
        }

        private int DetectarDivisoriaColuna(int mouseX, int mouseY)
        {
            if (!AllowUserToResizeColumns || mouseY < 0 || mouseY > ColumnHeadersHeight)
                return -1;
            for (int i = 0; i < Columns.Count; i++)
            {
                if (!Columns[i].Visible) continue;
                Rectangle r = GetColumnDisplayRectangle(i, false);
                if (r.Width > 0 && Math.Abs(mouseX - r.Right) <= 5)
                    return i;
            }
            return -1;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                int idx = DetectarDivisoriaColuna(e.X, e.Y);
                if (idx >= 0)
                {
                    if (e.Clicks == 2)
                    {
                        try { AutoResizeColumn(idx, DataGridViewAutoSizeColumnMode.AllCells); } catch { }
                        Action h = ColunaRedimensionada;
                        if (h != null) h();
                        return;
                    }
                    _resizingCol = true;
                    _resizeColIndex = idx;
                    _resizeStartX = e.X;
                    _resizeStartWidth = Columns[idx].Width;
                    Capture = true;
                    Cursor = Cursors.SizeWE;
                    return;
                }
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (_resizingCol && _resizeColIndex >= 0 && _resizeColIndex < Columns.Count)
            {
                int minW = Math.Max(28, Columns[_resizeColIndex].MinimumWidth);
                int novaLarg = Math.Max(minW, _resizeStartWidth + (e.X - _resizeStartX));
                Columns[_resizeColIndex].Width = novaLarg;
                Cursor = Cursors.SizeWE;
                return;
            }
            if (e.Button == MouseButtons.None)
            {
                if (DetectarDivisoriaColuna(e.X, e.Y) >= 0)
                    Cursor = Cursors.SizeWE;
                else if (Cursor == Cursors.SizeWE)
                    Cursor = Cursors.Default;
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (!_resizingCol && Cursor == Cursors.SizeWE)
                Cursor = Cursors.Default;
            base.OnMouseLeave(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (_resizingCol)
            {
                _resizingCol = false;
                _resizeColIndex = -1;
                Capture = false;
                Cursor = Cursors.Default;
                Action h = ColunaRedimensionada;
                if (h != null) h();
                return;
            }
            base.OnMouseUp(e);
        }
    }
}
