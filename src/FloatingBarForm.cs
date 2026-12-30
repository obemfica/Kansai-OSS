using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public class FloatingBarForm : Form
    {
        private const int WM_HOTKEY = 0x0312;
        private const int SW_RESTORE = 9;
        private const uint MOD_NONE = 0x0000;
        private const uint MOD_ALT = 0x0001;
        private const uint MOD_CONTROL = 0x0002;
        private const uint MOD_NOREPEAT = 0x4000;
        private const int VK_F1 = 0x70;
        private const int VK_F2 = 0x71;
        private const int VK_F3 = 0x72;
        private const int VK_1 = 0x31;
        private const int VK_2 = 0x32;
        private const int VK_3 = 0x33;

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        [DllImport("user32.dll")]
        public static extern bool AllowSetForegroundWindow(int dwProcessId);

        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        public static extern bool BringWindowToTop(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        private readonly string _escolaLabel;
        private readonly string _usuario;
        private readonly string _senha;
        private readonly string _localUser;
        private readonly string _localPass;
        private readonly string _localUser2;
        private readonly string _localPass2;
        private readonly bool _tentarContaLocal;
        private readonly string _unidadePendrive;
        private readonly string _pastaBaseOrigem;
        private readonly bool _ejetarPendrive;
        private readonly bool _modoLimpeza;
        private readonly double _espacoMinimoGb;
        private readonly bool _forcarWifi;
        private readonly string _wifiSsid;
        private readonly string _wifiFile;
        private readonly string _alvoExe;
        private readonly string _alvoArgs;
        private readonly string _alvoDir;
        private readonly string _nomeProcAlvo;
        private readonly string _flagCopia;
        private readonly bool _ejetarAntesDoLogin;
        private readonly int _timeoutTicks;

        private readonly HashSet<int> _pidsAntes = new HashSet<int>();
        private KyotoProgressControl _kyotoProg;
        private Label _lblStatus;
        private Label _lblPendrive;
        private Button _btnEmail;
        private Button _btnSenha;
        private Button _btnTeclado;
        private Button _btnWifiRetry;
        private Button _btnForcarEjecao;
        private System.Windows.Forms.Timer _timer;
        private bool _hkF1Ok;
        private bool _hkF2Ok;
        private bool _hkF3Ok;
        private long _ultimoDisparoEmailMs;
        private long _ultimoDisparoSenhaMs;
        private long _ultimoDisparoTecladoMs;

        private int _ticks;
        private int _ticksDesdePrompt;
        private int _ticksAposInicioEjecao;
        private int _ticksAposFim;
        private int _tentativasEjecao;
        private bool _tentandoEjetarAsync;
        private bool _podeIniciarLoginMesmoOcupado;
        private bool _ejecaoConcluida;
        private bool _prontoParaEjetar;
        private bool _podeFechar;
        private bool _promptAberto;
        private bool _conectandoWifi;
        private bool _wifiPreCheckFeito;
        private bool _tentandoContaLocal;
        private bool _contaLocalJaTentada;
        private bool _promptJaVisto;
        private bool _autoRetryWifiExecutado;
        private bool _aplicandoUpdatePendrive;
        private bool _updatePendriveConcluido;
        private bool _updatePendriveAplicadoComSucesso;
        private bool _instaladorIniciado;
        private bool _focoPromptOk;
        private bool _focoInstaladorOk;
        private int _novoPidInstalador;
        private bool _hotkeysAtivas;
        private bool _tecladoVirtualAberto;

        public FloatingBarForm(Dictionary<string, string> args, string usuario, string senha)
            : this(args, usuario, senha, "", "", "", "")
        {
        }

        public FloatingBarForm(Dictionary<string, string> args, string usuario, string senha, string localUser, string localPass)
            : this(args, usuario, senha, localUser, localPass, "", "")
        {
        }

        public FloatingBarForm(Dictionary<string, string> args, string usuario, string senha, string localUser, string localPass, string localUser2, string localPass2)
        {
            _escolaLabel = GetVal(args, "escola");
            _usuario = usuario ?? "";
            _senha = senha ?? "";
            _localUser = (localUser ?? "").Trim();
            _localPass = localPass ?? "";
            _localUser2 = (localUser2 ?? "").Trim();
            _localPass2 = localPass2 ?? "";
            bool temLocal1 = !string.IsNullOrWhiteSpace(_localUser) && !string.IsNullOrEmpty(_localPass);
            bool temLocal2 = !string.IsNullOrWhiteSpace(_localUser2) && !string.IsNullOrEmpty(_localPass2);
            _tentarContaLocal = GetVal(args, "tentarlocal") == "1" && (temLocal1 || temLocal2);
            _unidadePendrive = GetVal(args, "pendrive");
            _pastaBaseOrigem = GetVal(args, "pastabase");
            _ejetarPendrive = GetVal(args, "ejetar") == "1" && !string.IsNullOrWhiteSpace(_unidadePendrive);
            _modoLimpeza = GetVal(args, "limpeza") == "1";
            double gb;
            _espacoMinimoGb = double.TryParse(GetVal(args, "mingb"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out gb) ? gb : 4.0;
            _forcarWifi = GetVal(args, "wifi") == "1";
            _wifiSsid = GetVal(args, "wifissid");
            if (string.IsNullOrWhiteSpace(_wifiSsid)) _wifiSsid = WifiService.SsidPadrao;
            _wifiFile = GetVal(args, "wififile");
            _alvoExe = GetVal(args, "alvoexe");
            _alvoArgs = GetVal(args, "alvoargs");
            _alvoDir = GetVal(args, "alvodir");
            _nomeProcAlvo = GetVal(args, "procwatch");
            _flagCopia = GetVal(args, "flag");

            _ejetarAntesDoLogin = _ejetarPendrive && !_modoLimpeza;
            _ejecaoConcluida = !_ejetarPendrive;
            _prontoParaEjetar = _ejetarAntesDoLogin;
            _timeoutTicks = _modoLimpeza ? 320 : 200;

            if (!string.IsNullOrWhiteSpace(_nomeProcAlvo))
            {
                try
                {
                    foreach (Process p in Process.GetProcessesByName(_nomeProcAlvo))
                        _pidsAntes.Add(p.Id);
                }
                catch { }
            }

            InicializarLayout();
            if (!string.IsNullOrEmpty(_usuario))
                DefinirClipboardSeguro(_usuario);
        }

        private void InicializarLayout()
        {
            Text = "Kansai — Credenciais";
            Size = new Size(680, 232);
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            TopMost = true;
            BackColor = UiTheme.BgCanvas;
            StartPosition = FormStartPosition.Manual;
            Rectangle area = Screen.PrimaryScreen.WorkingArea;
            Location = new Point(area.Left + Math.Max(0, (area.Width - Width) / 2), area.Top + 14);
            KeyPreview = true;
            KeyDown += FloatingBarForm_KeyDown;
            UiTheme.AplicarIcone(this);

            // Cabecalho elegante com barra de progresso animada "Kyoto" (K = 0% -> o = 100%)
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 56;
            header.BackColor = UiTheme.NavyDeep;
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(12, 10, 34, 34));
            };

            _kyotoProg = new KyotoProgressControl();
            _kyotoProg.PalavraProgresso = "Kansai";
            _kyotoProg.Font = new Font("Segoe UI", 18f, FontStyle.Bold);
            _kyotoProg.BackColor = UiTheme.NavyDeep;
            _kyotoProg.FundoEscuro = true;
            _kyotoProg.Subtexto = _escolaLabel;
            _kyotoProg.SetBounds(54, 8, 608, 40);
            _kyotoProg.DefinirInstantaneo(18);
            header.Controls.Add(_kyotoProg);
            Controls.Add(header);

            TextBox txtUser = new TextBox();
            txtUser.Text = _usuario;
            txtUser.ReadOnly = true;
            txtUser.BackColor = Color.White;
            txtUser.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            txtUser.ForeColor = UiTheme.TextPrimary;
            txtUser.SetBounds(14, 66, 636, 24);
            Controls.Add(txtUser);

            _btnEmail = CriarBotaoBarra("1. E-mail (Ctrl+1 / Alt+1)", 14, 98, 160, UiTheme.AccentBlue, Color.White);
            _btnEmail.Click += delegate(object s, EventArgs e) { CopiarEmail(); };
            Controls.Add(_btnEmail);

            _btnSenha = CriarBotaoBarra("2. Senha (Ctrl+2 / Alt+2)", 180, 98, 160, UiTheme.SuccessGreen, Color.White);
            _btnSenha.Click += delegate(object s, EventArgs e) { CopiarSenha(); };
            Controls.Add(_btnSenha);

            _btnTeclado = CriarBotaoBarra("3. Teclado (Ctrl+3)", 346, 98, 122, Color.White, UiTheme.TextPrimary);
            _btnTeclado.Click += delegate(object s, EventArgs e) { AbrirTecladoVirtual(); };
            Controls.Add(_btnTeclado);

            _btnWifiRetry = CriarBotaoBarra("Wi-Fi + Login", 474, 98, 102, UiTheme.SoftBlueBg, UiTheme.NavyDeep);
            _btnWifiRetry.Visible = _forcarWifi;
            _btnWifiRetry.Click += delegate(object s, EventArgs e) { ConectarWifiEReabrirLogin(true); };
            Controls.Add(_btnWifiRetry);

            Button btnFechar = CriarBotaoBarra("Fechar", 582, 98, 68, Color.White, UiTheme.TextMuted);
            btnFechar.Click += delegate(object s, EventArgs e) { Close(); };
            Controls.Add(btnFechar);

            _lblStatus = new Label();
            _lblStatus.Text = _ejetarAntesDoLogin
                ? "Aguarde 1-2s: ejetando pendrive antes de abrir a tela de login..."
                : "E-mail já copiado! Ctrl+V, Tab, Ctrl+2/Alt+2 (senha), Ctrl+V e Enter | Ctrl+3/Alt+3 = Teclado.";
            _lblStatus.ForeColor = UiTheme.NavyMid;
            _lblStatus.Font = new Font("Segoe UI", 8.5f);
            _lblStatus.SetBounds(14, 136, 636, 20);
            Controls.Add(_lblStatus);

            _lblPendrive = new Label();
            if (_ejetarPendrive)
            {
                if (_ejetarAntesDoLogin)
                {
                    _lblPendrive.Text = "Pendrive (" + _unidadePendrive + "): ejetando com segurança antes do login...";
                    _lblPendrive.ForeColor = UiTheme.AccentBlue;
                }
                else if (_modoLimpeza)
                {
                    _lblPendrive.Text = "Pendrive (" + _unidadePendrive + "): será ejetado logo após o login e a cópia dos arquivos.";
                    _lblPendrive.ForeColor = UiTheme.TextMuted;
                }
                else
                {
                    _lblPendrive.Text = "Pendrive (" + _unidadePendrive + "): será ejetado após iniciar o instalador.";
                    _lblPendrive.ForeColor = UiTheme.TextMuted;
                }
            }
            else
            {
                _lblPendrive.Text = string.IsNullOrWhiteSpace(_unidadePendrive)
                    ? "Executado via disco local/rede (sem pendrive para ejetar)."
                    : ("Ejeção automática desativada nas opções (Pendrive " + _unidadePendrive + ").");
                _lblPendrive.ForeColor = UiTheme.TextMuted;
            }
            _lblPendrive.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            _lblPendrive.SetBounds(14, 160, _ejetarPendrive ? 480 : 636, 22);
            Controls.Add(_lblPendrive);

            _btnForcarEjecao = new Button();
            _btnForcarEjecao.Text = "Ejetar USB (" + _unidadePendrive + ")";
            _btnForcarEjecao.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            _btnForcarEjecao.BackColor = UiTheme.SoftBlueBg;
            _btnForcarEjecao.ForeColor = UiTheme.NavyDeep;
            _btnForcarEjecao.FlatStyle = FlatStyle.Flat;
            _btnForcarEjecao.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            _btnForcarEjecao.SetBounds(500, 157, 150, 26);
            _btnForcarEjecao.Visible = _ejetarPendrive;
            _btnForcarEjecao.Click += delegate(object s, EventArgs e) { AcionarEjecaoAsync(true); };
            Controls.Add(_btnForcarEjecao);

            _timer = new System.Windows.Forms.Timer();
            _timer.Interval = 1000;
            _timer.Tick += Timer_Tick;

            Shown += FloatingBarForm_Shown;
            FormClosed += FloatingBarForm_FormClosed;
        }

        private void FloatingBarForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (!_hotkeysAtivas) return;
            bool dig1 = (e.KeyCode == Keys.D1 || e.KeyCode == Keys.NumPad1);
            bool dig2 = (e.KeyCode == Keys.D2 || e.KeyCode == Keys.NumPad2);
            bool dig3 = (e.KeyCode == Keys.D3 || e.KeyCode == Keys.NumPad3);

            if ((_hkF1Ok && e.KeyCode == Keys.F1) || ((e.Alt || e.Control) && dig1))
            {
                AcionarEmailComDebounce();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if ((_hkF2Ok && e.KeyCode == Keys.F2) || ((e.Alt || e.Control) && dig2))
            {
                AcionarSenhaComDebounce();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if ((_hkF3Ok && e.KeyCode == Keys.F3) || ((e.Alt || e.Control) && dig3))
            {
                AcionarTecladoComDebounce();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private string ObterDicaEmail()
        {
            return "Ctrl+1 / Alt+1";
        }

        private string ObterDicaSenha()
        {
            return "Ctrl+2 / Alt+2";
        }

        private string ObterDicaTeclado()
        {
            return "Ctrl+3 / Alt+3";
        }

        private void AtualizarTextosAtalhosDisponiveis()
        {
            if (_btnEmail != null) _btnEmail.Text = "1. E-mail (Ctrl+1 / Alt+1)";
            if (_btnSenha != null) _btnSenha.Text = "2. Senha (Ctrl+2 / Alt+2)";
            if (_btnTeclado != null) _btnTeclado.Text = "3. Teclado (Ctrl+3)";
        }

        private void AcionarEmailComDebounce()
        {
            long agora = Environment.TickCount & 0x7FFFFFFF;
            if (Math.Abs(agora - _ultimoDisparoEmailMs) < 350) return;
            _ultimoDisparoEmailMs = agora;
            CopiarEmail();
        }

        private void AcionarSenhaComDebounce()
        {
            long agora = Environment.TickCount & 0x7FFFFFFF;
            if (Math.Abs(agora - _ultimoDisparoSenhaMs) < 350) return;
            _ultimoDisparoSenhaMs = agora;
            CopiarSenha();
        }

        private void AcionarTecladoComDebounce()
        {
            long agora = Environment.TickCount & 0x7FFFFFFF;
            if (Math.Abs(agora - _ultimoDisparoTecladoMs) < 350) return;
            _ultimoDisparoTecladoMs = agora;
            AbrirTecladoVirtual();
        }

        private static Button CriarBotaoBarra(string texto, int x, int y, int w, Color fundo, Color corTexto)
        {
            Button b = new Button();
            b.Text = texto;
            b.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            b.BackColor = fundo;
            b.ForeColor = corTexto;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = (fundo == Color.White) ? UiTheme.CardBorder : fundo;
            b.SetBounds(x, y, w, 30);
            return b;
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_HOTKEY)
            {
                int id = m.WParam.ToInt32();
                if (id == 1 || id == 3 || id == 7) AcionarEmailComDebounce();
                else if (id == 2 || id == 4 || id == 8) AcionarSenhaComDebounce();
                else if (id == 5 || id == 6 || id == 9) AcionarTecladoComDebounce();
            }
            base.WndProc(ref m);
        }

        private void FloatingBarForm_Shown(object sender, EventArgs e)
        {
            try
            {
                _hkF1Ok = RegisterHotKey(Handle, 1, MOD_NOREPEAT, VK_F1) || RegisterHotKey(Handle, 1, MOD_NONE, VK_F1);
                _hkF2Ok = RegisterHotKey(Handle, 2, MOD_NOREPEAT, VK_F2) || RegisterHotKey(Handle, 2, MOD_NONE, VK_F2);
                _hkF3Ok = RegisterHotKey(Handle, 5, MOD_NOREPEAT, VK_F3) || RegisterHotKey(Handle, 5, MOD_NONE, VK_F3);

                if (!RegisterHotKey(Handle, 3, MOD_ALT | MOD_NOREPEAT, VK_1)) RegisterHotKey(Handle, 3, MOD_ALT, VK_1);
                if (!RegisterHotKey(Handle, 4, MOD_ALT | MOD_NOREPEAT, VK_2)) RegisterHotKey(Handle, 4, MOD_ALT, VK_2);
                if (!RegisterHotKey(Handle, 6, MOD_ALT | MOD_NOREPEAT, VK_3)) RegisterHotKey(Handle, 6, MOD_ALT, VK_3);

                if (!RegisterHotKey(Handle, 7, MOD_CONTROL | MOD_NOREPEAT, VK_1)) RegisterHotKey(Handle, 7, MOD_CONTROL, VK_1);
                if (!RegisterHotKey(Handle, 8, MOD_CONTROL | MOD_NOREPEAT, VK_2)) RegisterHotKey(Handle, 8, MOD_CONTROL, VK_2);
                if (!RegisterHotKey(Handle, 9, MOD_CONTROL | MOD_NOREPEAT, VK_3)) RegisterHotKey(Handle, 9, MOD_CONTROL, VK_3);
            }
            catch { }

            AtualizarTextosAtalhosDisponiveis();
            _hotkeysAtivas = true;

            if (!_ejetarAntesDoLogin)
            {
                IniciarLoginOuWifi();
            }
            _timer.Start();
        }

        private string ObterSenhaWifiParaBarra()
        {
            if (!string.IsNullOrWhiteSpace(_wifiFile) && File.Exists(_wifiFile))
            {
                try
                {
                    return ConfigStore.DescriptografarTexto(File.ReadAllBytes(_wifiFile));
                }
                catch { }
            }
            return "";
        }

        private void IniciarLoginOuWifi()
        {
            if (_tentarContaLocal && !_contaLocalJaTentada)
            {
                _contaLocalJaTentada = true;
                TentarContaLocalAsync();
                return;
            }

            if (_forcarWifi && !_wifiPreCheckFeito)
            {
                _wifiPreCheckFeito = true;
                string atual;
                if (!WifiService.EstaConectadoNaRede(_wifiSsid, out atual))
                {
                    ConectarWifiEReabrirLogin(false);
                    return;
                }
            }

            if (string.IsNullOrWhiteSpace(_usuario) || string.IsNullOrWhiteSpace(_senha))
            {
                _kyotoProg.Progresso = 60;
                _kyotoProg.Subtexto = "Credenciais da escola ausentes";
                _lblStatus.Text = "Conta local falhou e a escola ativa não tem e-mail/senha cadastrados. Cadastre na aba Escolas.";
                _lblStatus.ForeColor = UiTheme.DangerRed;
                return;
            }

            AbrirPromptLogin(false);
        }

        private void TentarContaLocalAsync()
        {
            if (_tentandoContaLocal) return;
            _tentandoContaLocal = true;

            Thread t = new Thread(delegate()
            {
                List<KeyValuePair<string, string>> contas = new List<KeyValuePair<string, string>>();
                if (!string.IsNullOrWhiteSpace(_localUser) && !string.IsNullOrEmpty(_localPass))
                    contas.Add(new KeyValuePair<string, string>(_localUser, _localPass));
                if (!string.IsNullOrWhiteSpace(_localUser2) && !string.IsNullOrEmpty(_localPass2)
                    && !string.Equals(_localUser2, _localUser, StringComparison.OrdinalIgnoreCase))
                    contas.Add(new KeyValuePair<string, string>(_localUser2, _localPass2));

                string ultimoMotivo = "falha desconhecida";
                string contaAutenticada = "";
                bool sucesso = false;

                for (int cIdx = 0; cIdx < contas.Count && !sucesso; cIdx++)
                {
                    string usr = contas[cIdx].Key;
                    string pwd = contas[cIdx].Value;
                    bool ehFallback = (cIdx > 0);

                    for (int tent = 1; tent <= 2; tent++)
                    {
                        int tNum = tent;
                        int progBase = ehFallback ? ((tNum == 1) ? 45 : 52) : ((tNum == 1) ? 28 : 38);
                        AtualizarUiSeguro(delegate()
                        {
                            _kyotoProg.Progresso = progBase;
                            _kyotoProg.Subtexto = string.Format("Autenticando {0} (tentativa {1}/2)...", usr, tNum);
                            _lblStatus.Text = string.Format("Tentativa {0}/2{1}: iniciando manutenção automática com '{2}'...",
                                tNum, ehFallback ? " (fallback)" : "", usr);
                            _lblStatus.ForeColor = UiTheme.AccentBlue;
                        });

                        string motivo;
                        if (TentarExecutarComContaLocal(usr, pwd, out motivo))
                        {
                            sucesso = true;
                            contaAutenticada = usr;
                            break;
                        }

                        ultimoMotivo = motivo;
                        if (tent == 1)
                        {
                            AtualizarUiSeguro(delegate()
                            {
                                _lblStatus.Text = string.Format("Tentativa 1/2 ({0}) falhou: {1}. Tentando novamente (2/2)...", usr, motivo);
                                _lblStatus.ForeColor = UiTheme.WarningAmber;
                            });
                            Thread.Sleep(850);
                        }
                    }

                    if (!sucesso && cIdx + 1 < contas.Count)
                    {
                        string proxUsr = contas[cIdx + 1].Key;
                        AtualizarUiSeguro(delegate()
                        {
                            _lblStatus.Text = string.Format("'{0}' falhou 2x ({1}). Tentando fallback '{2}'...", usr, ultimoMotivo, proxUsr);
                            _lblStatus.ForeColor = UiTheme.WarningAmber;
                        });
                        Thread.Sleep(600);
                    }
                }

                if (sucesso)
                {
                    AtualizarUiSeguro(delegate()
                    {
                        _tentandoContaLocal = false;
                        LiberarCredenciais();
                        _kyotoProg.Progresso = 100;
                        _kyotoProg.Subtexto = "Autenticado com " + contaAutenticada + "! Manutenção aberta.";
                        _lblStatus.Text = "Conta local '" + contaAutenticada + "' autenticada! Manutenção Administrativa em execução.";
                        _lblStatus.ForeColor = UiTheme.SuccessGreen;
                        if (!_modoLimpeza)
                        {
                            _prontoParaEjetar = true;
                            _podeFechar = true;
                        }
                    });
                    return;
                }

                string resumoContas = contas.Count > 1
                    ? string.Format("'{0}' e '{1}'", contas[0].Key, contas[1].Key)
                    : (contas.Count == 1 ? "'" + contas[0].Key + "'" : "local");

                AtualizarUiSeguro(delegate()
                {
                    _tentandoContaLocal = false;
                    _kyotoProg.Progresso = 55;
                    _kyotoProg.Subtexto = "Contas locais indisponíveis — abrindo login da escola...";
                    _lblStatus.Text = string.Format("Conta local {0} falhou ({1}). Abrindo login da escola...", resumoContas, ultimoMotivo);
                    _lblStatus.ForeColor = UiTheme.WarningAmber;
                });

                Thread.Sleep(750);

                AtualizarUiSeguro(delegate()
                {
                    IniciarLoginOuWifi();
                });
            });
            t.IsBackground = true;
            t.Start();
        }

        private void AtualizarUiSeguro(Action acao)
        {
            try
            {
                if (!IsDisposed && IsHandleCreated)
                {
                    BeginInvoke((MethodInvoker)delegate()
                    {
                        if (IsDisposed || Disposing) return;
                        try { acao(); } catch { }
                    });
                }
            }
            catch { }
        }

        private bool TentarExecutarComContaLocal(string usuarioRaw, string senha, out string motivoErro)
        {
            motivoErro = "";
            string adminOkFlag = Path.Combine(Path.GetTempPath(), "kansai_lchk_" + Guid.NewGuid().ToString("N") + ".flag");
            try
            {
                string dominio, usuario;
                LocalAdminService.SepararDominioUsuario(usuarioRaw, out dominio, out usuario);

                using (SecureString sec = new SecureString())
                {
                    for (int i = 0; i < senha.Length; i++) sec.AppendChar(senha[i]);
                    sec.MakeReadOnly();

                    string argsLocal = _alvoArgs + " \"--requireadmin=1\" \"--adminokflag=" + adminOkFlag + "\"";
                    ProcessStartInfo psi = new ProcessStartInfo(_alvoExe, argsLocal);
                    psi.UseShellExecute = false;
                    psi.Domain = dominio;
                    psi.UserName = usuario;
                    psi.Password = sec;
                    psi.LoadUserProfile = false;
                    psi.WorkingDirectory = _alvoDir;

                    using (Process p = Process.Start(psi))
                    {
                        if (p == null)
                        {
                            motivoErro = "não foi possível iniciar o processo";
                            return false;
                        }

                        for (int i = 0; i < 60; i++)
                        {
                            if (File.Exists(adminOkFlag))
                            {
                                string resp = "";
                                try { resp = File.ReadAllText(adminOkFlag).Trim(); } catch { }
                                if (string.Equals(resp, "ADMIN_OK", StringComparison.OrdinalIgnoreCase))
                                    return true;
                                if (string.Equals(resp, "NOT_ADMIN", StringComparison.OrdinalIgnoreCase))
                                {
                                    motivoErro = "sem elevação de administrador (UAC)";
                                    return false;
                                }
                            }

                            if (p.HasExited)
                            {
                                if (File.Exists(adminOkFlag))
                                {
                                    string respExit = "";
                                    try { respExit = File.ReadAllText(adminOkFlag).Trim(); } catch { }
                                    if (string.Equals(respExit, "ADMIN_OK", StringComparison.OrdinalIgnoreCase))
                                        return true;
                                    if (string.Equals(respExit, "NOT_ADMIN", StringComparison.OrdinalIgnoreCase))
                                    {
                                        motivoErro = "sem elevação de administrador (UAC)";
                                        return false;
                                    }
                                }
                                motivoErro = "processo encerrou (código " + p.ExitCode + ")";
                                return false;
                            }

                            Thread.Sleep(100);
                        }

                        // Evita deixar processo filho orfao em caso de timeout
                        try { if (!p.HasExited) p.Kill(); } catch { }
                        motivoErro = "tempo esgotado aguardando autenticação";
                        return false;
                    }
                }
            }
            catch (Win32Exception wex)
            {
                if (wex.NativeErrorCode == 1326) motivoErro = "usuário ou senha incorretos";
                else if (wex.NativeErrorCode == 1331) motivoErro = "conta desativada";
                else if (wex.NativeErrorCode == 1327) motivoErro = "restrição de conta";
                else if (wex.NativeErrorCode == 5) motivoErro = "acesso negado";
                else motivoErro = wex.Message;
                return false;
            }
            catch (Exception ex)
            {
                motivoErro = ex.Message;
                return false;
            }
            finally
            {
                try { if (File.Exists(adminOkFlag)) File.Delete(adminOkFlag); } catch { }
            }
        }

        private void ConectarWifiEReabrirLogin(bool forcarReabertura)
        {
            if (_conectandoWifi) return;
            _conectandoWifi = true;
            _kyotoProg.Progresso = 45;
            _kyotoProg.Subtexto = "Conectando Wi-Fi '" + _wifiSsid + "'...";
            _lblStatus.Text = "Sem conexão em '" + _wifiSsid + "' — conectando Wi-Fi automaticamente antes do login...";
            _lblStatus.ForeColor = UiTheme.AccentBlue;
            if (_btnWifiRetry != null) _btnWifiRetry.Enabled = false;

            Thread t = new Thread(delegate()
            {
                ResultadoWifi rw = new ResultadoWifi { Conectado = false, Mensagem = "Erro ao conectar Wi-Fi." };
                try
                {
                    string senhaW = ObterSenhaWifiParaBarra();
                    rw = WifiService.GarantirConexaoRapida(_wifiSsid, senhaW, 9, null);
                }
                catch (Exception exW)
                {
                    rw.Mensagem = "Erro Wi-Fi: " + exW.Message;
                }

                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            if (IsDisposed || Disposing) return;
                            _conectandoWifi = false;
                            if (_btnWifiRetry != null) _btnWifiRetry.Enabled = true;
                            if (rw.Conectado)
                            {
                                _kyotoProg.Progresso = 65;
                                _kyotoProg.Subtexto = "Wi-Fi '" + _wifiSsid + "' conectado! Abrindo login...";
                                _lblStatus.Text = "Wi-Fi '" + _wifiSsid + "' conectado! Abrindo credenciais — dê Ctrl+V no e-mail.";
                                _lblStatus.ForeColor = UiTheme.SuccessGreen;
                            }
                            else
                            {
                                _kyotoProg.Progresso = 55;
                                _kyotoProg.Subtexto = "Abrindo login (Wi-Fi em segundo plano)...";
                                _lblStatus.Text = rw.Mensagem;
                                _lblStatus.ForeColor = UiTheme.WarningAmber;
                            }
                            AbrirPromptLogin(forcarReabertura);
                        });
                    }
                    else
                    {
                        _conectandoWifi = false;
                    }
                }
                catch { _conectandoWifi = false; }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void AbrirPromptLogin(bool permitirReabrir)
        {
            if (_promptAberto && !permitirReabrir) return;
            _promptAberto = true;
            _focoPromptOk = false;
            _ticksDesdePrompt = 0;

            if (!string.IsNullOrEmpty(_usuario))
                DefinirClipboardSeguro(_usuario);

            _kyotoProg.Progresso = Math.Max(_kyotoProg.Progresso, 65);
            _kyotoProg.Subtexto = _escolaLabel + " — aguardando login";
            _lblStatus.Text = string.Format("E-mail já copiado! Ctrl+V, Tab, {0} (senha), Ctrl+V e Enter | {1} = Teclado.", ObterDicaSenha(), ObterDicaTeclado());
            _lblStatus.ForeColor = UiTheme.NavyMid;

            object shell = null;
            try
            {
                Activate();
                AllowSetForegroundWindow(-1);
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType != null)
                {
                    shell = Activator.CreateInstance(shellType);
                    shellType.InvokeMember(
                        "ShellExecute",
                        System.Reflection.BindingFlags.InvokeMethod,
                        null,
                        shell,
                        new object[] { _alvoExe, _alvoArgs, _alvoDir, "runasuser", 1 });
                }
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "Erro ao abrir tela de login: " + ex.Message;
                _lblStatus.ForeColor = UiTheme.DangerRed;
            }
            finally
            {
                if (shell != null && Marshal.IsComObject(shell))
                    try { Marshal.FinalReleaseComObject(shell); } catch { }
            }
        }

        private static void DisporProcessos(Process[] lista)
        {
            if (lista == null) return;
            for (int i = 0; i < lista.Length; i++)
            {
                try { if (lista[i] != null) lista[i].Dispose(); } catch { }
            }
        }

        private void Timer_Tick(object sender, EventArgs e)
        {
            _ticks++;

            // Monitora CredentialUIBroker (foco + deteccao de falha de login por falta de internet)
            bool credAbertoAgora = false;
            if (_promptAberto && !_podeFechar)
            {
                Process[] creds = null;
                try
                {
                    creds = Process.GetProcessesByName("CredentialUIBroker");
                    for (int i = 0; i < creds.Length; i++)
                    {
                        if (creds[i].MainWindowHandle != IntPtr.Zero)
                        {
                            credAbertoAgora = true;
                            _promptJaVisto = true;
                            if (!_focoPromptOk && _ticksDesdePrompt <= 6)
                            {
                                TrazerParaFrente(creds[i].Id, creds[i].MainWindowHandle);
                                _focoPromptOk = true;
                            }
                            break;
                        }
                    }
                }
                catch { }
                finally { DisporProcessos(creds); }

                // Incrementa sempre para permitir o auto-retry de Wi-Fi se o prompt fechar sem autenticar!
                _ticksDesdePrompt++;

                if (_forcarWifi && _promptJaVisto && !credAbertoAgora && !_conectandoWifi && !_autoRetryWifiExecutado && _ticksDesdePrompt >= 3)
                {
                    bool adminRodando = false;
                    Process[] meus = null;
                    try
                    {
                        int meuPid;
                        string meuNome;
                        using (Process cur = Process.GetCurrentProcess())
                        {
                            meuPid = cur.Id;
                            meuNome = cur.ProcessName;
                        }
                        meus = Process.GetProcessesByName(meuNome);
                        for (int i = 0; i < meus.Length; i++)
                        {
                            if (meus[i].Id != meuPid) { adminRodando = true; break; }
                        }
                    }
                    catch { }
                    finally { DisporProcessos(meus); }

                    if (!adminRodando && !_instaladorIniciado)
                    {
                        string ssidAtual;
                        if (!WifiService.EstaConectadoNaRede(_wifiSsid, out ssidAtual))
                        {
                            _autoRetryWifiExecutado = true;
                            _promptJaVisto = false;
                            ConectarWifiEReabrirLogin(true);
                            return;
                        }
                    }
                }
            }

            if (!_podeFechar && !string.IsNullOrWhiteSpace(_flagCopia) && File.Exists(_flagCopia))
            {
                try { File.Delete(_flagCopia); } catch { }
                _prontoParaEjetar = true;
                _podeFechar = true;
                LiberarCredenciais();
                _kyotoProg.Progresso = 100;
                _kyotoProg.Subtexto = "Arquivos copiados! Manutenção rodando...";
                _lblStatus.Text = "Arquivos copiados! Limpeza rodando — pendrive sendo ejetado agora.";
                _lblStatus.ForeColor = UiTheme.SuccessGreen;
                if (!_ejecaoConcluida)
                {
                    _lblPendrive.Text = "Pendrive (" + _unidadePendrive + "): ejetando com segurança...";
                    _lblPendrive.ForeColor = UiTheme.AccentBlue;
                }
            }

            if (_promptAberto && !_instaladorIniciado && !string.IsNullOrWhiteSpace(_nomeProcAlvo))
            {
                Process[] atuais = null;
                try
                {
                    atuais = Process.GetProcessesByName(_nomeProcAlvo);
                    for (int i = 0; i < atuais.Length; i++)
                    {
                        if (!_pidsAntes.Contains(atuais[i].Id))
                        {
                            _instaladorIniciado = true;
                            _prontoParaEjetar = true;
                            _podeFechar = true;
                            _novoPidInstalador = atuais[i].Id;
                            try { AllowSetForegroundWindow(-1); AllowSetForegroundWindow(_novoPidInstalador); } catch { }
                            LiberarCredenciais();
                            _kyotoProg.Progresso = 100;
                            _kyotoProg.Subtexto = "Instalador iniciado com sucesso!";
                            _lblStatus.Text = "Instalador iniciado! Área de Transferência limpa.";
                            _lblStatus.ForeColor = UiTheme.SuccessGreen;
                            if (!_ejecaoConcluida)
                            {
                                _lblPendrive.Text = "Pendrive (" + _unidadePendrive + "): ejetando com segurança...";
                                _lblPendrive.ForeColor = UiTheme.AccentBlue;
                            }
                            break;
                        }
                    }
                }
                catch { }
                finally { DisporProcessos(atuais); }
            }

            if (_instaladorIniciado && !_focoInstaladorOk && _novoPidInstalador > 0)
            {
                try
                {
                    using (Process p = Process.GetProcessById(_novoPidInstalador))
                    {
                        if (p != null && p.MainWindowHandle != IntPtr.Zero)
                        {
                            TrazerParaFrente(p.Id, p.MainWindowHandle);
                            _focoInstaladorOk = true;
                        }
                    }
                }
                catch { }
            }

            if (_prontoParaEjetar && !_ejecaoConcluida)
            {
                // Se houver atualizacao silenciosa (.pending ou .downloading) no pendrive, aplica ANTES de ejetar!
                if (!_updatePendriveConcluido && !string.IsNullOrWhiteSpace(_pastaBaseOrigem)
                    && (File.Exists(UpdateService.ObterCaminhoPending(_pastaBaseOrigem)) || File.Exists(UpdateService.ObterCaminhoDownloading(_pastaBaseOrigem))))
                {
                    if (!_aplicandoUpdatePendrive)
                    {
                        _aplicandoUpdatePendrive = true;
                        _lblPendrive.Text = "Atualizando Kansai no pendrive em silêncio antes de ejetar...";
                        _lblPendrive.ForeColor = UiTheme.AccentBlue;
                        Thread tUpd = new Thread(delegate()
                        {
                            bool okUpd = false;
                            try
                            {
                                okUpd = UpdateService.AplicarAtualizacaoPendenteNoPendrive(_pastaBaseOrigem, delegate(string msg)
                                {
                                    try
                                    {
                                        if (!IsDisposed && IsHandleCreated)
                                            BeginInvoke((MethodInvoker)delegate() { _lblPendrive.Text = msg; });
                                    }
                                    catch { }
                                });
                            }
                            catch { }
                            finally
                            {
                                _updatePendriveAplicadoComSucesso = okUpd;
                                _updatePendriveConcluido = true;
                                _aplicandoUpdatePendrive = false;
                            }
                        });
                        tUpd.IsBackground = true;
                        tUpd.Start();
                    }
                    return;
                }
                _updatePendriveConcluido = true;

                _ticksAposInicioEjecao++;
                string msgEjetado = _updatePendriveAplicadoComSucesso
                    ? "Kansai atualizado e pendrive (" + _unidadePendrive + ") ejetado! Pode retirar."
                    : "Pendrive (" + _unidadePendrive + ") ejetado com segurança! Já pode retirar da máquina.";
                if (!Directory.Exists(_unidadePendrive + "\\"))
                {
                    MarcarPendriveEjetado(msgEjetado);
                }
                else if (!_tentandoEjetarAsync && _tentativasEjecao < 5)
                {
                    bool deveTentar = false;
                    if (_tentativasEjecao == 0 && _ticksAposInicioEjecao >= 1) deveTentar = true;
                    else if (_tentativasEjecao == 1 && _ticksAposInicioEjecao >= 2) deveTentar = true;
                    else if (_tentativasEjecao >= 2 && (_ticksAposInicioEjecao % 3 == 0)) deveTentar = true;

                    if (deveTentar)
                    {
                        // Tentativa 1: ejecao educada; Tentativa 2+: escala automaticamente para ejecao forcada segura (Flush + Dismount + Eject)!
                        bool escalarForcado = (_tentativasEjecao >= 1);
                        AcionarEjecaoAsync(escalarForcado);
                    }
                }
                else if (!_tentandoEjetarAsync && _tentativasEjecao >= 5)
                {
                    DestacarBotaoForcarEjecao();
                }

                // Se ja tentou 2x antes do login e o pendrive ainda esta ocupado, libera o login sem travar o tecnico e continua tentando ejetar!
                if (_ejetarAntesDoLogin && !_podeIniciarLoginMesmoOcupado && _tentativasEjecao >= 2 && _ticksAposInicioEjecao >= 4)
                {
                    _podeIniciarLoginMesmoOcupado = true;
                }
            }

            if (_ejetarAntesDoLogin && (_ejecaoConcluida || _podeIniciarLoginMesmoOcupado) && !_promptAberto && !_conectandoWifi && !_tentandoContaLocal && !_podeFechar)
            {
                IniciarLoginOuWifi();
            }

            if (_podeFechar && _ejecaoConcluida)
            {
                _ticksAposFim++;
                int espera = (_ejetarPendrive && !_ejetarAntesDoLogin) ? 3 : 2;
                if (_ticksAposFim >= espera)
                {
                    if (_instaladorIniciado && !_focoInstaladorOk && _novoPidInstalador > 0)
                    {
                        try
                        {
                            Process p = Process.GetProcessById(_novoPidInstalador);
                            if (p != null) TrazerParaFrente(p.Id, p.MainWindowHandle);
                        }
                        catch { }
                    }
                    _timer.Stop();
                    Close();
                }
            }
            else if (_podeFechar && !_ejecaoConcluida && _ejetarPendrive)
            {
                // Mantem a barra aberta destacando o botao Forcar Ejecao ate o pendrive sair ou o usuario clicar em Fechar!
                DestacarBotaoForcarEjecao();
            }
            else if (_ticks >= _timeoutTicks && !_ejetarPendrive)
            {
                _timer.Stop();
                Close();
            }
        }

        private void MarcarPendriveEjetado(string msgEjetado)
        {
            _ejecaoConcluida = true;
            _kyotoProg.Progresso = Math.Max(_kyotoProg.Progresso, 40);
            _lblPendrive.Text = msgEjetado;
            _lblPendrive.ForeColor = UiTheme.SuccessGreen;
            if (_btnForcarEjecao != null) _btnForcarEjecao.Visible = false;
        }

        private void DestacarBotaoForcarEjecao()
        {
            if (_ejecaoConcluida) return;
            _lblPendrive.Text = "Pendrive (" + _unidadePendrive + ") ainda em uso — clique em 'Forçar Ejeção' para liberar.";
            _lblPendrive.ForeColor = UiTheme.WarningAmber;
            if (_btnForcarEjecao != null)
            {
                _btnForcarEjecao.Visible = true;
                _btnForcarEjecao.Text = "Forçar Ejeção (" + _unidadePendrive + ")";
                _btnForcarEjecao.BackColor = Color.FromArgb(217, 119, 6);
                _btnForcarEjecao.ForeColor = Color.White;
                _btnForcarEjecao.FlatAppearance.BorderSize = 0;
            }
        }

        private void AcionarEjecaoAsync(bool forcar)
        {
            if (_tentandoEjetarAsync || _ejecaoConcluida || string.IsNullOrWhiteSpace(_unidadePendrive)) return;
            _tentandoEjetarAsync = true;
            _tentativasEjecao++;
            int numTent = _tentativasEjecao;

            AtualizarUiSeguro(delegate()
            {
                if (_btnForcarEjecao != null) _btnForcarEjecao.Enabled = false;
                if (forcar && numTent <= 5)
                {
                    _lblPendrive.Text = string.Format("Pendrive ({0}) ocupado — aplicando ejeção segura ({1}/5)...", _unidadePendrive, numTent);
                    _lblPendrive.ForeColor = UiTheme.AccentBlue;
                }
                else if (forcar)
                {
                    _lblPendrive.Text = "Forçando ejeção segura do pendrive (" + _unidadePendrive + ")...";
                    _lblPendrive.ForeColor = UiTheme.AccentBlue;
                }
                else if (numTent > 1)
                {
                    _lblPendrive.Text = string.Format("Pendrive ({0}) ocupado — nova tentativa ({1}/5)...", _unidadePendrive, numTent);
                    _lblPendrive.ForeColor = UiTheme.WarningAmber;
                }
            });

            Thread tEj = new Thread(delegate()
            {
                bool ok = false;
                try
                {
                    ok = HardwareService.TentarEjetarPendrive(_unidadePendrive, forcar);
                }
                catch { ok = !Directory.Exists(_unidadePendrive + "\\"); }
                finally
                {
                    AtualizarUiSeguro(delegate()
                    {
                        _tentandoEjetarAsync = false;
                        if (_btnForcarEjecao != null) _btnForcarEjecao.Enabled = true;

                        if (ok || !Directory.Exists(_unidadePendrive + "\\"))
                        {
                            string msgOk = _updatePendriveAplicadoComSucesso
                                ? "Kansai atualizado e pendrive (" + _unidadePendrive + ") ejetado! Pode retirar."
                                : "Pendrive (" + _unidadePendrive + ") ejetado com segurança! Já pode retirar da máquina.";
                            MarcarPendriveEjetado(msgOk);
                        }
                        else if (forcar)
                        {
                            DestacarBotaoForcarEjecao();
                            _lblPendrive.Text = "Ainda em uso — feche apps abertos em " + _unidadePendrive + " e clique em 'Forçar Ejeção'.";
                        }
                    });
                }
            });
            tEj.IsBackground = true;
            tEj.Start();
        }

        private void CopiarEmail()
        {
            if (string.IsNullOrEmpty(_usuario)) return;
            if (DefinirClipboardSeguro(_usuario))
            {
                _lblStatus.Text = "E-mail copiado (" + ObterDicaEmail() + ")! Dê Ctrl+V em 'Endereço de email'.";
                _lblStatus.ForeColor = UiTheme.AccentBlue;
            }
            else
            {
                _lblStatus.Text = "Área de Transferência ocupada — pressione " + ObterDicaEmail() + " novamente.";
                _lblStatus.ForeColor = UiTheme.WarningAmber;
            }
        }

        private void CopiarSenha()
        {
            if (string.IsNullOrEmpty(_senha)) return;
            if (DefinirClipboardSeguro(_senha))
            {
                _kyotoProg.Progresso = Math.Max(_kyotoProg.Progresso, 85);
                _lblStatus.Text = "Senha copiada (" + ObterDicaSenha() + ")! Dê Ctrl+V em 'Senha' e aperte Enter.";
                _lblStatus.ForeColor = UiTheme.SuccessGreen;
            }
            else
            {
                _lblStatus.Text = "Área de Transferência ocupada — pressione " + ObterDicaSenha() + " novamente.";
                _lblStatus.ForeColor = UiTheme.WarningAmber;
            }
        }

        private void AbrirTecladoVirtual()
        {
            try
            {
                Process[] osks = Process.GetProcessesByName("osk");
                if (osks.Length > 0)
                {
                    TrazerParaFrente(osks[0].Id, osks[0].MainWindowHandle);
                    _lblStatus.Text = "Teclado Virtual já está aberto (" + ObterDicaTeclado() + ").";
                    _lblStatus.ForeColor = UiTheme.AccentBlue;
                    return;
                }
                string oskPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), @"System32\osk.exe");
                if (!File.Exists(oskPath)) oskPath = "osk.exe";

                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType != null)
                {
                    object shell = Activator.CreateInstance(shellType);
                    shellType.InvokeMember("ShellExecute", System.Reflection.BindingFlags.InvokeMethod, null, shell, new object[] { oskPath, "", "", "open", 1 });
                    _tecladoVirtualAberto = true;
                    _lblStatus.Text = "Teclado Virtual aberto (" + ObterDicaTeclado() + ")!";
                    _lblStatus.ForeColor = UiTheme.AccentBlue;
                }
            }
            catch
            {
                try
                {
                    string tabTip = @"C:\Program Files\Common Files\Microsoft Shared\Ink\TabTip.exe";
                    if (File.Exists(tabTip))
                    {
                        Process.Start(tabTip);
                        _tecladoVirtualAberto = true;
                    }
                }
                catch { }
            }
        }

        private void FecharTecladoVirtual()
        {
            if (!_tecladoVirtualAberto) return;
            _tecladoVirtualAberto = false;
            string[] nomes = new string[] { "osk", "TabTip" };
            for (int n = 0; n < nomes.Length; n++)
            {
                try
                {
                    Process[] procs = Process.GetProcessesByName(nomes[n]);
                    for (int i = 0; i < procs.Length; i++)
                    {
                        try { procs[i].CloseMainWindow(); } catch { }
                    }
                    if (procs.Length > 0)
                    {
                        Thread.Sleep(200);
                        for (int i = 0; i < procs.Length; i++)
                        {
                            try { if (!procs[i].HasExited) procs[i].Kill(); } catch { }
                        }
                    }
                }
                catch { }
            }
        }

        protected override void OnHandleDestroyed(EventArgs e)
        {
            DesregistrarHotkeysInterno();
            base.OnHandleDestroyed(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_timer != null)
                {
                    try { _timer.Stop(); _timer.Dispose(); } catch { }
                    _timer = null;
                }
            }
            base.Dispose(disposing);
        }

        private void DesregistrarHotkeysInterno()
        {
            if (!_hotkeysAtivas) return;
            try
            {
                if (IsHandleCreated)
                {
                    for (int id = 1; id <= 9; id++) UnregisterHotKey(Handle, id);
                }
            }
            catch { }
            _hotkeysAtivas = false;
        }

        private void LiberarCredenciais()
        {
            try { Clipboard.Clear(); } catch { }
            DesregistrarHotkeysInterno();
            FecharTecladoVirtual();
        }

        private void FloatingBarForm_FormClosed(object sender, FormClosedEventArgs e)
        {
            try { if (_timer != null) _timer.Stop(); } catch { }
            LiberarCredenciais();
            try
            {
                if (!string.IsNullOrWhiteSpace(_flagCopia) && File.Exists(_flagCopia))
                    File.Delete(_flagCopia);
            }
            catch { }
            try
            {
                if (!string.IsNullOrWhiteSpace(_wifiFile) && File.Exists(_wifiFile))
                {
                    try { File.WriteAllBytes(_wifiFile, new byte[64]); } catch { }
                    File.Delete(_wifiFile);
                }
            }
            catch { }

            // Evita corrida se tUpd ja estiver aplicando a atualizacao em background
            if (!_aplicandoUpdatePendrive && !_updatePendriveAplicadoComSucesso && !string.IsNullOrWhiteSpace(_pastaBaseOrigem) && UpdateService.ExisteAtualizacaoPendente(_pastaBaseOrigem))
            {
                try { UpdateService.AplicarAtualizacaoPendenteNoPendrive(_pastaBaseOrigem, null); } catch { }
            }
        }

        public static bool DefinirClipboardSeguro(string texto)
        {
            if (string.IsNullOrEmpty(texto)) return false;
            for (int i = 0; i < 12; i++)
            {
                try
                {
                    Clipboard.SetDataObject(texto, true, 5, 25);
                    if (string.Equals(Clipboard.GetText(), texto, StringComparison.Ordinal))
                        return true;
                }
                catch { }
                Thread.Sleep(35);
            }
            return false;
        }

        public static void TrazerParaFrente(int pid, IntPtr hwnd)
        {
            try { AllowSetForegroundWindow(-1); } catch { }
            if (pid > 0)
            {
                try { AllowSetForegroundWindow(pid); } catch { }
            }
            if (hwnd != IntPtr.Zero)
            {
                try { ShowWindow(hwnd, SW_RESTORE); } catch { }
                try { BringWindowToTop(hwnd); } catch { }
                try { SetForegroundWindow(hwnd); } catch { }
            }
        }

        private static string GetVal(Dictionary<string, string> d, string k)
        {
            string v;
            return (d != null && d.TryGetValue(k, out v) && v != null) ? v : "";
        }
    }
}
