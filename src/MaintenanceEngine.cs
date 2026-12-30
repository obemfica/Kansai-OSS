using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.DirectoryServices;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.ServiceProcess;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace Kansai
{
    public class ResultadoLimpeza
    {
        public string LetraUnidade { get; set; }
        public double LivreAntesMb { get; set; }
        public double LivreDepoisMb { get; set; }
        public double LiberadoMb { get; set; }
        public int PerfisRemovidos { get; set; }
        public int DriversRemovidos { get; set; }
    }

    public static class MaintenanceEngine
    {
        public const string PastaProgramData = @"C:\ProgramData\Kansai";
        public const string NomeExeInstalado = "Kansai.exe";
        public const string NomeTarefaSemanal = "Kansai_LimpezaSemanal";
        public const string CaminhoLogSemanal = @"C:\ProgramData\Kansai\limpeza_semanal.log";

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern uint SHEmptyRecycleBin(IntPtr hwnd, string pszRootPath, uint dwFlags);
        private const uint SHERB_NOCONFIRMATION = 0x00000001;
        private const uint SHERB_NOPROGRESSUI = 0x00000002;
        private const uint SHERB_NOSOUND = 0x00000004;

        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [StructLayout(LayoutKind.Sequential)]
        private struct SYSTEMTIME
        {
            public ushort Year;
            public ushort Month;
            public ushort DayOfWeek;
            public ushort Day;
            public ushort Hour;
            public ushort Minute;
            public ushort Second;
            public ushort Milliseconds;
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetSystemTime(ref SYSTEMTIME st);

        private static bool AjustarRelogioUtc(long utcTicks)
        {
            try
            {
                DateTime dt = new DateTime(utcTicks, DateTimeKind.Utc);
                if (dt.Year < 2025 || dt.Year > 2100) return false;
                SYSTEMTIME st = new SYSTEMTIME
                {
                    Year = (ushort)dt.Year,
                    Month = (ushort)dt.Month,
                    DayOfWeek = (ushort)dt.DayOfWeek,
                    Day = (ushort)dt.Day,
                    Hour = (ushort)dt.Hour,
                    Minute = (ushort)dt.Minute,
                    Second = (ushort)dt.Second,
                    Milliseconds = (ushort)dt.Millisecond
                };
                return SetSystemTime(ref st);
            }
            catch { return false; }
        }

        private static readonly HashSet<string> NomesFixosProtegidos = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "ANOS_INICIAIS",
            "BLUELAB",
            "SUPORTE",
            "ADMINISTRADOR",
            "ADMINISTRATOR",
            "PUBLIC",
            "PUBLICO",
            "DEFAULT",
            "DEFAULT USER",
            "ALL USERS",
            "DEFAULTUSER0",
            "WDAGUTILITYACCOUNT",
            "GUEST",
            "CONVIDADO",
            "SERVICES",
            "CONSOLE",
            "SYSTEM"
        };

        public static void LimparTempUsuarioRapido(string letraUnidade)
        {
            try
            {
                string temp = Path.GetTempPath();
                LimparConteudoPasta(temp);

                string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrEmpty(localApp))
                {
                    LimparConteudoPasta(Path.Combine(localApp, "CrashDumps"));
                    LimparConteudoPasta(Path.Combine(localApp, @"Microsoft\Windows\INetCache"));
                    LimparCachesNavegadoresPerfil(localApp);
                }
                EsvaziarLixeira(letraUnidade);
            }
            catch { }
        }

        public static int ExecutarModoAdmin(Dictionary<string, string> args)
        {
            string origemInst = GetArg(args, "origem");
            string destinoInst = GetArg(args, "destino");
            string desktop = GetArg(args, "desktop");
            bool instalarBm = GetArg(args, "instalar") == "1";
            bool limparAgora = GetArg(args, "limpar") == "1";
            bool removerPerfis = GetArg(args, "perfis") == "1";
            bool forcarWifi = GetArg(args, "wifi") == "1";
            bool desativarWidgets = GetArg(args, "nowidgets") == "1";
            bool desativarCopilot = GetArg(args, "nocopilot") == "1";
            bool limparEmmcSec = GetArg(args, "limparemmc") == "1";
            bool alertaBootEmmc = GetArg(args, "alertaemmc") == "1";
            int emmcIdx = -1;
            int ssdIdx = -1;
            int ssdGb = 128;
            if (!int.TryParse(GetArg(args, "emmcidx"), out emmcIdx)) emmcIdx = -1;
            if (!int.TryParse(GetArg(args, "ssdidx"), out ssdIdx)) ssdIdx = -1;
            if (!int.TryParse(GetArg(args, "ssdgb"), out ssdGb) || ssdGb <= 0) ssdGb = 128;
            bool jaCopiadoFlag = GetArg(args, "jacopiado") == "1";
            string wifiSsid = GetArg(args, "wifissid");
            if (string.IsNullOrWhiteSpace(wifiSsid)) wifiSsid = WifiService.SsidPadrao;
            string wifiFile = GetArg(args, "wififile");
            string flagCopia = GetArg(args, "flag");
            string staging = GetArg(args, "staging");
            string exeOrigem = GetArg(args, "exeorigem");
            if (string.IsNullOrWhiteSpace(exeOrigem) || !File.Exists(exeOrigem)) exeOrigem = Application.ExecutablePath;
            bool requireAdmin = GetArg(args, "requireadmin") == "1";
            string adminOkFlag = GetArg(args, "adminokflag");
            bool syncClock = GetArg(args, "syncclock") == "1";
            long syncUtcTicks = 0;
            long.TryParse(GetArg(args, "utcticks"), NumberStyles.Integer, CultureInfo.InvariantCulture, out syncUtcTicks);

            bool ehAdminAtual = LocalAdminService.UsuarioAtualEhAdministrador();
            if (requireAdmin && !ehAdminAtual)
            {
                if (!string.IsNullOrWhiteSpace(adminOkFlag))
                {
                    try { File.WriteAllText(adminOkFlag, "NOT_ADMIN"); } catch { }
                }
                return 740;
            }
            if (!string.IsNullOrWhiteSpace(adminOkFlag))
            {
                try { File.WriteAllText(adminOkFlag, "ADMIN_OK"); } catch { }
            }

            string wifiSenha = LerSenhaWifiSegura(wifiFile);

            string letra = HardwareService.ObterLetraUnidade(desktop);
            string destinoExeSemanal = Path.Combine(PastaProgramData, NomeExeInstalado);

            // Sempre exibe a janela grafica de Manutencao Administrativa para mostrar em tempo real tudo o que acontece
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Form progForm = new Form();
            progForm.Text = "Kansai — Manutenção Administrativa";
            progForm.Size = new Size(620, 415);
            progForm.FormBorderStyle = FormBorderStyle.FixedDialog;
            progForm.MaximizeBox = false;
            progForm.StartPosition = FormStartPosition.Manual;
            Rectangle areaTela = Screen.PrimaryScreen.WorkingArea;
            int posX = areaTela.Left + Math.Max(0, (areaTela.Width - progForm.Width) / 2);
            int posY = areaTela.Top + 254;
            if (posY + progForm.Height > areaTela.Bottom - 8)
                posY = Math.Max(areaTela.Top + 14, areaTela.Bottom - progForm.Height - 8);
            progForm.Location = new Point(posX, posY);
            progForm.TopMost = true;
            progForm.BackColor = UiTheme.BgCanvas;
            UiTheme.AplicarIcone(progForm);

            Panel topo = new Panel();
            topo.Dock = DockStyle.Top;
            topo.Height = 82;
            topo.BackColor = UiTheme.NavyDeep;
            topo.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(16, 17, 46, 46));
            };

            KyotoProgressControl kyotoProg = new KyotoProgressControl();
            kyotoProg.PalavraProgresso = "Kansai";
            kyotoProg.Font = new Font("Segoe UI", 26f, FontStyle.Bold);
            kyotoProg.BackColor = UiTheme.NavyDeep;
            kyotoProg.FundoEscuro = true;
            kyotoProg.Subtexto = "Preparando manutenção administrativa...";
            kyotoProg.SetBounds(72, 14, 524, 56);
            topo.Controls.Add(kyotoProg);
            progForm.Controls.Add(topo);

            TextBox txtLog = new TextBox();
            txtLog.Multiline = true;
            txtLog.ReadOnly = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            txtLog.Font = new Font("Consolas", 9f);
            txtLog.BackColor = Color.FromArgb(18, 24, 38);
            txtLog.ForeColor = Color.FromArgb(224, 234, 248);
            txtLog.BorderStyle = BorderStyle.FixedSingle;
            txtLog.SetBounds(16, 96, 572, 266);
            progForm.Controls.Add(txtLog);

            // Card executivo de resultado da limpeza (Antes -> Depois -> Liberado), exibido ao concluir limpeza
            int fechadoPeloUsuario = 0;
            Panel pnlResumoLimpeza = new Panel();
            pnlResumoLimpeza.Visible = false;
            pnlResumoLimpeza.BackColor = Color.White;
            pnlResumoLimpeza.SetBounds(16, 92, 572, 108);
            pnlResumoLimpeza.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen pen = new Pen(Color.FromArgb(203, 213, 225), 1f))
                    pe.Graphics.DrawRectangle(pen, 0, 0, pnlResumoLimpeza.Width - 1, pnlResumoLimpeza.Height - 1);
                using (SolidBrush br = new SolidBrush(UiTheme.SuccessGreen))
                    pe.Graphics.FillRectangle(br, 0, 0, 5, pnlResumoLimpeza.Height);
            };

            Label lblResTit = new Label();
            lblResTit.UseMnemonic = false;
            lblResTit.Text = "RESULTADO DA LIMPEZA KANSAI";
            lblResTit.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            lblResTit.ForeColor = Color.FromArgb(21, 128, 61);
            lblResTit.SetBounds(14, 7, 360, 18);
            pnlResumoLimpeza.Controls.Add(lblResTit);

            Button btnFecharResumo = new Button();
            btnFecharResumo.Text = "Fechar (6s)";
            btnFecharResumo.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            btnFecharResumo.BackColor = Color.FromArgb(241, 245, 249);
            btnFecharResumo.ForeColor = UiTheme.NavyDeep;
            btnFecharResumo.FlatStyle = FlatStyle.Flat;
            btnFecharResumo.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnFecharResumo.Cursor = Cursors.Hand;
            btnFecharResumo.SetBounds(464, 5, 96, 24);
            btnFecharResumo.Click += delegate(object s, EventArgs e)
            {
                Interlocked.Exchange(ref fechadoPeloUsuario, 1);
                try { progForm.Close(); } catch { }
            };
            pnlResumoLimpeza.Controls.Add(btnFecharResumo);

            Label lblValAntes, lblValDepois, lblValLiberado;
            pnlResumoLimpeza.Controls.Add(CriarBlocoMetricaLimpeza("LIVRE ANTES", 14, 32, 172, Color.FromArgb(255, 251, 235), Color.FromArgb(253, 230, 138), Color.FromArgb(180, 83, 9), out lblValAntes));
            pnlResumoLimpeza.Controls.Add(CriarBlocoMetricaLimpeza("LIVRE AGORA", 196, 32, 172, Color.FromArgb(240, 253, 244), Color.FromArgb(187, 247, 208), Color.FromArgb(21, 128, 61), out lblValDepois));
            pnlResumoLimpeza.Controls.Add(CriarBlocoMetricaLimpeza("ESPAÇO LIBERADO", 378, 32, 182, Color.FromArgb(239, 246, 255), Color.FromArgb(191, 219, 254), Color.FromArgb(29, 78, 216), out lblValLiberado));

            Label lblResRodape = new Label();
            lblResRodape.UseMnemonic = false;
            lblResRodape.Font = new Font("Segoe UI", 8.1f);
            lblResRodape.ForeColor = Color.FromArgb(71, 85, 105);
            lblResRodape.SetBounds(14, 84, 546, 18);
            pnlResumoLimpeza.Controls.Add(lblResRodape);
            progForm.Controls.Add(pnlResumoLimpeza);

            // Banner de alerta persistente (SSD + eMMC): fica em primeiro plano ate o analista clicar em 'OK — Entendi'
            bool alertaPersistenteAtivo = false;
            Panel pnlAlertaDisco = new Panel();
            pnlAlertaDisco.Visible = false;
            pnlAlertaDisco.BackColor = Color.FromArgb(254, 242, 242);
            pnlAlertaDisco.SetBounds(16, 92, 572, 108);
            pnlAlertaDisco.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen pen = new Pen(Color.FromArgb(248, 113, 113), 1.5f))
                    pe.Graphics.DrawRectangle(pen, 0, 0, pnlAlertaDisco.Width - 1, pnlAlertaDisco.Height - 1);
                using (SolidBrush br = new SolidBrush(Color.FromArgb(220, 38, 38)))
                    pe.Graphics.FillRectangle(br, 0, 0, 6, pnlAlertaDisco.Height);
            };

            Label lblAlTit = new Label();
            lblAlTit.UseMnemonic = false;
            lblAlTit.Text = "ALERTA DE ARMAZENAMENTO — ATENÇÃO ANALISTA!";
            lblAlTit.Font = new Font("Segoe UI", 8.8f, FontStyle.Bold);
            lblAlTit.ForeColor = Color.FromArgb(153, 27, 27);
            lblAlTit.SetBounds(16, 8, 420, 18);
            pnlAlertaDisco.Controls.Add(lblAlTit);

            Label lblAlMsg = new Label();
            lblAlMsg.UseMnemonic = false;
            lblAlMsg.Font = new Font("Segoe UI", 8.6f, FontStyle.Bold);
            lblAlMsg.ForeColor = Color.FromArgb(127, 29, 29);
            lblAlMsg.SetBounds(16, 28, 384, 72);
            pnlAlertaDisco.Controls.Add(lblAlMsg);

            Button btnAbrirDiskMgmt = new Button();
            btnAbrirDiskMgmt.Text = "Abrir Gerenc. Disco";
            btnAbrirDiskMgmt.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
            btnAbrirDiskMgmt.BackColor = Color.FromArgb(245, 158, 11);
            btnAbrirDiskMgmt.ForeColor = Color.White;
            btnAbrirDiskMgmt.FlatStyle = FlatStyle.Flat;
            btnAbrirDiskMgmt.FlatAppearance.BorderSize = 0;
            btnAbrirDiskMgmt.Cursor = Cursors.Hand;
            btnAbrirDiskMgmt.SetBounds(408, 16, 150, 34);
            btnAbrirDiskMgmt.Click += delegate(object s, EventArgs e)
            {
                try
                {
                    ProcessStartInfo psiDm = new ProcessStartInfo("diskmgmt.msc");
                    psiDm.UseShellExecute = true;
                    Process.Start(psiDm);
                }
                catch (Exception exDm)
                {
                    KansaiDialog.Erro(progForm, "Kansai — Gerenciamento de Disco", "Não foi possível abrir o Gerenciamento de Disco (diskmgmt.msc):\r\n\r\n" + exDm.Message);
                }
            };
            pnlAlertaDisco.Controls.Add(btnAbrirDiskMgmt);

            Button btnEntendiAlerta = new Button();
            btnEntendiAlerta.Text = "OK — Entendi";
            btnEntendiAlerta.Font = new Font("Segoe UI", 8.6f, FontStyle.Bold);
            btnEntendiAlerta.BackColor = Color.FromArgb(220, 38, 38);
            btnEntendiAlerta.ForeColor = Color.White;
            btnEntendiAlerta.FlatStyle = FlatStyle.Flat;
            btnEntendiAlerta.FlatAppearance.BorderSize = 0;
            btnEntendiAlerta.Cursor = Cursors.Hand;
            btnEntendiAlerta.SetBounds(408, 56, 150, 34);
            btnEntendiAlerta.Click += delegate(object s, EventArgs e)
            {
                Interlocked.Exchange(ref fechadoPeloUsuario, 1);
                try { progForm.Close(); } catch { }
            };
            pnlAlertaDisco.Controls.Add(btnEntendiAlerta);
            progForm.Controls.Add(pnlAlertaDisco);

            progForm.FormClosing += delegate(object s, FormClosingEventArgs e) { Interlocked.Exchange(ref fechadoPeloUsuario, 1); };

            Action<string> appendUi = delegate(string linha)
            {
                try
                {
                    if (!progForm.IsDisposed && progForm.IsHandleCreated)
                    {
                        progForm.BeginInvoke((MethodInvoker)delegate()
                        {
                            if (progForm.IsDisposed || progForm.Disposing) return;
                            txtLog.AppendText(linha + Environment.NewLine);
                        });
                    }
                }
                catch { }
            };

            Action<int, string> atualizarProgresso = delegate(int pct, string etapa)
            {
                try
                {
                    if (!progForm.IsDisposed && progForm.IsHandleCreated)
                    {
                        progForm.BeginInvoke((MethodInvoker)delegate()
                        {
                            if (progForm.IsDisposed || progForm.Disposing) return;
                            kyotoProg.Progresso = pct;
                            if (!string.IsNullOrEmpty(etapa)) kyotoProg.Subtexto = etapa;
                        });
                    }
                }
                catch { }
            };

            progForm.Shown += delegate(object sender, EventArgs e)
            {
                Thread worker = new Thread(delegate()
                {
                    bool instCopiado = !instalarBm || (jaCopiadoFlag && !string.IsNullOrWhiteSpace(destinoInst) && File.Exists(destinoInst));
                    bool sinalizado = false;

                    Func<bool> tentarCopiarELiberar = delegate()
                    {
                        try
                        {
                            if (!instCopiado && instalarBm && !string.IsNullOrWhiteSpace(origemInst) && !string.IsNullOrWhiteSpace(destinoInst))
                            {
                                if (!Directory.Exists(desktop)) Directory.CreateDirectory(desktop);
                                File.Copy(origemInst, destinoInst, true);
                                instCopiado = true;
                            }
                            if (instCopiado && !sinalizado)
                            {
                                if (!string.IsNullOrWhiteSpace(flagCopia))
                                {
                                    try { File.WriteAllText(flagCopia, "OK"); } catch { }
                                }
                                sinalizado = true;
                                RegistrarLog("[OK] Arquivos copiados! Pendrive liberado para ejeção segura.", appendUi);
                            }
                            return instCopiado;
                        }
                        catch
                        {
                            return false;
                        }
                    };

                    try
                    {
                        string nomeConta = "";
                        try { using (WindowsIdentity wid = WindowsIdentity.GetCurrent()) { nomeConta = wid.Name; } } catch { }
                        if (!string.IsNullOrWhiteSpace(nomeConta))
                        {
                            RegistrarLog("[Conta] Executando como: " + nomeConta + (ehAdminAtual ? " (Administrador)" : " (Padrão)"), appendUi);
                        }

                        if (syncClock && syncUtcTicks > 0 && ehAdminAtual)
                        {
                            if (AjustarRelogioUtc(syncUtcTicks))
                                RegistrarLog("[OK] Relógio do sistema ajustado automaticamente (pilha CMOS/desvio detectado).", appendUi);
                            else
                                RegistrarLog("[AVISO] Não foi possível ajustar o relógio do sistema automaticamente.", appendUi);
                        }

                        atualizarProgresso(12, "Copiando arquivos e liberando pendrive...");
                        RegistrarLog("[1] Preparando arquivos essenciais e liberando pendrive...", appendUi);
                        if (!tentarCopiarELiberar() && limparAgora)
                        {
                            RegistrarLog("    Disco quase zerado — liberando Windows\\Temp, Prefetch e Logs CBS primeiro...", appendUi);
                            string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
                            LimparConteudoPasta(Path.Combine(winDir, "Temp"));
                            LimparConteudoPasta(Path.Combine(winDir, "Prefetch"));
                            LimparConteudoPasta(Path.Combine(winDir, @"Logs\CBS"));
                            tentarCopiarELiberar();
                        }

                        if (forcarWifi)
                        {
                            atualizarProgresso(limparAgora ? 22 : 40, "Conectando Wi-Fi '" + wifiSsid + "' e limpando redes antigas...");
                            RegistrarLog("[Wi-Fi] Removendo redes antigas salvas e forçando conexão em '" + wifiSsid + "'...", appendUi);
                            ResultadoWifi rw = WifiService.ConfigurarWifiELimparDemaisRedes(wifiSsid, wifiSenha, true, 8, appendUi);
                            RegistrarLog("[Wi-Fi] " + rw.Mensagem, appendUi);
                        }

                        ResultadoLimpeza resLimpeza = null;
                        if (limparAgora)
                        {
                            atualizarProgresso(35, "Limpando temporários, Windows Update e drivers...");
                            RegistrarLog("[Limpeza] Executando limpeza completa...", appendUi);
                            resLimpeza = ExecutarLimpezaCompleta(letra, true, removerPerfis, appendUi, atualizarProgresso);
                        }

                        if (desativarWidgets)
                        {
                            atualizarProgresso(limparAgora ? 86 : 55, "Desativando Widgets do Windows...");
                            DesativarWidgetsSistema(appendUi);
                        }

                        if (desativarCopilot)
                        {
                            atualizarProgresso(limparAgora ? 88 : 60, "Desativando Copilot do Windows...");
                            DesativarCopilotSistema(appendUi);
                        }

                        bool bloqueadoPorEfi = false;
                        bool precisaLimpezaEmmcManual = false;
                        int gbEmmcDetectado = 0;
                        if (alertaBootEmmc)
                        {
                            RegistrarLog(string.Format("[ALERTA DISCO] Este notebook possui SSD {0}GB instalado, mas o Windows está rodando no eMMC! (Anotado nas observações do CSV)", ssdGb), appendUi);
                            alertaPersistenteAtivo = true;
                        }
                        else if (limparEmmcSec && emmcIdx >= 0 && ssdIdx >= 0)
                        {
                            atualizarProgresso(limparAgora ? 89 : 62, "Verificando eMMC secundário (modo manual)...");
                            VerificarEmmcSecundarioParaAviso(emmcIdx, ssdIdx, letra, appendUi, out bloqueadoPorEfi, out precisaLimpezaEmmcManual, out gbEmmcDetectado);
                            if (bloqueadoPorEfi || precisaLimpezaEmmcManual)
                                alertaPersistenteAtivo = true;
                        }

                        if (instalarBm && !string.IsNullOrWhiteSpace(destinoInst))
                        {
                            string nomeInst = Path.GetFileName(destinoInst);
                            atualizarProgresso(94, "Iniciando " + nomeInst + " na Área de Trabalho...");
                            RegistrarLog("[Instalador] Iniciando '" + nomeInst + "' a partir da Área de Trabalho...", appendUi);
                            if (!instCopiado) tentarCopiarELiberar();
                            if (File.Exists(destinoInst))
                            {
                                // Libera TopMost ANTES de abrir o instalador para nunca esconder a janela dele ou avisos do Windows!
                                try
                                {
                                    if (!progForm.IsDisposed && progForm.IsHandleCreated)
                                        progForm.Invoke((MethodInvoker)delegate() { progForm.TopMost = false; });
                                }
                                catch { }

                                IniciarInstalador(destinoInst, desktop, appendUi);
                                RegistrarLog("[OK] Instalador '" + nomeInst + "' iniciado com sucesso!", appendUi);
                            }
                            else
                            {
                                RegistrarLog("[ERRO] Não foi possível copiar o instalador '" + nomeInst + "' para a Área de Trabalho.", appendUi);
                            }
                        }

                        atualizarProgresso(100, alertaPersistenteAtivo ? "Concluído — leia o alerta de disco acima!" : "Concluído com sucesso!");
                        if (alertaPersistenteAtivo)
                        {
                            string textoAlerta;
                            if (alertaBootEmmc)
                            {
                                textoAlerta = string.Format("Este computador possui um SSD de {0} GB instalado, mas o Windows está bootando no eMMC!\r\n\r\nO atendimento seguiu normalmente e esta ocorrência foi anotada nas Observações do CSV. Reinstale o S.O. no SSD.", ssdGb);
                            }
                            else if (bloqueadoPorEfi)
                            {
                                textoAlerta = "O Windows está rodando no SSD, mas a partição de boot (EFI) ainda está no eMMC!\r\n\r\nPor segurança, NÃO formate o eMMC para evitar perda de boot (anotado no CSV).";
                            }
                            else
                            {
                                textoAlerta = string.Format("eMMC secundário ({0} GB) detectado com partições/dados!\r\n\r\nA limpeza agora é MANUAL: abra Ferramentas de Campo → Gerenciamento de Disco (diskmgmt.msc) se desejar limpar/formatar este disco.", gbEmmcDetectado > 0 ? gbEmmcDetectado : 64);
                            }

                            try
                            {
                                if (!progForm.IsDisposed && progForm.IsHandleCreated)
                                {
                                    progForm.BeginInvoke((MethodInvoker)delegate()
                                    {
                                        lblAlMsg.Text = textoAlerta;
                                        if (resLimpeza != null)
                                        {
                                            lblValAntes.Text = FormatarEspacoHumano(resLimpeza.LivreAntesMb);
                                            lblValDepois.Text = FormatarEspacoHumano(resLimpeza.LivreDepoisMb);
                                            lblValLiberado.Text = "+" + FormatarEspacoHumano(resLimpeza.LiberadoMb);
                                            lblResRodape.Text = string.Format("Unidade {0}:\\   •   Perfis removidos: {1}   •   Drivers antigos removidos: {2}", resLimpeza.LetraUnidade, resLimpeza.PerfisRemovidos, resLimpeza.DriversRemovidos);
                                            progForm.Height = 520;
                                            pnlAlertaDisco.SetBounds(16, 92, 572, 108);
                                            pnlResumoLimpeza.SetBounds(16, 208, 572, 108);
                                            txtLog.SetBounds(16, 324, 572, 146);
                                            pnlResumoLimpeza.Visible = true;
                                            btnFecharResumo.Visible = false;
                                        }
                                        else
                                        {
                                            txtLog.SetBounds(16, 208, 572, 154);
                                        }
                                        pnlAlertaDisco.Visible = true;
                                        pnlAlertaDisco.BringToFront();
                                        if (progForm.WindowState == FormWindowState.Minimized)
                                            progForm.WindowState = FormWindowState.Normal;
                                        progForm.TopMost = true;
                                        progForm.BringToFront();
                                        try { SetWindowPos(progForm.Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW | SWP_NOACTIVATE); } catch { }
                                    });
                                }
                            }
                            catch { }

                            // Permanece aberto em primeiro plano ate o analista clicar em 'OK — Entendi' (ou fechar no X)
                            while (Interlocked.CompareExchange(ref fechadoPeloUsuario, 0, 0) == 0)
                            {
                                Thread.Sleep(150);
                            }
                        }
                        else if (resLimpeza != null)
                        {
                            try
                            {
                                if (!progForm.IsDisposed && progForm.IsHandleCreated)
                                {
                                    progForm.BeginInvoke((MethodInvoker)delegate()
                                    {
                                        if (progForm.IsDisposed || progForm.Disposing) return;
                                        lblValAntes.Text = FormatarEspacoHumano(resLimpeza.LivreAntesMb);
                                        lblValDepois.Text = FormatarEspacoHumano(resLimpeza.LivreDepoisMb);
                                        lblValLiberado.Text = "+" + FormatarEspacoHumano(resLimpeza.LiberadoMb);
                                        lblResRodape.Text = string.Format(
                                            "Unidade {0}:\\   •   Perfis removidos: {1}   •   Drivers antigos removidos: {2}",
                                            resLimpeza.LetraUnidade,
                                            resLimpeza.PerfisRemovidos,
                                            resLimpeza.DriversRemovidos);
                                        txtLog.SetBounds(16, 208, 572, 154);
                                        pnlResumoLimpeza.Visible = true;
                                        pnlResumoLimpeza.BringToFront();
                                        if (progForm.WindowState == FormWindowState.Minimized)
                                            progForm.WindowState = FormWindowState.Normal;
                                        progForm.TopMost = true;
                                        progForm.BringToFront();
                                        try { SetWindowPos(progForm.Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW | SWP_NOACTIVATE); } catch { }
                                    });
                                }
                            }
                            catch { }

                            for (int seg = 6; seg >= 1 && Interlocked.CompareExchange(ref fechadoPeloUsuario, 0, 0) == 0; seg--)
                            {
                                int sAtual = seg;
                                try
                                {
                                    if (!progForm.IsDisposed && progForm.IsHandleCreated)
                                    {
                                        progForm.BeginInvoke((MethodInvoker)delegate()
                                        {
                                            if (progForm.IsDisposed || progForm.Disposing) return;
                                            btnFecharResumo.Text = "Fechar (" + sAtual + "s)";
                                            if (sAtual == 5)
                                            {
                                                try { SetWindowPos(progForm.Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW | SWP_NOACTIVATE); } catch { }
                                            }
                                        });
                                    }
                                }
                                catch { }
                                for (int step = 0; step < 10 && Interlocked.CompareExchange(ref fechadoPeloUsuario, 0, 0) == 0; step++)
                                    Thread.Sleep(100);
                            }
                        }
                        else
                        {
                            Thread.Sleep(1600);
                        }
                    }
                    catch (Exception ex)
                    {
                        RegistrarLog("[ERRO] " + ex.Message, appendUi);
                        Thread.Sleep(4000);
                    }
                    finally
                    {
                        ApararLog();
                        // Nao apaga wifiFile aqui: a FloatingBarForm ainda pode usar no retry e limpa no fechamento
                        LimparStaging(staging);
                        try
                        {
                            if (!progForm.IsDisposed && progForm.IsHandleCreated)
                                progForm.BeginInvoke((MethodInvoker)delegate() { if (!progForm.IsDisposed) progForm.Close(); });
                        }
                        catch { }
                    }
                });
                worker.IsBackground = true;
                worker.Start();
            };

            try
            {
                Application.Run(progForm);
            }
            finally
            {
                try { progForm.Dispose(); } catch { }
            }
            return 0;
        }

        private static string LerSenhaWifiSegura(string wifiFile)
        {
            if (!string.IsNullOrWhiteSpace(wifiFile) && File.Exists(wifiFile))
            {
                try
                {
                    byte[] blob = File.ReadAllBytes(wifiFile);
                    string dec = ConfigStore.DescriptografarTexto(blob);
                    if (!string.IsNullOrEmpty(dec)) return dec;
                }
                catch { }
            }
            return "";
        }

        private static void VerificarEmmcSecundarioParaAviso(int emmcIndex, int ssdIndex, string letraOs, Action<string> uiLog, out bool bloqueadoPorEfi, out bool precisaLimpezaManual, out int gbEmmc)
        {
            bloqueadoPorEfi = false;
            precisaLimpezaManual = false;
            gbEmmc = 0;
            try
            {
                // 1) Revalida fisicamente que o disco alvo e um eMMC interno <= 64GB (NUNCA USB!)
                if (!HardwareService.ValidarDiscoEmmcSeguroParaLimpeza(emmcIndex, out gbEmmc))
                {
                    RegistrarLog("[eMMC] Disco #" + emmcIndex + " não passou na validação de eMMC interno — verificação ignorada por segurança.", uiLog);
                    return;
                }

                // 2) Revalida fisicamente que o Windows (C:\) esta no SSD e NAO no eMMC
                int osIdxAtual = HardwareService.ObterIndiceDiscoDaUnidade(letraOs);
                if (osIdxAtual < 0 || osIdxAtual == emmcIndex || osIdxAtual != ssdIndex)
                {
                    RegistrarLog("[SEGURANÇA] Disco do Windows (" + letraOs + ":\\) não confirmado no SSD — verificação do eMMC ignorada.", uiLog);
                    return;
                }

                // 3) Trava critica EFI: alerta se o boot ainda depender do eMMC
                if (!HardwareService.DiscoTemParticaoBootOuEfi(ssdIndex))
                {
                    bloqueadoPorEfi = true;
                    RegistrarLog("[SEGURANÇA] S.O. está no SSD (Disco #" + ssdIndex + "), mas o boot EFI ainda depende do eMMC (Disco #" + emmcIndex + ") — NÃO formate o eMMC para não travar o boot!", uiLog);
                    return;
                }

                // 4) Apenas detecta e alerta (limpeza 100% manual pelo tecnico via diskmgmt.msc)
                string motivo;
                if (!HardwareService.VerificarSeEmmcPrecisaLimpeza(emmcIndex, out motivo))
                {
                    RegistrarLog("[eMMC] eMMC secundário (Disco #" + emmcIndex + ", " + gbEmmc + " GB) " + motivo + " — nenhuma ação necessária.", uiLog);
                    return;
                }

                precisaLimpezaManual = true;
                RegistrarLog("[eMMC] eMMC secundário (Disco #" + emmcIndex + ", " + gbEmmc + " GB) " + motivo + " — limpeza configurada para modo MANUAL (use Ferramentas de Campo -> Gerenciamento de Disco).", uiLog);
            }
            catch (Exception ex)
            {
                RegistrarLog("[AVISO] Erro ao verificar eMMC secundário: " + ex.Message, uiLog);
            }
        }

        private static void DesativarWidgetsSistema(Action<string> uiLog)
        {
            try
            {
                // Politica oficial Microsoft GPO (todos os usuarios, inclusive futuros logins)
                DefinirValorDwordLocalMachine(@"SOFTWARE\Policies\Microsoft\Dsh", "AllowNewsAndInterests", 0);
                AplicarValorEmUsuariosCarregados(@"Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced", "TaskbarDa", 0);
                AplicarValorEmUsuariosCarregados(@"Software\Policies\Microsoft\Dsh", "AllowNewsAndInterests", 0);
                EncerrarProcessosPorNome(new string[] { "Widgets", "WidgetService" });
                RegistrarLog("[Sistema] Widgets do Windows desativados via política oficial (todos os usuários).", uiLog);
            }
            catch (Exception ex)
            {
                RegistrarLog("[AVISO] Não foi possível desativar Widgets: " + ex.Message, uiLog);
            }
        }

        private static void DesativarCopilotSistema(Action<string> uiLog)
        {
            try
            {
                // Politica oficial Microsoft GPO para Windows Copilot (todos os usuarios)
                DefinirValorDwordLocalMachine(@"SOFTWARE\Policies\Microsoft\Windows\WindowsCopilot", "TurnOffWindowsCopilot", 1);
                AplicarValorEmUsuariosCarregados(@"Software\Policies\Microsoft\Windows\WindowsCopilot", "TurnOffWindowsCopilot", 1);
                AplicarValorEmUsuariosCarregados(@"Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced", "ShowCopilotButton", 0);
                RegistrarLog("[Sistema] Copilot do Windows desativado via política oficial (todos os usuários).", uiLog);
            }
            catch (Exception ex)
            {
                RegistrarLog("[AVISO] Não foi possível desativar Copilot: " + ex.Message, uiLog);
            }
        }

        private static void DefinirValorDwordLocalMachine(string subKey, string name, int value)
        {
            using (RegistryKey key = Registry.LocalMachine.CreateSubKey(subKey))
            {
                if (key != null) key.SetValue(name, value, RegistryValueKind.DWord);
            }
        }

        private static void AplicarValorEmUsuariosCarregados(string subKey, string name, int value)
        {
            try
            {
                using (RegistryKey kCu = Registry.CurrentUser.CreateSubKey(subKey))
                {
                    if (kCu != null) kCu.SetValue(name, value, RegistryValueKind.DWord);
                }
            }
            catch { }

            try
            {
                string[] sids = Registry.Users.GetSubKeyNames();
                for (int i = 0; i < sids.Length; i++)
                {
                    string sid = sids[i];
                    if (string.IsNullOrEmpty(sid) || sid.EndsWith("_Classes", StringComparison.OrdinalIgnoreCase)) continue;
                    if (!sid.StartsWith("S-1-5-21-", StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        using (RegistryKey kUsr = Registry.Users.CreateSubKey(sid + "\\" + subKey))
                        {
                            if (kUsr != null) kUsr.SetValue(name, value, RegistryValueKind.DWord);
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static void EncerrarProcessosPorNome(string[] nomes)
        {
            if (nomes == null) return;
            for (int i = 0; i < nomes.Length; i++)
            {
                try
                {
                    Process[] procs = Process.GetProcessesByName(nomes[i]);
                    for (int j = 0; j < procs.Length; j++)
                    {
                        try { procs[j].Kill(); } catch { }
                        try { procs[j].Dispose(); } catch { }
                    }
                }
                catch { }
            }
        }

        private static void LimparArquivoSeguro(string caminho)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(caminho) && File.Exists(caminho))
                    File.Delete(caminho);
            }
            catch { }
        }

        private static Panel CriarBlocoMetricaLimpeza(string titulo, int x, int y, int w, Color bg, Color borda, Color corValor, out Label lblValor)
        {
            Panel box = new Panel();
            box.BackColor = bg;
            box.SetBounds(x, y, w, 46);
            box.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen pen = new Pen(borda, 1f))
                    pe.Graphics.DrawRectangle(pen, 0, 0, box.Width - 1, box.Height - 1);
            };

            Label lblCap = new Label();
            lblCap.UseMnemonic = false;
            lblCap.Text = titulo;
            lblCap.Font = new Font("Segoe UI", 7.2f, FontStyle.Bold);
            lblCap.ForeColor = Color.FromArgb(100, 116, 139);
            lblCap.SetBounds(8, 4, w - 16, 14);
            box.Controls.Add(lblCap);

            lblValor = new Label();
            lblValor.UseMnemonic = false;
            lblValor.Text = "--";
            lblValor.Font = new Font("Segoe UI", 12.5f, FontStyle.Bold);
            lblValor.ForeColor = corValor;
            lblValor.SetBounds(8, 18, w - 16, 24);
            box.Controls.Add(lblValor);
            return box;
        }

        public static string FormatarEspacoHumano(double mb)
        {
            if (mb < 0) return "--";
            CultureInfo pt = new CultureInfo("pt-BR");
            if (mb >= 1024.0)
                return string.Format(pt, "{0:0.00} GB", mb / 1024.0);
            return string.Format(pt, "{0:0} MB", Math.Round(mb));
        }

        public static ResultadoLimpeza ExecutarLimpezaCompleta(string letraUnidade, bool incluirDrivers, bool removerPerfis, Action<string> uiLog)
        {
            return ExecutarLimpezaCompleta(letraUnidade, incluirDrivers, removerPerfis, uiLog, null);
        }

        public static ResultadoLimpeza ExecutarLimpezaCompleta(string letraUnidade, bool incluirDrivers, bool removerPerfis, Action<string> uiLog, Action<int, string> onProgress)
        {
            string letra = string.IsNullOrWhiteSpace(letraUnidade) ? "C" : letraUnidade.Trim().TrimEnd(':', '\\').ToUpperInvariant();
            double livreAntes = HardwareService.ObterEspacoLivreMb(letra);
            RegistrarLog(string.Format(CultureInfo.InvariantCulture, "Iniciando limpeza Kansai em {0}:\\ | Livre antes: {1:0.0} MB", letra, livreAntes), uiLog);
            if (onProgress != null) onProgress(42, "Limpando Temp, Prefetch, Logs e Windows Update...");

            string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            string progData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);

            RegistrarLog("  -> Limpando Windows\\Temp, Prefetch, Logs CBS/DISM e WER...", uiLog);
            LimparConteudoPasta(Path.Combine(winDir, "Temp"));
            LimparConteudoPasta(Path.Combine(winDir, "Prefetch"));
            LimparConteudoPasta(Path.Combine(winDir, @"Logs\CBS"));
            LimparConteudoPasta(Path.Combine(winDir, @"Logs\DISM"));
            LimparConteudoPasta(Path.Combine(progData, @"Microsoft\Windows\WER"));

            RegistrarLog("  -> Limpando cache do Windows Update e DeliveryOptimization...", uiLog);
            LimparWindowsUpdateSeguro(winDir, uiLog);

            int drvRem = 0;
            if (incluirDrivers)
            {
                if (onProgress != null) onProgress(56, "Removendo versões antigas duplicadas de drivers...");
                RegistrarLog("  -> Removendo versões antigas duplicadas de drivers (sem /force)...", uiLog);
                drvRem = RemoverDriversAntigosDuplicados();
                RegistrarLog("     Drivers antigos duplicados removidos: " + drvRem, uiLog);
            }

            int perfisRem = 0;
            if (removerPerfis)
            {
                if (onProgress != null) onProgress(70, "Removendo perfis de alunos não-administradores...");
                RegistrarLog("  -> Removendo perfis não-administradores (mantendo Admins, LESTE*, BlueLab, Suporte e anos_iniciais)...", uiLog);
                perfisRem = RemoverPerfisNaoAdminSeguro(uiLog);
                RegistrarLog("     Perfis não-admin removidos: " + perfisRem, uiLog);
            }

            if (onProgress != null) onProgress(82, "Limpando caches de navegadores e Lixeira...");
            RegistrarLog("  -> Limpando Temp, CrashDumps, INetCache e cache Edge/Chrome dos perfis...", uiLog);
            string pastaUsers = letra + ":\\Users";
            if (Directory.Exists(pastaUsers))
            {
                try
                {
                    foreach (string uDir in Directory.GetDirectories(pastaUsers))
                    {
                        string localApp = Path.Combine(uDir, @"AppData\Local");
                        LimparConteudoPasta(Path.Combine(localApp, "Temp"));
                        LimparConteudoPasta(Path.Combine(localApp, "CrashDumps"));
                        LimparConteudoPasta(Path.Combine(localApp, @"Microsoft\Windows\INetCache"));
                        LimparCachesNavegadoresPerfil(localApp);
                    }
                }
                catch { }
            }

            RegistrarLog("  -> Esvaziando Lixeira...", uiLog);
            EsvaziarLixeira(letra);

            double livreDepois = HardwareService.ObterEspacoLivreMb(letra);
            double liberado = Math.Max(0, Math.Round(livreDepois - livreAntes, 1));
            RegistrarLog(string.Format(CultureInfo.InvariantCulture, "[OK] Limpeza concluída! Liberados: {0:0.0} MB | Livre agora: {1:0.0} MB | Perfis removidos: {2}", liberado, livreDepois, perfisRem), uiLog);
            ApararLog();

            return new ResultadoLimpeza
            {
                LetraUnidade = letra,
                LivreAntesMb = livreAntes,
                LivreDepoisMb = livreDepois,
                LiberadoMb = liberado,
                PerfisRemovidos = perfisRem,
                DriversRemovidos = drvRem
            };
        }

        private static void LimparWindowsUpdateSeguro(string winDir, Action<string> uiLog)
        {
            bool parouMesmo = false;
            bool tentouParar = false;
            try
            {
                using (ServiceController sc = new ServiceController("wuauserv"))
                {
                    if (sc.Status == ServiceControllerStatus.Running)
                    {
                        tentouParar = true;
                        sc.Stop();
                        for (int seg = 1; seg <= 21; seg++)
                        {
                            Thread.Sleep(1000);
                            sc.Refresh();
                            if (sc.Status == ServiceControllerStatus.Stopped)
                            {
                                parouMesmo = true;
                                break;
                            }
                            if (seg % 7 == 0)
                            {
                                RegistrarLog("     Aguardando serviço Windows Update parar (" + seg + "s/21s)...", uiLog);
                            }
                        }
                        if (!parouMesmo)
                        {
                            RegistrarLog("     Windows Update demorou — limpando arquivos desbloqueados e seguindo adiante.", uiLog);
                        }
                    }
                }
            }
            catch { }

            LimparConteudoPasta(Path.Combine(winDir, @"SoftwareDistribution\Download"));

            if (tentouParar && parouMesmo)
            {
                ExecutarProcessoComTimeout("sc.exe", "start wuauserv", 5000);
            }

            LimparConteudoPasta(Path.Combine(winDir, @"ServiceProfiles\NetworkService\AppData\Local\Microsoft\Windows\DeliveryOptimization\Cache"));
        }

        private static int RemoverDriversAntigosDuplicados()
        {
            string saida = ExecutarProcessoComTimeout("pnputil.exe", "/enum-drivers", 15000);
            if (string.IsNullOrWhiteSpace(saida)) return 0;

            List<string> paraRemover = ParsearDriversAntigosDuplicados(saida.Split(new string[] { "\r\n", "\n" }, StringSplitOptions.None));
            int removidos = 0;
            for (int i = 0; i < paraRemover.Count; i++)
            {
                int exitCode;
                ExecutarProcessoComTimeout("pnputil.exe", "/delete-driver " + paraRemover[i], 10000, out exitCode);
                if (exitCode == 0) removidos++;
            }
            return removidos;
        }

        public static List<string> ParsearDriversAntigosDuplicados(string[] linhas)
        {
            Dictionary<string, List<KeyValuePair<Version, string>>> grupos = new Dictionary<string, List<KeyValuePair<Version, string>>>(StringComparer.OrdinalIgnoreCase);
            string pub = "";
            string orig = "";
            string prov = "";
            string cls = "";
            Version ver = null;

            for (int i = 0; i <= linhas.Length; i++)
            {
                string ln = i < linhas.Length ? linhas[i] : "";
                if (string.IsNullOrWhiteSpace(ln))
                {
                    // So inclui no grupo se tiver versao parseada valida (nunca arrisca remover driver mais novo com versao nao parseada!)
                    if (!string.IsNullOrEmpty(pub) && !string.IsNullOrEmpty(orig) && ver != null)
                    {
                        string key = (orig + "|" + prov + "|" + cls).ToLowerInvariant();
                        if (!grupos.ContainsKey(key)) grupos[key] = new List<KeyValuePair<Version, string>>();
                        grupos[key].Add(new KeyValuePair<Version, string>(ver, pub));
                    }
                    pub = ""; orig = ""; prov = ""; cls = ""; ver = null;
                    continue;
                }

                Match mPub = Regex.Match(ln, @":\s*(oem\d+\.inf)\s*$", RegexOptions.IgnoreCase);
                if (mPub.Success)
                {
                    pub = mPub.Groups[1].Value.ToLowerInvariant();
                    continue;
                }
                Match mOrig = Regex.Match(ln, @":\s*([^:\\/\s]+\.inf)\s*$", RegexOptions.IgnoreCase);
                if (mOrig.Success && !Regex.IsMatch(mOrig.Groups[1].Value, @"^oem\d+\.inf$", RegexOptions.IgnoreCase))
                {
                    orig = mOrig.Groups[1].Value;
                    continue;
                }
                Match mProv = Regex.Match(ln, @"(?:Provider\s*Name|Nome\s+do\s+Provedor)\s*:\s*(.+)$", RegexOptions.IgnoreCase);
                if (mProv.Success)
                {
                    prov = mProv.Groups[1].Value.Trim();
                    continue;
                }
                Match mCls = Regex.Match(ln, @"(?:Class\s*Name|Nome\s+da\s+Classe)\s*:\s*(.+)$", RegexOptions.IgnoreCase);
                if (mCls.Success)
                {
                    cls = mCls.Groups[1].Value.Trim();
                    continue;
                }
                Match mVer = Regex.Match(ln, @":\s*(?:\d{1,2}/\d{1,2}/\d{4}|\d{4}-\d{2}-\d{2})\s+(\d+\.\d+(?:\.\d+)?(?:\.\d+)?)");
                if (mVer.Success)
                {
                    try { ver = new Version(mVer.Groups[1].Value); } catch { ver = null; }
                }
            }

            List<string> remover = new List<string>();
            foreach (KeyValuePair<string, List<KeyValuePair<Version, string>>> kv in grupos)
            {
                if (kv.Value.Count <= 1) continue;
                kv.Value.Sort(delegate(KeyValuePair<Version, string> a, KeyValuePair<Version, string> b)
                {
                    return b.Key.CompareTo(a.Key);
                });
                for (int j = 1; j < kv.Value.Count; j++)
                {
                    remover.Add(kv.Value[j].Value);
                }
            }
            return remover;
        }

        public static string NormalizarSemAcento(string texto)
        {
            if (string.IsNullOrWhiteSpace(texto)) return "";
            string norm = texto.Trim().Normalize(NormalizationForm.FormD);
            StringBuilder sb = new StringBuilder(norm.Length);
            for (int i = 0; i < norm.Length; i++)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(norm[i]) != UnicodeCategory.NonSpacingMark)
                    sb.Append(norm[i]);
            }
            return sb.ToString().ToUpperInvariant();
        }

        private static void ObterAdministradores(out HashSet<string> sids, out HashSet<string> nomes)
        {
            sids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            nomes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            string nomeGrupo = "Administrators";
            try
            {
                SecurityIdentifier sidAdmin = new SecurityIdentifier("S-1-5-32-544");
                string nt = sidAdmin.Translate(typeof(NTAccount)).Value;
                int idx = nt.LastIndexOf('\\');
                nomeGrupo = idx >= 0 ? nt.Substring(idx + 1) : nt;
            }
            catch { }

            // Metodo 1: ADSI (compativel com contas Entra ID no grupo Administradores)
            try
            {
                using (DirectoryEntry grupo = new DirectoryEntry("WinNT://./" + nomeGrupo + ",group"))
                {
                    object membersObj = grupo.Invoke("Members", null);
                    System.Collections.IEnumerable members = membersObj as System.Collections.IEnumerable;
                    if (members != null)
                    {
                        foreach (object m in members)
                        {
                            try
                            {
                                using (DirectoryEntry dm = new DirectoryEntry(m))
                                {
                                    object sidBytes = dm.Properties["objectSid"].Value;
                                    if (sidBytes is byte[])
                                    {
                                        string sidStr = new SecurityIdentifier((byte[])sidBytes, 0).Value;
                                        if (!string.IsNullOrEmpty(sidStr)) sids.Add(sidStr);
                                    }
                                    if (!string.IsNullOrWhiteSpace(dm.Name))
                                    {
                                        nomes.Add(NormalizarSemAcento(dm.Name));
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                }
            }
            catch { }

            // Metodo 2: net localgroup fallback
            try
            {
                string saida = ExecutarProcessoComTimeout("net.exe", "localgroup \"" + nomeGrupo + "\"", 8000);
                if (!string.IsNullOrWhiteSpace(saida))
                {
                    bool emMembros = false;
                    foreach (string ln in saida.Split(new string[] { "\r\n", "\n" }, StringSplitOptions.None))
                    {
                        if (Regex.IsMatch(ln, @"^-{5,}")) { emMembros = true; continue; }
                        if (!emMembros) continue;
                        string limpa = ln.Trim();
                        if (string.IsNullOrWhiteSpace(limpa)) continue;
                        if (Regex.IsMatch(limpa, "comando foi conclu|command completed", RegexOptions.IgnoreCase)) break;
                        int idx = limpa.LastIndexOf('\\');
                        string curto = idx >= 0 ? limpa.Substring(idx + 1) : limpa;
                        if (!string.IsNullOrWhiteSpace(curto)) nomes.Add(NormalizarSemAcento(curto));
                    }
                }
            }
            catch { }
        }

        public static bool PerfilEhProtegido(string sid, string localPath, bool special, bool loaded, HashSet<string> adminSids, HashSet<string> adminNomes)
        {
            if (special || loaded) return true;
            if (string.IsNullOrWhiteSpace(sid) || string.IsNullOrWhiteSpace(localPath)) return true;
            if (!sid.StartsWith("S-1-5-21-", StringComparison.OrdinalIgnoreCase) && !sid.StartsWith("S-1-12-1-", StringComparison.OrdinalIgnoreCase))
                return true;
            if (Regex.IsMatch(sid, @"-(500|501)$")) return true;
            if (adminSids != null && adminSids.Contains(sid)) return true;

            string pasta = Path.GetFileName(localPath.TrimEnd('\\'));
            string norm = NormalizarSemAcento(pasta);
            if (string.IsNullOrWhiteSpace(norm)) return true;
            if (adminNomes != null && adminNomes.Contains(norm)) return true;
            if (NomesFixosProtegidos.Contains(norm)) return true;
            if (norm.StartsWith("LESTE")) return true;
            if (norm.Contains("@PROFESSOR.EDUCACAO.SP.GOV.BR") || norm.Contains("@EDUCACAO.SP.GOV.BR")) return true;

            try
            {
                string nt = new SecurityIdentifier(sid).Translate(typeof(NTAccount)).Value;
                int idx = nt.LastIndexOf('\\');
                string curta = NormalizarSemAcento(idx >= 0 ? nt.Substring(idx + 1) : nt);
                if (adminNomes != null && adminNomes.Contains(curta)) return true;
                if (NomesFixosProtegidos.Contains(curta)) return true;
                if (curta.StartsWith("LESTE")) return true;
            }
            catch { }

            return false;
        }

        public static List<KeyValuePair<string, int>> ParsearSessoesDesconectadasNaoAdmin(string[] linhas, HashSet<string> adminSids, HashSet<string> adminNomes)
        {
            List<KeyValuePair<string, int>> lista = new List<KeyValuePair<string, int>>();
            for (int i = 0; i < linhas.Length; i++)
            {
                string ln = linhas[i];
                if (string.IsNullOrWhiteSpace(ln) || ln.TrimStart().StartsWith(">")) continue;

                string user = "";
                int id = -1;
                Match m1 = Regex.Match(ln, @"^\s{2,}([^\s]+)\s+(\d+)\s+(Disc|Desc|Disconnected|Desconectado)\b", RegexOptions.IgnoreCase);
                if (m1.Success)
                {
                    user = m1.Groups[1].Value.Trim();
                    id = int.Parse(m1.Groups[2].Value);
                }
                else
                {
                    Match m2 = Regex.Match(ln, @"^\s*[^\s]+\s+([^\s]+)\s+(\d+)\s+(Disc|Desc|Disconnected|Desconectado)\b", RegexOptions.IgnoreCase);
                    if (m2.Success)
                    {
                        user = m2.Groups[1].Value.Trim();
                        id = int.Parse(m2.Groups[2].Value);
                    }
                    else continue;
                }

                if (id <= 0 || id >= 65536) continue;
                int idx = user.LastIndexOf('\\');
                string norm = NormalizarSemAcento(idx >= 0 ? user.Substring(idx + 1) : user);
                if (string.IsNullOrWhiteSpace(norm) || NomesFixosProtegidos.Contains(norm)) continue;
                if (norm.StartsWith("LESTE") || norm.Contains("@PROFESSOR.EDUCACAO.SP.GOV.BR") || norm.Contains("@EDUCACAO.SP.GOV.BR")) continue;
                if (adminNomes != null && adminNomes.Contains(norm)) continue;

                bool adminPorSid = false;
                try
                {
                    string sidVal = new NTAccount(user).Translate(typeof(SecurityIdentifier)).Value;
                    if (adminSids != null && adminSids.Contains(sidVal)) adminPorSid = true;
                    if (Regex.IsMatch(sidVal, @"-(500|501)$")) adminPorSid = true;
                }
                catch { }
                if (adminPorSid) continue;

                lista.Add(new KeyValuePair<string, int>(user, id));
            }
            return lista;
        }

        private static int RemoverPerfisNaoAdminSeguro(Action<string> uiLog)
        {
            HashSet<string> adminSids;
            HashSet<string> adminNomes;
            ObterAdministradores(out adminSids, out adminNomes);

            if (adminSids.Count == 0 && adminNomes.Count == 0)
            {
                RegistrarLog("[AVISO] Não foi possível ler o grupo Administradores — remoção de perfis cancelada por segurança.", uiLog);
                return 0;
            }

            // Encerra sessoes desconectadas de alunos antes de listar perfis
            try
            {
                string qs = ExecutarProcessoComTimeout("query.exe", "session", 8000);
                if (!string.IsNullOrWhiteSpace(qs))
                {
                    List<KeyValuePair<string, int>> sessoes = ParsearSessoesDesconectadasNaoAdmin(qs.Split(new string[] { "\r\n", "\n" }, StringSplitOptions.None), adminSids, adminNomes);
                    int enc = 0;
                    for (int i = 0; i < sessoes.Count; i++)
                    {
                        RegistrarLog("     Encerrando sessão desconectada: " + sessoes[i].Key + " (ID " + sessoes[i].Value + ")...", uiLog);
                        int ec;
                        ExecutarProcessoComTimeout("logoff.exe", sessoes[i].Value.ToString(), 8000, out ec);
                        if (ec == 0) enc++;
                    }
                    if (enc > 0) Thread.Sleep(3000);
                }
            }
            catch { }

            // Lista perfis via WMI com timeout de 12s (disposing todos os objetos WMI e handle de evento sem vazamento)
            List<string[]> candidatos = new List<string[]>();
            ManualResetEvent done = new ManualResetEvent(false);
            int listTimedOut = 0;
            Thread tList = new Thread(delegate()
            {
                try
                {
                    using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT SID, LocalPath, Special, Loaded FROM Win32_UserProfile"))
                    using (ManagementObjectCollection col = s.Get())
                    {
                        foreach (ManagementObject obj in col)
                        {
                            using (obj)
                            {
                                string sid = Convert.ToString(obj["SID"]) ?? "";
                                string path = Convert.ToString(obj["LocalPath"]) ?? "";
                                bool spec = obj["Special"] != null && Convert.ToBoolean(obj["Special"]);
                                bool load = obj["Loaded"] != null && Convert.ToBoolean(obj["Loaded"]);
                                if (!PerfilEhProtegido(sid, path, spec, load, adminSids, adminNomes))
                                {
                                    candidatos.Add(new string[] { sid, path });
                                }
                            }
                        }
                    }
                }
                catch { }
                finally
                {
                    try { done.Set(); } catch { }
                    if (Interlocked.CompareExchange(ref listTimedOut, 0, 0) == 1)
                        try { done.Close(); } catch { }
                }
            });
            tList.IsBackground = true;
            tList.Start();

            if (!done.WaitOne(12000))
            {
                Interlocked.Exchange(ref listTimedOut, 1);
                RegistrarLog("[AVISO] WMI travou ao listar perfis (timeout 12s) — pulando remoção de perfis.", uiLog);
                return 0;
            }
            try { done.Close(); } catch { }

            int removidos = 0;
            for (int i = 0; i < candidatos.Count; i++)
            {
                string sid = candidatos[i][0];
                string nomePasta = Path.GetFileName(candidatos[i][1].TrimEnd('\\'));
                RegistrarLog("     Removendo perfil de aluno: " + nomePasta + "...", uiLog);

                bool okDel = false;
                ManualResetEvent delDone = new ManualResetEvent(false);
                int delTimedOut = 0;
                Thread tDel = new Thread(delegate()
                {
                    try
                    {
                        using (ManagementObject obj = new ManagementObject("Win32_UserProfile.SID='" + sid.Replace("'", "''") + "'"))
                        {
                            obj.Get();
                            obj.Delete();
                            okDel = true;
                        }
                    }
                    catch { }
                    finally
                    {
                        try { delDone.Set(); } catch { }
                        if (Interlocked.CompareExchange(ref delTimedOut, 0, 0) == 1)
                            try { delDone.Close(); } catch { }
                    }
                });
                tDel.IsBackground = true;
                tDel.Start();

                if (delDone.WaitOne(30000))
                {
                    try { delDone.Close(); } catch { }
                    if (okDel) removidos++;
                }
                else
                {
                    Interlocked.Exchange(ref delTimedOut, 1);
                    RegistrarLog("     [AVISO] Tempo esgotado (30s) ao remover perfil '" + nomePasta + "'.", uiLog);
                }
            }

            return removidos;
        }

        public static void IniciarInstalador(string destinoInstalador, string pastaDesktop)
        {
            IniciarInstalador(destinoInstalador, pastaDesktop, null);
        }

        public static void IniciarInstalador(string destinoInstalador, string pastaDesktop, Action<string> uiLog)
        {
            if (string.IsNullOrWhiteSpace(destinoInstalador) || !File.Exists(destinoInstalador))
                throw new FileNotFoundException("Instalador não encontrado na Área de Trabalho.", destinoInstalador);

            Process iniciado = null;
            if (destinoInstalador.EndsWith(".msi", StringComparison.OrdinalIgnoreCase))
            {
                ProcessStartInfo psiMsi = new ProcessStartInfo("msiexec.exe", "/i \"" + destinoInstalador + "\"");
                psiMsi.WorkingDirectory = pastaDesktop;
                psiMsi.UseShellExecute = false;
                iniciado = Process.Start(psiMsi);
            }
            else
            {
                // Executa diretamente via CreateProcess (UseShellExecute=false) para herdar o token elevado sem travar no ShellExecuteEx!
                try
                {
                    ProcessStartInfo psiDirect = new ProcessStartInfo(destinoInstalador);
                    psiDirect.WorkingDirectory = pastaDesktop;
                    psiDirect.UseShellExecute = false;
                    iniciado = Process.Start(psiDirect);
                }
                catch (Win32Exception wex)
                {
                    // Fallback seguro se o sistema exigir ShellExecute (ex.: ERROR_ELEVATION_REQUIRED = 740 ou tipo especial)
                    if (wex.NativeErrorCode == 740 || wex.NativeErrorCode == 193)
                    {
                        RegistrarLog("  -> Alternando abertura via Shell do Windows (código " + wex.NativeErrorCode + ")...", uiLog);
                        ProcessStartInfo psiShell = new ProcessStartInfo(destinoInstalador);
                        psiShell.WorkingDirectory = pastaDesktop;
                        psiShell.UseShellExecute = true;
                        iniciado = Process.Start(psiShell);
                    }
                    else
                    {
                        throw;
                    }
                }
            }

            // Traz a janela do instalador para frente assim que disponivel (nao bloqueia se demorar)
            if (iniciado != null)
            {
                try
                {
                    FloatingBarForm.AllowSetForegroundWindow(-1);
                    FloatingBarForm.AllowSetForegroundWindow(iniciado.Id);
                    Thread.Sleep(350);
                    if (!iniciado.HasExited)
                    {
                        iniciado.Refresh();
                        if (iniciado.MainWindowHandle != IntPtr.Zero)
                            FloatingBarForm.TrazerParaFrente(iniciado.Id, iniciado.MainWindowHandle);
                    }
                }
                catch { }
            }
        }

        private static void LimparCachesNavegadoresPerfil(string localApp)
        {
            string[] bases = new string[] {
                Path.Combine(localApp, @"Microsoft\Edge\User Data"),
                Path.Combine(localApp, @"Google\Chrome\User Data")
            };
            for (int i = 0; i < bases.Length; i++)
            {
                if (!Directory.Exists(bases[i])) continue;
                try
                {
                    foreach (string profDir in Directory.GetDirectories(bases[i]))
                    {
                        LimparConteudoPasta(Path.Combine(profDir, "Cache"));
                        LimparConteudoPasta(Path.Combine(profDir, "Code Cache"));
                        LimparConteudoPasta(Path.Combine(profDir, "GPUCache"));
                    }
                }
                catch { }
            }
        }

        private static void LimparConteudoPasta(string caminho)
        {
            LimparConteudoPastaRecursivo(caminho, 0);
        }

        private static void LimparConteudoPastaRecursivo(string caminho, int profundidade)
        {
            if (profundidade > 12 || string.IsNullOrWhiteSpace(caminho) || !Directory.Exists(caminho)) return;
            try
            {
                // Nunca segue symlinks ou junctions (ReparsePoint) para evitar sair da pasta alvo!
                FileAttributes attrDir = File.GetAttributes(caminho);
                if ((attrDir & FileAttributes.ReparsePoint) != 0) return;

                foreach (string arq in Directory.GetFiles(caminho))
                {
                    string nome = Path.GetFileName(arq);
                    if (profundidade == 0 && nome.StartsWith("kansai_", StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        File.SetAttributes(arq, FileAttributes.Normal);
                        File.Delete(arq);
                    }
                    catch { }
                }
                foreach (string dir in Directory.GetDirectories(caminho))
                {
                    string nome = Path.GetFileName(dir);
                    if (profundidade == 0 && nome.StartsWith("kansai_", StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        FileAttributes subAttr = File.GetAttributes(dir);
                        if ((subAttr & FileAttributes.ReparsePoint) != 0) continue;
                        LimparConteudoPastaRecursivo(dir, profundidade + 1);
                        try
                        {
                            File.SetAttributes(dir, FileAttributes.Normal);
                            Directory.Delete(dir, false);
                        }
                        catch { }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static void EsvaziarLixeira(string letra)
        {
            try
            {
                string root = (string.IsNullOrWhiteSpace(letra) ? "C" : letra.Trim().TrimEnd(':', '\\')) + ":\\";
                SHEmptyRecycleBin(IntPtr.Zero, root, SHERB_NOCONFIRMATION | SHERB_NOPROGRESSUI | SHERB_NOSOUND);
            }
            catch { }
        }

        private static void LimparStaging(string staging)
        {
            if (!string.IsNullOrWhiteSpace(staging) && Directory.Exists(staging))
            {
                try { Directory.Delete(staging, true); } catch { }
            }
        }

        private static string ExecutarProcessoComTimeout(string exe, string args, int timeoutMs)
        {
            int ec;
            return ExecutarProcessoComTimeout(exe, args, timeoutMs, out ec);
        }

        private static readonly object _logLock = new object();

        private static string ExecutarProcessoComTimeout(string exe, string args, int timeoutMs, out int exitCode)
        {
            exitCode = -1;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(exe, args);
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                try
                {
                    Encoding oem = Encoding.GetEncoding(CultureInfo.CurrentCulture.TextInfo.OEMCodePage);
                    psi.StandardOutputEncoding = oem;
                    psi.StandardErrorEncoding = oem;
                }
                catch { }
                using (Process p = Process.Start(psi))
                {
                    if (p == null) return "";
                    StringBuilder sbOut = new StringBuilder();
                    StringBuilder sbErr = new StringBuilder();
                    object sync = new object();

                    p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) { lock (sync) { sbOut.AppendLine(e.Data); } }
                    };
                    p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) { lock (sync) { sbErr.AppendLine(e.Data); } }
                    };
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();

                    if (p.WaitForExit(timeoutMs))
                    {
                        // WaitForExit() sem argumento drena todos os callbacks assincronos de stdout/stderr antes de ler!
                        p.WaitForExit();
                        exitCode = p.ExitCode;
                        lock (sync)
                        {
                            if (exitCode != 0 && sbErr.Length > 0 && sbOut.Length == 0)
                                return sbErr.ToString();
                            return sbOut.ToString();
                        }
                    }
                    else
                    {
                        try { p.Kill(); } catch { }
                        try { p.CancelOutputRead(); } catch { }
                        try { p.CancelErrorRead(); } catch { }
                        lock (sync) { return sbOut.ToString(); }
                    }
                }
            }
            catch
            {
                return "";
            }
        }

        private static string GetArg(Dictionary<string, string> args, string key)
        {
            string v;
            return args.TryGetValue(key, out v) ? (v ?? "") : "";
        }

        private static void RegistrarLog(string msg, Action<string> uiLog)
        {
            if (uiLog != null) uiLog(msg);
            lock (_logLock)
            {
                try
                {
                    if (!Directory.Exists(PastaProgramData)) Directory.CreateDirectory(PastaProgramData);
                    string linha = string.Format("[{0:yyyy-MM-dd HH:mm:ss}] {1}", DateTime.Now, msg);
                    File.AppendAllText(CaminhoLogSemanal, linha + Environment.NewLine, Encoding.UTF8);
                }
                catch { }
            }
        }

        private static void ApararLog()
        {
            lock (_logLock)
            {
                try
                {
                    if (!File.Exists(CaminhoLogSemanal)) return;
                    string[] linhas = File.ReadAllLines(CaminhoLogSemanal, Encoding.UTF8);
                    if (linhas.Length > 200)
                    {
                        string[] ultimas = new string[200];
                        Array.Copy(linhas, linhas.Length - 200, ultimas, 0, 200);
                        File.WriteAllLines(CaminhoLogSemanal, ultimas, Encoding.UTF8);
                    }
                }
                catch { }
            }
        }
    }
}
