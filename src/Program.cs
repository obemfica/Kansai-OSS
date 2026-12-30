using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public static class Program
    {
        public static string NormalizarPastaBase(string pasta)
        {
            if (string.IsNullOrWhiteSpace(pasta)) return "";
            string p = pasta.Trim().Trim('"');
            if (p.Length == 2 && p[1] == ':') return p + "\\";
            if (p.Length == 3 && p[1] == ':' && (p[2] == '\\' || p[2] == '/')) return p.Substring(0, 2) + "\\";
            return p.TrimEnd('\\', '/');
        }

        public static string ObterRaizStagingExecucao()
        {
            try
            {
                string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrWhiteSpace(localApp))
                {
                    string dir = Path.Combine(localApp, "Kansai", "Run");
                    if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                    return dir;
                }
            }
            catch { }
            return Path.GetTempPath();
        }

        public static string CriarPastaStagingExecucao(string prefixo)
        {
            string raiz = ObterRaizStagingExecucao();
            string nome = (string.IsNullOrWhiteSpace(prefixo) ? "run" : prefixo.Trim()) + "_" + Guid.NewGuid().ToString("N");
            string full = Path.Combine(raiz, nome);
            Directory.CreateDirectory(full);
            return full;
        }

        [STAThread]
        public static int Main(string[] rawArgs)
        {
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += delegate(object s, ThreadExceptionEventArgs e)
            {
                try { KansaiDialog.Erro(null, "Kansai — Erro Inesperado", "Ocorreu um erro inesperado:\r\n" + (e.Exception != null ? e.Exception.Message : "Erro desconhecido")); }
                catch { }
            };

            Dictionary<string, string> args = ParseArgs(rawArgs);
            string modo = ObterModo(rawArgs);

            if (modo == "--fix-spooler")
            {
                return FieldToolsService.ExecutarLimpezaSpoolerElevada();
            }

            if (modo == "--apply-update")
            {
                int rc = UpdateService.ExecutarModoAplicarUpdate(args);
                LimparPastasTempAntigas(args.ContainsKey("selfclean") ? args["selfclean"].Trim().Trim('"') : "");
                return rc;
            }

            if (modo == "--admin-runner")
            {
                return MaintenanceEngine.ExecutarModoAdmin(args);
            }

            if (modo == "--floating-bar")
            {
                bool criadaBarra;
                using (Mutex mutexBarra = new Mutex(true, @"Local\Kansai_Barra", out criadaBarra))
                {
                    if (!criadaBarra) return 0;
                    try
                    {
                        string user = Environment.GetEnvironmentVariable("KC_USER") ?? "";
                        string pass = Environment.GetEnvironmentVariable("KC_PASS") ?? "";
                        string localUser = Environment.GetEnvironmentVariable("KC_LOCAL_USER") ?? "";
                        string localPass = Environment.GetEnvironmentVariable("KC_LOCAL_PASS") ?? "";
                        string localUser2 = Environment.GetEnvironmentVariable("KC_LOCAL_USER2") ?? "";
                        string localPass2 = Environment.GetEnvironmentVariable("KC_LOCAL_PASS2") ?? "";
                        // Limpa imediatamente variaveis de ambiente sensiveis para que processos filhos nao herdem senhas
                        try
                        {
                            Environment.SetEnvironmentVariable("KC_USER", null);
                            Environment.SetEnvironmentVariable("KC_PASS", null);
                            Environment.SetEnvironmentVariable("KC_LOCAL_USER", null);
                            Environment.SetEnvironmentVariable("KC_LOCAL_PASS", null);
                            Environment.SetEnvironmentVariable("KC_LOCAL_USER2", null);
                            Environment.SetEnvironmentVariable("KC_LOCAL_PASS2", null);
                        }
                        catch { }

                        string selfClean = args.ContainsKey("selfclean") ? args["selfclean"] : "";

                        Application.EnableVisualStyles();
                        Application.SetCompatibleTextRenderingDefault(false);
                        Application.Run(new FloatingBarForm(args, user, pass, localUser, localPass, localUser2, localPass2));

                        LimparPastasTempAntigas(selfClean);
                        return 0;
                    }
                    finally
                    {
                        try { mutexBarra.ReleaseMutex(); } catch { }
                    }
                }
            }

            // Modo GUI principal com trava de instancia unica
            string pastaBaseParaUpdate = "";
            bool deveFinalizarUpdateAoSair = false;

            bool criadaApp;
            using (Mutex mutexApp = new Mutex(true, @"Local\Kansai_App", out criadaApp))
            {
                if (!criadaApp)
                {
                    FocarInstanciaExistente();
                    return 0;
                }
                try
                {
                    Mutex mBarraExistente;
                    if (Mutex.TryOpenExisting(@"Local\Kansai_Barra", out mBarraExistente))
                    {
                        using (mBarraExistente) { }
                        FocarInstanciaExistente();
                        return 0;
                    }

                string pastaBase = NormalizarPastaBase(AppDomain.CurrentDomain.BaseDirectory);
                pastaBaseParaUpdate = pastaBase;
                LimparPastasTempAntigas("");
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                AppConfig config = ConfigStore.Carregar(pastaBase);
                EscolaConfig escolaAtiva = config.ObterEscolaAtiva();
                bool forcarConfig = modo == "--config";

                if (forcarConfig || escolaAtiva == null)
                {
                    int abaInicial = (escolaAtiva == null) ? 1 : 0;
                    Application.Run(new MainForm(pastaBase, config, null, abaInicial));
                    deveFinalizarUpdateAoSair = true;
                }
                else
                {
                    // Fluxo rapido de campo: abre direto o popup OK / F / T / W / D / X!
                    EquipamentoInfo equipColetado = null;
                    bool sairLoop = false;
                    while (!sairLoop)
                    {
                        using (QuickCheckForm popup = new QuickCheckForm(pastaBase, config, escolaAtiva, equipColetado))
                        {
                            popup.ShowDialog();
                            equipColetado = popup.EquipamentoColetado;
                            if (popup.EscolaSelecionada != null)
                                escolaAtiva = popup.EscolaSelecionada;

                            if (popup.AcaoEscolhida == AcaoPopupRapido.Confirmado)
                            {
                                bool ok = AttendanceRunner.ExecutarAtendimento(
                                    null,
                                    pastaBase,
                                    config,
                                    escolaAtiva,
                                    equipColetado,
                                    popup.EstadoFisicoSelecionado,
                                    config.InstalarBlueMonitorPadrao,
                                    config.ObterModoLimpeza(),
                                    config.RemoverPerfisPadrao,
                                    config.InstalarTarefaSemanal,
                                    config.ForcarWifiPadrao,
                                    config.EjetarPendriveAuto);

                                if (ok)
                                {
                                    bool temPendriveAuto = config.EjetarPendriveAuto
                                        && equipColetado != null
                                        && !string.IsNullOrWhiteSpace(equipColetado.UnidadePendrive);
                                    deveFinalizarUpdateAoSair = !temPendriveAuto;
                                    sairLoop = true;
                                }
                                else
                                {
                                    Application.Run(new MainForm(pastaBase, config, equipColetado, 1));
                                    deveFinalizarUpdateAoSair = true;
                                    sairLoop = true;
                                }
                            }
                            else if (popup.AcaoEscolhida == AcaoPopupRapido.AbrirConfiguracoes)
                            {
                                Application.Run(new MainForm(pastaBase, config, equipColetado, 0));
                                deveFinalizarUpdateAoSair = true;
                                sairLoop = true;
                            }
                            else if (popup.AcaoEscolhida == AcaoPopupRapido.AbrirRelatoriosBusca)
                            {
                                Application.Run(new MainForm(pastaBase, config, equipColetado, 3, true));
                                deveFinalizarUpdateAoSair = true;
                                sairLoop = true;
                            }
                            else
                            {
                                deveFinalizarUpdateAoSair = true;
                                sairLoop = true;
                            }
                        }
                    }
                }
                }
                finally
                {
                    try { mutexApp.ReleaseMutex(); } catch { }
                }
            }

            if (!string.IsNullOrWhiteSpace(pastaBaseParaUpdate) && deveFinalizarUpdateAoSair)
            {
                UpdateService.FinalizarEAgendarAtualizacaoAoSair(pastaBaseParaUpdate);
            }

            return 0;
        }

        private static string ObterModo(string[] rawArgs)
        {
            if (rawArgs == null || rawArgs.Length == 0) return "";
            string first = (rawArgs[0] ?? "").Trim().ToLowerInvariant();
            if (first == "--apply-update" || first == "--admin-runner" || first == "--floating-bar" || first == "--config" || first == "--fix-spooler")
                return first;
            return "";
        }

        private static Dictionary<string, string> ParseArgs(string[] rawArgs)
        {
            Dictionary<string, string> dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (rawArgs == null) return dict;
            for (int i = 0; i < rawArgs.Length; i++)
            {
                string a = rawArgs[i] ?? "";
                if (!a.StartsWith("--")) continue;
                int eq = a.IndexOf('=');
                if (eq > 2)
                {
                    string k = a.Substring(2, eq - 2).Trim();
                    string v = a.Substring(eq + 1);
                    dict[k] = v;
                }
            }
            return dict;
        }

        private static void FocarInstanciaExistente()
        {
            try
            {
                int meuPid;
                string meuNome;
                using (Process atual = Process.GetCurrentProcess())
                {
                    meuPid = atual.Id;
                    meuNome = atual.ProcessName;
                }

                Process[] procs = Process.GetProcessesByName(meuNome);
                try
                {
                    for (int i = 0; i < procs.Length; i++)
                    {
                        Process p = procs[i];
                        if (p.Id != meuPid && p.MainWindowHandle != IntPtr.Zero)
                        {
                            FloatingBarForm.TrazerParaFrente(p.Id, p.MainWindowHandle);
                            return;
                        }
                    }
                }
                finally
                {
                    for (int i = 0; i < procs.Length; i++) { try { procs[i].Dispose(); } catch { } }
                }

                Process[] credProcs = Process.GetProcessesByName("CredentialUIBroker");
                try
                {
                    for (int i = 0; i < credProcs.Length; i++)
                    {
                        Process p = credProcs[i];
                        if (p.MainWindowHandle != IntPtr.Zero)
                        {
                            FloatingBarForm.TrazerParaFrente(p.Id, p.MainWindowHandle);
                            return;
                        }
                    }
                }
                finally
                {
                    for (int i = 0; i < credProcs.Length; i++) { try { credProcs[i].Dispose(); } catch { } }
                }
            }
            catch { }
        }

        private static void LimparPastasTempAntigas(string pastaAtualEmUso)
        {
            try
            {
                string atualNorm = string.IsNullOrWhiteSpace(pastaAtualEmUso) ? "" : Path.GetFullPath(pastaAtualEmUso).TrimEnd('\\');
                DateTime corteUtc = DateTime.UtcNow.AddMinutes(-2);

                // 1) Nova pasta fixa de execucao: %LOCALAPPDATA%\Kansai\Run\
                try
                {
                    string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                    if (!string.IsNullOrWhiteSpace(localApp))
                    {
                        string runRoot = Path.Combine(localApp, "Kansai", "Run");
                        if (Directory.Exists(runRoot))
                        {
                            foreach (string dir in Directory.GetDirectories(runRoot))
                            {
                                try
                                {
                                    string full = Path.GetFullPath(dir).TrimEnd('\\');
                                    if (!string.IsNullOrEmpty(atualNorm) && string.Equals(full, atualNorm, StringComparison.OrdinalIgnoreCase))
                                        continue;
                                    if (Directory.GetLastWriteTimeUtc(full) <= corteUtc)
                                        Directory.Delete(full, true);
                                }
                                catch { }
                            }
                        }
                    }
                }
                catch { }

                // 2) Limpeza legada de %TEMP%\kansai_*
                string tempRoot = Path.GetTempPath();
                if (!string.IsNullOrWhiteSpace(tempRoot) && Directory.Exists(tempRoot))
                {
                    foreach (string dir in Directory.GetDirectories(tempRoot, "kansai_*"))
                    {
                        try
                        {
                            string full = Path.GetFullPath(dir).TrimEnd('\\');
                            if (!string.IsNullOrEmpty(atualNorm) && string.Equals(full, atualNorm, StringComparison.OrdinalIgnoreCase))
                                continue;
                            if (Directory.GetLastWriteTimeUtc(full) <= corteUtc)
                                Directory.Delete(full, true);
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }
    }
}
