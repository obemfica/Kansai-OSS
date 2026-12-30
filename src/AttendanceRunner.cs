using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Security;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public static class AttendanceRunner
    {
        private static bool _avisoSemInstaladorExibido = false;

        public static ResultadoCsv GravarCsv(
            string pastaRelatorios,
            EscolaConfig escola,
            EquipamentoInfo equipInfo,
            string estadoFisico)
        {
            return GravarCsv(pastaRelatorios, escola, equipInfo, estadoFisico, false);
        }

        public static ResultadoCsv GravarCsv(
            string pastaRelatorios,
            EscolaConfig escola,
            EquipamentoInfo equipInfo,
            string estadoFisico,
            bool limparEmmcSecundarioAtivo)
        {
            System.Collections.Generic.List<string> obsPartes = new System.Collections.Generic.List<string>();
            if (string.IsNullOrWhiteSpace(equipInfo.SerialNumber))
                obsPartes.Add("Não retornou valor ref. ao S/N");
            if (equipInfo.BootNoEmmcComSsd)
                obsPartes.Add(string.Format("S.O. rodando no eMMC (possui SSD {0}GB instalado)", equipInfo.TamanhoSsdGb > 0 ? equipInfo.TamanhoSsdGb : 128));
            else if (equipInfo.BootNoSsdComEmmc && limparEmmcSecundarioAtivo && !equipInfo.SsdTemParticaoBootEfi)
                obsPartes.Add("S.O. no SSD, mas boot EFI no eMMC (não formatar o eMMC)");

            string obsExtra = string.Join("; ", obsPartes.ToArray());

            ResultadoCsv res = CsvService.Registrar(
                pastaRelatorios,
                escola.Chave,
                equipInfo.Modelo,
                equipInfo.Hostname,
                equipInfo.SerialNumber,
                equipInfo.Armazenamento,
                estadoFisico ?? "",
                obsExtra);

            try
            {
                ResultadoSyncXlsx sync = ExcelSyncService.AtualizarPlanilhaOficialLocal(
                    pastaRelatorios,
                    escola.Chave,
                    equipInfo.Modelo,
                    equipInfo.Hostname,
                    equipInfo.SerialNumber,
                    estadoFisico ?? "",
                    obsExtra);
                if (sync != null && sync.PlanilhaVinculada)
                {
                    res.XlsxAtualizado = sync.Atualizado;
                    res.XlsxResumo = sync.ResumoMudanca;
                    res.XlsxErro = sync.Erro;
                }
            }
            catch (Exception exXlsx)
            {
                res.XlsxAtualizado = false;
                res.XlsxErro = exXlsx.Message;
            }

            return res;
        }

        public static bool ExecutarAtendimento(
            IWin32Window owner,
            string pastaBase,
            AppConfig config,
            EscolaConfig escola,
            EquipamentoInfo equipInfo,
            string estadoFisico,
            bool instalarBm,
            ModoLimpeza modoLimpeza,
            bool removerPerfis,
            bool tarefaSemanal,
            bool forcarWifi,
            bool ejetarPendrive)
        {
            pastaBase = Program.NormalizarPastaBase(pastaBase);
            string pastaInstaladores = Path.Combine(pastaBase, "instalador");
            string pastaRelatorios = Path.Combine(pastaBase, "relatorios");

            if (escola == null)
            {
                KansaiDialog.Aviso(owner, "Kansai — Escola não selecionada", "Nenhuma escola selecionada. Cadastre e selecione uma escola primeiro.");
                return false;
            }

            // Modo "So Inventario" (1 clique): coleta + CSV + .xlsx + ejecao rapida em ~3s sem admin/limpeza/Wi-Fi
            if (config.ModoSomenteInventario)
            {
                ResultadoCsv resInv;
                try
                {
                    resInv = GravarCsv(pastaRelatorios, escola, equipInfo, estadoFisico, false);
                }
                catch (Exception exCsv)
                {
                    KansaiDialog.Erro(owner, "Kansai — Erro ao gravar CSV", "Não foi possível salvar a planilha do inventário (verifique se o CSV não está aberto no Excel):\r\n\r\n" + exCsv.Message);
                    return false;
                }

                string msgEjet = "";
                if (ejetarPendrive && !string.IsNullOrWhiteSpace(equipInfo.UnidadePendrive))
                {
                    bool ejetou = HardwareService.TentarEjetarPendrive(equipInfo.UnidadePendrive, false);
                    msgEjet = ejetou
                        ? ("\r\nPendrive " + equipInfo.UnidadePendrive + " ejetado com segurança!")
                        : ("\r\nAviso: pendrive " + equipInfo.UnidadePendrive + " ainda em uso — feche janelas abertas e ejete manualmente.");
                }
                string msgXlsx = !string.IsNullOrEmpty(resInv.XlsxResumo)
                    ? ("\r\nPlanilha oficial (.xlsx): " + resInv.XlsxResumo)
                    : (!string.IsNullOrEmpty(resInv.XlsxErro) ? ("\r\nAviso (.xlsx): " + resInv.XlsxErro) : "");

                KansaiDialog.Sucesso(owner,
                    "Kansai — Modo Só Inventário",
                    string.Format("Inventário salvo ({0})!{1}{2}\r\n\r\n{3}", resInv.Motivo, msgXlsx, msgEjet, resInv.CaminhoCsv));
                return true;
            }

            if (forcarWifi && !WifiService.TemSenhaConfigurada(config))
            {
                KansaiDialog.Aviso(owner,
                    "Kansai — Senha de Wi-Fi não configurada",
                    "A opção 'Forçar Wi-Fi' está marcada, mas nenhuma senha foi salva ainda no seu pendrive.\r\n\r\n" +
                    "Por segurança, o Kansai não embute senhas no executável público.\r\n" +
                    "Vá na aba 'Configurações', digite a senha da rede '" + WifiService.ObterSsidEfetivo(config) + "' uma única vez e salve no seu pendrive.");
                return false;
            }

            bool precisaLimpeza = (modoLimpeza == ModoLimpeza.ForcarCompleta)
                || (modoLimpeza == ModoLimpeza.Automatica && equipInfo.EspacoLivreMb >= 0 && equipInfo.EspacoLivreMb < (config.EspacoMinimoGb * 1024.0));
            bool desativarWidgets = config.DesativarWidgetsPadrao;
            bool desativarCopilot = config.DesativarCopilotPadrao;
            bool limparEmmcSec = config.LimparEmmcSecundarioPadrao && equipInfo.BootNoSsdComEmmc && equipInfo.IndiceDiscoEmmc >= 0 && equipInfo.IndiceDiscoSsd >= 0;
            bool alertaBootEmmc = equipInfo.BootNoEmmcComSsd;

            if (!instalarBm && !precisaLimpeza && !tarefaSemanal && !forcarWifi && !desativarWidgets && !desativarCopilot && !limparEmmcSec && !alertaBootEmmc)
            {
                ResultadoCsv resOnly = GravarCsv(pastaRelatorios, escola, equipInfo, estadoFisico, config.LimparEmmcSecundarioPadrao);
                KansaiDialog.Sucesso(owner,
                    "Kansai — Inventário Salvo",
                    "Nenhuma ação administrativa habilitada.\r\nApenas o inventário foi salvo no CSV (" + resOnly.Motivo + ").\r\n\r\n" + resOnly.CaminhoCsv);
                return true;
            }

            bool tentarLocalAuto = config.TentarContaLocalAuto;
            string localUser = tentarLocalAuto ? LocalAdminService.ObterUsuarioEfetivo(config) : "";
            string localPass = tentarLocalAuto ? LocalAdminService.ObterSenhaEfetiva(config) : "";
            string localUser2 = tentarLocalAuto ? LocalAdminService.ObterUsuario2Efetivo(config) : "";
            string localPass2 = tentarLocalAuto ? LocalAdminService.ObterSenha2Efetiva(config) : "";
            bool temLocal1 = !string.IsNullOrWhiteSpace(localUser) && !string.IsNullOrEmpty(localPass);
            bool temLocal2 = !string.IsNullOrWhiteSpace(localUser2) && !string.IsNullOrEmpty(localPass2);
            if (tentarLocalAuto && !temLocal1 && !temLocal2)
                tentarLocalAuto = false;

            if (!tentarLocalAuto && (string.IsNullOrWhiteSpace(escola.UsuarioAdmin) || string.IsNullOrWhiteSpace(escola.SenhaAdmin)))
            {
                KansaiDialog.Aviso(owner,
                    "Kansai — Credenciais ausentes",
                    "Preencha o E-mail e a Senha do Administrador na aba 'Escolas' para '" + escola.Chave + "'.");
                return false;
            }

            InstaladorResolvido instRes = InstallerResolver.Resolver(pastaBase, config);
            string origemInst = instRes.Encontrado
                ? instRes.CaminhoCompleto
                : Path.Combine(pastaInstaladores, config.NomeInstalador);
            string nomeArqInst = instRes.Encontrado ? instRes.NomeArquivo : config.NomeInstalador;
            string desktop = HardwareService.ObterPastaDesktop();
            string destinoInst = Path.Combine(desktop, nomeArqInst);

            if (instalarBm && !instRes.Encontrado)
            {
                if (!_avisoSemInstaladorExibido)
                {
                    _avisoSemInstaladorExibido = true;
                    KansaiDialog.Info(owner,
                        "Kansai — Modo Manutenção (Sem Instalador)",
                        "Nenhum instalador (.exe) foi localizado na pasta do Kansai nem em 'instalador\\'.\r\n\r\n" +
                        "O Kansai continuará normalmente executando apenas o modo de manutenção (inventário, limpeza, Wi-Fi e tarefa semanal).\r\n\r\n" +
                        "Dica: se quiser rodar algum software junto da execução, basta colocá-lo na mesma pasta do Kansai.exe (ou em 'instalador\\').");
                }
                instalarBm = false;

                if (!precisaLimpeza && !tarefaSemanal && !forcarWifi && !desativarWidgets && !desativarCopilot && !limparEmmcSec && !alertaBootEmmc)
                {
                    ResultadoCsv resOnlySemInst = GravarCsv(pastaRelatorios, escola, equipInfo, estadoFisico, config.LimparEmmcSecundarioPadrao);
                    KansaiDialog.Sucesso(owner,
                        "Kansai — Inventário Salvo",
                        "Inventário salvo no CSV (" + resOnlySemInst.Motivo + ")!\r\nNenhuma outra ação de manutenção foi necessária neste equipamento.\r\n\r\n" + resOnlySemInst.CaminhoCsv);
                    return true;
                }
            }

            // 1) Se disco quase zerado (< 25 MB), faz limpeza rapida do usuario atual para destravar staging
            if (equipInfo.EspacoLivreMb >= 0 && equipInfo.EspacoLivreMb < 25)
            {
                MaintenanceEngine.LimparTempUsuarioRapido(equipInfo.UnidadeSistema);
                equipInfo.EspacoLivreMb = HardwareService.ObterEspacoLivreMb(equipInfo.UnidadeSistema);
            }

            // 2) Se nao precisa de limpeza agora e vai instalar BlueMonitor, ja copia o instalador para o Desktop
            bool instJaCopiadoIntegro = false;
            if (instalarBm && !precisaLimpeza)
            {
                try
                {
                    if (!Directory.Exists(desktop)) Directory.CreateDirectory(desktop);
                    File.Copy(origemInst, destinoInst, true);
                    instJaCopiadoIntegro = true;
                }
                catch (IOException)
                {
                    try { if (File.Exists(destinoInst)) File.Delete(destinoInst); } catch { }
                    MaintenanceEngine.LimparTempUsuarioRapido(equipInfo.UnidadeSistema);
                    precisaLimpeza = true;
                }
            }

            // 3) Grava CSV no pendrive imediatamente (trata erro amigavel se arquivo estiver travado no Excel)
            try
            {
                GravarCsv(pastaRelatorios, escola, equipInfo, estadoFisico, config.LimparEmmcSecundarioPadrao);
            }
            catch (Exception exCsv)
            {
                KansaiDialog.Erro(owner, "Kansai — Erro ao gravar CSV", "Não foi possível salvar a planilha do inventário (verifique se o CSV não está aberto no Excel):\r\n\r\n" + exCsv.Message);
                return false;
            }

            // 4) Staging leve do proprio Kansai.exe em %LOCALAPPDATA%\Kansai\Run\ para liberar o pendrive (Anti-FP)
            string meuExe = Application.ExecutablePath;
            string stagingDir = "";
            string exeStaged = meuExe;
            try
            {
                stagingDir = Program.CriarPastaStagingExecucao("run");
                string dstExe = Path.Combine(stagingDir, "Kansai.exe");
                File.Copy(meuExe, dstExe, true);
                exeStaged = dstExe;
            }
            catch
            {
                try { if (!string.IsNullOrEmpty(stagingDir) && Directory.Exists(stagingDir)) Directory.Delete(stagingDir, true); } catch { }
                stagingDir = "";
                exeStaged = meuExe;
            }

            // 5) Passa senha Wi-Fi salva no pendrive via arquivo temporario AES-256 (nunca texto puro!)
            string wifiSsid = WifiService.ObterSsidEfetivo(config);
            string wifiSenhaEfetiva = WifiService.ObterSenhaEfetiva(config);
            string wifiFile = "";
            if (forcarWifi && !string.IsNullOrEmpty(wifiSenhaEfetiva))
            {
                try
                {
                    wifiFile = Path.Combine(Path.GetTempPath(), "kansai_wf_" + Guid.NewGuid().ToString("N") + ".dat");
                    File.WriteAllBytes(wifiFile, ConfigStore.CriptografarTexto(wifiSenhaEfetiva));
                }
                catch { wifiFile = ""; }
            }

            string flagCopia = Path.Combine(Path.GetTempPath(), "kansai_flag_" + Guid.NewGuid().ToString("N") + ".flag");

            string exeParaAdmin = File.Exists(exeStaged) ? exeStaged : meuExe;
            string exeOrigemSemanal = File.Exists(exeStaged) ? exeStaged : meuExe;

            int desvioClk;
            DateTime? refClkUtc;
            bool syncClock = UpdateService.VerificarDesvioRelogio(out desvioClk, out refClkUtc) && refClkUtc.HasValue;
            string utcTicksArg = syncClock ? refClkUtc.Value.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture) : "0";

            string argsAdmin = string.Format(
                "--admin-runner {0} {1} {2} {3} {4} {5} {6} {7} {8} {9} {10} {11} {12} {13} {14} {15} {16} {17} {18} {19} {20} {21} {22}",
                EscaparArgCli("--origem=" + origemInst),
                EscaparArgCli("--destino=" + destinoInst),
                EscaparArgCli("--desktop=" + desktop),
                EscaparArgCli("--instalar=" + (instalarBm ? "1" : "0")),
                EscaparArgCli("--limpar=" + (precisaLimpeza ? "1" : "0")),
                EscaparArgCli("--perfis=" + (removerPerfis ? "1" : "0")),
                EscaparArgCli("--tarefa=" + (tarefaSemanal ? "1" : "0")),
                EscaparArgCli("--wifi=" + (forcarWifi ? "1" : "0")),
                EscaparArgCli("--wifissid=" + wifiSsid),
                EscaparArgCli("--wififile=" + wifiFile),
                EscaparArgCli("--flag=" + flagCopia),
                EscaparArgCli("--staging="),
                EscaparArgCli("--exeorigem=" + exeOrigemSemanal),
                EscaparArgCli("--nowidgets=" + (desativarWidgets ? "1" : "0")),
                EscaparArgCli("--nocopilot=" + (desativarCopilot ? "1" : "0")),
                EscaparArgCli("--limparemmc=" + (limparEmmcSec ? "1" : "0")),
                EscaparArgCli("--emmcidx=" + (equipInfo.IndiceDiscoEmmc >= 0 ? equipInfo.IndiceDiscoEmmc.ToString(CultureInfo.InvariantCulture) : "")),
                EscaparArgCli("--ssdidx=" + (equipInfo.IndiceDiscoSsd >= 0 ? equipInfo.IndiceDiscoSsd.ToString(CultureInfo.InvariantCulture) : "")),
                EscaparArgCli("--alertaemmc=" + (alertaBootEmmc ? "1" : "0")),
                EscaparArgCli("--ssdgb=" + (equipInfo.TamanhoSsdGb > 0 ? equipInfo.TamanhoSsdGb.ToString(CultureInfo.InvariantCulture) : "128")),
                EscaparArgCli("--jacopiado=" + (instJaCopiadoIntegro ? "1" : "0")),
                EscaparArgCli("--syncclock=" + (syncClock ? "1" : "0")),
                EscaparArgCli("--utcticks=" + utcTicksArg));

            string procWatch = (instalarBm && !destinoInst.EndsWith(".msi", StringComparison.OrdinalIgnoreCase))
                ? Path.GetFileNameWithoutExtension(destinoInst)
                : "";

            string argsBarra = string.Format(
                "--floating-bar {0} {1} {2} {3} {4} {5} {6} {7} {8} {9} {10} {11} {12} {13} {14} {15}",
                EscaparArgCli("--escola=" + escola.ToString()),
                EscaparArgCli("--pendrive=" + (equipInfo.UnidadePendrive ?? "")),
                EscaparArgCli("--pastabase=" + pastaBase),
                EscaparArgCli("--ejetar=" + (ejetarPendrive ? "1" : "0")),
                EscaparArgCli("--limpeza=" + (precisaLimpeza ? "1" : "0")),
                EscaparArgCli("--mingb=" + config.EspacoMinimoGb.ToString(CultureInfo.InvariantCulture)),
                EscaparArgCli("--wifi=" + (forcarWifi ? "1" : "0")),
                EscaparArgCli("--wifissid=" + wifiSsid),
                EscaparArgCli("--wififile=" + wifiFile),
                EscaparArgCli("--alvoexe=" + exeParaAdmin),
                EscaparArgCli("--alvoargs=" + argsAdmin),
                EscaparArgCli("--alvodir=" + Environment.GetFolderPath(Environment.SpecialFolder.Windows)),
                EscaparArgCli("--procwatch=" + procWatch),
                EscaparArgCli("--flag=" + flagCopia),
                EscaparArgCli("--selfclean=" + stagingDir),
                EscaparArgCli("--tentarlocal=" + (tentarLocalAuto ? "1" : "0")));

            ProcessStartInfo psiBar = new ProcessStartInfo(exeStaged, argsBarra);
            psiBar.UseShellExecute = false;
            psiBar.WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            psiBar.EnvironmentVariables["KC_USER"] = (escola.UsuarioAdmin ?? "").Trim();
            psiBar.EnvironmentVariables["KC_PASS"] = escola.SenhaAdmin ?? "";
            psiBar.EnvironmentVariables["KC_LOCAL_USER"] = localUser;
            psiBar.EnvironmentVariables["KC_LOCAL_PASS"] = localPass;
            psiBar.EnvironmentVariables["KC_LOCAL_USER2"] = localUser2;
            psiBar.EnvironmentVariables["KC_LOCAL_PASS2"] = localPass2;

            try { FloatingBarForm.AllowSetForegroundWindow(-1); } catch { }
            try
            {
                using (Process pBar = Process.Start(psiBar))
                {
                    if (pBar != null)
                    {
                        try { FloatingBarForm.AllowSetForegroundWindow(pBar.Id); } catch { }
                    }
                }
            }
            catch (System.ComponentModel.Win32Exception wex)
            {
                try { if (!string.IsNullOrEmpty(stagingDir) && Directory.Exists(stagingDir)) Directory.Delete(stagingDir, true); } catch { }
                try { if (!string.IsNullOrEmpty(wifiFile) && File.Exists(wifiFile)) File.Delete(wifiFile); } catch { }
                if (wex.NativeErrorCode == 225)
                {
                    KansaiDialog.Erro(owner,
                        "Kansai — Bloqueado pelo Antivírus",
                        string.Format("O Windows Defender ou antivírus desta máquina bloqueou a execução do arquivo:\r\n{0}\r\n\r\nAbra o Histórico de Proteção do Windows Defender para permitir o Kansai ou adicione a pasta às exclusões.", exeStaged));
                }
                else
                {
                    KansaiDialog.Erro(owner,
                        "Kansai — Erro ao Iniciar Atendimento",
                        string.Format("Não foi possível iniciar a barra de atendimento (código {0}):\r\n{1}\r\n\r\nArquivo: {2}", wex.NativeErrorCode, wex.Message, exeStaged));
                }
                return false;
            }
            catch (Exception exBar)
            {
                try { if (!string.IsNullOrEmpty(stagingDir) && Directory.Exists(stagingDir)) Directory.Delete(stagingDir, true); } catch { }
                try { if (!string.IsNullOrEmpty(wifiFile) && File.Exists(wifiFile)) File.Delete(wifiFile); } catch { }
                KansaiDialog.Erro(owner,
                    "Kansai — Erro ao Iniciar Atendimento",
                    string.Format("Não foi possível iniciar a barra de atendimento:\r\n{0}\r\n\r\nArquivo: {1}", exBar.Message, exeStaged));
                return false;
            }

            Thread.Sleep(500);
            return true;
        }

        /// <summary>
        /// Escapa argumentos seguindo exatamente as regras de CommandLineToArgvW (inclui trailing backslash em E:\ e aspas internas).
        /// </summary>
        public static string EscaparArgCli(string arg)
        {
            if (arg == null) arg = "";
            System.Text.StringBuilder sb = new System.Text.StringBuilder(arg.Length + 8);
            sb.Append('"');
            int barras = 0;
            for (int i = 0; i < arg.Length; i++)
            {
                char c = arg[i];
                if (c == '\\')
                {
                    barras++;
                }
                else if (c == '"')
                {
                    sb.Append('\\', barras * 2 + 1);
                    sb.Append('"');
                    barras = 0;
                }
                else
                {
                    if (barras > 0)
                    {
                        sb.Append('\\', barras);
                        barras = 0;
                    }
                    sb.Append(c);
                }
            }
            if (barras > 0) sb.Append('\\', barras * 2);
            sb.Append('"');
            return sb.ToString();
        }
    }
}
