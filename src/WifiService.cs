using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Kansai
{
    public class ResultadoWifi
    {
        public bool Conectado { get; set; }
        public int PerfisRemovidos { get; set; }
        public string Mensagem { get; set; }
    }

    public static class WifiService
    {
        public static readonly string SsidPadrao = "SEDUC-MAQ";

        public static string ObterSsidEfetivo(AppConfig cfg)
        {
            if (cfg != null && !string.IsNullOrWhiteSpace(cfg.WifiSsid))
                return cfg.WifiSsid.Trim();
            return SsidPadrao;
        }

        public static bool TemSenhaConfigurada(AppConfig cfg)
        {
            return cfg != null && !string.IsNullOrEmpty(cfg.WifiSenhaCustom);
        }

        public static string ObterSenhaEfetiva(AppConfig cfg)
        {
            // Zero credenciais embutidas no binario publico: senha lida exclusivamente do config.dat do pendrive
            if (cfg != null && !string.IsNullOrEmpty(cfg.WifiSenhaCustom))
                return cfg.WifiSenhaCustom;
            return "";
        }

        public static bool EstaConectadoNaRede(string ssidAlvo, out string ssidAtual)
        {
            ssidAtual = "";
            try
            {
                string saida = ExecutarNetsh("wlan show interfaces", 4000);
                if (string.IsNullOrWhiteSpace(saida)) return false;

                bool blocoConectado = false;
                string blocoSsid = "";
                string primeiroConectadoSsid = "";
                string[] linhas = saida.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < linhas.Length; i++)
                {
                    string ln = linhas[i].Trim();
                    if (Regex.IsMatch(ln, @"^(Nome|Name)\s*:", RegexOptions.IgnoreCase))
                    {
                        if (blocoConectado)
                        {
                            if (string.IsNullOrEmpty(primeiroConectadoSsid)) primeiroConectadoSsid = blocoSsid;
                            if (string.IsNullOrWhiteSpace(ssidAlvo) || string.Equals(blocoSsid, ssidAlvo.Trim(), StringComparison.OrdinalIgnoreCase))
                            {
                                ssidAtual = blocoSsid;
                                return true;
                            }
                        }
                        blocoConectado = false;
                        blocoSsid = "";
                    }
                    else if (Regex.IsMatch(ln, @"^(Estado|State)\s*:\s*(conectado|connected)\b", RegexOptions.IgnoreCase))
                    {
                        blocoConectado = true;
                    }
                    else if (Regex.IsMatch(ln, @"^SSID\s*:", RegexOptions.IgnoreCase) && !Regex.IsMatch(ln, @"^BSSID\s*:", RegexOptions.IgnoreCase))
                    {
                        int idx = ln.IndexOf(':');
                        if (idx >= 0 && idx + 1 < ln.Length)
                            blocoSsid = ln.Substring(idx + 1).Trim();
                    }
                }

                if (blocoConectado)
                {
                    if (string.IsNullOrEmpty(primeiroConectadoSsid)) primeiroConectadoSsid = blocoSsid;
                    if (string.IsNullOrWhiteSpace(ssidAlvo) || string.Equals(blocoSsid, ssidAlvo.Trim(), StringComparison.OrdinalIgnoreCase))
                    {
                        ssidAtual = blocoSsid;
                        return true;
                    }
                }

                ssidAtual = primeiroConectadoSsid;
                return false;
            }
            catch
            {
                return false;
            }
        }

        public static bool TemRedeAtiva()
        {
            string atual;
            if (EstaConectadoNaRede("", out atual)) return true;
            try
            {
                return System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable();
            }
            catch
            {
                return false;
            }
        }

        public static List<string> ListarPerfisSalvos()
        {
            List<string> perfis = new List<string>();
            try
            {
                string saida = ExecutarNetsh("wlan show profiles", 5000);
                if (string.IsNullOrWhiteSpace(saida)) return perfis;

                string[] linhas = saida.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < linhas.Length; i++)
                {
                    Match m = Regex.Match(linhas[i], @"(?:All User Profile|User Profile|Todos os Perfis de Usu[aá]rios|Perfil de Todos os Usu[aá]rios|Perfil de Usu[aá]rio)\s*:\s*(.+)$", RegexOptions.IgnoreCase);
                    if (m.Success)
                    {
                        string nome = m.Groups[1].Value.Trim();
                        if (!string.IsNullOrWhiteSpace(nome) && !perfis.Contains(nome))
                            perfis.Add(nome);
                    }
                }
            }
            catch { }
            return perfis;
        }

        private const int WLAN_INTF_OPCODE_RADIO_STATE = 4;
        private const int DOT11_RADIO_STATE_ON = 1;
        private const int DOT11_RADIO_STATE_OFF = 2;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct WLAN_INTERFACE_INFO
        {
            public Guid InterfaceGuid;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
            public string strInterfaceDescription;
            public int isState;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WLAN_PHY_RADIO_STATE
        {
            public uint dwPhyIndex;
            public int dot11SoftwareRadioState;
            public int dot11HardwareRadioState;
        }

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanOpenHandle(uint dwClientVersion, IntPtr pReserved, out uint pdwNegotiatedVersion, out IntPtr phClientHandle);

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanCloseHandle(IntPtr hClientHandle, IntPtr pReserved);

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanEnumInterfaces(IntPtr hClientHandle, IntPtr pReserved, out IntPtr ppInterfaceList);

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern void WlanFreeMemory(IntPtr pMemory);

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanSetInterface(IntPtr hClientHandle, ref Guid pInterfaceGuid, int OpCode, uint dwDataSize, IntPtr pData, IntPtr pReserved);

        /// <summary>
        /// Usa a API oficial de Radios do Windows 10/11 (Windows.Devices.Radios.Radio) via reflection pura .NET 4.8.
        /// Funciona inclusive sem privilegio de Administrador, religando a chave seletora de Wi-Fi da barra de tarefas.
        /// </summary>
        private static bool TentarLigarRadioWinRt(Action<string> onLog)
        {
            bool ligouAlgum = false;
            try
            {
                Type tRadio = Type.GetType("Windows.Devices.Radios.Radio, Windows.Devices, ContentType=WindowsRuntime");
                Type tRadioKind = Type.GetType("Windows.Devices.Radios.RadioKind, Windows.Devices, ContentType=WindowsRuntime");
                Type tRadioState = Type.GetType("Windows.Devices.Radios.RadioState, Windows.Devices, ContentType=WindowsRuntime");
                Type tAccess = Type.GetType("Windows.Devices.Radios.RadioAccessStatus, Windows.Devices, ContentType=WindowsRuntime");
                if (tRadio == null || tRadioKind == null || tRadioState == null || tAccess == null)
                    return false;

                System.Reflection.Assembly asmWinRt = System.Reflection.Assembly.Load(
                    "System.Runtime.WindowsRuntime, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089");
                if (asmWinRt == null) return false;
                Type tExt = asmWinRt.GetType("System.WindowsRuntimeSystemExtensions");
                if (tExt == null) return false;

                System.Reflection.MethodInfo mAsTask = null;
                System.Reflection.MethodInfo[] metodos = tExt.GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static);
                for (int i = 0; i < metodos.Length; i++)
                {
                    if (metodos[i].Name != "AsTask") continue;
                    System.Reflection.ParameterInfo[] ps = metodos[i].GetParameters();
                    if (ps.Length == 1 && ps[0].ParameterType.Name == "IAsyncOperation`1")
                    {
                        mAsTask = metodos[i];
                        break;
                    }
                }
                if (mAsTask == null) return false;

                object opRadios = tRadio.GetMethod("GetRadiosAsync").Invoke(null, null);
                Type tListRadio = typeof(IReadOnlyList<>).MakeGenericType(tRadio);
                System.Threading.Tasks.Task taskRadios = (System.Threading.Tasks.Task)mAsTask.MakeGenericMethod(tListRadio).Invoke(null, new object[] { opRadios });
                if (!taskRadios.Wait(5000)) return false;

                object resRadios = taskRadios.GetType().GetProperty("Result").GetValue(taskRadios, null);
                System.Collections.IEnumerable enumRadios = resRadios as System.Collections.IEnumerable;
                if (enumRadios == null) return false;

                object kindWifi = Enum.Parse(tRadioKind, "WiFi");
                object stateOn = Enum.Parse(tRadioState, "On");

                foreach (object radio in enumRadios)
                {
                    if (radio == null) continue;
                    object kind = tRadio.GetProperty("Kind").GetValue(radio, null);
                    if (!object.Equals(kind, kindWifi)) continue;

                    object estadoAtual = tRadio.GetProperty("State").GetValue(radio, null);
                    if (object.Equals(estadoAtual, stateOn)) continue;

                    string nomeRadio = Convert.ToString(tRadio.GetProperty("Name").GetValue(radio, null) ?? "Wi-Fi");
                    if (onLog != null) onLog("  -> Ligando chave Wi-Fi ('" + nomeRadio + "') via Windows Radio API...");

                    object opSet = tRadio.GetMethod("SetStateAsync", new Type[] { tRadioState }).Invoke(radio, new object[] { stateOn });
                    System.Threading.Tasks.Task taskSet = (System.Threading.Tasks.Task)mAsTask.MakeGenericMethod(tAccess).Invoke(null, new object[] { opSet });
                    if (taskSet.Wait(5000))
                    {
                        object accessRes = taskSet.GetType().GetProperty("Result").GetValue(taskSet, null);
                        if (string.Equals(Convert.ToString(accessRes), "Allowed", StringComparison.OrdinalIgnoreCase))
                        {
                            ligouAlgum = true;
                            if (onLog != null) onLog("  [OK] Chave Wi-Fi ('" + nomeRadio + "') ligada!");
                        }
                        else if (onLog != null)
                        {
                            onLog("  [AVISO] Windows Radio API retornou: " + Convert.ToString(accessRes));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                if (onLog != null) onLog("  [AVISO] Falha ao acionar Radio API: " + ex.Message);
            }
            return ligouAlgum;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct WLAN_PROFILE_INFO
        {
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
            public string strProfileName;
            public uint dwFlags;
        }

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanGetProfileList(IntPtr hClientHandle, ref Guid pInterfaceGuid, IntPtr pReserved, out IntPtr ppProfileList);

        [DllImport("wlanapi.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern uint WlanDeleteProfile(IntPtr hClientHandle, ref Guid pInterfaceGuid, string strProfileName, IntPtr pReserved);

        [DllImport("wlanapi.dll", SetLastError = true)]
        private static extern uint WlanDisconnect(IntPtr hClientHandle, ref Guid pInterfaceGuid, IntPtr pReserved);

        /// <summary>
        /// Desconecta de qualquer rede ativa e remove TODOS os perfis Wi-Fi exceto o SSID alvo usando wlanapi.dll em Unicode puro
        /// (evita erro de codepage CP850 em nomes com travessao U+2013 como 'SEDUC–ALUNOS e PROFESSORES'),
        /// com fallback por perfil e segunda varredura via netsh.
        /// </summary>
        private static int RemoverPerfisExcetoUnicode(string ssidManter, Action<string> onLog)
        {
            int removidos = 0;
            HashSet<string> removidosSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            IntPtr hClient = IntPtr.Zero;
            IntPtr pIfList = IntPtr.Zero;
            try
            {
                uint negVer;
                uint rcOpen = WlanOpenHandle(2, IntPtr.Zero, out negVer, out hClient);
                if (rcOpen == 0 && hClient != IntPtr.Zero)
                {
                    uint rcEnum = WlanEnumInterfaces(hClient, IntPtr.Zero, out pIfList);
                    if (rcEnum == 0 && pIfList != IntPtr.Zero)
                    {
                        int numIf = Marshal.ReadInt32(pIfList, 0);
                        int ifSize = Marshal.SizeOf(typeof(WLAN_INTERFACE_INFO));
                        int profSize = Marshal.SizeOf(typeof(WLAN_PROFILE_INFO));
                        IntPtr pIf = new IntPtr(pIfList.ToInt64() + 8);

                        for (int i = 0; i < numIf; i++)
                        {
                            WLAN_INTERFACE_INFO ifInfo = (WLAN_INTERFACE_INFO)Marshal.PtrToStructure(pIf, typeof(WLAN_INTERFACE_INFO));
                            Guid guid = ifInfo.InterfaceGuid;
                            pIf = new IntPtr(pIf.ToInt64() + ifSize);

                            // Derruba qualquer conexao ativa direto na API nativa antes de deletar perfis
                            try { WlanDisconnect(hClient, ref guid, IntPtr.Zero); } catch { }

                            IntPtr pProfList = IntPtr.Zero;
                            uint rcList = WlanGetProfileList(hClient, ref guid, IntPtr.Zero, out pProfList);
                            if (rcList == 0 && pProfList != IntPtr.Zero)
                            {
                                try
                                {
                                    int numProf = Marshal.ReadInt32(pProfList, 0);
                                    IntPtr pProf = new IntPtr(pProfList.ToInt64() + 8);
                                    List<string> nomes = new List<string>();
                                    for (int j = 0; j < numProf; j++)
                                    {
                                        WLAN_PROFILE_INFO pi = (WLAN_PROFILE_INFO)Marshal.PtrToStructure(pProf, typeof(WLAN_PROFILE_INFO));
                                        pProf = new IntPtr(pProf.ToInt64() + profSize);
                                        if (!string.IsNullOrWhiteSpace(pi.strProfileName))
                                            nomes.Add(pi.strProfileName);
                                    }

                                    for (int k = 0; k < nomes.Count; k++)
                                    {
                                        string nome = nomes[k];
                                        if (string.Equals(nome.Trim(), ssidManter.Trim(), StringComparison.OrdinalIgnoreCase))
                                            continue;
                                        if (onLog != null) onLog("     Removendo rede Wi-Fi antiga: " + nome);
                                        uint rcDel = WlanDeleteProfile(hClient, ref guid, nome, IntPtr.Zero);
                                        if (rcDel == 0)
                                        {
                                            removidos++;
                                            removidosSet.Add(nome.Trim());
                                        }
                                        else
                                        {
                                            if (onLog != null) onLog("     [AVISO] WlanDeleteProfile '" + nome + "' retornou rc=" + rcDel + " — tentando via netsh...");
                                            int codeNetsh;
                                            ExecutarNetsh("wlan delete profile name=\"" + EscaparArg(nome) + "\"", 4000, out codeNetsh);
                                            if (codeNetsh == 0)
                                            {
                                                removidos++;
                                                removidosSet.Add(nome.Trim());
                                            }
                                            else if (onLog != null)
                                            {
                                                onLog("     [AVISO] netsh delete '" + nome + "' retornou rc=" + codeNetsh);
                                            }
                                        }
                                    }
                                }
                                finally
                                {
                                    try { WlanFreeMemory(pProfList); } catch { }
                                }
                            }
                            else if (onLog != null)
                            {
                                onLog("     [AVISO] WlanGetProfileList retornou rc=" + rcList + " — usando fallback netsh.");
                            }
                        }
                    }
                    else if (onLog != null)
                    {
                        onLog("     [AVISO] WlanEnumInterfaces retornou rc=" + rcEnum + " — usando fallback netsh.");
                    }
                }
                else if (onLog != null)
                {
                    onLog("     [AVISO] WlanOpenHandle retornou rc=" + rcOpen + " — usando fallback netsh.");
                }
            }
            catch (Exception ex)
            {
                if (onLog != null) onLog("     [AVISO] Erro wlanapi ao listar/remover perfis: " + ex.Message);
            }
            finally
            {
                if (pIfList != IntPtr.Zero) { try { WlanFreeMemory(pIfList); } catch { } }
                if (hClient != IntPtr.Zero) { try { WlanCloseHandle(hClient, IntPtr.Zero); } catch { } }
            }

            // Segunda varredura via netsh para garantir que NENHUMA outra rede sobrou salva
            List<string> restantes = ListarPerfisSalvos();
            for (int i = 0; i < restantes.Count; i++)
            {
                string p = restantes[i].Trim();
                if (string.IsNullOrEmpty(p)) continue;
                if (string.Equals(p, ssidManter.Trim(), StringComparison.OrdinalIgnoreCase)) continue;
                if (removidosSet.Contains(p)) continue;
                try
                {
                    if (onLog != null) onLog("     Removendo rede Wi-Fi restante (netsh): " + p);
                    int codeNetsh;
                    ExecutarNetsh("wlan delete profile name=\"" + EscaparArg(p) + "\"", 4000, out codeNetsh);
                    if (codeNetsh == 0)
                    {
                        removidos++;
                        removidosSet.Add(p);
                    }
                    else if (onLog != null)
                    {
                        onLog("     [AVISO] netsh delete restante '" + p + "' retornou rc=" + codeNetsh);
                    }
                }
                catch { }
            }
            return removidos;
        }

        private static bool TentarLigarRadioWlanApi(Action<string> onLog, out bool hardwareOff)
        {
            hardwareOff = false;
            bool ligouAlgum = false;
            IntPtr hClient = IntPtr.Zero;
            IntPtr pList = IntPtr.Zero;
            try
            {
                uint negVer;
                if (WlanOpenHandle(2, IntPtr.Zero, out negVer, out hClient) != 0 || hClient == IntPtr.Zero)
                    return false;

                if (WlanEnumInterfaces(hClient, IntPtr.Zero, out pList) != 0 || pList == IntPtr.Zero)
                    return false;

                int numItems = Marshal.ReadInt32(pList, 0);
                int structSize = Marshal.SizeOf(typeof(WLAN_INTERFACE_INFO));
                int phySize = Marshal.SizeOf(typeof(WLAN_PHY_RADIO_STATE));
                IntPtr pItem = new IntPtr(pList.ToInt64() + 8);

                for (int i = 0; i < numItems; i++)
                {
                    WLAN_INTERFACE_INFO info = (WLAN_INTERFACE_INFO)Marshal.PtrToStructure(pItem, typeof(WLAN_INTERFACE_INFO));
                    Guid guid = info.InterfaceGuid;
                    pItem = new IntPtr(pItem.ToInt64() + structSize);

                    // Tenta ligar os indices PHY mais comuns (0..3) via software radio state = ON
                    IntPtr pState = Marshal.AllocHGlobal(phySize);
                    try
                    {
                        for (uint phy = 0; phy < 4; phy++)
                        {
                            WLAN_PHY_RADIO_STATE state = new WLAN_PHY_RADIO_STATE
                            {
                                dwPhyIndex = phy,
                                dot11SoftwareRadioState = DOT11_RADIO_STATE_ON,
                                dot11HardwareRadioState = 0
                            };
                            Marshal.StructureToPtr(state, pState, false);
                            uint rc = WlanSetInterface(hClient, ref guid, WLAN_INTF_OPCODE_RADIO_STATE, (uint)phySize, pState, IntPtr.Zero);
                            if (rc == 0)
                                ligouAlgum = true;
                        }
                    }
                    finally
                    {
                        Marshal.FreeHGlobal(pState);
                    }
                }
            }
            catch { }
            finally
            {
                if (pList != IntPtr.Zero) { try { WlanFreeMemory(pList); } catch { } }
                if (hClient != IntPtr.Zero) { try { WlanCloseHandle(hClient, IntPtr.Zero); } catch { } }
            }
            if (ligouAlgum && onLog != null)
                onLog("  -> Sinal de ligar rádio Wi-Fi enviado via wlanapi.dll.");
            return ligouAlgum;
        }

        /// <summary>
        /// Verifica se ha adaptador Wi-Fi desativado ou radio desligado pela barra de tarefas e tenta reativa-lo.
        /// Retorna aviso claro se o radio permanecer desligado por botao/tecla Fn ou Modo Aviao.
        /// </summary>
        public static bool TentarAtivarAdaptadorWifi(Action<string> onLog, out string avisoRadioDesligado)
        {
            avisoRadioDesligado = "";
            bool ativouAlgum = false;
            try
            {
                // 1) Se o adaptador estiver desabilitado nas Conexoes de Rede, reabilita via netsh
                string saidaIf = ExecutarNetsh("interface show interface", 4000);
                if (!string.IsNullOrWhiteSpace(saidaIf))
                {
                    string[] linhas = saidaIf.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    for (int i = 0; i < linhas.Length; i++)
                    {
                        string ln = linhas[i].Trim();
                        Match m = Regex.Match(ln, @"^(Desabilitado|Disabled)\s+\S+\s+\S+\s+(.+)$", RegexOptions.IgnoreCase);
                        if (!m.Success) continue;
                        string nomeIf = m.Groups[2].Value.Trim();
                        if (Regex.IsMatch(nomeIf, @"(wi-?fi|wireless|sem\s*fio|wlan)", RegexOptions.IgnoreCase))
                        {
                            if (onLog != null) onLog("  -> Adaptador Wi-Fi '" + nomeIf + "' desativado — tentando ativar...");
                            int code;
                            ExecutarNetsh("interface set interface name=\"" + EscaparArg(nomeIf) + "\" admin=enabled", 5000, out code);
                            if (code == 0) ativouAlgum = true;
                        }
                    }
                }
                if (ativouAlgum)
                    Thread.Sleep(2000);

                // 2) Se o radio Wi-Fi estiver desligado pela chave seletora da barra de tarefas, liga via Windows Radio API (WinRT)
                //    (ela ignora silenciosamente se ja estiver On) e so usa fallback wlanapi.dll se o netsh confirmar radio desligado.
                string saidaWlan = ExecutarNetsh("wlan show interfaces", 4000);
                bool radioDesligadoRegex = !string.IsNullOrWhiteSpace(saidaWlan)
                    && Regex.IsMatch(saidaWlan, @"(Software|Hardware)\s*(Off|Desligado|Desativado)", RegexOptions.IgnoreCase);
                if (TentarLigarRadioWinRt(onLog))
                {
                    ativouAlgum = true;
                    Thread.Sleep(2500);
                    saidaWlan = ExecutarNetsh("wlan show interfaces", 4000);
                }
                else if (radioDesligadoRegex)
                {
                    if (onLog != null)
                        onLog("  -> Rádio Wi-Fi desligado na barra de tarefas — tentando ligar via wlanapi.dll...");
                    bool hwOff;
                    if (TentarLigarRadioWlanApi(onLog, out hwOff))
                    {
                        ativouAlgum = true;
                        Thread.Sleep(2500);
                        saidaWlan = ExecutarNetsh("wlan show interfaces", 4000);
                    }
                }

                // 3) Confirma se ainda permaneceu desligado (ex.: botao fisico / tecla Fn / Modo Aviao)
                if (!string.IsNullOrWhiteSpace(saidaWlan)
                    && Regex.IsMatch(saidaWlan, @"(Software|Hardware)\s*(Off|Desligado|Desativado)", RegexOptions.IgnoreCase))
                {
                    avisoRadioDesligado = "Rádio Wi-Fi desligado no notebook (verifique a tecla Fn/botão físico ou o Modo Avião).";
                    if (onLog != null) onLog("  [AVISO] " + avisoRadioDesligado);
                }
            }
            catch { }
            return ativouAlgum;
        }

        /// <summary>
        /// Garante conexao rapida na rede alvo (usado antes do login se o notebook estiver offline, ou no retry da barra).
        /// </summary>
        public static ResultadoWifi GarantirConexaoRapida(string ssid, string senha, int esperaMaxSeg, Action<string> onLog)
        {
            ResultadoWifi res = new ResultadoWifi();
            if (string.IsNullOrWhiteSpace(ssid))
            {
                res.Mensagem = "SSID não informado.";
                return res;
            }

            string atual;
            if (EstaConectadoNaRede(ssid, out atual))
            {
                res.Conectado = true;
                res.Mensagem = "Já conectado em '" + ssid + "'.";
                return res;
            }

            string avisoRadio;
            TentarAtivarAdaptadorWifi(onLog, out avisoRadio);

            if (onLog != null) onLog("  -> Desconectando de qualquer outra rede e conectando em '" + ssid + "'...");
            ExecutarNetsh("wlan disconnect", 3000);
            Thread.Sleep(800);

            // Importa perfil WPA2-PSK (tenta user=all e faz fallback para user=current se usuario padrao)
            ImportarPerfilTemporario(ssid, senha, false);
            ExecutarNetsh("wlan connect name=\"" + EscaparArg(ssid) + "\" ssid=\"" + EscaparArg(ssid) + "\"", 4000);

            int espera = Math.Max(2, esperaMaxSeg);
            for (int seg = 0; seg < espera; seg++)
            {
                Thread.Sleep(1000);
                if (EstaConectadoNaRede(ssid, out atual))
                {
                    res.Conectado = true;
                    res.Mensagem = "Conectado com sucesso em '" + ssid + "'.";
                    return res;
                }
            }

            res.Conectado = false;
            res.Mensagem = !string.IsNullOrEmpty(avisoRadio)
                ? avisoRadio
                : ("Não foi possível confirmar conexão em '" + ssid + "' em " + espera + "s (rede fora de alcance ou adaptador desligado).");
            return res;
        }

        /// <summary>
        /// Executa na etapa administrativa: remove todos os outros perfis Wi-Fi salvos, grava o perfil alvo para todos os usuarios e força a conexao.
        /// </summary>
        public static ResultadoWifi ConfigurarWifiELimparDemaisRedes(string ssid, string senha, bool limparOutras, int esperaMaxSeg, Action<string> onLog)
        {
            ResultadoWifi res = new ResultadoWifi();
            if (string.IsNullOrWhiteSpace(ssid))
            {
                res.Mensagem = "SSID não informado.";
                return res;
            }

            string avisoRadio;
            TentarAtivarAdaptadorWifi(onLog, out avisoRadio);

            // Sempre desconecta caso nao esteja na rede alvo (mesmo em portal cativo/"Ação necessária")
            string redeAtualAntes;
            if (!EstaConectadoNaRede(ssid, out redeAtualAntes))
            {
                if (onLog != null)
                {
                    if (!string.IsNullOrWhiteSpace(redeAtualAntes))
                        onLog("     Desconectando da rede atual ('" + redeAtualAntes + "')...");
                    else
                        onLog("     Desconectando de eventual rede ativa...");
                }
                ExecutarNetsh("wlan disconnect", 3000);
                Thread.Sleep(1000);
            }

            if (limparOutras)
            {
                res.PerfisRemovidos = RemoverPerfisExcetoUnicode(ssid, onLog);
            }

            if (onLog != null) onLog("     Aplicando perfil WPA2-PSK '" + ssid + "' (todos os usuários) e conectando...");
            ImportarPerfilTemporario(ssid, senha, true);

            string atual;
            if (!EstaConectadoNaRede(ssid, out atual))
            {
                ExecutarNetsh("wlan connect name=\"" + EscaparArg(ssid) + "\" ssid=\"" + EscaparArg(ssid) + "\"", 4000);
                int espera = Math.Max(2, esperaMaxSeg);
                for (int seg = 0; seg < espera; seg++)
                {
                    Thread.Sleep(1000);
                    if (EstaConectadoNaRede(ssid, out atual))
                    {
                        res.Conectado = true;
                        break;
                    }
                }
            }
            else
            {
                res.Conectado = true;
            }

            res.Mensagem = res.Conectado
                ? string.Format("Conectado em '{0}' | Redes antigas removidas: {1}", ssid, res.PerfisRemovidos)
                : string.Format("Perfil '{0}' aplicado ({1} rede(s) removida(s)), aguardando alcance do Wi-Fi.", ssid, res.PerfisRemovidos);

            return res;
        }

        private static void ImportarPerfilTemporario(string ssid, string senha, bool somenteTodosUsuarios)
        {
            string xmlPath = Path.Combine(Path.GetTempPath(), "kansai_wifi_" + Guid.NewGuid().ToString("N") + ".xml");
            try
            {
                string xml = MontarXmlPerfilWpa2(ssid, senha);
                File.WriteAllText(xmlPath, xml, new UTF8Encoding(false));

                int codeAll;
                ExecutarNetsh("wlan add profile filename=\"" + xmlPath + "\" user=all", 5000, out codeAll);
                if (codeAll != 0 && !somenteTodosUsuarios)
                {
                    int codeCur;
                    ExecutarNetsh("wlan add profile filename=\"" + xmlPath + "\" user=current", 5000, out codeCur);
                }
            }
            catch { }
            finally
            {
                try
                {
                    if (File.Exists(xmlPath))
                    {
                        try { File.WriteAllBytes(xmlPath, new byte[64]); } catch { }
                        File.Delete(xmlPath);
                    }
                }
                catch { }
            }
        }

        public static string MontarXmlPerfilWpa2(string ssid, string senha)
        {
            string ssidEsc = SecurityElement.Escape(ssid ?? "");
            string passEsc = SecurityElement.Escape(senha ?? "");
            string hexSsid = ConverterParaHex(ssid ?? "");

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\"?>");
            sb.AppendLine("<WLANProfile xmlns=\"http://www.microsoft.com/networking/WLAN/profile/v1\">");
            sb.AppendLine("  <name>" + ssidEsc + "</name>");
            sb.AppendLine("  <SSIDConfig>");
            sb.AppendLine("    <SSID>");
            sb.AppendLine("      <hex>" + hexSsid + "</hex>");
            sb.AppendLine("      <name>" + ssidEsc + "</name>");
            sb.AppendLine("    </SSID>");
            sb.AppendLine("    <nonBroadcast>false</nonBroadcast>");
            sb.AppendLine("  </SSIDConfig>");
            sb.AppendLine("  <connectionType>ESS</connectionType>");
            sb.AppendLine("  <connectionMode>auto</connectionMode>");
            sb.AppendLine("  <MSM>");
            sb.AppendLine("    <security>");
            sb.AppendLine("      <authEncryption>");
            sb.AppendLine("        <authentication>WPA2PSK</authentication>");
            sb.AppendLine("        <encryption>AES</encryption>");
            sb.AppendLine("        <useOneX>false</useOneX>");
            sb.AppendLine("      </authEncryption>");
            sb.AppendLine("      <sharedKey>");
            sb.AppendLine("        <keyType>passPhrase</keyType>");
            sb.AppendLine("        <protected>false</protected>");
            sb.AppendLine("        <keyMaterial>" + passEsc + "</keyMaterial>");
            sb.AppendLine("      </sharedKey>");
            sb.AppendLine("    </security>");
            sb.AppendLine("  </MSM>");
            sb.AppendLine("</WLANProfile>");
            return sb.ToString();
        }

        private static string ConverterParaHex(string texto)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(texto ?? "");
            StringBuilder sb = new StringBuilder(bytes.Length * 2);
            for (int i = 0; i < bytes.Length; i++)
                sb.Append(bytes[i].ToString("X2"));
            return sb.ToString();
        }

        private static string EscaparArg(string s)
        {
            return (s ?? "").Replace("\"", "");
        }

        private static string ExecutarNetsh(string argumentos, int timeoutMs)
        {
            int code;
            return ExecutarNetsh(argumentos, timeoutMs, out code);
        }

        private static string ExecutarNetsh(string argumentos, int timeoutMs, out int exitCode)
        {
            exitCode = -1;
            try
            {
                Encoding oemEnc;
                try { oemEnc = Encoding.GetEncoding(CultureInfo.CurrentCulture.TextInfo.OEMCodePage); }
                catch { oemEnc = Encoding.UTF8; }

                ProcessStartInfo psi = new ProcessStartInfo("netsh.exe", argumentos);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = oemEnc;
                psi.StandardErrorEncoding = oemEnc;
                psi.WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Windows);

                StringBuilder sbOut = new StringBuilder();
                object sync = new object();
                using (Process p = Process.Start(psi))
                {
                    if (p == null) return "";
                    p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) { lock (sync) { sbOut.AppendLine(e.Data); } }
                    };
                    p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        // Consome stderr assincronamente para eliminar risco de deadlock no buffer de pipe
                    };
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();

                    if (!p.WaitForExit(timeoutMs))
                    {
                        try { p.Kill(); } catch { }
                        try { p.CancelOutputRead(); } catch { }
                        try { p.CancelErrorRead(); } catch { }
                        lock (sync) { return sbOut.ToString(); }
                    }
                    p.WaitForExit();
                    exitCode = p.ExitCode;
                    lock (sync) { return sbOut.ToString(); }
                }
            }
            catch
            {
                return "";
            }
        }
    }
}
