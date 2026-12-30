using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32.SafeHandles;

namespace Kansai
{
    public static class HardwareService
    {
        private const uint GENERIC_READ = 0x80000000;
        private const uint GENERIC_WRITE = 0x40000000;
        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint OPEN_EXISTING = 3;
        private const uint FSCTL_LOCK_VOLUME = 0x00090018;
        private const uint FSCTL_DISMOUNT_VOLUME = 0x00090020;
        private const uint IOCTL_STORAGE_MEDIA_REMOVAL = 0x002D4804;
        private const uint IOCTL_STORAGE_EJECT_MEDIA = 0x002D4808;

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern SafeFileHandle CreateFile(
            string lpFileName,
            uint dwDesiredAccess,
            uint dwShareMode,
            IntPtr lpSecurityAttributes,
            uint dwCreationDisposition,
            uint dwFlagsAndAttributes,
            IntPtr hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool FlushFileBuffers(SafeFileHandle hFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(
            SafeFileHandle hDevice,
            uint dwIoControlCode,
            byte[] lpInBuffer,
            int nInBufferSize,
            IntPtr lpOutBuffer,
            int nOutBufferSize,
            out uint lpBytesReturned,
            IntPtr lpOverlapped);
        private static readonly HashSet<string> SeriaisInvalidos = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "",
            "TO BE FILLED BY O.E.M.",
            "DEFAULT STRING",
            "NONE",
            "N/A",
            "NOT APPLICABLE",
            "SYSTEM SERIAL NUMBER",
            "0",
            "S/N",
            "NAO_IDENTIFICADO"
        };

        public static bool SerialEhValido(string valor)
        {
            if (string.IsNullOrWhiteSpace(valor)) return false;
            return !SeriaisInvalidos.Contains(valor.Trim());
        }

        public static EquipamentoInfo ColetarInfo(string pastaBase, int timeoutSegundos)
        {
            EquipamentoInfo info = new EquipamentoInfo();
            info.Hostname = (Environment.MachineName ?? "").Trim();

            string desktop = ObterPastaDesktop();
            info.UnidadeSistema = ObterLetraUnidade(desktop);
            info.EspacoLivreMb = ObterEspacoLivreMb(info.UnidadeSistema);
            info.UnidadePendrive = ObterUnidadePendrive(pastaBase);

            bool timedOutSerial = false;
            bool timedOutDisco = false;
            string serial = "";
            string arm = "NAO_IDENTIFICADO";
            string modBruto = "";
            string prodVer = "";
            string placaMae = "";
            int saudeBat = -1;
            bool discoAlerta = false;
            string detalheDisco = "";
            TopologiaArmazenamento topo = new TopologiaArmazenamento();

            // Coleta Serial Number, Armazenamento (+ topologia SSD/eMMC), Modelo e Saude Bateria/Disco em PARALELO com prazo unico
            object syncRes = new object();
            CountdownEvent cde = new CountdownEvent(4);
            int finalizado = 0;

            Thread tSerial = new Thread(delegate()
            {
                try
                {
                    bool toS;
                    string s = ConsultarSerialComTimeout(timeoutSegundos, out toS);
                    lock (syncRes) { serial = s; timedOutSerial = toS; }
                }
                catch { }
                finally { try { if (Interlocked.CompareExchange(ref finalizado, 0, 0) == 0) cde.Signal(); } catch { } }
            });
            tSerial.IsBackground = true;

            Thread tDisco = new Thread(delegate()
            {
                try
                {
                    bool toD;
                    TopologiaArmazenamento tp;
                    string a = ConsultarArmazenamentoComTimeout(timeoutSegundos, info.UnidadeSistema, out toD, out tp);
                    lock (syncRes) { arm = a; timedOutDisco = toD; topo = tp; }
                }
                catch { }
                finally { try { if (Interlocked.CompareExchange(ref finalizado, 0, 0) == 0) cde.Signal(); } catch { } }
            });
            tDisco.IsBackground = true;

            Thread tModelo = new Thread(delegate()
            {
                try
                {
                    string m, pv, pm;
                    ConsultarModeloBruto(out m, out pv, out pm);
                    lock (syncRes) { modBruto = m; prodVer = pv; placaMae = pm; }
                }
                catch { }
                finally { try { if (Interlocked.CompareExchange(ref finalizado, 0, 0) == 0) cde.Signal(); } catch { } }
            });
            tModelo.IsBackground = true;

            Thread tSaude = new Thread(delegate()
            {
                try
                {
                    int bat; bool dAl; string dDet;
                    ConsultarSaudeBateriaEDisco(out bat, out dAl, out dDet);
                    lock (syncRes) { saudeBat = bat; discoAlerta = dAl; detalheDisco = dDet; }
                }
                catch { }
                finally { try { if (Interlocked.CompareExchange(ref finalizado, 0, 0) == 0) cde.Signal(); } catch { } }
            });
            tSaude.IsBackground = true;

            tSerial.Start();
            tDisco.Start();
            tModelo.Start();
            tSaude.Start();

            int esperaMs = (timeoutSegundos * 1000) + 500;
            bool todosConcluiram = cde.Wait(esperaMs);
            Interlocked.Exchange(ref finalizado, 1);
            if (todosConcluiram)
            {
                try { cde.Dispose(); } catch { }
            }

            lock (syncRes)
            {
                info.SerialNumber = serial;
                info.WmiTravado = timedOutSerial || timedOutDisco;
                if (string.IsNullOrEmpty(arm) || arm == "NAO_IDENTIFICADO")
                {
                    arm = ObterArmazenamentoViaDriveInfo();
                }
                info.Armazenamento = arm;
                info.Modelo = NormalizarModeloOficial(modBruto, prodVer, placaMae, arm, serial);
                if (topo != null)
                {
                    info.TemSsdEEmmc = topo.TemSsdEEmmc;
                    info.BootNoEmmcComSsd = topo.BootNoEmmcComSsd;
                    info.BootNoSsdComEmmc = topo.BootNoSsdComEmmc;
                    info.IndiceDiscoSsd = topo.IndiceDiscoSsd;
                    info.IndiceDiscoEmmc = topo.IndiceDiscoEmmc;
                    info.TamanhoSsdGb = topo.TamanhoSsdGb;
                    info.TamanhoEmmcGb = topo.TamanhoEmmcGb;
                    info.SsdTemParticaoBootEfi = topo.SsdTemParticaoBootEfi;
                    info.EmmcTemParticaoBootEfi = topo.EmmcTemParticaoBootEfi;
                }
                info.SaudeBateriaPct = saudeBat;
                info.DiscoComAlertaSaude = discoAlerta;
                info.DetalheSaudeDisco = detalheDisco ?? "";
            }

            try
            {
                int desvioMin;
                DateTime? refUtc;
                if (UpdateService.VerificarDesvioRelogio(out desvioMin, out refUtc))
                {
                    info.RelogioDesatualizado = true;
                    info.DesvioRelogioMinutos = desvioMin;
                }
            }
            catch { }

            return info;
        }

        private static void ConsultarSaudeBateriaEDisco(out int saudeBateriaPct, out bool discoAlerta, out string detalheDisco)
        {
            saudeBateriaPct = -1;
            discoAlerta = false;
            detalheDisco = "";

            // 1) Bateria (root\WMI: BatteryStaticData / BatteryFullChargedCapacity) — fallback silencioso em desktops
            try
            {
                double designed = 0;
                double full = 0;
                ManagementScope scope = new ManagementScope(@"\\.\root\WMI");
                using (ManagementObjectSearcher s1 = new ManagementObjectSearcher(scope, new ObjectQuery("SELECT DesignedCapacity FROM BatteryStaticData")))
                using (ManagementObjectCollection c1 = s1.Get())
                {
                    foreach (ManagementObject o in c1)
                    {
                        using (o)
                        {
                            if (o["DesignedCapacity"] != null)
                            {
                                double v = Convert.ToDouble(o["DesignedCapacity"]);
                                if (v > designed) designed = v;
                            }
                        }
                    }
                }
                if (designed > 0)
                {
                    using (ManagementObjectSearcher s2 = new ManagementObjectSearcher(scope, new ObjectQuery("SELECT FullChargedCapacity FROM BatteryFullChargedCapacity")))
                    using (ManagementObjectCollection c2 = s2.Get())
                    {
                        foreach (ManagementObject o in c2)
                        {
                            using (o)
                            {
                                if (o["FullChargedCapacity"] != null)
                                {
                                    double v = Convert.ToDouble(o["FullChargedCapacity"]);
                                    if (v > full) full = v;
                                }
                            }
                        }
                    }
                    if (full > 0)
                    {
                        int pct = (int)Math.Round((full * 100.0) / designed);
                        saudeBateriaPct = Math.Max(0, Math.Min(100, pct));
                    }
                }
            }
            catch { }

            // 2) Saude basica do disco via Win32_DiskDrive.Status (nao exige admin)
            try
            {
                using (ManagementObjectSearcher sd = new ManagementObjectSearcher("SELECT InterfaceType, MediaType, Model, Status FROM Win32_DiskDrive"))
                using (ManagementObjectCollection col = sd.Get())
                {
                    foreach (ManagementObject o in col)
                    {
                        using (o)
                        {
                            string iface = (Convert.ToString(o["InterfaceType"]) ?? "").Trim().ToUpperInvariant();
                            string media = (Convert.ToString(o["MediaType"]) ?? "").Trim().ToUpperInvariant();
                            if (iface == "USB" || media.Contains("REMOVABLE") || media.Contains("EXTERNAL")) continue;
                            string st = (Convert.ToString(o["Status"]) ?? "").Trim();
                            if (!string.IsNullOrEmpty(st) && !string.Equals(st, "OK", StringComparison.OrdinalIgnoreCase))
                            {
                                discoAlerta = true;
                                detalheDisco = string.Format("{0} ({1})", (Convert.ToString(o["Model"]) ?? "Disco").Trim(), st);
                                break;
                            }
                        }
                    }
                }
            }
            catch { }
        }

        public static string ObterPastaDesktop()
        {
            string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            if (string.IsNullOrWhiteSpace(desktop))
            {
                string prof = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                desktop = Path.Combine(prof, "Desktop");
            }
            return desktop;
        }

        public static string ObterLetraUnidade(string caminho)
        {
            if (!string.IsNullOrEmpty(caminho) && caminho.Length >= 2 && caminho[1] == ':' && char.IsLetter(caminho[0]))
            {
                return char.ToUpperInvariant(caminho[0]).ToString();
            }
            return "C";
        }

        public static double ObterEspacoLivreMb(string letraUnidade)
        {
            try
            {
                string letra = string.IsNullOrWhiteSpace(letraUnidade) ? "C" : letraUnidade.Trim().TrimEnd(':', '\\').ToUpperInvariant();
                DriveInfo di = new DriveInfo(letra + ":\\");
                if (di.IsReady)
                {
                    return Math.Round(di.AvailableFreeSpace / (1024.0 * 1024.0), 1);
                }
            }
            catch { }
            return -1;
        }

        public static string ObterUnidadePendrive(string pastaBase)
        {
            try
            {
                if (string.IsNullOrEmpty(pastaBase) || pastaBase.Length < 2 || pastaBase[1] != ':' || !char.IsLetter(pastaBase[0]))
                    return "";
                string unidade = char.ToUpperInvariant(pastaBase[0]) + ":";
                DriveInfo di = new DriveInfo(unidade + "\\");
                if (di.DriveType == DriveType.Removable)
                    return unidade;
            }
            catch { }
            return "";
        }

        private static void LiberarCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try { Marshal.FinalReleaseComObject(obj); } catch { }
            }
        }

        public static int FecharJanelasExplorerNaUnidade(string unidade)
        {
            int fechadas = 0;
            if (string.IsNullOrWhiteSpace(unidade)) return 0;
            string drive = unidade.Trim().TrimEnd('\\').ToUpperInvariant();
            if (drive.Length < 2 || drive[1] != ':') return 0;
            string prefixoUrl = "file:///" + drive.ToLowerInvariant();

            object shell = null;
            object windows = null;
            List<object> paraFechar = new List<object>();
            List<object> todosWin = new List<object>();
            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null) return 0;
                shell = Activator.CreateInstance(shellType);
                windows = shellType.InvokeMember("Windows", System.Reflection.BindingFlags.InvokeMethod, null, shell, null);
                if (windows == null) return 0;

                int count = Convert.ToInt32(windows.GetType().InvokeMember("Count", System.Reflection.BindingFlags.GetProperty, null, windows, null));

                for (int i = 0; i < count; i++)
                {
                    try
                    {
                        object win = windows.GetType().InvokeMember("Item", System.Reflection.BindingFlags.InvokeMethod, null, windows, new object[] { i });
                        if (win == null) continue;
                        todosWin.Add(win);
                        string locUrl = Convert.ToString(win.GetType().InvokeMember("LocationURL", System.Reflection.BindingFlags.GetProperty, null, win, null)) ?? "";
                        if (string.IsNullOrWhiteSpace(locUrl)) continue;
                        string dec = Uri.UnescapeDataString(locUrl).Trim().ToLowerInvariant();
                        if (dec.StartsWith(prefixoUrl, StringComparison.OrdinalIgnoreCase))
                        {
                            paraFechar.Add(win);
                        }
                    }
                    catch { }
                }

                for (int i = 0; i < paraFechar.Count; i++)
                {
                    try
                    {
                        paraFechar[i].GetType().InvokeMember("Quit", System.Reflection.BindingFlags.InvokeMethod, null, paraFechar[i], null);
                        fechadas++;
                    }
                    catch { }
                }

                if (fechadas > 0) Thread.Sleep(280);
            }
            catch { }
            finally
            {
                for (int i = 0; i < todosWin.Count; i++) LiberarCom(todosWin[i]);
                LiberarCom(windows);
                LiberarCom(shell);
            }

            return fechadas;
        }

        public static bool TentarEjetarPendrive(string unidade)
        {
            return TentarEjetarPendrive(unidade, false);
        }

        public static bool TentarEjetarPendrive(string unidade, bool forcar)
        {
            if (string.IsNullOrWhiteSpace(unidade)) return true;
            string drive = unidade.Trim().TrimEnd('\\').ToUpperInvariant();
            if (!Directory.Exists(drive + "\\")) return true;

            // 1) Fecha apenas janelas do Explorer abertas na letra do pendrive (maior causa de "em uso")
            FecharJanelasExplorerNaUnidade(drive);

            // 2) Tenta ejecao educada via Shell.Application
            if (!forcar)
            {
                if (ExecutarShellEject(drive))
                    return true;
            }

            // 3) Ejecao nativa Win32 (Flush + Lock + Dismount + Eject Media) — segura, sem corromper CSV
            EjetarVolumeWin32(drive, forcar);
            if (!Directory.Exists(drive + "\\")) return true;

            // 4) Um ultimo Shell Eject para limpar o icone da bandeja do Windows
            ExecutarShellEject(drive);
            return !Directory.Exists(drive + "\\");
        }

        private static bool ExecutarShellEject(string drive)
        {
            object shell = null;
            object ns = null;
            object item = null;
            try
            {
                if (!Directory.Exists(drive + "\\")) return true;
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null) return false;
                shell = Activator.CreateInstance(shellType);
                ns = shellType.InvokeMember("NameSpace", System.Reflection.BindingFlags.InvokeMethod, null, shell, new object[] { 17 });
                if (ns == null) return false;
                item = ns.GetType().InvokeMember("ParseName", System.Reflection.BindingFlags.InvokeMethod, null, ns, new object[] { drive });
                if (item == null) return true;
                item.GetType().InvokeMember("InvokeVerb", System.Reflection.BindingFlags.InvokeMethod, null, item, new object[] { "Eject" });
                Thread.Sleep(250);
                return !Directory.Exists(drive + "\\");
            }
            catch
            {
                return !Directory.Exists(drive + "\\");
            }
            finally
            {
                LiberarCom(item);
                LiberarCom(ns);
                LiberarCom(shell);
            }
        }

        private static bool EjetarVolumeWin32(string drive, bool forcarDismount)
        {
            try
            {
                string devicePath = @"\\.\" + drive;
                using (SafeFileHandle hVol = CreateFile(devicePath, GENERIC_READ | GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_WRITE, IntPtr.Zero, OPEN_EXISTING, 0, IntPtr.Zero))
                {
                    if (hVol == null || hVol.IsInvalid)
                        return false;

                    // Garante que todos os dados em buffer foram gravados no pendrive antes de desmontar
                    try { FlushFileBuffers(hVol); } catch { }

                    uint bytesRet;
                    bool travado = false;
                    for (int t = 0; t < 3; t++)
                    {
                        if (DeviceIoControl(hVol, FSCTL_LOCK_VOLUME, null, 0, IntPtr.Zero, 0, out bytesRet, IntPtr.Zero))
                        {
                            travado = true;
                            break;
                        }
                        Thread.Sleep(180);
                    }

                    if (!travado && !forcarDismount)
                        return false;

                    bool dismountOk = DeviceIoControl(hVol, FSCTL_DISMOUNT_VOLUME, null, 0, IntPtr.Zero, 0, out bytesRet, IntPtr.Zero);

                    byte[] preventOff = new byte[] { 0 };
                    DeviceIoControl(hVol, IOCTL_STORAGE_MEDIA_REMOVAL, preventOff, preventOff.Length, IntPtr.Zero, 0, out bytesRet, IntPtr.Zero);
                    bool ejectOk = DeviceIoControl(hVol, IOCTL_STORAGE_EJECT_MEDIA, null, 0, IntPtr.Zero, 0, out bytesRet, IntPtr.Zero);
                    return dismountOk || ejectOk;
                }
            }
            catch
            {
                return false;
            }
        }

        public static int ConverterTamanhoComercialGb(double bytes)
        {
            double gbDecimal = bytes / 1e9;
            int[] padroes = new int[] { 16, 32, 64, 120, 128, 240, 250, 256, 480, 500, 512, 1000, 1024, 2000 };
            int melhor = 0;
            double menorDif = double.MaxValue;
            for (int i = 0; i < padroes.Length; i++)
            {
                double dif = Math.Abs(gbDecimal - padroes[i]);
                if (dif < menorDif)
                {
                    menorDif = dif;
                    melhor = padroes[i];
                }
            }
            if (melhor > 0 && (menorDif / melhor) <= 0.15)
                return melhor;
            return Math.Max(1, (int)Math.Round(gbDecimal));
        }

        public static string ObterArmazenamentoViaDriveInfo()
        {
            try
            {
                long maior = 0;
                DriveInfo[] drives = DriveInfo.GetDrives();
                for (int i = 0; i < drives.Length; i++)
                {
                    try
                    {
                        if (drives[i].DriveType == DriveType.Fixed && drives[i].IsReady && drives[i].TotalSize > maior)
                            maior = drives[i].TotalSize;
                    }
                    catch { }
                }
                if (maior > 0)
                {
                    return ConverterTamanhoComercialGb(maior) + "GB";
                }
            }
            catch { }
            return "NAO_IDENTIFICADO";
        }

        private static string ConsultarSerialComTimeout(int timeoutSegundos, out bool timedOut)
        {
            string resultado = "";
            ManualResetEvent done = new ManualResetEvent(false);

            Thread t = new Thread(delegate()
            {
                try
                {
                    string bios = LerWmiPropriedadeUnica("SELECT SerialNumber FROM Win32_BIOS", "SerialNumber");
                    if (SerialEhValido(bios))
                    {
                        resultado = bios.Trim();
                        return;
                    }
                    string prod = LerWmiPropriedadeUnica("SELECT IdentifyingNumber FROM Win32_ComputerSystemProduct", "IdentifyingNumber");
                    if (SerialEhValido(prod))
                    {
                        resultado = prod.Trim();
                        return;
                    }
                    if (!string.IsNullOrWhiteSpace(bios)) resultado = bios.Trim();
                    else if (!string.IsNullOrWhiteSpace(prod)) resultado = prod.Trim();
                }
                catch { }
                finally
                {
                    try { done.Set(); } catch { }
                }
            });
            t.IsBackground = true;
            t.Start();

            if (done.WaitOne(timeoutSegundos * 1000))
            {
                timedOut = false;
                done.Close();
                return resultado;
            }
            else
            {
                timedOut = true;
                return "";
            }
        }

        public class TopologiaArmazenamento
        {
            public bool TemSsdEEmmc { get; set; }
            public bool BootNoEmmcComSsd { get; set; }
            public bool BootNoSsdComEmmc { get; set; }
            public int IndiceDiscoOs { get; set; }
            public int IndiceDiscoSsd { get; set; }
            public int IndiceDiscoEmmc { get; set; }
            public int TamanhoSsdGb { get; set; }
            public int TamanhoEmmcGb { get; set; }
            public bool SsdTemParticaoBootEfi { get; set; }
            public bool EmmcTemParticaoBootEfi { get; set; }

            public TopologiaArmazenamento()
            {
                IndiceDiscoOs = -1;
                IndiceDiscoSsd = -1;
                IndiceDiscoEmmc = -1;
            }
        }

        public static int ObterIndiceDiscoDaUnidade(string letraUnidade)
        {
            try
            {
                string letra = string.IsNullOrWhiteSpace(letraUnidade) ? "C" : letraUnidade.Trim().TrimEnd(':', '\\').ToUpperInvariant();
                string q = "ASSOCIATORS OF {Win32_LogicalDisk.DeviceID='" + letra + ":'} WHERE AssocClass=Win32_LogicalDiskToPartition";
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(q))
                using (ManagementObjectCollection col = searcher.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            if (obj["DiskIndex"] != null)
                                return Convert.ToInt32(obj["DiskIndex"]);
                        }
                    }
                }
            }
            catch { }
            return -1;
        }

        private static Dictionary<int, int[]> ConsultarStorageMsft()
        {
            // Retorna mapa DiskIndex -> [BusType, MediaType] (BusType 12=SD, 13=MMC; MediaType 3=HDD, 4=SSD)
            Dictionary<int, int[]> mapa = new Dictionary<int, int[]>();
            try
            {
                ManagementScope scope = new ManagementScope(@"\\.\root\Microsoft\Windows\Storage");
                ObjectQuery query = new ObjectQuery("SELECT DeviceId, BusType, MediaType FROM MSFT_PhysicalDisk");
                using (ManagementObjectSearcher s = new ManagementObjectSearcher(scope, query))
                using (ManagementObjectCollection col = s.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            int id;
                            if (int.TryParse(Convert.ToString(obj["DeviceId"]), out id))
                            {
                                int bus = 0, media = 0;
                                try { if (obj["BusType"] != null) bus = Convert.ToInt32(obj["BusType"]); } catch { }
                                try { if (obj["MediaType"] != null) media = Convert.ToInt32(obj["MediaType"]); } catch { }
                                mapa[id] = new int[] { bus, media };
                            }
                        }
                    }
                }
            }
            catch { }
            return mapa;
        }

        private static bool EhDiscoEmmcReal(int idx, int gb, string pnp, string model, Dictionary<int, int[]> msftInfo)
        {
            if (msftInfo != null && msftInfo.ContainsKey(idx))
            {
                int bus = msftInfo[idx][0];
                int media = msftInfo[idx][1];
                // BusType 12 (SD) ou 13 (MMC) eh autoritativo do Windows Storage!
                if (bus == 12 || bus == 13) return true;
                // SATA (11), NVMe (17), SAS (10), RAID (8) nunca sao eMMC mesmo com 32/64 GB!
                if (bus == 11 || bus == 17 || bus == 10 || bus == 8) return false;
                if (media == 3) return false; // HDD mecanico
            }
            if (Regex.IsMatch(pnp, "MMC|EMMC")) return true;
            if (Regex.IsMatch(model, "EMMC|MMC|DF40|DA40|BGND|HBG4|SCA32G|SCA64G|R1J5|MBG4|CGND|BJTD|AJTD|S4064|S4032|DJNB|CJNB")) return true;
            if (pnp.StartsWith("SD\\") && gb <= 64) return true;
            return false;
        }

        public static int ObterIndiceDiscoSistemaBootAtivo()
        {
            // Consulta MSFT_Partition (IsSystem=True) no namespace Storage — identifica o disco REAL da particao EFI/System ativa!
            try
            {
                ManagementScope scope = new ManagementScope(@"\\.\root\Microsoft\Windows\Storage");
                ObjectQuery q = new ObjectQuery("SELECT DiskNumber, IsSystem, IsBoot FROM MSFT_Partition WHERE IsSystem=True");
                using (ManagementObjectSearcher s = new ManagementObjectSearcher(scope, q))
                using (ManagementObjectCollection col = s.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            if (obj["DiskNumber"] != null)
                                return Convert.ToInt32(obj["DiskNumber"]);
                        }
                    }
                }
            }
            catch { }
            return -1;
        }

        public static bool DiscoTemParticaoBootOuEfi(int diskIndex)
        {
            if (diskIndex < 0) return false;
            int discoBootAtivo = ObterIndiceDiscoSistemaBootAtivo();
            if (discoBootAtivo >= 0)
            {
                // Confirmacao autoritativa do firmware/Windows: so retorna true se ESTE disco hospeda a particao System/EFI ativa!
                return discoBootAtivo == diskIndex;
            }
            try
            {
                string q = "SELECT Type, BootPartition FROM Win32_DiskPartition WHERE DiskIndex=" + diskIndex;
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(q))
                using (ManagementObjectCollection col = searcher.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            string tipo = (Convert.ToString(obj["Type"]) ?? "").Trim().ToUpperInvariant();
                            bool bootPart = false;
                            try { if (obj["BootPartition"] != null) bootPart = Convert.ToBoolean(obj["BootPartition"]); } catch { }
                            if (tipo.Contains("SYSTEM") || tipo.Contains("EFI") || bootPart)
                                return true;
                        }
                    }
                }
            }
            catch { }
            return false;
        }

        public static TopologiaArmazenamento AvaliarTopologiaDiscos(
            int osDiskIndex,
            int ssdDiskIndex,
            int ssdGb,
            int emmcDiskIndex,
            int emmcGb,
            bool ssdTemBootEfi,
            bool emmcTemBootEfi)
        {
            TopologiaArmazenamento t = new TopologiaArmazenamento();
            t.IndiceDiscoOs = osDiskIndex;
            t.IndiceDiscoSsd = ssdDiskIndex;
            t.TamanhoSsdGb = ssdGb;
            t.IndiceDiscoEmmc = emmcDiskIndex;
            t.TamanhoEmmcGb = emmcGb;
            t.SsdTemParticaoBootEfi = ssdTemBootEfi;
            t.EmmcTemParticaoBootEfi = emmcTemBootEfi;

            if (ssdDiskIndex >= 0 && emmcDiskIndex >= 0 && ssdDiskIndex != emmcDiskIndex)
            {
                t.TemSsdEEmmc = true;
                if (osDiskIndex == emmcDiskIndex)
                    t.BootNoEmmcComSsd = true;
                else if (osDiskIndex == ssdDiskIndex)
                    t.BootNoSsdComEmmc = true;
            }
            return t;
        }

        public static bool VerificarSeEmmcPrecisaLimpeza(int emmcDiskIndex, out string motivo)
        {
            motivo = "";
            if (emmcDiskIndex < 0) return false;

            try
            {
                int qtdParticoes = 0;
                List<string> letras = new List<string>();

                using (ManagementObjectSearcher sp = new ManagementObjectSearcher("SELECT DeviceID, Type FROM Win32_DiskPartition WHERE DiskIndex=" + emmcDiskIndex))
                using (ManagementObjectCollection parts = sp.Get())
                {
                    foreach (ManagementObject part in parts)
                    {
                        using (part)
                        {
                            qtdParticoes++;
                            string tipo = (Convert.ToString(part["Type"]) ?? "").Trim().ToUpperInvariant();
                            if (tipo.Contains("SYSTEM") || tipo.Contains("EFI") || tipo.Contains("RECOVERY"))
                            {
                                motivo = "possui partição de sistema/EFI/recuperação antiga";
                                return true;
                            }
                            string devId = Convert.ToString(part["DeviceID"]) ?? "";
                            if (!string.IsNullOrEmpty(devId))
                            {
                                try
                                {
                                    string qLd = "ASSOCIATORS OF {Win32_DiskPartition.DeviceID='" + devId.Replace("'", "\\'") + "'} WHERE AssocClass=Win32_LogicalDiskToPartition";
                                    using (ManagementObjectSearcher sld = new ManagementObjectSearcher(qLd))
                                    using (ManagementObjectCollection lds = sld.Get())
                                    {
                                        foreach (ManagementObject ld in lds)
                                        {
                                            using (ld)
                                            {
                                                string d = (Convert.ToString(ld["DeviceID"]) ?? "").Trim();
                                                if (!string.IsNullOrEmpty(d)) letras.Add(d);
                                            }
                                        }
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                }

                if (qtdParticoes == 0)
                {
                    motivo = "disco sem partição formatada";
                    return true;
                }
                if (qtdParticoes > 1)
                {
                    motivo = "possui " + qtdParticoes + " partições";
                    return true;
                }
                if (letras.Count == 0)
                {
                    motivo = "partição oculta sem letra atribuída";
                    return true;
                }

                for (int i = 0; i < letras.Count; i++)
                {
                    string raiz = letras[i] + "\\";
                    if (!Directory.Exists(raiz))
                    {
                        motivo = "partição RAW ou não formatada em " + letras[i];
                        return true;
                    }
                    try
                    {
                        DriveInfo diEmmc = new DriveInfo(raiz);
                        if (!diEmmc.IsReady || !string.Equals(diEmmc.DriveFormat, "NTFS", StringComparison.OrdinalIgnoreCase))
                        {
                            motivo = "sistema de arquivos não-NTFS em " + letras[i];
                            return true;
                        }
                        string[] entradas = Directory.GetFileSystemEntries(raiz);
                        int itensReais = 0;
                        for (int j = 0; j < entradas.Length; j++)
                        {
                            string nome = Path.GetFileName(entradas[j]);
                            if (string.Equals(nome, "System Volume Information", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(nome, "$RECYCLE.BIN", StringComparison.OrdinalIgnoreCase))
                                continue;
                            itensReais++;
                        }
                        if (itensReais > 0)
                        {
                            motivo = "contém " + itensReais + " arquivo(s)/pasta(s) em " + letras[i];
                            return true;
                        }
                    }
                    catch
                    {
                        motivo = "conteúdo protegido/não acessível em " + letras[i];
                        return true;
                    }
                }

                motivo = "já está limpo e vazio (" + letras[0] + ")";
                return false;
            }
            catch
            {
                motivo = "erro ao inspecionar partições";
                return false;
            }
        }

        public static bool ValidarDiscoEmmcSeguroParaLimpeza(int emmcDiskIndex, out int tamanhoGb)
        {
            tamanhoGb = 0;
            if (emmcDiskIndex < 0) return false;
            try
            {
                Dictionary<int, int[]> msftInfo = ConsultarStorageMsft();
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT Index, InterfaceType, MediaType, PNPDeviceID, Model, Size FROM Win32_DiskDrive WHERE Index=" + emmcDiskIndex))
                using (ManagementObjectCollection col = searcher.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            string iface = (Convert.ToString(obj["InterfaceType"]) ?? "").Trim().ToUpperInvariant();
                            string media = (Convert.ToString(obj["MediaType"]) ?? "").Trim().ToUpperInvariant();
                            string pnp = (Convert.ToString(obj["PNPDeviceID"]) ?? "").Trim().ToUpperInvariant();
                            string model = (Convert.ToString(obj["Model"]) ?? "").Trim().ToUpperInvariant();
                            double sizeBytes = 0;
                            try { sizeBytes = Convert.ToDouble(obj["Size"]); } catch { sizeBytes = 0; }

                            if (sizeBytes <= 0) return false;
                            if (iface == "USB") return false;
                            if (media.Contains("REMOVABLE") || media.Contains("EXTERNAL")) return false;
                            if (pnp.StartsWith("USBSTOR\\") || pnp.StartsWith("UASP\\")) return false;

                            int gb = ConverterTamanhoComercialGb(sizeBytes);
                            tamanhoGb = gb;
                            return EhDiscoEmmcReal(emmcDiskIndex, gb, pnp, model, msftInfo) && gb <= 64;
                        }
                    }
                }
            }
            catch { }
            return false;
        }

        private static string ConsultarArmazenamentoComTimeout(int timeoutSegundos, string letraOs, out bool timedOut, out TopologiaArmazenamento topologia)
        {
            string resultado = "NAO_IDENTIFICADO";
            TopologiaArmazenamento topoLocal = new TopologiaArmazenamento();
            ManualResetEvent done = new ManualResetEvent(false);
            int timedOutFlag = 0;

            Thread t = new Thread(delegate()
            {
                try
                {
                    Dictionary<int, int[]> msftInfo = ConsultarStorageMsft();
                    List<int> ssds = new List<int>();
                    List<int> emmcs = new List<int>();
                    List<int> hdds = new List<int>();
                    List<int> outros = new List<int>();
                    int melhorSsdIdx = -1;
                    int melhorSsdGb = 0;
                    int melhorEmmcIdx = -1;
                    int melhorEmmcGb = 0;

                    using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT Index, InterfaceType, MediaType, PNPDeviceID, Model, Size FROM Win32_DiskDrive"))
                    using (ManagementObjectCollection col = searcher.Get())
                    {
                        foreach (ManagementObject obj in col)
                        {
                            using (obj)
                            {
                                int idx = -1;
                                try { if (obj["Index"] != null) idx = Convert.ToInt32(obj["Index"]); } catch { idx = -1; }
                                string iface = (Convert.ToString(obj["InterfaceType"]) ?? "").Trim().ToUpperInvariant();
                                string media = (Convert.ToString(obj["MediaType"]) ?? "").Trim().ToUpperInvariant();
                                string pnp = (Convert.ToString(obj["PNPDeviceID"]) ?? "").Trim().ToUpperInvariant();
                                string model = (Convert.ToString(obj["Model"]) ?? "").Trim().ToUpperInvariant();
                                double sizeBytes = 0;
                                try { sizeBytes = Convert.ToDouble(obj["Size"]); } catch { sizeBytes = 0; }

                                if (sizeBytes <= 0) continue;
                                if (iface == "USB") continue;
                                if (media.Contains("REMOVABLE") || media.Contains("EXTERNAL")) continue;
                                if (pnp.StartsWith("USBSTOR\\") || pnp.StartsWith("UASP\\")) continue;

                                int gb = ConverterTamanhoComercialGb(sizeBytes);
                                if (EhDiscoEmmcReal(idx, gb, pnp, model, msftInfo))
                                {
                                    emmcs.Add(gb);
                                    if (gb >= melhorEmmcGb && idx >= 0)
                                    {
                                        melhorEmmcGb = gb;
                                        melhorEmmcIdx = idx;
                                    }
                                    continue;
                                }

                                int msftMedia = (msftInfo.ContainsKey(idx)) ? msftInfo[idx][1] : 0;
                                bool ehHdd = (msftMedia == 3);
                                bool ehSsd = (msftMedia == 4) || (!ehHdd && (Regex.IsMatch(model, "SSD|NVME|SOLID|M\\.2") || pnp.Contains("NVME") || (msftMedia == 0 && gb >= 120 && gb <= 256)));
                                if (ehSsd)
                                {
                                    ssds.Add(gb);
                                    if (gb >= melhorSsdGb && idx >= 0)
                                    {
                                        melhorSsdGb = gb;
                                        melhorSsdIdx = idx;
                                    }
                                }
                                else if (ehHdd)
                                {
                                    hdds.Add(gb);
                                }
                                else outros.Add(gb);
                            }
                        }
                    }

                    if (ssds.Count > 0)
                    {
                        ssds.Sort();
                        resultado = ssds[ssds.Count - 1] + "SSD";
                    }
                    else if (emmcs.Count > 0)
                    {
                        emmcs.Sort();
                        resultado = emmcs[emmcs.Count - 1] + "eMMC";
                    }
                    else if (hdds.Count > 0)
                    {
                        hdds.Sort();
                        resultado = hdds[hdds.Count - 1] + "HD";
                    }
                    else if (outros.Count > 0)
                    {
                        outros.Sort();
                        resultado = outros[outros.Count - 1] + "GB";
                    }

                    if (melhorSsdIdx >= 0 && melhorEmmcIdx >= 0 && melhorSsdIdx != melhorEmmcIdx)
                    {
                        int osIdx = ObterIndiceDiscoDaUnidade(letraOs);
                        bool ssdEfi = DiscoTemParticaoBootOuEfi(melhorSsdIdx);
                        bool emmcEfi = DiscoTemParticaoBootOuEfi(melhorEmmcIdx);
                        topoLocal = AvaliarTopologiaDiscos(osIdx, melhorSsdIdx, melhorSsdGb, melhorEmmcIdx, melhorEmmcGb, ssdEfi, emmcEfi);
                    }
                }
                catch { }
                finally
                {
                    try { done.Set(); } catch { }
                    if (Interlocked.CompareExchange(ref timedOutFlag, 0, 0) == 1)
                    {
                        try { done.Close(); } catch { }
                    }
                }
            });
            t.IsBackground = true;
            t.Start();

            if (done.WaitOne(timeoutSegundos * 1000))
            {
                timedOut = false;
                try { done.Close(); } catch { }
                topologia = topoLocal;
                return resultado;
            }
            else
            {
                Interlocked.Exchange(ref timedOutFlag, 1);
                timedOut = true;
                topologia = new TopologiaArmazenamento();
                return "NAO_IDENTIFICADO";
            }
        }

        private static string LerWmiPropriedadeUnica(string query, string prop)
        {
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(query))
            using (ManagementObjectCollection col = searcher.Get())
            {
                foreach (ManagementObject obj in col)
                {
                    using (obj)
                    {
                        object val = obj[prop];
                        if (val != null) return Convert.ToString(val) ?? "";
                    }
                }
            }
            return "";
        }

        private static void ConsultarModeloBruto(out string modeloCs, out string versaoProd, out string placaMae)
        {
            modeloCs = "";
            versaoProd = "";
            placaMae = "";
            try { modeloCs = LerWmiPropriedadeUnica("SELECT Model FROM Win32_ComputerSystem", "Model").Trim(); } catch { }
            try
            {
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT Version, Name FROM Win32_ComputerSystemProduct"))
                using (ManagementObjectCollection col = searcher.Get())
                {
                    foreach (ManagementObject obj in col)
                    {
                        using (obj)
                        {
                            string v = (Convert.ToString(obj["Version"]) ?? "").Trim();
                            string n = (Convert.ToString(obj["Name"]) ?? "").Trim();
                            versaoProd = (v + " " + n).Trim();
                            break;
                        }
                    }
                }
            }
            catch { }
            try { placaMae = LerWmiPropriedadeUnica("SELECT Product FROM Win32_BaseBoard", "Product").Trim(); } catch { }
        }

        public static string NormalizarModeloOficial(string modeloBruto, string versaoProduto, string placaMae, string armazenamento)
        {
            return NormalizarModeloOficial(modeloBruto, versaoProduto, placaMae, armazenamento, "");
        }

        public static readonly string[] ModelosOficiais = new string[]
        {
            "M11W PRO CL (64 GB)",
            "M11W PRO CL (128GB)",
            "N1110 (128 GB)",
            "N1110 (32 GB)",
            "N1210 (128 GB)",
            "D570",
            "ThinkCentre M75s",
            "ULTRABOOK UL150",
            "OUTRO"
        };

        public static string NormalizarModeloOficial(string modeloBruto, string versaoProduto, string placaMae, string armazenamento, string serialNumber)
        {
            string combinado = string.Format("{0} {1} {2}", modeloBruto ?? "", versaoProduto ?? "", placaMae ?? "").ToUpperInvariant();
            string arm = (armazenamento ?? "").ToUpperInvariant();
            string sn = (serialNumber ?? "").Trim().ToUpperInvariant();

            // 1) Multilaser M11W PRO CL (64 GB ou 128GB)
            if (Regex.IsMatch(combinado, @"\bM11W\b") || combinado.Contains("PC237"))
                return FormatarModeloM11W(arm);

            // 2) Familia Positivo N1110 / N1210 / etc. (com capacidade de armazenamento)
            Match mPosN = Regex.Match(combinado, @"\b(N\d{4})\b");
            if (mPosN.Success)
                return FormatarComCapacidade(mPosN.Groups[1].Value, arm, "128 GB");

            // 3) Lenovo ThinkCentre M75s (geralmente vem em Win32_ComputerSystemProduct.Version)
            if (combinado.Contains("M75S"))
                return "ThinkCentre M75s";

            // 4) Positivo D570
            if (Regex.IsMatch(combinado, @"\bD570\b"))
                return "D570";

            // 5) Familia Ultrabook UL150 / UL151 / UL152 / etc. (padrao dinamico para futuros modelos!)
            Match mUl = Regex.Match(combinado, @"\bUL(\d{2,4}[A-Z]?)\b");
            if (mUl.Success)
                return "ULTRABOOK UL" + mUl.Groups[1].Value;

            // 6) Fallback inteligente por prefixo de Serial Number (caso BIOS retorne "Default string")
            if (sn.StartsWith("1PC237"))
                return FormatarModeloM11W(arm);
            if (sn.StartsWith("4AJ1"))
                return FormatarComCapacidade("N1210", arm, "128 GB");
            if (sn.StartsWith("4AB"))
                return FormatarComCapacidade("N1110", arm, "128 GB");

            return "OUTRO";
        }

        private static string FormatarModeloM11W(string armUpper)
        {
            Match m = Regex.Match(armUpper ?? "", @"(\d{2,4})");
            if (m.Success)
            {
                int gb;
                if (int.TryParse(m.Groups[1].Value, out gb) && gb >= 120)
                    return "M11W PRO CL (128GB)";
            }
            return "M11W PRO CL (64 GB)";
        }

        private static string FormatarComCapacidade(string nomeBase, string armUpper, string padraoGb)
        {
            Match m = Regex.Match(armUpper ?? "", @"(\d{2,4})");
            if (m.Success) return nomeBase + " (" + m.Groups[1].Value + " GB)";
            return nomeBase + " (" + padraoGb + ")";
        }
    }
}
