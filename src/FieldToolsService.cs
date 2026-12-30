using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Management;
using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.ServiceProcess;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace Kansai
{
    public class OpcoesBackupSecretaria
    {
        public bool Desktop { get; set; }
        public bool Documentos { get; set; }
        public bool Downloads { get; set; }
        public bool Imagens { get; set; }
        public bool FavoritosNavegadores { get; set; }
        public bool Videos { get; set; }
        public bool Musicas { get; set; }
        public string PastaExtra { get; set; }
        public bool ModoIncremental { get; set; }
        public string PastaDestino { get; set; }

        public OpcoesBackupSecretaria()
        {
            Desktop = true;
            Documentos = true;
            Downloads = true;
            Imagens = true;
            FavoritosNavegadores = true;
            Videos = false;
            Musicas = false;
            PastaExtra = "";
            ModoIncremental = true;
            PastaDestino = "";
        }
    }

    public class ResultadoBackupSecretaria
    {
        public bool Cancelado { get; set; }
        public string PastaCriada { get; set; }
        public int Copiados { get; set; }
        public int PuladosSemAlteracao { get; set; }
        public int FalhasEmUso { get; set; }
        public long BytesCopiados { get; set; }
        public List<string> ArquivosComFalha { get; set; }

        public ResultadoBackupSecretaria()
        {
            PastaCriada = "";
            ArquivosComFalha = new List<string>();
        }
    }

    public class ImpressoraInfo
    {
        public string Nome { get; set; }
        public string Porta { get; set; }
        public string Status { get; set; }
        public bool Padrao { get; set; }

        public override string ToString()
        {
            return string.Format("{0}{1}  —  Porta: {2}  [{3}]",
                Padrao ? "★ " : "",
                Nome ?? "",
                string.IsNullOrEmpty(Porta) ? "-" : Porta,
                string.IsNullOrEmpty(Status) ? "OK" : Status);
        }
    }

    public class InfoSistemaWindows
    {
        public string Edicao { get; set; }
        public string VersaoBuild { get; set; }
        public string StatusAtivacao { get; set; }
        public string Uptime { get; set; }
        public string Hostname { get; set; }
        public string Usuario { get; set; }
    }

    public class ResultadoDiagnosticoRede
    {
        public bool TudoOk { get; set; }
        public string TipoConexao { get; set; }
        public string IpLocal { get; set; }
        public string Gateway { get; set; }
        public bool GatewayOk { get; set; }
        public bool InternetOk { get; set; }
        public bool DnsOk { get; set; }
        public bool HttpsSedOk { get; set; }
        public int PingInternetMs { get; set; }
        public string ResumoLeigo { get; set; }
        public string DetalhesTecnicos { get; set; }

        public ResultadoDiagnosticoRede()
        {
            TipoConexao = "Desconhecida";
            IpLocal = "-";
            Gateway = "-";
            PingInternetMs = -1;
            ResumoLeigo = "";
            DetalhesTecnicos = "";
        }
    }

    public static class FieldToolsService
    {
        [DllImport("dnsapi.dll", EntryPoint = "DnsFlushResolverCache")]
        private static extern uint DnsFlushResolverCache();

        private static readonly string[] SubpastasIgnoradas = new string[]
        {
            "System Volume Information",
            "$RECYCLE.BIN"
        };

        private static bool DeveIgnorarArquivo(string nomeArquivo)
        {
            if (string.IsNullOrWhiteSpace(nomeArquivo)) return true;
            if (nomeArquivo.StartsWith("~$", StringComparison.Ordinal)) return true;
            if (string.Equals(nomeArquivo, "Thumbs.db", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.Equals(nomeArquivo, "desktop.ini", StringComparison.OrdinalIgnoreCase)) return true;
            if (nomeArquivo.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase)) return true;
            if (nomeArquivo.EndsWith(".crdownload", StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static List<KeyValuePair<string, string>> ObterPastasOrigem(OpcoesBackupSecretaria op)
        {
            List<KeyValuePair<string, string>> lista = new List<KeyValuePair<string, string>>();
            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);

            if (op.Desktop)
                AdicionarSeExistir(lista, "Area_de_Trabalho", Environment.GetFolderPath(Environment.SpecialFolder.Desktop));
            if (op.Documentos)
                AdicionarSeExistir(lista, "Documentos", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
            if (op.Downloads && !string.IsNullOrEmpty(userProfile))
                AdicionarSeExistir(lista, "Downloads", Path.Combine(userProfile, "Downloads"));
            if (op.Imagens)
                AdicionarSeExistir(lista, "Imagens", Environment.GetFolderPath(Environment.SpecialFolder.MyPictures));
            if (op.Videos)
                AdicionarSeExistir(lista, "Videos", Environment.GetFolderPath(Environment.SpecialFolder.MyVideos));
            if (op.Musicas)
                AdicionarSeExistir(lista, "Musicas", Environment.GetFolderPath(Environment.SpecialFolder.MyMusic));
            if (!string.IsNullOrWhiteSpace(op.PastaExtra) && Directory.Exists(op.PastaExtra))
            {
                string nomePasta = Path.GetFileName(op.PastaExtra.TrimEnd('\\', '/'));
                if (string.IsNullOrWhiteSpace(nomePasta)) nomePasta = "Pasta_Extra";
                lista.Add(new KeyValuePair<string, string>("Extra_" + nomePasta, op.PastaExtra.TrimEnd('\\')));
            }
            return lista;
        }

        private static void AdicionarSeExistir(List<KeyValuePair<string, string>> lista, string alias, string path)
        {
            if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
                lista.Add(new KeyValuePair<string, string>(alias, path));
        }

        private static List<KeyValuePair<string, string>> ObterArquivosFavoritos()
        {
            // Copia SOMENTE o arquivo publico de favoritos (Bookmarks) de Chrome e Edge
            List<KeyValuePair<string, string>> res = new List<KeyValuePair<string, string>>();
            string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (string.IsNullOrWhiteSpace(localApp)) return res;

            string chromeBm = Path.Combine(localApp, @"Google\Chrome\User Data\Default\Bookmarks");
            if (File.Exists(chromeBm))
                res.Add(new KeyValuePair<string, string>("Chrome_Bookmarks.json", chromeBm));

            string edgeBm = Path.Combine(localApp, @"Microsoft\Edge\User Data\Default\Bookmarks");
            if (File.Exists(edgeBm))
                res.Add(new KeyValuePair<string, string>("Edge_Bookmarks.json", edgeBm));

            return res;
        }

        public static void CalcularTamanhoBackup(
            OpcoesBackupSecretaria op,
            out int totalArquivos,
            out long totalBytes,
            out long livreDestinoBytes)
        {
            totalArquivos = 0;
            totalBytes = 0;
            livreDestinoBytes = -1;

            if (op == null) return;
            List<KeyValuePair<string, string>> pastas = ObterPastasOrigem(op);
            for (int i = 0; i < pastas.Count; i++)
            {
                List<string> arqs = ListarArquivosSeguro(pastas[i].Value);
                totalArquivos += arqs.Count;
                for (int j = 0; j < arqs.Count; j++)
                {
                    try { totalBytes += new FileInfo(arqs[j]).Length; } catch { }
                }
            }
            if (op.FavoritosNavegadores)
            {
                List<KeyValuePair<string, string>> bms = ObterArquivosFavoritos();
                totalArquivos += bms.Count;
                for (int i = 0; i < bms.Count; i++)
                {
                    try { totalBytes += new FileInfo(bms[i].Value).Length; } catch { }
                }
            }

            if (!string.IsNullOrWhiteSpace(op.PastaDestino))
            {
                try
                {
                    string root = Path.GetPathRoot(op.PastaDestino);
                    if (!string.IsNullOrEmpty(root))
                    {
                        DriveInfo di = new DriveInfo(root);
                        if (di.IsReady) livreDestinoBytes = di.AvailableFreeSpace;
                    }
                }
                catch { }
            }
        }

        public static ResultadoBackupSecretaria ExecutarBackup(
            OpcoesBackupSecretaria op,
            Func<bool> cancelado,
            Action<int, int, string> onProgresso)
        {
            ResultadoBackupSecretaria res = new ResultadoBackupSecretaria();
            if (op == null || string.IsNullOrWhiteSpace(op.PastaDestino))
                throw new ArgumentException("Selecione uma pasta de destino para o backup.");

            string host = SanitizarNome(Environment.MachineName);
            string usr = SanitizarNome(Environment.UserName);
            string pastaBackup = Path.Combine(op.PastaDestino, string.Format("Backup_{0}_{1}", host, usr));
            if (!Directory.Exists(pastaBackup)) Directory.CreateDirectory(pastaBackup);
            res.PastaCriada = pastaBackup;

            List<KeyValuePair<string, string>> pastas = ObterPastasOrigem(op);
            List<KeyValuePair<string, string>> paresCopia = new List<KeyValuePair<string, string>>();

            for (int i = 0; i < pastas.Count; i++)
            {
                string alias = pastas[i].Key;
                string raiz = pastas[i].Value.TrimEnd('\\');
                List<string> arqs = ListarArquivosSeguro(raiz);
                for (int j = 0; j < arqs.Count; j++)
                {
                    string rel = arqs[j].Substring(raiz.Length).TrimStart('\\');
                    string dest = Path.Combine(pastaBackup, alias, rel);
                    paresCopia.Add(new KeyValuePair<string, string>(arqs[j], dest));
                }
            }

            if (op.FavoritosNavegadores)
            {
                List<KeyValuePair<string, string>> bms = ObterArquivosFavoritos();
                for (int i = 0; i < bms.Count; i++)
                {
                    string dest = Path.Combine(pastaBackup, "Favoritos", bms[i].Key);
                    paresCopia.Add(new KeyValuePair<string, string>(bms[i].Value, dest));
                }
            }

            int total = paresCopia.Count;
            for (int i = 0; i < total; i++)
            {
                if (cancelado != null && cancelado())
                {
                    res.Cancelado = true;
                    break;
                }

                string src = paresCopia[i].Key;
                string dst = paresCopia[i].Value;
                if (onProgresso != null && (i % 5 == 0 || i == total - 1))
                    onProgresso(i + 1, total, Path.GetFileName(src));

                try
                {
                    FileInfo fiSrc = new FileInfo(src);
                    if (op.ModoIncremental && File.Exists(dst))
                    {
                        FileInfo fiDst = new FileInfo(dst);
                        if (fiDst.Length == fiSrc.Length
                            && Math.Abs((fiDst.LastWriteTimeUtc - fiSrc.LastWriteTimeUtc).TotalSeconds) <= 2.0)
                        {
                            res.PuladosSemAlteracao++;
                            continue;
                        }
                    }

                    string dirDst = Path.GetDirectoryName(dst);
                    if (!string.IsNullOrEmpty(dirDst) && !Directory.Exists(dirDst))
                        Directory.CreateDirectory(dirDst);

                    File.Copy(src, dst, true);
                    try { File.SetLastWriteTimeUtc(dst, fiSrc.LastWriteTimeUtc); } catch { }
                    res.Copiados++;
                    res.BytesCopiados += fiSrc.Length;
                }
                catch
                {
                    res.FalhasEmUso++;
                    if (res.ArquivosComFalha.Count < 100)
                        res.ArquivosComFalha.Add(src);
                }
            }

            // Salva comprovante resumo_backup.txt
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("RESUMO DE BACKUP — KANSAI");
                sb.AppendFormat("Data/Hora: {0:dd/MM/yyyy HH:mm:ss}", DateTime.Now).AppendLine();
                sb.AppendFormat("Computador: {0}  |  Usuário: {1}", Environment.MachineName, Environment.UserName).AppendLine();
                sb.AppendFormat("Pasta de Backup: {0}", pastaBackup).AppendLine();
                sb.AppendFormat("Status: {0}", res.Cancelado ? "CANCELADO PELO USUÁRIO" : "CONCLUÍDO").AppendLine();
                sb.AppendFormat("Arquivos copiados: {0} ({1})", res.Copiados, FormatarTamanho(res.BytesCopiados)).AppendLine();
                sb.AppendFormat("Arquivos já atualizados (incremental): {0}", res.PuladosSemAlteracao).AppendLine();
                sb.AppendFormat("Arquivos pulados (abertos/sem permissão): {0}", res.FalhasEmUso).AppendLine();
                if (res.ArquivosComFalha.Count > 0)
                {
                    sb.AppendLine();
                    sb.AppendLine("Arquivos não copiados:");
                    for (int i = 0; i < res.ArquivosComFalha.Count; i++)
                        sb.AppendLine(" - " + res.ArquivosComFalha[i]);
                }
                File.WriteAllText(Path.Combine(pastaBackup, "resumo_backup.txt"), sb.ToString(), new UTF8Encoding(true));
            }
            catch { }

            return res;
        }

        public static ResultadoBackupSecretaria ExecutarRestauracaoBackup(
            string pastaBackup,
            Func<bool> cancelado,
            Action<int, int, string> onProgresso)
        {
            ResultadoBackupSecretaria res = new ResultadoBackupSecretaria();
            if (string.IsNullOrWhiteSpace(pastaBackup) || !Directory.Exists(pastaBackup))
                throw new DirectoryNotFoundException("Pasta de backup não encontrada.");
            res.PastaCriada = pastaBackup;

            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            Dictionary<string, string> mapaDest = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Area_de_Trabalho", Environment.GetFolderPath(Environment.SpecialFolder.Desktop) },
                { "Documentos", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) },
                { "Downloads", Path.Combine(userProfile, "Downloads") },
                { "Imagens", Environment.GetFolderPath(Environment.SpecialFolder.MyPictures) },
                { "Videos", Environment.GetFolderPath(Environment.SpecialFolder.MyVideos) },
                { "Musicas", Environment.GetFolderPath(Environment.SpecialFolder.MyMusic) }
            };

            List<KeyValuePair<string, string>> pares = new List<KeyValuePair<string, string>>();
            foreach (string sub in Directory.GetDirectories(pastaBackup))
            {
                string nomeSub = Path.GetFileName(sub);
                if (string.Equals(nomeSub, "Favoritos", StringComparison.OrdinalIgnoreCase))
                {
                    string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                    string chSrc = Path.Combine(sub, "Chrome_Bookmarks.json");
                    if (File.Exists(chSrc) && !string.IsNullOrEmpty(localApp))
                        pares.Add(new KeyValuePair<string, string>(chSrc, Path.Combine(localApp, @"Google\Chrome\User Data\Default\Bookmarks")));
                    string edSrc = Path.Combine(sub, "Edge_Bookmarks.json");
                    if (File.Exists(edSrc) && !string.IsNullOrEmpty(localApp))
                        pares.Add(new KeyValuePair<string, string>(edSrc, Path.Combine(localApp, @"Microsoft\Edge\User Data\Default\Bookmarks")));
                    continue;
                }

                string destBase;
                if (!mapaDest.TryGetValue(nomeSub, out destBase))
                    destBase = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), nomeSub);

                List<string> arqs = ListarArquivosSeguro(sub);
                for (int i = 0; i < arqs.Count; i++)
                {
                    string rel = arqs[i].Substring(sub.Length).TrimStart('\\');
                    pares.Add(new KeyValuePair<string, string>(arqs[i], Path.Combine(destBase, rel)));
                }
            }

            int total = pares.Count;
            for (int i = 0; i < total; i++)
            {
                if (cancelado != null && cancelado())
                {
                    res.Cancelado = true;
                    break;
                }
                string src = pares[i].Key;
                string dst = pares[i].Value;
                if (onProgresso != null && (i % 5 == 0 || i == total - 1))
                    onProgresso(i + 1, total, Path.GetFileName(src));

                try
                {
                    string dirDst = Path.GetDirectoryName(dst);
                    if (!string.IsNullOrEmpty(dirDst) && !Directory.Exists(dirDst))
                        Directory.CreateDirectory(dirDst);
                    if (Path.GetFileName(dst).Equals("Bookmarks", StringComparison.OrdinalIgnoreCase) && File.Exists(dst))
                    {
                        try { File.Copy(dst, dst + ".bak", true); } catch { }
                    }
                    FileInfo fi = new FileInfo(src);
                    File.Copy(src, dst, true);
                    res.Copiados++;
                    res.BytesCopiados += fi.Length;
                }
                catch
                {
                    res.FalhasEmUso++;
                    if (res.ArquivosComFalha.Count < 100)
                        res.ArquivosComFalha.Add(src);
                }
            }
            return res;
        }

        private static List<string> ListarArquivosSeguro(string raiz)
        {
            List<string> arquivos = new List<string>();
            Stack<string> pilha = new Stack<string>();
            pilha.Push(raiz);
            while (pilha.Count > 0)
            {
                string atual = pilha.Pop();
                try
                {
                    string[] arqs = Directory.GetFiles(atual);
                    for (int i = 0; i < arqs.Length; i++)
                    {
                        if (!DeveIgnorarArquivo(Path.GetFileName(arqs[i])))
                            arquivos.Add(arqs[i]);
                    }
                    string[] dirs = Directory.GetDirectories(atual);
                    for (int i = 0; i < dirs.Length; i++)
                    {
                        string nomeD = Path.GetFileName(dirs[i]);
                        bool ignorar = false;
                        for (int k = 0; k < SubpastasIgnoradas.Length; k++)
                        {
                            if (string.Equals(nomeD, SubpastasIgnoradas[k], StringComparison.OrdinalIgnoreCase))
                            {
                                ignorar = true;
                                break;
                            }
                        }
                        if (!ignorar) pilha.Push(dirs[i]);
                    }
                }
                catch { }
            }
            return arquivos;
        }

        public static string FormatarTamanho(long bytes)
        {
            if (bytes < 0) return "--";
            double mb = bytes / (1024.0 * 1024.0);
            if (mb >= 1024.0) return string.Format(CultureInfo.InvariantCulture, "{0:0.00} GB", mb / 1024.0);
            return string.Format(CultureInfo.InvariantCulture, "{0:0.1} MB", mb);
        }

        // --- IMPRESSORAS E SPOOLER ---
        public static List<ImpressoraInfo> ListarImpressoras()
        {
            List<ImpressoraInfo> lista = new List<ImpressoraInfo>();
            try
            {
                using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT Name, PortName, PrinterStatus, Default, WorkOffline FROM Win32_Printer"))
                using (ManagementObjectCollection col = s.Get())
                {
                    foreach (ManagementObject o in col)
                    {
                        using (o)
                        {
                            bool offline = false;
                            try { if (o["WorkOffline"] != null) offline = Convert.ToBoolean(o["WorkOffline"]); } catch { }
                            bool def = false;
                            try { if (o["Default"] != null) def = Convert.ToBoolean(o["Default"]); } catch { }
                            lista.Add(new ImpressoraInfo
                            {
                                Nome = Convert.ToString(o["Name"]) ?? "",
                                Porta = Convert.ToString(o["PortName"]) ?? "",
                                Padrao = def,
                                Status = offline ? "Offline" : "Online / Pronta"
                            });
                        }
                    }
                }
            }
            catch { }
            return lista;
        }

        public static bool TestarPortaImpressora9100(string ip, int timeoutMs, out int latenciaMs, out string mensagem)
        {
            latenciaMs = -1;
            string alvo = (ip ?? "").Trim();
            if (string.IsNullOrEmpty(alvo))
            {
                mensagem = "Informe o endereço IP da impressora.";
                return false;
            }
            Stopwatch sw = Stopwatch.StartNew();
            try
            {
                using (TcpClient client = new TcpClient())
                {
                    IAsyncResult ar = client.BeginConnect(alvo, 9100, null, null);
                    bool ok = ar.AsyncWaitHandle.WaitOne(Math.Max(500, timeoutMs));
                    if (!ok)
                    {
                        mensagem = "Sem resposta na porta 9100 (impressora desligada, IP errado ou rede isolada).";
                        return false;
                    }
                    client.EndConnect(ar);
                    sw.Stop();
                    latenciaMs = (int)sw.ElapsedMilliseconds;
                    mensagem = string.Format("Impressora acessível na porta 9100 ({0} ms)!", latenciaMs);
                    return true;
                }
            }
            catch (Exception ex)
            {
                mensagem = "Falha ao conectar na porta 9100: " + ex.Message;
                return false;
            }
        }

        public static int ExecutarLimpezaSpoolerElevada()
        {
            try
            {
                using (ServiceController sc = new ServiceController("Spooler"))
                {
                    if (sc.Status != ServiceControllerStatus.Stopped && sc.Status != ServiceControllerStatus.StopPending)
                    {
                        sc.Stop();
                        sc.WaitForStatus(ServiceControllerStatus.Stopped, TimeSpan.FromSeconds(10));
                    }
                    string spoolDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"spool\PRINTERS");
                    if (Directory.Exists(spoolDir))
                    {
                        foreach (string f in Directory.GetFiles(spoolDir))
                        {
                            try { File.Delete(f); } catch { }
                        }
                    }
                    sc.Start();
                    sc.WaitForStatus(ServiceControllerStatus.Running, TimeSpan.FromSeconds(10));
                }
                return 0;
            }
            catch
            {
                return 1;
            }
        }

        public static bool SolicitarLimpezaSpooler(out string erro)
        {
            erro = "";
            if (LocalAdminService.UsuarioAtualEhAdministrador())
            {
                int rc = ExecutarLimpezaSpoolerElevada();
                if (rc == 0) return true;
                erro = "Não foi possível reiniciar o serviço Spooler.";
                return false;
            }
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(Application.ExecutablePath, "--fix-spooler");
                psi.UseShellExecute = true;
                psi.Verb = "runas";
                using (Process p = Process.Start(psi))
                {
                    if (p != null)
                    {
                        p.WaitForExit(20000);
                        if (p.ExitCode == 0) return true;
                        erro = "Limpeza retornou código " + p.ExitCode + ".";
                        return false;
                    }
                }
                erro = "Processo elevado não iniciado.";
                return false;
            }
            catch (Exception ex)
            {
                erro = "Acesso administrativo cancelado ou recusado: " + ex.Message;
                return false;
            }
        }

        // --- INFO DO WINDOWS & DIAGNOSTICO DE REDE ---
        public static InfoSistemaWindows ObterInfoSistemaWindows()
        {
            InfoSistemaWindows info = new InfoSistemaWindows
            {
                Edicao = Environment.OSVersion.VersionString,
                VersaoBuild = "",
                StatusAtivacao = "Não verificado",
                Uptime = "--",
                Hostname = Environment.MachineName,
                Usuario = Environment.UserName
            };

            try
            {
                using (RegistryKey k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion"))
                {
                    if (k != null)
                    {
                        string prod = Convert.ToString(k.GetValue("ProductName")) ?? "";
                        string disp = Convert.ToString(k.GetValue("DisplayVersion")) ?? "";
                        string bld = Convert.ToString(k.GetValue("CurrentBuild")) ?? "";
                        int bldNum;
                        if (int.TryParse(bld, out bldNum) && bldNum >= 22000 && prod.Contains("Windows 10"))
                            prod = prod.Replace("Windows 10", "Windows 11");
                        info.Edicao = string.IsNullOrEmpty(prod) ? info.Edicao : prod;
                        info.VersaoBuild = string.Format("{0} (Build {1})", disp, bld).Trim();
                    }
                }
            }
            catch { }

            try
            {
                int ms = Environment.TickCount;
                TimeSpan ts = TimeSpan.FromMilliseconds((uint)ms);
                try
                {
                    using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT LastBootUpTime FROM Win32_OperatingSystem"))
                    using (ManagementObjectCollection col = s.Get())
                    {
                        foreach (ManagementObject o in col)
                        {
                            using (o)
                            {
                                string raw = Convert.ToString(o["LastBootUpTime"]) ?? "";
                                if (!string.IsNullOrEmpty(raw))
                                {
                                    DateTime boot = ManagementDateTimeConverter.ToDateTime(raw);
                                    ts = DateTime.Now - boot;
                                    break;
                                }
                            }
                        }
                    }
                }
                catch { }
                info.Uptime = string.Format("{0}d {1}h {2}m", (int)ts.TotalDays, ts.Hours, ts.Minutes);
            }
            catch { }

            try
            {
                using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT LicenseStatus FROM SoftwareLicensingProduct WHERE ApplicationId='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL"))
                using (ManagementObjectCollection col = s.Get())
                {
                    bool achou = false;
                    foreach (ManagementObject o in col)
                    {
                        using (o)
                        {
                            int st = Convert.ToInt32(o["LicenseStatus"]);
                            info.StatusAtivacao = (st == 1) ? "Ativado" : (st == 5 ? "Notificação (não ativado)" : ("Status " + st));
                            achou = true;
                            if (st == 1) break;
                        }
                    }
                    if (!achou) info.StatusAtivacao = "Sem chave detectada";
                }
            }
            catch { }

            return info;
        }

        public static ResultadoDiagnosticoRede ExecutarDiagnosticoRede()
        {
            ResultadoDiagnosticoRede res = new ResultadoDiagnosticoRede();
            List<string> problemasLeigos = new List<string>();
            StringBuilder det = new StringBuilder();

            try
            {
                NetworkInterface ativo = null;
                foreach (NetworkInterface ni in NetworkInterface.GetAllNetworkInterfaces())
                {
                    if (ni.OperationalStatus != OperationalStatus.Up) continue;
                    if (ni.NetworkInterfaceType == NetworkInterfaceType.Loopback || ni.NetworkInterfaceType == NetworkInterfaceType.Tunnel) continue;
                    IPInterfaceProperties ipProps = ni.GetIPProperties();
                    if (ipProps.GatewayAddresses.Count > 0)
                    {
                        ativo = ni;
                        break;
                    }
                }

                if (ativo == null)
                {
                    res.TudoOk = false;
                    res.ResumoLeigo = "O computador está desconectado da rede (cabo solto ou Wi-Fi desligado).";
                    res.DetalhesTecnicos = "Nenhuma interface ativa com gateway padrão.";
                    return res;
                }

                res.TipoConexao = (ativo.NetworkInterfaceType == NetworkInterfaceType.Wireless80211) ? "Wi-Fi" : "Cabo (Ethernet)";
                IPInterfaceProperties props = ativo.GetIPProperties();
                foreach (UnicastIPAddressInformation ua in props.UnicastAddresses)
                {
                    if (ua.Address.AddressFamily == AddressFamily.InterNetwork)
                    {
                        res.IpLocal = ua.Address.ToString();
                        break;
                    }
                }
                foreach (GatewayIPAddressInformation gw in props.GatewayAddresses)
                {
                    if (gw.Address.AddressFamily == AddressFamily.InterNetwork)
                    {
                        res.Gateway = gw.Address.ToString();
                        break;
                    }
                }
                det.AppendFormat("Interface: {0} ({1}) | IP: {2} | Gateway: {3}", ativo.Name, res.TipoConexao, res.IpLocal, res.Gateway).AppendLine();

                // 1) Ping Gateway
                if (!string.IsNullOrEmpty(res.Gateway) && res.Gateway != "-")
                {
                    int gwMs;
                    res.GatewayOk = TentarPing(res.Gateway, 1500, out gwMs);
                    det.AppendFormat("Gateway ({0}): {1}", res.Gateway, res.GatewayOk ? ("OK (" + gwMs + " ms)") : "FALHOU").AppendLine();
                    if (!res.GatewayOk)
                        problemasLeigos.Add("o computador não está alcançando o roteador interno da escola");
                }

                // 2) Ping Internet (8.8.8.8)
                int inetMs;
                res.InternetOk = TentarPing("8.8.8.8", 2000, out inetMs);
                res.PingInternetMs = inetMs;
                det.AppendFormat("Internet (8.8.8.8): {0}", res.InternetOk ? ("OK (" + inetMs + " ms)") : "FALHOU").AppendLine();
                if (!res.InternetOk)
                    problemasLeigos.Add("a rede está sem acesso externo à internet");

                // 3) DNS + HTTPS 443 (portal SED)
                try
                {
                    IPAddress[] addrs = Dns.GetHostAddresses("sed.educacao.sp.gov.br");
                    res.DnsOk = addrs != null && addrs.Length > 0;
                    det.AppendFormat("DNS (sed.educacao.sp.gov.br): {0}", res.DnsOk ? ("OK (" + addrs[0] + ")") : "FALHOU").AppendLine();
                }
                catch (Exception ex)
                {
                    res.DnsOk = false;
                    det.AppendFormat("DNS: FALHOU ({0})", ex.Message).AppendLine();
                }
                if (!res.DnsOk)
                    problemasLeigos.Add("o computador não está conseguindo encontrar endereços de sites (falha de DNS)");

                try
                {
                    using (TcpClient tc = new TcpClient())
                    {
                        IAsyncResult ar = tc.BeginConnect("sed.educacao.sp.gov.br", 443, null, null);
                        if (ar.AsyncWaitHandle.WaitOne(2200))
                        {
                            tc.EndConnect(ar);
                            res.HttpsSedOk = true;
                        }
                    }
                }
                catch { res.HttpsSedOk = false; }
                det.AppendFormat("HTTPS 443 (SED): {0}", res.HttpsSedOk ? "OK" : "FALHOU/BLOQUEADO").AppendLine();
                if (res.DnsOk && !res.HttpsSedOk && res.InternetOk)
                    problemasLeigos.Add("o acesso ao site da SED está temporariamente bloqueado ou sem resposta");
            }
            catch (Exception ex)
            {
                problemasLeigos.Add("houve uma falha ao testar a conexão de rede");
                det.AppendLine("Erro: " + ex.Message);
            }

            res.TudoOk = problemasLeigos.Count == 0;
            res.DetalhesTecnicos = det.ToString().Trim();
            res.ResumoLeigo = res.TudoOk
                ? "Conexão funcionando normalmente."
                : ("Atenção na rede (" + res.TipoConexao + "): " + string.Join("; ", problemasLeigos.ToArray()) + ".");
            return res;
        }

        private static bool TentarPing(string host, int timeoutMs, out int ms)
        {
            ms = -1;
            try
            {
                using (Ping p = new Ping())
                {
                    PingReply rep = p.Send(host, timeoutMs);
                    if (rep != null && rep.Status == IPStatus.Success)
                    {
                        ms = (int)rep.RoundtripTime;
                        return true;
                    }
                }
            }
            catch { }
            return false;
        }

        public static string LimparDnsERenovarIp()
        {
            StringBuilder sb = new StringBuilder();
            try
            {
                uint r = DnsFlushResolverCache();
                sb.AppendLine(r != 0 ? "Cache DNS limpo com sucesso." : "Cache DNS processado.");
            }
            catch (Exception ex)
            {
                sb.AppendLine("Aviso DNS: " + ex.Message);
            }

            try
            {
                int renovados = 0;
                using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True AND DHCPEnabled = True"))
                using (ManagementObjectCollection col = s.Get())
                {
                    foreach (ManagementObject o in col)
                    {
                        using (o)
                        {
                            try
                            {
                                o.InvokeMethod("RenewDHCPLease", null);
                                renovados++;
                            }
                            catch { }
                        }
                    }
                }
                sb.AppendLine(renovados > 0
                    ? ("Endereço IP renovado em " + renovados + " adaptador(es).")
                    : "Nenhum adaptador DHCP ativo para renovar.");
            }
            catch (Exception ex)
            {
                sb.AppendLine("Aviso IP/DHCP: " + ex.Message);
            }
            return sb.ToString().Trim();
        }

        private static string SanitizarNome(string s)
        {
            string r = (s ?? "PC").Trim();
            char[] inv = Path.GetInvalidFileNameChars();
            for (int i = 0; i < inv.Length; i++) r = r.Replace(inv[i], '_');
            return string.IsNullOrWhiteSpace(r) ? "PC" : r;
        }
    }
}
