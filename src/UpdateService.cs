using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace Kansai
{
    public class InfoAtualizacaoDisponivel
    {
        public bool Sucesso { get; set; }
        public bool TemAtualizacao { get; set; }
        public string Versao { get; set; }
        public string UrlPaginaRelease { get; set; }
        public string Erro { get; set; }
    }

    /// <summary>
    /// Verificador leve de novas versões no GitHub Releases (edição Open Source).
    /// Zero telemetria, zero download automático de executáveis e zero auto-substituição.
    /// </summary>
    public static class UpdateService
    {
        public const string NomeExe = "Kansai.exe";
        public const string SufixoPending = ".pending";
        public const string SufixoDownloading = ".downloading";

        public static volatile string VersaoPendenteDetectada = "";
        public static volatile string UrlReleaseDisponivel = "";
        public static event Action<string> AtualizacaoProntaNoDisco;

        private static bool _tlsConfigurado;
        private static int _verificandoSilencioso;

        private static void GarantirTls()
        {
            if (_tlsConfigurado) return;
            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12 | (SecurityProtocolType)12288;
                _tlsConfigurado = true;
            }
            catch
            {
                try
                {
                    ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
                    _tlsConfigurado = true;
                }
                catch { }
            }
        }

        public static string ObterUrlReleasesPadrao()
        {
            if (!UpdateConfig.EstaConfigurado) return "";
            return "https://github.com/" + UpdateConfig.GithubOwner + "/" + UpdateConfig.GithubRepo + "/releases/latest";
        }

        public static InfoAtualizacaoDisponivel VerificarNovaVersaoAgora()
        {
            InfoAtualizacaoDisponivel info = new InfoAtualizacaoDisponivel();
            info.UrlPaginaRelease = ObterUrlReleasesPadrao();
            if (!UpdateConfig.EstaConfigurado)
            {
                info.Erro = "Repositório de atualizações não configurado.";
                return info;
            }

            try
            {
                GarantirTls();
                string url = "https://api.github.com/repos/" + UpdateConfig.GithubOwner + "/" + UpdateConfig.GithubRepo + "/releases/latest";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Timeout = 6000;
                req.ReadWriteTimeout = 6000;
                req.UserAgent = "Kansai/" + UpdateConfig.VersaoAtual;
                req.Accept = "application/vnd.github+json";

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream st = resp.GetResponseStream())
                using (StreamReader sr = new StreamReader(st, Encoding.UTF8))
                {
                    string json = sr.ReadToEnd();
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    Dictionary<string, object> d = ser.Deserialize<Dictionary<string, object>>(json);
                    if (d == null)
                    {
                        info.Erro = "Resposta inválida do GitHub.";
                        return info;
                    }

                    string tag = d.ContainsKey("tag_name") && d["tag_name"] != null ? d["tag_name"].ToString().Trim() : "";
                    string htmlUrl = d.ContainsKey("html_url") && d["html_url"] != null ? d["html_url"].ToString().Trim() : "";
                    string verLimpa = tag.TrimStart('v', 'V').Trim();
                    if (!string.IsNullOrWhiteSpace(htmlUrl) && htmlUrl.StartsWith("https://github.com/", StringComparison.OrdinalIgnoreCase))
                        info.UrlPaginaRelease = htmlUrl;

                    info.Sucesso = true;
                    info.Versao = verLimpa;
                    if (CompararVersoes(verLimpa, UpdateConfig.VersaoAtual) > 0)
                    {
                        info.TemAtualizacao = true;
                        VersaoPendenteDetectada = verLimpa;
                        UrlReleaseDisponivel = info.UrlPaginaRelease;
                        NotificarAtualizacaoPronta(verLimpa);
                    }
                    return info;
                }
            }
            catch (WebException wex)
            {
                HttpWebResponse r = wex.Response as HttpWebResponse;
                if (r != null && r.StatusCode == HttpStatusCode.NotFound)
                {
                    info.Sucesso = true;
                    info.TemAtualizacao = false;
                    return info;
                }
                info.Erro = "Sem conexão com o GitHub no momento.";
                return info;
            }
            catch
            {
                info.Erro = "Não foi possível verificar atualizações agora.";
                return info;
            }
        }

        public static void VerificarSilenciosoUmaVezAsync(Action<InfoAtualizacaoDisponivel> onResultado)
        {
            if (Interlocked.CompareExchange(ref _verificandoSilencioso, 1, 0) != 0)
                return;

            Thread t = new Thread(delegate()
            {
                try
                {
                    InfoAtualizacaoDisponivel info = VerificarNovaVersaoAgora();
                    if (onResultado != null) onResultado(info);
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private static int CompararVersoes(string a, string b)
        {
            Version va, vb;
            bool okA = Version.TryParse(NormalizarSemver(a), out va);
            bool okB = Version.TryParse(NormalizarSemver(b), out vb);
            if (okA && okB) return va.CompareTo(vb);
            return string.Compare(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizarSemver(string v)
        {
            string s = (v ?? "").Trim().TrimStart('v', 'V');
            int dash = s.IndexOf('-');
            if (dash > 0) s = s.Substring(0, dash);
            string[] p = s.Split('.');
            if (p.Length == 1) return s + ".0.0";
            if (p.Length == 2) return s + ".0";
            return s;
        }

        public static string ObterCaminhoPending(string pastaBase)
        {
            return Path.Combine(Program.NormalizarPastaBase(pastaBase), NomeExe + SufixoPending);
        }

        public static string ObterCaminhoDownloading(string pastaBase)
        {
            return Path.Combine(Program.NormalizarPastaBase(pastaBase), NomeExe + SufixoDownloading);
        }

        public static bool ExisteAtualizacaoPendente(string pastaBase)
        {
            return false;
        }

        public static bool AplicarAtualizacaoPendenteNoPendrive(string pastaBase, Action<string> onStatus)
        {
            return false;
        }

        public static int ExecutarModoAplicarUpdate(Dictionary<string, string> args)
        {
            return 0;
        }

        public static void FinalizarEAgendarAtualizacaoAoSair(string pastaBase)
        {
        }

        public static bool VerificarDesvioRelogio(out int desvioMinutos, out DateTime? referenciaUtc)
        {
            desvioMinutos = 0;
            referenciaUtc = null;
            DateTime agora = DateTime.UtcNow;
            if (agora.Year < 2025)
            {
                desvioMinutos = 99999;
                return true;
            }
            return false;
        }

        internal static void NotificarAtualizacaoPronta(string versao)
        {
            Action<string> ev = AtualizacaoProntaNoDisco;
            if (ev != null) ev(versao);
        }
    }
}
