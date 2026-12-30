using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Kansai
{
    public class InstaladorResolvido
    {
        public bool Encontrado { get; set; }
        public string CaminhoCompleto { get; set; }
        public string NomeArquivo { get; set; }
        public string VersaoDetectada { get; set; }
        public string LocalDescricao { get; set; }
        public bool ModoManual { get; set; }
        public int TotalCandidatos { get; set; }
    }

    public static class InstallerResolver
    {
        private class Candidato
        {
            public string Caminho;
            public string Nome;
            public bool EmSubpastaInstalador;
            public bool CorrespondeNomePreferido;
            public Version VersaoNome;
            public Version VersaoInterna;
            public DateTime UltimaModificacaoUtc;
        }

        public static InstaladorResolvido Resolver(string pastaBase, AppConfig config)
        {
            InstaladorResolvido res = new InstaladorResolvido();
            if (string.IsNullOrWhiteSpace(pastaBase) || !Directory.Exists(pastaBase))
                return res;

            string pastaInst = Path.Combine(pastaBase, "instalador");
            string nomeCfg = (config != null && config.NomeInstalador != null)
                ? config.NomeInstalador.Trim()
                : "Verificador.exe";
            bool modoManual = (config != null && config.InstaladorManual);

            // 1) Se o usuario deixou manualmente vazio ("Limpar"), nao executa nenhum instalador
            if (modoManual && string.IsNullOrWhiteSpace(nomeCfg))
                return res;

            // 2) Se o usuario escolheu manualmente um arquivo especifico, prioriza ele enquanto existir
            if (modoManual && !string.IsNullOrWhiteSpace(nomeCfg))
            {
                string candSub = Path.Combine(pastaInst, nomeCfg);
                if (File.Exists(candSub))
                    return MontarResultado(candSub, true, true, 1);

                string candRaiz = Path.Combine(pastaBase, nomeCfg);
                if (File.Exists(candRaiz))
                    return MontarResultado(candRaiz, false, true, 1);
            }

            // 2) Coleta todos os .exe / .msi validos em 'instalador\' e soltos ao lado do Kansai.exe
            List<Candidato> todos = new List<Candidato>();
            ColetarDaPasta(pastaInst, true, nomeCfg, todos);
            ColetarDaPasta(pastaBase, false, nomeCfg, todos);

            if (todos.Count == 0)
                return res;

            // 3) Se houver varios arquivos e alguns forem Verificador/BlueMonitor (ou nome configurado), filtra para evitar abrir um .exe aleatorio do pendrive
            List<Candidato> preferidos = new List<Candidato>();
            for (int i = 0; i < todos.Count; i++)
            {
                if (todos[i].CorrespondeNomePreferido)
                    preferidos.Add(todos[i]);
            }

            List<Candidato> pool = (preferidos.Count > 0) ? preferidos : todos;

            // 4) Ordena: maior versao no nome -> maior versao interna do .exe -> data mais recente -> subpasta instalador\
            pool.Sort(delegate(Candidato a, Candidato b)
            {
                int cmpNome = CompararVersoes(b.VersaoNome, a.VersaoNome);
                if (cmpNome != 0) return cmpNome;

                int cmpInt = CompararVersoes(b.VersaoInterna, a.VersaoInterna);
                if (cmpInt != 0) return cmpInt;

                int cmpData = DateTime.Compare(b.UltimaModificacaoUtc, a.UltimaModificacaoUtc);
                if (cmpData != 0) return cmpData;

                if (a.EmSubpastaInstalador != b.EmSubpastaInstalador)
                    return a.EmSubpastaInstalador ? -1 : 1;

                return string.Compare(a.Nome, b.Nome, StringComparison.OrdinalIgnoreCase);
            });

            Candidato vencedor = pool[0];
            Version vFinal = vencedor.VersaoNome ?? vencedor.VersaoInterna;
            return new InstaladorResolvido
            {
                Encontrado = true,
                CaminhoCompleto = vencedor.Caminho,
                NomeArquivo = vencedor.Nome,
                VersaoDetectada = (vFinal != null) ? FormatarVersaoLimpa(vFinal) : "",
                LocalDescricao = vencedor.EmSubpastaInstalador ? "instalador\\" : "pasta do Kansai",
                ModoManual = false,
                TotalCandidatos = pool.Count
            };
        }

        private static InstaladorResolvido MontarResultado(string caminho, bool emSubpasta, bool manual, int total)
        {
            string nome = Path.GetFileName(caminho);
            Version vn = ExtrairVersaoDoNome(nome);
            Version vi = (vn == null) ? LerVersaoInternaExe(caminho) : null;
            Version vFinal = vn ?? vi;

            return new InstaladorResolvido
            {
                Encontrado = true,
                CaminhoCompleto = caminho,
                NomeArquivo = nome,
                VersaoDetectada = (vFinal != null) ? FormatarVersaoLimpa(vFinal) : "",
                LocalDescricao = emSubpasta ? "instalador\\" : "pasta do Kansai",
                ModoManual = manual,
                TotalCandidatos = total
            };
        }

        private static void ColetarDaPasta(string pasta, bool emSubpasta, string nomeCfg, List<Candidato> destino)
        {
            if (string.IsNullOrWhiteSpace(pasta) || !Directory.Exists(pasta)) return;

            string meuExe = "";
            try { meuExe = Path.GetFileName(Application.ExecutablePath) ?? ""; } catch { }

            string baseCfg = Path.GetFileNameWithoutExtension(nomeCfg ?? "").Trim().ToLowerInvariant();
            string[] arquivos;
            try { arquivos = Directory.GetFiles(pasta); }
            catch { return; }

            for (int i = 0; i < arquivos.Length; i++)
            {
                string arq = arquivos[i];
                string nome = Path.GetFileName(arq);
                string ext = Path.GetExtension(arq);
                if (!string.Equals(ext, ".exe", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(ext, ".msi", StringComparison.OrdinalIgnoreCase))
                    continue;

                if (DeveIgnorarExecutavel(nome, meuExe))
                    continue;

                string nomeLower = nome.ToLowerInvariant();
                bool pref = emSubpasta
                    || nomeLower.Contains("verificador")
                    || nomeLower.Contains("bluemonitor")
                    || nomeLower.Contains("bluedu")
                    || (!string.IsNullOrEmpty(baseCfg) && baseCfg.Length >= 4 && nomeLower.Contains(baseCfg));

                DateTime mtime = DateTime.MinValue;
                try { mtime = File.GetLastWriteTimeUtc(arq); } catch { }

                destino.Add(new Candidato
                {
                    Caminho = arq,
                    Nome = nome,
                    EmSubpastaInstalador = emSubpasta,
                    CorrespondeNomePreferido = pref,
                    VersaoNome = ExtrairVersaoDoNome(nome),
                    VersaoInterna = LerVersaoInternaExe(arq),
                    UltimaModificacaoUtc = mtime
                });
            }
        }

        private static bool DeveIgnorarExecutavel(string nomeArquivo, string meuExe)
        {
            string n = (nomeArquivo ?? "").Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(n)) return true;
            if (!string.IsNullOrEmpty(meuExe) && string.Equals(n, meuExe.ToLowerInvariant(), StringComparison.OrdinalIgnoreCase))
                return true;
            if (n.StartsWith("kansai") || n.StartsWith("kyoto") || n == "automacaoescolas.exe")
                return true;
            return false;
        }

        public static Version ExtrairVersaoDoNome(string nomeArquivo)
        {
            if (string.IsNullOrWhiteSpace(nomeArquivo)) return null;
            string semExt = Path.GetFileNameWithoutExtension(nomeArquivo);

            // Prioriza versoes com ponto (ex.: 3.6.7, v3.10.2, Verificador_2025_3.6.7, Verificador(3.6.7));
            // so recorre a underscore (3_6_8) se nao houver versao pontuada
            MatchCollection matches = Regex.Matches(semExt, @"(?<=^|[vV_\-\s\(])(\d+(?:\.\d+){1,3})(?=$|[_\-\s\)])");
            Version melhor = ExtrairMelhorVersaoMatches(matches);
            if (melhor != null) return melhor;

            matches = Regex.Matches(semExt, @"(?<=^|[vV\-\s\(])(\d+(?:_\d+){1,3})(?=$|[\-\s\)])");
            return ExtrairMelhorVersaoMatches(matches);
        }

        private static Version ExtrairMelhorVersaoMatches(MatchCollection matches)
        {
            Version melhor = null;
            for (int i = 0; i < matches.Count; i++)
            {
                string raw = matches[i].Groups[1].Value.Replace('_', '.');
                Version v = TentarParseVersao(raw);
                if (v == null) continue;
                // Ignora datas disfarçadas de versao (ex.: 2025.3 ou 19.04.2026)
                if (v.Major >= 2000 || v.Build >= 2000) continue;
                if (melhor == null || v > melhor)
                    melhor = v;
            }
            return melhor;
        }

        private static Version LerVersaoInternaExe(string caminho)
        {
            try
            {
                if (!caminho.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) return null;
                FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(caminho);
                if (fvi.FileMajorPart > 0 || fvi.FileMinorPart > 0 || fvi.FileBuildPart > 0)
                    return new Version(fvi.FileMajorPart, fvi.FileMinorPart, fvi.FileBuildPart, Math.Max(0, fvi.FilePrivatePart));
                if (fvi.ProductMajorPart > 0 || fvi.ProductMinorPart > 0 || fvi.ProductBuildPart > 0)
                    return new Version(fvi.ProductMajorPart, fvi.ProductMinorPart, fvi.ProductBuildPart, Math.Max(0, fvi.ProductPrivatePart));
            }
            catch { }
            return null;
        }

        private static Version TentarParseVersao(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            Match m = Regex.Match(raw.Trim(), @"(\d+)\.(\d+)(?:\.(\d+))?(?:\.(\d+))?");
            if (!m.Success) return null;
            try
            {
                int a = int.Parse(m.Groups[1].Value);
                int b = int.Parse(m.Groups[2].Value);
                int c = m.Groups[3].Success ? int.Parse(m.Groups[3].Value) : 0;
                int d = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : 0;
                return new Version(a, b, c, d);
            }
            catch
            {
                return null;
            }
        }

        private static int CompararVersoes(Version a, Version b)
        {
            if (a == null && b == null) return 0;
            if (a == null) return -1;
            if (b == null) return 1;
            return a.CompareTo(b);
        }

        private static string FormatarVersaoLimpa(Version v)
        {
            if (v == null) return "";
            if (v.Revision > 0) return string.Format("{0}.{1}.{2}.{3}", v.Major, v.Minor, v.Build, v.Revision);
            if (v.Build > 0) return string.Format("{0}.{1}.{2}", v.Major, v.Minor, v.Build);
            return string.Format("{0}.{1}", v.Major, v.Minor);
        }
    }
}
