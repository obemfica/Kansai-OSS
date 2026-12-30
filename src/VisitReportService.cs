using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Xml;

namespace Kansai
{
    public class AtividadeExtraVisita
    {
        public string Tipo { get; set; }      // Educatron, Impressora, Formatacao, Garantia, AccessPoint, Wifi, Rede, Outro
        public string Local { get; set; }     // Sala / setor (ex.: sala 06, secretaria, sala de leitura)
        public string Serial { get; set; }    // S/N opcional
        public int Quantidade { get; set; }   // Padrao 1
        public string Detalhe { get; set; }   // Texto complementar livre

        public AtividadeExtraVisita()
        {
            Tipo = "Outro";
            Local = "";
            Serial = "";
            Quantidade = 1;
            Detalhe = "";
        }

        public override string ToString()
        {
            string q = Quantidade > 1 ? string.Format("{0:00}x ", Quantidade) : "";
            string loc = !string.IsNullOrWhiteSpace(Local) ? (" — " + Local) : "";
            string sn = !string.IsNullOrWhiteSpace(Serial) ? (" (S/N: " + Serial + ")") : "";
            string det = !string.IsNullOrWhiteSpace(Detalhe) ? (": " + Detalhe) : "";
            return string.Format("[{0}] {1}{2}{3}{4}", Tipo, q, string.IsNullOrEmpty(loc) && string.IsNullOrEmpty(det) ? "Atendimento" : "", loc.TrimStart(' ', '—'), sn + det).Trim();
        }
    }

    public class RascunhoVisitaOs
    {
        public string Escola { get; set; }
        public string DataIso { get; set; } // yyyy-MM-dd
        public bool IncluirNotebooksCsv { get; set; }
        public List<AtividadeExtraVisita> Atividades { get; set; }
        public string TextoEditado { get; set; }

        public RascunhoVisitaOs()
        {
            Escola = "";
            DataIso = DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            IncluirNotebooksCsv = true;
            Atividades = new List<AtividadeExtraVisita>();
            TextoEditado = "";
        }
    }

    public class DadosCabecalhoOs
    {
        public string Empresa { get; set; }
        public string EmpresaCnpj { get; set; }
        public string Cliente { get; set; }
        public string ClienteCnpj { get; set; }
        public string Objetivo { get; set; }
        public string TecnicoNome { get; set; }

        public DadosCabecalhoOs()
        {
            Empresa = "";
            EmpresaCnpj = "";
            Cliente = "";
            ClienteCnpj = "";
            Objetivo = "";
            TecnicoNome = "";
        }

        public static DadosCabecalhoOs DeConfig(AppConfig cfg)
        {
            if (cfg == null) return new DadosCabecalhoOs();
            return new DadosCabecalhoOs
            {
                Empresa = cfg.OsEmpresa ?? "",
                EmpresaCnpj = cfg.OsEmpresaCnpj ?? "",
                Cliente = cfg.OsCliente ?? "",
                ClienteCnpj = cfg.OsClienteCnpj ?? "",
                Objetivo = cfg.OsObjetivo ?? "",
                TecnicoNome = cfg.OsTecnicoNome ?? ""
            };
        }
    }

    public static class VisitReportService
    {
        private const string NsW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly object _osLock = new object();

        public static readonly string[] TiposAtividade = new string[]
        {
            "Educatron",
            "Impressora",
            "Formatação",
            "Reset",
            "Verificação",
            "Garantia",
            "Access Point",
            "Wi-Fi",
            "Rede",
            "Outro"
        };

        private static string SanitizarNome(string nome)
        {
            string s = (nome ?? "Escola").Trim();
            char[] inv = Path.GetInvalidFileNameChars();
            for (int i = 0; i < inv.Length; i++) s = s.Replace(inv[i], '_');
            return string.IsNullOrWhiteSpace(s) ? "Escola" : s;
        }

        public static string ObterPastaOs(string pastaRelatorios)
        {
            return Path.Combine(pastaRelatorios ?? "", "os");
        }

        public static string ObterCaminhoModeloCustom(string pastaRelatorios)
        {
            return Path.Combine(ObterPastaOs(pastaRelatorios), "modelo_os.docx");
        }

        public static bool PossuiModeloCustom(string pastaRelatorios)
        {
            return File.Exists(ObterCaminhoModeloCustom(pastaRelatorios));
        }

        public static void ImportarModeloCustom(string pastaRelatorios, string caminhoOrigemDocx)
        {
            if (string.IsNullOrWhiteSpace(caminhoOrigemDocx) || !File.Exists(caminhoOrigemDocx))
                throw new FileNotFoundException("Arquivo .docx não encontrado.", caminhoOrigemDocx);

            using (FileStream fs = new FileStream(caminhoOrigemDocx, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                if (zip.GetEntry("word/document.xml") == null)
                    throw new InvalidDataException("O arquivo selecionado não é um documento Word (.docx) válido.");
            }

            lock (_osLock)
            {
                string dir = ObterPastaOs(pastaRelatorios);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.Copy(caminhoOrigemDocx, ObterCaminhoModeloCustom(pastaRelatorios), true);
            }
        }

        public static void RemoverModeloCustom(string pastaRelatorios)
        {
            lock (_osLock)
            {
                string p = ObterCaminhoModeloCustom(pastaRelatorios);
                if (File.Exists(p)) File.Delete(p);
            }
        }

        public static string ObterCaminhoRascunho(string pastaRelatorios, string chaveEscola, DateTime data)
        {
            string nome = string.Format("{0}_{1:yyyy-MM-dd}.json", SanitizarNome(chaveEscola), data);
            return Path.Combine(ObterPastaOs(pastaRelatorios), nome);
        }

        public static List<DateTime> ListarDatasRascunhos(string pastaRelatorios, string chaveEscola)
        {
            List<DateTime> datas = new List<DateTime>();
            try
            {
                string dir = ObterPastaOs(pastaRelatorios);
                if (!Directory.Exists(dir)) return datas;
                string prefixo = SanitizarNome(chaveEscola) + "_";
                string[] arqs = Directory.GetFiles(dir, prefixo + "*.json");
                for (int i = 0; i < arqs.Length; i++)
                {
                    string fn = Path.GetFileNameWithoutExtension(arqs[i]);
                    if (fn.Length >= prefixo.Length + 10)
                    {
                        string iso = fn.Substring(prefixo.Length, 10);
                        DateTime dt;
                        if (DateTime.TryParseExact(iso, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                            datas.Add(dt.Date);
                    }
                }
                datas.Sort(delegate(DateTime a, DateTime b) { return b.CompareTo(a); });
            }
            catch { }
            return datas;
        }

        public static RascunhoVisitaOs CarregarRascunho(string pastaRelatorios, string chaveEscola, DateTime data)
        {
            string caminho = ObterCaminhoRascunho(pastaRelatorios, chaveEscola, data);
            lock (_osLock)
            {
                if (!File.Exists(caminho))
                {
                    return new RascunhoVisitaOs
                    {
                        Escola = chaveEscola ?? "",
                        DataIso = data.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                        IncluirNotebooksCsv = true
                    };
                }
                try
                {
                    string json = File.ReadAllText(caminho, Encoding.UTF8);
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    RascunhoVisitaOs r = ser.Deserialize<RascunhoVisitaOs>(json);
                    if (r == null) r = new RascunhoVisitaOs();
                    if (r.Atividades == null) r.Atividades = new List<AtividadeExtraVisita>();
                    if (string.IsNullOrWhiteSpace(r.Escola)) r.Escola = chaveEscola ?? "";
                    if (string.IsNullOrWhiteSpace(r.DataIso)) r.DataIso = data.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                    return r;
                }
                catch
                {
                    return new RascunhoVisitaOs
                    {
                        Escola = chaveEscola ?? "",
                        DataIso = data.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                        IncluirNotebooksCsv = true
                    };
                }
            }
        }

        public static void SalvarRascunho(string pastaRelatorios, RascunhoVisitaOs rascunho)
        {
            if (rascunho == null) return;
            DateTime dt;
            if (!DateTime.TryParseExact(rascunho.DataIso, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                dt = DateTime.Today;

            string dir = ObterPastaOs(pastaRelatorios);
            string caminho = ObterCaminhoRascunho(pastaRelatorios, rascunho.Escola, dt);

            lock (_osLock)
            {
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                string json = ser.Serialize(rascunho);
                string tmp = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                File.WriteAllText(tmp, json, new UTF8Encoding(false));
                if (File.Exists(caminho))
                {
                    try { File.Replace(tmp, caminho, null, true); }
                    catch { File.Delete(caminho); File.Move(tmp, caminho); }
                }
                else
                {
                    File.Move(tmp, caminho);
                }
            }
        }

        public static void AdicionarAtividadeRapida(string pastaRelatorios, string chaveEscola, DateTime data, AtividadeExtraVisita atividade)
        {
            if (string.IsNullOrWhiteSpace(chaveEscola) || atividade == null) return;
            RascunhoVisitaOs r = CarregarRascunho(pastaRelatorios, chaveEscola, data);
            r.Atividades.Add(atividade);
            SalvarRascunho(pastaRelatorios, r);
        }

        public static List<CsvLinha> FiltrarCsvPorData(List<CsvLinha> linhas, DateTime data)
        {
            List<CsvLinha> res = new List<CsvLinha>();
            if (linhas == null) return res;
            string prefixo = data.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            for (int i = 0; i < linhas.Count; i++)
            {
                string dt = (linhas[i].DataColeta ?? "").Trim();
                if (!dt.StartsWith("~") && dt.StartsWith(prefixo, StringComparison.Ordinal))
                    res.Add(linhas[i]);
            }
            return res;
        }

        private static string Qtd2(int n)
        {
            if (n < 0) n = 0;
            return n < 10 ? ("0" + n.ToString(CultureInfo.InvariantCulture)) : n.ToString(CultureInfo.InvariantCulture);
        }

        private static string SemPontoFinal(string s)
        {
            return (s ?? "").Trim().TrimEnd('.');
        }

        public static string GerarTextoVisita(RascunhoVisitaOs rascunho, List<CsvLinha> linhasCsvDoDia, bool formatoTopicos)
        {
            List<CsvLinha> csv = (rascunho != null && rascunho.IncluirNotebooksCsv && linhasCsvDoDia != null)
                ? linhasCsvDoDia
                : new List<CsvLinha>();
            List<AtividadeExtraVisita> extras = (rascunho != null && rascunho.Atividades != null)
                ? rascunho.Atividades
                : new List<AtividadeExtraVisita>();

            if (csv.Count == 0 && extras.Count == 0)
            {
                return formatoTopicos
                    ? "Nenhuma atividade registrada para esta data."
                    : "Em ida até a unidade escolar foi realizada a vistoria técnica de rotina nos equipamentos de informática, sem registro de ocorrências pendentes até o momento.";
            }

            // Agrupa atividades extras por tipo mantendo a ordem de insercao de grupos
            List<AtividadeExtraVisita> grpEducatron = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpImpressora = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpFormatacao = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpReset = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpVerificacao = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpGarantia = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpAp = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpWifi = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpRede = new List<AtividadeExtraVisita>();
            List<AtividadeExtraVisita> grpOutro = new List<AtividadeExtraVisita>();

            for (int i = 0; i < extras.Count; i++)
            {
                AtividadeExtraVisita a = extras[i];
                if (a == null) continue;
                string t = (a.Tipo ?? "Outro").Trim().ToLowerInvariant();
                if (t.Contains("educatron")) grpEducatron.Add(a);
                else if (t.Contains("impressora")) grpImpressora.Add(a);
                else if (t.Contains("forma")) grpFormatacao.Add(a);
                else if (t.Contains("reset")) grpReset.Add(a);
                else if (t.Contains("verif")) grpVerificacao.Add(a);
                else if (t.Contains("garantia") || t.Contains("chamado")) grpGarantia.Add(a);
                else if (t.Contains("access") || t == "ap") grpAp.Add(a);
                else if (t.Contains("wi-fi") || t.Contains("wifi")) grpWifi.Add(a);
                else if (t.Contains("rede")) grpRede.Add(a);
                else grpOutro.Add(a);
            }

            // Estatisticas dos notebooks atendidos no CSV da data
            Dictionary<string, int> modelos = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            List<string> seriaisInserviveis = new List<string>();
            int qtdDefeitos = 0;
            for (int i = 0; i < csv.Count; i++)
            {
                CsvLinha c = csv[i];
                string mod = string.IsNullOrWhiteSpace(c.Modelo) ? "OUTRO" : c.Modelo.Trim();
                modelos[mod] = modelos.ContainsKey(mod) ? (modelos[mod] + 1) : 1;
                if (!string.IsNullOrWhiteSpace(c.Problema))
                {
                    qtdDefeitos++;
                    if (c.Problema.IndexOf("inserv", StringComparison.OrdinalIgnoreCase) >= 0 && HardwareService.SerialEhValido(c.SerialNumber))
                        seriaisInserviveis.Add(c.SerialNumber.Trim());
                }
            }

            if (formatoTopicos)
            {
                StringBuilder sbt = new StringBuilder();
                if (csv.Count > 0)
                {
                    sbt.AppendFormat("- Inventário e adequação de {0} equipamento(s) ({1} com observação/defeito).", Qtd2(csv.Count), Qtd2(qtdDefeitos)).AppendLine();
                    if (seriaisInserviveis.Count > 0)
                        sbt.AppendFormat("- Equipamentos inservíveis (S/N): {0}.", string.Join(", ", seriaisInserviveis.ToArray())).AppendLine();
                }
                for (int i = 0; i < extras.Count; i++)
                {
                    sbt.AppendFormat("- {0}", SemPontoFinal(extras[i].ToString())).AppendLine();
                }
                return sbt.ToString().Trim();
            }

            // MODO FORMAL (6 regras exatas da O.S.)
            List<string> paragrafos = new List<string>();
            Action<string, bool> adicionarBloco = delegate(string corpoFemininoOuMasculino, bool ehPrimeiroFeminino)
            {
                if (string.IsNullOrWhiteSpace(corpoFemininoOuMasculino)) return;
                if (paragrafos.Count == 0)
                {
                    string abertura = ehPrimeiroFeminino
                        ? "Em ida até a unidade escolar foi realizada a "
                        : "Em ida até a unidade escolar foi realizado o ";
                    paragrafos.Add(abertura + corpoFemininoOuMasculino.Trim());
                }
                else
                {
                    paragrafos.Add(corpoFemininoOuMasculino.Trim());
                }
            };

            // 1) Notebooks do CSV
            if (csv.Count > 0)
            {
                List<string> partesMod = new List<string>();
                foreach (KeyValuePair<string, int> kv in modelos)
                    partesMod.Add(string.Format("{0} {1}", Qtd2(kv.Value), kv.Key));

                string listaModelos;
                if (partesMod.Count == 1)
                    listaModelos = partesMod[0];
                else if (partesMod.Count > 1)
                    listaModelos = string.Join(", ", partesMod.GetRange(0, partesMod.Count - 1).ToArray()) + " e " + partesMod[partesMod.Count - 1];
                else
                    listaModelos = "";

                string rotEquip = csv.Count == 1 ? "equipamento" : "equipamentos";
                string txtDef;
                if (qtdDefeitos == 1)
                    txtDef = ", sendo identificada 01 ocorrência de defeito físico ou de uso";
                else if (qtdDefeitos > 1)
                    txtDef = string.Format(", sendo identificadas {0} ocorrências de defeito físico ou de uso", Qtd2(qtdDefeitos));
                else
                    txtDef = ", sem identificação de defeitos físicos pendentes";

                string txtIns = seriaisInserviveis.Count > 0
                    ? string.Format(", com classificação de {0} {1} como inservível (S/N: {2})",
                        Qtd2(seriaisInserviveis.Count),
                        seriaisInserviveis.Count == 1 ? "equipamento" : "equipamentos",
                        string.Join(", ", seriaisInserviveis.ToArray()))
                    : "";

                string corpo = string.Format("verificação técnica, limpeza preventiva e atualização de inventário de {0} {1} ({2}){3}{4}.",
                    Qtd2(csv.Count), rotEquip, listaModelos, txtDef, txtIns);
                if (paragrafos.Count == 0)
                    paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else
                    paragrafos.Add("Realizada a " + corpo);
            }

            // 2) Wi-Fi
            if (grpWifi.Count > 0)
            {
                List<string> dets = DescreverItens(grpWifi);
                string corpo = string.Format("verificação e ajuste de conexão na rede Wi-Fi escolar em {0}.", string.Join(", ", dets.ToArray()));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 3) Educatron
            if (grpEducatron.Count > 0)
            {
                int totalEd = SomarQtd(grpEducatron);
                List<string> dets = DescreverItens(grpEducatron);
                string corpo = totalEd == 1
                    ? string.Format("análise e verificação técnica do equipamento Educatron ({0}).", string.Join(", ", dets.ToArray()))
                    : string.Format("análise e verificação técnica de {0} equipamentos Educatron ({1}).", Qtd2(totalEd), string.Join(", ", dets.ToArray()));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 4) Impressoras
            if (grpImpressora.Count > 0)
            {
                List<string> dets = DescreverItens(grpImpressora);
                string corpo = string.Format("configuração, mapeamento ou manutenção de impressora de rede ({0}).", string.Join(", ", dets.ToArray()));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 5) Formatacoes
            if (grpFormatacao.Count > 0)
            {
                int totalF = SomarQtd(grpFormatacao);
                List<string> dets = DescreverItens(grpFormatacao);
                string corpo = string.Format("formatação e adequação de {0} equipamento(s) ({1}).", Qtd2(totalF), JuntarNatural(dets));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 5b) Resets
            if (grpReset.Count > 0)
            {
                int totalR = SomarQtd(grpReset);
                List<string> dets = DescreverItens(grpReset);
                string corpo = string.Format("reset e adequação de {0} equipamento(s) ({1}).", Qtd2(totalR), JuntarNatural(dets));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizado o " + corpo);
                else paragrafos.Add("Realizado o " + corpo);
            }

            // 5c) Verificacoes tecnicas
            if (grpVerificacao.Count > 0)
            {
                List<string> dets = DescreverItens(grpVerificacao);
                for (int i = 0; i < dets.Count; i++)
                    dets[i] = MinusculaInicialPreservandoSigla(dets[i]);
                string corpo = string.Format("verificação técnica de {0}.", JuntarNatural(dets));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 6) Garantia / Chamados
            if (grpGarantia.Count > 0)
            {
                int totalG = SomarQtd(grpGarantia);
                List<string> dets = DescreverItens(grpGarantia);
                string frase = string.Format("Aberto chamado de garantia junto ao fabricante para {0} equipamento(s) ({1}), aguardando atendimento.",
                    Qtd2(totalG), string.Join(", ", dets.ToArray()));
                if (paragrafos.Count == 0)
                    paragrafos.Add("Em ida até a unidade escolar foi realizada a abertura de chamado de garantia junto ao fabricante para " + string.Format("{0} equipamento(s) ({1}), aguardando atendimento.", Qtd2(totalG), string.Join(", ", dets.ToArray())));
                else
                    paragrafos.Add(frase);
            }

            // 7) Rede (inclui diagnosticos adicionados de Ferramentas em linguagem simples!)
            if (grpRede.Count > 0)
            {
                List<string> dets = DescreverItens(grpRede);
                string corpo = string.Format("verificação de conectividade e acesso à rede na unidade escolar ({0}).", string.Join("; ", dets.ToArray()));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            // 8) Access Points (excecao: linha abaixo de linha AP01 - Sala X)
            if (grpAp.Count > 0)
            {
                int totalAp = SomarQtd(grpAp);
                string intro = (paragrafos.Count == 0)
                    ? string.Format("Em ida até a unidade escolar foi realizada a vistoria técnica e o mapeamento de {0} Access Point(s) (AP), validando a fixação e operacionalidade dos equipamentos:", Qtd2(totalAp))
                    : string.Format("Realizada a vistoria técnica e o mapeamento de {0} Access Point(s) (AP), validando a fixação e operacionalidade dos equipamentos:", Qtd2(totalAp));
                StringBuilder sbAp = new StringBuilder();
                sbAp.AppendLine(intro);
                for (int i = 0; i < grpAp.Count; i++)
                {
                    AtividadeExtraVisita a = grpAp[i];
                    string apNome = !string.IsNullOrWhiteSpace(a.Detalhe) && a.Detalhe.ToUpperInvariant().StartsWith("AP")
                        ? SemPontoFinal(a.Detalhe)
                        : ("AP" + Qtd2(i + 1));
                    string apSala = !string.IsNullOrWhiteSpace(a.Local) ? SemPontoFinal(a.Local) : "Ambiente informado";
                    string apSn = !string.IsNullOrWhiteSpace(a.Serial) ? (" (S/N: " + a.Serial.Trim() + ")") : "";
                    if (apNome.Contains("-"))
                        sbAp.AppendLine(apNome + apSn);
                    else
                        sbAp.AppendLine(string.Format("{0} - {1}{2}", apNome, apSala, apSn));
                }
                paragrafos.Add(sbAp.ToString().TrimEnd());
            }

            // 9) Outros
            if (grpOutro.Count > 0)
            {
                List<string> dets = DescreverItens(grpOutro);
                string corpo = string.Format("execução de atividade complementar de suporte técnico ({0}).", string.Join("; ", dets.ToArray()));
                if (paragrafos.Count == 0) paragrafos.Add("Em ida até a unidade escolar foi realizada a " + corpo);
                else paragrafos.Add("Realizada a " + corpo);
            }

            return string.Join("\r\n\r\n", paragrafos.ToArray());
        }

        private static int SomarQtd(List<AtividadeExtraVisita> lista)
        {
            int s = 0;
            for (int i = 0; i < lista.Count; i++)
                s += Math.Max(1, lista[i].Quantidade);
            return s;
        }

        private static List<string> DescreverItens(List<AtividadeExtraVisita> lista)
        {
            List<string> res = new List<string>();
            HashSet<string> vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < lista.Count; i++)
            {
                AtividadeExtraVisita a = lista[i];
                List<string> p = new List<string>();
                if (!string.IsNullOrWhiteSpace(a.Local)) p.Add(SemPontoFinal(a.Local));
                if (!string.IsNullOrWhiteSpace(a.Detalhe)) p.Add(SemPontoFinal(a.Detalhe));
                if (!string.IsNullOrWhiteSpace(a.Serial)) p.Add("S/N: " + a.Serial.Trim());
                string desc = p.Count > 0 ? string.Join(" - ", p.ToArray()) : "unidade escolar";
                string itemTxt = a.Quantidade > 1
                    ? string.Format("{0} {1}", Qtd2(a.Quantidade), desc)
                    : desc;

                if (string.Equals(desc, "unidade escolar", StringComparison.OrdinalIgnoreCase) && a.Quantidade <= 1)
                {
                    if (!vistos.Add("unidade escolar"))
                        continue;
                }
                else if (!vistos.Add(itemTxt))
                {
                    continue;
                }
                res.Add(itemTxt);
            }
            if (res.Count == 0)
                res.Add("unidade escolar");
            return res;
        }

        private static string JuntarNatural(List<string> itens)
        {
            if (itens == null || itens.Count == 0) return "";
            if (itens.Count == 1) return itens[0];
            if (itens.Count == 2) return itens[0] + " e " + itens[1];
            string[] todosMenosUltimo = new string[itens.Count - 1];
            for (int i = 0; i < itens.Count - 1; i++)
                todosMenosUltimo[i] = itens[i];
            return string.Join(", ", todosMenosUltimo) + " e " + itens[itens.Count - 1];
        }

        private static string MinusculaInicialPreservandoSigla(string texto)
        {
            if (string.IsNullOrWhiteSpace(texto)) return "";
            string t = texto.Trim();
            if (t.Length < 2) return t.ToLowerInvariant();
            string[] siglas = new string[] { "VoIP", "Voips", "VOIP", "DVR", "GOE", "AP", "SSD", "HDMI", "USB", "Wi-Fi", "S/N", "PDF", "PC", "NVR", "TV", "LED", "LCD" };
            for (int i = 0; i < siglas.Length; i++)
            {
                if (t.StartsWith(siglas[i], StringComparison.OrdinalIgnoreCase))
                {
                    if (t.Length == siglas[i].Length || !char.IsLetter(t[siglas[i].Length]))
                        return t;
                }
            }
            if (char.IsUpper(t[0]) && char.IsUpper(t[1]))
                return t;
            return char.ToLowerInvariant(t[0]) + t.Substring(1);
        }

        private static string LimparEmojisEMarcadores(string linha)
        {
            if (string.IsNullOrEmpty(linha)) return "";
            StringBuilder sb = new StringBuilder(linha.Length);
            for (int i = 0; i < linha.Length; i++)
            {
                char c = linha[i];
                if (char.IsSurrogate(c)) continue;
                if (c >= '\u2600' && c <= '\u27BF') continue;
                if (c == '\uFE0F' || c == '\u200D' || c == '\u200B') continue;
                if (c == '\u25AA' || c == '\u25B8' || c == '\u25CF' || c == '\u2022') continue;
                sb.Append(c);
            }
            string s = sb.ToString().Trim();
            s = Regex.Replace(s, @"^\s*(?:[-*•▪▸]+|\d+[\.\)])\s*", "");
            s = Regex.Replace(s, @"\s{2,}", " ").Trim();
            return s;
        }

        public static List<AtividadeExtraVisita> ImportarTextoLivre(string textoBruto)
        {
            List<AtividadeExtraVisita> lista = new List<AtividadeExtraVisita>();
            if (string.IsNullOrWhiteSpace(textoBruto)) return lista;

            string[] linhas = textoBruto.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (int i = 0; i < linhas.Length; i++)
            {
                string limpo = LimparEmojisEMarcadores(linhas[i]);
                if (string.IsNullOrWhiteSpace(limpo)) continue;

                int qtd = 1;
                Match mQtd = Regex.Match(limpo, @"(?:,?\s*(?:quantidade|qtd|qtde|quant)\.?\s*[:=]?\s*(\d+))", RegexOptions.IgnoreCase);
                if (mQtd.Success)
                {
                    int qParsed;
                    if (int.TryParse(mQtd.Groups[1].Value, out qParsed) && qParsed > 0) qtd = qParsed;
                    limpo = (limpo.Substring(0, mQtd.Index) + limpo.Substring(mQtd.Index + mQtd.Length)).Trim();
                }
                else
                {
                    Match mX = Regex.Match(limpo, @"(?:^|\s)(\d{1,3})\s*[xX]\b");
                    if (mX.Success)
                    {
                        int qParsed;
                        if (int.TryParse(mX.Groups[1].Value, out qParsed) && qParsed > 0) qtd = qParsed;
                        limpo = (limpo.Substring(0, mX.Index) + " " + limpo.Substring(mX.Index + mX.Length)).Trim();
                    }
                    else
                    {
                        Match mPar = Regex.Match(limpo, @"\((\d{1,3})\)");
                        if (mPar.Success)
                        {
                            int qParsed;
                            if (int.TryParse(mPar.Groups[1].Value, out qParsed) && qParsed > 0) qtd = qParsed;
                            limpo = (limpo.Substring(0, mPar.Index) + " " + limpo.Substring(mPar.Index + mPar.Length)).Trim();
                        }
                    }
                }

                string serial = "";
                Match mSn = Regex.Match(limpo, @"(?:,?\s*(?:s/n|serial|sn)\s*[:#]?\s*([A-Za-z0-9\-]{5,}))", RegexOptions.IgnoreCase);
                if (mSn.Success)
                {
                    serial = mSn.Groups[1].Value.Trim().ToUpperInvariant();
                    limpo = (limpo.Substring(0, mSn.Index) + limpo.Substring(mSn.Index + mSn.Length)).Trim();
                }

                limpo = limpo.Trim().Trim(',', ';', '.', '-').Trim();
                limpo = Regex.Replace(limpo, @"\s{2,}", " ");
                if (string.IsNullOrWhiteSpace(limpo)) continue;

                string lower = limpo.ToLowerInvariant();
                string tipo = "Outro";
                string local = "";
                string detalhe = limpo;

                Match mAp = Regex.Match(limpo, @"^(AP\s*\d+)\s*[-–]\s*(.+)$", RegexOptions.IgnoreCase);
                if (mAp.Success)
                {
                    tipo = "Access Point";
                    detalhe = mAp.Groups[1].Value.Replace(" ", "").ToUpperInvariant();
                    local = mAp.Groups[2].Value.Trim();
                }
                else if (lower.Contains("access point"))
                {
                    tipo = "Access Point";
                }
                else if (lower.Contains("format") || lower.Contains("reinstal"))
                {
                    tipo = "Formatação";
                    detalhe = Regex.Replace(limpo, @"^(?:formatar|formatação\s+de|formatacao\s+de|reinstalar|reinstalação\s+de|reinstalacao\s+de)\s+", "", RegexOptions.IgnoreCase).Trim();
                }
                else if (lower.Contains("reset"))
                {
                    tipo = "Reset";
                    detalhe = Regex.Replace(limpo, @"^(?:reset\s+de|resetar|reset)\s+", "", RegexOptions.IgnoreCase).Trim();
                }
                else if (lower.Contains("educatron"))
                {
                    tipo = "Educatron";
                }
                else if (lower.Contains("impressora") || lower.Contains("spooler"))
                {
                    tipo = "Impressora";
                }
                else if (lower.Contains("garantia") || lower.Contains("chamado"))
                {
                    tipo = "Garantia";
                }
                else if (lower.Contains("wi-fi") || lower.Contains("wifi"))
                {
                    tipo = "Wi-Fi";
                }
                else if (Regex.IsMatch(lower, @"^(?:favor\s+verificar|por\s+favor\s+verificar|verificar|checar|avaliar)\b")
                    || lower.Contains("cotação") || lower.Contains("cotacao")
                    || lower.Contains("voip") || lower.Contains("dvr") || lower.Contains("monitor"))
                {
                    tipo = "Verificação";
                    detalhe = Regex.Replace(limpo, @"^(?:favor\s+verificar|por\s+favor\s+verificar|verificar|checar|avaliar)\s+", "", RegexOptions.IgnoreCase).Trim();
                }
                else if (lower.Contains("rede") || lower.Contains("internet") || lower.Contains("switch") || lower.Contains("roteador"))
                {
                    tipo = "Rede";
                }

                lista.Add(new AtividadeExtraVisita
                {
                    Tipo = tipo,
                    Local = local,
                    Serial = serial,
                    Quantidade = qtd,
                    Detalhe = detalhe
                });
            }

            return lista;
        }

        public static string MontarPromptParaIA(string nomeEscola, DateTime data, RascunhoVisitaOs rascunho, List<CsvLinha> csvDoDia, string textoAtualPreview)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("Reescreva as anotações de atendimento abaixo como uma Ordem de Serviço (O.S.) técnica formal em português, seguindo exatamente estas regras:");
            sb.AppendLine("1. Abertura obrigatória: comece com \"Em ida até a unidade escolar foi realizada a...\" (ou variação de gênero/número como \"foi realizado o...\").");
            sb.AppendLine("2. Formato em texto corrido: sem listas com marcadores (• ou -), sem emojis e sem quebras em tópicos.");
            sb.AppendLine("3. Início dos parágrafos seguintes: cada novo bloco deve começar de forma direta e impessoal no particípio (\"Realizada a...\", \"Realizado o...\", \"Aberto chamado...\").");
            sb.AppendLine("4. Agrupamento por tipo de atividade: consolide tarefas da mesma natureza no mesmo parágrafo, preservando números de série (S/N), locais, nomes citados e quantidades com zero à esquerda até 09 (ex.: 01, 02, 04, 07).");
            sb.AppendLine("5. Tom técnico, objetivo e formal em terceira pessoa, pronto para colar na O.S.");
            sb.AppendLine("6. Exceção específica para Access Points: quando houver mapeamento de vários APs, liste linha abaixo de linha no formato \"AP01 - Sala X\".");
            sb.AppendLine();
            sb.AppendFormat("Unidade escolar: {0}", string.IsNullOrWhiteSpace(nomeEscola) ? "Unidade Escolar" : nomeEscola.Trim()).AppendLine();
            sb.AppendFormat("Data da visita: {0:dd/MM/yyyy}", data).AppendLine();
            sb.AppendLine();

            if (rascunho != null && rascunho.IncluirNotebooksCsv && csvDoDia != null && csvDoDia.Count > 0)
            {
                Dictionary<string, int> modelos = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                List<string> inserviveis = new List<string>();
                int defeitos = 0;
                for (int i = 0; i < csvDoDia.Count; i++)
                {
                    CsvLinha c = csvDoDia[i];
                    string mod = string.IsNullOrWhiteSpace(c.Modelo) ? "OUTRO" : c.Modelo.Trim();
                    modelos[mod] = modelos.ContainsKey(mod) ? (modelos[mod] + 1) : 1;
                    if (!string.IsNullOrWhiteSpace(c.Problema))
                    {
                        defeitos++;
                        if (c.Problema.IndexOf("inserv", StringComparison.OrdinalIgnoreCase) >= 0 && HardwareService.SerialEhValido(c.SerialNumber))
                            inserviveis.Add(c.SerialNumber.Trim());
                    }
                }
                List<string> pMod = new List<string>();
                foreach (KeyValuePair<string, int> kv in modelos)
                    pMod.Add(string.Format("{0}x {1}", Qtd2(kv.Value), kv.Key));

                sb.AppendLine("Notebooks coletados no CSV desta data:");
                sb.AppendFormat("Total: {0} equipamento(s) ({1}) | Com defeito/obs: {2}", Qtd2(csvDoDia.Count), string.Join(", ", pMod.ToArray()), Qtd2(defeitos)).AppendLine();
                if (inserviveis.Count > 0)
                    sb.AppendFormat("Inservíveis (S/N): {0}", string.Join(", ", inserviveis.ToArray())).AppendLine();
                sb.AppendLine();
            }

            if (rascunho != null && rascunho.Atividades != null && rascunho.Atividades.Count > 0)
            {
                sb.AppendLine("Atividades anotadas:");
                for (int i = 0; i < rascunho.Atividades.Count; i++)
                    sb.AppendLine(rascunho.Atividades[i].ToString());
            }
            else if (!string.IsNullOrWhiteSpace(textoAtualPreview))
            {
                sb.AppendLine("Rascunho atual:");
                sb.AppendLine(textoAtualPreview.Trim());
            }
            else
            {
                sb.AppendLine("Atividades anotadas: (cole aqui suas anotações de campo)");
            }

            sb.AppendLine();
            sb.Append("Retorne apenas o texto final da O.S., pronto para colar no documento.");
            return sb.ToString();
        }

        public static void ExportarDocxVisita(
            string caminhoDestino,
            string pastaRelatorios,
            DadosCabecalhoOs cab,
            string nomeEscola,
            DateTime dataVisita,
            string descricaoTexto)
        {
            if (cab == null) cab = new DadosCabecalhoOs();
            string dataBr = dataVisita.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

            string modeloCustom = ObterCaminhoModeloCustom(pastaRelatorios);
            if (File.Exists(modeloCustom))
            {
                ExportarDocxViaTemplate(modeloCustom, caminhoDestino, cab, nomeEscola, dataBr, descricaoTexto);
                return;
            }

            ExportarDocxPadraoNeutro(caminhoDestino, cab, nomeEscola, dataBr, descricaoTexto);
        }

        private static void ExportarDocxViaTemplate(
            string templatePath,
            string destinoPath,
            DadosCabecalhoOs cab,
            string nomeEscola,
            string dataBr,
            string descricaoTexto)
        {
            Dictionary<string, string> mapa = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            mapa["{{ESCOLA}}"] = nomeEscola ?? "";
            mapa["{{DATA}}"] = dataBr ?? "";
            mapa["{{TECNICO}}"] = cab.TecnicoNome ?? "";
            mapa["{{EMPRESA}}"] = cab.Empresa ?? "";
            mapa["{{CNPJ_EMPRESA}}"] = cab.EmpresaCnpj ?? "";
            mapa["{{CLIENTE}}"] = cab.Cliente ?? "";
            mapa["{{CNPJ_CLIENTE}}"] = cab.ClienteCnpj ?? "";
            mapa["{{OBJETIVO}}"] = cab.Objetivo ?? "";

            string tmp = destinoPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (FileStream fsIn = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (ZipArchive zipIn = new ZipArchive(fsIn, ZipArchiveMode.Read))
                using (FileStream fsOut = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                using (ZipArchive zipOut = new ZipArchive(fsOut, ZipArchiveMode.Create))
                {
                    foreach (ZipArchiveEntry entryIn in zipIn.Entries)
                    {
                        ZipArchiveEntry entryOut = zipOut.CreateEntry(entryIn.FullName, CompressionLevel.Optimal);
                        using (Stream sOut = entryOut.Open())
                        {
                            if (string.Equals(entryIn.FullName.Replace('\\', '/'), "word/document.xml", StringComparison.OrdinalIgnoreCase))
                            {
                                XmlDocument doc = new XmlDocument();
                                doc.XmlResolver = null;
                                using (Stream sIn = entryIn.Open()) doc.Load(sIn);

                                XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
                                ns.AddNamespace("w", NsW);

                                XmlNodeList paras = doc.SelectNodes("//w:p", ns);
                                List<XmlNode> listaParas = new List<XmlNode>();
                                if (paras != null) foreach (XmlNode pn in paras) listaParas.Add(pn);

                                for (int i = 0; i < listaParas.Count; i++)
                                {
                                    XmlNode p = listaParas[i];
                                    string textoP = ExtrairTextoParagrafo(p, ns);
                                    if (string.IsNullOrEmpty(textoP) || textoP.IndexOf("{{", StringComparison.Ordinal) < 0)
                                        continue;

                                    if (textoP.IndexOf("{{DESCRICAO}}", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        ExpandirPlaceholderDescricao(doc, p, ns, descricaoTexto ?? "");
                                    }
                                    else
                                    {
                                        string novo = textoP;
                                        foreach (KeyValuePair<string, string> kv in mapa)
                                            novo = ReplaceIgnoreCase(novo, kv.Key, kv.Value);
                                        SubstituirTextoParagrafo(doc, p, ns, novo);
                                    }
                                }

                                byte[] xmlBytes = SerializarXml(doc);
                                sOut.Write(xmlBytes, 0, xmlBytes.Length);
                            }
                            else
                            {
                                using (Stream sIn = entryIn.Open()) sIn.CopyTo(sOut);
                            }
                        }
                    }
                }

                if (File.Exists(destinoPath))
                {
                    try { File.Replace(tmp, destinoPath, null, true); }
                    catch { File.Delete(destinoPath); File.Move(tmp, destinoPath); }
                }
                else
                {
                    File.Move(tmp, destinoPath);
                }
            }
            catch
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                throw;
            }
        }

        private static string ReplaceIgnoreCase(string input, string search, string replacement)
        {
            if (string.IsNullOrEmpty(input) || string.IsNullOrEmpty(search)) return input;
            int idx = input.IndexOf(search, StringComparison.OrdinalIgnoreCase);
            while (idx >= 0)
            {
                input = input.Substring(0, idx) + (replacement ?? "") + input.Substring(idx + search.Length);
                idx = input.IndexOf(search, idx + (replacement ?? "").Length, StringComparison.OrdinalIgnoreCase);
            }
            return input;
        }

        private static string ExtrairTextoParagrafo(XmlNode p, XmlNamespaceManager ns)
        {
            StringBuilder sb = new StringBuilder();
            XmlNodeList ts = p.SelectNodes(".//w:t", ns);
            if (ts != null)
                foreach (XmlNode t in ts) sb.Append(t.InnerText ?? "");
            return sb.ToString();
        }

        private static void SubstituirTextoParagrafo(XmlDocument doc, XmlNode p, XmlNamespaceManager ns, string novoTexto)
        {
            XmlNodeList ts = p.SelectNodes(".//w:t", ns);
            if (ts != null && ts.Count > 0)
            {
                XmlElement first = (XmlElement)ts[0];
                first.SetAttribute("xml:space", "preserve");
                first.InnerText = LimparXml(novoTexto ?? "");
                for (int i = 1; i < ts.Count; i++)
                    ts[i].InnerText = "";
                return;
            }
            XmlElement r = doc.CreateElement("w", "r", NsW);
            XmlElement t = doc.CreateElement("w", "t", NsW);
            t.SetAttribute("xml:space", "preserve");
            t.InnerText = LimparXml(novoTexto ?? "");
            r.AppendChild(t);
            p.AppendChild(r);
        }

        private static void ExpandirPlaceholderDescricao(XmlDocument doc, XmlNode pOriginal, XmlNamespaceManager ns, string descricao)
        {
            string norm = (descricao ?? "").Replace("\r\n", "\n").Replace("\r", "\n");
            string[] linhas = norm.Split('\n');
            XmlNode parent = pOriginal.ParentNode;
            if (parent == null) return;

            for (int i = 0; i < linhas.Length; i++)
            {
                XmlNode cloneP = pOriginal.CloneNode(true);
                SubstituirTextoParagrafo(doc, cloneP, ns, linhas[i]);
                parent.InsertBefore(cloneP, pOriginal);
            }
            parent.RemoveChild(pOriginal);
        }

        private static void ExportarDocxPadraoNeutro(
            string caminhoDestino,
            DadosCabecalhoOs cab,
            string nomeEscola,
            string dataBr,
            string descricaoTexto)
        {
            XmlDocument doc = new XmlDocument();
            doc.AppendChild(doc.CreateXmlDeclaration("1.0", "UTF-8", "yes"));
            XmlElement document = doc.CreateElement("w", "document", NsW);
            document.SetAttribute("xmlns:w", NsW);
            doc.AppendChild(document);

            XmlElement body = doc.CreateElement("w", "body", NsW);
            document.AppendChild(body);

            // Titulo minimalista e elegante para impressao
            body.AppendChild(CriarParagrafoWord(doc, "RELATÓRIO DE VISITA TÉCNICA EM TI", true, 26, "center", 160));

            // Tabela principal minimalista (otima para impressao em P&B ou colorido)
            XmlElement tbl = doc.CreateElement("w", "tbl", NsW);
            XmlElement tblPr = doc.CreateElement("w", "tblPr", NsW);
            XmlElement tblW = doc.CreateElement("w", "tblW", NsW);
            tblW.SetAttribute("w", NsW, "9600");
            tblW.SetAttribute("type", NsW, "dxa");
            tblPr.AppendChild(tblW);
            XmlElement borders = doc.CreateElement("w", "tblBorders", NsW);
            string[] lados = new string[] { "top", "left", "bottom", "right", "insideH", "insideV" };
            for (int i = 0; i < lados.Length; i++)
            {
                XmlElement b = doc.CreateElement("w", lados[i], NsW);
                b.SetAttribute("val", NsW, "single");
                b.SetAttribute("sz", NsW, (lados[i] == "top" || lados[i] == "bottom" || lados[i] == "left" || lados[i] == "right") ? "6" : "4");
                b.SetAttribute("space", NsW, "0");
                b.SetAttribute("color", NsW, (lados[i] == "top" || lados[i] == "bottom" || lados[i] == "left" || lados[i] == "right") ? "334155" : "CBD5E1");
                borders.AppendChild(b);
            }
            tblPr.AppendChild(borders);
            tbl.AppendChild(tblPr);

            // Cabecalho Prestador / Cliente
            tbl.AppendChild(CriarLinhaTabela2(doc, "DADOS DA EMPRESA PRESTADORA", "DADOS DO CLIENTE", true));
            tbl.AppendChild(CriarLinhaTabela2(doc,
                "Empresa: " + (string.IsNullOrWhiteSpace(cab.Empresa) ? "—" : cab.Empresa),
                "Cliente / Unidade: " + (string.IsNullOrWhiteSpace(cab.Cliente) ? "—" : cab.Cliente),
                false));
            tbl.AppendChild(CriarLinhaTabela2(doc,
                "CNPJ: " + (string.IsNullOrWhiteSpace(cab.EmpresaCnpj) ? "—" : cab.EmpresaCnpj),
                "CNPJ: " + (string.IsNullOrWhiteSpace(cab.ClienteCnpj) ? "—" : cab.ClienteCnpj),
                false));

            string objTexto = string.IsNullOrWhiteSpace(cab.Objetivo)
                ? "Realizar atendimento técnico em campo conforme demanda da unidade escolar."
                : cab.Objetivo;
            tbl.AppendChild(CriarLinhaTabelaSpan2(doc, "Objetivo da Visita: " + objTexto, false));
            tbl.AppendChild(CriarLinhaTabelaSpan2(doc, "DADOS DA VISITA", true));
            tbl.AppendChild(CriarLinhaTabelaSpan2(doc, "Nome da Escola: " + (nomeEscola ?? ""), false));
            tbl.AppendChild(CriarLinhaTabelaSpan2(doc, "Data da Visita: " + (dataBr ?? ""), false));
            tbl.AppendChild(CriarLinhaTabelaSpan2(doc, "DESCRIÇÃO DO SERVIÇO REALIZADO", true));

            // Corpo da descricao (multiplas linhas viram paragrafos limpos dentro da celula)
            XmlElement trDesc = doc.CreateElement("w", "tr", NsW);
            XmlElement tcDesc = CriarCelulaWord(doc, 9600, 2, false);
            string[] linhasDesc = (descricaoTexto ?? "").Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
            for (int i = 0; i < linhasDesc.Length; i++)
                tcDesc.AppendChild(CriarParagrafoWord(doc, linhasDesc[i], false, 20, "left", 80));
            tcDesc.AppendChild(CriarParagrafoWord(doc, "", false, 16, "left", 40));
            trDesc.AppendChild(tcDesc);
            tbl.AppendChild(trDesc);

            // Linhas pautadas finas abaixo da descricao (fiel ao modelo oficial para anotacoes/assinatura impressa)
            int qtdPautas = Math.Max(4, 10 - Math.Min(6, linhasDesc.Length));
            for (int p = 0; p < qtdPautas; p++)
            {
                XmlElement trPauta = doc.CreateElement("w", "tr", NsW);
                XmlElement trPr = doc.CreateElement("w", "trPr", NsW);
                XmlElement trH = doc.CreateElement("w", "trHeight", NsW);
                trH.SetAttribute("val", NsW, "340");
                trPr.AppendChild(trH);
                trPauta.AppendChild(trPr);
                XmlElement tcPauta = CriarCelulaWord(doc, 9600, 2, false);
                tcPauta.AppendChild(CriarParagrafoWord(doc, "", false, 18, "left", 0));
                trPauta.AppendChild(tcPauta);
                tbl.AppendChild(trPauta);
            }
            body.AppendChild(tbl);

            // Bloco de assinaturas perfeitamente alinhado (tabela sem bordas laterais, apenas linha de assinatura)
            body.AppendChild(CriarParagrafoWord(doc, "", false, 16, "left", 160));
            body.AppendChild(CriarParagrafoWord(doc, "ASSINATURAS", true, 20, "left", 120));

            XmlElement tblAss = doc.CreateElement("w", "tbl", NsW);
            XmlElement tblAssPr = doc.CreateElement("w", "tblPr", NsW);
            XmlElement tblAssW = doc.CreateElement("w", "tblW", NsW);
            tblAssW.SetAttribute("w", NsW, "9600");
            tblAssW.SetAttribute("type", NsW, "dxa");
            tblAssPr.AppendChild(tblAssW);
            XmlElement bAssNone = doc.CreateElement("w", "tblBorders", NsW);
            for (int i = 0; i < lados.Length; i++)
            {
                XmlElement b = doc.CreateElement("w", lados[i], NsW);
                b.SetAttribute("val", NsW, "none");
                bAssNone.AppendChild(b);
            }
            tblAssPr.AppendChild(bAssNone);
            tblAss.AppendChild(tblAssPr);

            tblAss.AppendChild(CriarLinhaAssinaturaTitulo(doc, "Responsável pela Escola:", "Técnico Responsável:"));
            tblAss.AppendChild(CriarLinhaAssinaturaCampo(doc, "Nome:", "", "Nome:", cab.TecnicoNome ?? ""));
            tblAss.AppendChild(CriarLinhaAssinaturaCampo(doc, "Assinatura:", "", "Assinatura:", ""));
            body.AppendChild(tblAss);

            // Page size A4
            XmlElement sectPr = doc.CreateElement("w", "sectPr", NsW);
            XmlElement pgSz = doc.CreateElement("w", "pgSz", NsW);
            pgSz.SetAttribute("w", NsW, "11906");
            pgSz.SetAttribute("h", NsW, "16838");
            sectPr.AppendChild(pgSz);
            XmlElement pgMar = doc.CreateElement("w", "pgMar", NsW);
            pgMar.SetAttribute("top", NsW, "900");
            pgMar.SetAttribute("right", NsW, "1000");
            pgMar.SetAttribute("bottom", NsW, "900");
            pgMar.SetAttribute("left", NsW, "1000");
            sectPr.AppendChild(pgMar);
            body.AppendChild(sectPr);

            string contentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                "</Types>";

            string rootRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                "</Relationships>";

            string tmp = caminhoDestino + "." + Guid.NewGuid().ToString("N") + ".tmp";
            using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                EscreverTextoZip(zip, "[Content_Types].xml", contentTypes);
                EscreverTextoZip(zip, "_rels/.rels", rootRels);
                ZipArchiveEntry eDoc = zip.CreateEntry("word/document.xml", CompressionLevel.Optimal);
                byte[] bDoc = SerializarXml(doc);
                using (Stream st = eDoc.Open()) st.Write(bDoc, 0, bDoc.Length);
            }

            if (File.Exists(caminhoDestino))
            {
                try { File.Replace(tmp, caminhoDestino, null, true); }
                catch { File.Delete(caminhoDestino); File.Move(tmp, caminhoDestino); }
            }
            else
            {
                File.Move(tmp, caminhoDestino);
            }
        }

        private static XmlElement CriarLinhaTabela2(XmlDocument doc, string esq, string dir, bool cabecalho)
        {
            XmlElement tr = doc.CreateElement("w", "tr", NsW);
            XmlElement c1 = CriarCelulaWord(doc, 4800, 1, cabecalho);
            c1.AppendChild(CriarParagrafoWord(doc, esq, cabecalho, 18, "left", 40));
            XmlElement c2 = CriarCelulaWord(doc, 4800, 1, cabecalho);
            c2.AppendChild(CriarParagrafoWord(doc, dir, cabecalho, 18, "left", 40));
            tr.AppendChild(c1);
            tr.AppendChild(c2);
            return tr;
        }

        private static XmlElement CriarLinhaTabelaSpan2(XmlDocument doc, string texto, bool cabecalho)
        {
            XmlElement tr = doc.CreateElement("w", "tr", NsW);
            XmlElement c = CriarCelulaWord(doc, 9600, 2, cabecalho);
            c.AppendChild(CriarParagrafoWord(doc, texto, cabecalho, 18, "left", 40));
            tr.AppendChild(c);
            return tr;
        }

        private static XmlElement CriarLinhaAssinaturaTitulo(XmlDocument doc, string esq, string dir)
        {
            XmlElement tr = doc.CreateElement("w", "tr", NsW);
            XmlElement c1 = CriarCelulaAssinatura(doc, 4600, false);
            c1.AppendChild(CriarParagrafoWord(doc, esq, true, 18, "left", 60));
            XmlElement cSep = CriarCelulaAssinatura(doc, 400, false);
            cSep.AppendChild(CriarParagrafoWord(doc, "", false, 16, "left", 0));
            XmlElement c2 = CriarCelulaAssinatura(doc, 4600, false);
            c2.AppendChild(CriarParagrafoWord(doc, dir, true, 18, "left", 60));
            tr.AppendChild(c1);
            tr.AppendChild(cSep);
            tr.AppendChild(c2);
            return tr;
        }

        private static XmlElement CriarLinhaAssinaturaCampo(XmlDocument doc, string rotEsq, string valEsq, string rotDir, string valDir)
        {
            XmlElement tr = doc.CreateElement("w", "tr", NsW);
            XmlElement trPr = doc.CreateElement("w", "trPr", NsW);
            XmlElement trH = doc.CreateElement("w", "trHeight", NsW);
            trH.SetAttribute("val", NsW, "460");
            trPr.AppendChild(trH);
            tr.AppendChild(trPr);

            string txtEsq = string.IsNullOrWhiteSpace(valEsq) ? rotEsq : (rotEsq + " " + valEsq.Trim());
            string txtDir = string.IsNullOrWhiteSpace(valDir) ? rotDir : (rotDir + " " + valDir.Trim());

            XmlElement c1 = CriarCelulaAssinatura(doc, 4600, true);
            c1.AppendChild(CriarParagrafoWord(doc, txtEsq, false, 18, "left", 20));
            XmlElement cSep = CriarCelulaAssinatura(doc, 400, false);
            cSep.AppendChild(CriarParagrafoWord(doc, "", false, 16, "left", 0));
            XmlElement c2 = CriarCelulaAssinatura(doc, 4600, true);
            c2.AppendChild(CriarParagrafoWord(doc, txtDir, false, 18, "left", 20));
            tr.AppendChild(c1);
            tr.AppendChild(cSep);
            tr.AppendChild(c2);
            return tr;
        }

        private static XmlElement CriarCelulaAssinatura(XmlDocument doc, int larguraDxa, bool bordaInferior)
        {
            XmlElement tc = doc.CreateElement("w", "tc", NsW);
            XmlElement tcPr = doc.CreateElement("w", "tcPr", NsW);
            XmlElement tcW = doc.CreateElement("w", "tcW", NsW);
            tcW.SetAttribute("w", NsW, larguraDxa.ToString(CultureInfo.InvariantCulture));
            tcW.SetAttribute("type", NsW, "dxa");
            tcPr.AppendChild(tcW);

            XmlElement vAlign = doc.CreateElement("w", "vAlign", NsW);
            vAlign.SetAttribute("val", NsW, "bottom");
            tcPr.AppendChild(vAlign);

            XmlElement borders = doc.CreateElement("w", "tcBorders", NsW);
            string[] lados = new string[] { "top", "left", "right", "bottom" };
            for (int i = 0; i < lados.Length; i++)
            {
                XmlElement b = doc.CreateElement("w", lados[i], NsW);
                if (lados[i] == "bottom" && bordaInferior)
                {
                    b.SetAttribute("val", NsW, "single");
                    b.SetAttribute("sz", NsW, "6");
                    b.SetAttribute("space", NsW, "0");
                    b.SetAttribute("color", NsW, "64748B");
                }
                else
                {
                    b.SetAttribute("val", NsW, "none");
                }
                borders.AppendChild(b);
            }
            tcPr.AppendChild(borders);

            XmlElement mar = doc.CreateElement("w", "tcMar", NsW);
            string[] mSides = new string[] { "top", "bottom", "left", "right" };
            for (int i = 0; i < mSides.Length; i++)
            {
                XmlElement m = doc.CreateElement("w", mSides[i], NsW);
                m.SetAttribute("w", NsW, (mSides[i] == "top" ? "100" : (mSides[i] == "bottom" ? "40" : "20")));
                m.SetAttribute("type", NsW, "dxa");
                mar.AppendChild(m);
            }
            tcPr.AppendChild(mar);
            tc.AppendChild(tcPr);
            return tc;
        }

        private static XmlElement CriarCelulaWord(XmlDocument doc, int larguraDxa, int gridSpan, bool sombreado)
        {
            XmlElement tc = doc.CreateElement("w", "tc", NsW);
            XmlElement tcPr = doc.CreateElement("w", "tcPr", NsW);
            XmlElement tcW = doc.CreateElement("w", "tcW", NsW);
            tcW.SetAttribute("w", NsW, larguraDxa.ToString(CultureInfo.InvariantCulture));
            tcW.SetAttribute("type", NsW, "dxa");
            tcPr.AppendChild(tcW);
            if (gridSpan > 1)
            {
                XmlElement gs = doc.CreateElement("w", "gridSpan", NsW);
                gs.SetAttribute("val", NsW, gridSpan.ToString(CultureInfo.InvariantCulture));
                tcPr.AppendChild(gs);
            }
            if (sombreado)
            {
                XmlElement shd = doc.CreateElement("w", "shd", NsW);
                shd.SetAttribute("val", NsW, "clear");
                shd.SetAttribute("color", NsW, "auto");
                shd.SetAttribute("fill", NsW, "F1F5F9");
                tcPr.AppendChild(shd);
            }
            XmlElement mar = doc.CreateElement("w", "tcMar", NsW);
            string[] mSides = new string[] { "top", "bottom", "left", "right" };
            for (int i = 0; i < mSides.Length; i++)
            {
                XmlElement m = doc.CreateElement("w", mSides[i], NsW);
                m.SetAttribute("w", NsW, (i < 2 ? "60" : "100"));
                m.SetAttribute("type", NsW, "dxa");
                mar.AppendChild(m);
            }
            tcPr.AppendChild(mar);
            tc.AppendChild(tcPr);
            return tc;
        }

        private static XmlElement CriarParagrafoWord(XmlDocument doc, string texto, bool negrito, int tamHalfPt, string align, int spaceAfter)
        {
            XmlElement p = doc.CreateElement("w", "p", NsW);
            XmlElement pPr = doc.CreateElement("w", "pPr", NsW);
            if (!string.IsNullOrEmpty(align))
            {
                XmlElement jc = doc.CreateElement("w", "jc", NsW);
                jc.SetAttribute("val", NsW, align);
                pPr.AppendChild(jc);
            }
            XmlElement sp = doc.CreateElement("w", "spacing", NsW);
            sp.SetAttribute("after", NsW, spaceAfter.ToString(CultureInfo.InvariantCulture));
            pPr.AppendChild(sp);
            p.AppendChild(pPr);

            XmlElement r = doc.CreateElement("w", "r", NsW);
            XmlElement rPr = doc.CreateElement("w", "rPr", NsW);
            XmlElement rf = doc.CreateElement("w", "rFonts", NsW);
            rf.SetAttribute("ascii", NsW, "Calibri");
            rf.SetAttribute("hAnsi", NsW, "Calibri");
            rPr.AppendChild(rf);
            if (negrito) rPr.AppendChild(doc.CreateElement("w", "b", NsW));
            XmlElement sz = doc.CreateElement("w", "sz", NsW);
            sz.SetAttribute("val", NsW, tamHalfPt.ToString(CultureInfo.InvariantCulture));
            rPr.AppendChild(sz);
            r.AppendChild(rPr);

            XmlElement t = doc.CreateElement("w", "t", NsW);
            string limpo = LimparXml(texto ?? "");
            if (limpo.Length > 0 && (limpo[0] == ' ' || limpo[limpo.Length - 1] == ' '))
                t.SetAttribute("xml:space", "preserve");
            t.InnerText = limpo;
            r.AppendChild(t);
            p.AppendChild(r);
            return p;
        }

        private static void EscreverTextoZip(ZipArchive zip, string nome, string conteudo)
        {
            ZipArchiveEntry e = zip.CreateEntry(nome, CompressionLevel.Optimal);
            byte[] b = Encoding.UTF8.GetBytes(conteudo);
            using (Stream st = e.Open()) st.Write(b, 0, b.Length);
        }

        private static byte[] SerializarXml(XmlDocument doc)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                XmlWriterSettings ws = new XmlWriterSettings();
                ws.Encoding = new UTF8Encoding(false);
                ws.Indent = false;
                using (XmlWriter xw = XmlWriter.Create(ms, ws)) doc.Save(xw);
                return ms.ToArray();
            }
        }

        private static string LimparXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\t' || c == '\n' || c == '\r' || c >= 0x20) sb.Append(c);
            }
            return sb.ToString();
        }
    }
}
