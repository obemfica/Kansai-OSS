using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace Kansai
{
    public enum StatusConferenciaXlsx
    {
        NaoVinculada = 0,
        Conferido = 1,
        MudouStatusOuHost = 2,
        Novo = 3,
        Pendente = 4
    }

    public class RegistroPlanilhaOficial
    {
        public int NumeroLinhaExcel { get; set; }
        public string Cie { get; set; }
        public string Ure { get; set; }
        public string Ambiente { get; set; }
        public string Categoria { get; set; }
        public string Fabricante { get; set; }
        public string Modelo { get; set; }
        public string Hostname { get; set; }
        public string SerialNumber { get; set; }
        public string IdControle { get; set; }
        public string StatusEquipamento { get; set; }
        public string AvaliacaoTecnica { get; set; }
        public string Descricao { get; set; }
        public string DataChamado { get; set; }
        public string NumeroChamado { get; set; }
        public string DataVisita { get; set; }
        public string Tecnico { get; set; }
        public string StatusVisita { get; set; }
        public string Observacoes { get; set; }
        public string CorLinhaXlsx { get; set; }
        public bool EhComputadorWindows { get; set; }

        public RegistroPlanilhaOficial()
        {
            Cie = "";
            Ure = "";
            Ambiente = "";
            Categoria = "";
            Fabricante = "";
            Modelo = "";
            Hostname = "";
            SerialNumber = "";
            IdControle = "";
            StatusEquipamento = "";
            AvaliacaoTecnica = "";
            Descricao = "";
            DataChamado = "";
            NumeroChamado = "";
            DataVisita = "";
            Tecnico = "";
            StatusVisita = "";
            Observacoes = "";
            CorLinhaXlsx = "";
        }
    }

    public class ResultadoLoteSyncXlsx
    {
        public int Processados { get; set; }
        public int Conferidos { get; set; }
        public int Alterados { get; set; }
        public int Novos { get; set; }
        public int IgnoradosSemSerial { get; set; }
        public string Erro { get; set; }

        public ResultadoLoteSyncXlsx()
        {
            Erro = "";
        }
    }

    public class EdicaoManualXlsx
    {
        public string SerialNumber { get; set; }
        /// <summary>Se != null, sobrescreve ID de Controle Interno.</summary>
        public string IdControle { get; set; }
        /// <summary>Se != null, sobrescreve Sala / Descrição (coluna L).</summary>
        public string SalaDescricao { get; set; }
        /// <summary>Se != null, sobrescreve Modelo (coluna F).</summary>
        public string Modelo { get; set; }
        /// <summary>Se != null, sobrescreve Hostname (coluna G).</summary>
        public string Hostname { get; set; }
        /// <summary>Um dos 7 status oficiais da planilha.</summary>
        public string StatusOficial { get; set; }
        /// <summary>Defeito específico (gravado exclusivamente em Observação R + ajusta Avaliação Técnica).</summary>
        public string DefeitoObs { get; set; }
        public string ObsExtra { get; set; }
    }

    public class ResultadoSyncXlsx
    {
        public bool PlanilhaVinculada { get; set; }
        public bool Atualizado { get; set; }
        public bool NovoEquipamento { get; set; }
        public bool MudouStatusOuHost { get; set; }
        public int NumeroLinhaExcel { get; set; }
        public string CorGrifo { get; set; }
        public string ResumoMudanca { get; set; }
        public string CaminhoXlsx { get; set; }
        public string Erro { get; set; }

        public ResultadoSyncXlsx()
        {
            CorGrifo = "";
            ResumoMudanca = "";
            CaminhoXlsx = "";
            Erro = "";
        }
    }

    public class ItemConferenciaXlsx
    {
        public StatusConferenciaXlsx Status { get; set; }
        public int NumeroLinhaExcel { get; set; }
        public string IdControle { get; set; }
        public string SalaDescricao { get; set; }
        public string Modelo { get; set; }
        public string Hostname { get; set; }
        public string SerialNumber { get; set; }
        public string StatusAntes { get; set; }
        public string StatusAtual { get; set; }
        public string AvaliacaoAntes { get; set; }
        public string AvaliacaoAtual { get; set; }
        public string ProblemaCsv { get; set; }
        public string DataColeta { get; set; }
        public string Observacoes { get; set; }

        public ItemConferenciaXlsx()
        {
            IdControle = "";
            SalaDescricao = "";
            Modelo = "";
            Hostname = "";
            SerialNumber = "";
            StatusAntes = "";
            StatusAtual = "";
            AvaliacaoAntes = "";
            AvaliacaoAtual = "";
            ProblemaCsv = "";
            DataColeta = "";
            Observacoes = "";
        }

        public string StatusRotulo
        {
            get
            {
                switch (Status)
                {
                    case StatusConferenciaXlsx.Conferido: return "Conferido";
                    case StatusConferenciaXlsx.MudouStatusOuHost: return "Mudou";
                    case StatusConferenciaXlsx.Novo: return "Novo";
                    case StatusConferenciaXlsx.Pendente: return "Pendente";
                    default: return "";
                }
            }
        }
    }

    public class ResumoConferenciaXlsx
    {
        public bool Vinculada { get; set; }
        public string CaminhoXlsx { get; set; }
        public int TotalOficialWindows { get; set; }
        public int Conferidos { get; set; }
        public int Mudaram { get; set; }
        public int Novos { get; set; }
        public int Pendentes { get; set; }
        public int ObsoletosIgnorados { get; set; }
        public List<ItemConferenciaXlsx> Itens { get; set; }

        public ResumoConferenciaXlsx()
        {
            CaminhoXlsx = "";
            Itens = new List<ItemConferenciaXlsx>();
        }
    }

    public static class ExcelSyncService
    {
        private const string NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string NsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string NsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string NomeAbaAlvo = "Equipamentos de Hardware";

        public const string CorVerdeArgb = "FFDCFCE7";
        public const string CorAmarelaArgb = "FFFEF9C3";
        public const string CorAzulArgb = "FFDBEAFE";

        private static readonly object _xlsxLock = new object();

        private class CachePlanilha
        {
            public string Caminho;
            public long LastWriteUtcTicks;
            public long Tamanho;
            public List<RegistroPlanilhaOficial> Registros;
        }

        private static readonly Dictionary<string, CachePlanilha> _cacheLeitura =
            new Dictionary<string, CachePlanilha>(StringComparer.OrdinalIgnoreCase);

        private static string SanitizarNomeArquivo(string nome)
        {
            string s = (nome ?? "Escola").Trim();
            char[] inv = Path.GetInvalidFileNameChars();
            for (int i = 0; i < inv.Length; i++) s = s.Replace(inv[i], '_');
            return string.IsNullOrWhiteSpace(s) ? "Escola" : s;
        }

        public static string ObterPastaBaseXlsx(string pastaRelatorios)
        {
            return Path.Combine(pastaRelatorios ?? "", "base");
        }

        public static string ObterCaminhoXlsxEscola(string pastaRelatorios, string chaveEscola)
        {
            return Path.Combine(ObterPastaBaseXlsx(pastaRelatorios), SanitizarNomeArquivo(chaveEscola) + ".xlsx");
        }

        public static string ObterCaminhoBackupOriginal(string pastaRelatorios, string chaveEscola)
        {
            return Path.Combine(ObterPastaBaseXlsx(pastaRelatorios), SanitizarNomeArquivo(chaveEscola) + ".orig.xlsx");
        }

        public static bool PossuiPlanilhaVinculada(string pastaRelatorios, string chaveEscola)
        {
            if (string.IsNullOrWhiteSpace(pastaRelatorios) || string.IsNullOrWhiteSpace(chaveEscola))
                return false;
            return File.Exists(ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola));
        }

        public static List<string> ObterEscolasComPlanilhaVinculada(string pastaRelatorios)
        {
            List<string> lista = new List<string>();
            try
            {
                string pastaBase = ObterPastaBaseXlsx(pastaRelatorios);
                if (!Directory.Exists(pastaBase)) return lista;
                string[] arqs = Directory.GetFiles(pastaBase, "*.xlsx");
                Array.Sort(arqs, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < arqs.Length; i++)
                {
                    if (arqs[i].EndsWith(".orig.xlsx", StringComparison.OrdinalIgnoreCase)) continue;
                    string nome = Path.GetFileNameWithoutExtension(arqs[i]);
                    if (!string.IsNullOrWhiteSpace(nome))
                        lista.Add(nome);
                }
            }
            catch { }
            return lista;
        }

        public static bool RestaurarBackupOriginal(string pastaRelatorios, string chaveEscola)
        {
            if (string.IsNullOrWhiteSpace(pastaRelatorios) || string.IsNullOrWhiteSpace(chaveEscola))
                return false;
            lock (_xlsxLock)
            {
                string destino = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
                string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);
                if (!File.Exists(backupOrig)) return false;

                string tmp = destino + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    File.Copy(backupOrig, tmp, true);
                    if (File.Exists(destino))
                    {
                        try { File.Replace(tmp, destino, destino + ".bak", true); }
                        catch
                        {
                            File.Delete(destino);
                            File.Move(tmp, destino);
                        }
                    }
                    else
                    {
                        File.Move(tmp, destino);
                    }
                    _cacheLeitura.Remove(destino);
                    return true;
                }
                catch
                {
                    try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                    return false;
                }
            }
        }

        public static void InvalidarCache(string caminhoXlsx)
        {
            if (string.IsNullOrWhiteSpace(caminhoXlsx)) return;
            lock (_xlsxLock)
            {
                _cacheLeitura.Remove(caminhoXlsx);
            }
        }

        public static int VincularPlanilhaOficial(string pastaRelatorios, string chaveEscola, string caminhoOrigemXlsx)
        {
            if (string.IsNullOrWhiteSpace(caminhoOrigemXlsx) || !File.Exists(caminhoOrigemXlsx))
                throw new FileNotFoundException("Arquivo .xlsx não encontrado.", caminhoOrigemXlsx);

            // Valida que eh um ZIP OpenXML legivel com pelo menos 1 planilha
            List<RegistroPlanilhaOficial> validacao = LerPlanilhaOficialSemCache(caminhoOrigemXlsx);

            lock (_xlsxLock)
            {
                string pastaBase = ObterPastaBaseXlsx(pastaRelatorios);
                if (!Directory.Exists(pastaBase))
                    Directory.CreateDirectory(pastaBase);

                string destino = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
                string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);

                string tmpDest = destino + "." + Guid.NewGuid().ToString("N") + ".tmp";
                File.Copy(caminhoOrigemXlsx, tmpDest, true);
                if (File.Exists(destino))
                {
                    try { File.Replace(tmpDest, destino, null, true); }
                    catch
                    {
                        File.Delete(destino);
                        File.Move(tmpDest, destino);
                    }
                }
                else
                {
                    File.Move(tmpDest, destino);
                }

                // Sempre cria/atualiza o backup intocado ao vincular uma nova planilha base oficial
                File.Copy(caminhoOrigemXlsx, backupOrig, true);

                _cacheLeitura.Remove(destino);
                _cacheLeitura.Remove(backupOrig);
            }

            return validacao.Count;
        }

        public static void ClassificarAvaliacaoPorStatusEDefeito(
            string statusOficial,
            string defeitoObs,
            out string statusFinal,
            out string avaliacaoFinal)
        {
            string st = (statusOficial ?? "").Trim();
            if (string.IsNullOrEmpty(st)) st = "Disponível";
            statusFinal = st;

            string stLow = RemoverAcentosLower(st);
            string defLow = RemoverAcentosLower(defeitoObs ?? "");

            if (stLow.Contains("nao localizado"))
            {
                statusFinal = "Não localizado";
                avaliacaoFinal = "Sem avaliação";
                return;
            }

            if (stLow.Contains("inserv"))
            {
                statusFinal = "Inservível";
                avaliacaoFinal = "Dano físico";
                return;
            }

            bool ehDanoFisico = defLow.Contains("webcam") || defLow.Contains("camera") || defLow.Contains("dano")
                || defLow.Contains("carcaca") || defLow.Contains("dobradica") || defLow.Contains("tela")
                || defLow.Contains("mancha") || defLow.Contains("quebrad") || defLow.Contains("trincad")
                || defLow.Contains("rachad") || defLow.Contains("amassad") || defLow.Contains("tecla");

            if (ehDanoFisico)
            {
                avaliacaoFinal = "Dano físico";
                return;
            }

            if (!string.IsNullOrWhiteSpace(defLow)
                || stLow.Contains("danificad")
                || stLow.Contains("em manutencao")
                || stLow.Contains("aguardando peca")
                || stLow.Contains("chamado aberto"))
            {
                avaliacaoFinal = "Mau uso";
                return;
            }

            statusFinal = "Disponível";
            avaliacaoFinal = "Bom";
        }

        public static void ClassificarAvaliacaoEStatus(string problema, out string statusEquip, out string avaliacaoTecnica)
        {
            string p = (problema ?? "").Trim();
            if (string.IsNullOrEmpty(p))
            {
                statusEquip = "Disponível";
                avaliacaoTecnica = "Bom";
                return;
            }

            string low = RemoverAcentosLower(p);

            if (low.Contains("nao localizado"))
            {
                statusEquip = "Não localizado";
                avaliacaoTecnica = "Sem avaliação";
                return;
            }

            if (low.Contains("em manutencao"))
            {
                statusEquip = "Em manutenção";
                avaliacaoTecnica = "Mau uso";
                return;
            }

            if (low.Contains("aguardando peca"))
            {
                statusEquip = "Aguardando peça";
                avaliacaoTecnica = "Mau uso";
                return;
            }

            if (low.Contains("inserv"))
            {
                statusEquip = "Inservível";
                avaliacaoTecnica = "Dano físico";
                return;
            }

            if (low.Contains("webcam") || low.Contains("camera") || low.Contains("dano")
                || low.Contains("carcaca") || low.Contains("dobradica") || low.Contains("tela")
                || low.Contains("mancha") || low.Contains("quebrad") || low.Contains("trincad")
                || low.Contains("rachad") || low.Contains("amassad"))
            {
                statusEquip = "Disponível";
                avaliacaoTecnica = "Dano físico";
                return;
            }

            if (low.Contains("nao liga"))
            {
                statusEquip = "Danificado";
                avaliacaoTecnica = "Mau uso";
                return;
            }

            statusEquip = "Disponível";
            avaliacaoTecnica = "Mau uso";
        }

        private static string RemoverAcentosLower(string texto)
        {
            if (string.IsNullOrEmpty(texto)) return "";
            string norm = texto.Normalize(NormalizationForm.FormD);
            StringBuilder sb = new StringBuilder(norm.Length);
            for (int i = 0; i < norm.Length; i++)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(norm[i]) != UnicodeCategory.NonSpacingMark)
                    sb.Append(char.ToLowerInvariant(norm[i]));
            }
            return sb.ToString();
        }

        public static bool EhCategoriaWindows(string categoria, string modelo)
        {
            string cat = RemoverAcentosLower(categoria);
            string mod = RemoverAcentosLower(modelo);

            if (cat.Contains("chromebook") || cat.Contains("tablet") || cat.Contains("smartphone")
                || cat.Contains("celular") || cat.Contains("tv") || cat.Contains("educatron")
                || cat.Contains("rede") || cat.Contains("switch") || cat.Contains("roteador")
                || cat.Contains("access point") || cat.Contains("plataforma") || cat.Contains("recarga")
                || cat.Contains("impressora") || cat.Contains("projetor"))
                return false;

            if (mod.Contains("chromebook") || mod.Contains("tablet") || mod.Contains("ipad")
                || mod.Contains("galaxy tab") || mod.Contains("smartphone"))
                return false;

            if (cat.Contains("notebook") || cat.Contains("desktop"))
                return true;

            if (string.IsNullOrWhiteSpace(cat))
                return !string.IsNullOrWhiteSpace(mod);

            return false;
        }

        public static List<RegistroPlanilhaOficial> LerPlanilhaOficial(string caminhoXlsx)
        {
            if (string.IsNullOrWhiteSpace(caminhoXlsx) || !File.Exists(caminhoXlsx))
                return new List<RegistroPlanilhaOficial>();

            lock (_xlsxLock)
            {
                try
                {
                    FileInfo fi = new FileInfo(caminhoXlsx);
                    long ticks = fi.LastWriteTimeUtc.Ticks;
                    long len = fi.Length;

                    CachePlanilha cached;
                    if (_cacheLeitura.TryGetValue(caminhoXlsx, out cached)
                        && cached.LastWriteUtcTicks == ticks
                        && cached.Tamanho == len)
                    {
                        return cached.Registros;
                    }

                    List<RegistroPlanilhaOficial> lista = LerPlanilhaOficialSemCache(caminhoXlsx);
                    _cacheLeitura[caminhoXlsx] = new CachePlanilha
                    {
                        Caminho = caminhoXlsx,
                        LastWriteUtcTicks = ticks,
                        Tamanho = len,
                        Registros = lista
                    };
                    return lista;
                }
                catch
                {
                    return new List<RegistroPlanilhaOficial>();
                }
            }
        }

        private static List<RegistroPlanilhaOficial> LerPlanilhaOficialSemCache(string caminhoXlsx)
        {
            List<RegistroPlanilhaOficial> resultado = new List<RegistroPlanilhaOficial>();

            using (FileStream fs = new FileStream(caminhoXlsx, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                string sheetPath = ResolverCaminhoAbaAlvo(zip, NomeAbaAlvo);
                if (string.IsNullOrWhiteSpace(sheetPath))
                    throw new InvalidDataException("Nenhuma aba de planilha encontrada no arquivo .xlsx.");

                List<string> sharedStrings = LerSharedStrings(zip);
                Dictionary<int, string> styleFillMap = LerMapaEstiloParaCor(zip);

                ZipArchiveEntry sheetEntry = ObterEntradaZip(zip, sheetPath);
                if (sheetEntry == null)
                    throw new InvalidDataException("Aba alvo não localizada dentro do .xlsx: " + sheetPath);

                XmlDocument doc = CarregarXmlEntrada(sheetEntry);
                XmlNamespaceManager ns = CriarNsManager(doc);

                XmlNodeList rows = doc.SelectNodes("//x:sheetData/x:row", ns);
                if (rows == null || rows.Count == 0)
                    return resultado;

                // Mapa padrao de colunas (A=1..R=18) ajustado dinamicamente pelo cabecalho linha 1
                int cCie = 1, cUre = 2, cAmb = 3, cCat = 4, cFab = 5, cMod = 6, cHost = 7, cSerial = 8, cId = 9;
                int cStatus = 10, cAval = 11, cDesc = 12, cDtCham = 13, cNumCham = 14, cDtVis = 15, cTec = 16, cStVis = 17, cObs = 18;

                XmlNode rowHeader = doc.SelectSingleNode("//x:sheetData/x:row[@r='1']", ns);
                if (rowHeader != null)
                {
                    foreach (XmlNode cell in rowHeader.ChildNodes)
                    {
                        if (cell.LocalName != "c") continue;
                        string rAttr = ObterAtributo(cell, "r");
                        int colIdx = ExtrairIndiceColuna(rAttr);
                        if (colIdx <= 0) continue;
                        string h = RemoverAcentosLower(LerValorCelulaTexto(cell, sharedStrings)).Trim();
                        if (h == "cie") cCie = colIdx;
                        else if (h.Contains("ure") || h.Contains("diretoria")) cUre = colIdx;
                        else if (h.Contains("ambiente")) cAmb = colIdx;
                        else if (h.Contains("categoria")) cCat = colIdx;
                        else if (h.Contains("fabricante")) cFab = colIdx;
                        else if (h == "modelo") cMod = colIdx;
                        else if (h.Contains("hostname") || h.Contains("host")) cHost = colIdx;
                        else if (h.Contains("serie") || h.Contains("serial")) cSerial = colIdx;
                        else if (h.Contains("id de controle") || h.Contains("controle interno")) cId = colIdx;
                        else if (h.Contains("status do equipamento")) cStatus = colIdx;
                        else if (h.Contains("avaliacao")) cAval = colIdx;
                        else if (h.Contains("descricao")) cDesc = colIdx;
                        else if (h.Contains("abertura do chamado") || h.Contains("data de abertura")) cDtCham = colIdx;
                        else if (h.Contains("numero do chamado") || h.Contains("n chamado") || h.Contains("no do chamado")) cNumCham = colIdx;
                        else if (h.Contains("data da visita")) cDtVis = colIdx;
                        else if (h.Contains("tecnico")) cTec = colIdx;
                        else if (h.Contains("status da visita")) cStVis = colIdx;
                        else if (h.Contains("observa")) cObs = colIdx;
                    }
                }

                foreach (XmlNode rowNode in rows)
                {
                    int numLinha;
                    if (!int.TryParse(ObterAtributo(rowNode, "r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out numLinha))
                        continue;
                    if (numLinha <= 1) continue;

                    RegistroPlanilhaOficial reg = new RegistroPlanilhaOficial();
                    reg.NumeroLinhaExcel = numLinha;
                    bool temAlgumDado = false;
                    string corDetectada = "";

                    foreach (XmlNode cell in rowNode.ChildNodes)
                    {
                        if (cell.LocalName != "c") continue;
                        int colIdx = ExtrairIndiceColuna(ObterAtributo(cell, "r"));
                        if (colIdx <= 0 || colIdx > 18) continue;

                        if (string.IsNullOrEmpty(corDetectada))
                        {
                            int sIdx;
                            if (int.TryParse(ObterAtributo(cell, "s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out sIdx))
                            {
                                string fillRgb;
                                if (styleFillMap.TryGetValue(sIdx, out fillRgb))
                                {
                                    if (string.Equals(fillRgb, CorVerdeArgb, StringComparison.OrdinalIgnoreCase)) corDetectada = "Verde";
                                    else if (string.Equals(fillRgb, CorAmarelaArgb, StringComparison.OrdinalIgnoreCase)) corDetectada = "Amarelo";
                                    else if (string.Equals(fillRgb, CorAzulArgb, StringComparison.OrdinalIgnoreCase)) corDetectada = "Azul";
                                }
                            }
                        }

                        string val = LerValorCelulaTexto(cell, sharedStrings).Trim();
                        if (!string.IsNullOrEmpty(val)) temAlgumDado = true;

                        if (colIdx == cCie) reg.Cie = val;
                        else if (colIdx == cUre) reg.Ure = val;
                        else if (colIdx == cAmb) reg.Ambiente = val;
                        else if (colIdx == cCat) reg.Categoria = val;
                        else if (colIdx == cFab) reg.Fabricante = val;
                        else if (colIdx == cMod) reg.Modelo = val;
                        else if (colIdx == cHost) reg.Hostname = val;
                        else if (colIdx == cSerial) reg.SerialNumber = val;
                        else if (colIdx == cId) reg.IdControle = val;
                        else if (colIdx == cStatus) reg.StatusEquipamento = val;
                        else if (colIdx == cAval) reg.AvaliacaoTecnica = val;
                        else if (colIdx == cDesc) reg.Descricao = val;
                        else if (colIdx == cDtCham) reg.DataChamado = FormatarDataExcelSeSerial(val);
                        else if (colIdx == cNumCham) reg.NumeroChamado = val;
                        else if (colIdx == cDtVis) reg.DataVisita = FormatarDataExcelSeSerial(val);
                        else if (colIdx == cTec) reg.Tecnico = val;
                        else if (colIdx == cStVis) reg.StatusVisita = val;
                        else if (colIdx == cObs) reg.Observacoes = val;
                        else if (colIdx == ColunaMarcadorKansai && string.IsNullOrEmpty(corDetectada))
                        {
                            if (string.Equals(val, "CONFERIDO", StringComparison.OrdinalIgnoreCase)) corDetectada = "Verde";
                            else if (string.Equals(val, "MUDOU", StringComparison.OrdinalIgnoreCase)) corDetectada = "Amarelo";
                            else if (string.Equals(val, "NOVO", StringComparison.OrdinalIgnoreCase)) corDetectada = "Azul";
                        }
                    }

                    if (!temAlgumDado) continue;
                    reg.CorLinhaXlsx = corDetectada;
                    reg.EhComputadorWindows = EhCategoriaWindows(reg.Categoria, reg.Modelo);
                    resultado.Add(reg);
                }
            }

            return resultado;
        }

        public static RegistroPlanilhaOficial BuscarPorSerial(string pastaRelatorios, string chaveEscola, string serial)
        {
            if (!HardwareService.SerialEhValido(serial)) return null;
            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            if (!File.Exists(caminho)) return null;

            string serialLimpo = serial.Trim();
            List<RegistroPlanilhaOficial> lista = LerPlanilhaOficial(caminho);
            for (int i = 0; i < lista.Count; i++)
            {
                if (string.Equals((lista[i].SerialNumber ?? "").Trim(), serialLimpo, StringComparison.OrdinalIgnoreCase))
                    return lista[i];
            }
            return null;
        }

        private class ContextoPlanilhaEdicao
        {
            public XmlDocument StylesDoc;
            public XmlNamespaceManager NsStyles;
            public XmlDocument SheetDoc;
            public XmlNamespaceManager NsSheet;
            public XmlNode SheetData;
            public List<string> SharedStrings;
            public Dictionary<string, RegistroPlanilhaOficial> BaselineMap;
            public Dictionary<string, XmlElement> RowBySerial;
            public int CCie = 1, CUre = 2, CAmb = 3, CCat = 4, CFab = 5, CMod = 6, CHost = 7, CSerial = 8, CId = 9;
            public int CStatus = 10, CAval = 11, CDesc = 12, CDtVis = 15, CTec = 16, CStVis = 17, CObs = 18;
            public int MaxRowNum = 1;
            public string TplCie = "", TplUre = "", TplAmb = "Pedagógico", TplTec = "", TplStVis = "Concluída";
            public int StyleTplGeral = 4, StyleTplText = 5, StyleTplWrap = 6, StyleTplDate = 7;
        }

        private static ContextoPlanilhaEdicao PrepararContextoEdicao(
            ZipArchive zipIn,
            string sheetPathAlvo,
            string backupOrig)
        {
            ContextoPlanilhaEdicao ctx = new ContextoPlanilhaEdicao();
            ctx.SharedStrings = LerSharedStrings(zipIn);
            ctx.BaselineMap = new Dictionary<string, RegistroPlanilhaOficial>(StringComparer.OrdinalIgnoreCase);
            ctx.RowBySerial = new Dictionary<string, XmlElement>(StringComparer.OrdinalIgnoreCase);

            if (!string.IsNullOrEmpty(backupOrig) && File.Exists(backupOrig))
            {
                try
                {
                    List<RegistroPlanilhaOficial> origLista = LerPlanilhaOficialSemCache(backupOrig);
                    for (int i = 0; i < origLista.Count; i++)
                    {
                        string snOrig = (origLista[i].SerialNumber ?? "").Trim();
                        if (HardwareService.SerialEhValido(snOrig) && !ctx.BaselineMap.ContainsKey(snOrig))
                            ctx.BaselineMap[snOrig] = origLista[i];
                    }
                }
                catch { }
            }

            ZipArchiveEntry stylesEntry = ObterEntradaZip(zipIn, "xl/styles.xml");
            ZipArchiveEntry sheetEntry = ObterEntradaZip(zipIn, sheetPathAlvo);
            if (stylesEntry == null || sheetEntry == null)
                throw new InvalidDataException("Estrutura OpenXML incompleta (styles.xml ou sheet XML ausente).");

            ctx.StylesDoc = CarregarXmlEntrada(stylesEntry);
            ctx.NsStyles = CriarNsManager(ctx.StylesDoc);
            ctx.SheetDoc = CarregarXmlEntrada(sheetEntry);
            ctx.NsSheet = CriarNsManager(ctx.SheetDoc);

            XmlNode rowHeader = ctx.SheetDoc.SelectSingleNode("//x:sheetData/x:row[@r='1']", ctx.NsSheet);
            if (rowHeader != null)
            {
                foreach (XmlNode cell in rowHeader.ChildNodes)
                {
                    if (cell.LocalName != "c") continue;
                    int colIdx = ExtrairIndiceColuna(ObterAtributo(cell, "r"));
                    if (colIdx <= 0) continue;
                    string h = RemoverAcentosLower(LerValorCelulaTexto(cell, ctx.SharedStrings)).Trim();
                    if (h == "cie") ctx.CCie = colIdx;
                    else if (h.Contains("ure") || h.Contains("diretoria")) ctx.CUre = colIdx;
                    else if (h.Contains("ambiente")) ctx.CAmb = colIdx;
                    else if (h.Contains("categoria")) ctx.CCat = colIdx;
                    else if (h.Contains("fabricante")) ctx.CFab = colIdx;
                    else if (h == "modelo") ctx.CMod = colIdx;
                    else if (h.Contains("hostname") || h.Contains("host")) ctx.CHost = colIdx;
                    else if (h.Contains("serie") || h.Contains("serial")) ctx.CSerial = colIdx;
                    else if (h.Contains("id de controle") || h.Contains("controle interno")) ctx.CId = colIdx;
                    else if (h.Contains("status do equipamento")) ctx.CStatus = colIdx;
                    else if (h.Contains("avaliacao")) ctx.CAval = colIdx;
                    else if (h.Contains("descricao")) ctx.CDesc = colIdx;
                    else if (h.Contains("data da visita")) ctx.CDtVis = colIdx;
                    else if (h.Contains("tecnico")) ctx.CTec = colIdx;
                    else if (h.Contains("status da visita")) ctx.CStVis = colIdx;
                    else if (h.Contains("observa")) ctx.CObs = colIdx;
                }
            }

            ctx.SheetData = ctx.SheetDoc.SelectSingleNode("//x:sheetData", ctx.NsSheet);
            if (ctx.SheetData == null)
                throw new InvalidDataException("Elemento sheetData ausente na aba.");

            bool pegouTemplate = false;
            foreach (XmlNode rn in ctx.SheetData.ChildNodes)
            {
                if (rn.LocalName != "row") continue;
                XmlElement rEl = rn as XmlElement;
                if (rEl == null) continue;
                int rNum;
                if (!int.TryParse(rEl.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out rNum))
                    continue;
                if (rNum > ctx.MaxRowNum) ctx.MaxRowNum = rNum;
                if (rNum <= 1) continue;

                if (!pegouTemplate)
                {
                    string vCie = LerValorLinhaPorColuna(rEl, ctx.CCie, ctx.SharedStrings);
                    if (!string.IsNullOrEmpty(vCie))
                    {
                        ctx.TplCie = vCie;
                        ctx.TplUre = LerValorLinhaPorColuna(rEl, ctx.CUre, ctx.SharedStrings);
                        string vAmb = LerValorLinhaPorColuna(rEl, ctx.CAmb, ctx.SharedStrings);
                        if (!string.IsNullOrEmpty(vAmb)) ctx.TplAmb = vAmb;
                        ctx.TplTec = LerValorLinhaPorColuna(rEl, ctx.CTec, ctx.SharedStrings);
                        string vSt = LerValorLinhaPorColuna(rEl, ctx.CStVis, ctx.SharedStrings);
                        if (!string.IsNullOrEmpty(vSt)) ctx.TplStVis = vSt;

                        ctx.StyleTplGeral = LerStyleLinhaOuPadrao(rEl, ctx.CStatus, 4);
                        ctx.StyleTplText = LerStyleLinhaOuPadrao(rEl, ctx.CSerial, 5);
                        ctx.StyleTplWrap = LerStyleLinhaOuPadrao(rEl, ctx.CObs, 6);
                        ctx.StyleTplDate = LerStyleLinhaOuPadrao(rEl, ctx.CDtVis, 7);
                        pegouTemplate = true;
                    }
                }

                string snRow = LerValorLinhaPorColuna(rEl, ctx.CSerial, ctx.SharedStrings).Trim();
                if (!string.IsNullOrEmpty(snRow) && !ctx.RowBySerial.ContainsKey(snRow))
                    ctx.RowBySerial[snRow] = rEl;
            }

            return ctx;
        }

        private const int ColunaMarcadorKansai = 19; // Coluna S (nao desloca colunas originais A..R)

        private static void GarantirCabecalhoColunaKansai(ContextoPlanilhaEdicao ctx)
        {
            if (ctx == null || ctx.SheetDoc == null || ctx.SheetData == null) return;
            XmlElement rowHeader = ctx.SheetDoc.SelectSingleNode("//x:sheetData/x:row[@r='1']", ctx.NsSheet) as XmlElement;
            if (rowHeader != null)
            {
                XmlElement cK = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowHeader, 1, ColunaMarcadorKansai, ctx.StyleTplGeral);
                string valAtual = LerValorCelulaTexto(cK, ctx.SharedStrings).Trim();
                if (!string.Equals(valAtual, "KANSAI", StringComparison.OrdinalIgnoreCase))
                    DefinirCelulaTexto(ctx.SheetDoc, cK, "KANSAI");
            }
            AtualizarDimensionMinColS(ctx, ctx.MaxRowNum);
        }

        private static void AtualizarDimensionMinColS(ContextoPlanilhaEdicao ctx, int rowNum)
        {
            XmlElement dimEl = ctx.SheetDoc.SelectSingleNode("//x:dimension", ctx.NsSheet) as XmlElement;
            if (dimEl == null) return;
            string refAtual = dimEl.GetAttribute("ref");
            Match m = Regex.Match(refAtual ?? "", @"^([A-Z]+\d+:)([A-Z]+)(\d+)$");
            if (!m.Success) return;
            int colDim = ExtrairIndiceColuna(m.Groups[2].Value + "1");
            int rDim;
            if (!int.TryParse(m.Groups[3].Value, out rDim)) rDim = rowNum;
            int novaCol = Math.Max(colDim, ColunaMarcadorKansai);
            int novaRow = Math.Max(rDim, rowNum);
            dimEl.SetAttribute("ref", m.Groups[1].Value + IndiceParaColuna(novaCol) + novaRow.ToString(CultureInfo.InvariantCulture));
        }

        private static void AplicarMarcadorColunaKansai(ContextoPlanilhaEdicao ctx, XmlElement rowEl, int rowNum, string marcador)
        {
            GarantirCabecalhoColunaKansai(ctx);
            XmlElement cK = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowEl, rowNum, ColunaMarcadorKansai, ctx.StyleTplGeral);
            DefinirCelulaTexto(ctx.SheetDoc, cK, marcador);
            AtualizarDimensionMinColS(ctx, rowNum);
        }

        private static ResultadoSyncXlsx AplicarRegistroNoXml(
            ContextoPlanilhaEdicao ctx,
            string modelo,
            string hostname,
            string serial,
            string problema,
            string obsExtra,
            DateTime dataVisita)
        {
            ResultadoSyncXlsx res = new ResultadoSyncXlsx { PlanilhaVinculada = true };
            string serialLimpo = (serial ?? "").Trim();
            string hostLimpo = (hostname ?? "").Trim();
            string modLimpo = (modelo ?? "").Trim();
            string probLimpo = (problema ?? "").Trim();
            string obsExtraLimpa = (obsExtra ?? "").Trim();
            string statusNovo, avalNova;
            ClassificarAvaliacaoEStatus(probLimpo, out statusNovo, out avalNova);
            string dataCurta = dataVisita.ToString("dd/MM/yy", CultureInfo.InvariantCulture);

            XmlElement rowMatch = null;
            ctx.RowBySerial.TryGetValue(serialLimpo, out rowMatch);
            RegistroPlanilhaOficial regBaseline = null;
            ctx.BaselineMap.TryGetValue(serialLimpo, out regBaseline);

            if (rowMatch != null)
            {
                int rNum;
                int.TryParse(rowMatch.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out rNum);
                res.NumeroLinhaExcel = rNum;

                string hostAtual = LerValorLinhaPorColuna(rowMatch, ctx.CHost, ctx.SharedStrings).Trim();
                string statusAtual = LerValorLinhaPorColuna(rowMatch, ctx.CStatus, ctx.SharedStrings).Trim();
                string avalAtual = LerValorLinhaPorColuna(rowMatch, ctx.CAval, ctx.SharedStrings).Trim();
                string obsAtual = LerValorLinhaPorColuna(rowMatch, ctx.CObs, ctx.SharedStrings).Trim();

                string hostBase = (regBaseline != null) ? (regBaseline.Hostname ?? "").Trim() : hostAtual;
                string statusBase = (regBaseline != null) ? (regBaseline.StatusEquipamento ?? "").Trim() : statusAtual;
                string avalBase = (regBaseline != null) ? (regBaseline.AvaliacaoTecnica ?? "").Trim() : avalAtual;

                bool mudouStatus = !string.Equals(statusBase, statusNovo, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(avalBase, avalNova, StringComparison.OrdinalIgnoreCase);
                bool mudouHost = !string.IsNullOrWhiteSpace(hostBase)
                    && !string.IsNullOrWhiteSpace(hostLimpo)
                    && !string.Equals(hostBase, hostLimpo, StringComparison.OrdinalIgnoreCase);

                if (!string.IsNullOrWhiteSpace(hostLimpo))
                {
                    XmlElement cH = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CHost, ctx.StyleTplGeral);
                    DefinirCelulaTexto(ctx.SheetDoc, cH, hostLimpo);
                }

                XmlElement cSt = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CStatus, ctx.StyleTplGeral);
                DefinirCelulaTexto(ctx.SheetDoc, cSt, statusNovo);

                XmlElement cAv = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CAval, ctx.StyleTplGeral);
                DefinirCelulaTexto(ctx.SheetDoc, cAv, avalNova);

                XmlElement cDv = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CDtVis, ctx.StyleTplDate);
                DefinirCelulaDataOADate(ctx.SheetDoc, cDv, dataVisita.Date);

                // REGRA DE OURO: NUNCA sobrescrever Observacoes (R) — sempre ANEXAR ATRAS do texto existente!
                List<string> notas = new List<string>();
                if (mudouStatus)
                {
                    string deTexto = string.IsNullOrEmpty(avalBase) ? (string.IsNullOrEmpty(statusBase) ? "Sem aval." : statusBase) : avalBase;
                    string paraTexto = string.Equals(statusNovo, "Inservível", StringComparison.OrdinalIgnoreCase)
                        ? "Inservível (" + avalNova + ")"
                        : (string.Equals(statusNovo, "Não localizado", StringComparison.OrdinalIgnoreCase) ? "Não localizado" : avalNova);
                    string detProb = (!string.IsNullOrEmpty(probLimpo) && !string.Equals(statusNovo, "Não localizado", StringComparison.OrdinalIgnoreCase))
                        ? (" - " + probLimpo) : "";
                    notas.Add(string.Format("{0} -> {1}{2} ({3})", deTexto, paraTexto, detProb, dataCurta));
                }
                else if (!string.IsNullOrEmpty(probLimpo))
                {
                    notas.Add(string.Format("{0} ({1})", probLimpo, dataCurta));
                }

                if (mudouHost)
                {
                    notas.Add(string.Format("Host: {0} -> {1} ({2})", hostBase, hostLimpo, dataCurta));
                }

                if (!string.IsNullOrEmpty(obsExtraLimpa))
                {
                    notas.Add(obsExtraLimpa);
                }

                string novaObsFinal = obsAtual;
                for (int i = 0; i < notas.Count; i++)
                {
                    string n = notas[i].Trim();
                    if (string.IsNullOrEmpty(n)) continue;
                    if (novaObsFinal.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0) continue;
                    if (string.IsNullOrEmpty(novaObsFinal))
                    {
                        novaObsFinal = n.Length > 495 ? n.Substring(0, 495) : n;
                    }
                    else if (novaObsFinal.Length < 495)
                    {
                        string candidato = novaObsFinal + " | " + n;
                        novaObsFinal = candidato.Length <= 495 ? candidato : candidato.Substring(0, 495);
                    }
                }

                if (!string.Equals(novaObsFinal, obsAtual, StringComparison.Ordinal))
                {
                    XmlElement cOb = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CObs, ctx.StyleTplWrap);
                    DefinirCelulaTexto(ctx.SheetDoc, cOb, novaObsFinal);
                }

                string corAlvo = (mudouStatus || mudouHost) ? CorAmarelaArgb : CorVerdeArgb;
                string marcadorK = (mudouStatus || mudouHost) ? "MUDOU" : "CONFERIDO";
                AplicarMarcadorColunaKansai(ctx, rowMatch, rNum, marcadorK);
                AplicarCorLinha(ctx.SheetDoc, ctx.StylesDoc, ctx.NsStyles, rowMatch, rNum, ColunaMarcadorKansai, corAlvo,
                    ctx.StyleTplGeral, ctx.StyleTplText, ctx.StyleTplWrap, ctx.StyleTplDate, ctx.CSerial, ctx.CDtVis, ctx.CObs);

                res.Atualizado = true;
                res.NovoEquipamento = false;
                res.MudouStatusOuHost = (mudouStatus || mudouHost);
                res.CorGrifo = (mudouStatus || mudouHost) ? "Amarelo" : "Verde";
                res.ResumoMudanca = (mudouStatus || mudouHost)
                    ? string.Format("L{0} atualizada (grifo amarelo: {1}/{2})", rNum, statusNovo, avalNova)
                    : string.Format("L{0} conferida (grifo verde: {1}/{2})", rNum, statusNovo, avalNova);
                return res;
            }
            else
            {
                int novoNum = ctx.MaxRowNum + 1;
                ctx.MaxRowNum = novoNum;
                XmlElement newRow = ctx.SheetDoc.CreateElement("row", NsMain);
                newRow.SetAttribute("r", novoNum.ToString(CultureInfo.InvariantCulture));
                newRow.SetAttribute("spans", "1:18");
                newRow.SetAttribute("ht", "18");
                newRow.SetAttribute("customHeight", "1");
                ctx.SheetData.AppendChild(newRow);
                ctx.RowBySerial[serialLimpo] = newRow;

                string catInf, fabInf, modInf;
                InferirCategoriaFabricanteModelo(modLimpo, out catInf, out fabInf, out modInf);

                if (!string.IsNullOrEmpty(ctx.TplCie))
                {
                    double cieNum;
                    XmlElement cA = ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CCie, ctx.StyleTplGeral);
                    if (double.TryParse(ctx.TplCie, NumberStyles.Integer, CultureInfo.InvariantCulture, out cieNum))
                        DefinirCelulaNumero(ctx.SheetDoc, cA, ctx.TplCie);
                    else
                        DefinirCelulaTexto(ctx.SheetDoc, cA, ctx.TplCie);
                }
                if (!string.IsNullOrEmpty(ctx.TplUre))
                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CUre, ctx.StyleTplGeral), ctx.TplUre);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CAmb, ctx.StyleTplGeral), ctx.TplAmb);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CCat, ctx.StyleTplGeral), catInf);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CFab, ctx.StyleTplGeral), fabInf);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CMod, ctx.StyleTplGeral), modInf);
                if (!string.IsNullOrEmpty(hostLimpo))
                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CHost, ctx.StyleTplGeral), hostLimpo);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CSerial, ctx.StyleTplText), serialLimpo);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CStatus, ctx.StyleTplGeral), statusNovo);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CAval, ctx.StyleTplGeral), avalNova);
                DefinirCelulaDataOADate(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CDtVis, ctx.StyleTplDate), dataVisita.Date);
                if (!string.IsNullOrEmpty(ctx.TplTec))
                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CTec, ctx.StyleTplGeral), ctx.TplTec);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CStVis, ctx.StyleTplGeral), ctx.TplStVis);

                List<string> partesObsNovo = new List<string>();
                partesObsNovo.Add("Novo via Kansai " + dataCurta);
                if (!string.IsNullOrEmpty(probLimpo)) partesObsNovo.Add(probLimpo);
                if (!string.IsNullOrEmpty(obsExtraLimpa)) partesObsNovo.Add(obsExtraLimpa);
                string obsNovo = string.Join(" | ", partesObsNovo.ToArray());
                if (obsNovo.Length > 495) obsNovo = obsNovo.Substring(0, 495);
                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, newRow, novoNum, ctx.CObs, ctx.StyleTplWrap), obsNovo);

                AplicarMarcadorColunaKansai(ctx, newRow, novoNum, "NOVO");
                AplicarCorLinha(ctx.SheetDoc, ctx.StylesDoc, ctx.NsStyles, newRow, novoNum, ColunaMarcadorKansai, CorAzulArgb,
                    ctx.StyleTplGeral, ctx.StyleTplText, ctx.StyleTplWrap, ctx.StyleTplDate, ctx.CSerial, ctx.CDtVis, ctx.CObs);

                XmlElement dimEl = ctx.SheetDoc.SelectSingleNode("//x:dimension", ctx.NsSheet) as XmlElement;
                if (dimEl != null)
                {
                    string refAtual = dimEl.GetAttribute("ref");
                    Match m = Regex.Match(refAtual ?? "", @"^([A-Z]+\d+:)([A-Z]+)(\d+)$");
                    if (m.Success)
                    {
                        int rDim;
                        if (int.TryParse(m.Groups[3].Value, out rDim) && novoNum > rDim)
                            dimEl.SetAttribute("ref", m.Groups[1].Value + m.Groups[2].Value + novoNum.ToString(CultureInfo.InvariantCulture));
                    }
                }

                res.Atualizado = true;
                res.NovoEquipamento = true;
                res.MudouStatusOuHost = false;
                res.NumeroLinhaExcel = novoNum;
                res.CorGrifo = "Azul";
                res.ResumoMudanca = string.Format("L{0} adicionada (NOVO — grifo azul)", novoNum);
                return res;
            }
        }

        private static void GravarZipSubstituindoAtomico(ZipArchive zipIn, string sheetPathAlvo, ContextoPlanilhaEdicao ctx, string caminho, string tempZip, string bakZip)
        {
            byte[] novosStylesBytes = SerializarXmlUtf8SemBom(ctx.StylesDoc);
            byte[] novaSheetBytes = SerializarXmlUtf8SemBom(ctx.SheetDoc);
            string sheetNorm = NormalizarCaminhoZip(sheetPathAlvo);

            using (FileStream fsOut = new FileStream(tempZip, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zipOut = new ZipArchive(fsOut, ZipArchiveMode.Create))
            {
                foreach (ZipArchiveEntry entryIn in zipIn.Entries)
                {
                    string nomeNorm = NormalizarCaminhoZip(entryIn.FullName);
                    ZipArchiveEntry entryOut = zipOut.CreateEntry(entryIn.FullName, CompressionLevel.Optimal);
                    entryOut.LastWriteTime = entryIn.LastWriteTime;

                    using (Stream sOut = entryOut.Open())
                    {
                        if (string.Equals(nomeNorm, "xl/styles.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            sOut.Write(novosStylesBytes, 0, novosStylesBytes.Length);
                        }
                        else if (string.Equals(nomeNorm, sheetNorm, StringComparison.OrdinalIgnoreCase))
                        {
                            sOut.Write(novaSheetBytes, 0, novaSheetBytes.Length);
                        }
                        else
                        {
                            using (Stream sIn = entryIn.Open())
                            {
                                sIn.CopyTo(sOut);
                            }
                        }
                    }
                }
            }
        }

        private static void SubstituirArquivoAtomico(string tempZip, string caminho, string bakZip)
        {
            for (int tent = 1; tent <= 3; tent++)
            {
                try
                {
                    try { File.Replace(tempZip, caminho, bakZip, true); }
                    catch
                    {
                        try { File.Copy(caminho, bakZip, true); } catch { }
                        File.Delete(caminho);
                        File.Move(tempZip, caminho);
                    }
                    return;
                }
                catch
                {
                    if (tent == 3) throw;
                    Thread.Sleep(400);
                }
            }
        }

        private static DateTime ExtrairDataCsvOuHoje(string dataColeta)
        {
            if (string.IsNullOrWhiteSpace(dataColeta)) return DateTime.Today;
            string limpa = dataColeta.Trim().TrimStart('~').Trim();
            string[] fmts = new string[] { "dd/MM/yyyy HH:mm", "dd/MM/yyyy", "yyyy-MM-dd HH:mm", "yyyy-MM-dd" };
            DateTime dt;
            if (DateTime.TryParseExact(limpa, fmts, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                return dt.Date;
            return DateTime.Today;
        }

        public static ResultadoLoteSyncXlsx SincronizarLoteCsvParaXlsx(
            string pastaRelatorios,
            string chaveEscola,
            List<CsvLinha> linhasCsv)
        {
            ResultadoLoteSyncXlsx lote = new ResultadoLoteSyncXlsx();
            if (!PossuiPlanilhaVinculada(pastaRelatorios, chaveEscola))
            {
                lote.Erro = "Nenhuma planilha .xlsx vinculada para esta escola.";
                return lote;
            }
            if (linhasCsv == null || linhasCsv.Count == 0)
                return lote;

            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);

            lock (_xlsxLock)
            {
                string tempZip = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                string bakZip = caminho + ".bak";
                try
                {
                    using (FileStream fsIn = new FileStream(caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (ZipArchive zipIn = new ZipArchive(fsIn, ZipArchiveMode.Read))
                    {
                        string sheetPathAlvo = ResolverCaminhoAbaAlvo(zipIn, NomeAbaAlvo);
                        if (string.IsNullOrWhiteSpace(sheetPathAlvo))
                            throw new InvalidDataException("Aba alvo não encontrada na planilha .xlsx.");

                        ContextoPlanilhaEdicao ctx = PrepararContextoEdicao(zipIn, sheetPathAlvo, backupOrig);

                        for (int i = 0; i < linhasCsv.Count; i++)
                        {
                            CsvLinha cl = linhasCsv[i];
                            if (cl == null || !HardwareService.SerialEhValido(cl.SerialNumber))
                            {
                                lote.IgnoradosSemSerial++;
                                continue;
                            }

                            DateTime dtVis = ExtrairDataCsvOuHoje(cl.DataColeta);
                            ResultadoSyncXlsx r = AplicarRegistroNoXml(ctx, cl.Modelo, cl.Hostname, cl.SerialNumber, cl.Problema, cl.Observacao, dtVis);
                            lote.Processados++;
                            if (r.NovoEquipamento) lote.Novos++;
                            else if (r.MudouStatusOuHost) lote.Alterados++;
                            else lote.Conferidos++;
                        }

                        if (lote.Processados > 0)
                        {
                            GravarZipSubstituindoAtomico(zipIn, sheetPathAlvo, ctx, caminho, tempZip, bakZip);
                        }
                    }

                    if (lote.Processados > 0)
                    {
                        SubstituirArquivoAtomico(tempZip, caminho, bakZip);
                        _cacheLeitura.Remove(caminho);
                    }
                    return lote;
                }
                catch (Exception ex)
                {
                    try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
                    lote.Erro = ex.Message;
                    return lote;
                }
            }
        }

        public static void AtualizarLoteManualPlanilhaOficialLocal(
            string pastaRelatorios,
            string chaveEscola,
            List<EdicaoManualXlsx> edicoes,
            out int atualizados,
            out int erros,
            out string ultimoErro)
        {
            atualizados = 0;
            erros = 0;
            ultimoErro = "";

            if (!PossuiPlanilhaVinculada(pastaRelatorios, chaveEscola))
            {
                ultimoErro = "Nenhuma planilha .xlsx vinculada para esta escola.";
                erros = (edicoes != null) ? edicoes.Count : 1;
                return;
            }
            if (edicoes == null || edicoes.Count == 0)
                return;

            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);
            DateTime dataVisita = DateTime.Today;
            string dataCurta = dataVisita.ToString("dd/MM/yy", CultureInfo.InvariantCulture);

            lock (_xlsxLock)
            {
                string tempZip = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                string bakZip = caminho + ".bak";
                try
                {
                    using (FileStream fsIn = new FileStream(caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (ZipArchive zipIn = new ZipArchive(fsIn, ZipArchiveMode.Read))
                    {
                        string sheetPathAlvo = ResolverCaminhoAbaAlvo(zipIn, NomeAbaAlvo);
                        if (string.IsNullOrWhiteSpace(sheetPathAlvo))
                            throw new InvalidDataException("Aba alvo não encontrada na planilha .xlsx.");

                        ContextoPlanilhaEdicao ctx = PrepararContextoEdicao(zipIn, sheetPathAlvo, backupOrig);

                        for (int idx = 0; idx < edicoes.Count; idx++)
                        {
                            EdicaoManualXlsx ed = edicoes[idx];
                            if (ed == null || !HardwareService.SerialEhValido(ed.SerialNumber))
                            {
                                erros++;
                                if (string.IsNullOrEmpty(ultimoErro)) ultimoErro = "S/N inválido ignorado.";
                                continue;
                            }

                            string serialLimpo = ed.SerialNumber.Trim();
                            string statusNovo, avalNova;
                            ClassificarAvaliacaoPorStatusEDefeito(ed.StatusOficial, ed.DefeitoObs, out statusNovo, out avalNova);
                            string defeitoLimpo = (ed.DefeitoObs ?? "").Trim();
                            string obsExtraLimpa = (ed.ObsExtra ?? "").Trim();

                            XmlElement rowMatch = null;
                            ctx.RowBySerial.TryGetValue(serialLimpo, out rowMatch);
                            RegistroPlanilhaOficial regBaseline = null;
                            ctx.BaselineMap.TryGetValue(serialLimpo, out regBaseline);

                            if (rowMatch != null)
                            {
                                int rNum;
                                int.TryParse(rowMatch.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out rNum);

                                string hostAtual = LerValorLinhaPorColuna(rowMatch, ctx.CHost, ctx.SharedStrings).Trim();
                                string statusAtual = LerValorLinhaPorColuna(rowMatch, ctx.CStatus, ctx.SharedStrings).Trim();
                                string avalAtual = LerValorLinhaPorColuna(rowMatch, ctx.CAval, ctx.SharedStrings).Trim();
                                string obsAtual = LerValorLinhaPorColuna(rowMatch, ctx.CObs, ctx.SharedStrings).Trim();

                                if (ed.IdControle != null)
                                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CId, ctx.StyleTplText), ed.IdControle.Trim());
                                if (ed.SalaDescricao != null)
                                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CDesc, ctx.StyleTplGeral), ed.SalaDescricao.Trim());
                                if (ed.Modelo != null && !string.IsNullOrWhiteSpace(ed.Modelo))
                                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CMod, ctx.StyleTplGeral), ed.Modelo.Trim());
                                if (ed.Hostname != null)
                                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CHost, ctx.StyleTplGeral), ed.Hostname.Trim());

                                string hostFinal = (ed.Hostname != null) ? ed.Hostname.Trim() : hostAtual;
                                string hostBase = (regBaseline != null) ? (regBaseline.Hostname ?? "").Trim() : hostAtual;
                                string statusBase = (regBaseline != null) ? (regBaseline.StatusEquipamento ?? "").Trim() : statusAtual;
                                string avalBase = (regBaseline != null) ? (regBaseline.AvaliacaoTecnica ?? "").Trim() : avalAtual;

                                bool mudouStatus = !string.Equals(statusBase, statusNovo, StringComparison.OrdinalIgnoreCase)
                                    || !string.Equals(avalBase, avalNova, StringComparison.OrdinalIgnoreCase);
                                bool mudouHost = !string.IsNullOrWhiteSpace(hostBase)
                                    && !string.IsNullOrWhiteSpace(hostFinal)
                                    && !string.Equals(hostBase, hostFinal, StringComparison.OrdinalIgnoreCase);

                                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CStatus, ctx.StyleTplGeral), statusNovo);
                                DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CAval, ctx.StyleTplGeral), avalNova);
                                DefinirCelulaDataOADate(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CDtVis, ctx.StyleTplDate), dataVisita);

                                List<string> notas = new List<string>();
                                if (mudouStatus)
                                {
                                    string deTexto = string.IsNullOrEmpty(avalBase) ? (string.IsNullOrEmpty(statusBase) ? "Sem aval." : statusBase) : avalBase;
                                    string paraTexto = string.Equals(statusNovo, "Disponível", StringComparison.OrdinalIgnoreCase) ? avalNova : statusNovo;
                                    notas.Add(string.Format("{0} -> {1} ({2})", deTexto, paraTexto, dataCurta));
                                }
                                if (!string.IsNullOrEmpty(defeitoLimpo))
                                    notas.Add(string.Format("{0} ({1})", defeitoLimpo, dataCurta));
                                if (mudouHost)
                                    notas.Add(string.Format("Host: {0} -> {1} ({2})", hostBase, hostFinal, dataCurta));
                                if (!string.IsNullOrEmpty(obsExtraLimpa))
                                    notas.Add(obsExtraLimpa);

                                string novaObsFinal = obsAtual;
                                for (int i = 0; i < notas.Count; i++)
                                {
                                    string n = notas[i].Trim();
                                    if (string.IsNullOrEmpty(n)) continue;
                                    if (novaObsFinal.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0) continue;
                                    if (string.IsNullOrEmpty(novaObsFinal))
                                        novaObsFinal = n.Length > 495 ? n.Substring(0, 495) : n;
                                    else if (novaObsFinal.Length < 495)
                                    {
                                        string cand = novaObsFinal + " | " + n;
                                        novaObsFinal = cand.Length <= 495 ? cand : cand.Substring(0, 495);
                                    }
                                }
                                if (!string.Equals(novaObsFinal, obsAtual, StringComparison.Ordinal))
                                    DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowMatch, rNum, ctx.CObs, ctx.StyleTplWrap), novaObsFinal);

                                string corAlvo = (mudouStatus || mudouHost) ? CorAmarelaArgb : CorVerdeArgb;
                                string marcadorK = (mudouStatus || mudouHost) ? "MUDOU" : "CONFERIDO";
                                AplicarMarcadorColunaKansai(ctx, rowMatch, rNum, marcadorK);
                                AplicarCorLinha(ctx.SheetDoc, ctx.StylesDoc, ctx.NsStyles, rowMatch, rNum, ColunaMarcadorKansai, corAlvo,
                                    ctx.StyleTplGeral, ctx.StyleTplText, ctx.StyleTplWrap, ctx.StyleTplDate, ctx.CSerial, ctx.CDtVis, ctx.CObs);

                                atualizados++;
                            }
                            else
                            {
                                ResultadoSyncXlsx rNovo = AplicarRegistroNoXml(
                                    ctx,
                                    ed.Modelo ?? "",
                                    ed.Hostname ?? "",
                                    serialLimpo,
                                    defeitoLimpo,
                                    obsExtraLimpa,
                                    dataVisita);
                                if (rNovo.Atualizado)
                                {
                                    XmlElement rowCriada;
                                    if (ctx.RowBySerial.TryGetValue(serialLimpo, out rowCriada) && rowCriada != null)
                                    {
                                        int rn;
                                        int.TryParse(rowCriada.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out rn);
                                        DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowCriada, rn, ctx.CStatus, ctx.StyleTplGeral), statusNovo);
                                        DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowCriada, rn, ctx.CAval, ctx.StyleTplGeral), avalNova);
                                        if (ed.IdControle != null)
                                            DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowCriada, rn, ctx.CId, ctx.StyleTplText), ed.IdControle.Trim());
                                        if (ed.SalaDescricao != null)
                                            DefinirCelulaTexto(ctx.SheetDoc, ObterOuInserirCelulaOrdenada(ctx.SheetDoc, rowCriada, rn, ctx.CDesc, ctx.StyleTplGeral), ed.SalaDescricao.Trim());
                                    }
                                    atualizados++;
                                }
                                else
                                {
                                    erros++;
                                }
                            }
                        }

                        if (atualizados > 0)
                            GravarZipSubstituindoAtomico(zipIn, sheetPathAlvo, ctx, caminho, tempZip, bakZip);
                    }

                    if (atualizados > 0)
                    {
                        SubstituirArquivoAtomico(tempZip, caminho, bakZip);
                        _cacheLeitura.Remove(caminho);
                    }
                }
                catch (Exception ex)
                {
                    try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
                    erros = edicoes.Count;
                    atualizados = 0;
                    ultimoErro = ex.Message;
                }
            }
        }

        public static ResultadoSyncXlsx AtualizarPlanilhaOficialLocal(
            string pastaRelatorios,
            string chaveEscola,
            string modelo,
            string hostname,
            string serial,
            string problema,
            string obsExtra)
        {
            ResultadoSyncXlsx res = new ResultadoSyncXlsx();
            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            res.CaminhoXlsx = caminho;

            if (!PossuiPlanilhaVinculada(pastaRelatorios, chaveEscola))
            {
                res.PlanilhaVinculada = false;
                return res;
            }
            res.PlanilhaVinculada = true;

            if (!HardwareService.SerialEhValido(serial))
            {
                res.Atualizado = false;
                res.ResumoMudanca = "S/N não identificado — planilha oficial não alterada.";
                return res;
            }

            string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);
            lock (_xlsxLock)
            {
                string tempZip = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                string bakZip = caminho + ".bak";
                try
                {
                    using (FileStream fsIn = new FileStream(caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (ZipArchive zipIn = new ZipArchive(fsIn, ZipArchiveMode.Read))
                    {
                        string sheetPathAlvo = ResolverCaminhoAbaAlvo(zipIn, NomeAbaAlvo);
                        if (string.IsNullOrWhiteSpace(sheetPathAlvo))
                            throw new InvalidDataException("Aba alvo não encontrada na planilha .xlsx.");

                        ContextoPlanilhaEdicao ctx = PrepararContextoEdicao(zipIn, sheetPathAlvo, backupOrig);
                        res = AplicarRegistroNoXml(ctx, modelo, hostname, serial, problema, obsExtra, DateTime.Today);
                        res.CaminhoXlsx = caminho;
                        GravarZipSubstituindoAtomico(zipIn, sheetPathAlvo, ctx, caminho, tempZip, bakZip);
                    }

                    SubstituirArquivoAtomico(tempZip, caminho, bakZip);
                    _cacheLeitura.Remove(caminho);
                    return res;
                }
                catch (Exception ex)
                {
                    try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
                    res.Atualizado = false;
                    res.Erro = ex.Message;
                    res.ResumoMudanca = "Erro ao atualizar .xlsx (arquivo aberto no Excel?): " + ex.Message;
                    return res;
                }
            }
        }

        public static bool RemoverOuDesmarcarNoXlsx(
            string pastaRelatorios,
            string chaveEscola,
            string serialNumber,
            out bool removidoComoNovo,
            out string erro)
        {
            removidoComoNovo = false;
            erro = "";
            if (!PossuiPlanilhaVinculada(pastaRelatorios, chaveEscola))
            {
                erro = "Nenhuma planilha .xlsx vinculada para esta escola.";
                return false;
            }
            if (!HardwareService.SerialEhValido(serialNumber))
            {
                erro = "S/N inválido.";
                return false;
            }

            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);
            string snLimpo = serialNumber.Trim();

            lock (_xlsxLock)
            {
                string tempZip = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                string bakZip = caminho + ".bak";
                try
                {
                    bool alterou = false;
                    using (FileStream fsIn = new FileStream(caminho, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (ZipArchive zipIn = new ZipArchive(fsIn, ZipArchiveMode.Read))
                    {
                        string sheetPathAlvo = ResolverCaminhoAbaAlvo(zipIn, NomeAbaAlvo);
                        if (string.IsNullOrWhiteSpace(sheetPathAlvo))
                            throw new InvalidDataException("Aba alvo não encontrada na planilha .xlsx.");

                        ContextoPlanilhaEdicao ctx = PrepararContextoEdicao(zipIn, sheetPathAlvo, backupOrig);
                        XmlElement rowMatch;
                        if (!ctx.RowBySerial.TryGetValue(snLimpo, out rowMatch) || rowMatch == null)
                        {
                            erro = "Equipamento não localizado na planilha .xlsx.";
                            return false;
                        }

                        bool existeNoOriginal = ctx.BaselineMap.ContainsKey(snLimpo);
                        if (!existeNoOriginal)
                        {
                            // Equipamento adicionado como NOVO: remove a linha da planilha
                            if (rowMatch.ParentNode != null)
                                rowMatch.ParentNode.RemoveChild(rowMatch);
                            removidoComoNovo = true;
                            alterou = true;
                        }
                        else
                        {
                            // Equipamento oficial da escola: desmarca a coluna S (KANSAI) e limpa cor de fundo sem apagar a linha oficial
                            XmlNode celulaKansai = null;
                            foreach (XmlNode cn in rowMatch.ChildNodes)
                            {
                                if (cn.LocalName != "c") continue;
                                int ci = ExtrairIndiceColuna(ObterAtributo(cn, "r"));
                                if (ci == ColunaMarcadorKansai)
                                    celulaKansai = cn;
                                else if (cn is XmlElement)
                                {
                                    // Se houver estilo colorido antigo na linha, volta ao estilo padrao da coluna
                                    XmlElement ce = (XmlElement)cn;
                                    string sCur = ce.GetAttribute("s");
                                    if (!string.IsNullOrEmpty(sCur))
                                    {
                                        int styleStd = ctx.StyleTplGeral;
                                        if (ci == ctx.CSerial) styleStd = ctx.StyleTplText;
                                        else if (ci == ctx.CDtVis) styleStd = ctx.StyleTplDate;
                                        else if (ci == ctx.CObs) styleStd = ctx.StyleTplWrap;
                                        ce.SetAttribute("s", styleStd.ToString(CultureInfo.InvariantCulture));
                                    }
                                }
                            }
                            if (celulaKansai != null)
                                rowMatch.RemoveChild(celulaKansai);
                            removidoComoNovo = false;
                            alterou = true;
                        }

                        if (alterou)
                            GravarZipSubstituindoAtomico(zipIn, sheetPathAlvo, ctx, caminho, tempZip, bakZip);
                    }

                    if (alterou)
                    {
                        SubstituirArquivoAtomico(tempZip, caminho, bakZip);
                        _cacheLeitura.Remove(caminho);
                    }
                    return alterou;
                }
                catch (Exception ex)
                {
                    try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
                    erro = ex.Message;
                    return false;
                }
            }
        }

        public static ResumoConferenciaXlsx ConciliarEscola(string pastaRelatorios, string chaveEscola, List<CsvLinha> linhasCsv)
        {
            ResumoConferenciaXlsx resumo = new ResumoConferenciaXlsx();
            string caminho = ObterCaminhoXlsxEscola(pastaRelatorios, chaveEscola);
            resumo.CaminhoXlsx = caminho;

            if (!PossuiPlanilhaVinculada(pastaRelatorios, chaveEscola))
            {
                resumo.Vinculada = false;
                return resumo;
            }
            resumo.Vinculada = true;

            List<RegistroPlanilhaOficial> atuais = LerPlanilhaOficial(caminho);
            Dictionary<string, RegistroPlanilhaOficial> mapaOrig = new Dictionary<string, RegistroPlanilhaOficial>(StringComparer.OrdinalIgnoreCase);
            string backupOrig = ObterCaminhoBackupOriginal(pastaRelatorios, chaveEscola);
            if (File.Exists(backupOrig))
            {
                List<RegistroPlanilhaOficial> origs = LerPlanilhaOficial(backupOrig);
                for (int i = 0; i < origs.Count; i++)
                {
                    string sn = (origs[i].SerialNumber ?? "").Trim();
                    if (HardwareService.SerialEhValido(sn) && !mapaOrig.ContainsKey(sn))
                        mapaOrig[sn] = origs[i];
                }
            }

            Dictionary<string, CsvLinha> mapaCsv = new Dictionary<string, CsvLinha>(StringComparer.OrdinalIgnoreCase);
            if (linhasCsv != null)
            {
                for (int i = 0; i < linhasCsv.Count; i++)
                {
                    string sn = (linhasCsv[i].SerialNumber ?? "").Trim();
                    if (HardwareService.SerialEhValido(sn) && !mapaCsv.ContainsKey(sn))
                        mapaCsv[sn] = linhasCsv[i];
                }
            }

            HashSet<string> seriaisNaPlanilha = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < atuais.Count; i++)
            {
                RegistroPlanilhaOficial reg = atuais[i];
                string sn = (reg.SerialNumber ?? "").Trim();
                if (!string.IsNullOrEmpty(sn)) seriaisNaPlanilha.Add(sn);

                // Ignora Chromebooks, Tablets, Smartphones etc. na conferencia Windows
                if (!reg.EhComputadorWindows) continue;

                RegistroPlanilhaOficial regOrig = null;
                if (!string.IsNullOrEmpty(sn)) mapaOrig.TryGetValue(sn, out regOrig);

                CsvLinha csvMatch = null;
                if (!string.IsNullOrEmpty(sn)) mapaCsv.TryGetValue(sn, out csvMatch);

                // Equipamentos marcados como 'Obsoleto' na coluna K (Avaliacao Tecnica) nao entram na contabilizacao
                // (a menos que tenham sido atendidos/marcados explicitamente). Mantem intactos no .xlsx!
                bool ehObsoleto = string.Equals(RemoverAcentosLower(reg.AvaliacaoTecnica ?? "").Trim(), "obsoleto", StringComparison.OrdinalIgnoreCase);
                if (ehObsoleto && csvMatch == null && string.IsNullOrEmpty(reg.CorLinhaXlsx))
                {
                    resumo.ObsoletosIgnorados++;
                    continue;
                }

                ItemConferenciaXlsx item = new ItemConferenciaXlsx();
                item.NumeroLinhaExcel = reg.NumeroLinhaExcel;
                item.IdControle = reg.IdControle;
                item.SalaDescricao = reg.Descricao;
                item.Modelo = reg.Modelo;
                item.SerialNumber = sn;
                item.Hostname = (csvMatch != null && !string.IsNullOrWhiteSpace(csvMatch.Hostname)) ? csvMatch.Hostname : reg.Hostname;
                item.StatusAntes = regOrig != null ? regOrig.StatusEquipamento : reg.StatusEquipamento;
                item.AvaliacaoAntes = regOrig != null ? regOrig.AvaliacaoTecnica : reg.AvaliacaoTecnica;
                item.StatusAtual = reg.StatusEquipamento;
                item.AvaliacaoAtual = reg.AvaliacaoTecnica;
                item.Observacoes = reg.Observacoes;

                if (csvMatch != null || !string.IsNullOrEmpty(reg.CorLinhaXlsx))
                {
                    item.DataColeta = csvMatch != null ? csvMatch.DataColeta : reg.DataVisita;
                    item.ProblemaCsv = csvMatch != null ? csvMatch.Problema : "";

                    if (string.Equals(reg.CorLinhaXlsx, "Azul", StringComparison.OrdinalIgnoreCase))
                    {
                        item.Status = StatusConferenciaXlsx.Novo;
                        resumo.Novos++;
                    }
                    else
                    {
                        resumo.TotalOficialWindows++;
                        bool mudou = string.Equals(reg.CorLinhaXlsx, "Amarelo", StringComparison.OrdinalIgnoreCase);
                        if (!mudou && regOrig != null)
                        {
                            mudou = !string.Equals(regOrig.StatusEquipamento, reg.StatusEquipamento, StringComparison.OrdinalIgnoreCase)
                                || !string.Equals(regOrig.AvaliacaoTecnica, reg.AvaliacaoTecnica, StringComparison.OrdinalIgnoreCase)
                                || (!string.IsNullOrWhiteSpace(regOrig.Hostname) && !string.IsNullOrWhiteSpace(item.Hostname)
                                    && !string.Equals(regOrig.Hostname, item.Hostname, StringComparison.OrdinalIgnoreCase));
                        }
                        if (!mudou && csvMatch != null)
                        {
                            string stCsv, avCsv;
                            ClassificarAvaliacaoEStatus(csvMatch.Problema, out stCsv, out avCsv);
                            item.StatusAtual = stCsv;
                            item.AvaliacaoAtual = avCsv;
                            mudou = !string.Equals(item.StatusAntes, stCsv, StringComparison.OrdinalIgnoreCase)
                                || !string.Equals(item.AvaliacaoAntes, avCsv, StringComparison.OrdinalIgnoreCase);
                        }

                        if (mudou)
                        {
                            item.Status = StatusConferenciaXlsx.MudouStatusOuHost;
                            resumo.Mudaram++;
                        }
                        else
                        {
                            item.Status = StatusConferenciaXlsx.Conferido;
                            resumo.Conferidos++;
                        }
                    }
                }
                else
                {
                    resumo.TotalOficialWindows++;
                    item.Status = StatusConferenciaXlsx.Pendente;
                    resumo.Pendentes++;
                }

                resumo.Itens.Add(item);
            }

            // Equipamentos no CSV que ainda nao constam na planilha oficial .xlsx
            if (linhasCsv != null)
            {
                for (int i = 0; i < linhasCsv.Count; i++)
                {
                    CsvLinha cl = linhasCsv[i];
                    string sn = (cl.SerialNumber ?? "").Trim();
                    if (!HardwareService.SerialEhValido(sn)) continue;
                    if (seriaisNaPlanilha.Contains(sn)) continue;

                    string stCsv, avCsv;
                    ClassificarAvaliacaoEStatus(cl.Problema, out stCsv, out avCsv);
                    resumo.Itens.Add(new ItemConferenciaXlsx
                    {
                        Status = StatusConferenciaXlsx.Novo,
                        NumeroLinhaExcel = 0,
                        SalaDescricao = "(Fora da planilha oficial)",
                        Modelo = cl.Modelo,
                        Hostname = cl.Hostname,
                        SerialNumber = sn,
                        StatusAtual = stCsv,
                        AvaliacaoAtual = avCsv,
                        ProblemaCsv = cl.Problema,
                        DataColeta = cl.DataColeta,
                        Observacoes = cl.Observacao
                    });
                    resumo.Novos++;
                }
            }

            return resumo;
        }

        private static void InferirCategoriaFabricanteModelo(string modeloNorm, out string categoria, out string fabricante, out string modelo)
        {
            string m = (modeloNorm ?? "").Trim();
            string up = m.ToUpperInvariant();
            modelo = string.IsNullOrEmpty(m) ? "OUTRO" : m;

            if (up.Contains("M11W"))
            {
                categoria = "Notebook Sala de Aula";
                fabricante = "Multilaser";
            }
            else if (up.Contains("N1110") || up.Contains("N1210"))
            {
                categoria = "Notebook Sala de Aula";
                fabricante = "Positivo";
            }
            else if (up.Contains("ULTRABOOK") || up.Contains("UL150"))
            {
                categoria = "Notebook Avançado";
                fabricante = "Positivo";
            }
            else if (up.Contains("THINKCENTRE") || up.Contains("M75S"))
            {
                categoria = "Desktop";
                fabricante = "Lenovo";
            }
            else if (up.Contains("D570"))
            {
                categoria = "Desktop";
                fabricante = "Positivo";
            }
            else
            {
                categoria = "Notebook Sala de Aula";
                fabricante = "Outro";
            }
        }

        private static void AplicarCorLinha(
            XmlDocument sheetDoc,
            XmlDocument stylesDoc,
            XmlNamespaceManager nsStyles,
            XmlElement rowEl,
            int rowNum,
            int maxCol,
            string argbFill,
            int styleTplGeral,
            int styleTplText,
            int styleTplWrap,
            int styleTplDate,
            int cSerial,
            int cDtVis,
            int cObs)
        {
            Dictionary<int, int> cacheBaseParaNovo = new Dictionary<int, int>();
            int colInicio = maxCol; // Pinta somente a coluna S (KANSAI); colunas originais A..R permanecem sem cor de fundo
            for (int col = colInicio; col <= maxCol; col++)
            {
                int styleFallback = styleTplGeral;
                if (col == cSerial) styleFallback = styleTplText;
                else if (col == cDtVis) styleFallback = styleTplDate;
                else if (col == cObs) styleFallback = styleTplWrap;

                XmlElement cell = ObterOuInserirCelulaOrdenada(sheetDoc, rowEl, rowNum, col, styleFallback);
                int baseS = styleFallback;
                string sAttr = cell.GetAttribute("s");
                if (!string.IsNullOrEmpty(sAttr))
                {
                    int parsed;
                    if (int.TryParse(sAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) && parsed >= 0)
                        baseS = parsed;
                }

                int novoS;
                if (!cacheBaseParaNovo.TryGetValue(baseS, out novoS))
                {
                    novoS = ObterOuCriarEstiloGrifado(stylesDoc, nsStyles, baseS, argbFill);
                    cacheBaseParaNovo[baseS] = novoS;
                }
                cell.SetAttribute("s", novoS.ToString(CultureInfo.InvariantCulture));
            }
        }

        private static int ObterOuCriarEstiloGrifado(XmlDocument stylesDoc, XmlNamespaceManager nsStyles, int baseStyleIdx, string argbFill)
        {
            XmlElement fillsEl = stylesDoc.SelectSingleNode("//x:styleSheet/x:fills", nsStyles) as XmlElement;
            XmlElement xfsEl = stylesDoc.SelectSingleNode("//x:styleSheet/x:cellXfs", nsStyles) as XmlElement;
            if (fillsEl == null || xfsEl == null) return baseStyleIdx;

            // 1) Localiza ou cria <fill> solido com argbFill
            int fillId = -1;
            int idxF = 0;
            foreach (XmlNode fn in fillsEl.ChildNodes)
            {
                if (fn.LocalName != "fill") continue;
                XmlElement fg = fn.SelectSingleNode("x:patternFill/x:fgColor", nsStyles) as XmlElement;
                if (fg != null && string.Equals(fg.GetAttribute("rgb"), argbFill, StringComparison.OrdinalIgnoreCase))
                {
                    fillId = idxF;
                    break;
                }
                idxF++;
            }
            if (fillId < 0)
            {
                XmlElement newFill = stylesDoc.CreateElement("fill", NsMain);
                XmlElement pf = stylesDoc.CreateElement("patternFill", NsMain);
                pf.SetAttribute("patternType", "solid");
                XmlElement fg = stylesDoc.CreateElement("fgColor", NsMain);
                fg.SetAttribute("rgb", argbFill);
                XmlElement bg = stylesDoc.CreateElement("bgColor", NsMain);
                bg.SetAttribute("indexed", "64");
                pf.AppendChild(fg);
                pf.AppendChild(bg);
                newFill.AppendChild(pf);
                fillsEl.AppendChild(newFill);
                fillId = idxF;
                fillsEl.SetAttribute("count", (idxF + 1).ToString(CultureInfo.InvariantCulture));
            }

            // 2) Coleta lista de <xf> existentes
            List<XmlElement> xfs = new List<XmlElement>();
            foreach (XmlNode xn in xfsEl.ChildNodes)
            {
                if (xn.LocalName == "xf" && xn is XmlElement)
                    xfs.Add((XmlElement)xn);
            }
            if (xfs.Count == 0) return baseStyleIdx;
            if (baseStyleIdx < 0 || baseStyleIdx >= xfs.Count) baseStyleIdx = 0;

            XmlElement baseXf = xfs[baseStyleIdx];
            string baseFillAttr = baseXf.GetAttribute("fillId");
            if (string.Equals(baseFillAttr, fillId.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
                && baseXf.GetAttribute("applyFill") == "1")
            {
                return baseStyleIdx;
            }

            // 3) Clona baseXf trocando somente fillId e applyFill="1"
            XmlElement cloneXf = (XmlElement)baseXf.CloneNode(true);
            cloneXf.SetAttribute("fillId", fillId.ToString(CultureInfo.InvariantCulture));
            cloneXf.SetAttribute("applyFill", "1");

            // 4) Deduplica se ja houver <xf> identico
            string alvoNumFmt = cloneXf.GetAttribute("numFmtId");
            string alvoFont = cloneXf.GetAttribute("fontId");
            string alvoBorder = cloneXf.GetAttribute("borderId");
            string alvoInner = cloneXf.InnerXml;
            for (int i = 0; i < xfs.Count; i++)
            {
                XmlElement cand = xfs[i];
                if (cand.GetAttribute("fillId") == fillId.ToString(CultureInfo.InvariantCulture)
                    && cand.GetAttribute("applyFill") == "1"
                    && cand.GetAttribute("numFmtId") == alvoNumFmt
                    && cand.GetAttribute("fontId") == alvoFont
                    && cand.GetAttribute("borderId") == alvoBorder
                    && cand.InnerXml == alvoInner)
                {
                    return i;
                }
            }

            xfsEl.AppendChild(cloneXf);
            int novoIdx = xfs.Count;
            xfsEl.SetAttribute("count", (novoIdx + 1).ToString(CultureInfo.InvariantCulture));
            return novoIdx;
        }

        private static XmlElement ObterOuInserirCelulaOrdenada(XmlDocument doc, XmlElement rowEl, int rowNum, int colIdx, int stylePadrao)
        {
            string refAlvo = IndiceParaColuna(colIdx) + rowNum.ToString(CultureInfo.InvariantCulture);
            XmlNode insertBeforeNode = null;
            foreach (XmlNode n in rowEl.ChildNodes)
            {
                if (n.LocalName != "c") continue;
                int cAtual = ExtrairIndiceColuna(ObterAtributo(n, "r"));
                if (cAtual == colIdx)
                    return (XmlElement)n;
                if (cAtual > colIdx && insertBeforeNode == null)
                    insertBeforeNode = n;
            }

            XmlElement nova = doc.CreateElement("c", NsMain);
            nova.SetAttribute("r", refAlvo);
            if (stylePadrao > 0)
                nova.SetAttribute("s", stylePadrao.ToString(CultureInfo.InvariantCulture));

            if (insertBeforeNode != null) rowEl.InsertBefore(nova, insertBeforeNode);
            else rowEl.AppendChild(nova);
            return nova;
        }

        private static void DefinirCelulaTexto(XmlDocument doc, XmlElement cellEl, string texto)
        {
            LimparConteudoCelula(cellEl);
            cellEl.SetAttribute("t", "inlineStr");
            XmlElement isEl = doc.CreateElement("is", NsMain);
            XmlElement tEl = doc.CreateElement("t", NsMain);
            string limpo = LimparCaracteresXml(texto ?? "");
            if (limpo.Length > 0 && (limpo[0] == ' ' || limpo[limpo.Length - 1] == ' '))
                tEl.SetAttribute("xml:space", "preserve");
            tEl.InnerText = limpo;
            isEl.AppendChild(tEl);
            cellEl.AppendChild(isEl);
        }

        private static void DefinirCelulaNumero(XmlDocument doc, XmlElement cellEl, string numeroTexto)
        {
            LimparConteudoCelula(cellEl);
            cellEl.RemoveAttribute("t");
            XmlElement vEl = doc.CreateElement("v", NsMain);
            vEl.InnerText = numeroTexto;
            cellEl.AppendChild(vEl);
        }

        private static void DefinirCelulaDataOADate(XmlDocument doc, XmlElement cellEl, DateTime data)
        {
            LimparConteudoCelula(cellEl);
            cellEl.RemoveAttribute("t");
            int oaInt = (int)Math.Floor(data.Date.ToOADate());
            XmlElement vEl = doc.CreateElement("v", NsMain);
            vEl.InnerText = oaInt.ToString(CultureInfo.InvariantCulture);
            cellEl.AppendChild(vEl);
        }

        private static void LimparConteudoCelula(XmlElement cellEl)
        {
            List<XmlNode> remover = new List<XmlNode>();
            foreach (XmlNode ch in cellEl.ChildNodes)
            {
                if (ch.LocalName == "v" || ch.LocalName == "f" || ch.LocalName == "is")
                    remover.Add(ch);
            }
            for (int i = 0; i < remover.Count; i++)
                cellEl.RemoveChild(remover[i]);
        }

        private static string LimparCaracteresXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\t' || c == '\n' || c == '\r' || c >= 0x20)
                    sb.Append(c);
            }
            return sb.ToString();
        }

        private static int LerStyleLinhaOuPadrao(XmlElement rowEl, int colIdx, int padrao)
        {
            foreach (XmlNode n in rowEl.ChildNodes)
            {
                if (n.LocalName != "c") continue;
                if (ExtrairIndiceColuna(ObterAtributo(n, "r")) == colIdx)
                {
                    int s;
                    if (int.TryParse(ObterAtributo(n, "s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out s) && s >= 0)
                        return s;
                }
            }
            return padrao;
        }

        private static string LerValorLinhaPorColuna(XmlElement rowEl, int colIdx, List<string> sharedStrings)
        {
            foreach (XmlNode n in rowEl.ChildNodes)
            {
                if (n.LocalName != "c") continue;
                if (ExtrairIndiceColuna(ObterAtributo(n, "r")) == colIdx)
                    return LerValorCelulaTexto(n, sharedStrings);
            }
            return "";
        }

        private static string LerValorCelulaTexto(XmlNode cell, List<string> sharedStrings)
        {
            string t = ObterAtributo(cell, "t");
            if (t == "inlineStr")
            {
                StringBuilder sb = new StringBuilder();
                ColetarNosTexto(cell, sb);
                return sb.ToString();
            }

            XmlNode vNode = null;
            foreach (XmlNode ch in cell.ChildNodes)
            {
                if (ch.LocalName == "v") { vNode = ch; break; }
            }
            if (vNode == null) return "";
            string raw = vNode.InnerText ?? "";

            if (t == "s")
            {
                int idx;
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out idx)
                    && idx >= 0 && idx < sharedStrings.Count)
                    return sharedStrings[idx];
                return "";
            }
            return raw;
        }

        private static void ColetarNosTexto(XmlNode node, StringBuilder sb)
        {
            if (node == null) return;
            foreach (XmlNode ch in node.ChildNodes)
            {
                if (ch.LocalName == "t") sb.Append(ch.InnerText ?? "");
                else ColetarNosTexto(ch, sb);
            }
        }

        private static List<string> LerSharedStrings(ZipArchive zip)
        {
            List<string> lista = new List<string>();
            ZipArchiveEntry e = ObterEntradaZip(zip, "xl/sharedStrings.xml");
            if (e == null) return lista;
            XmlDocument doc = CarregarXmlEntrada(e);
            XmlNamespaceManager ns = CriarNsManager(doc);
            XmlNodeList sis = doc.SelectNodes("//x:sst/x:si", ns);
            if (sis == null) return lista;
            foreach (XmlNode si in sis)
            {
                StringBuilder sb = new StringBuilder();
                ColetarNosTexto(si, sb);
                lista.Add(sb.ToString());
            }
            return lista;
        }

        private static Dictionary<int, string> LerMapaEstiloParaCor(ZipArchive zip)
        {
            Dictionary<int, string> map = new Dictionary<int, string>();
            ZipArchiveEntry e = ObterEntradaZip(zip, "xl/styles.xml");
            if (e == null) return map;
            XmlDocument doc = CarregarXmlEntrada(e);
            XmlNamespaceManager ns = CriarNsManager(doc);

            List<string> fillColors = new List<string>();
            XmlNodeList fills = doc.SelectNodes("//x:styleSheet/x:fills/x:fill", ns);
            if (fills != null)
            {
                foreach (XmlNode fn in fills)
                {
                    XmlElement fg = fn.SelectSingleNode("x:patternFill/x:fgColor", ns) as XmlElement;
                    fillColors.Add(fg != null ? (fg.GetAttribute("rgb") ?? "") : "");
                }
            }

            XmlNodeList xfs = doc.SelectNodes("//x:styleSheet/x:cellXfs/x:xf", ns);
            if (xfs != null)
            {
                for (int i = 0; i < xfs.Count; i++)
                {
                    int fillId;
                    if (int.TryParse(ObterAtributo(xfs[i], "fillId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out fillId)
                        && fillId >= 0 && fillId < fillColors.Count)
                    {
                        if (!string.IsNullOrEmpty(fillColors[fillId]))
                            map[i] = fillColors[fillId];
                    }
                }
            }
            return map;
        }

        private static string ResolverCaminhoAbaAlvo(ZipArchive zip, string nomeAba)
        {
            ZipArchiveEntry wbEntry = ObterEntradaZip(zip, "xl/workbook.xml");
            ZipArchiveEntry relsEntry = ObterEntradaZip(zip, "xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) return "";

            XmlDocument wbDoc = CarregarXmlEntrada(wbEntry);
            XmlNamespaceManager nsWb = CriarNsManager(wbDoc);
            XmlNodeList sheets = wbDoc.SelectNodes("//x:workbook/x:sheets/x:sheet", nsWb);
            if (sheets == null || sheets.Count == 0) return "";

            XmlNode alvo = null;
            foreach (XmlNode s in sheets)
            {
                if (string.Equals(ObterAtributo(s, "name"), nomeAba, StringComparison.OrdinalIgnoreCase))
                {
                    alvo = s;
                    break;
                }
            }
            if (alvo == null) alvo = sheets[0];

            string rId = "";
            if (alvo.Attributes != null)
            {
                foreach (XmlAttribute at in alvo.Attributes)
                {
                    if (at.LocalName == "id" && at.NamespaceURI == NsRel)
                    {
                        rId = at.Value;
                        break;
                    }
                }
            }
            if (string.IsNullOrEmpty(rId)) return "";

            XmlDocument relsDoc = CarregarXmlEntrada(relsEntry);
            XmlNamespaceManager nsRel = new XmlNamespaceManager(relsDoc.NameTable);
            nsRel.AddNamespace("pr", NsPkgRel);
            XmlNodeList rels = relsDoc.SelectNodes("//pr:Relationships/pr:Relationship", nsRel);
            if (rels == null) return "";

            foreach (XmlNode rn in rels)
            {
                if (string.Equals(ObterAtributo(rn, "Id"), rId, StringComparison.Ordinal))
                {
                    string target = NormalizarCaminhoZip(ObterAtributo(rn, "Target"));
                    if (target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                        return target;
                    return "xl/" + target.TrimStart('/');
                }
            }
            return "";
        }

        private static string FormatarDataExcelSeSerial(string val)
        {
            if (string.IsNullOrWhiteSpace(val)) return "";
            double oa;
            if (double.TryParse(val.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out oa) && oa >= 30000 && oa <= 80000)
            {
                try { return DateTime.FromOADate(oa).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture); }
                catch { }
            }
            return val.Trim();
        }

        private static string NormalizarCaminhoZip(string path)
        {
            return (path ?? "").Replace('\\', '/').TrimStart('/');
        }

        private static ZipArchiveEntry ObterEntradaZip(ZipArchive zip, string pathNorm)
        {
            string alvo = NormalizarCaminhoZip(pathNorm);
            foreach (ZipArchiveEntry e in zip.Entries)
            {
                if (string.Equals(NormalizarCaminhoZip(e.FullName), alvo, StringComparison.OrdinalIgnoreCase))
                    return e;
            }
            return null;
        }

        private static XmlDocument CarregarXmlEntrada(ZipArchiveEntry entry)
        {
            XmlDocument doc = new XmlDocument();
            doc.PreserveWhitespace = false;
            doc.XmlResolver = null;
            using (Stream st = entry.Open())
            {
                doc.Load(st);
            }
            return doc;
        }

        private static byte[] SerializarXmlUtf8SemBom(XmlDocument doc)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                XmlWriterSettings settings = new XmlWriterSettings();
                settings.Encoding = new UTF8Encoding(false);
                settings.Indent = false;
                settings.OmitXmlDeclaration = false;
                using (XmlWriter xw = XmlWriter.Create(ms, settings))
                {
                    doc.Save(xw);
                }
                return ms.ToArray();
            }
        }

        private static XmlNamespaceManager CriarNsManager(XmlDocument doc)
        {
            XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("x", NsMain);
            ns.AddNamespace("r", NsRel);
            return ns;
        }

        private static string ObterAtributo(XmlNode node, string nome)
        {
            if (node == null || node.Attributes == null) return "";
            XmlAttribute a = node.Attributes[nome];
            return a != null ? (a.Value ?? "") : "";
        }

        public static int ExtrairIndiceColuna(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return 0;
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char c = cellRef[i];
                if (c >= 'A' && c <= 'Z') col = (col * 26) + (c - 'A' + 1);
                else if (c >= 'a' && c <= 'z') col = (col * 26) + (c - 'a' + 1);
                else break;
            }
            return col;
        }

        public static string IndiceParaColuna(int colIdx)
        {
            string res = "";
            int n = colIdx;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                res = (char)('A' + rem) + res;
                n = (n - 1) / 26;
            }
            return res;
        }
    }
}
