using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Kansai
{
    public static class CsvService
    {
        private static readonly object _csvLock = new object();

        private static string[] LerLinhasArquivoComEncodingSeguro(string caminhoCsv)
        {
            byte[] raw = null;
            for (int tent = 1; tent <= 3; tent++)
            {
                try
                {
                    raw = File.ReadAllBytes(caminhoCsv);
                    break;
                }
                catch
                {
                    if (tent == 3) throw;
                    Thread.Sleep(150);
                }
            }
            if (raw == null || raw.Length == 0) return new string[0];

            // Detecta UTF-8 estrito (com ou sem BOM); faz fallback automatico para Windows-1252 se Excel re-salvou em ANSI
            Encoding utf8Estrito = new UTF8Encoding(false, true);
            string texto;
            try
            {
                int offset = (raw.Length >= 3 && raw[0] == 0xEF && raw[1] == 0xBB && raw[2] == 0xBF) ? 3 : 0;
                texto = utf8Estrito.GetString(raw, offset, raw.Length - offset);
            }
            catch
            {
                try { texto = Encoding.GetEncoding(1252).GetString(raw); }
                catch { texto = Encoding.Default.GetString(raw); }
            }

            return texto.Split(new string[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
        }

        private static char DetectarDelimitadorCabecalho(string cab)
        {
            if (string.IsNullOrEmpty(cab)) return ';';
            int pv = 0, vg = 0;
            bool inQ = false;
            for (int i = 0; i < cab.Length; i++)
            {
                char c = cab[i];
                if (c == '"') inQ = !inQ;
                else if (!inQ)
                {
                    if (c == ';') pv++;
                    else if (c == ',') vg++;
                }
            }
            return (pv > vg) ? ';' : ',';
        }

        public static List<CsvLinha> LerLinhas(string caminhoCsv, out char delimitador)
        {
            bool cabValido;
            return LerLinhasInterno(caminhoCsv, out delimitador, out cabValido);
        }

        private static List<CsvLinha> LerLinhasInterno(string caminhoCsv, out char delimitador, out bool cabecalhoValido)
        {
            delimitador = ';';
            cabecalhoValido = true;
            List<CsvLinha> lista = new List<CsvLinha>();
            if (string.IsNullOrWhiteSpace(caminhoCsv))
                return lista;

            string bak = caminhoCsv + ".bak";
            if (!File.Exists(caminhoCsv) && File.Exists(bak))
            {
                try { File.Copy(bak, caminhoCsv, true); } catch { }
            }
            if (!File.Exists(caminhoCsv))
                return lista;

            string[] linhasTexto = LerLinhasArquivoComEncodingSeguro(caminhoCsv);
            if (linhasTexto.Length == 0) return lista;

            string cab = linhasTexto[0];
            delimitador = DetectarDelimitadorCabecalho(cab);

            List<string> headers = ParseCsvLine(cab, delimitador);
            int idxMod = FindCol(headers, "Modelo", "Model");
            int idxHost = FindCol(headers, "Hostname", "Host");
            int idxSerial = FindCol(headers, "SerialNumber", "Serial Number", "Serial");
            int idxArm = FindCol(headers, "Armazenamento", "Disco", "Storage");
            int idxProb = FindCol(headers, "Problema", "Teclado", "Keyboard", "Defeito");
            int idxData = FindCol(headers, "DataColeta", "Data", "Data Coleta", "ColetadoEm");
            int idxObs = FindCol(headers, "Observacao", "Observação", "Obs");

            if (idxHost < 0 && idxSerial < 0)
            {
                cabecalhoValido = false;
                return lista;
            }

            string dataEstimadaArq = "";
            try
            {
                dataEstimadaArq = "~" + File.GetLastWriteTime(caminhoCsv).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            }
            catch { }

            for (int i = 1; i < linhasTexto.Length; i++)
            {
                if (string.IsNullOrWhiteSpace(linhasTexto[i])) continue;
                List<string> cols = ParseCsvLine(linhasTexto[i], delimitador);
                string h = GetCol(cols, idxHost);
                string s = GetCol(cols, idxSerial);
                if (string.IsNullOrWhiteSpace(h) && string.IsNullOrWhiteSpace(s)) continue;

                string dt = GetCol(cols, idxData);
                if (string.IsNullOrWhiteSpace(dt))
                    dt = dataEstimadaArq;

                lista.Add(new CsvLinha
                {
                    Modelo = GetCol(cols, idxMod),
                    Hostname = h,
                    SerialNumber = s,
                    Armazenamento = GetCol(cols, idxArm),
                    Problema = GetCol(cols, idxProb),
                    DataColeta = dt,
                    Observacao = GetCol(cols, idxObs)
                });
            }

            return lista;
        }

        private static string SanitizarNomeArquivo(string nome)
        {
            string s = (nome ?? "Escola").Trim();
            char[] inv = Path.GetInvalidFileNameChars();
            for (int i = 0; i < inv.Length; i++) s = s.Replace(inv[i], '_');
            return string.IsNullOrWhiteSpace(s) ? "Escola" : s;
        }

        public static ResultadoCsv Registrar(
            string pastaRelatorios,
            string chaveEscola,
            string modelo,
            string hostname,
            string serialNumber,
            string armazenamento,
            string problema,
            string observacaoExtra)
        {
            lock (_csvLock)
            {
                if (!Directory.Exists(pastaRelatorios))
                    Directory.CreateDirectory(pastaRelatorios);

                string caminhoCsv = Path.Combine(pastaRelatorios, SanitizarNomeArquivo(chaveEscola) + ".csv");
                string modLimpo = (modelo ?? "").Trim();
                string hostLimpo = (hostname ?? "").Trim();
                string serialLimpo = (serialNumber ?? "").Trim();
                string armLimpo = (armazenamento ?? "").Trim();
                string probLimpo = (problema ?? "").Trim();
                string obsExtraLimpa = (observacaoExtra ?? "").Trim();
                string agoraColeta = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture);
                bool serialValido = HardwareService.SerialEhValido(serialLimpo);

                char delimitador;
                bool cabValido;
                List<CsvLinha> existentes = LerLinhasInterno(caminhoCsv, out delimitador, out cabValido);
                if (!cabValido && File.Exists(caminhoCsv) && new FileInfo(caminhoCsv).Length > 0)
                {
                    throw new IOException("Cabeçalho do CSV existente não reconhecido (preservado sem sobrescrever): " + caminhoCsv);
                }

                List<CsvLinha> normais = new List<CsvLinha>();
                List<CsvLinha> alertas = new List<CsvLinha>();
                for (int i = 0; i < existentes.Count; i++)
                {
                    if (string.IsNullOrWhiteSpace(existentes[i].Observacao))
                        normais.Add(existentes[i]);
                    else
                        alertas.Add(existentes[i]);
                }

                List<CsvLinha> ordenadas = new List<CsvLinha>(normais.Count + alertas.Count);
                ordenadas.AddRange(normais);
                ordenadas.AddRange(alertas);

                int? linhaHostnameIgual = null;
                int? linhaSerialIgual = null;
                CsvLinha existenteExato = null;

                bool hostNaoGenerico = !string.IsNullOrWhiteSpace(hostLimpo)
                    && !string.Equals(hostLimpo, "ALUNO", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(hostLimpo, "DESKTOP", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(hostLimpo, "NOTEBOOK", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(hostLimpo, "USUARIO", StringComparison.OrdinalIgnoreCase);

                for (int idx = 0; idx < ordenadas.Count; idx++)
                {
                    CsvLinha item = ordenadas[idx];
                    int numLinha = idx + 2;
                    bool mesmoHost = string.Equals(item.Hostname, hostLimpo, StringComparison.OrdinalIgnoreCase);
                    bool mesmoSerial = string.Equals(item.SerialNumber, serialLimpo, StringComparison.OrdinalIgnoreCase);
                    bool itemSerialValido = HardwareService.SerialEhValido(item.SerialNumber);

                    // Mesmo SerialNumber valido: atualiza a linha existente (inclusive se o Hostname mudou, sem criar linha duplicada!)
                    if (serialValido && mesmoSerial)
                    {
                        existenteExato = item;
                        break;
                    }
                    // Idempotencia para notebook sem S/N valido: se Hostname (nao generico) + Modelo + Armazenamento coincidirem com outra linha sem S/N, atualiza em vez de duplicar
                    if (!serialValido && !itemSerialValido && hostNaoGenerico && mesmoHost
                        && string.Equals(item.Modelo, modLimpo, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(item.Armazenamento, armLimpo, StringComparison.OrdinalIgnoreCase))
                    {
                        existenteExato = item;
                        break;
                    }
                    if (mesmoHost && !linhaHostnameIgual.HasValue)
                        linhaHostnameIgual = numLinha;
                    if (serialValido && mesmoSerial && !linhaSerialIgual.HasValue)
                        linhaSerialIgual = numLinha;
                }

                string motivo = "NOVO";
                string observacao = "";

                if (existenteExato != null)
                {
                    bool alterou = false;
                    bool modNovoEhOutro = string.Equals(modLimpo, "OUTRO", StringComparison.OrdinalIgnoreCase);
                    bool modAtualEhOutro = string.IsNullOrWhiteSpace(existenteExato.Modelo)
                        || string.Equals(existenteExato.Modelo, "OUTRO", StringComparison.OrdinalIgnoreCase);

                    // Mesmo S/N valido com Hostname diferente: atualiza Hostname na mesma linha e registra nota
                    if (!string.IsNullOrWhiteSpace(hostLimpo)
                        && !string.Equals(existenteExato.Hostname, hostLimpo, StringComparison.OrdinalIgnoreCase))
                    {
                        string hostAntigo = (existenteExato.Hostname ?? "").Trim();
                        existenteExato.Hostname = hostLimpo;
                        if (!string.IsNullOrEmpty(hostAntigo))
                        {
                            string notaHost = "Hostname alterado (anterior: " + hostAntigo + ")";
                            string obsH = (existenteExato.Observacao ?? "").Trim();
                            if (obsH.IndexOf(notaHost, StringComparison.OrdinalIgnoreCase) < 0)
                            {
                                existenteExato.Observacao = string.IsNullOrEmpty(obsH)
                                    ? notaHost
                                    : (obsH + "; " + notaHost);
                            }
                        }
                        alterou = true;
                    }

                    // Nunca sobrescreve um modelo valido ja detectado por "OUTRO" se WMI falhar numa 2a passada!
                    if (!string.IsNullOrWhiteSpace(modLimpo)
                        && (!modNovoEhOutro || modAtualEhOutro)
                        && !string.Equals(existenteExato.Modelo, modLimpo, StringComparison.Ordinal))
                    {
                        existenteExato.Modelo = modLimpo;
                        alterou = true;
                    }
                    if (!string.IsNullOrWhiteSpace(armLimpo) && (armLimpo != "NAO_IDENTIFICADO" || string.IsNullOrWhiteSpace(existenteExato.Armazenamento)))
                    {
                        if (existenteExato.Armazenamento != armLimpo)
                        {
                            existenteExato.Armazenamento = armLimpo;
                            alterou = true;
                        }
                    }
                    if (existenteExato.Problema != probLimpo)
                    {
                        existenteExato.Problema = probLimpo;
                        alterou = true;
                    }
                    // Mescla observacaoExtra (ex.: alerta de eMMC/SSD) tambem em equipamentos ja cadastrados!
                    if (!string.IsNullOrWhiteSpace(obsExtraLimpa))
                    {
                        string obsAtual = (existenteExato.Observacao ?? "").Trim();
                        if (obsAtual.IndexOf(obsExtraLimpa, StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            existenteExato.Observacao = string.IsNullOrEmpty(obsAtual)
                                ? obsExtraLimpa
                                : (obsAtual + "; " + obsExtraLimpa);
                            alterou = true;
                        }
                    }
                    if (string.IsNullOrWhiteSpace(existenteExato.DataColeta) || existenteExato.DataColeta.StartsWith("~") || alterou)
                    {
                        existenteExato.DataColeta = agoraColeta;
                        alterou = true;
                    }

                    if (!alterou)
                    {
                        return new ResultadoCsv
                        {
                            Registrado = false,
                            Motivo = "DUPLICADO",
                            Observacao = existenteExato.Observacao,
                            CaminhoCsv = caminhoCsv
                        };
                    }

                    motivo = "ATUALIZADO";
                    observacao = existenteExato.Observacao;
                }
                else
                {
                    List<string> partesObs = new List<string>();
                    if (linhaHostnameIgual.HasValue)
                        partesObs.Add("Hostname igual ao do equipamento da linha " + linhaHostnameIgual.Value);
                    if (linhaSerialIgual.HasValue)
                        partesObs.Add("SerialNumber igual ao do equipamento da linha " + linhaSerialIgual.Value);
                    if (!string.IsNullOrWhiteSpace(obsExtraLimpa))
                        partesObs.Add(obsExtraLimpa);

                    observacao = string.Join("; ", partesObs.ToArray());

                    CsvLinha novo = new CsvLinha
                    {
                        Modelo = modLimpo,
                        Hostname = hostLimpo,
                        SerialNumber = serialLimpo,
                        Armazenamento = armLimpo,
                        Problema = probLimpo,
                        DataColeta = agoraColeta,
                        Observacao = observacao
                    };

                    if (string.IsNullOrWhiteSpace(observacao))
                    {
                        int linhaInsercao = normais.Count + 2;
                        for (int i = 0; i < alertas.Count; i++)
                        {
                            alertas[i].Observacao = Regex.Replace(
                                alertas[i].Observacao,
                                @"(?<=da linha )(\d+)",
                                delegate(Match m)
                                {
                                    int n;
                                    if (!int.TryParse(m.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out n))
                                        return m.Value;
                                    return (n >= linhaInsercao) ? (n + 1).ToString(CultureInfo.InvariantCulture) : m.Value;
                                });
                        }
                        normais.Add(novo);
                    }
                    else
                    {
                        motivo = "ALERTA";
                        alertas.Add(novo);
                    }
                }

                List<CsvLinha> finalLista = new List<CsvLinha>(normais.Count + alertas.Count);
                finalLista.AddRange(normais);
                finalLista.AddRange(alertas);

                SalvarAtomico(caminhoCsv, finalLista, delimitador);

                return new ResultadoCsv
                {
                    Registrado = true,
                    Motivo = motivo,
                    Observacao = observacao,
                    CaminhoCsv = caminhoCsv
                };
            }
        }

        public static bool AtualizarOuExcluirLinha(
            string pastaRelatorios,
            string chaveEscola,
            string serialOriginal,
            string hostnameOriginal,
            string dataOriginal,
            string novoProblema,
            string novaObservacao,
            bool excluir)
        {
            return AtualizarOuExcluirLinha(
                pastaRelatorios,
                chaveEscola,
                serialOriginal,
                hostnameOriginal,
                dataOriginal,
                null,
                null,
                null,
                null,
                novoProblema,
                novaObservacao,
                excluir);
        }

        public static bool AtualizarOuExcluirLinha(
            string pastaRelatorios,
            string chaveEscola,
            string serialOriginal,
            string hostnameOriginal,
            string dataOriginal,
            string novoModelo,
            string novoHostname,
            string novoSerial,
            string novoDisco,
            string novoProblema,
            string novaObservacao,
            bool excluir)
        {
            lock (_csvLock)
            {
                string caminhoCsv = Path.Combine(pastaRelatorios, SanitizarNomeArquivo(chaveEscola) + ".csv");
                if (!File.Exists(caminhoCsv)) return false;

                char delimitador;
                bool cabValido;
                List<CsvLinha> linhas = LerLinhasInterno(caminhoCsv, out delimitador, out cabValido);
                if (!cabValido || linhas.Count == 0) return false;

                string sOrig = (serialOriginal ?? "").Trim();
                string hOrig = (hostnameOriginal ?? "").Trim();
                string dOrig = (dataOriginal ?? "").Trim();
                bool sValido = HardwareService.SerialEhValido(sOrig);

                int idxAlvo = -1;
                for (int i = 0; i < linhas.Count; i++)
                {
                    CsvLinha l = linhas[i];
                    bool bateSerial = string.Equals((l.SerialNumber ?? "").Trim(), sOrig, StringComparison.OrdinalIgnoreCase);
                    bool bateHost = string.Equals((l.Hostname ?? "").Trim(), hOrig, StringComparison.OrdinalIgnoreCase);
                    bool bateData = string.Equals((l.DataColeta ?? "").Trim(), dOrig, StringComparison.OrdinalIgnoreCase);

                    if (bateSerial && bateHost && bateData)
                    {
                        idxAlvo = i;
                        break;
                    }
                    if (idxAlvo < 0 && sValido && bateSerial && bateHost)
                    {
                        idxAlvo = i;
                    }
                    if (idxAlvo < 0 && sValido && bateSerial)
                    {
                        idxAlvo = i;
                    }
                }

                if (idxAlvo < 0) return false;

                if (excluir)
                {
                    linhas.RemoveAt(idxAlvo);
                }
                else
                {
                    if (novoModelo != null) linhas[idxAlvo].Modelo = novoModelo.Trim();
                    if (novoHostname != null) linhas[idxAlvo].Hostname = novoHostname.Trim();
                    if (novoSerial != null) linhas[idxAlvo].SerialNumber = novoSerial.Trim();
                    if (novoDisco != null) linhas[idxAlvo].Armazenamento = novoDisco.Trim();
                    linhas[idxAlvo].Problema = (novoProblema ?? "").Trim();
                    linhas[idxAlvo].Observacao = (novaObservacao ?? "").Trim();
                }

                SalvarAtomico(caminhoCsv, linhas, delimitador);
                return true;
            }
        }

        public static void ObterResumoDiaEscola(
            string pastaRelatorios,
            string chaveEscola,
            string serialAtual,
            out int atendidosHoje,
            out int totalEscola,
            out CsvLinha registroExistente)
        {
            atendidosHoje = 0;
            totalEscola = 0;
            registroExistente = null;

            if (string.IsNullOrWhiteSpace(pastaRelatorios) || string.IsNullOrWhiteSpace(chaveEscola))
                return;

            string caminhoCsv = Path.Combine(pastaRelatorios, SanitizarNomeArquivo(chaveEscola) + ".csv");
            if (!File.Exists(caminhoCsv)) return;

            string hojePrefixo = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            string sBusca = (serialAtual ?? "").Trim();
            bool sBuscaValido = HardwareService.SerialEhValido(sBusca);

            try
            {
                char delim;
                List<CsvLinha> linhas = LerLinhas(caminhoCsv, out delim);
                totalEscola = linhas.Count;
                for (int i = 0; i < linhas.Count; i++)
                {
                    CsvLinha l = linhas[i];
                    string dt = (l.DataColeta ?? "").Trim();
                    if (!dt.StartsWith("~") && dt.StartsWith(hojePrefixo, StringComparison.Ordinal))
                        atendidosHoje++;
                    if (registroExistente == null && sBuscaValido
                        && string.Equals((l.SerialNumber ?? "").Trim(), sBusca, StringComparison.OrdinalIgnoreCase))
                    {
                        registroExistente = l;
                    }
                }
            }
            catch { }
        }

        private static void SalvarAtomico(string caminhoCsv, List<CsvLinha> linhas, char delim)
        {
            string sep = delim.ToString();
            string bak = caminhoCsv + ".bak";
            for (int tent = 1; tent <= 3; tent++)
            {
                string temp = caminhoCsv + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    using (FileStream fs = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
                    using (StreamWriter sw = new StreamWriter(fs, new UTF8Encoding(true)))
                    {
                        sw.WriteLine(string.Join(sep, new string[] {
                            Escape("Modelo"), Escape("Hostname"), Escape("SerialNumber"), Escape("Armazenamento"), Escape("Problema"), Escape("DataColeta"), Escape("Observacao")
                        }));
                        for (int i = 0; i < linhas.Count; i++)
                        {
                            CsvLinha l = linhas[i];
                            sw.WriteLine(string.Join(sep, new string[] {
                                Escape(l.Modelo), Escape(l.Hostname), Escape(l.SerialNumber), Escape(l.Armazenamento), Escape(l.Problema), Escape(l.DataColeta), Escape(l.Observacao)
                            }));
                        }
                        sw.Flush();
                        fs.Flush(true);
                    }

                    if (File.Exists(caminhoCsv))
                    {
                        try
                        {
                            File.Replace(temp, caminhoCsv, bak, true);
                        }
                        catch
                        {
                            try { File.Copy(caminhoCsv, bak, true); } catch { }
                            File.Delete(caminhoCsv);
                            File.Move(temp, caminhoCsv);
                        }
                    }
                    else
                    {
                        File.Move(temp, caminhoCsv);
                    }
                    return;
                }
                catch
                {
                    try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                    if (tent == 3) throw;
                    Thread.Sleep(1000);
                }
            }
        }

        private static string Escape(string s)
        {
            if (s == null) s = "";
            string limpo = s.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ");
            if (limpo.Length > 0)
            {
                char c0 = limpo[0];
                if (c0 == '=' || c0 == '+' || c0 == '-' || c0 == '@')
                    limpo = "'" + limpo;
            }
            return "\"" + limpo.Replace("\"", "\"\"") + "\"";
        }

        private static int FindCol(List<string> headers, params string[] names)
        {
            for (int i = 0; i < headers.Count; i++)
            {
                string h = headers[i].Trim();
                for (int j = 0; j < names.Length; j++)
                {
                    if (string.Equals(h, names[j], StringComparison.OrdinalIgnoreCase))
                        return i;
                }
            }
            return -1;
        }

        private static string GetCol(List<string> cols, int idx)
        {
            if (idx < 0 || idx >= cols.Count) return "";
            return (cols[idx] ?? "").Trim();
        }

        private static List<string> ParseCsvLine(string line, char delim)
        {
            List<string> cols = new List<string>();
            StringBuilder sb = new StringBuilder();
            bool inQuotes = false;
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"')
                        {
                            sb.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
                else
                {
                    if (c == '"') inQuotes = true;
                    else if (c == delim)
                    {
                        cols.Add(sb.ToString());
                        sb.Length = 0;
                    }
                    else sb.Append(c);
                }
            }
            cols.Add(sb.ToString());
            return cols;
        }
    }
}
