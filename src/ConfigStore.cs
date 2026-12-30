using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Management;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace Kansai
{
    public static class ConfigStore
    {
        private static readonly byte[] MagicHeader = Encoding.ASCII.GetBytes("KTCMP01!");
        private static readonly byte[] HardwareBoundHeader = Encoding.ASCII.GetBytes("KTCMP02!");
        private static readonly byte[] _m1 = new byte[]
        {
            0x11, 0x0E, 0xFB, 0xC5, 0xA1, 0xD1, 0x32, 0x6E, 0x3B, 0x30, 0x08, 0xF6,
            0xF5, 0xB2, 0x9D, 0x7D, 0x45, 0x7D, 0x5E, 0xC2, 0xF1, 0xD5, 0xBE, 0x9C,
            0x75, 0x79, 0x2D, 0x1C, 0xEA, 0xD7, 0xFA, 0xE7, 0xC8, 0x27, 0x06, 0x67
        };

        internal static byte[] DesmascararBytes(byte[] dados, byte semente, byte passo)
        {
            byte[] res = new byte[dados.Length];
            for (int i = 0; i < dados.Length; i++)
                res[i] = (byte)(dados[i] ^ (byte)((semente + (i * passo)) & 0xFF));
            return res;
        }

        private static byte[] AppMasterMaterial { get { return DesmascararBytes(_m1, 0x5A, 0x1D); } }

        private static readonly object _saveLock = new object();
        public static bool UltimaLeituraFalhouPorCriptografia { get; private set; }
        private static bool _sobrescritaAutorizadaAposFalha;

        public static void AutorizarSobrescritaAposFalha()
        {
            _sobrescritaAutorizadaAposFalha = true;
        }

        public static string ObterCaminhoConfig(string pastaBase)
        {
            return Path.Combine(Program.NormalizarPastaBase(pastaBase), "config.dat");
        }

        public static byte[] CriptografarTextoComHardware(string pastaBase, string textoPlano)
        {
            bool hwConfiavel;
            string hwAtual = ObterIdHardwareParaConfig(pastaBase, out hwConfiavel);
            if (!hwConfiavel || string.IsNullOrWhiteSpace(hwAtual))
                throw new CryptographicException("Identificador de hardware temporariamente indisponível (WMI). Operação abortada para proteger seus dados.");

            byte[] mat = DerivarMaterialComHardware(hwAtual);
            try
            {
                return CriptografarComChaveEHeader(textoPlano, HardwareBoundHeader, mat);
            }
            finally
            {
                if (mat != null) Array.Clear(mat, 0, mat.Length);
            }
        }

        public static string DescriptografarTextoComHardware(string pastaBase, byte[] blob, out bool formatoLegado)
        {
            formatoLegado = false;
            if (blob != null && MatchesHeader(blob, HardwareBoundHeader))
            {
                bool hwConfiavel;
                string hwAtual = ObterIdHardwareParaConfig(pastaBase, out hwConfiavel);
                if (!hwConfiavel || string.IsNullOrWhiteSpace(hwAtual))
                    throw new CryptographicException("Identificador de hardware temporariamente indisponível (WMI).");

                byte[] mat = DerivarMaterialComHardware(hwAtual);
                try
                {
                    return DescriptografarComChaveEHeader(blob, HardwareBoundHeader, mat);
                }
                finally
                {
                    if (mat != null) Array.Clear(mat, 0, mat.Length);
                }
            }
            formatoLegado = true;
            return DescriptografarTexto(blob);
        }

        private static string ObterIdHardwareParaConfig(string pastaBase, out bool confiavel)
        {
            return HardwareIdHelper.ObterIdHardwareConfiavelParaConfig(pastaBase, out confiavel);
        }

        private static byte[] DerivarMaterialComHardware(string hwId)
        {
            byte[] baseMat = AppMasterMaterial;
            byte[] sufixo = Encoding.UTF8.GetBytes("::HW::" + (hwId ?? "").Trim().ToUpperInvariant());
            byte[] combinado = new byte[baseMat.Length + sufixo.Length];
            Buffer.BlockCopy(baseMat, 0, combinado, 0, baseMat.Length);
            Buffer.BlockCopy(sufixo, 0, combinado, baseMat.Length, sufixo.Length);
            return combinado;
        }

        public static AppConfig Carregar(string pastaBase)
        {
            UltimaLeituraFalhouPorCriptografia = false;
            _sobrescritaAutorizadaAposFalha = false;
            string caminho = ObterCaminhoConfig(pastaBase);
            string bak = caminho + ".bak";
            if (!File.Exists(caminho) && File.Exists(bak))
            {
                try { File.Copy(bak, caminho, true); } catch { }
            }
            if (!File.Exists(caminho))
            {
                return new AppConfig();
            }

            try
            {
                byte[] blob = File.ReadAllBytes(caminho);
                bool precisaMigrarParaHw;
                string json = DescriptografarTextoComHardware(pastaBase, blob, out precisaMigrarParaHw);
                return ParsearAppConfigJson(pastaBase, json, precisaMigrarParaHw);
            }
            catch
            {
                if (File.Exists(bak))
                {
                    try
                    {
                        byte[] blobBak = File.ReadAllBytes(bak);
                        bool legBak;
                        string jsonBak = DescriptografarTextoComHardware(pastaBase, blobBak, out legBak);
                        return ParsearAppConfigJson(pastaBase, jsonBak, false);
                    }
                    catch { }
                }
                UltimaLeituraFalhouPorCriptografia = true;
                return new AppConfig();
            }
        }

        private static AppConfig ParsearAppConfigJson(string pastaBase, string json, bool precisaMigrarParaHw)
        {
            JavaScriptSerializer ser = new JavaScriptSerializer();
            Dictionary<string, object> d = ser.Deserialize<Dictionary<string, object>>(json);
            AppConfig cfg = LerAppConfigDeMapa(d);
            if (cfg.Escolas == null) cfg.Escolas = new List<EscolaConfig>();
            if (cfg.EspacoMinimoGb <= 0) cfg.EspacoMinimoGb = 4.0;
            if (!cfg.InstaladorManual && string.IsNullOrWhiteSpace(cfg.NomeInstalador)) cfg.NomeInstalador = "Verificador.exe";
            if (string.IsNullOrWhiteSpace(cfg.WifiSsid)) cfg.WifiSsid = WifiService.SsidPadrao;
            if (string.IsNullOrWhiteSpace(cfg.LocalAdminUsuario)) cfg.LocalAdminUsuario = LocalAdminService.UsuarioPadrao;

            if (precisaMigrarParaHw)
            {
                bool hwOk;
                HardwareIdHelper.ObterIdHardwareConfiavelParaConfig(pastaBase, out hwOk);
                if (hwOk)
                {
                    try { Salvar(pastaBase, cfg); } catch { }
                }
            }
            return cfg;
        }

        public static void Salvar(string pastaBase, AppConfig config)
        {
            if (config == null) config = new AppConfig();
            if (config.Escolas == null) config.Escolas = new List<EscolaConfig>();

            lock (_saveLock)
            {
                string caminho = ObterCaminhoConfig(pastaBase);
                if (UltimaLeituraFalhouPorCriptografia && File.Exists(caminho) && !_sobrescritaAutorizadaAposFalha)
                {
                    throw new InvalidOperationException("O arquivo config.dat atual não pôde ser descriptografado neste hardware. Sobrescrita bloqueada para proteger suas configurações.");
                }

                JavaScriptSerializer ser = new JavaScriptSerializer();
                string json = ser.Serialize(ConverterAppConfigParaMapa(config));
                byte[] blob = CriptografarTextoComHardware(pastaBase, json);

                string dir = Path.GetDirectoryName(caminho);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    Directory.CreateDirectory(dir);

                if (UltimaLeituraFalhouPorCriptografia && File.Exists(caminho))
                {
                    try
                    {
                        string rec = caminho + ".bak_recovery_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
                        File.Copy(caminho, rec, true);
                    }
                    catch { }
                }

                string temp = caminho + "." + Guid.NewGuid().ToString("N") + ".tmp";
                string bak = caminho + ".bak";
                try
                {
                    using (FileStream fs = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        fs.Write(blob, 0, blob.Length);
                        fs.Flush(true);
                    }

                    if (File.Exists(caminho))
                    {
                        try
                        {
                            File.Replace(temp, caminho, bak, true);
                        }
                        catch
                        {
                            try { File.Copy(caminho, bak, true); } catch { }
                            File.Delete(caminho);
                            File.Move(temp, caminho);
                        }
                    }
                    else
                    {
                        File.Move(temp, caminho);
                    }
                    UltimaLeituraFalhouPorCriptografia = false;
                    _sobrescritaAutorizadaAposFalha = false;
                }
                catch
                {
                    try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                    throw;
                }
            }
        }

        private static AppConfig LerAppConfigDeMapa(Dictionary<string, object> d)
        {
            AppConfig cfg = new AppConfig();
            if (d == null) return cfg;

            cfg.EscolaAtiva = LerStr(d, "EscolaAtiva", cfg.EscolaAtiva);
            cfg.NomeInstalador = LerStr(d, "NomeInstalador", cfg.NomeInstalador);
            cfg.InstaladorManual = LerBool(d, "InstaladorManual", cfg.InstaladorManual);
            cfg.EspacoMinimoGb = LerDouble(d, "EspacoMinimoGb", cfg.EspacoMinimoGb);
            cfg.ModoLimpezaPadrao = LerInt(d, "ModoLimpezaPadrao", cfg.ModoLimpezaPadrao);
            cfg.InstalarBlueMonitorPadrao = LerBool(d, "InstalarBlueMonitorPadrao", cfg.InstalarBlueMonitorPadrao);
            cfg.RemoverPerfisPadrao = LerBool(d, "RemoverPerfisPadrao", cfg.RemoverPerfisPadrao);
            cfg.EjetarPendriveAuto = LerBool(d, "EjetarPendriveAuto", cfg.EjetarPendriveAuto);
            cfg.InstalarTarefaSemanal = false;
            cfg.ForcarWifiPadrao = LerBool(d, "ForcarWifiPadrao", cfg.ForcarWifiPadrao);
            cfg.WifiSsid = LerStr(d, "WifiSsid", cfg.WifiSsid);
            cfg.WifiUsarSenhaPadrao = LerBool(d, "WifiUsarSenhaPadrao", cfg.WifiUsarSenhaPadrao);
            cfg.WifiSenhaCustom = LerStr(d, "WifiSenhaCustom", cfg.WifiSenhaCustom);
            cfg.TentarContaLocalAuto = LerBool(d, "TentarContaLocalAuto", cfg.TentarContaLocalAuto);
            cfg.LocalAdminUsuario = LerStr(d, "LocalAdminUsuario", cfg.LocalAdminUsuario);
            cfg.LocalAdminUsarSenhaPadrao = LerBool(d, "LocalAdminUsarSenhaPadrao", cfg.LocalAdminUsarSenhaPadrao);
            cfg.LocalAdminSenhaCustom = LerStr(d, "LocalAdminSenhaCustom", cfg.LocalAdminSenhaCustom);
            cfg.LocalAdminUsuario2 = LerStr(d, "LocalAdminUsuario2", cfg.LocalAdminUsuario2);
            cfg.LocalAdminSenha2Custom = LerStr(d, "LocalAdminSenha2Custom", cfg.LocalAdminSenha2Custom);
            cfg.DesativarWidgetsPadrao = LerBool(d, "DesativarWidgetsPadrao", cfg.DesativarWidgetsPadrao);
            cfg.DesativarCopilotPadrao = LerBool(d, "DesativarCopilotPadrao", cfg.DesativarCopilotPadrao);
            cfg.LimparEmmcSecundarioPadrao = LerBool(d, "LimparEmmcSecundarioPadrao", cfg.LimparEmmcSecundarioPadrao);
            cfg.LargurasColunasCsv = LerStr(d, "LargurasColunasCsv", cfg.LargurasColunasCsv);
            cfg.LargurasColunasXlsx = LerStr(d, "LargurasColunasXlsx", cfg.LargurasColunasXlsx);

            if (d.ContainsKey("Escolas") && d["Escolas"] is System.Collections.ArrayList)
            {
                System.Collections.ArrayList arr = (System.Collections.ArrayList)d["Escolas"];
                for (int i = 0; i < arr.Count; i++)
                {
                    Dictionary<string, object> item = arr[i] as Dictionary<string, object>;
                    if (item == null) continue;
                    cfg.Escolas.Add(new EscolaConfig
                    {
                        Chave = LerStr(item, "Chave", ""),
                        NomeCompleto = LerStr(item, "NomeCompleto", ""),
                        UsuarioAdmin = LerStr(item, "UsuarioAdmin", ""),
                        SenhaAdmin = LerStr(item, "SenhaAdmin", "")
                    });
                }
            }
            return cfg;
        }

        private static Dictionary<string, object> ConverterAppConfigParaMapa(AppConfig cfg)
        {
            List<Dictionary<string, object>> listaEscolas = new List<Dictionary<string, object>>();
            for (int i = 0; i < cfg.Escolas.Count; i++)
            {
                EscolaConfig e = cfg.Escolas[i];
                if (e == null) continue;
                Dictionary<string, object> me = new Dictionary<string, object>();
                me["Chave"] = e.Chave ?? "";
                me["NomeCompleto"] = e.NomeCompleto ?? "";
                me["UsuarioAdmin"] = e.UsuarioAdmin ?? "";
                me["SenhaAdmin"] = e.SenhaAdmin ?? "";
                listaEscolas.Add(me);
            }

            Dictionary<string, object> d = new Dictionary<string, object>();
            d["EscolaAtiva"] = cfg.EscolaAtiva ?? "";
            d["NomeInstalador"] = cfg.NomeInstalador ?? "";
            d["InstaladorManual"] = cfg.InstaladorManual;
            d["EspacoMinimoGb"] = cfg.EspacoMinimoGb;
            d["ModoLimpezaPadrao"] = cfg.ModoLimpezaPadrao;
            d["InstalarBlueMonitorPadrao"] = cfg.InstalarBlueMonitorPadrao;
            d["RemoverPerfisPadrao"] = cfg.RemoverPerfisPadrao;
            d["EjetarPendriveAuto"] = cfg.EjetarPendriveAuto;
            d["InstalarTarefaSemanal"] = cfg.InstalarTarefaSemanal;
            d["ForcarWifiPadrao"] = cfg.ForcarWifiPadrao;
            d["WifiSsid"] = cfg.WifiSsid ?? "";
            d["WifiUsarSenhaPadrao"] = cfg.WifiUsarSenhaPadrao;
            d["WifiSenhaCustom"] = cfg.WifiSenhaCustom ?? "";
            d["TentarContaLocalAuto"] = cfg.TentarContaLocalAuto;
            d["LocalAdminUsuario"] = cfg.LocalAdminUsuario ?? "";
            d["LocalAdminUsarSenhaPadrao"] = cfg.LocalAdminUsarSenhaPadrao;
            d["LocalAdminSenhaCustom"] = cfg.LocalAdminSenhaCustom ?? "";
            d["LocalAdminUsuario2"] = cfg.LocalAdminUsuario2 ?? LocalAdminService.UsuarioPadrao2;
            d["LocalAdminSenha2Custom"] = cfg.LocalAdminSenha2Custom ?? "";
            d["DesativarWidgetsPadrao"] = cfg.DesativarWidgetsPadrao;
            d["DesativarCopilotPadrao"] = cfg.DesativarCopilotPadrao;
            d["LimparEmmcSecundarioPadrao"] = cfg.LimparEmmcSecundarioPadrao;
            d["LargurasColunasCsv"] = cfg.LargurasColunasCsv ?? "";
            d["LargurasColunasXlsx"] = cfg.LargurasColunasXlsx ?? "";
            d["Escolas"] = listaEscolas;
            return d;
        }

        private static string LerStr(Dictionary<string, object> d, string k, string defVal)
        {
            object v;
            return (d.TryGetValue(k, out v) && v != null) ? Convert.ToString(v) : defVal;
        }

        private static bool LerBool(Dictionary<string, object> d, string k, bool defVal)
        {
            object v;
            if (!d.TryGetValue(k, out v) || v == null) return defVal;
            try { return Convert.ToBoolean(v, CultureInfo.InvariantCulture); } catch { return defVal; }
        }

        private static int LerInt(Dictionary<string, object> d, string k, int defVal)
        {
            object v;
            if (!d.TryGetValue(k, out v) || v == null) return defVal;
            try { return Convert.ToInt32(v, CultureInfo.InvariantCulture); } catch { return defVal; }
        }

        private static double LerDouble(Dictionary<string, object> d, string k, double defVal)
        {
            object v;
            if (!d.TryGetValue(k, out v) || v == null) return defVal;
            try { return Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return defVal; }
        }

        public static int ImportarEscolasJsonLegado(string caminhoJson, AppConfig destino)
        {
            if (string.IsNullOrWhiteSpace(caminhoJson) || !File.Exists(caminhoJson))
                return 0;

            string texto = File.ReadAllText(caminhoJson, Encoding.UTF8);
            JavaScriptSerializer ser = new JavaScriptSerializer();
            Dictionary<string, object> raiz = ser.Deserialize<Dictionary<string, object>>(texto);
            if (raiz == null) return 0;

            if (raiz.ContainsKey("nome_instalador") && raiz["nome_instalador"] != null)
            {
                string inst = Convert.ToString(raiz["nome_instalador"]).Trim();
                if (!string.IsNullOrEmpty(inst)) destino.NomeInstalador = inst;
            }

            if (raiz.ContainsKey("espaco_minimo_gb") && raiz["espaco_minimo_gb"] != null)
            {
                double gb;
                string raw = Convert.ToString(raiz["espaco_minimo_gb"], CultureInfo.InvariantCulture).Replace(',', '.');
                if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out gb) && gb > 0)
                {
                    destino.EspacoMinimoGb = gb;
                }
            }

            int importadas = 0;
            if (raiz.ContainsKey("escolas") && raiz["escolas"] is Dictionary<string, object>)
            {
                Dictionary<string, object> mapa = (Dictionary<string, object>)raiz["escolas"];
                foreach (KeyValuePair<string, object> kv in mapa)
                {
                    Dictionary<string, object> info = kv.Value as Dictionary<string, object>;
                    if (info == null) continue;

                    string chave = kv.Key.Trim();
                    string nome = info.ContainsKey("nome_completo") && info["nome_completo"] != null
                        ? Convert.ToString(info["nome_completo"]).Trim() : chave;
                    string user = info.ContainsKey("usuario_admin") && info["usuario_admin"] != null
                        ? Convert.ToString(info["usuario_admin"]).Trim() : "";
                    string pass = info.ContainsKey("senha_admin") && info["senha_admin"] != null
                        ? Convert.ToString(info["senha_admin"]) : "";

                    EscolaConfig existente = null;
                    for (int i = 0; i < destino.Escolas.Count; i++)
                    {
                        if (string.Equals(destino.Escolas[i].Chave, chave, StringComparison.OrdinalIgnoreCase))
                        {
                            existente = destino.Escolas[i];
                            break;
                        }
                    }

                    if (existente == null)
                    {
                        destino.Escolas.Add(new EscolaConfig
                        {
                            Chave = chave,
                            NomeCompleto = nome,
                            UsuarioAdmin = user,
                            SenhaAdmin = pass
                        });
                    }
                    else
                    {
                        existente.NomeCompleto = nome;
                        existente.UsuarioAdmin = user;
                        existente.SenhaAdmin = pass;
                    }
                    importadas++;
                }
            }

            if (raiz.ContainsKey("escola_ativa") && raiz["escola_ativa"] != null)
            {
                string ativa = Convert.ToString(raiz["escola_ativa"]).Trim();
                if (!string.IsNullOrEmpty(ativa))
                    destino.EscolaAtiva = ativa;
            }
            if (string.IsNullOrEmpty(destino.EscolaAtiva) && destino.Escolas.Count > 0)
            {
                destino.EscolaAtiva = destino.Escolas[0].Chave;
            }

            return importadas;
        }

        private static void DerivarChaves(byte[] salt, byte[] masterMaterial, out byte[] encKey, out byte[] macKey)
        {
            using (Rfc2898DeriveBytes kdf = new Rfc2898DeriveBytes(masterMaterial, salt, 25000))
            {
                encKey = kdf.GetBytes(32);
                macKey = kdf.GetBytes(32);
            }
        }

        public static byte[] CriptografarTexto(string textoPlano)
        {
            return CriptografarComChave(textoPlano, AppMasterMaterial);
        }

        internal static byte[] CriptografarComChave(string textoPlano, byte[] masterMaterial)
        {
            return CriptografarComChaveEHeader(textoPlano, MagicHeader, masterMaterial);
        }

        private static byte[] CriptografarComChaveEHeader(string textoPlano, byte[] header, byte[] masterMaterial)
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(textoPlano ?? "");
            byte[] salt = new byte[16];
            byte[] iv = new byte[16];
            using (RNGCryptoServiceProvider rng = new RNGCryptoServiceProvider())
            {
                rng.GetBytes(salt);
                rng.GetBytes(iv);
            }

            byte[] encKey = null, macKey = null;
            try
            {
                DerivarChaves(salt, masterMaterial, out encKey, out macKey);

                byte[] cipherBytes;
                using (Aes aes = Aes.Create())
                {
                    aes.KeySize = 256;
                    aes.BlockSize = 128;
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;
                    aes.Key = encKey;
                    aes.IV = iv;

                    using (ICryptoTransform enc = aes.CreateEncryptor())
                    using (MemoryStream ms = new MemoryStream())
                    using (CryptoStream cs = new CryptoStream(ms, enc, CryptoStreamMode.Write))
                    {
                        cs.Write(plainBytes, 0, plainBytes.Length);
                        cs.FlushFinalBlock();
                        cipherBytes = ms.ToArray();
                    }
                }

                byte[] payloadSemMac;
                using (MemoryStream ms = new MemoryStream())
                {
                    ms.Write(header, 0, header.Length);
                    ms.Write(salt, 0, salt.Length);
                    ms.Write(iv, 0, iv.Length);
                    ms.Write(cipherBytes, 0, cipherBytes.Length);
                    payloadSemMac = ms.ToArray();
                }

                byte[] hmac;
                using (HMACSHA256 h = new HMACSHA256(macKey))
                {
                    hmac = h.ComputeHash(payloadSemMac);
                }

                byte[] finalBlob = new byte[payloadSemMac.Length + hmac.Length];
                Buffer.BlockCopy(payloadSemMac, 0, finalBlob, 0, payloadSemMac.Length);
                Buffer.BlockCopy(hmac, 0, finalBlob, payloadSemMac.Length, hmac.Length);
                return finalBlob;
            }
            finally
            {
                if (plainBytes != null) Array.Clear(plainBytes, 0, plainBytes.Length);
                if (encKey != null) Array.Clear(encKey, 0, encKey.Length);
                if (macKey != null) Array.Clear(macKey, 0, macKey.Length);
            }
        }

        public static string DescriptografarTexto(byte[] blob)
        {
            return DescriptografarComChave(blob, null);
        }

        internal static string DescriptografarComChave(byte[] blob, byte[] masterExplicita)
        {
            return DescriptografarComChaveEHeader(blob, MagicHeader, masterExplicita);
        }

        private static string DescriptografarComChaveEHeader(byte[] blob, byte[] expectedHeader, byte[] masterExplicita)
        {
            int hdrLen = expectedHeader.Length;
            int minLen = hdrLen + 16 + 16 + 32 + 16;
            if (blob == null || blob.Length < minLen)
                throw new CryptographicException("Arquivo config.dat inválido.");

            byte[] masterMaterial = masterExplicita;
            if (masterMaterial == null)
            {
                if (MatchesHeader(blob, MagicHeader))
                    masterMaterial = AppMasterMaterial;
                else
                    throw new CryptographicException("Cabeçalho config.dat inválido.");
            }
            else if (!MatchesHeader(blob, expectedHeader))
            {
                throw new CryptographicException("Cabeçalho inválido.");
            }

            int payloadLen = blob.Length - 32;
            byte[] salt = new byte[16];
            byte[] iv = new byte[16];
            int cipherOffset = hdrLen + 32;
            int cipherLen = payloadLen - cipherOffset;
            byte[] cipherBytes = new byte[cipherLen];
            byte[] macLido = new byte[32];

            Buffer.BlockCopy(blob, hdrLen, salt, 0, 16);
            Buffer.BlockCopy(blob, hdrLen + 16, iv, 0, 16);
            Buffer.BlockCopy(blob, cipherOffset, cipherBytes, 0, cipherLen);
            Buffer.BlockCopy(blob, payloadLen, macLido, 0, 32);

            byte[] encKey = null, macKey = null;
            byte[] plainBuf = null;
            try
            {
                DerivarChaves(salt, masterMaterial, out encKey, out macKey);

                byte[] macEsperado;
                using (HMACSHA256 h = new HMACSHA256(macKey))
                {
                    macEsperado = h.ComputeHash(blob, 0, payloadLen);
                }

                int diff = 0;
                for (int i = 0; i < 32; i++) diff |= (macLido[i] ^ macEsperado[i]);
                if (diff != 0)
                    throw new CryptographicException("Assinatura de integridade de config.dat inválida.");

                using (Aes aes = Aes.Create())
                {
                    aes.KeySize = 256;
                    aes.BlockSize = 128;
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;
                    aes.Key = encKey;
                    aes.IV = iv;

                    using (ICryptoTransform dec = aes.CreateDecryptor())
                    using (MemoryStream ms = new MemoryStream())
                    using (CryptoStream cs = new CryptoStream(ms, dec, CryptoStreamMode.Write))
                    {
                        cs.Write(cipherBytes, 0, cipherBytes.Length);
                        cs.FlushFinalBlock();
                        plainBuf = ms.ToArray();
                        return Encoding.UTF8.GetString(plainBuf);
                    }
                }
            }
            finally
            {
                if (plainBuf != null) Array.Clear(plainBuf, 0, plainBuf.Length);
                if (encKey != null) Array.Clear(encKey, 0, encKey.Length);
                if (macKey != null) Array.Clear(macKey, 0, macKey.Length);
            }
        }

        private static bool MatchesHeader(byte[] blob, byte[] header)
        {
            if (blob.Length < header.Length) return false;
            for (int i = 0; i < header.Length; i++)
            {
                if (blob[i] != header[i]) return false;
            }
            return true;
        }
    }
}
