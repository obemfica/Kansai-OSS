using System;
using System.Collections.Generic;

namespace Kansai
{
    public enum ModoLimpeza
    {
        Automatica = 0,
        ForcarCompleta = 1,
        NaoLimpar = 2
    }

    public class EscolaConfig
    {
        public string Chave { get; set; }
        public string NomeCompleto { get; set; }
        public string UsuarioAdmin { get; set; }
        public string SenhaAdmin { get; set; }

        public EscolaConfig()
        {
            Chave = "";
            NomeCompleto = "";
            UsuarioAdmin = "";
            SenhaAdmin = "";
        }

        public override string ToString()
        {
            if (string.IsNullOrWhiteSpace(NomeCompleto))
                return Chave ?? "";
            return string.Format("{0} - {1}", Chave, NomeCompleto);
        }
    }

    public class AppConfig
    {
        public string EscolaAtiva { get; set; }
        public string NomeInstalador { get; set; }
        public bool InstaladorManual { get; set; }
        public double EspacoMinimoGb { get; set; }
        public int ModoLimpezaPadrao { get; set; }
        public bool InstalarBlueMonitorPadrao { get; set; }
        public bool RemoverPerfisPadrao { get; set; }
        public bool EjetarPendriveAuto { get; set; }
        public bool InstalarTarefaSemanal { get; set; }
        public bool ForcarWifiPadrao { get; set; }
        public string WifiSsid { get; set; }
        public bool WifiUsarSenhaPadrao { get; set; }
        public string WifiSenhaCustom { get; set; }
        public bool TentarContaLocalAuto { get; set; }
        public string LocalAdminUsuario { get; set; }
        public bool LocalAdminUsarSenhaPadrao { get; set; }
        public string LocalAdminSenhaCustom { get; set; }
        public string LocalAdminUsuario2 { get; set; }
        public string LocalAdminSenha2Custom { get; set; }
        public bool DesativarWidgetsPadrao { get; set; }
        public bool DesativarCopilotPadrao { get; set; }
        public bool LimparEmmcSecundarioPadrao { get; set; }
        public bool ModoSomenteInventario { get; set; }
        public bool HabilitarGeradorOs { get; set; }
        public string OsEmpresa { get; set; }
        public string OsEmpresaCnpj { get; set; }
        public string OsCliente { get; set; }
        public string OsClienteCnpj { get; set; }
        public string OsObjetivo { get; set; }
        public string OsTecnicoNome { get; set; }
        public string LargurasColunasCsv { get; set; }
        public string LargurasColunasXlsx { get; set; }
        public List<EscolaConfig> Escolas { get; set; }

        public AppConfig()
        {
            EscolaAtiva = "";
            NomeInstalador = "Verificador.exe";
            InstaladorManual = false;
            EspacoMinimoGb = 4.0;
            ModoLimpezaPadrao = (int)ModoLimpeza.Automatica;
            InstalarBlueMonitorPadrao = true;
            RemoverPerfisPadrao = true;
            EjetarPendriveAuto = true;
            InstalarTarefaSemanal = false;
            ForcarWifiPadrao = false;
            WifiSsid = WifiService.SsidPadrao;
            WifiUsarSenhaPadrao = true;
            WifiSenhaCustom = "";
            TentarContaLocalAuto = true;
            LocalAdminUsuario = LocalAdminService.UsuarioPadrao;
            LocalAdminUsarSenhaPadrao = true;
            LocalAdminSenhaCustom = "";
            LocalAdminUsuario2 = LocalAdminService.UsuarioPadrao2;
            LocalAdminSenha2Custom = "";
            DesativarWidgetsPadrao = false;
            DesativarCopilotPadrao = false;
            LimparEmmcSecundarioPadrao = false;
            ModoSomenteInventario = false;
            HabilitarGeradorOs = true;
            OsEmpresa = "";
            OsEmpresaCnpj = "";
            OsCliente = "";
            OsClienteCnpj = "";
            OsObjetivo = "";
            OsTecnicoNome = "";
            LargurasColunasCsv = "";
            LargurasColunasXlsx = "";
            Escolas = new List<EscolaConfig>();
        }

        public ModoLimpeza ObterModoLimpeza()
        {
            if (ModoLimpezaPadrao == (int)ModoLimpeza.ForcarCompleta)
                return ModoLimpeza.ForcarCompleta;
            if (ModoLimpezaPadrao == (int)ModoLimpeza.NaoLimpar)
                return ModoLimpeza.NaoLimpar;
            return ModoLimpeza.Automatica;
        }

        public EscolaConfig ObterEscolaAtiva()
        {
            if (Escolas == null || Escolas.Count == 0)
                return null;

            if (!string.IsNullOrWhiteSpace(EscolaAtiva))
            {
                for (int i = 0; i < Escolas.Count; i++)
                {
                    if (Escolas[i] != null && string.Equals(Escolas[i].Chave, EscolaAtiva, StringComparison.OrdinalIgnoreCase))
                        return Escolas[i];
                }
            }
            return Escolas[0];
        }

        public string DescreverModoSalvo()
        {
            if (ModoSomenteInventario)
                return "MODO SÓ INVENTÁRIO (CSV + .xlsx" + (EjetarPendriveAuto ? " + Ejetar USB)" : ")");

            List<string> partes = new List<string>();
            ModoLimpeza modo = ObterModoLimpeza();
            if (modo == ModoLimpeza.Automatica)
                partes.Add(string.Format("Limpeza Auto (< {0:0.#} GB)", EspacoMinimoGb));
            else if (modo == ModoLimpeza.ForcarCompleta)
                partes.Add("Limpeza Completa");
            else
                partes.Add("Sem Limpeza");

            if (ForcarWifiPadrao)
                partes.Add("Wi-Fi " + WifiService.ObterSsidEfetivo(this));
            if (TentarContaLocalAuto)
                partes.Add("Auto " + LocalAdminService.ObterUsuarioEfetivo(this));
            if (InstalarBlueMonitorPadrao)
                partes.Add(NomeInstalador);
            if (DesativarWidgetsPadrao)
                partes.Add("Sem Widgets");
            if (DesativarCopilotPadrao)
                partes.Add("Sem Copilot");
            if (LimparEmmcSecundarioPadrao)
                partes.Add("Limpar eMMC Sec.");
            if (EjetarPendriveAuto)
                partes.Add("Ejetar USB");

            return string.Join(" | ", partes.ToArray());
        }
    }

    public static class TimeEstimator
    {
        public class EstimativaTempo
        {
            public int MinSegundos { get; set; }
            public int MaxSegundos { get; set; }
            public string ResumoCurto { get; set; }
            public string Detalhe { get; set; }
        }

        /// <summary>
        /// Calcula o tempo medio estimado do Kansai (sem contar a execucao do instalador externo),
        /// calibrado para notebooks escolares Multilaser eMMC 16/32/64 GB e SSD 128 GB.
        /// </summary>
        public static EstimativaTempo Calcular(
            EquipamentoInfo equip,
            bool instalarBm,
            ModoLimpeza modo,
            bool removerPerfis,
            bool tarefaSemanal,
            bool forcarWifi,
            bool ejetarUsb,
            double espacoMinGb)
        {
            bool ehSsd = equip != null && (equip.Armazenamento ?? "").IndexOf("SSD", StringComparison.OrdinalIgnoreCase) >= 0;
            bool estePcPrecisaLimpar = (modo == ModoLimpeza.ForcarCompleta)
                || (modo == ModoLimpeza.Automatica && equip != null && equip.EspacoLivreMb >= 0 && equip.EspacoLivreMb < (espacoMinGb * 1024.0));

            // Base: leitura HW + gravacao CSV + preparacao barra de credenciais
            int minSeg = ehSsd ? 3 : 4;
            int maxSeg = ehSsd ? 5 : 7;

            if (instalarBm)
            {
                minSeg += ehSsd ? 1 : 2;
                maxSeg += ehSsd ? 3 : 4;
            }
            if (tarefaSemanal)
            {
                minSeg += 1;
                maxSeg += 2;
            }
            if (forcarWifi)
            {
                // Limpar perfis antigos + aplicar SEDUC-MAQ + conectar (se ja conectado ~3s, se conectando ~8-12s)
                minSeg += 4;
                maxSeg += 11;
            }
            if (ejetarUsb)
            {
                minSeg += 2;
                maxSeg += 4;
            }

            int minComLimpeza = minSeg + (ehSsd ? 15 : 26) + (removerPerfis ? (ehSsd ? 10 : 18) : 0);
            int maxComLimpeza = maxSeg + (ehSsd ? 32 : 52) + (removerPerfis ? (ehSsd ? 22 : 38) : 0);

            EstimativaTempo est = new EstimativaTempo();
            if (estePcPrecisaLimpar)
            {
                est.MinSegundos = minComLimpeza;
                est.MaxSegundos = maxComLimpeza;
                est.ResumoCurto = string.Format("~{0} a {1}", FormatarTempo(minComLimpeza), FormatarTempo(maxComLimpeza));
                est.Detalhe = ehSsd
                    ? "Inclui limpeza completa (perfil SSD 128 GB) — sem contar o tempo do instalador."
                    : "Inclui limpeza completa (perfil eMMC escolar) — sem contar o tempo do instalador.";
            }
            else if (modo == ModoLimpeza.Automatica)
            {
                est.MinSegundos = minSeg;
                est.MaxSegundos = maxSeg;
                est.ResumoCurto = string.Format("~{0} a {1} (rápido)  |  Se < {2:0.#} GB: ~{3} a {4}",
                    FormatarTempo(minSeg), FormatarTempo(maxSeg), espacoMinGb, FormatarTempo(minComLimpeza), FormatarTempo(maxComLimpeza));
                est.Detalhe = "Estimativa apenas do Kansai (sem contar a instalação/execução do instalador).";
            }
            else
            {
                est.MinSegundos = minSeg;
                est.MaxSegundos = maxSeg;
                est.ResumoCurto = string.Format("~{0} a {1}", FormatarTempo(minSeg), FormatarTempo(maxSeg));
                est.Detalhe = "Modo rápido sem limpeza — apenas Kansai (sem contar o instalador).";
            }

            return est;
        }

        private static string FormatarTempo(int seg)
        {
            if (seg < 60) return seg + "s";
            int m = seg / 60;
            int s = seg % 60;
            if (s == 0) return m + "m";
            return string.Format("{0}m{1:00}s", m, s);
        }
    }

    public class EquipamentoInfo
    {
        public string Modelo { get; set; }
        public string Hostname { get; set; }
        public string SerialNumber { get; set; }
        public bool WmiTravado { get; set; }
        public string Armazenamento { get; set; }
        public double EspacoLivreMb { get; set; }
        public string UnidadeSistema { get; set; }
        public string UnidadePendrive { get; set; }
        public bool TemSsdEEmmc { get; set; }
        public bool BootNoEmmcComSsd { get; set; }
        public bool BootNoSsdComEmmc { get; set; }
        public int IndiceDiscoSsd { get; set; }
        public int IndiceDiscoEmmc { get; set; }
        public int TamanhoSsdGb { get; set; }
        public int TamanhoEmmcGb { get; set; }
        public bool SsdTemParticaoBootEfi { get; set; }
        public bool EmmcTemParticaoBootEfi { get; set; }
        public int SaudeBateriaPct { get; set; }
        public bool DiscoComAlertaSaude { get; set; }
        public string DetalheSaudeDisco { get; set; }
        public bool RelogioDesatualizado { get; set; }
        public int DesvioRelogioMinutos { get; set; }

        public EquipamentoInfo()
        {
            Modelo = "";
            Hostname = Environment.MachineName;
            SerialNumber = "";
            Armazenamento = "NAO_IDENTIFICADO";
            UnidadeSistema = "C";
            UnidadePendrive = "";
            EspacoLivreMb = -1;
            IndiceDiscoSsd = -1;
            IndiceDiscoEmmc = -1;
            SaudeBateriaPct = -1;
            DetalheSaudeDisco = "";
        }
    }

    public class CsvLinha
    {
        public string Modelo { get; set; }
        public string Hostname { get; set; }
        public string SerialNumber { get; set; }
        public string Armazenamento { get; set; }
        public string Problema { get; set; }
        public string DataColeta { get; set; }
        public string Observacao { get; set; }

        public CsvLinha()
        {
            Modelo = "";
            Hostname = "";
            SerialNumber = "";
            Armazenamento = "";
            Problema = "";
            DataColeta = "";
            Observacao = "";
        }
    }

    public class ResultadoCsv
    {
        public bool Registrado { get; set; }
        public string Motivo { get; set; }
        public string Observacao { get; set; }
        public string CaminhoCsv { get; set; }
        public bool XlsxAtualizado { get; set; }
        public string XlsxResumo { get; set; }
        public string XlsxErro { get; set; }
    }
}
