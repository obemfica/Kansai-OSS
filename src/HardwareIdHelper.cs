using System;
using System.Collections.Generic;
using System.IO;
using System.Management;
using System.Text;
using System.Threading;
using Microsoft.Win32;

namespace Kansai
{
    /// <summary>
    /// Identificador local de hardware (USB ou PC) usado apenas para vincular o config.dat ao pendrive.
    /// Zero rede, zero licenciamento, zero telemetria.
    /// </summary>
    public static class HardwareIdHelper
    {
        private static readonly object _hwCacheLock = new object();
        private static readonly Dictionary<string, string> _cacheIdPendrive = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static string _cacheIdComputador = "";
        private static bool _cachePcConfiavel;

        public static string ObterIdHardwareConfiavelParaConfig(string pastaBase, out bool confiavel)
        {
            confiavel = false;
            try
            {
                string norm = Program.NormalizarPastaBase(pastaBase);
                bool ehRemovivel = false;
                if (!string.IsNullOrWhiteSpace(norm) && norm.Length >= 2 && norm[1] == ':')
                {
                    try
                    {
                        DriveInfo di = new DriveInfo(norm.Substring(0, 2) + "\\");
                        ehRemovivel = (di.DriveType == DriveType.Removable);
                    }
                    catch { }
                }

                bool wmiUsbOk;
                string idUsb = ObterIdPendriveInterno(norm, out wmiUsbOk);
                if (!string.IsNullOrEmpty(idUsb))
                {
                    confiavel = true;
                    return idUsb.Trim().ToUpperInvariant();
                }

                if (ehRemovivel)
                {
                    confiavel = false;
                    return "";
                }

                bool pcOk;
                string idPc = ObterIdComputadorInterno(out pcOk);
                confiavel = wmiUsbOk && pcOk && !string.IsNullOrWhiteSpace(idPc);
                return (idPc ?? "").Trim().ToUpperInvariant();
            }
            catch
            {
                confiavel = false;
                return "";
            }
        }

        private static string ObterIdPendriveInterno(string pastaBase, out bool wmiConsultadoComSucesso)
        {
            wmiConsultadoComSucesso = false;
            if (string.IsNullOrWhiteSpace(pastaBase) || pastaBase.Length < 2 || pastaBase[1] != ':')
            {
                wmiConsultadoComSucesso = true;
                return "";
            }

            string letra = pastaBase.Substring(0, 2).ToUpperInvariant();
            lock (_hwCacheLock)
            {
                string cached;
                if (_cacheIdPendrive.TryGetValue(letra, out cached))
                {
                    wmiConsultadoComSucesso = true;
                    return cached;
                }
            }

            DriveType dtype;
            try
            {
                DriveInfo di = new DriveInfo(letra + "\\");
                dtype = di.DriveType;
                if (dtype != DriveType.Removable && dtype != DriveType.Fixed)
                {
                    wmiConsultadoComSucesso = true;
                    return "";
                }
            }
            catch
            {
                return "";
            }

            for (int tent = 0; tent < 2; tent++)
            {
                if (tent > 0) Thread.Sleep(220);
                try
                {
                    string resultado = "";
                    using (ManagementObjectSearcher s1 = new ManagementObjectSearcher(
                        "ASSOCIATORS OF {Win32_LogicalDisk.DeviceID='" + letra + "'} WHERE AssocClass=Win32_LogicalDiskToPartition"))
                    using (ManagementObjectCollection parts = s1.Get())
                    {
                        foreach (ManagementObject part in parts)
                        {
                            using (part)
                            {
                                string devId = Convert.ToString(part["DeviceID"]);
                                using (ManagementObjectSearcher s2 = new ManagementObjectSearcher(
                                    "ASSOCIATORS OF {Win32_DiskPartition.DeviceID='" + devId + "'} WHERE AssocClass=Win32_DiskDriveToDiskPartition"))
                                using (ManagementObjectCollection disks = s2.Get())
                                {
                                    foreach (ManagementObject disk in disks)
                                    {
                                        using (disk)
                                        {
                                            string iface = (Convert.ToString(disk["InterfaceType"]) ?? "").Trim().ToUpperInvariant();
                                            string pnpRaw = (Convert.ToString(disk["PNPDeviceID"]) ?? "").Trim().ToUpperInvariant();
                                            bool ehUsb = (dtype == DriveType.Removable)
                                                || iface == "USB"
                                                || pnpRaw.StartsWith("USBSTOR\\")
                                                || pnpRaw.StartsWith("UASP\\");
                                            if (!ehUsb) continue;

                                            string sn = NormalizarIdHardware(Convert.ToString(disk["SerialNumber"]));
                                            if (sn.Length >= 4)
                                            {
                                                resultado = "USB:" + sn;
                                                break;
                                            }
                                            string pnp = ExtrairSerialDePnp(pnpRaw);
                                            if (!string.IsNullOrEmpty(pnp))
                                            {
                                                resultado = "USB:" + pnp;
                                                break;
                                            }
                                        }
                                    }
                                }
                                if (!string.IsNullOrEmpty(resultado)) break;
                            }
                        }
                    }

                    wmiConsultadoComSucesso = true;
                    if (!string.IsNullOrEmpty(resultado) || dtype == DriveType.Fixed)
                    {
                        lock (_hwCacheLock)
                        {
                            _cacheIdPendrive[letra] = resultado;
                        }
                        return resultado;
                    }
                }
                catch
                {
                    wmiConsultadoComSucesso = false;
                }
            }
            return "";
        }

        private static string ObterIdComputadorInterno(out bool confiavel)
        {
            lock (_hwCacheLock)
            {
                if (!string.IsNullOrEmpty(_cacheIdComputador) && _cachePcConfiavel)
                {
                    confiavel = true;
                    return _cacheIdComputador;
                }
            }

            confiavel = false;
            for (int tent = 0; tent < 2; tent++)
            {
                if (tent > 0) Thread.Sleep(200);
                try
                {
                    bool wmiOk;
                    string sn = LerWmiSimples("SELECT SerialNumber FROM Win32_BIOS", "SerialNumber", out wmiOk);
                    if (wmiOk && HardwareService.SerialEhValido(sn))
                    {
                        string id = "PC:" + NormalizarIdHardware(sn);
                        CachearIdPc(id, true);
                        confiavel = true;
                        return id;
                    }

                    bool wmiUuidOk;
                    string uuid = (LerWmiSimples("SELECT UUID FROM Win32_ComputerSystemProduct", "UUID", out wmiUuidOk) ?? "").Trim().ToUpperInvariant();
                    if (wmiUuidOk && !string.IsNullOrWhiteSpace(uuid)
                        && !uuid.StartsWith("FFFFFFFF")
                        && !uuid.StartsWith("00000000-0000-0000")
                        && uuid != "03000200-0400-0500-0006-000700080009")
                    {
                        string id = "PC:" + NormalizarIdHardware(uuid);
                        CachearIdPc(id, true);
                        confiavel = true;
                        return id;
                    }

                    bool wmiBoardOk;
                    string board = LerWmiSimples("SELECT SerialNumber FROM Win32_BaseBoard", "SerialNumber", out wmiBoardOk);
                    if (wmiBoardOk && HardwareService.SerialEhValido(board))
                    {
                        string id = "PC:" + NormalizarIdHardware(board);
                        CachearIdPc(id, true);
                        confiavel = true;
                        return id;
                    }

                    try
                    {
                        using (RegistryKey rk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64).OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
                        {
                            if (rk != null)
                            {
                                string mg = Convert.ToString(rk.GetValue("MachineGuid"));
                                if (!string.IsNullOrWhiteSpace(mg))
                                {
                                    string id = "PC:" + NormalizarIdHardware(mg);
                                    CachearIdPc(id, true);
                                    confiavel = true;
                                    return id;
                                }
                            }
                        }
                    }
                    catch { }
                }
                catch { }
            }
            return "PC:" + NormalizarIdHardware(Environment.MachineName);
        }

        private static void CachearIdPc(string id, bool ok)
        {
            lock (_hwCacheLock)
            {
                _cacheIdComputador = id;
                _cachePcConfiavel = ok;
            }
        }

        private static string LerWmiSimples(string query, string prop, out bool ok)
        {
            ok = false;
            try
            {
                using (ManagementObjectSearcher s = new ManagementObjectSearcher(query))
                using (ManagementObjectCollection col = s.Get())
                {
                    foreach (ManagementObject o in col)
                    {
                        using (o)
                        {
                            ok = true;
                            object v = o[prop];
                            if (v != null) return Convert.ToString(v) ?? "";
                        }
                    }
                    ok = true;
                }
            }
            catch { ok = false; }
            return "";
        }

        private static string ExtrairSerialDePnp(string pnp)
        {
            if (string.IsNullOrWhiteSpace(pnp)) return "";
            string[] parts = pnp.Split('\\');
            string ultimo = parts[parts.Length - 1];
            int amp = ultimo.IndexOf('&');
            if (amp == 1) return "";
            if (amp > 0) ultimo = ultimo.Substring(0, amp);
            string norm = NormalizarIdHardware(ultimo);
            return norm.Length >= 6 ? norm : "";
        }

        private static string NormalizarIdHardware(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (char.IsLetterOrDigit(c) || c == '-' || c == '_')
                    sb.Append(char.ToUpperInvariant(c));
            }
            return sb.ToString();
        }
    }
}
