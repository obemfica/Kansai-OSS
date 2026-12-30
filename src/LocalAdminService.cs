using System;
using System.Security.Principal;

namespace Kansai
{
    public static class LocalAdminService
    {
        public static readonly string UsuarioPadrao = @".\suporte";
        public static readonly string UsuarioPadrao2 = @".\administrador";

        public static string ObterUsuarioEfetivo(AppConfig cfg)
        {
            if (cfg != null && !string.IsNullOrWhiteSpace(cfg.LocalAdminUsuario))
                return cfg.LocalAdminUsuario.Trim();
            return UsuarioPadrao;
        }

        public static bool TemSenhaConfigurada(AppConfig cfg)
        {
            return cfg != null && !string.IsNullOrEmpty(cfg.LocalAdminSenhaCustom);
        }

        public static string ObterSenhaEfetiva(AppConfig cfg)
        {
            // Zero credenciais embutidas no binario publico: senha lida exclusivamente do config.dat do pendrive
            if (cfg != null && !string.IsNullOrEmpty(cfg.LocalAdminSenhaCustom))
                return cfg.LocalAdminSenhaCustom;
            return "";
        }

        public static string ObterUsuario2Efetivo(AppConfig cfg)
        {
            if (cfg != null && !string.IsNullOrWhiteSpace(cfg.LocalAdminUsuario2))
                return cfg.LocalAdminUsuario2.Trim();
            return UsuarioPadrao2;
        }

        public static bool TemSenha2Configurada(AppConfig cfg)
        {
            return cfg != null && !string.IsNullOrEmpty(cfg.LocalAdminSenha2Custom);
        }

        public static string ObterSenha2Efetiva(AppConfig cfg)
        {
            // Zero credenciais embutidas no binario publico: senha lida exclusivamente do config.dat do pendrive
            if (cfg != null && !string.IsNullOrEmpty(cfg.LocalAdminSenha2Custom))
                return cfg.LocalAdminSenha2Custom;
            return "";
        }

        public static void SepararDominioUsuario(string raw, out string dominio, out string usuario)
        {
            string s = (raw ?? "").Trim();
            if (string.IsNullOrEmpty(s)) s = UsuarioPadrao;

            int idx = s.IndexOf('\\');
            if (idx > 0 && idx < s.Length - 1)
            {
                dominio = s.Substring(0, idx).Trim();
                usuario = s.Substring(idx + 1).Trim();
                if (string.IsNullOrEmpty(dominio)) dominio = ".";
            }
            else
            {
                dominio = ".";
                usuario = s.TrimStart('\\');
            }
        }

        public static bool UsuarioAtualEhAdministrador()
        {
            try
            {
                using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                {
                    if (id == null) return false;
                    WindowsPrincipal wp = new WindowsPrincipal(id);
                    return wp.IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
