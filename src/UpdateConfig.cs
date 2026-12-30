using System.Reflection;

[assembly: AssemblyTitle("Kansai")]
[assembly: AssemblyProduct("Kansai")]
[assembly: AssemblyCompany("Kansai Field Tools")]
[assembly: AssemblyCopyright("Copyright © 2026 obemfica")]
[assembly: AssemblyTrademark("Kansai")]
[assembly: AssemblyConfiguration("Release")]
[assembly: AssemblyDescription("Inventário portátil, limpeza inteligente, Wi-Fi e instalação administrativa")]
[assembly: AssemblyVersion("1.4.7.0")]
[assembly: AssemblyFileVersion("1.4.7.0")]

namespace Kansai
{
    public static class UpdateConfig
    {
        public static readonly string VersaoAtual = "1.4.7";
        public static readonly string GithubOwner = "obemfica";
        public static readonly string GithubRepo = "Kansai-OSS";

        public static bool EstaConfigurado
        {
            get
            {
                return !string.IsNullOrWhiteSpace(GithubOwner)
                    && !string.IsNullOrWhiteSpace(GithubRepo);
            }
        }
    }
}
