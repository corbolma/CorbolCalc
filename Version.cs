// Versione condivisa da CorbolCalc.exe e dall'installer. Cambiala qui (o con bump-version.ps1) prima di una nuova distribuzione.
using System.Reflection;

[assembly: AssemblyProduct("CorbolCalc")]
[assembly: AssemblyCopyright(CorbolCalc.AppVersion.Copyright)]
[assembly: AssemblyVersion("0.15.0.0")]
[assembly: AssemblyFileVersion("0.15.0.0")]
// Senza questo attributo (csc non lo aggiunge) .NET usa la vecchia gestione dei percorsi, limitata a 260 caratteri
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.6.2", FrameworkDisplayName = ".NET Framework 4.6.2")]

namespace CorbolCalc
{
    static class AppVersion
    {
        public const string Author = "Mauro Corboli";
        public const string Copyright = "Copyright © 2026 " + Author + " - MIT License";
        public const string RepoUrl = "https://github.com/corbolma/CorbolCalc";
        public const string Text = "0.15.0";
    }
}
