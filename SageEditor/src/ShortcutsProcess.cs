using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace SageEditor
{
    // O SageShortcuts (atalhos de teclado, processo separado) visto do menu Sage > Ferramentas.
    // Ele inicia com o Windows pelo atalho da pasta Inicializar; se não iniciou (o Windows
    // desativa itens da inicialização, por exemplo em Configurações > Aplicativos >
    // Inicialização), o item fica desmarcado e o clique o inicia. Com ele rodando, o clique o
    // encerra (o mesmo sinal do "SageShortcuts.ps1 --stop").
    static class ShortcutsProcess
    {
        const string InstanceName = @"Local\SageShortcuts.Instance"; // o mutex que ele segura enquanto roda
        const string StopEventName = @"Local\SageShortcuts.Stop";

        public static bool IsRunning()
        {
            try
            {
                using (Mutex.OpenExisting(InstanceName, System.Security.AccessControl.MutexRights.Synchronize)) { }
                return true;
            }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return true; } // existe, de outro jeito
        }

        public static void Toggle()
        {
            if (IsRunning()) Stop();
            else Start();
        }

        static void Stop()
        {
            try
            {
                using (EventWaitHandle ev = EventWaitHandle.OpenExisting(StopEventName))
                    ev.Set();
            }
            catch (WaitHandleCannotBeOpenedException) { }
        }

        static void Start()
        {
            string script = FindScript();
            if (script == null)
            {
                Warn(string.Format(Strings.ShortcutsNotFound, Path.Combine(InstallDir(), @"..\Shortcuts\SageShortcuts.ps1")));
                return;
            }
            try
            {
                // Sem console (CreateNoWindow): nem conhost nem uma aba do Windows Terminal. Não leva
                // --parent: continua rodando depois que o Excel fecha, como o da inicialização.
                ProcessStartInfo info = new ProcessStartInfo(
                    Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                    "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + script + "\"");
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                info.WorkingDirectory = Path.GetDirectoryName(script);
                using (Process.Start(info)) { }
                Log.Info("SageShortcuts iniciado pelo menu: " + script);
            }
            catch (Exception ex)
            {
                Log.Error(ex);
                Warn(string.Format(Strings.ShortcutsStartFailed, ex.Message));
            }
        }

        static string InstallDir()
        {
            return Path.GetDirectoryName(typeof(ShortcutsProcess).Assembly.Location);
        }

        // Instalado: Sage\Editor\SageEditor.dll e Sage\Shortcuts\SageShortcuts.ps1.
        // No clone do git: SageEditor\bin\SageEditor.dll e SageShortcuts\SageShortcuts.ps1.
        static string FindScript()
        {
            string dir = InstallDir();
            foreach (string relative in new[] { @"..\Shortcuts\SageShortcuts.ps1", @"..\..\SageShortcuts\SageShortcuts.ps1" })
            {
                string path = Path.GetFullPath(Path.Combine(dir, relative));
                if (File.Exists(path)) return path;
            }
            return null;
        }

        static void Warn(string text)
        {
            MessageBox.Show(text, "Sage", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
