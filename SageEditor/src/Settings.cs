using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace SageEditor
{
    // %APPDATA%\Sage\settings.json, no formato do VS Code (só valores texto por enquanto):
    //   { "workbench.colorTheme": "Dark Modern" }
    static class Settings
    {
        public static readonly string Folder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Sage");
        public static readonly string FilePath = Path.Combine(Folder, "settings.json");

        public const string ColorThemeKey = "workbench.colorTheme";
        public const string LineNumbersKey = "editor.lineNumbers";
        public const string EditorTabsKey = "workbench.editor.showTabs";
        public const string AutoReferenceKey = "sage.autoReference";
        public const string MultiCursorKey = "sage.multiCursor";
        public const string LineContinuationKey = "sage.lineContinuation";
        public const string IndentGuidesKey = "editor.guides.indentation";
        public const string ColorDecoratorsKey = "editor.colorDecorators";
        public const string IconsKey = "sage.icons";
        public const string ExplorerKey = "sage.explorer";
        public const string ErrorsKey = "sage.errorsInTerminal";
        public const string FindBarKey = "sage.findWidget";
        public const string LocaleKey = "locale"; // opcional: força o idioma ("pt-BR", "en"); senão, o do Office

        static readonly object sync = new object();
        static readonly SortedDictionary<string, string> values = new SortedDictionary<string, string>();

        public static string ColorTheme
        {
            get { return Get(ColorThemeKey, Theme.DefaultName); }
            set { Set(ColorThemeKey, value); }
        }

        // "on" (padrão) ou "off", como no VS Code
        public static bool LineNumbers
        {
            get { return !string.Equals(Get(LineNumbersKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(LineNumbersKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": referência ao Sage Framework nas pastas de trabalho novas (AutoReference)
        public static bool AutoReference
        {
            get { return !string.Equals(Get(AutoReferenceKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(AutoReferenceKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": RGB(...) e &H...& sublinhados na própria cor (ColorDecorators)
        public static bool ColorDecorators
        {
            get { return !string.Equals(Get(ColorDecoratorsKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(ColorDecoratorsKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": vários cursores (MultiCursor)
        public static bool MultiCursor
        {
            get { return !string.Equals(Get(MultiCursorKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(MultiCursorKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": " _" automático ao quebrar uma instrução com Enter (LineContinuation)
        public static bool LineContinuation
        {
            get { return !string.Equals(Get(LineContinuationKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(LineContinuationKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": linhas verticais em cada nível de recuo (IndentGuides)
        public static bool IndentGuides
        {
            get { return !string.Equals(Get(IndentGuidesKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(IndentGuidesKey, value ? "on" : "off"); }
        }

        // "on" (padrão) ou "off": as teclas de Localizar abrem a barra de pesquisa do Sage (FindBar)
        public static bool FindBar
        {
            get { return !string.Equals(Get(FindBarKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(FindBarKey, value ? "on" : "off"); }
        }

        // Ícones na janela Projeto e nas abas (ProjectIcons): "on" (padrão) ou "off"
        public static bool Icons
        {
            get { return !string.Equals(Get(IconsKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(IconsKey, value ? "on" : "off"); }
        }

        // Propriedades dentro da janela Projeto, numa seção que recolhe: "on" (padrão) ou "off"
        public static bool UnifiedExplorer
        {
            get { return !string.Equals(Get(ExplorerKey, "on"), "off", StringComparison.OrdinalIgnoreCase); }
            set { Set(ExplorerKey, value ? "on" : "off"); }
        }

        // "multiple" (padrão) ou "none", como no VS Code
        public static bool EditorTabs
        {
            get { return !string.Equals(Get(EditorTabsKey, "multiple"), "none", StringComparison.OrdinalIgnoreCase); }
            set { Set(EditorTabsKey, value ? "multiple" : "none"); }
        }

        // Erros em tempo de execução no Terminal (ErrorToTerminal): "stop" (padrão: mostra e
        // encerra), "debug" (mostra e deixa pausado na linha) ou "off" (a caixa do VBA)
        public enum ErrorMode { Off, Stop, Debug }

        public static ErrorMode Errors
        {
            get
            {
                string v = Get(ErrorsKey, "stop");
                if (string.Equals(v, "off", StringComparison.OrdinalIgnoreCase)) return ErrorMode.Off;
                if (string.Equals(v, "debug", StringComparison.OrdinalIgnoreCase)) return ErrorMode.Debug;
                return ErrorMode.Stop;
            }
            set { Set(ErrorsKey, value == ErrorMode.Off ? "off" : value == ErrorMode.Debug ? "debug" : "stop"); }
        }

        public static string Get(string key, string fallback)
        {
            lock (sync)
            {
                string v;
                return values.TryGetValue(key, out v) ? v : fallback;
            }
        }

        public static void Set(string key, string value)
        {
            lock (sync)
            {
                values[key] = value;
                Save();
            }
        }

        public static void Load()
        {
            lock (sync)
            {
                values.Clear();
                if (!File.Exists(FilePath)) return;
                string json = File.ReadAllText(FilePath, Encoding.UTF8);
                foreach (Match m in Regex.Matches(json, "\"((?:[^\"\\\\]|\\\\.)*)\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\""))
                    values[Unescape(m.Groups[1].Value)] = Unescape(m.Groups[2].Value);
            }
        }

        static void Save()
        {
            StringBuilder sb = new StringBuilder("{\r\n");
            int i = 0;
            foreach (KeyValuePair<string, string> kv in values)
            {
                sb.Append("    \"").Append(Escape(kv.Key)).Append("\": \"").Append(Escape(kv.Value)).Append('"');
                sb.Append(++i < values.Count ? ",\r\n" : "\r\n");
            }
            sb.Append("}\r\n");
            Directory.CreateDirectory(Folder);
            File.WriteAllText(FilePath, sb.ToString(), new UTF8Encoding(false));
        }

        static string Escape(string s)
        {
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        static string Unescape(string s)
        {
            return Regex.Replace(s, "\\\\(.)", "$1");
        }
    }
}
