using System;
using System.Runtime.InteropServices;

namespace SageEditor
{
    // Continuação de linha automática: ao apertar Enter onde a quebra deixaria a instrução pela
    // metade, o Sage põe o " _" antes da quebra, e o VBE não acusa "Erro de compilação" ao sair
    // da linha:
    //   - no meio do código: "x = Soma(a, |b)" vira "x = Soma(a, _" e "b)";
    //   - no fim de uma linha que não terminou: depois de vírgula, "(", operador (& + - * / \ ^ = < >;
    //     & e ^ grudados num nome são sufixos de tipo), And, Or, Not, Xor, Eqv, Imp, Mod, Like, Is, To, Step ou As, ou com parênteses abertos
    //     (contando as linhas de cima já continuadas);
    //   - dentro de um texto: "MsgBox "Olá |mundo"" vira "MsgBox "Olá " & _" e ""mundo"".
    // Não mexe em: comentários, linha em branco, Enter no meio de uma palavra, quebra antes de um comentário ou depois de ":",
    // "Then" e "Else" (o If de várias linhas), linha que já termina em " _", seleção, Shift, Ctrl ou
    // Alt com o Enter e vários cursores.
    //
    // O " _" é digitado na janela de código (WM_CHAR, enviado só para ela) antes de o Enter seguir
    // para o VBE; o recuo e a aspa da linha nova, quando o Enter é solto (AfterEnter). Assim é o
    // próprio VBE que edita, e o Ctrl+Z desfaz como se a pessoa tivesse digitado.
    // Recuo (IndentAfterBreak): a continuação fica um nível (Largura da tabulação) mais para dentro
    // que a instrução, e mais um por parêntese aberto; o ")" digitado no começo de uma continuação a
    // traz de volta ao nível da linha que abriu o parêntese (BeforeCloseParen); depois da última
    // linha da instrução, a de baixo volta ao recuo dela.
    //
    // Apagar a
    // quebra (Backspace/Delete) apaga o " _" junto: BeforeDelete.
    static class LineContinuation
    {
        public static dynamic Vbe;

        const int WH_KEYBOARD = 2, HC_ACTION = 0, WM_CHAR = 0x0102;
        const int VK_BACK = 0x08, VK_DELETE = 0x2E, VK_RETURN = 0x0D, VK_SHIFT = 0x10, VK_CONTROL = 0x11, VK_MENU = 0x12;
        static readonly Native.HookProc keyboardProc = KeyboardProc;
        static IntPtr keyboardHook;
        // Quando o Enter for solto: a janela, o recuo que a linha nova deve ter (colunas) e se a
        // aspa abre o texto nela
        static IntPtr pendingWindow;
        static int pendingIndent;
        static bool pendingQuote, pendingContinue;

        [DllImport("user32.dll")] static extern IntPtr GetFocus();
        [DllImport("user32.dll")] static extern short GetKeyState(int vk);

        // O ")" digitado chega como WM_CHAR (a tecla muda com o layout do teclado): visto antes de ir para a janela
        const int WH_GETMESSAGE = 3, PM_REMOVE = 1;
        static readonly Native.HookProc messageProc = MessageProc;
        static IntPtr messageHook;

        [StructLayout(LayoutKind.Sequential)]
        struct MSG { public IntPtr hwnd; public int message; public IntPtr wParam, lParam; public int time, x, y; }

        public static void Start()
        {
            keyboardHook = Native.SetWindowsHookEx(WH_KEYBOARD, keyboardProc, IntPtr.Zero, Native.GetCurrentThreadId());
            messageHook = Native.SetWindowsHookEx(WH_GETMESSAGE, messageProc, IntPtr.Zero, Native.GetCurrentThreadId());
        }

        public static void Shutdown()
        {
            if (keyboardHook != IntPtr.Zero) { Native.UnhookWindowsHookEx(keyboardHook); keyboardHook = IntPtr.Zero; }
            if (messageHook != IntPtr.Zero) { Native.UnhookWindowsHookEx(messageHook); messageHook = IntPtr.Zero; }
        }

        static IntPtr MessageProc(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code == HC_ACTION && (int)wParam == PM_REMOVE && Settings.LineContinuation)
                {
                    MSG m = (MSG)Marshal.PtrToStructure(lParam, typeof(MSG));
                    if (m.message == WM_CHAR && (int)m.wParam == ')') BeforeCloseParen(m.hwnd);
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return Native.CallNextHookEx(messageHook, code, wParam, lParam);
        }

        static IntPtr KeyboardProc(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                bool keyDown = ((long)lParam & 0x80000000L) == 0;
                if (code == HC_ACTION && keyDown && ((int)wParam == VK_BACK || (int)wParam == VK_DELETE))
                    BeforeDelete((int)wParam == VK_BACK);
                else if (code == HC_ACTION && (int)wParam == VK_RETURN)
                {
                    bool up = ((long)lParam & 0x80000000L) != 0;
                    if (up)
                    {
                        IntPtr w = pendingWindow;
                        pendingWindow = IntPtr.Zero;
                        if (w != IntPtr.Zero && w == GetFocus()) AfterEnter(w);
                    }
                    else
                    {
                        bool repeat = ((long)lParam & 0x40000000L) != 0;
                        pendingWindow = IntPtr.Zero;
                        if (!repeat) BeforeEnter();
                    }
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return Native.CallNextHookEx(keyboardHook, code, wParam, lParam);
        }

        static bool Down(int vk) { return GetKeyState(vk) < 0; }

        static void BeforeEnter()
        {
            if (!Settings.LineContinuation || Vbe == null) return;
            if (Down(VK_SHIFT) || Down(VK_CONTROL) || Down(VK_MENU) || MultiCursor.Active) return;
            IntPtr focus = GetFocus();
            if (focus == IntPtr.Zero || !LineNumbers.IsCodePane(focus)) return;

            dynamic pane = Vbe.ActiveCodePane;
            if (pane == null) return;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            if (sl != el || sc != ec || sl < 1) return; // com seleção, o Enter a apaga: fica com o VBE
            dynamic module = pane.CodeModule;
            int count = module.CountOfLines;
            if (sl > count) return;
            string line = (string)module.Lines(sl, 1);
            int col = Math.Min(Math.Max(sc, 1), line.Length + 1);

            // Parênteses abertos nas linhas de cima que continuam nesta
            int depth = 0, first = sl;
            while (first > 1 && EndsWithContinuation((string)module.Lines(first - 1, 1))) first--;
            for (int i = first; i < sl; i++) depth += Scan((string)module.Lines(i, 1)).Depth;

            string text = Decide(line, col, depth);
            string before = line.Substring(0, col - 1), rest = line.Substring(col - 1);
            int tab = IndentGuides.TabWidth;
            string firstLine = first == sl ? line : (string)module.Lines(first, 1);
            if (text != null)
            {
                foreach (char ch in text) Native.SendMessage(focus, WM_CHAR, (IntPtr)ch, IntPtr.Zero);
                pendingIndent = IndentAfterBreak(firstLine, depth, before, rest, tab);
                pendingQuote = text.StartsWith("\"", StringComparison.Ordinal);
                pendingContinue = false;
            }
            else if (rest.Trim().Length == 0 && EndsWithContinuation(line))
            {
                // Linha que já termina em " _": o recuo é o mesmo. Com a instrução continuando na
                // linha de baixo, a linha nova fica no meio dela e também precisa do " _"
                pendingIndent = IndentAfterBreak(firstLine, depth, before, rest, tab);
                pendingQuote = false;
                pendingContinue = sl < count;
            }
            else if (rest.Trim().Length == 0 && first < sl && !InComment(before))
            {
                // A instrução continuada terminou nesta linha: a de baixo volta ao recuo dela
                pendingIndent = Math.Max(0, IndentGuides.IndentOf(firstLine, tab));
                pendingQuote = false;
                pendingContinue = false;
            }
            else return;
            pendingWindow = focus;
        }

        // Recuo (colunas) da linha que começa depois da quebra: o da instrução, um nível a mais por
        // ser continuação e mais um por parêntese ainda aberto; a linha que começa com ")" fica no
        // nível da que abriu o parêntese:
        //     db.Execute "INSERT ..." _
        //         , Array( _
        //             1, "São Paulo" _
        //         )
        // firstLine: a primeira linha da instrução; depthAbove: parênteses abertos nas linhas de
        // cima dela; before e rest: a linha atual antes e depois do cursor.
        internal static int IndentAfterBreak(string firstLine, int depthAbove, string before, string rest, int tab)
        {
            int baseIndent = Math.Max(0, IndentGuides.IndentOf(firstLine, tab));
            int open = depthAbove + Scan(before).Depth;
            if (rest.TrimStart().StartsWith(")", StringComparison.Ordinal)) open--;
            return baseIndent + tab * (1 + Math.Max(0, open));
        }

        static bool InComment(string text) { return Scan(text).InComment; }

        // O Enter já quebrou a linha: acerta o recuo da linha nova (o VBE copia o da linha de cima,
        // ou nenhum, sem o *Recuo automático*) e abre a aspa do texto. Só com o cursor ainda no recuo.
        static void AfterEnter(IntPtr window)
        {
            try
            {
                dynamic pane = Vbe.ActiveCodePane;
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                dynamic module = pane.CodeModule;
                int count = module.CountOfLines;
                if (sl == el && sc == ec && sl >= 1 && sl <= count + 1)
                {
                    string line = sl <= count ? (string)module.Lines(sl, 1) : "";
                    if (line.Substring(0, Math.Min(sc - 1, line.Length)).Trim().Length == 0)
                        SetIndent(pane, window, sl, sc, line, pendingIndent, false);
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            if (pendingQuote) Native.SendMessage(window, WM_CHAR, (IntPtr)'"', IntPtr.Zero);
            if (pendingContinue) ContinueNewLine(window);
        }

        // Linha nova no meio de uma instrução continuada: o " _" entra no fim dela e o
        // cursor fica antes dele, para o que for digitado continuar a instrução
        static void ContinueNewLine(IntPtr window)
        {
            try
            {
                dynamic pane = Vbe.ActiveCodePane;
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                if (sl != el || sc != ec) return;
                Native.SendMessage(window, WM_CHAR, (IntPtr)' ', IntPtr.Zero);
                Native.SendMessage(window, WM_CHAR, (IntPtr)'_', IntPtr.Zero);
                pane.SetSelection(sl, sc, sl, sc);
            }
            catch (Exception ex) { Log.Error(ex); }
        }

        // Leva o recuo da linha (cursor na coluna sc, só espaços antes dele) a target colunas.
        // Mais recuo: digita os espaços. Menos: seleciona os espaços que sobram e digita um espaço
        // por cima deles (com typed: deixa a seleção para o caractere que está chegando, que a
        // substitui). Recuo que o VBE ainda não gravou na linha (linha vazia depois do Enter): leva
        // o cursor para a coluna certa.
        static void SetIndent(dynamic pane, IntPtr window, int sl, int sc, string line, int target, bool typed)
        {
            int current = sc - 1;
            if (target == current) return;
            if (target > current)
            {
                for (int i = current; i < target; i++) Native.SendMessage(window, WM_CHAR, (IntPtr)' ', IntPtr.Zero);
                return;
            }
            int spaces = 0;
            while (spaces < line.Length && line[spaces] == ' ') spaces++;
            if (spaces >= current)
            {
                if (typed) { pane.SetSelection(sl, target + 1, sl, sc); return; }
                if (target < 1) return; // um espaço digitado por cima sempre sobra
                pane.SetSelection(sl, target, sl, sc);
                Native.SendMessage(window, WM_CHAR, (IntPtr)' ', IntPtr.Zero);
                return;
            }
            // Recuo ainda não gravado: o cursor vai para a coluna; se o VBE não deixar, começa da 1
            int l = 0, c = 0, l2 = 0, c2 = 0;
            pane.SetSelection(sl, target + 1, sl, target + 1);
            pane.GetSelection(ref l, ref c, ref l2, ref c2);
            if (l == sl && c == target + 1) return;
            pane.SetSelection(sl, 1, sl, 1);
            pane.GetSelection(ref l, ref c, ref l2, ref c2);
            if (l != sl || c != 1) return;
            for (int i = 0; i < target; i++) Native.SendMessage(window, WM_CHAR, (IntPtr)' ', IntPtr.Zero);
        }

        // ")" digitado no recuo de uma linha continuada: a linha volta ao nível da que abriu o
        // parêntese (o recuo a mais fica selecionado, e o ")" o substitui: um passo no Ctrl+Z)
        static void BeforeCloseParen(IntPtr hwnd)
        {
            if (!Settings.LineContinuation || Vbe == null || MultiCursor.Active) return;
            if (hwnd != GetFocus() || !LineNumbers.IsCodePane(hwnd)) return;
            dynamic pane = Vbe.ActiveCodePane;
            if (pane == null) return;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            if (sl != el || sc != ec || sl < 2) return;
            dynamic module = pane.CodeModule;
            int count = module.CountOfLines;
            if (sl > count + 1) return;
            string line = sl <= count ? (string)module.Lines(sl, 1) : "";
            if (line.Substring(0, Math.Min(sc - 1, line.Length)).Trim().Length != 0) return;
            if (!EndsWithContinuation((string)module.Lines(sl - 1, 1))) return;
            int first = sl - 1, depth = 0;
            while (first > 1 && EndsWithContinuation((string)module.Lines(first - 1, 1))) first--;
            for (int i = first; i < sl; i++) depth += Scan((string)module.Lines(i, 1)).Depth;
            if (depth < 1) return;
            int tab = IndentGuides.TabWidth;
            int target = IndentAfterBreak((string)module.Lines(first, 1), depth, "", ")", tab);
            if (target < sc - 1) SetIndent(pane, hwnd, sl, sc, line, target, true);
        }

        // Backspace ou Delete na quebra de uma linha continuada: o " _" sai junto com a quebra.
        //   - Backspace logo depois do "_" ou no começo da linha de baixo; Delete no fim da linha
        //     (antes ou depois do "_");
        //   - o recuo da linha de baixo também sai: "x = Soma(a, _" e "    b)" viram "x = Soma(a, b)";
        //   - texto partido ("Olá " & _ e "mundo") volta a ser um texto só ("Olá mundo").
        // O Sage só seleciona o trecho (o "_", a quebra e o recuo) antes de a tecla seguir para o
        // VBE: é o VBE que apaga a seleção, e o Ctrl+Z desfaz num passo só.
        static void BeforeDelete(bool back)
        {
            if (!Settings.LineContinuation || Vbe == null) return;
            if (Down(VK_SHIFT) || Down(VK_CONTROL) || Down(VK_MENU) || MultiCursor.Active) return;
            IntPtr focus = GetFocus();
            if (focus == IntPtr.Zero || !LineNumbers.IsCodePane(focus)) return;

            dynamic pane = Vbe.ActiveCodePane;
            if (pane == null) return;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            if (sl != el || sc != ec || sl < 1) return;
            dynamic module = pane.CodeModule;
            int count = module.CountOfLines;
            if (sl > count) return;
            string line = (string)module.Lines(sl, 1);
            int col = Math.Min(Math.Max(sc, 1), line.Length + 1);

            int top;
            if (back && col == 1 && sl > 1) top = sl - 1;          // Backspace no começo da linha de baixo
            else if (sl < count && AtBreak(line, col, back)) top = sl; // no fim da linha continuada
            else return;

            int[] range = JoinRange((string)module.Lines(top, 1), (string)module.Lines(top + 1, 1));
            if (range == null) return;
            pane.SetSelection(top, range[0], top + 1, range[1]);
        }

        // O cursor está no " _" do fim da linha? Backspace: depois do "_"; Delete: antes ou depois.
        internal static bool AtBreak(string line, int col, bool back)
        {
            if (!EndsWithContinuation(line)) return false;
            string before = line.Substring(0, col - 1), after = line.Substring(col - 1);
            if (back) return after.Trim().Length == 0 && before.TrimEnd().EndsWith("_", StringComparison.Ordinal);
            string rest = after.Trim();
            return rest.Length == 0 || rest == "_";
        }

        // Colunas (base 1) do trecho que a junção apaga: do "_" (ou da aspa que fecha o texto
        // antes de " & _") na linha de cima até o começo do código (ou depois da aspa) na de baixo.
        // null: a linha de cima não termina em " _".
        internal static int[] JoinRange(string top, string bottom)
        {
            string trimmed = top.TrimEnd();
            if (!EndsWithContinuation(top) || !trimmed.EndsWith("_", StringComparison.Ordinal)) return null;
            int underscore = trimmed.Length - 1;         // índice do "_"
            int indent = 0;
            while (indent < bottom.Length && (bottom[indent] == ' ' || bottom[indent] == '\t')) indent++;
            int start = underscore + 1, end = indent + 1; // colunas base 1

            // "Olá " & _ / "mundo": junta os dois textos
            if (indent < bottom.Length && bottom[indent] == '"')
            {
                int i = underscore - 1;
                while (i >= 0 && (top[i] == ' ' || top[i] == '\t')) i--;
                if (i >= 0 && top[i] == '&')
                {
                    i--;
                    while (i >= 0 && (top[i] == ' ' || top[i] == '\t')) i--;
                    if (i >= 0 && top[i] == '"' && Scan(top.Substring(0, i)).InString && !Scan(top.Substring(0, i + 1)).InString)
                    {
                        start = i + 1;
                        end = indent + 2;
                    }
                }
            }
            return new[] { start, end };
        }

        // O que digitar antes do Enter ("" & " _" para texto, " _" ou "_"), ou null para não mexer.
        // col: coluna do cursor, base 1. depth: parênteses abertos nas linhas de cima.
        internal static string Decide(string line, int col, int depth)
        {
            string before = line.Substring(0, col - 1), after = line.Substring(col - 1);
            if (before.Trim().Length == 0) return null; // Enter no começo: só abre uma linha em cima
            ScanResult s = Scan(before);
            if (s.InComment) return null;
            if (s.InString)
                return after.Length > 0 ? "\" & _" : null; // o texto continua na linha de baixo
            string code = s.Code.TrimEnd();
            if (code.Length == 0) return null;               // só comentário antes do cursor
            if (EndsWithContinuation(code)) return null;     // já continua
            string rest = after.Trim();
            string space = before.EndsWith(" ", StringComparison.Ordinal) ? "" : " ";

            if (rest.Length > 0)
            {
                // Quebras que o VBA aceita: antes de um comentário, depois de ":" (outra instrução)
                // e depois de Then/Else (If de várias linhas)
                if (rest.StartsWith("'", StringComparison.Ordinal) || StartsWithWord(rest, "Rem")) return null;
                if (code.EndsWith(":", StringComparison.Ordinal) || rest.StartsWith(":", StringComparison.Ordinal)) return null;
                if (EndsWithWord(code, "Then") || EndsWithWord(code, "Else")) return null;
                if (IsLabel(code)) return null;
                // no meio de uma palavra a quebra não faz sentido: fica com o VBE
                if (IsWordChar(before[before.Length - 1]) && IsWordChar(after[0])) return null;
                return space + "_";
            }

            // Cursor no fim: a linha terminou?
            if (depth + s.Depth > 0) return space + "_";
            char last = code[code.Length - 1];
            if (",(+-*/\\=<>".IndexOf(last) >= 0) return space + "_";
            // & e ^ grudados num nome ou número são sufixos de tipo (n&, 10^), não operadores
            if ((last == '&' || last == '^') && (code.Length == 1 || !IsWordChar(code[code.Length - 2]))) return space + "_";
            foreach (string word in new[] { "And", "Or", "Not", "Xor", "Eqv", "Imp", "Mod", "Like", "Is", "To", "Step", "As" })
                if (EndsWithWord(code, word)) return space + "_";
            return null;
        }

        struct ScanResult
        {
            public bool InString, InComment;
            public int Depth;   // parênteses abertos menos fechados, fora de textos e comentários
            public string Code; // o trecho sem o comentário, com os textos trocados por ""
        }

        static ScanResult Scan(string text)
        {
            ScanResult r = new ScanResult();
            System.Text.StringBuilder code = new System.Text.StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (r.InString)
                {
                    if (c == '"') { r.InString = false; code.Append('"'); } // "" dentro do texto: fecha e abre
                    continue;
                }
                if (c == '"') { r.InString = true; code.Append('"'); continue; }
                if (c == '\'' || ((c == 'R' || c == 'r') && code.ToString().Trim().Length == 0 && StartsWithWord(text.Substring(i), "Rem"))) { r.InComment = true; break; }
                if (c == '(') r.Depth++;
                else if (c == ')') r.Depth--;
                code.Append(c);
            }
            r.Code = code.ToString();
            return r;
        }

        static bool EndsWithContinuation(string line)
        {
            ScanResult s = Scan(line);
            if (s.InString) return false;
            string code = s.Code.TrimEnd();
            return code == "_" || code.EndsWith(" _", StringComparison.Ordinal) || code.EndsWith("\t_", StringComparison.Ordinal);
        }

        static bool IsWordChar(char c) { return char.IsLetterOrDigit(c) || c == '_'; }

        static bool EndsWithWord(string code, string word)
        {
            if (!code.EndsWith(word, StringComparison.OrdinalIgnoreCase)) return false;
            int i = code.Length - word.Length;
            return i == 0 || !IsWordChar(code[i - 1]) && code[i - 1] != '.';
        }

        static bool StartsWithWord(string text, string word)
        {
            if (!text.StartsWith(word, StringComparison.OrdinalIgnoreCase)) return false;
            return text.Length == word.Length || !IsWordChar(text[word.Length]);
        }

        // "Inicio:" ou "10" no começo da linha: rótulo
        static bool IsLabel(string code)
        {
            string t = code.Trim();
            if (t.EndsWith(":", StringComparison.Ordinal))
            {
                string name = t.Substring(0, t.Length - 1);
                foreach (char c in name) if (!IsWordChar(c)) return false;
                return name.Length > 0;
            }
            foreach (char c in t) if (!char.IsDigit(c)) return false;
            return true;
        }
    }
}
