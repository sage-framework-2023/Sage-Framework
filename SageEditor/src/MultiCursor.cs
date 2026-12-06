using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace SageEditor
{
    // Vários cursores na janela de código, como no VS Code:
    //   Alt+Clique                  acrescenta um cursor (ou tira, se já houver um ali)
    //   Ctrl+Alt+Seta Cima/Baixo    acrescenta um cursor na linha de cima/de baixo
    //   Shift+Alt+arrastar          seleção em coluna (um cursor por linha)
    //   Ctrl+F2                     seleciona todas as ocorrências da seleção (ou da palavra
    //                               no cursor), uma seleção por ocorrência
    //   Esc                         volta a um cursor
    // Com mais de um cursor, digitar, Backspace, Delete, Tab, setas, Ctrl+Seta (de palavra
    // em palavra), Home e End valem para todos, e com Shift selecionam na linha. Colar
    // (Ctrl+V, Shift+Insert) cola em todos: uma linha por cursor, se a área de transferência
    // tiver uma linha para cada; senão, o texto inteiro em cada um. Outras
    // teclas (Enter, Ctrl+...) e cliques sem Alt voltam a um cursor e seguem para o VBE.
    //
    // As edições são feitas pelo CodeModule (ReplaceLine; sem Desfazer). O VBE reformata a
    // linha gravada ("x=1" vira "x = 1"), então a coluna de cada cursor é recalculada pelos
    // caracteres que não são espaço antes dele. O VBE só mostra um cursor (o principal, o
    // último criado); os outros são desenhados aqui invertendo os pixels, só na área que o
    // VBE acabou de repintar (inverter duas vezes apagaria). A posição na tela (e a linha e
    // a coluna do mouse no Shift+Alt+arrastar) vem do cursor do VBE (GetCaretPos) mais a
    // largura do caractere e a altura da linha, medidas movendo o cursor dele ao entrar no
    // modo. Fonte de largura fixa, como a padrão.
    static class MultiCursor
    {
        sealed class Caret
        {
            public int Line, Col, Anchor; // colunas base 1; Anchor = Col: sem seleção
            public int Start { get { return Math.Min(Col, Anchor); } }
            public int End { get { return Math.Max(Col, Anchor); } }
            public Caret(int line, int col, int anchor) { Line = line; Col = col; Anchor = anchor; }
        }

        public static dynamic Vbe;
        static IntPtr vbeWindow;
        static readonly Native.SubclassProc subclassProc = SubclassProc;
        static readonly UIntPtr SubclassId = (UIntPtr)0x5A70;
        static readonly HashSet<IntPtr> attached = new HashSet<IntPtr>();

        static IntPtr window;                             // janela de código com vários cursores
        static readonly List<Caret> carets = new List<Caret>(); // o último é o principal
        static int charWidth, lineHeight;
        static bool dragging;
        static Caret dragAnchor;
        static int tick;

        const int WM_KEYDOWN = 0x0100, WM_SYSKEYDOWN = 0x0104, WM_CHAR = 0x0102, WM_SYSCHAR = 0x0106,
            WM_KILLFOCUS = 0x0008, WM_MOUSEMOVE = 0x0200, WM_LBUTTONDOWN = 0x0201, WM_LBUTTONUP = 0x0202;
        const int VK_BACK = 0x08, VK_TAB = 0x09, VK_SHIFT = 0x10, VK_CONTROL = 0x11, VK_MENU = 0x12, VK_ESCAPE = 0x1B,
            VK_END = 0x23, VK_HOME = 0x24, VK_LEFT = 0x25, VK_UP = 0x26, VK_RIGHT = 0x27, VK_DOWN = 0x28, VK_DELETE = 0x2E,
            VK_F2 = 0x71;
        const uint DSTINVERT = 0x00550009, PATINVERT = 0x005A0049;
        const int COLOR_WINDOW = 5, COLOR_HIGHLIGHT = 13;
        [DllImport("user32.dll")] static extern uint GetSysColor(int index);
        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        const int TabWidth = 4; // Ferramentas > Opções > Largura da tabulação (padrão)

        [StructLayout(LayoutKind.Sequential)] struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] struct MSG { public IntPtr hwnd; public int message; public IntPtr wParam, lParam; public uint time; public POINT pt; }
        const int SM_SWAPBUTTON = 23;
        [DllImport("user32.dll")] static extern short GetAsyncKeyState(int vk);
        [DllImport("user32.dll")] static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll")] static extern bool GetCursorPos(out POINT p);
        [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr hwnd, ref POINT p);
        [DllImport("user32.dll")] static extern bool PeekMessage(out MSG msg, IntPtr hwnd, uint min, uint max, uint remove);
        [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG msg);
        [DllImport("user32.dll")] static extern IntPtr DispatchMessage(ref MSG msg);
        [DllImport("user32.dll")] static extern void PostQuitMessage(int code);
        [DllImport("user32.dll")] static extern short GetKeyState(int vk);
        [DllImport("user32.dll")] static extern bool GetCaretPos(out POINT p);
        [DllImport("user32.dll")] static extern IntPtr SetCapture(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool ReleaseCapture();
        [DllImport("user32.dll")] static extern bool InvalidateRect(IntPtr hwnd, IntPtr rect, bool erase);
        [DllImport("user32.dll")] static extern bool UpdateWindow(IntPtr hwnd);
        [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
        [DllImport("gdi32.dll")] static extern bool PatBlt(IntPtr dc, int x, int y, int w, int h, uint rop);
        [DllImport("gdi32.dll")] static extern int SelectClipRgn(IntPtr dc, IntPtr region);

        internal static bool Active { get { return window != IntPtr.Zero && carets.Count > 1; } }

        // ------------------------------------------------------------------
        // Ciclo de vida (thread de interface do Excel)
        // ------------------------------------------------------------------

        public static void Start(IntPtr vbe)
        {
            vbeWindow = vbe;
            keyboardHook = Native.SetWindowsHookEx(WH_KEYBOARD, keyboardProc, IntPtr.Zero, Native.GetCurrentThreadId());
        }

        // Ctrl+F2 é atalho do próprio VBE (caixa de objeto), tratado antes de a tecla chegar
        // à janela de código: por isso vem por um hook de teclado da thread, que a vê antes
        const int WH_KEYBOARD = 2, HC_ACTION = 0;
        static readonly Native.HookProc keyboardProc = KeyboardProc;
        static IntPtr keyboardHook;
        [DllImport("user32.dll")] static extern IntPtr GetFocus();

        static IntPtr KeyboardProc(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code == HC_ACTION && (int)wParam == VK_F2 && Settings.MultiCursor &&
                    IsDown(VK_CONTROL) && !IsDown(VK_MENU) && !IsDown(VK_SHIFT))
                {
                    IntPtr focus = GetFocus();
                    if (attached.Contains(focus))
                    {
                        if (((long)lParam & 0x80000000L) == 0) SelectOccurrences(focus); // ao pressionar
                        return (IntPtr)1; // o VBE não vê a tecla (nem ao soltar)
                    }
                }
                // Colar (Ctrl+V, Shift+Insert) também é atalho do VBE: com vários cursores, cola em todos
                if (code == HC_ACTION && Active && GetFocus() == window && IsPasteKey((int)wParam))
                {
                    if (((long)lParam & 0x80000000L) == 0) Paste(Vbe.ActiveCodePane);
                    return (IntPtr)1;
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return Native.CallNextHookEx(keyboardHook, code, wParam, lParam);
        }

        // Subclassifica as janelas de código novas (verificação periódica)
        public static void Poll()
        {
            if (++tick % 7 != 0 || vbeWindow == IntPtr.Zero) return;
            Native.EnumChildWindows(vbeWindow, delegate(IntPtr h, IntPtr l)
            {
                if (!attached.Contains(h) && LineNumbers.IsCodePane(h) &&
                    Native.SetWindowSubclass(h, subclassProc, SubclassId, UIntPtr.Zero))
                    attached.Add(h);
                return true;
            }, IntPtr.Zero);
        }

        public static void Shutdown()
        {
            Exit();
            if (keyboardHook != IntPtr.Zero) { Native.UnhookWindowsHookEx(keyboardHook); keyboardHook = IntPtr.Zero; }
            foreach (IntPtr h in attached) Native.RemoveWindowSubclass(h, subclassProc, SubclassId);
            attached.Clear();
        }

        // ------------------------------------------------------------------
        // Mensagens da janela de código
        // ------------------------------------------------------------------

        static IntPtr SubclassProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, UIntPtr id, UIntPtr refData)
        {
            try
            {
                if (msg == Native.WM_NCDESTROY)
                {
                    Native.RemoveWindowSubclass(hwnd, subclassProc, SubclassId);
                    attached.Remove(hwnd);
                    if (hwnd == window) { window = IntPtr.Zero; carets.Clear(); dragging = false; }
                }
                else if (Settings.MultiCursor)
                {
                    bool mine = hwnd == window;
                    switch (msg)
                    {
                        case Native.WM_PAINT:
                            if (mine && (Active || dragging))
                            {
                                IntPtr region = Native.CreateRectRgn(0, 0, 0, 0);
                                Native.GetUpdateRgn(hwnd, region, false);
                                IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
                                Draw(hwnd, region);
                                Native.DeleteObject(region);
                                return result;
                            }
                            break;

                        case WM_LBUTTONDOWN:
                            if (IsDown(VK_MENU) && IsDown(VK_SHIFT)) { StartColumn(hwnd, lParam); return IntPtr.Zero; }
                            if (IsDown(VK_MENU)) return AltClick(hwnd, msg, wParam, lParam);
                            if (Active) Exit();
                            break;

                        case WM_MOUSEMOVE:
                            if (mine && dragging) { UpdateColumn(lParam); return IntPtr.Zero; }
                            break;

                        case WM_LBUTTONUP:
                            if (mine && dragging) { EndColumn(); return IntPtr.Zero; }
                            break;

                        case WM_KEYDOWN:
                        case WM_SYSKEYDOWN:
                        {
                            int key = (int)wParam;
                            bool ctrl = IsDown(VK_CONTROL), alt = IsDown(VK_MENU), shift = IsDown(VK_SHIFT);
                            if (ctrl && alt && !shift && (key == VK_UP || key == VK_DOWN))
                            {
                                AddVertical(hwnd, key == VK_UP);
                                return IntPtr.Zero;
                            }
                            if (!mine || !Active) break;
                            if (key == VK_SHIFT || key == VK_CONTROL || key == VK_MENU || key == VK_MASK) break;
                            if (Key(key, ctrl, alt, shift)) return IntPtr.Zero;
                            Exit(); // outra tecla: volta a um cursor e segue para o VBE
                            break;
                        }

                        case WM_CHAR:
                            if (mine && Active)
                            {
                                char c = (char)(int)wParam;
                                if (c == '\t') { Insert(null); return IntPtr.Zero; }
                                if (c == '\b' || c == (char)27) return IntPtr.Zero; // tratados no WM_KEYDOWN
                                if (c >= ' ' && c != (char)127) { Insert(c.ToString()); return IntPtr.Zero; }
                            }
                            break;

                        case WM_SYSCHAR:
                            if (mine && Active) return IntPtr.Zero;
                            break;

                        case WM_KILLFOCUS:
                            if (mine && !dragging) Exit();
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error(ex);
                Exit();
            }
            return Native.DefSubclassProc(hwnd, msg, wParam, lParam);
        }

        static bool IsDown(int vk) { return GetKeyState(vk) < 0; }

        // Com a tecla ou o clique consumidos, o VBE veria só "Alt pressionado e solto" e
        // ativaria a barra de menus. Uma tecla neutra no meio evita isso.
        // (Ela chega aqui como WM_KEYDOWN e não pode encerrar os vários cursores.)
        const int VK_MASK = 0xE8; // código de tecla sem uso

        static void MaskAlt()
        {
            keybd_event(VK_MASK, 0, 0, UIntPtr.Zero);
            keybd_event(VK_MASK, 0, 2 /* KEYEVENTF_KEYUP */, UIntPtr.Zero);
        }

        // ------------------------------------------------------------------
        // Criar cursores
        // ------------------------------------------------------------------

        // O clique segue para o VBE (que põe o cursor dele ali); o novo cursor é esse.
        static IntPtr AltClick(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam)
        {
            if (window != hwnd || carets.Count == 0) Begin(hwnd);
            IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
            MaskAlt();
            dynamic pane = Vbe.ActiveCodePane;
            int line, col;
            Selection(pane, out line, out col);
            Caret existing = carets.FirstOrDefault(c => c.Line == line && c.Col == col);
            if (existing != null && carets.Count > 1) carets.Remove(existing); // como o VS Code: tira
            else if (existing == null) carets.Add(new Caret(line, col, col));
            Calibrate(pane);
            Refresh(pane);
            return result;
        }

        static void AddVertical(IntPtr hwnd, bool up)
        {
            if (window != hwnd || carets.Count == 0) Begin(hwnd);
            MaskAlt();
            dynamic pane = Vbe.ActiveCodePane;
            dynamic module = pane.CodeModule;
            Caret primary = carets[carets.Count - 1];
            int line = up ? carets.Min(c => c.Line) - 1 : carets.Max(c => c.Line) + 1;
            if (line < 1 || line > (int)module.CountOfLines) return;
            int col = Math.Min(primary.Col, LineText(module, line).Length + 1);
            if (!carets.Any(c => c.Line == line && c.Col == col)) carets.Add(new Caret(line, col, col));
            Calibrate(pane);
            Refresh(pane);
        }

        // Começa com o cursor (e a seleção, se for numa linha só) que o VBE tem agora
        static void Begin(IntPtr hwnd)
        {
            if (window != IntPtr.Zero && window != hwnd) Exit();
            window = hwnd;
            carets.Clear();
            dynamic pane = Vbe.ActiveCodePane;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            carets.Add(sl == el ? new Caret(sl, ec, sc) : new Caret(el, ec, ec));
        }

        // Shift+Alt+arrastar. A linha e a coluna do mouse vêm das medidas (largura do
        // caractere, altura da linha) a partir do cursor do VBE: um clique sintético não
        // serve, porque com o botão pressionado o VBE entraria no arraste dele.
        static void StartColumn(IntPtr hwnd, IntPtr lParam)
        {
            if (window != IntPtr.Zero && window != hwnd) Exit();
            window = hwnd;
            MaskAlt();
            dynamic pane = Vbe.ActiveCodePane;
            Calibrate(pane);
            int line, col;
            PointToPosition(pane, lParam, out line, out col);
            dragAnchor = new Caret(line, col, col);
            dragging = true;
            carets.Clear();
            carets.Add(new Caret(line, col, col));
            Refresh(pane);
            DragLoop(hwnd);
        }

        // Laço próprio enquanto o botão estiver pressionado, como no arraste das abas: com a
        // captura ativa, o loop de mensagens do VBE não entrega WM_MOUSEMOVE. Pintura,
        // teclado e timers continuam sendo despachados; o mouse é descartado.
        static void DragLoop(IntPtr hwnd)
        {
            int button = GetSystemMetrics(SM_SWAPBUTTON) != 0 ? 0x02 : 0x01; // VK_RBUTTON / VK_LBUTTON
            SetCapture(hwnd);
            try
            {
                POINT last = new POINT { X = int.MinValue };
                MSG msg;
                while ((GetAsyncKeyState(button) & 0x8000) != 0 && dragging)
                {
                    while (PeekMessage(out msg, IntPtr.Zero, 0, 0, 1 /* PM_REMOVE */))
                    {
                        if (msg.message == 0x0012 /* WM_QUIT */) { PostQuitMessage((int)msg.wParam); return; }
                        if (msg.message >= 0x0200 && msg.message <= 0x020E) continue; // mouse
                        TranslateMessage(ref msg);
                        DispatchMessage(ref msg);
                    }
                    POINT p;
                    GetCursorPos(out p);
                    ScreenToClient(hwnd, ref p);
                    if (p.X != last.X || p.Y != last.Y)
                    {
                        last = p;
                        UpdateColumn((IntPtr)((p.Y << 16) | (p.X & 0xFFFF)));
                    }
                    System.Threading.Thread.Sleep(10);
                }
            }
            finally { EndColumn(); }
        }

        static void UpdateColumn(IntPtr lParam)
        {
            if (!dragging) return;
            dynamic pane = Vbe.ActiveCodePane;
            dynamic module = pane.CodeModule;
            int line, col;
            PointToPosition(pane, lParam, out line, out col);
            carets.Clear();
            int step = line >= dragAnchor.Line ? 1 : -1;
            for (int l = dragAnchor.Line; ; l += step)
            {
                int length = LineText(module, l).Length;
                carets.Add(new Caret(l, Math.Min(col, length + 1), Math.Min(dragAnchor.Col, length + 1)));
                if (l == line) break;
            }
            Refresh(pane);
        }

        static void EndColumn()
        {
            if (!dragging) return;
            dragging = false;
            ReleaseCapture();
            if (carets.Count <= 1) Exit(); // uma linha só: fica a seleção normal do VBE
        }

        // Ponto da área cliente -> linha e coluna, pela referência (ver SetReference)
        static void PointToPosition(dynamic pane, IntPtr lParam, out int line, out int col)
        {
            int x = (short)((long)lParam & 0xFFFF), y = (short)(((long)lParam >> 16) & 0xFFFF);
            int top = pane.TopLine;
            dynamic module = pane.CodeModule;
            line = Clamp(refLine + (int)Math.Floor((y - refY) / (double)Math.Max(1, lineHeight)) + (top - refTop),
                1, Math.Max(1, (int)module.CountOfLines));
            col = Clamp(refCol + (int)Math.Round((x - refX) / (double)Math.Max(1, charWidth)), 1, LineText(module, line).Length + 1);
        }

        static void Selection(dynamic pane, out int line, out int col)
        {
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            line = el;
            col = ec;
        }

        static void Exit()
        {
            IntPtr old = window;
            bool wasActive = carets.Count > 1;
            if (dragging) { dragging = false; ReleaseCapture(); }
            StopBlink();
            carets.Clear();
            window = IntPtr.Zero;
            if (old != IntPtr.Zero && wasActive) InvalidateRect(old, IntPtr.Zero, false); // apaga os cursores desenhados
        }

        // ------------------------------------------------------------------
        // Teclas com vários cursores
        // ------------------------------------------------------------------

        // Tecla que produz um caractere (o WM_CHAR que vem depois é que insere)
        static bool IsTypingKey(int key)
        {
            return key == 0x20 || (key >= 0x30 && key <= 0x39) || (key >= 0x41 && key <= 0x5A) || // espaço, dígitos, letras
                (key >= 0x60 && key <= 0x6F) ||                                                   // teclado numérico
                (key >= 0xBA && key <= 0xC2) || (key >= 0xDB && key <= 0xDF) || key == 0xE2;      // pontuação (OEM)
        }

        static bool Key(int key, bool ctrl, bool alt, bool shift)
        {
            if (key == VK_ESCAPE) { Exit(); return true; }
            // Digitação (inclusive AltGr, que chega como Ctrl+Alt): fica com vários cursores
            if (IsTypingKey(key) && ctrl == alt) return true;
            dynamic pane = Vbe.ActiveCodePane;
            dynamic module = pane.CodeModule;
            if (ctrl && !alt && (key == VK_LEFT || key == VK_RIGHT))
            {
                // De palavra em palavra, como o Ctrl+Seta do VS Code (sem passar da linha)
                foreach (Caret c in carets)
                {
                    c.Col = WordStop(LineText(module, c.Line), c.Col, key == VK_RIGHT);
                    if (!shift) c.Anchor = c.Col;
                }
                Dedupe();
                Refresh(pane);
                return true;
            }
            if (IsPasteKey(key)) { Paste(pane); return true; } // se chegar aqui sem passar pelo hook
            if (ctrl || alt) return false;
            switch (key)
            {
                case VK_BACK: Edit(pane, Op.Backspace, null); return true;
                case VK_DELETE: Edit(pane, Op.Delete, null); return true;
                case VK_TAB: return true; // o WM_CHAR '\t' insere
                case VK_LEFT:
                case VK_RIGHT:
                    foreach (Caret c in carets)
                    {
                        int length = LineText(module, c.Line).Length;
                        if (shift) c.Col = Clamp(c.Col + (key == VK_LEFT ? -1 : 1), 1, length + 1);
                        else if (c.Anchor != c.Col) c.Col = c.Anchor = key == VK_LEFT ? c.Start : c.End;
                        else c.Col = c.Anchor = Clamp(c.Col + (key == VK_LEFT ? -1 : 1), 1, length + 1);
                    }
                    break;
                case VK_HOME:
                case VK_END:
                    foreach (Caret c in carets)
                    {
                        string text = LineText(module, c.Line);
                        int first = text.Length - text.TrimStart(' ').Length + 1;
                        int target = key == VK_END ? text.Length + 1 : (c.Col == first ? 1 : first);
                        c.Col = target;
                        if (!shift) c.Anchor = target;
                    }
                    break;
                case VK_UP:
                case VK_DOWN:
                    if (shift) return false; // seleção de várias linhas: volta a um cursor
                    int total = module.CountOfLines;
                    foreach (Caret c in carets)
                    {
                        int line = c.Line + (key == VK_UP ? -1 : 1);
                        if (line < 1 || line > total) continue;
                        c.Line = line;
                        c.Col = c.Anchor = Math.Min(c.Col, LineText(module, line).Length + 1);
                    }
                    break;
                default:
                    return false;
            }
            Dedupe();
            Refresh(pane);
            return true;
        }

        // Classe do caractere para o Ctrl+Seta: espaço, palavra (letras, dígitos, _) ou
        // pontuação (uma sequência dela conta como uma palavra, como no VS Code)
        static int CharClass(char ch)
        {
            if (char.IsWhiteSpace(ch)) return 0;
            return IsWordChar(ch) ? 1 : 2;
        }

        static bool IsWordChar(char ch) { return char.IsLetterOrDigit(ch) || ch == '_'; }

        // Coluna (base 1) depois de pular os espaços e uma palavra, à direita ou à esquerda
        static int WordStop(string s, int col, bool right)
        {
            int i = Clamp(col - 1, 0, s.Length);
            if (right)
            {
                while (i < s.Length && CharClass(s[i]) == 0) i++;
                if (i < s.Length) { int k = CharClass(s[i]); while (i < s.Length && CharClass(s[i]) == k) i++; }
            }
            else
            {
                while (i > 0 && CharClass(s[i - 1]) == 0) i--;
                if (i > 0) { int k = CharClass(s[i - 1]); while (i > 0 && CharClass(s[i - 1]) == k) i--; }
            }
            return i + 1;
        }

        // ------------------------------------------------------------------
        // Ctrl+F2: todas as ocorrências
        // ------------------------------------------------------------------

        // Seleciona todas as ocorrências do texto selecionado (numa linha) ou, sem seleção,
        // da palavra no cursor (só palavras inteiras), sem diferenciar maiúsculas, como o VBA.
        // Cada ocorrência vira um cursor com seleção; a do cursor atual fica como principal.
        static void SelectOccurrences(IntPtr hwnd)
        {
            if (window != IntPtr.Zero && window != hwnd) Exit();
            dynamic pane = Vbe.ActiveCodePane;
            dynamic module = pane.CodeModule;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            if (sl != el) return; // seleção de várias linhas: nada a procurar
            string current = LineText(module, sl);
            int start = Math.Min(sc, ec), end = Math.Max(sc, ec);
            bool wholeWord = start == end;
            if (wholeWord)
            {
                int a = Clamp(start - 1, 0, current.Length), b = a;
                while (a > 0 && IsWordChar(current[a - 1])) a--;
                while (b < current.Length && IsWordChar(current[b])) b++;
                start = a + 1; end = b + 1;
            }
            end = Math.Min(end, current.Length + 1);
            if (end <= start) return;
            string needle = current.Substring(start - 1, end - start);
            if (needle.Trim().Length == 0) return;

            int total = module.CountOfLines;
            string[] lines = ((string)module.Lines(1, total) ?? "").Split(new string[] { "\r\n" }, StringSplitOptions.None);
            List<Caret> found = new List<Caret>();
            Caret primary = null;
            for (int l = 0; l < lines.Length && l < total; l++)
            {
                string s = lines[l];
                for (int i = s.IndexOf(needle, StringComparison.OrdinalIgnoreCase); i >= 0;
                     i = i + needle.Length <= s.Length ? s.IndexOf(needle, i + needle.Length, StringComparison.OrdinalIgnoreCase) : -1)
                {
                    if (wholeWord && ((i > 0 && IsWordChar(s[i - 1])) ||
                                      (i + needle.Length < s.Length && IsWordChar(s[i + needle.Length])))) continue;
                    Caret c = new Caret(l + 1, i + 1 + needle.Length, i + 1);
                    if (l + 1 == sl && i + 1 == start) primary = c;
                    else found.Add(c);
                }
            }
            if (primary == null) return;
            found.Add(primary); // o principal é o último

            Exit();
            if (found.Count == 1) { pane.SetSelection(sl, start, sl, end); return; }
            window = hwnd;
            carets.AddRange(found);
            Calibrate(pane);
            Refresh(pane);
        }

        enum Op { Insert, Backspace, Delete }

        // text null: Tab (espaços até a próxima parada de tabulação, por cursor)
        static void Insert(string text)
        {
            Edit(Vbe.ActiveCodePane, Op.Insert, text);
        }

        static void Edit(dynamic pane, Op op, string text)
        {
            dynamic module = pane.CodeModule;
            foreach (IGrouping<int, Caret> group in carets.GroupBy(c => c.Line).ToList())
            {
                string original = LineText(module, group.Key);
                string s = original;
                List<Caret> done = new List<Caret>();
                // Da direita para a esquerda: cada edição só desloca os cursores já tratados
                foreach (Caret c in group.OrderByDescending(c => c.End))
                {
                    int start = Clamp(c.Start, 1, s.Length + 1), end = Clamp(c.End, 1, s.Length + 1);
                    int pos = start, removed = end - start;
                    string inserted = "";
                    if (op == Op.Insert) inserted = text ?? new string(' ', TabWidth - (start - 1) % TabWidth);
                    else if (removed == 0)
                    {
                        if (op == Op.Backspace) { if (start <= 1) continue; pos = start - 1; removed = 1; }
                        else { if (start > s.Length) continue; removed = 1; }
                    }
                    s = s.Substring(0, pos - 1) + inserted + s.Substring(pos - 1 + removed);
                    int delta = inserted.Length - removed;
                    foreach (Caret d in done) { d.Col += delta; d.Anchor += delta; }
                    c.Col = c.Anchor = pos + inserted.Length;
                    done.Add(c);
                }
                if (s != original) Write(module, group.Key, s, group.ToList());
            }
            Dedupe();
            Refresh(pane);
        }

        // Comentar ou descomentar (atalhos do SageShortcuts, pelo Connect.ToggleComment) as linhas
        // de todos os cursores, como no VS Code. Cada linha no próprio recuo, com "' "; descomentar
        // tira o apóstrofo e o espaço depois dele (no estilo do VBE, apóstrofo na coluna 1 seguido do
        // recuo, só o apóstrofo), como o SageShortcuts faz com uma seleção. false: sem vários cursores.
        internal static bool ToggleComment(bool comment)
        {
            if (!Active || Vbe == null) return false;
            dynamic pane = Vbe.ActiveCodePane;
            if (pane == null) return false;
            dynamic module = pane.CodeModule;
            foreach (IGrouping<int, Caret> group in carets.GroupBy(c => c.Line).ToList())
            {
                string s = LineText(module, group.Key);
                if (s.Trim().Length == 0) continue;
                int at = 0;
                while (at < s.Length && (s[at] == ' ' || s[at] == '\t')) at++;
                string changed;
                if (comment) changed = s.Insert(at, "' ");
                else
                {
                    if (s[at] != '\'') continue;
                    bool vbeStyle = at == 0 && at + 2 < s.Length && char.IsWhiteSpace(s[at + 2]);
                    int length = at + 1 < s.Length && s[at + 1] == ' ' && !vbeStyle ? 2 : 1;
                    changed = s.Remove(at, length);
                }
                int delta = changed.Length - s.Length;
                foreach (Caret c in group)
                {
                    if (c.Col - 1 >= at) c.Col = Math.Max(at + 1, c.Col + delta);
                    if (c.Anchor - 1 >= at) c.Anchor = Math.Max(at + 1, c.Anchor + delta);
                }
                Write(module, group.Key, changed, group.ToList());
            }
            Refresh(pane);
            return true;
        }

        // Ctrl+V ou Shift+Insert, sem outros modificadores
        const int VK_INSERT = 0x2D, VK_V = 0x56;

        static bool IsPasteKey(int key)
        {
            bool ctrl = IsDown(VK_CONTROL), alt = IsDown(VK_MENU), shift = IsDown(VK_SHIFT);
            return !alt && ((key == VK_V && ctrl && !shift) || (key == VK_INSERT && shift && !ctrl));
        }

        // Cola em todos os cursores, no lugar da seleção de cada um. Se a área de transferência
        // tem uma linha por cursor (como depois de copiar várias seleções), cada cursor recebe a
        // sua, na ordem do código; senão, todos recebem o texto inteiro, que pode ter várias linhas.
        static void Paste(dynamic pane)
        {
            string text;
            try { text = System.Windows.Forms.Clipboard.ContainsText() ? System.Windows.Forms.Clipboard.GetText() : null; }
            catch (ExternalException) { return; } // área de transferência presa por outro programa
            if (!string.IsNullOrEmpty(text)) PasteText(pane, text);
        }

        static void PasteText(dynamic pane, string text)
        {
            text = text.Replace("\r\n", "\n").Replace('\r', '\n');

            List<Caret> ordered = carets.OrderBy(c => c.Line).ThenBy(c => c.Start).ToList();
            string[] lines = (text.EndsWith("\n") ? text.Substring(0, text.Length - 1) : text).Split('\n');
            bool onePerCaret = lines.Length > 1 && lines.Length == ordered.Count;
            Dictionary<Caret, string> pieces = new Dictionary<Caret, string>();
            for (int i = 0; i < ordered.Count; i++) pieces[ordered[i]] = onePerCaret ? lines[i] : text;

            dynamic module = pane.CodeModule;
            // De baixo para cima: as linhas novas de um trecho só deslocam os cursores já tratados
            foreach (IGrouping<int, Caret> group in carets.GroupBy(c => c.Line).OrderByDescending(g => g.Key).ToList())
            {
                int line = group.Key;
                string s = LineText(module, line);
                Dictionary<Caret, int> offset = new Dictionary<Caret, int>(); // posição (base 0) no texto da linha
                List<Caret> done = new List<Caret>();
                // Da direita para a esquerda, como no Edit
                foreach (Caret c in group.OrderByDescending(c => c.End))
                {
                    int start = Clamp(c.Start, 1, s.Length + 1) - 1, end = Clamp(c.End, 1, s.Length + 1) - 1;
                    string inserted = pieces[c];
                    s = s.Substring(0, start) + inserted + s.Substring(end);
                    int delta = inserted.Length - (end - start);
                    foreach (Caret d in done) offset[d] += delta;
                    offset[c] = start + inserted.Length;
                    done.Add(c);
                }

                string[] parts = s.Split('\n');
                if (parts.Length == 1)
                {
                    foreach (Caret c in done) c.Col = c.Anchor = offset[c] + 1;
                    Write(module, line, s, done);
                    continue;
                }

                // O trecho ganhou linhas: os cursores de baixo (já tratados) descem junto
                int added = parts.Length - 1;
                foreach (Caret d in carets) if (d.Line > line && !done.Contains(d)) d.Line += added;
                // Linha e coluna de cada cursor dentro do trecho
                foreach (Caret c in done)
                {
                    int rest = offset[c], k = 0;
                    while (k < parts.Length - 1 && rest > parts[k].Length) { rest -= parts[k].Length + 1; k++; }
                    c.Line = line + k;
                    c.Col = c.Anchor = rest + 1;
                }
                var keys = done.Select(c => Tuple.Create(c, Key(parts[c.Line - line], c.Col))).ToList();
                module.ReplaceLine(line, parts[0]);
                module.InsertLines(line + 1, string.Join("\r\n", parts.Skip(1)));
                foreach (var k in keys) k.Item1.Col = k.Item1.Anchor = Locate(LineText(module, k.Item1.Line), k.Item2);
            }
            Dedupe();
            Refresh(pane);
        }

        // Grava a linha e reposiciona os cursores dela na versão reformatada pelo VBE
        static void Write(dynamic module, int line, string raw, List<Caret> lineCarets)
        {
            var colKeys = lineCarets.Select(c => Tuple.Create(c, Key(raw, c.Col), Key(raw, c.Anchor))).ToList();
            module.ReplaceLine(line, raw);
            string formatted = LineText(module, line);
            foreach (var k in colKeys)
            {
                k.Item1.Col = Locate(formatted, k.Item2);
                k.Item1.Anchor = Locate(formatted, k.Item3);
            }
        }

        // Posição pela quantidade de caracteres que não são espaço antes dela, mais os
        // espaços logo antes
        static Tuple<int, int> Key(string s, int col)
        {
            int before = Math.Min(col - 1, s.Length), solid = 0, spaces = 0;
            for (int i = 0; i < before; i++)
            {
                if (s[i] == ' ') spaces++;
                else { solid++; spaces = 0; }
            }
            return Tuple.Create(solid, spaces);
        }

        static int Locate(string s, Tuple<int, int> key)
        {
            int i = 0, solid = 0;
            while (solid < key.Item1 && i < s.Length) { if (s[i] != ' ') solid++; i++; }
            int spaces = 0;
            while (spaces < key.Item2 && i < s.Length && s[i] == ' ') { spaces++; i++; }
            return i + 1;
        }

        static void Dedupe()
        {
            for (int i = carets.Count - 1; i >= 0; i--)
                for (int j = 0; j < i; j++)
                    if (carets[j].Line == carets[i].Line && carets[j].Col == carets[i].Col && carets[j].Anchor == carets[i].Anchor)
                    {
                        carets.RemoveAt(j); // fica o mais recente (o principal continua no fim)
                        i--;
                        break;
                    }
            if (carets.Count <= 1) Exit();
        }

        // ------------------------------------------------------------------
        // Tela
        // ------------------------------------------------------------------

        // Cursor do VBE no principal e repintura completa (os outros são desenhados no WM_PAINT)
        static void Refresh(dynamic pane)
        {
            if (carets.Count == 0 || window == IntPtr.Zero) return;
            Caret p = carets[carets.Count - 1];
            SetReference(pane, p.Line, p.Col);
            if (p.Anchor != p.Col) pane.SetSelection(p.Line, p.Start, p.Line, p.End);
            RestartBlink(); // o VBE acabou de mover o cursor dele, que volta a aparecer
            InvalidateRect(window, IntPtr.Zero, false);
            UpdateWindow(window);
        }

        // Posição na tela de uma linha e coluna conhecidas. Medida com o cursor do VBE sem
        // seleção: com seleção, o VBE esconde o cursor (GetCaretPos fica fora da tela).
        // A primeira linha visível compensa a rolagem vertical feita depois.
        static int refLine, refCol, refX, refY, refTop;

        static void SetReference(dynamic pane, int line, int col)
        {
            POINT p = CaretAt(pane, line, col);
            refLine = line; refCol = col; refX = p.X; refY = p.Y;
            refTop = pane.TopLine;
        }

        static Point ToPixel(int line, int col, int top)
        {
            return new Point(refX + (col - refCol) * charWidth, refY + (line - refLine - (top - refTop)) * lineHeight);
        }

        // Largura do caractere e altura da linha, movendo o cursor do VBE (perto de onde ele
        // está, para não rolar a tela)
        static void Calibrate(dynamic pane)
        {
            dynamic module = pane.CodeModule;
            int line, col;
            Selection(pane, out line, out col);
            int length = LineText(module, line).Length;
            // O primeiro GetCaretPos depois de uma seleção pode vir com a posição antiga (o VBE
            // esconde o cursor enquanto há seleção): lê duas vezes
            CaretAt(pane, line, col);
            POINT a = CaretAt(pane, line, col);
            if (Syntax.CodeCharWidth > 0) charWidth = Syntax.CodeCharWidth; // medida com a fonte do código: exata
            else if (length > 0)
            {
                int other = col > 1 ? col - 1 : col + 1;
                POINT b = CaretAt(pane, line, other);
                if (b.X != a.X) charWidth = Math.Abs(b.X - a.X);
            }
            int top = pane.TopLine, total = module.CountOfLines;
            int neighbor = line > top ? line - 1 : line + 1;
            if (neighbor >= 1 && neighbor <= total)
            {
                POINT c = CaretAt(pane, neighbor, Math.Min(col, LineText(module, neighbor).Length + 1));
                if (c.Y != a.Y) lineHeight = Math.Abs(c.Y - a.Y);
            }
            SetReference(pane, line, col);
        }

        static POINT CaretAt(dynamic pane, int line, int col)
        {
            pane.SetSelection(line, col, line, col);
            POINT p;
            GetCaretPos(out p);
            return p;
        }

        // Os outros cursores e as seleções deles, invertendo os pixels só na área repintada.
        // O principal com seleção também: o VBE desenha a seleção, mas esconde o cursor.
        static void Draw(IntPtr hwnd, IntPtr region)
        {
            if (carets.Count < 2 && !dragging) return;
            if (charWidth == 0 || lineHeight == 0) return;
            Caret p = carets[carets.Count - 1];
            int top = Vbe.ActiveCodePane.TopLine;
            // Seleção: XOR com (fundo ^ cor de seleção) deixa o fundo na cor de seleção do
            // tema, como a do VBE, e continua se desfazendo se for aplicado duas vezes
            Theme theme = ThemeEngine.Current;
            int back = theme != null ? theme.Window : (int)GetSysColor(COLOR_WINDOW);
            int highlight = theme != null ? theme.SysColors[COLOR_HIGHLIGHT] : (int)GetSysColor(COLOR_HIGHLIGHT);
            IntPtr brush = Native.CreateSolidBrush(back ^ highlight);
            IntPtr dc = Native.GetDC(hwnd);
            IntPtr oldBrush = SelectObject(dc, brush);
            try
            {
                SelectClipRgn(dc, region);
                foreach (Caret c in carets)
                {
                    if (c == p || c.Anchor == c.Col) continue;
                    Point left = ToPixel(c.Line, c.Start, top);
                    PatBlt(dc, left.X, left.Y, (c.End - c.Start) * charWidth, lineHeight, PATINVERT);
                }
                // Os cursores por cima das seleções: as duas inversões não se anulam (a do cursor
                // inverte tudo; a da seleção, só as cores do fundo), então piscar o cursor não mexe
                // na seleção
                if (caretsShown) InvertCarets(dc, p, top);
            }
            finally
            {
                SelectObject(dc, oldBrush);
                Native.ReleaseDC(hwnd, dc);
                Native.DeleteObject(brush);
            }
        }

        // Os cursores desenhados aqui: os extras e o principal com seleção (aí o VBE esconde o dele).
        // Na largura do cursor do Windows, a mesma do cursor do VBE (1 px no padrão)
        static void InvertCarets(IntPtr dc, Caret p, int top)
        {
            int caretWidth = Math.Max(1, SystemInformation.CaretWidth);
            foreach (Caret c in carets)
            {
                if (c == p && c.Anchor == c.Col) continue;
                Point at = ToPixel(c.Line, c.Col, top);
                PatBlt(dc, at.X, at.Y, caretWidth, lineHeight, DSTINVERT);
            }
        }

        // Piscar dos cursores desenhados, no ritmo do cursor do Windows (o do VBE). Como o do VBE,
        // recomeça visível a cada mudança (Refresh: digitar, mover, Alt+Clique). Com o piscar
        // desligado no Windows, ficam fixos.
        static bool caretsShown = true;
        static Timer blink;
        [DllImport("user32.dll")] static extern uint GetCaretBlinkTime();

        static void RestartBlink()
        {
            caretsShown = true;
            if (blink != null) blink.Stop();
            uint ms = GetCaretBlinkTime();
            if (ms == 0 || ms > int.MaxValue) return; // INFINITE: o cursor não pisca
            if (blink == null)
            {
                blink = new Timer();
                blink.Tick += delegate { BlinkTick(); };
            }
            blink.Interval = (int)ms;
            blink.Start();
        }

        static void StopBlink()
        {
            if (blink != null) blink.Stop();
            caretsShown = true;
        }

        static void BlinkTick()
        {
            try
            {
                if (window == IntPtr.Zero || (carets.Count < 2 && !dragging) || charWidth == 0 || lineHeight == 0) { StopBlink(); return; }
                int top = Vbe.ActiveCodePane.TopLine;
                caretsShown = !caretsShown;
                IntPtr dc = Native.GetDC(window);
                try { InvertCarets(dc, carets[carets.Count - 1], top); } // inverter de novo apaga
                finally { Native.ReleaseDC(window, dc); }
            }
            catch (Exception) { StopBlink(); } // VBE ocupado: os cursores ficam visíveis
        }

        static string LineText(dynamic module, int line)
        {
            return (string)module.Lines(line, 1) ?? "";
        }

        static int Clamp(int v, int low, int high) { return Math.Max(low, Math.Min(high, v)); }
    }
}
