using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace SageEditor
{
    // Guias de recuo: uma linha vertical fina em cada nível de recuo do código (a cada
    // *Largura da tabulação* das Opções do VBE), também nas linhas em branco dentro de um bloco.
    // A guia do bloco onde está o cursor fica mais forte.
    //
    // O desenho acompanha o do VBE, que redesenha as linhas de dois jeitos:
    //   - no WM_PAINT: depois dele, as guias são desenhadas na área repintada (PaintAll);
    //   - direto na janela, ao editar uma linha: o desvio do texto (Syntax) chama Begin antes e
    //     End depois de cada trecho. Num trecho que começa na coluna 1, o recuo vem do próprio
    //     texto; num preenchimento sem texto (linha em branco), do texto lido do CodeModule.
    // As guias ficam só no recuo (espaços do começo da linha), nunca sobre o texto.
    //
    // O texto das linhas visíveis (com folga acima e abaixo, para as linhas em branco e a guia
    // ativa) é lido do CodeModule no Poll e depois de cada tecla e rolagem (Refresh); as linhas
    // cujas guias mudaram são redesenhadas. Entre a rolagem e o Refresh, o que foi lido está
    // velho (Stale): as guias que dependem dele esperam.
    //
    // O x da coluna 1 vem do cursor do VBE (GetCaretPos menos as colunas antes dele), medido sem
    // rolagem horizontal (somando a posição da barra horizontal, em caracteres).
    static class IndentGuides
    {
        public static dynamic Vbe;

        internal sealed class State
        {
            public int TextLeft = int.MinValue; // x da coluna 1 sem rolagem horizontal (MinValue: não medido)
            public int CharWidth;
            public int Top, Total, Visible;     // primeira linha visível, total de linhas, linhas visíveis
            public int From;                    // número da primeira linha lida
            public int[] Indent;                // colunas de recuo de cada linha lida (-1: em branco)
            public int[] Level;                 // quantas guias cada linha tem
            public int ActiveGuide = -1, ActiveFrom, ActiveTo; // guia do bloco do cursor e as linhas dela
            public bool Stale;                  // rolou ou editou e o texto ainda não foi relido
            public long[] Shown;                // guias de cada linha visível no último pedido de desenho
            public int ShownTop = -1, ShownLeft, ShownTab;
            public IntPtr HScroll;              // barra de rolagem horizontal
        }

        internal sealed class Pending
        {
            public IntPtr Hwnd;
            public State S;
            public int Top, Height, Left, Right, Limit, Line, Level, Col1;
        }

        static readonly Dictionary<IntPtr, State> states = new Dictionary<IntPtr, State>();
        static readonly Native.SubclassProc subclassProc = SubclassProc;
        static readonly UIntPtr SubclassId = (UIntPtr)0x5A7C;
        static readonly HashSet<IntPtr> attached = new HashSet<IntPtr>();
        static IntPtr vbeWindow;
        static int tick, tabWidth = 4, lastTabRead = Environment.TickCount - 60000;

        const int Margin = 40; // linhas lidas acima e abaixo das visíveis
        const int WM_KEYDOWN = 0x0100, WM_CHAR = 0x0102, WM_VSCROLL = 0x0115, WM_HSCROLL = 0x0114, WM_MOUSEWHEEL = 0x020A;
        const uint ETO_OPAQUE = 0x2, TA_UPDATECP = 0x1;
        const int SB_CTL = 2, SIF_POS = 0x4;

        [StructLayout(LayoutKind.Sequential)] struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)]
        struct SCROLLINFO { public int cbSize; public int fMask; public int nMin, nMax; public uint nPage; public int nPos, nTrackPos; }
        [DllImport("user32.dll")] static extern bool GetCaretPos(out POINT p);
        [DllImport("user32.dll")] static extern IntPtr GetFocus();
        [DllImport("user32.dll")] static extern bool HideCaret(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool ShowCaret(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool GetScrollInfo(IntPtr hwnd, int bar, ref SCROLLINFO info);
        [DllImport("gdi32.dll")] static extern uint GetTextAlign(IntPtr hdc);
        [DllImport("gdi32.dll")] static extern bool GetCurrentPositionEx(IntPtr hdc, out POINT p);
        [DllImport("gdi32.dll")] static extern int SelectClipRgn(IntPtr dc, IntPtr region);
        [DllImport("gdi32.dll")] static extern int IntersectClipRect(IntPtr dc, int left, int top, int right, int bottom);

        static bool Enabled { get { return Settings.IndentGuides && Vbe != null; } }

        // ------------------------------------------------------------------
        // Ciclo de vida (thread de interface do Excel)
        // ------------------------------------------------------------------

        public static void Start(IntPtr vbe) { vbeWindow = vbe; }

        public static void Poll()
        {
            if (vbeWindow == IntPtr.Zero) return;
            if (++tick % 7 == 0)
                Native.EnumChildWindows(vbeWindow, delegate(IntPtr h, IntPtr l)
                {
                    if (!attached.Contains(h) && LineNumbers.IsCodePane(h) &&
                        Native.SetWindowSubclass(h, subclassProc, SubclassId, UIntPtr.Zero))
                        attached.Add(h);
                    return true;
                }, IntPtr.Zero);
            if (!Enabled)
            {
                if (states.Count > 0) states.Clear(); // religadas: tudo é redesenhado
                return;
            }
            if (Environment.TickCount - lastTabRead > 3000) ReadTabWidth();
            try
            {
                dynamic pane = Vbe.ActiveCodePane;
                if (pane == null) return;
                IntPtr hwnd = LineNumbers.HwndOfPane(pane);
                if (hwnd != IntPtr.Zero) Refresh(hwnd, pane);
            }
            catch (Exception) { } // VBE ocupado
        }

        public static void Shutdown()
        {
            foreach (IntPtr h in attached) Native.RemoveWindowSubclass(h, subclassProc, SubclassId);
            attached.Clear();
            states.Clear();
        }

        // Largura da tabulação, relida a cada 3 s (também para o recuo do LineContinuation)
        internal static int TabWidth
        {
            get
            {
                if (Environment.TickCount - lastTabRead > 3000) ReadTabWidth();
                return tabWidth;
            }
        }

        // Largura da tabulação (Ferramentas > Opções > Editor); o VBE só a grava quando muda
        static void ReadTabWidth()
        {
            lastTabRead = Environment.TickCount;
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\VBA\7.1\Common"))
                {
                    object v = key == null ? null : key.GetValue("TabWidth");
                    int w = v is int ? (int)v : 4;
                    if (w >= 1 && w <= 32) tabWidth = w;
                }
            }
            catch (Exception) { }
        }

        static State Get(IntPtr hwnd)
        {
            State s;
            if (!states.TryGetValue(hwnd, out s))
            {
                if (states.Count > 50)
                    foreach (IntPtr h in new List<IntPtr>(states.Keys)) if (!Native.IsWindow(h)) states.Remove(h);
                states[hwnd] = s = new State();
            }
            return s;
        }

        // ------------------------------------------------------------------
        // Texto e guias (Poll e depois de teclas e rolagem)
        // ------------------------------------------------------------------

        static void Refresh(IntPtr hwnd, dynamic pane)
        {
            State s = Get(hwnd);
            int w = Syntax.CodeCharWidth;
            int lh = LineNumbers.LineHeightOf(hwnd), textTop = LineNumbers.TextTopOf(hwnd);
            if (w <= 0 || lh <= 0 || textTop < 0) return;
            if (w != s.CharWidth) { s.CharWidth = w; s.TextLeft = int.MinValue; }

            dynamic module = pane.CodeModule;
            int top = pane.TopLine, total = module.CountOfLines, visible = pane.CountOfVisibleLines;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);

            // x da coluna 1 pelo cursor do VBE (sem seleção: com ela, o cursor fica escondido)
            if (GetFocus() == hwnd && sl == el && sc == ec && sl >= top && sl <= top + visible)
            {
                POINT p;
                if (GetCaretPos(out p) && Math.Abs(p.Y - (textTop + (sl - top) * lh)) <= lh / 2)
                    s.TextLeft = p.X - (sc - 1) * w + HorizontalScroll(s, hwnd) * w;
            }

            int from = Math.Max(1, top - Margin), to = Math.Min(total, top + visible + Margin);
            string[] lines = to >= from ? ((string)module.Lines(from, to - from + 1)).Split(new[] { "\r\n" }, StringSplitOptions.None) : new string[0];
            int n = Math.Min(lines.Length, Math.Max(0, to - from + 1));
            int tab = tabWidth;
            int[] indent = new int[n], level = new int[n];
            for (int i = 0; i < n; i++) indent[i] = IndentOf(lines[i], tab);
            for (int i = 0; i < n; i++) level[i] = indent[i] >= 0 ? indent[i] / tab : BlankLevel(indent, i, tab);

            s.Top = top; s.Total = total; s.Visible = visible; s.From = from;
            s.Indent = indent; s.Level = level;
            Active(s, sl);
            s.Stale = false;
            RequestPaint(hwnd, s, lh, textTop);
        }

        // Colunas de recuo (tabulação até a próxima parada); -1: linha em branco
        internal static int IndentOf(string line, int tab)
        {
            int col = 0;
            foreach (char c in line)
            {
                if (c == ' ') col++;
                else if (c == '\t') col = (col / tab + 1) * tab;
                else return col;
            }
            return -1;
        }

        // Linha em branco: entre duas linhas com o mesmo recuo, as guias delas; entre recuos
        // diferentes, uma guia a mais que o menor (a guia do bloco passa pela linha em branco)
        internal static int BlankLevel(int[] indent, int i, int tab)
        {
            int above = -1, below = -1;
            for (int j = i - 1; j >= 0; j--) if (indent[j] >= 0) { above = indent[j] / tab; break; }
            for (int j = i + 1; j < indent.Length; j++) if (indent[j] >= 0) { below = indent[j] / tab; break; }
            if (above < 0 || below < 0) return 0;
            if (above == below) return below;
            return Math.Min(above, below) + 1;
        }

        // A guia do bloco do cursor: na linha que abre um bloco (a de baixo tem mais recuo) ou que o
        // fecha (End If, Next...), a guia do bloco; senão, a do bloco em que a linha está
        static void Active(State s, int line)
        {
            s.ActiveGuide = -1;
            int[] level = s.Level, indent = s.Indent;
            int c = line - s.From;
            if (c < 0 || c >= level.Length) return;
            int next = -1, prev = -1;
            for (int j = c + 1; j < level.Length; j++) if (indent[j] >= 0) { next = level[j]; break; }
            for (int j = c - 1; j >= 0; j--) if (indent[j] >= 0) { prev = level[j]; break; }
            int lv = level[c], k, start;
            if (indent[c] >= 0 && next > lv) { k = lv; start = c + 1; }
            else if (indent[c] >= 0 && prev > lv) { k = lv; start = c - 1; }
            else if (lv > 0) { k = lv - 1; start = c; }
            else return;
            if (start < 0 || start >= level.Length || level[start] <= k) return;
            int a = start, b = start;
            while (a > 0 && level[a - 1] > k) a--;
            while (b < level.Length - 1 && level[b + 1] > k) b++;
            s.ActiveGuide = k;
            s.ActiveFrom = s.From + a;
            s.ActiveTo = s.From + b;
        }

        // Redesenha só as linhas cujas guias mudaram (tudo, se rolou ou mudou a coluna 1)
        static void RequestPaint(IntPtr hwnd, State s, int lh, int textTop)
        {
            if (s.TextLeft == int.MinValue) return;
            int col1 = Col1X(s, hwnd), rows = s.Visible + 1;
            long[] shown = new long[rows];
            for (int r = 0; r < rows; r++)
            {
                int line = s.Top + r, i = line - s.From;
                if (line > s.Total || i < 0 || i >= s.Level.Length) continue;
                int active = s.ActiveGuide >= 0 && line >= s.ActiveFrom && line <= s.ActiveTo ? s.ActiveGuide + 1 : 0;
                shown[r] = ((long)s.Level[i] << 16) | (uint)active;
            }
            bool all = s.Shown == null || s.Shown.Length != rows || s.ShownTop != s.Top || s.ShownLeft != col1 || s.ShownTab != tabWidth;
            Native.RECT c;
            Native.GetClientRect(hwnd, out c);
            if (all) Overscroll.InvalidateText(hwnd);
            else
                for (int r = 0; r < rows; r++)
                    if (shown[r] != s.Shown[r])
                    {
                        Native.RECT row = new Native.RECT { Left = 0, Top = textTop + r * lh, Right = c.Right - 19, Bottom = Math.Min(textTop + (r + 1) * lh, c.Bottom - 19) };
                        if (row.Bottom > row.Top) InvalidateRect(hwnd, ref row, false);
                    }
            s.Shown = shown; s.ShownTop = s.Top; s.ShownLeft = col1; s.ShownTab = tabWidth;
        }

        [DllImport("user32.dll")] static extern bool InvalidateRect(IntPtr hwnd, ref Native.RECT rect, bool erase);

        static int Col1X(State s, IntPtr hwnd) { return s.TextLeft - HorizontalScroll(s, hwnd) * s.CharWidth; }

        // A posição da barra horizontal, em caracteres
        static int HorizontalScroll(State s, IntPtr hwnd)
        {
            if (s.HScroll == IntPtr.Zero || !Native.IsWindow(s.HScroll))
            {
                s.HScroll = IntPtr.Zero;
                Native.EnumChildWindows(hwnd, delegate(IntPtr h, IntPtr l)
                {
                    if (Native.GetParent(h) == hwnd && Native.ClassName(h) == "ScrollBar" &&
                        (Native.GetWindowLong(h, Native.GWL_STYLE) & 0x9) == 0) { s.HScroll = h; return false; } // nem vertical nem o canto
                    return true;
                }, IntPtr.Zero);
                if (s.HScroll == IntPtr.Zero) return 0;
            }
            SCROLLINFO si = new SCROLLINFO { cbSize = Marshal.SizeOf(typeof(SCROLLINFO)), fMask = SIF_POS };
            return GetScrollInfo(s.HScroll, SB_CTL, ref si) ? si.nPos : 0;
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
                    states.Remove(hwnd);
                }
                else if (Enabled)
                {
                    State s;
                    switch (msg)
                    {
                        case Native.WM_PAINT:
                            if (states.TryGetValue(hwnd, out s) && s.Level != null)
                            {
                                IntPtr region = Native.CreateRectRgn(0, 0, 0, 0);
                                Native.GetUpdateRgn(hwnd, region, false);
                                IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
                                try { PaintAll(hwnd, s, region); }
                                finally { Native.DeleteObject(region); }
                                return result;
                            }
                            break;

                        case WM_KEYDOWN:
                        case WM_CHAR:
                        case WM_VSCROLL:
                        case WM_HSCROLL:
                        case WM_MOUSEWHEEL:
                        {
                            // O VBE edita ou rola durante a mensagem: o texto lido fica velho até o Refresh
                            if (states.TryGetValue(hwnd, out s)) s.Stale = true;
                            IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
                            try
                            {
                                dynamic pane = Vbe.ActiveCodePane;
                                if (pane != null && LineNumbers.HwndOfPane(pane) == hwnd) Refresh(hwnd, pane);
                            }
                            catch (Exception) { } // VBE ocupado: o Poll relê
                            return result;
                        }
                    }
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return Native.DefSubclassProc(hwnd, msg, wParam, lParam);
        }

        // ------------------------------------------------------------------
        // Desenho
        // ------------------------------------------------------------------

        // Depois do WM_PAINT do VBE: as guias de todas as linhas, só na área repintada
        static void PaintAll(IntPtr hwnd, State s, IntPtr region)
        {
            if (s.Stale || s.TextLeft == int.MinValue || s.CharWidth <= 0) return;
            int lh = LineNumbers.LineHeightOf(hwnd), textTop = LineNumbers.TextTopOf(hwnd);
            if (lh <= 0 || textTop < 0) return;
            Native.RECT c;
            Native.GetClientRect(hwnd, out c);
            int right = c.Right - 19, bottom = c.Bottom - 19, col1 = Col1X(s, hwnd);
            IntPtr dc = Native.GetDC(hwnd);
            bool hidden = HideCaret(hwnd); // por cima do cursor, que pisca invertendo os pixels
            try
            {
                SelectClipRgn(dc, region);
                IntersectClipRect(dc, Math.Max(0, s.TextLeft), textTop, right, bottom);
                for (int r = 0; r <= s.Visible; r++)
                {
                    int line = s.Top + r, i = line - s.From, y = textTop + r * lh;
                    if (line > s.Total || y >= bottom) break;
                    if (i < 0 || i >= s.Level.Length) continue;
                    int limit = s.Indent[i] >= 0 ? col1 + s.Indent[i] * s.CharWidth : int.MaxValue;
                    Draw(dc, s, line, s.Level[i], col1, y, lh, int.MinValue, int.MaxValue, limit);
                }
            }
            finally
            {
                if (hidden) ShowCaret(hwnd);
                Native.ReleaseDC(hwnd, dc);
            }
        }

        // Antes de um trecho desenhado pelo VBE (desvio do texto): onde as guias dele vão
        internal static Pending Begin(IntPtr hdc, int x, int y, uint options, IntPtr rect, IntPtr text, int count, IntPtr dx)
        {
            if (!Enabled) return null;
            IntPtr hwnd = Native.WindowFromDC(hdc);
            State s;
            if (hwnd == IntPtr.Zero || !states.TryGetValue(hwnd, out s) || s.Level == null || s.TextLeft == int.MinValue || s.CharWidth <= 0) return null;
            int lh = LineNumbers.LineHeightOf(hwnd), textTop = LineNumbers.TextTopOf(hwnd);
            if (lh <= 0 || textTop < 0) return null;

            int px = x, py = y;
            if ((GetTextAlign(hdc) & TA_UPDATECP) != 0)
            {
                POINT cp;
                if (GetCurrentPositionEx(hdc, out cp)) { px = cp.X; py = cp.Y; }
            }
            int col1 = Col1X(s, hwnd);
            Pending p = new Pending { Hwnd = hwnd, S = s, Height = lh, Col1 = col1 };
            int indent = -1;
            if (count > 0)
            {
                if (Math.Abs(px - col1) > 1) return null; // só o trecho do começo da linha tem o recuo
                byte[] b = new byte[count];
                Marshal.Copy(text, b, 0, count);
                indent = 0;
                int k = 0;
                for (; k < count; k++)
                {
                    if (b[k] == ' ') indent++;
                    else if (b[k] == '\t') indent = (indent / tabWidth + 1) * tabWidth;
                    else break;
                }
                p.Top = py;
                if (k == count)
                {
                    // Só espaços: linha em branco (as guias vêm do texto lido) ou o recuo antes de
                    // um trecho de outra cor (as guias do próprio recuo)
                    int row0 = (int)Math.Floor((py - textTop) / (double)lh + 0.5), i0 = s.Top + row0 - s.From;
                    if (!s.Stale && i0 >= 0 && i0 < s.Indent.Length && s.Indent[i0] < 0) indent = -1;
                }
                p.Left = px;
                p.Right = int.MaxValue;
            }
            else
            {
                // Preenchimento sem texto: o fundo de uma linha (em branco ou o resto dela)
                if ((options & ETO_OPAQUE) == 0 || rect == IntPtr.Zero) return null;
                Native.RECT r = (Native.RECT)Marshal.PtrToStructure(rect, typeof(Native.RECT));
                p.Top = r.Top;
                p.Left = r.Left;
                p.Right = r.Right;
            }
            int row = (int)Math.Floor((p.Top - textTop) / (double)lh + 0.5);
            p.Line = s.Top + row;
            if (indent >= 0)
            {
                p.Level = indent / tabWidth;
                p.Limit = col1 + indent * s.CharWidth;
            }
            else
            {
                // Linha em branco: o recuo vem do texto lido
                int i = p.Line - s.From;
                if (s.Stale || i < 0 || i >= s.Level.Length || s.Indent[i] >= 0) return null;
                p.Level = s.Level[i];
                p.Limit = int.MaxValue;
            }
            return p.Level > 0 ? p : null;
        }

        // Depois do trecho: as guias por cima do fundo que o VBE acabou de pintar
        internal static void End(IntPtr hdc, Pending p)
        {
            if (p == null) return;
            try { Draw(hdc, p.S, p.Line, p.Level, p.Col1, p.Top, p.Height, p.Left, p.Right, p.Limit); }
            catch (Exception ex) { Log.Error(ex); }
        }

        static void Draw(IntPtr dc, State s, int line, int level, int col1, int top, int height, int left, int right, int limit)
        {
            if (level <= 0) return;
            Theme t = ThemeEngine.Effective;
            int normal = Blend(t.Window, t.WindowText, 0.2), strong = Blend(t.Window, t.WindowText, 0.47);
            bool inActive = s.ActiveGuide >= 0 && line >= s.ActiveFrom && line <= s.ActiveTo;
            int step = tabWidth * s.CharWidth;
            for (int k = 0; k < level; k++)
            {
                int gx = col1 + k * step;
                if (gx < s.TextLeft || gx < left || gx >= right || gx >= limit) continue;
                Native.RECT r = new Native.RECT { Left = gx, Top = top, Right = gx + 1, Bottom = top + height };
                Native.FillRect(dc, ref r, t.Brush(inActive && k == s.ActiveGuide ? strong : normal));
            }
        }

        static int Blend(int a, int b, double k)
        {
            int r = (int)((a & 0xFF) + ((b & 0xFF) - (a & 0xFF)) * k);
            int g = (int)(((a >> 8) & 0xFF) + (((b >> 8) & 0xFF) - ((a >> 8) & 0xFF)) * k);
            int bl = (int)(((a >> 16) & 0xFF) + (((b >> 16) & 0xFF) - ((a >> 16) & 0xFF)) * k);
            return r | (g << 8) | (bl << 16);
        }
    }
}
