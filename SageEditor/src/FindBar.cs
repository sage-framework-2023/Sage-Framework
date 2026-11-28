using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace SageEditor
{
    // Barra de pesquisa e substituição no canto superior direito da janela de código, no lugar
    // da caixa Localizar do VBE:
    //   > [ localizar   Aa ab .* ]  3 de 12  ↑ ↓ ≡ ×
    //     [ substituir        AB ]  → ⇉
    // Teclas (as do VBE são lidas do menu Editar: Localizar é Ctrl+L no VBE em português e
    // Ctrl+F no inglês; Substituir, Ctrl+H):
    //   Localizar           abre a barra com a seleção ou a palavra no cursor
    //   Substituir          abre com a linha de substituir
    //   F3 / Shift+F3       próxima / anterior do texto da barra (só anda; sem texto, nada)
    //   Ctrl+F3             leva a seleção ou a palavra no cursor para a barra, sem andar
    // Na barra: Enter e Shift+Enter (próxima e anterior; no campo de substituir, Enter
    // substitui), Ctrl+Shift+1 (substituir), Ctrl+Alt+Enter (substituir tudo), Tab (troca de
    // campo), Esc (fecha), Alt+C, Alt+W, Alt+R, Alt+P e Alt+L (maiúsculas, palavra inteira,
    // expressão regular, preservar maiúsculas na substituição e localizar na seleção). O menu
    // Editar > Localizar continua abrindo a caixa do VBE.
    //
    // A barra é filha da janela de código: anda e some com ela. A janela de código não tem
    // WS_CLIPCHILDREN, então o VBE pintaria o código por cima da barra: enquanto a barra está
    // aberta, a janela ganha o estilo (e o perde ao fechar).
    //
    // A pesquisa é no módulo da janela, linha a linha, pelo texto do CodeModule. A ocorrência
    // atual fica selecionada (a seleção do VBE); as outras, à vista, ganham um contorno,
    // desenhado depois de cada pintura do código. A posição na tela vem do cursor do VBE
    // (GetCaretPos), lido quando a janela de código tem o foco e nada selecionado, mais a
    // largura do caractere e a altura da linha. A substituição é feita pelo CodeModule
    // (ReplaceLine): o Ctrl+Z do VBE não a desfaz.
    static class FindBar
    {
        public static dynamic Vbe;
        static IntPtr vbeWindow;

        static Bar bar;
        static IntPtr host;              // a janela de código com a barra (Zero: fechada)
        static int hostStyle;            // o estilo original dela (sem WS_CLIPCHILDREN)
        static string term = "";         // o texto da barra (F3 com a barra fechada)
        static bool matchCase, wholeWord, useRegex, preserveCase, inSelection, badPattern;
        static int scopeStartLine, scopeStartCol, scopeEndLine, scopeEndCol; // localizar na seleção
        static readonly List<Hit> hits = new List<Hit>();
        static int current = -1;         // a ocorrência selecionada (-1: nenhuma)
        static string searched;          // o texto do módulo na última pesquisa
        static int originLine = 1, originCol = 1; // onde a pesquisa começa a cada letra digitada
        static int tick;
        static int pendingTop;           // a rolagem que a ocorrência pediu (refeita no Poll)
        static IntPtr creatingParent;

        struct Hit { public int Line, Col, Length; } // base 1

        const int WS_CLIPCHILDREN = 0x02000000;
        const int WM_DESTROY = 0x0002, WM_KEYDOWN = 0x0100, WM_VSCROLL = 0x0115, WM_HSCROLL = 0x0114, WM_MOUSEWHEEL = 0x020A,
            WM_SIZE = 0x0005, WM_WINDOWPOSCHANGED = 0x0047;
        const int VK_SHIFT = 0x10, VK_CONTROL = 0x11, VK_MENU = 0x12, VK_RETURN = 0x0D, VK_ESCAPE = 0x1B, VK_TAB = 0x09,
            VK_DELETE = 0x2E, VK_F1 = 0x70, VK_F3 = 0x72;
        const uint SWP_NOSIZE = 0x1, SWP_NOACTIVATE = 0x10, SWP_SHOWWINDOW = 0x40;
        const uint RDW_INVALIDATE = 0x1, RDW_UPDATENOW = 0x100, RDW_ALLCHILDREN = 0x80, RDW_ERASE = 0x4;
        const int SB_CTL = 2, SIF_POS = 0x4;

        [StructLayout(LayoutKind.Sequential)] struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] struct SCROLLINFO { public int cbSize, fMask, nMin, nMax, nPage, nPos, nTrackPos; }
        [DllImport("user32.dll")] static extern short GetKeyState(int vk);
        [DllImport("user32.dll")] static extern IntPtr GetFocus();
        [DllImport("user32.dll")] static extern IntPtr SetFocus(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool GetCaretPos(out POINT p);
        [DllImport("user32.dll")] static extern IntPtr SetParent(IntPtr child, IntPtr parent);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hwnd, int cmd);
        [DllImport("user32.dll")] static extern int SetWindowLong(IntPtr hwnd, int index, int value);
        [DllImport("user32.dll")] static extern IntPtr GetDCEx(IntPtr hwnd, IntPtr clip, uint flags);
        [DllImport("user32.dll")] static extern bool GetScrollInfo(IntPtr hwnd, int bar, ref SCROLLINFO info);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, string lParam);
        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        [DllImport("gdi32.dll")] static extern IntPtr GetStockObject(int index);
        [DllImport("gdi32.dll")] static extern bool Rectangle(IntPtr dc, int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")] static extern IntPtr CreatePen(int style, int width, int color);
        [DllImport("gdi32.dll")] static extern int IntersectClipRect(IntPtr dc, int left, int top, int right, int bottom);
        const uint DCX_CACHE = 0x2, DCX_CLIPCHILDREN = 0x8;
        const int NULL_BRUSH = 5, EM_SETCUEBANNER = 0x1501;
        static readonly IntPtr HWND_TOP = IntPtr.Zero;

        public static bool IsOpen { get { return host != IntPtr.Zero && bar != null; } }

        // ------------------------------------------------------------------
        // Atalhos do VBE (menu Editar)
        // ------------------------------------------------------------------

        sealed class Shortcut
        {
            public int Key; public bool Ctrl, Shift, Alt;
            public string Text;
            public bool Matches(int vk) { return vk == Key && Ctrl == IsDown(VK_CONTROL) && Shift == IsDown(VK_SHIFT) && Alt == IsDown(VK_MENU); }
        }

        static Shortcut findKey, nextKey, prevKey, replaceKey;
        const int EditMenuId = 30003, FindId = 141, FindNextId = 570, FindPreviousId = 143, ReplaceId = 313;

        public static string FindShortcutText { get { return findKey != null ? findKey.Text : ""; } }
        static string KeyText(Shortcut s) { return s != null ? s.Text : ""; }

        static void ReadShortcuts()
        {
            StringBuilder seen = new StringBuilder();
            try
            {
                dynamic menu = Vbe.CommandBars.FindControl(Type.Missing, EditMenuId);
                if (menu != null)
                    foreach (dynamic c in menu.Controls)
                    {
                        int id;
                        string text;
                        try { id = c.Id; text = c.ShortcutText; } catch (Exception) { continue; }
                        seen.Append(id).Append('=').Append(text).Append(' ');
                        Shortcut s = Parse(text);
                        if (s == null) continue;
                        if (id == FindId) findKey = s;
                        else if (id == FindNextId) nextKey = s;
                        else if (id == ReplaceId) replaceKey = s;
                        else if (id == FindPreviousId || (s.Key == VK_F3 && s.Shift && !s.Ctrl && !s.Alt)) prevKey = s;
                    }
            }
            catch (Exception ex) { Log.Error(ex); }
            if (findKey == null) findKey = Parse(Strings.Language == "pt" ? "Ctrl+L" : "Ctrl+F");
            if (nextKey == null) nextKey = Parse("F3");
            if (prevKey == null) prevKey = Parse("Shift+F3");
            if (replaceKey == null) replaceKey = Parse("Ctrl+H");
            Log.Info("Localizar: " + findKey.Text + ", próxima: " + nextKey.Text + ", anterior: " + prevKey.Text +
                ", substituir: " + replaceKey.Text + " (menu Editar: " + seen.ToString().Trim() + ")");
        }

        // "Ctrl+L", "F3", "Shift+F3"
        static Shortcut Parse(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            Shortcut s = new Shortcut { Text = text };
            string[] parts = text.Split('+');
            for (int i = 0; i < parts.Length - 1; i++)
            {
                string p = parts[i].Trim().ToLowerInvariant();
                if (p == "ctrl" || p == "control") s.Ctrl = true;
                else if (p == "shift" || p.StartsWith("mai")) s.Shift = true;
                else if (p == "alt") s.Alt = true;
                else return null;
            }
            string key = parts[parts.Length - 1].Trim().ToUpperInvariant();
            int n;
            if (key.Length == 1 && ((key[0] >= 'A' && key[0] <= 'Z') || (key[0] >= '0' && key[0] <= '9'))) s.Key = key[0];
            else if (key.Length >= 2 && key[0] == 'F' && int.TryParse(key.Substring(1), out n) && n >= 1 && n <= 24) s.Key = VK_F1 + n - 1;
            else return null;
            return s;
        }

        // ------------------------------------------------------------------
        // Ciclo de vida (thread de interface do Excel)
        // ------------------------------------------------------------------

        const int WH_KEYBOARD = 2, HC_ACTION = 0;
        static readonly Native.HookProc keyboardProc = KeyboardProc;
        static IntPtr keyboardHook;
        static readonly Native.SubclassProc subclassProc = HostProc;
        static readonly UIntPtr SubclassId = (UIntPtr)0x5A7B;

        public static void Start(IntPtr vbe)
        {
            vbeWindow = vbe;
            ReadShortcuts();
            keyboardHook = Native.SetWindowsHookEx(WH_KEYBOARD, keyboardProc, IntPtr.Zero, Native.GetCurrentThreadId());
        }

        // O tema escolhido nas Configurações (o mesmo do Explorador e do Painel)
        static Theme CurrentTheme() { return Theme.Find(Settings.ColorTheme); }

        // O tema mudou (Configurações): a barra, os campos e as dicas nas cores novas, e os
        // contornos das ocorrências redesenhados
        public static void ApplyTheme()
        {
            if (bar == null) return;
            bar.ApplyTheme(CurrentTheme());
            if (IsOpen) Overscroll.InvalidateText(host);
        }

        public static void Shutdown()
        {
            Close();
            if (keyboardHook != IntPtr.Zero) { Native.UnhookWindowsHookEx(keyboardHook); keyboardHook = IntPtr.Zero; }
            if (bar != null) { bar.Dispose(); bar = null; }
        }

        // Verificação periódica: a barra acompanha a janela de código ativa e o texto do módulo
        public static void Poll()
        {
            if (!IsOpen) return;
            if (!Native.IsWindow(host)) { Detach(); return; }
            tick++;
            IntPtr active = ActiveHost();
            if (active != IntPtr.Zero && active != host && Native.IsWindowVisible(active))
            {
                IntPtr focused = bar.FocusedBox;
                inSelection = false; // a seleção era da outra janela
                Attach(active);
                Search(false);
                if (focused != IntPtr.Zero) SetFocus(focused);
            }
            Place();
            if (pendingTop > 0)
            {
                int want = pendingTop;
                pendingTop = 0;
                try { dynamic pane = Pane(); if ((int)pane.TopLine != want) pane.TopLine = want; } catch (Exception) { }
            }
            NoteCaret();
            if (tick % 6 == 0) { string text = ModuleText(); if (text != null && text != searched) Search(false); }
        }

        // A janela de código do CodePane ativo
        static IntPtr ActiveHost()
        {
            try
            {
                dynamic pane = Vbe.ActiveCodePane;
                if (pane == null) return IntPtr.Zero;
                IntPtr h = LineNumbers.HwndOfPane(pane);
                return h != IntPtr.Zero && LineNumbers.IsCodePane(h) ? h : IntPtr.Zero;
            }
            catch (Exception) { return IntPtr.Zero; }
        }

        static dynamic Pane()
        {
            return host != IntPtr.Zero ? LineNumbers.PaneOf(host) : null;
        }

        // ------------------------------------------------------------------
        // Teclado: hook da thread (as teclas do VBE são tratadas antes de chegar às janelas)
        // ------------------------------------------------------------------

        static bool IsDown(int vk) { return (GetKeyState(vk) & 0x8000) != 0; }

        static int swallowUp; // tecla cujo "soltar" também não vai para o VBE

        static IntPtr KeyboardProc(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code == HC_ACTION && Settings.FindBar)
                {
                    int vk = (int)wParam;
                    bool up = ((long)lParam & 0x80000000L) != 0;
                    if (up)
                    {
                        if (vk == swallowUp) { swallowUp = 0; return (IntPtr)1; }
                    }
                    else if (HandleKey(vk)) { swallowUp = vk; return (IntPtr)1; }
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return Native.CallNextHookEx(keyboardHook, code, wParam, lParam);
        }

        // true: tratada (o VBE não vê a tecla)
        static bool HandleKey(int vk)
        {
            IntPtr focus = GetFocus();
            bool inBar = bar != null && bar.IsHandleCreated && focus != IntPtr.Zero && (focus == bar.BoxHandle || focus == bar.ReplaceHandle);
            bool inCode = !inBar && LineNumbers.IsCodePane(focus);
            if (!inBar && !inCode) return false;
            bool ctrl = IsDown(VK_CONTROL), alt = IsDown(VK_MENU), shift = IsDown(VK_SHIFT);
            IntPtr window = inBar ? host : focus;

            if (findKey != null && findKey.Matches(vk)) { Open(window, !inBar, false, true, true); return true; }
            if (replaceKey != null && replaceKey.Matches(vk)) { Open(window, !inBar, true, true, true); return true; }
            if (vk == VK_F3 && ctrl && !alt && !shift) { TakeSelection(window); return true; }
            if (nextKey != null && nextKey.Matches(vk)) { Step(window, true); return true; }
            if (prevKey != null && prevKey.Matches(vk)) { Step(window, false); return true; }
            if (inCode)
            {
                if (vk == VK_ESCAPE && IsOpen && focus == host && !ctrl && !alt) Close();
                return false; // o Esc segue para o VBE (e para os vários cursores)
            }

            // Na barra: o VBE trataria estas como atalhos dele
            bool inReplace = focus == bar.ReplaceHandle;
            if (vk == VK_RETURN)
            {
                if (ctrl && alt) ReplaceAll();
                else if (inReplace && !ctrl && !alt) ReplaceOne();
                else Step(host, !shift);
                return true;
            }
            if (ctrl && shift && !alt && vk == '1') { ReplaceOne(); return true; }
            if (vk == VK_ESCAPE) { Close(); return true; }
            if (vk == VK_TAB) { bar.FocusOther(); return true; }
            if (alt && !ctrl)
            {
                switch (vk)
                {
                    case 'C': Toggle(ref matchCase); return true;
                    case 'W': Toggle(ref wholeWord); return true;
                    case 'R': Toggle(ref useRegex); return true;
                    case 'P': preserveCase = !preserveCase; bar.Invalidate(); return true;
                    case 'L': ToggleSelectionScope(); return true;
                }
                return false;
            }
            if (ctrl && !alt)
            {
                TextBox box = inReplace ? bar.ReplaceBox : bar.Box;
                switch (vk)
                {
                    case 'A': box.SelectAll(); return true;
                    case 'C': if (box.SelectionLength > 0) box.Copy(); return true;
                    case 'X': if (box.SelectionLength > 0) box.Cut(); return true;
                    case 'V': box.Paste(); return true;
                    case 'Z': box.Undo(); return true;
                }
                return false;
            }
            if (vk == VK_DELETE)
            {
                Native.SendMessage(focus, WM_KEYDOWN, (IntPtr)VK_DELETE, IntPtr.Zero);
                return true;
            }
            return false;
        }

        static void Toggle(ref bool option)
        {
            option = !option;
            bar.Invalidate();
            Search(true);
        }

        // ------------------------------------------------------------------
        // Abrir, fechar, posicionar
        // ------------------------------------------------------------------

        // Pelo menu Sage > Exibir > Localizar
        public static void ToggleFromMenu()
        {
            if (IsOpen) { Close(); return; }
            IntPtr h = ActiveHost();
            if (h != IntPtr.Zero) Open(h, false, false, true, true);
        }

        static void EnsureBar(IntPtr window)
        {
            if (bar != null) return;
            creatingParent = window; // a barra nasce dentro da janela (sem aparecer no canto do VBE)
            bar = new Bar();
            bar.Changed += delegate { term = bar.Box.Text; Search(true); };
        }

        // seed: preenche com a seleção ou a palavra no cursor (aberta a partir do código; com
        // várias linhas selecionadas, liga Localizar na seleção). replace: com a linha de
        // substituir. focus: o foco vai para a barra. select: já seleciona a primeira ocorrência.
        static void Open(IntPtr window, bool seed, bool replace, bool focus, bool select)
        {
            if (window == IntPtr.Zero || !LineNumbers.IsCodePane(window)) return;
            EnsureBar(window);
            if (host != window) { inSelection = false; Attach(window); }
            NoteSelectionOrigin();
            if (GetFocus() == window) Calibrate(); // o cursor do VBE à vista: a referência dos contornos
            string word = null;
            if (seed)
            {
                dynamic pane = Pane();
                int sl = 0, sc = 0, el = 0, ec = 0;
                try { pane.GetSelection(ref sl, ref sc, ref el, ref ec); } catch (Exception) { }
                if (sl != el && sl > 0) SetScope(sl, sc, el, ec);
                else word = Seed(pane);
            }
            if (word != null) bar.SetText(word);
            else if (bar.Box.Text != term) bar.SetText(term);
            term = bar.Box.Text;
            if (replace) bar.ShowReplace(true);
            Place();
            ShowWindow(bar.Handle, 5);
            if (focus)
            {
                if (replace && term.Length > 0) bar.FocusReplace();
                else bar.FocusBox();
            }
            Search(select);
        }

        // Ctrl+F3: a seleção ou a palavra no cursor vai para a barra, sem andar
        static void TakeSelection(IntPtr window)
        {
            if (window == IntPtr.Zero) return;
            dynamic pane = LineNumbers.PaneOf(window);
            if (pane == null) return;
            string word = Seed(pane);
            if (word == null) return;
            EnsureBar(window);
            term = word;
            bar.SetText(word);
            if (!IsOpen || host != window) Open(window, false, false, false, false);
            else Search(false);
            if (GetFocus() == window) Calibrate();
        }

        static void Attach(IntPtr window)
        {
            if (host != IntPtr.Zero && Native.IsWindow(host)) Detach();
            host = window;
            hostStyle = Native.GetWindowLong(host, Native.GWL_STYLE);
            SetWindowLong(host, Native.GWL_STYLE, hostStyle | WS_CLIPCHILDREN);
            Native.SetWindowSubclass(host, subclassProc, SubclassId, UIntPtr.Zero);
            bar.ApplyTheme(CurrentTheme());
            SetParent(bar.Handle, host);
            refValid = false;
        }

        // Tira a barra da janela (sem esquecer o texto)
        static void Detach()
        {
            IntPtr h = host;
            host = IntPtr.Zero;
            hits.Clear();
            current = -1;
            // Fora da janela de código (escondida, na janela do VBE): fechada a janela, a barra
            // seria destruída com ela
            if (bar != null && bar.IsHandleCreated) { bar.HideTip(); ShowWindow(bar.Handle, 0); SetParent(bar.Handle, vbeWindow); }
            if (h != IntPtr.Zero && Native.IsWindow(h))
            {
                Native.RemoveWindowSubclass(h, subclassProc, SubclassId);
                SetWindowLong(h, Native.GWL_STYLE, Native.GetWindowLong(h, Native.GWL_STYLE) & ~WS_CLIPCHILDREN | (hostStyle & WS_CLIPCHILDREN));
                Overscroll.InvalidateText(h); // apaga os contornos
            }
        }

        public static void Close()
        {
            if (!IsOpen) return;
            IntPtr h = host;
            bool focused = bar.FocusedBox != IntPtr.Zero;
            Detach();
            if (focused && Native.IsWindow(h)) SetFocus(h);
        }

        // No canto superior direito, logo abaixo das caixas de objeto e procedimento, à esquerda
        // da barra de rolagem vertical
        static void Place()
        {
            if (!IsOpen) return;
            Native.RECT c;
            Native.GetClientRect(host, out c);
            int top = LineNumbers.TextTopOf(host);
            if (top < 0) top = 32;
            int x = Math.Max(0, c.Right - 19 - bar.Gap - bar.Width);
            Rectangle now = bar.Bounds;
            if (now.X != x || now.Y != top || !Native.IsWindowVisible(bar.Handle))
                SetWindowPos(bar.Handle, HWND_TOP, x, top, 0, 0, SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }

        // A janela de código: depois de pintar, os contornos; depois de rolar, a barra (o VBE
        // rola os pixels da janela inteira)
        static IntPtr HostProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, UIntPtr id, UIntPtr data)
        {
            if (msg == WM_DESTROY)
            {
                // Antes das filhas serem destruídas: a barra sai da janela
                if (hwnd == host) Detach();
                Native.RemoveWindowSubclass(hwnd, subclassProc, SubclassId);
                return Native.DefSubclassProc(hwnd, msg, wParam, lParam);
            }
            IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
            try
            {
                if (hwnd != host || bar == null) return result;
                switch (msg)
                {
                    case Native.WM_PAINT:
                        DrawHits(hwnd);
                        break;
                    case WM_VSCROLL:
                    case WM_HSCROLL:
                    case WM_MOUSEWHEEL:
                        if (bar.IsHandleCreated) Native.RedrawWindow(bar.Handle, IntPtr.Zero, IntPtr.Zero, RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN | RDW_ERASE);
                        break;
                    case WM_SIZE:
                    case WM_WINDOWPOSCHANGED:
                        Place();
                        break;
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return result;
        }

        // ------------------------------------------------------------------
        // Pesquisa
        // ------------------------------------------------------------------

        static string ModuleText()
        {
            try
            {
                dynamic pane = Pane();
                if (pane == null) return null;
                dynamic module = pane.CodeModule;
                int total = module.CountOfLines;
                return total > 0 ? ((string)module.Lines(1, total) ?? "") : "";
            }
            catch (Exception) { return null; } // VBE ocupado
        }

        static string[] Lines(string text) { return text.Split(new string[] { "\r\n" }, StringSplitOptions.None); }

        // select: vai para a primeira ocorrência a partir da origem (ao digitar e ao abrir)
        static void Search(bool select)
        {
            if (!IsOpen) return;
            string text = ModuleText();
            if (text == null) return;
            searched = text;
            int before = hits.Count;
            hits.Clear();
            current = -1;
            badPattern = false;
            if (term.Length > 0)
            {
                Regex pattern = Pattern();
                string[] lines = Lines(text);
                if (pattern == null) badPattern = true;
                else
                    for (int l = 0; l < lines.Length && hits.Count < 20000; l++)
                        for (Match m = pattern.Match(lines[l]); m.Success; m = m.NextMatch())
                        {
                            if (m.Length == 0) { if (m.Index >= lines[l].Length) break; continue; }
                            Hit h = new Hit { Line = l + 1, Col = m.Index + 1, Length = m.Length };
                            if (InScope(h)) hits.Add(h);
                        }
            }
            dynamic pane = Pane();
            if (pane != null && hits.Count > 0)
            {
                int sl = 0, sc = 0, el = 0, ec = 0;
                try { pane.GetSelection(ref sl, ref sc, ref el, ref ec); } catch (Exception) { }
                if (select) current = FirstFrom(originLine, originCol);
                else current = IndexOf(sl, sc, el, ec);
                if (select && current >= 0) SelectHit(pane, current);
            }
            bar.SetCount(Count());
            if (before > 0 || hits.Count > 0) Overscroll.InvalidateText(host);
        }

        static Regex Pattern()
        {
            string p = useRegex ? term : Regex.Escape(term);
            if (wholeWord) p = @"(?<![\p{L}\p{N}_])(?:" + p + @")(?![\p{L}\p{N}_])";
            try { return new Regex(p, matchCase ? RegexOptions.CultureInvariant : RegexOptions.IgnoreCase | RegexOptions.CultureInvariant); }
            catch (ArgumentException) { return null; }
        }

        static string Count()
        {
            if (term.Length == 0) return "";
            if (badPattern || hits.Count == 0) return Strings.FindNoResults;
            return string.Format(Strings.FindCount, current >= 0 ? (current + 1).ToString() : "?", hits.Count);
        }

        static int FirstFrom(int line, int col)
        {
            for (int i = 0; i < hits.Count; i++)
                if (hits[i].Line > line || (hits[i].Line == line && hits[i].Col >= col)) return i;
            return hits.Count > 0 ? 0 : -1;
        }

        static int IndexOf(int sl, int sc, int el, int ec)
        {
            if (sl != el) return -1;
            for (int i = 0; i < hits.Count; i++)
                if (hits[i].Line == sl && hits[i].Col == Math.Min(sc, ec) && hits[i].Length == Math.Abs(ec - sc)) return i;
            return -1;
        }

        // F3, Shift+F3, Enter, as setas da barra: a próxima ou a anterior do texto da barra, a
        // partir da seleção atual. Sem texto, nada.
        static void Step(IntPtr window, bool forward)
        {
            if (term.Length == 0 || window == IntPtr.Zero) return;
            if (!IsOpen || host != window) Open(window, false, false, false, false);
            dynamic pane = Pane();
            if (pane == null) return;
            if (searched == null || searched != ModuleText()) Search(false);
            if (hits.Count == 0) return;
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            int start = Math.Min(sc, ec), end = Math.Max(sc, ec);
            int i = IndexOf(sl, sc, el, ec);
            if (i < 0)
            {
                // A partir do cursor: a primeira a partir dele (ou do fim da seleção), ou a última antes
                if (forward) i = sl == el && start == end ? FirstFrom(sl, start) : FirstFrom(el, sl == el ? end : ec);
                else
                {
                    i = hits.Count - 1;
                    for (int k = hits.Count - 1; k >= 0; k--)
                        if (hits[k].Line < sl || (hits[k].Line == sl && hits[k].Col < start)) { i = k; break; }
                }
            }
            else i = forward ? (i + 1) % hits.Count : (i - 1 + hits.Count) % hits.Count;
            current = i;
            SelectHit(pane, i);
            bar.SetCount(Count());
        }

        static void SelectHit(dynamic pane, int i)
        {
            Hit h = hits[i];
            current = i;
            try
            {
                // Fora da vista: a ocorrência fica no terço de cima (o VBE a deixaria na borda). O
                // VBE rola até a seleção depois, ao atualizar o cursor: a rolagem é refeita na
                // verificação periódica seguinte
                int top = pane.TopLine, visible = pane.CountOfVisibleLines;
                pendingTop = 0;
                if (h.Line < top || h.Line > top + visible - 2)
                {
                    // O VBE recusa um TopLine além do que põe a última linha embaixo
                    int last = Math.Max(1, (int)pane.CodeModule.CountOfLines - visible + 1);
                    pendingTop = Math.Max(1, Math.Min(last, h.Line - Math.Max(1, visible / 3)));
                    pane.TopLine = pendingTop;
                }
                pane.SetSelection(h.Line, h.Col, h.Line, h.Col + h.Length);
            }
            catch (Exception ex) { Log.Error(ex); }
            originLine = h.Line;
            originCol = h.Col;
            Overscroll.InvalidateText(host);
        }

        // A seleção ou a palavra no cursor (uma linha só); null: nada
        static string Seed(dynamic pane)
        {
            try
            {
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                if (sl != el) return null;
                string line = (string)pane.CodeModule.Lines(sl, 1) ?? "";
                int start = Math.Min(sc, ec), end = Math.Max(sc, ec);
                if (start == end)
                {
                    int a = Math.Max(0, Math.Min(start - 1, line.Length)), b = a;
                    while (a > 0 && IsWordChar(line[a - 1])) a--;
                    while (b < line.Length && IsWordChar(line[b])) b++;
                    if (b <= a) return null;
                    return line.Substring(a, b - a);
                }
                end = Math.Min(end, line.Length + 1);
                return end > start ? line.Substring(start - 1, end - start) : null;
            }
            catch (Exception) { return null; }
        }

        static void NoteSelectionOrigin()
        {
            try
            {
                dynamic pane = Pane();
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                originLine = sl;
                originCol = Math.Min(sc, ec);
            }
            catch (Exception) { }
        }

        static bool IsWordChar(char c) { return char.IsLetterOrDigit(c) || c == '_'; }

        // ------------------------------------------------------------------
        // Localizar na seleção
        // ------------------------------------------------------------------

        // Alt+L, o botão ≡: na seleção do código; sem seleção (ou com uma ocorrência selecionada
        // pela própria barra), no procedimento do cursor
        static void ToggleSelectionScope()
        {
            if (inSelection) { inSelection = false; bar.Invalidate(); Search(false); return; }
            dynamic pane = Pane();
            if (pane == null) return;
            try
            {
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                bool empty = sl == el && sc == ec;
                if (empty || IndexOf(sl, sc, el, ec) >= 0)
                {
                    dynamic module = pane.CodeModule;
                    int kind = 0;
                    string proc = module.ProcOfLine(sl, ref kind);
                    if (string.IsNullOrEmpty(proc)) return; // fora de procedimento: o módulo inteiro já é o escopo
                    int first = module.ProcStartLine(proc, kind);
                    int count = module.ProcCountLines(proc, kind);
                    SetScope(first, 1, first + count - 1, int.MaxValue);
                }
                else SetScope(sl, sc, el, ec);
            }
            catch (Exception ex) { Log.Error(ex); return; }
            originLine = scopeStartLine;
            originCol = scopeStartCol;
            Search(true);
        }

        static void SetScope(int sl, int sc, int el, int ec)
        {
            if (el > sl && ec == 1) { el--; ec = int.MaxValue; } // a seleção que termina no começo de uma linha não a inclui
            scopeStartLine = sl; scopeStartCol = sc; scopeEndLine = el; scopeEndCol = ec;
            inSelection = true;
            if (bar != null) bar.Invalidate();
        }

        static bool InScope(Hit h)
        {
            if (!inSelection) return true;
            if (h.Line < scopeStartLine || h.Line > scopeEndLine) return false;
            if (h.Line == scopeStartLine && h.Col < scopeStartCol) return false;
            if (h.Line == scopeEndLine && h.Col + h.Length > scopeEndCol) return false;
            return true;
        }

        // ------------------------------------------------------------------
        // Substituição (pelo CodeModule: o Ctrl+Z do VBE não a desfaz)
        // ------------------------------------------------------------------

        // O texto que entra no lugar de uma ocorrência: $1, $2... com expressão regular; com AB,
        // nas maiúsculas e minúsculas da ocorrência
        static string ReplacementFor(string line, Hit h)
        {
            string found = line.Substring(h.Col - 1, Math.Min(h.Length, line.Length - h.Col + 1));
            string with = bar.ReplaceBox.Text;
            if (useRegex)
            {
                Regex p = Pattern();
                Match m = p != null ? p.Match(line, h.Col - 1) : null;
                if (m != null && m.Success && m.Index == h.Col - 1)
                {
                    try { with = m.Result(with.Replace(@"\n", "\n").Replace(@"\t", "\t")); }
                    catch (Exception) { } // $ sem grupo: o texto como está
                }
            }
            return preserveCase ? PreserveCase(found, with) : with;
        }

        static string PreserveCase(string found, string with)
        {
            if (with.Length == 0) return with;
            bool hasLetter = false;
            foreach (char c in found) if (char.IsLetter(c)) { hasLetter = true; break; }
            if (!hasLetter) return with;
            if (found == found.ToUpperInvariant()) return with.ToUpperInvariant();
            if (found == found.ToLowerInvariant()) return with.ToLowerInvariant();
            if (char.IsUpper(found[0])) return char.ToUpperInvariant(with[0]) + with.Substring(1);
            return with;
        }

        // Ctrl+Shift+1, Enter no campo de substituir, o botão →: troca a ocorrência selecionada e
        // vai para a próxima (sem nenhuma selecionada, só seleciona a próxima)
        static void ReplaceOne()
        {
            if (!IsOpen || term.Length == 0) return;
            dynamic pane = Pane();
            if (pane == null) return;
            if (searched == null || searched != ModuleText()) Search(false);
            int sl = 0, sc = 0, el = 0, ec = 0;
            pane.GetSelection(ref sl, ref sc, ref el, ref ec);
            int i = IndexOf(sl, sc, el, ec);
            if (i < 0) { Step(host, true); return; }
            Hit h = hits[i];
            try
            {
                dynamic module = pane.CodeModule;
                string line = (string)module.Lines(h.Line, 1) ?? "";
                if (h.Col - 1 + h.Length > line.Length) return;
                string with = ReplacementFor(line, h);
                module.ReplaceLine(h.Line, line.Substring(0, h.Col - 1) + with + line.Substring(h.Col - 1 + h.Length));
                originLine = h.Line;
                originCol = h.Col + with.Length;
                if (inSelection && h.Line == scopeEndLine && scopeEndCol != int.MaxValue) scopeEndCol += with.Length - h.Length;
            }
            catch (Exception ex) { Log.Error(ex); return; }
            Search(true);
        }

        // Ctrl+Alt+Enter, o botão ⇉: todas as ocorrências (no escopo), uma linha por vez
        static void ReplaceAll()
        {
            if (!IsOpen || term.Length == 0) return;
            dynamic pane = Pane();
            if (pane == null) return;
            Search(false);
            if (hits.Count == 0) return;
            int replaced = 0;
            try
            {
                dynamic module = pane.CodeModule;
                string[] lines = Lines(searched);
                int k = 0;
                while (k < hits.Count)
                {
                    int lineNumber = hits[k].Line, first = k;
                    while (k < hits.Count && hits[k].Line == lineNumber) k++;
                    string line = lines[lineNumber - 1];
                    StringBuilder sb = new StringBuilder();
                    int pos = 0;
                    for (int j = first; j < k; j++)
                    {
                        Hit h = hits[j];
                        sb.Append(line, pos, h.Col - 1 - pos).Append(ReplacementFor(line, h));
                        pos = h.Col - 1 + h.Length;
                        replaced++;
                    }
                    sb.Append(line, pos, line.Length - pos);
                    string updated = sb.ToString();
                    if (updated != line) module.ReplaceLine(lineNumber, updated);
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            inSelection = false; // as posições do escopo mudaram
            Search(false);
            bar.SetCount(string.Format(Strings.FindReplaced, replaced));
        }

        // ------------------------------------------------------------------
        // Contornos das ocorrências à vista
        // ------------------------------------------------------------------

        // Um ponto conhecido: a linha e a coluna do cursor do VBE e onde ele estava na tela,
        // com a primeira linha visível e a rolagem horizontal daquele momento
        static bool refValid;
        static int refLine, refCol, refX, refY, refTop, refScroll;

        // Com a janela de código no foco e nada selecionado, o cursor do VBE está à vista
        static void NoteCaret()
        {
            if (GetFocus() != host) return;
            try
            {
                dynamic pane = Pane();
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                if (sl != el || sc != ec) return;
                SetReference(pane, sl, sc);
            }
            catch (Exception) { }
        }

        // Ao abrir pelo teclado (o foco está no código): com seleção, o VBE esconde o cursor;
        // ela é desfeita por um instante para medir
        static void Calibrate()
        {
            try
            {
                dynamic pane = Pane();
                int sl = 0, sc = 0, el = 0, ec = 0;
                pane.GetSelection(ref sl, ref sc, ref el, ref ec);
                if (sl == el && sc == ec) { SetReference(pane, sl, sc); return; }
                int top = pane.TopLine;
                pane.SetSelection(sl, sc, sl, sc);
                POINT p;
                GetCaretPos(out p); // a primeira leitura pode vir com a posição antiga
                SetReference(pane, sl, sc);
                pane.SetSelection(sl, sc, el, ec);
                pane.TopLine = top;
            }
            catch (Exception) { }
        }

        static void SetReference(dynamic pane, int line, int col)
        {
            POINT p;
            if (!GetCaretPos(out p)) return;
            refLine = line; refCol = col; refX = p.X; refY = p.Y;
            refTop = pane.TopLine;
            refScroll = HorizontalScroll();
            refValid = true;
        }

        // A posição da barra horizontal (em caracteres)
        static int HorizontalScroll()
        {
            foreach (IntPtr child in Children(host))
            {
                if (Native.ClassName(child) != "ScrollBar") continue;
                int style = Native.GetWindowLong(child, Native.GWL_STYLE);
                if ((style & 0x9) != 0) continue; // vertical ou o canto
                SCROLLINFO si = new SCROLLINFO { cbSize = Marshal.SizeOf(typeof(SCROLLINFO)), fMask = SIF_POS };
                if (GetScrollInfo(child, SB_CTL, ref si)) return si.nPos;
            }
            return 0;
        }

        static List<IntPtr> Children(IntPtr hwnd)
        {
            List<IntPtr> list = new List<IntPtr>();
            Native.EnumChildWindows(hwnd, delegate(IntPtr h, IntPtr l)
            {
                if (Native.GetParent(h) == hwnd) list.Add(h);
                return true;
            }, IntPtr.Zero);
            return list;
        }

        static void DrawHits(IntPtr hwnd)
        {
            if (!refValid || hits.Count == 0) return;
            int width = Syntax.CodeCharWidth, height = LineNumbers.LineHeightOf(hwnd);
            if (width <= 0 || height <= 0) return;
            dynamic pane = Pane();
            if (pane == null) return;
            int top = pane.TopLine, visible = pane.CountOfVisibleLines;
            int shift = (HorizontalScroll() - refScroll) * width;
            Native.RECT c;
            Native.GetClientRect(hwnd, out c);
            int textTop = LineNumbers.TextTopOf(hwnd);
            Theme t = ThemeEngine.Effective;
            int color = ToColorRef(t.IsDark ? Color.FromArgb(0xD1, 0x86, 0x16) : Color.FromArgb(0xE0, 0x8A, 0x00));
            IntPtr dc = GetDCEx(hwnd, IntPtr.Zero, DCX_CACHE | DCX_CLIPCHILDREN);
            IntPtr pen = CreatePen(0, 1, color);
            IntPtr oldPen = SelectObject(dc, pen), oldBrush = SelectObject(dc, GetStockObject(NULL_BRUSH));
            try
            {
                // Só a área do texto: nem as caixas de cima, nem as barras de rolagem
                IntersectClipRect(dc, 0, textTop < 0 ? 0 : textTop, c.Right - 19, c.Bottom - 19);
                for (int i = 0; i < hits.Count; i++)
                {
                    Hit h = hits[i];
                    if (i == current || h.Line < top || h.Line > top + visible) continue;
                    int x = refX + (h.Col - refCol) * width - shift;
                    int y = refY + (h.Line - refLine - (top - refTop)) * height;
                    Rectangle(dc, x - 1, y, x + h.Length * width + 1, y + height);
                }
            }
            finally
            {
                SelectObject(dc, oldPen);
                SelectObject(dc, oldBrush);
                Native.DeleteObject(pen);
                Native.ReleaseDC(hwnd, dc);
            }
        }

        static int ToColorRef(Color c) { return c.R | (c.G << 8) | (c.B << 16); }

        // ------------------------------------------------------------------
        // Ícones: a fonte Codicons (CC BY 4.0), embutida no DLL (recurso "codicon.ttf")
        // ------------------------------------------------------------------

        static System.Drawing.Text.PrivateFontCollection codicons;
        static bool codiconsTried;

        // null: a fonte não carregou (a barra usa símbolos de texto)
        static FontFamily Codicons()
        {
            if (codiconsTried) return codicons != null && codicons.Families.Length > 0 ? codicons.Families[0] : null;
            codiconsTried = true;
            try
            {
                using (System.IO.Stream s = typeof(FindBar).Assembly.GetManifestResourceStream("codicon.ttf"))
                {
                    if (s == null) return null;
                    byte[] data = new byte[s.Length];
                    int read = 0;
                    while (read < data.Length) { int n = s.Read(data, read, data.Length - read); if (n <= 0) break; read += n; }
                    // O GDI+ lê a fonte desta memória enquanto ela é usada: fica alocada até o Excel fechar
                    IntPtr memory = Marshal.AllocCoTaskMem(data.Length);
                    Marshal.Copy(data, 0, memory, data.Length);
                    codicons = new System.Drawing.Text.PrivateFontCollection();
                    codicons.AddMemoryFont(memory, data.Length);
                }
                return codicons.Families.Length > 0 ? codicons.Families[0] : null;
            }
            catch (Exception ex) { Log.Error(ex); codicons = null; return null; }
        }

        // ------------------------------------------------------------------
        // A barra
        // ------------------------------------------------------------------

        sealed class Bar : Control
        {
            public readonly TextBox Box = new TextBox(), ReplaceBox = new TextBox();
            public event EventHandler Changed;
            public bool ReplaceShown { get; private set; }
            Theme theme;
            string count = "";
            int hover = -1;
            float scale = 1f;
            bool settingText;
            IntPtr lastBox; // o campo que tinha o foco antes de um clique nos botões
            readonly ToolTip tip = new ToolTip();
            readonly Timer tipTimer = new Timer();
            string tipText; // a dica à vista (medida no Popup)
            readonly Font symbols = new Font("Segoe UI Symbol", 9f);

            // Botões
            const int BCase = 0, BWord = 1, BRegex = 2, BPrev = 3, BNext = 4, BSelection = 5, BClose = 6,
                BToggle = 7, BPreserve = 8, BReplace = 9, BReplaceAll = 10, ButtonCount = 11;
            readonly Rectangle[] buttons = new Rectangle[ButtonCount];
            Rectangle field, replaceField, countArea;

            public int Gap { get { return S(14); } }

            public Bar()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
                Font = SystemFonts.MessageBoxFont; // a fonte das janelas do VBE (Propriedades, Projeto)
                foreach (TextBox box in new TextBox[] { Box, ReplaceBox })
                {
                    TextBox b = box;
                    b.BorderStyle = BorderStyle.None;
                    b.Font = Font;
                    b.GotFocus += delegate { lastBox = b.Handle; Invalidate(); };
                    b.LostFocus += delegate { Invalidate(); };
                    b.HandleCreated += delegate { SendMessage(b.Handle, EM_SETCUEBANNER, (IntPtr)1, b == Box ? Strings.FindCue : Strings.ReplaceCue); };
                    Controls.Add(b);
                }
                Box.TextChanged += delegate { if (!settingText && Changed != null) Changed(this, EventArgs.Empty); };
                ReplaceBox.Visible = false;
                tip.ShowAlways = true;
                // As dicas nas cores do tema (o ToolTip padrão usa as do Windows)
                tip.OwnerDraw = true;
                tip.Draw += DrawTip;
                tip.Popup += delegate(object sender, PopupEventArgs e)
                {
                    Size text = TextRenderer.MeasureText(tipText ?? "", Font);
                    e.ToolTipSize = new Size(text.Width + S(12), text.Height + S(8));
                };
                tipTimer.Interval = 500;
                tipTimer.Tick += delegate { tipTimer.Stop(); ShowTip(); };
                CreateControl(); // sem WS_VISIBLE (CreateParams): fica escondida até o ShowWindow
                using (Graphics g = CreateGraphics()) scale = g.DpiX / 96f;
                Arrange();
            }

            protected override CreateParams CreateParams
            {
                get
                {
                    CreateParams cp = base.CreateParams;
                    cp.Style = Native.WS_CHILD | 0x04000000 /* WS_CLIPSIBLINGS */ | WS_CLIPCHILDREN;
                    cp.Parent = creatingParent != IntPtr.Zero ? creatingParent : vbeWindow;
                    return cp;
                }
            }

            public IntPtr BoxHandle { get { return Box.IsHandleCreated ? Box.Handle : IntPtr.Zero; } }
            public IntPtr ReplaceHandle { get { return ReplaceBox.IsHandleCreated && ReplaceShown ? ReplaceBox.Handle : IntPtr.Zero; } }

            // O campo com o foco (Zero: nenhum)
            public IntPtr FocusedBox
            {
                get
                {
                    IntPtr f = GetFocus();
                    return f != IntPtr.Zero && (f == BoxHandle || f == ReplaceHandle) ? f : IntPtr.Zero;
                }
            }

            public void FocusBox() { SetFocus(Box.Handle); Box.SelectAll(); }
            public void FocusReplace() { SetFocus(ReplaceBox.Handle); ReplaceBox.SelectAll(); }

            // Tab: o outro campo (com a linha de substituir aberta)
            public void FocusOther()
            {
                if (!ReplaceShown) return;
                if (GetFocus() == ReplaceBox.Handle) FocusBox(); else FocusReplace();
            }

            public void ShowReplace(bool show)
            {
                if (show == ReplaceShown) return;
                ReplaceShown = show;
                ReplaceBox.Visible = show;
                Arrange();
                Place();
                Invalidate();
                if (!show && GetFocus() == ReplaceBox.Handle) FocusBox();
            }

            public void SetText(string text)
            {
                settingText = true;
                try { Box.Text = text; Box.SelectAll(); }
                finally { settingText = false; }
            }

            public void SetCount(string text)
            {
                count = text;
                Invalidate();
            }

            public void ApplyTheme(Theme t)
            {
                theme = t;
                BackColor = t.Sidebar;
                foreach (TextBox b in new TextBox[] { Box, ReplaceBox })
                {
                    b.BackColor = t.Input;
                    b.ForeColor = t.Foreground;
                }
                Invalidate();
            }

            int S(int v) { return (int)Math.Round(v * scale); }

            void Arrange()
            {
                int pad = S(4), fieldHeight = S(22), fieldWidth = S(240), button = S(20), small = S(18);
                Rectangle toggle = new Rectangle(S(3), pad, S(14), 0);
                field = new Rectangle(toggle.Right + S(3), pad, fieldWidth, fieldHeight);
                replaceField = new Rectangle(field.X, field.Bottom + S(3), fieldWidth, fieldHeight);
                int height = (ReplaceShown ? replaceField.Bottom : field.Bottom) + pad;
                toggle.Height = height - 2 * pad;
                buttons[BToggle] = toggle;

                // Aa, ab, .* dentro do campo, à direita; AB dentro do campo de substituir
                int bx = field.Right - 3 * small - S(2);
                buttons[BCase] = new Rectangle(bx, field.Top + (fieldHeight - small) / 2, small, small);
                buttons[BWord] = new Rectangle(bx + small, buttons[BCase].Top, small, small);
                buttons[BRegex] = new Rectangle(bx + 2 * small, buttons[BCase].Top, small, small);
                buttons[BPreserve] = new Rectangle(replaceField.Right - small - S(2), replaceField.Top + (fieldHeight - small) / 2, small, small);
                int textHeight = Box.PreferredHeight;
                Box.SetBounds(field.Left + S(6), field.Top + (fieldHeight - textHeight) / 2 + 1, buttons[BCase].Left - field.Left - S(8), textHeight);
                ReplaceBox.SetBounds(replaceField.Left + S(6), replaceField.Top + (fieldHeight - textHeight) / 2 + 1, buttons[BPreserve].Left - replaceField.Left - S(8), textHeight);

                // Larga o bastante para "Sem resultados" e "9999 de 9999"
                int countWidth = Math.Max(TextRenderer.MeasureText(Strings.FindNoResults ?? "", Font).Width,
                    TextRenderer.MeasureText(string.Format(Strings.FindCount ?? "{0}/{1}", 9999, 9999), Font).Width) + S(6);
                countArea = new Rectangle(field.Right + S(6), field.Top, countWidth, fieldHeight);
                int ax = countArea.Right;
                foreach (int b in new int[] { BPrev, BNext, BSelection, BClose })
                {
                    buttons[b] = new Rectangle(ax, field.Top + (fieldHeight - button) / 2, button, button);
                    ax += button + S(1);
                }
                int rx = field.Right + S(6);
                foreach (int b in new int[] { BReplace, BReplaceAll })
                {
                    buttons[b] = new Rectangle(rx, replaceField.Top + (fieldHeight - button) / 2, button, button);
                    rx += button + S(1);
                }
                Size = new Size(ax + S(3), height);
            }

            bool IsShown(int b)
            {
                return ReplaceShown || (b != BPreserve && b != BReplace && b != BReplaceAll);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Theme t = theme ?? CurrentTheme();
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                // No estilo das janelas do VBE (Propriedades, Projeto): fundo dos painéis, borda
                // reta em volta, campos retos com borda cinza, sem anel de foco colorido
                using (SolidBrush back = new SolidBrush(t.Sidebar)) g.FillRectangle(back, ClientRectangle);
                Color line = FieldBorder(t);
                using (Pen border = new Pen(t.Border)) g.DrawRectangle(border, 0, 0, Width - 1, Height - 1);
                Color red = Color.FromArgb(0xF1, 0x4C, 0x4C);
                DrawField(g, t, field, badPattern ? red : line);
                if (ReplaceShown) DrawField(g, t, replaceField, line);

                bool none = hits.Count == 0;
                for (int i = 0; i < ButtonCount; i++)
                {
                    if (!IsShown(i)) continue;
                    Rectangle r = buttons[i];
                    bool on = (i == BCase && matchCase) || (i == BWord && wholeWord) || (i == BRegex && useRegex) ||
                              (i == BPreserve && preserveCase) || (i == BSelection && inSelection);
                    // Marcado como os botões das barras de ferramentas do VBE: fundo de realce e borda
                    if (on || i == hover)
                        using (SolidBrush b = new SolidBrush(t.Hover)) g.FillRectangle(b, r);
                    if (on)
                        using (Pen p = new Pen(line)) g.DrawRectangle(p, r.X, r.Y, r.Width - 1, r.Height - 1);
                    bool disabled = ((i == BPrev || i == BNext || i == BReplace || i == BReplaceAll) && none);
                    DrawButton(g, i, r, disabled ? t.Muted : t.Foreground);
                }
                Color countColor = count == Strings.FindNoResults ? red : t.Foreground;
                TextRenderer.DrawText(g, count, Font, countArea, countColor,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }

            // A borda dos campos: entre a borda dos painéis e o texto (bem visível, como a das
            // caixas da janela Propriedades)
            static Color FieldBorder(Theme t)
            {
                Color a = t.Border, b = t.Muted;
                return Color.FromArgb((a.R * 3 + b.R * 2) / 5, (a.G * 3 + b.G * 2) / 5, (a.B * 3 + b.B * 2) / 5);
            }

            void DrawField(Graphics g, Theme t, Rectangle r, Color border)
            {
                using (SolidBrush input = new SolidBrush(t.Input)) g.FillRectangle(input, r);
                using (Pen p = new Pen(border)) g.DrawRectangle(p, r.X, r.Y, r.Width - 1, r.Height - 1);
            }

            void DrawButton(Graphics g, int i, Rectangle r, Color fore)
            {
                // Os Codicons (a fonte embutida); sem ela, os símbolos de texto abaixo
                int code = IconCode(i);
                Font icons = IconFont();
                if (code != 0 && icons != null)
                {
                    using (SolidBrush b = new SolidBrush(fore))
                    using (StringFormat f = new StringFormat(StringFormat.GenericTypographic))
                    {
                        f.Alignment = StringAlignment.Center;
                        f.LineAlignment = StringAlignment.Center;
                        System.Drawing.Text.TextRenderingHint hint = g.TextRenderingHint;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.DrawString(((char)code).ToString(), icons, b, new RectangleF(r.X, r.Y + 0.5f, r.Width, r.Height), f);
                        g.TextRenderingHint = hint;
                    }
                    return;
                }
                const TextFormatFlags center = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                    TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
                switch (i)
                {
                    case BToggle:
                    {
                        // Chevron: › fechado, ⌄ aberto
                        int cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2, d = S(4);
                        using (Pen p = new Pen(fore, Math.Max(1f, scale * 1.2f)))
                            if (ReplaceShown) g.DrawLines(p, new Point[] { new Point(cx - d, cy - d / 2), new Point(cx, cy + d / 2), new Point(cx + d, cy - d / 2) });
                            else g.DrawLines(p, new Point[] { new Point(cx - d / 2, cy - d), new Point(cx + d / 2, cy), new Point(cx - d / 2, cy + d) });
                        return;
                    }
                    case BWord:
                        using (Font f = new Font(Font, FontStyle.Underline)) TextRenderer.DrawText(g, "ab", f, r, fore, center);
                        return;
                    case BCase: TextRenderer.DrawText(g, "Aa", Font, r, fore, center); return;
                    case BRegex: TextRenderer.DrawText(g, ".*", Font, r, fore, center); return;
                    case BPreserve: TextRenderer.DrawText(g, "AB", Font, r, fore, center); return;
                    case BPrev: TextRenderer.DrawText(g, "↑", Font, r, fore, center); return;
                    case BNext: TextRenderer.DrawText(g, "↓", Font, r, fore, center); return;
                    case BSelection: TextRenderer.DrawText(g, "≡", Font, r, fore, center); return;
                    case BClose: TextRenderer.DrawText(g, "✕", symbols, r, fore, center); return;
                    case BReplace: TextRenderer.DrawText(g, "→", symbols, r, fore, center); return;
                    case BReplaceAll: TextRenderer.DrawText(g, "⇉", symbols, r, fore, center); return;
                }
            }

            // O ícone de cada botão na fonte Codicons (0: sem ícone)
            int IconCode(int i)
            {
                switch (i)
                {
                    case BCase: return 0xEAB1;        // case-sensitive
                    case BWord: return 0xEB7E;        // whole-word
                    case BRegex: return 0xEB38;       // regex
                    case BPreserve: return 0xEB2E;    // preserve-case
                    case BPrev: return 0xEAA1;        // arrow-up
                    case BNext: return 0xEA9A;        // arrow-down
                    case BSelection: return 0xEB85;   // selection
                    case BClose: return 0xEA76;       // close
                    case BToggle: return ReplaceShown ? 0xEAB4 : 0xEAB6; // chevron-down, chevron-right
                    case BReplace: return 0xEB3D;     // replace
                    case BReplaceAll: return 0xEB3C;  // replace-all
                }
                return 0;
            }

            // A fonte dos ícones, no tamanho da barra (16 px a 100%)
            Font iconFont;
            Font IconFont()
            {
                if (iconFont == null)
                {
                    FontFamily family = Codicons();
                    if (family != null) iconFont = new Font(family, S(16), FontStyle.Regular, GraphicsUnit.Pixel);
                }
                return iconFont;
            }

            int HitTest(Point p)
            {
                for (int i = 0; i < ButtonCount; i++) if (IsShown(i) && buttons[i].Contains(p)) return i;
                return -1;
            }

            // ------------------------------------------------------------------
            // Dicas: o que cada botão faz, ao parar o mouse em cima
            // ------------------------------------------------------------------

            string TipFor(int i)
            {
                switch (i)
                {
                    case BCase: return Strings.FindTipCase;
                    case BWord: return Strings.FindTipWord;
                    case BRegex: return Strings.FindTipRegex;
                    case BPrev: return string.Format(Strings.FindTipPrevious, KeyText(prevKey));
                    case BNext: return string.Format(Strings.FindTipNext, KeyText(nextKey));
                    case BSelection: return Strings.FindTipSelection;
                    case BClose: return Strings.FindTipClose;
                    case BToggle: return string.Format(Strings.FindTipToggle, KeyText(replaceKey));
                    case BPreserve: return Strings.FindTipPreserve;
                    case BReplace: return Strings.FindTipReplace;
                    case BReplaceAll: return Strings.FindTipReplaceAll;
                }
                return null;
            }

            void DrawTip(object sender, DrawToolTipEventArgs e)
            {
                Theme t = theme ?? CurrentTheme();
                using (SolidBrush back = new SolidBrush(t.Sidebar)) e.Graphics.FillRectangle(back, e.Bounds);
                using (Pen border = new Pen(FieldBorder(t))) e.Graphics.DrawRectangle(border, 0, 0, e.Bounds.Width - 1, e.Bounds.Height - 1);
                Rectangle r = new Rectangle(e.Bounds.X + S(6), e.Bounds.Y + S(4), e.Bounds.Width - S(12), e.Bounds.Height - S(8));
                TextRenderer.DrawText(e.Graphics, e.ToolTipText, Font, r, t.Foreground, TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.NoPrefix);
            }

            void ShowTip()
            {
                if (hover < 0 || !IsHandleCreated) return;
                string text = TipFor(hover);
                if (string.IsNullOrEmpty(text)) return;
                Rectangle r = buttons[hover];
                tipText = text;
                tip.Show(text, this, r.Left, r.Bottom + S(6), 6000);
            }

            public void HideTip()
            {
                tipTimer.Stop();
                if (IsHandleCreated) tip.Hide(this);
            }

            protected override void OnMouseMove(MouseEventArgs e)
            {
                int h = HitTest(e.Location);
                if (h != hover)
                {
                    hover = h;
                    HideTip();
                    if (h >= 0) tipTimer.Start();
                    Invalidate();
                }
                base.OnMouseMove(e);
            }

            protected override void OnMouseLeave(EventArgs e)
            {
                HideTip();
                if (hover != -1) { hover = -1; Invalidate(); }
                base.OnMouseLeave(e);
            }

            protected override void OnMouseDown(MouseEventArgs e)
            {
                base.OnMouseDown(e);
                if (e.Button != MouseButtons.Left) return;
                HideTip();
                try
                {
                    switch (HitTest(e.Location))
                    {
                        case BCase: Toggle(ref matchCase); break;
                        case BWord: Toggle(ref wholeWord); break;
                        case BRegex: Toggle(ref useRegex); break;
                        case BPreserve: preserveCase = !preserveCase; Invalidate(); break;
                        case BPrev: Step(host, false); break;
                        case BNext: Step(host, true); break;
                        case BSelection: ToggleSelectionScope(); break;
                        case BToggle: ShowReplace(!ReplaceShown); if (ReplaceShown) { FocusReplace(); return; } break;
                        case BReplace: ReplaceOne(); break;
                        case BReplaceAll: ReplaceAll(); break;
                        case BClose: Close(); return;
                        default:
                            if (field.Contains(e.Location)) { FocusBox(); return; }
                            if (ReplaceShown && replaceField.Contains(e.Location)) { FocusReplace(); return; }
                            return;
                    }
                    // O foco volta ao campo onde estava
                    if (IsOpen) SetFocus(lastBox != IntPtr.Zero && (lastBox == BoxHandle || lastBox == ReplaceHandle) ? lastBox : Box.Handle);
                }
                catch (Exception ex) { Log.Error(ex); }
            }

            protected override void OnHandleCreated(EventArgs e)
            {
                base.OnHandleCreated(e);
                if (theme == null) ApplyTheme(CurrentTheme());
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing) { tip.Dispose(); tipTimer.Dispose(); symbols.Dispose(); if (iconFont != null) iconFont.Dispose(); }
                base.Dispose(disposing);
            }
        }
    }
}
