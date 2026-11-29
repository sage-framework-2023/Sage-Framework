using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace SageEditor
{
    // Desenhos próprios para o que o user32 pinta com cores internas (sem passar
    // pelo GetSysColor desviado): bordas 3D, abas das Propriedades e os botões de
    // modo de exibição do editor.
    static class Painters
    {
        // --- DrawEdge / DrawFrameControl (bordas 3D e botões de legenda) ---

        [UnmanagedFunctionPointer(CallingConvention.Winapi)]
        delegate bool EdgeProc(IntPtr hdc, IntPtr rect, uint a, uint b);

        static EdgeProc origEdge, origFrame;
        static readonly EdgeProc hookEdge = HookDrawEdge;
        static readonly EdgeProc hookFrame = HookDrawFrameControl;

        public static void HookEdges(IntPtr user32, System.Collections.Generic.Dictionary<string, IntPtr> hooks)
        {
            origEdge = (EdgeProc)Marshal.GetDelegateForFunctionPointer(Native.GetProcAddress(user32, "DrawEdge"), typeof(EdgeProc));
            origFrame = (EdgeProc)Marshal.GetDelegateForFunctionPointer(Native.GetProcAddress(user32, "DrawFrameControl"), typeof(EdgeProc));
            hooks["DrawEdge"] = Marshal.GetFunctionPointerForDelegate(hookEdge);
            hooks["DrawFrameControl"] = Marshal.GetFunctionPointerForDelegate(hookFrame);
        }

        const uint BF_LEFT = 0x1, BF_TOP = 0x2, BF_RIGHT = 0x4, BF_BOTTOM = 0x8, BF_DIAGONAL = 0x10,
            BF_MIDDLE = 0x800, BF_ADJUST = 0x2000;

        // Borda lisa de 1 px por nível (externo/interno), na cor de borda do tema
        static bool HookDrawEdge(IntPtr hdc, IntPtr rectPtr, uint edge, uint flags)
        {
            Theme t = ThemeEngine.DarkPainting;
            if (t == null || (flags & BF_DIAGONAL) != 0) return origEdge(hdc, rectPtr, edge, flags);

            Native.RECT r = (Native.RECT)Marshal.PtrToStructure(rectPtr, typeof(Native.RECT));
            int levels = ((edge & 0x3) != 0 ? 1 : 0) + ((edge & 0xC) != 0 ? 1 : 0);
            IntPtr line = t.Brush(t.FrameBorder);
            for (int i = 0; i < levels; i++)
            {
                if ((flags & BF_LEFT) != 0) { Fill(hdc, r.Left, r.Top, r.Left + 1, r.Bottom, line); r.Left++; }
                if ((flags & BF_TOP) != 0) { Fill(hdc, r.Left, r.Top, r.Right, r.Top + 1, line); r.Top++; }
                if ((flags & BF_RIGHT) != 0) { Fill(hdc, r.Right - 1, r.Top, r.Right, r.Bottom, line); r.Right--; }
                if ((flags & BF_BOTTOM) != 0) { Fill(hdc, r.Left, r.Bottom - 1, r.Right, r.Bottom, line); r.Bottom--; }
            }
            if ((flags & BF_MIDDLE) != 0) Fill(hdc, r.Left, r.Top, r.Right, r.Bottom, t.Brush(t.Face));
            if ((flags & BF_ADJUST) != 0) Marshal.StructureToPtr(r, rectPtr, false);
            return true;
        }

        const uint DFC_CAPTION = 1, DFCS_PUSHED = 0x200, DFCS_INACTIVE = 0x100;

        // Botões de legenda (fechar, minimizar, maximizar, restaurar) das janelas encaixadas
        static bool HookDrawFrameControl(IntPtr hdc, IntPtr rectPtr, uint type, uint state)
        {
            Theme t = ThemeEngine.DarkPainting;
            if (t == null || type != DFC_CAPTION) return origFrame(hdc, rectPtr, type, state);

            Native.RECT r = (Native.RECT)Marshal.PtrToStructure(rectPtr, typeof(Native.RECT));
            bool pushed = (state & DFCS_PUSHED) != 0;
            Fill(hdc, r.Left, r.Top, r.Right, r.Bottom, t.Brush(pushed ? t.FrameBorder : t.Face));

            using (Graphics g = Graphics.FromHdc(hdc))
            using (Pen pen = new Pen((state & DFCS_INACTIVE) != 0 ? t.Muted : t.Foreground, 1))
            {
                int w = r.Right - r.Left, h = r.Bottom - r.Top, s = Math.Max(4, Math.Min(w, h) / 2 - 1);
                int x = r.Left + (w - s) / 2, y = r.Top + (h - s) / 2;
                switch (state & 0xFF)
                {
                    case 0: // fechar
                        g.DrawLine(pen, x, y, x + s, y + s);
                        g.DrawLine(pen, x + s, y, x, y + s);
                        break;
                    case 1: // minimizar
                        g.DrawLine(pen, x, y + s, x + s, y + s);
                        break;
                    case 2: // maximizar
                        g.DrawRectangle(pen, x, y, s, s);
                        break;
                    case 3: // restaurar
                        g.DrawRectangle(pen, x, y + 2, s - 2, s - 2);
                        g.DrawLine(pen, x + 2, y, x + s, y);
                        g.DrawLine(pen, x + s, y, x + s, y + s - 2);
                        break;
                    default:
                        return origFrame(hdc, rectPtr, type, state);
                }
            }
            return true;
        }

        static void Fill(IntPtr hdc, int left, int top, int right, int bottom, IntPtr brush)
        {
            Native.RECT r = new Native.RECT { Left = left, Top = top, Right = right, Bottom = bottom };
            Native.FillRect(hdc, ref r, brush);
        }

        const int WS_BORDER = 0x00800000;
        const int WS_EX_CLIENTEDGE = 0x00000200, WS_EX_STATICEDGE = 0x00020000, WS_EX_WINDOWEDGE = 0x00000100;

        // Borda de janelas filhas (WS_BORDER / WS_EX_CLIENTEDGE...), repintada na cor do tema
        public static void PaintBorder(IntPtr hwnd, Theme t)
        {
            int style = Native.GetWindowLong(hwnd, Native.GWL_STYLE);
            if ((style & Native.WS_CHILD) == 0) return;
            int ex = Native.GetWindowLong(hwnd, Native.GWL_EXSTYLE);

            int width = 0;
            if ((ex & WS_EX_CLIENTEDGE) != 0) width += 2;
            if ((ex & WS_EX_STATICEDGE) != 0) width += 1;
            if ((ex & WS_EX_WINDOWEDGE) != 0) width += 2;
            if ((style & WS_BORDER) != 0) width += 1;
            if (width == 0) return;

            Native.RECT r;
            Native.GetWindowRect(hwnd, out r);
            Native.RECT box = new Native.RECT { Left = 0, Top = 0, Right = r.Right - r.Left, Bottom = r.Bottom - r.Top };
            IntPtr dc = Native.GetWindowDC(hwnd);
            try
            {
                IntPtr outer = t.Brush(t.FrameBorder), inner = t.Brush(t.Face);
                for (int i = 0; i < width; i++)
                {
                    Native.FrameRect(dc, ref box, i == 0 ? outer : inner);
                    box.Left++; box.Top++; box.Right--; box.Bottom--;
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // Abas (SysTabControl32) no estilo do VS Code: fundo liso, aba ativa com texto
        // claro e sublinhado na cor de destaque.
        public static void PaintTabs(IntPtr hwnd, Theme t)
        {
            Native.PAINTSTRUCT ps;
            IntPtr hdc = Native.BeginPaint(hwnd, out ps);
            try
            {
                Native.RECT client;
                Native.GetClientRect(hwnd, out client);
                using (Graphics g = Graphics.FromHdc(hdc))
                {
                    Color face = FromRef(t.Face), window = FromRef(t.Window);
                    Color text = t.Foreground, muted = t.Muted;
                    g.Clear(face);

                    IntPtr hfont = Native.SendMessage(hwnd, Native.WM_GETFONT, IntPtr.Zero, IntPtr.Zero);
                    Font font = hfont != IntPtr.Zero ? Font.FromHfont(hfont) : SystemFonts.MessageBoxFont;
                    try
                    {
                        int count = (int)Native.SendMessage(hwnd, Native.TCM_GETITEMCOUNT, IntPtr.Zero, IntPtr.Zero);
                        int selected = (int)Native.SendMessage(hwnd, Native.TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero);
                        int bottom = 0;
                        for (int i = 0; i < count; i++)
                        {
                            Native.RECT ir;
                            Native.SendMessage(hwnd, Native.TCM_GETITEMRECT, (IntPtr)i, out ir);
                            Rectangle rect = Rectangle.FromLTRB(ir.Left, ir.Top, ir.Right, ir.Bottom);
                            bottom = Math.Max(bottom, rect.Bottom);
                            bool on = i == selected;
                            if (on)
                            {
                                using (SolidBrush b = new SolidBrush(window)) g.FillRectangle(b, rect);
                                using (SolidBrush b = new SolidBrush(t.Accent)) g.FillRectangle(b, rect.Left, rect.Bottom - 2, rect.Width, 2);
                            }
                            TextRenderer.DrawText(g, ItemText(hwnd, i), font, rect, on ? text : muted,
                                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
                        }
                        // área abaixo das abas (onde fica a lista de propriedades)
                        using (SolidBrush b = new SolidBrush(window))
                            g.FillRectangle(b, 0, bottom, client.Right, client.Bottom - bottom);
                        using (Pen p = new Pen(FromRef(t.FrameBorder)))
                            g.DrawLine(p, 0, bottom, client.Right, bottom);
                    }
                    finally
                    {
                        if (hfont != IntPtr.Zero) font.Dispose();
                    }
                }
            }
            finally { Native.EndPaint(hwnd, ref ps); }
        }

        static string ItemText(IntPtr hwnd, int index)
        {
            IntPtr buffer = Marshal.AllocHGlobal(512);
            try
            {
                Native.TCITEM item = new Native.TCITEM();
                item.mask = Native.TCIF_TEXT;
                item.pszText = buffer;
                item.cchTextMax = 255;
                Native.SendMessage(hwnd, Native.TCM_GETITEMW, (IntPtr)index, ref item);
                return (Marshal.PtrToStringUni(buffer) ?? "").Replace("&", "");
            }
            finally { Marshal.FreeHGlobal(buffer); }
        }

        // Depois do desenho original, troca as cores clássicas (branco, cinzas, preto)
        // pelas do tema. Usado em controles pequenos com bitmaps (ObtbarWndClass).
        public static void Recolor(IntPtr hwnd, Theme t)
        {
            Native.RECT r;
            Native.GetClientRect(hwnd, out r);
            int w = r.Right, h = r.Bottom;
            if (w <= 0 || h <= 0 || w * h > 40000) return;

            IntPtr dc = Native.GetDC(hwnd);
            try
            {
                using (Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        IntPtr mem = g.GetHdc();
                        Native.BitBlt(mem, 0, 0, w, h, dc, 0, 0, Native.SRCCOPY);
                        g.ReleaseHdc(mem);
                    }

                    int face = Argb(t.Face), fg = Argb(t.WindowText), border = Argb(t.FrameBorder);
                    int light = Argb(t.IsDark ? Theme.Ref("#3C3C3C") : Theme.Ref("#C8C8C8"));
                    BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
                    int[] px = new int[w * h];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);
                    for (int i = 0; i < px.Length; i++)
                    {
                        int c = px[i] & 0xFFFFFF;
                        if (c == 0xFFFFFF) px[i] = light;
                        else if (c == 0xC0C0C0 || c == 0xD4D0C8 || c == 0xF0F0F0 || c == 0xE3E3E3) px[i] = face;
                        else if (c == 0x808080 || c == 0xA0A0A0 || c == 0x696969 || c == 0xA0A0A4) px[i] = border;
                        else if (c == 0x000000) px[i] = fg;
                    }
                    Marshal.Copy(px, 0, data.Scan0, px.Length);
                    bmp.UnlockBits(data);

                    using (Graphics g = Graphics.FromHdc(dc))
                        g.DrawImageUnscaled(bmp, 0, 0);
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // Dica dos parâmetros e Informações rápidas (PopupTipWndClass): o VBE guarda o texto já
        // desenhado e só o refaz quando o conteúdo muda, sem passar pelas cores desviadas. Depois
        // de trocar de tema, a mesma dica voltava com o texto do tema anterior sobre o fundo do
        // novo. Aqui o texto (a cor mais frequente fora do fundo) passa para a cor do tema, com a
        // suavização (ClearType) refeita canal a canal entre o fundo e a cor nova.
        public static void RecolorTip(IntPtr hwnd, int backRef, int textRef)
        {
            // A janela inteira: a borda de 1 px fica de fora pelos limites dos laços abaixo
            Native.RECT r;
            Native.GetWindowRect(hwnd, out r);
            int w = r.Right - r.Left, h = r.Bottom - r.Top;
            if (w <= 2 || h <= 2 || w * h > 400000) return;

            int back = Rgb(backRef), text = Rgb(textRef);
            IntPtr dc = Native.GetWindowDC(hwnd);
            try
            {
                using (Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        IntPtr mem = g.GetHdc();
                        Native.BitBlt(mem, 0, 0, w, h, dc, 0, 0, Native.SRCCOPY);
                        g.ReleaseHdc(mem);
                    }
                    BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
                    int[] px = new int[w * h];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);

                    // A cor do texto que está lá: a mais frequente dentro da borda, fora o fundo
                    Dictionary<int, int> count = new Dictionary<int, int>();
                    for (int y = 1; y < h - 1; y++)
                        for (int x = 1; x < w - 1; x++)
                        {
                            int c = px[y * w + x] & 0xFFFFFF;
                            if (c == back) continue;
                            int n;
                            count.TryGetValue(c, out n);
                            count[c] = n + 1;
                        }
                    int old = -1, best = 0;
                    foreach (KeyValuePair<int, int> kv in count)
                        if (kv.Value > best) { best = kv.Value; old = kv.Key; }
                    if (old < 0 || Distance(old, text) < 24 || Distance(old, back) < 24)
                    {
                        bmp.UnlockBits(data);
                        return;
                    }

                    bool changed = false;
                    for (int y = 1; y < h - 1; y++)
                        for (int x = 1; x < w - 1; x++)
                        {
                            int i = y * w + x, c = px[i] & 0xFFFFFF;
                            if (c == back) continue;
                            int mixed = Remix(c, back, old, text);
                            if (mixed < 0) continue;
                            px[i] = unchecked((int)0xFF000000) | mixed;
                            changed = true;
                        }
                    if (!changed) { bmp.UnlockBits(data); return; }
                    Marshal.Copy(px, 0, data.Scan0, px.Length);
                    bmp.UnlockBits(data);
                    using (Graphics g = Graphics.FromHdc(dc))
                        g.DrawImageUnscaled(bmp, 0, 0);
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // Pixel c entre o fundo e a cor antiga (cobertura por canal) -> a mesma cobertura entre o
        // fundo e a cor nova. -1 quando o pixel não está nessa mistura (outra coisa desenhada).
        static int Remix(int c, int back, int old, int text)
        {
            double[] a = new double[3];
            double main = -1;
            int spread = 0;
            for (int k = 0; k < 3; k++)
            {
                int shift = 16 - 8 * k;
                int b = (back >> shift) & 0xFF, o = (old >> shift) & 0xFF, p = (c >> shift) & 0xFF;
                if (Math.Abs(o - b) >= 16)
                {
                    a[k] = (double)(p - b) / (o - b);
                    if (a[k] < -0.15 || a[k] > 1.15) return -1;
                    if (Math.Abs(o - b) > spread) { spread = Math.Abs(o - b); main = a[k]; }
                }
                else
                {
                    a[k] = double.NaN;
                    if (Math.Abs(p - b) > 24) return -1;
                }
            }
            if (main < 0 && spread == 0) return -1;
            int result = 0;
            for (int k = 0; k < 3; k++)
            {
                int shift = 16 - 8 * k;
                double cover = Math.Max(0, Math.Min(1, double.IsNaN(a[k]) ? main : a[k]));
                int b = (back >> shift) & 0xFF, n = (text >> shift) & 0xFF;
                result |= (int)Math.Round(b + cover * (n - b)) << shift;
            }
            return result;
        }

        static int Rgb(int colorRef) // 0x00BBGGRR -> 0xRRGGBB
        {
            return ((colorRef & 0xFF) << 16) | (colorRef & 0xFF00) | ((colorRef >> 16) & 0xFF);
        }

        static int Distance(int a, int b)
        {
            int d = 0;
            for (int shift = 0; shift <= 16; shift += 8) d = Math.Max(d, Math.Abs(((a >> shift) & 0xFF) - ((b >> shift) & 0xFF)));
            return d;
        }

        // Troca pixels de cores exatas (0xRRGGBB) pela cor de fundo do editor
        public static void ReplaceColors(IntPtr hwnd, Theme t, params int[] rgb)
        {
            Native.RECT r;
            Native.GetClientRect(hwnd, out r);
            int w = r.Right, h = r.Bottom;
            if (w <= 0 || h <= 0 || w * h > 400000) return;

            IntPtr dc = Native.GetDC(hwnd);
            try
            {
                using (Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        IntPtr mem = g.GetHdc();
                        Native.BitBlt(mem, 0, 0, w, h, dc, 0, 0, Native.SRCCOPY);
                        g.ReleaseHdc(mem);
                    }
                    BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
                    int[] px = new int[w * h];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);
                    int target = Argb(t.Window);
                    bool changed = false;
                    for (int i = 0; i < px.Length; i++)
                    {
                        int c = px[i] & 0xFFFFFF;
                        for (int k = 0; k < rgb.Length; k++)
                            if (c == rgb[k]) { px[i] = target; changed = true; break; }
                    }
                    if (!changed) { bmp.UnlockBits(data); return; }
                    Marshal.Copy(px, 0, data.Scan0, px.Length);
                    bmp.UnlockBits(data);
                    using (Graphics g = Graphics.FromHdc(dc))
                        g.DrawImageUnscaled(bmp, 0, 0);
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // Tema escuro sobre o que já foi desenhado: cinzas têm a luminosidade invertida
        // (branco vira o fundo do tema, preto vira o texto); cores (ícones, seleção azul)
        // ficam. Usado na Caixa de ferramentas, desenhada pelo FM20 sem passar pelo
        // GetSysColor desviado. Como ela é redesenhada aos pedaços (hover, clique), o
        // mesmo pixel pode passar aqui mais de uma vez: cores que esta conversão já
        // produziu não são convertidas de novo (o texto claro voltaria a ficar escuro).
        static readonly Dictionary<int, int> grayMap = new Dictionary<int, int>();
        static readonly HashSet<int> grayProduced = new HashSet<int>();
        static Theme grayTheme;

        public static void InvertGrays(IntPtr hwnd, Theme t)
        {
            Native.RECT r;
            Native.GetWindowRect(hwnd, out r);
            int w = r.Right - r.Left, h = r.Bottom - r.Top;
            if (w <= 0 || h <= 0 || w * h > 1000000) return;

            if (grayTheme != t)
            {
                grayMap.Clear();
                grayProduced.Clear();
                grayTheme = t;
            }

            IntPtr dc = Native.GetWindowDC(hwnd);
            try
            {
                using (Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        IntPtr mem = g.GetHdc();
                        Native.BitBlt(mem, 0, 0, w, h, dc, 0, 0, Native.SRCCOPY);
                        g.ReleaseHdc(mem);
                    }
                    BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
                    int[] px = new int[w * h];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);
                    bool changed = false;
                    for (int i = 0; i < px.Length; i++)
                    {
                        int c = px[i] & 0xFFFFFF;
                        if (grayProduced.Contains(c)) continue;
                        int mapped;
                        if (!grayMap.TryGetValue(c, out mapped))
                        {
                            mapped = InvertGray(c, t);
                            grayMap[c] = mapped;
                            if (mapped != c) grayProduced.Add(mapped);
                        }
                        if (mapped != c) { px[i] = unchecked((int)0xFF000000) | mapped; changed = true; }
                    }
                    if (!changed) { bmp.UnlockBits(data); return; }
                    Marshal.Copy(px, 0, data.Scan0, px.Length);
                    bmp.UnlockBits(data);
                    // Pixel a pixel, sem escala de DPI (que misturaria cores vizinhas)
                    using (Graphics g = Graphics.FromHdc(dc))
                    {
                        g.InterpolationMode = InterpolationMode.NearestNeighbor;
                        g.PixelOffsetMode = PixelOffsetMode.Half;
                        g.DrawImage(bmp, new Rectangle(0, 0, w, h), 0, 0, w, h, GraphicsUnit.Pixel);
                    }
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // Campos claros desenhados pelo Office nas barras do VBE (o "Ln, Col" da barra Padrão):
        // o fundo cinza fixo (#F0F0F0) não passa pelas cores desviadas. Só a área desse fundo
        // tem os cinzas invertidos (fundo do campo -> fundo do editor, texto -> texto do tema);
        // cores que esta conversão produziu não são convertidas de novo (o campo é redesenhado
        // aos pedaços quando o cursor anda).
        static readonly HashSet<int> fieldProduced = new HashSet<int>();
        static Theme fieldTheme;

        public static void FixLightFields(IntPtr hwnd, Theme t)
        {
            Native.RECT r;
            Native.GetClientRect(hwnd, out r);
            int w = r.Right, h = r.Bottom;
            if (w <= 0 || h <= 0 || w * h > 400000) return;
            if (fieldTheme != t) { fieldProduced.Clear(); fieldTheme = t; }

            IntPtr dc = Native.GetDC(hwnd);
            try
            {
                using (Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        IntPtr mem = g.GetHdc();
                        Native.BitBlt(mem, 0, 0, w, h, dc, 0, 0, Native.SRCCOPY);
                        g.ReleaseHdc(mem);
                    }
                    BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
                    int[] px = new int[w * h];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);

                    // Retângulo do fundo claro
                    int left = w, top = h, right = -1, bottom = -1;
                    for (int y = 0; y < h; y++)
                        for (int x = 0; x < w; x++)
                            if ((px[y * w + x] & 0xFFFFFF) == 0xF0F0F0)
                            {
                                if (x < left) left = x;
                                if (x > right) right = x;
                                if (y < top) top = y;
                                if (y > bottom) bottom = y;
                            }
                    if (right < 0) { bmp.UnlockBits(data); return; }

                    // Pixel a pixel: o fundo claro e o que está sobre ele (o texto do campo). Um
                    // pixel escuro só é convertido se a vizinhança for clara; assim um campo já
                    // escuro dentro da área (redesenhado com as cores do tema, depois de trocar o
                    // tema com o Excel aberto) não é invertido de novo.
                    int bw = right - left + 1, bh = bottom - top + 1;
                    int[] lightSum = new int[(bw + 1) * (bh + 1)]; // soma acumulada de pixels claros
                    for (int y = 0; y < bh; y++)
                        for (int x = 0; x < bw; x++)
                        {
                            int c1 = px[(top + y) * w + left + x] & 0xFFFFFF;
                            int isLight = ((c1 >> 16) & 0xFF) + ((c1 >> 8) & 0xFF) + (c1 & 0xFF) >= 576 && !fieldProduced.Contains(c1) ? 1 : 0;
                            lightSum[(y + 1) * (bw + 1) + x + 1] = isLight + lightSum[y * (bw + 1) + x + 1] + lightSum[(y + 1) * (bw + 1) + x] - lightSum[y * (bw + 1) + x];
                        }
                    const int radius = 3;

                    Color back = FromRef(t.Window), text = FromRef(t.WindowText);
                    bool changed = false;
                    for (int y = top; y <= bottom; y++)
                        for (int x = left; x <= right; x++)
                        {
                            int i = y * w + x, c = px[i] & 0xFFFFFF;
                            if (fieldProduced.Contains(c)) continue;
                            int cr = (c >> 16) & 0xFF, cg = (c >> 8) & 0xFF, cb = c & 0xFF;
                            if (Math.Max(cr, Math.Max(cg, cb)) - Math.Min(cr, Math.Min(cg, cb)) >= 24) continue; // colorido
                            if (cr + cg + cb < 576)
                            {
                                int x0 = Math.Max(0, x - left - radius), x1 = Math.Min(bw, x - left + radius + 1);
                                int y0 = Math.Max(0, y - top - radius), y1 = Math.Min(bh, y - top + radius + 1);
                                int lights = lightSum[y1 * (bw + 1) + x1] - lightSum[y0 * (bw + 1) + x1] - lightSum[y1 * (bw + 1) + x0] + lightSum[y0 * (bw + 1) + x0];
                                if (lights * 2 < (x1 - x0) * (y1 - y0)) continue; // vizinhança escura: já convertido
                            }
                            // 0 = fundo claro (#F0F0F0), 1 = texto; o Office escreve o campo em cinza médio: mais contraste
                            double k = Math.Max(0, Math.Min(1, ((1 - (cr + cg + cb) / 765.0) - 0.06) / 0.5));
                            int mapped = ((int)(back.R + (text.R - back.R) * k) << 16) | ((int)(back.G + (text.G - back.G) * k) << 8) |
                                (int)(back.B + (text.B - back.B) * k);
                            fieldProduced.Add(mapped);
                            if (mapped != c) { px[i] = unchecked((int)0xFF000000) | mapped; changed = true; }
                        }
                    if (!changed) { bmp.UnlockBits(data); return; }
                    Marshal.Copy(px, 0, data.Scan0, px.Length);
                    bmp.UnlockBits(data);
                    using (Graphics g = Graphics.FromHdc(dc))
                    {
                        g.InterpolationMode = InterpolationMode.NearestNeighbor;
                        g.PixelOffsetMode = PixelOffsetMode.Half;
                        Rectangle area = new Rectangle(left, top, right - left + 1, bottom - top + 1);
                        g.DrawImage(bmp, area, area, GraphicsUnit.Pixel);
                    }
                }
            }
            finally { Native.ReleaseDC(hwnd, dc); }
        }

        // 0xRRGGBB -> 0xRRGGBB. Cinza claro vai para o fundo (Face), escuro para o texto.
        static int InvertGray(int rgb, Theme t)
        {
            int r = (rgb >> 16) & 0xFF, g = (rgb >> 8) & 0xFF, b = rgb & 0xFF;
            if (Math.Max(r, Math.Max(g, b)) - Math.Min(r, Math.Min(g, b)) >= 24) return rgb; // colorido
            double k = 1 - (r + g + b) / 765.0;
            Color face = FromRef(t.Face), text = FromRef(t.WindowText);
            int nr = (int)(face.R + (text.R - face.R) * k);
            int ng = (int)(face.G + (text.G - face.G) * k);
            int nb = (int)(face.B + (text.B - face.B) * k);
            return (nr << 16) | (ng << 8) | nb;
        }

        // COLORREF (0x00BBGGRR) -> pixel 0xFFRRGGBB
        static int Argb(int colorRef)
        {
            return unchecked((int)0xFF000000) | ((colorRef & 0xFF) << 16) | (colorRef & 0xFF00) | ((colorRef >> 16) & 0xFF);
        }

        static Color FromRef(int colorRef)
        {
            return Color.FromArgb(colorRef & 0xFF, (colorRef >> 8) & 0xFF, (colorRef >> 16) & 0xFF);
        }
    }
}
