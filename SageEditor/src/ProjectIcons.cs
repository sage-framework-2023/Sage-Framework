using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace SageEditor
{
    // Ícones na janela Projeto, nas abas do código e nos botões de novo componente (ligados ou
    // desligados nas Configurações):
    //   - formulário, módulo e classe: os da barra de ferramentas do VBE, que o instalador copia do
    //     Office para icons\vbe (VbeIconExport), recoloridos ao carregar (Recolor);
    //   - projeto, pasta de trabalho, planilhas e pastas: os do vscode-icons (MIT,
    //     github.com/vscode-icons/vscode-icons), PNGs de 16 a 32 px embutidos no DLL (res\icons).
    //     As pastas ficam todas beges e levam no canto o ícone do que têm dentro (Folder).
    //   Sem os arquivos do Office, formulário, módulo e classe também vêm do vscode-icons. Os
    //   demais PNGs de res\icons (pastas coloridas) continuam no repositório, fora do DLL.
    //
    // A árvore da janela Projeto é um SysTreeView32 com uma lista de imagens; o VBE escolhe o
    // ícone de cada item pela posição na lista (3 projeto, 4 formulário, 7 módulo, 8 classe,
    // 12/13 pasta aberta/fechada, 20 pasta de trabalho, 21 planilha, 22 gráfico). O Sage põe uma
    // lista própria, de 32 bits, com as mesmas posições (os ícones trocados e os originais nas
    // demais) e as pastas coloridas no fim: cada pasta recebe a sua conforme o que tem dentro,
    // e volta para ela quando o VBE a troca ao expandir ou recolher.
    static class ProjectIcons
    {
        static readonly Dictionary<int, string> replaced = new Dictionary<int, string>
        {
            { 3, "file_type_vbproj" }, { 4, "file_type_xaml" }, { 7, "file_type_vba" }, { 8, "vba_class" },
            { 20, "file_type_excel" }, { 21, "file_type_excel2" }, { 22, "file_type_excel2" },
        };
        const int FolderOpen = 12, FolderClosed = 13;
        static readonly string[] folderKinds = { "default_folder", "folder_type_src", "folder_type_view", "folder_type_module", "folder_type_component", "folder_type_library" };

        static IntPtr vbeWindow, tree, original, ours;
        static int folderBase = -1, tick;
        static readonly Native.SubclassProc parentProc = ParentProc;
        static readonly UIntPtr SubclassId = (UIntPtr)0x5A73;
        static IntPtr parent;
        // Nome do componente -> posição do ícone na lista do VBE, lido da árvore (para as abas)
        static readonly Dictionary<string, int> byName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        public static void Start(IntPtr vbe) { vbeWindow = vbe; }

        public static void Poll()
        {
            if (vbeWindow == IntPtr.Zero || ++tick % 4 != 0) return;
            if (!Settings.Icons) { Restore(); return; }
            if (tree == IntPtr.Zero || !Native.IsWindow(tree)) Attach();
            if (tree == IntPtr.Zero) return;
            IntPtr current = SendMessage(tree, TVM_GETIMAGELIST, (IntPtr)TVSIL_NORMAL, IntPtr.Zero);
            if (current != ours)
            {
                if (current == IntPtr.Zero) return;
                original = current;
                IntPtr list = Build();
                if (list == IntPtr.Zero) return;
                SendMessage(tree, TVM_SETIMAGELIST, (IntPtr)TVSIL_NORMAL, list);
                if (ours != IntPtr.Zero && ours != list) ImageList_Destroy(ours);
                ours = list;
                EditorTabs.Refresh();
                // Linhas da altura das do VS Code: 22 px para ícones de 16 px
                int cx, cy;
                if (ImageList_GetIconSize(ours, out cx, out cy))
                {
                    int row = (int)Math.Round(cy * 22 / 16.0);
                    if ((int)SendMessage(tree, TVM_GETITEMHEIGHT, IntPtr.Zero, IntPtr.Zero) < row)
                        SendMessage(tree, TVM_SETITEMHEIGHT, (IntPtr)row, IntPtr.Zero);
                }
            }
            FixItems();
        }

        static void Attach()
        {
            tree = IntPtr.Zero;
            Native.EnumChildWindows(vbeWindow, delegate(IntPtr h, IntPtr l)
            {
                if (Native.ClassName(h) == "SysTreeView32" && Native.ClassName(Native.GetParent(h)) == "PROJECT") { tree = h; return false; }
                return true;
            }, IntPtr.Zero);
            // Janela Projeto flutuante: fora da janela principal
            if (tree == IntPtr.Zero)
                Native.EnumThreadWindows(Native.GetCurrentThreadId(), delegate(IntPtr top, IntPtr l)
                {
                    if (top == vbeWindow) return true;
                    Native.EnumChildWindows(top, delegate(IntPtr h, IntPtr l2)
                    {
                        if (Native.ClassName(h) == "SysTreeView32" && Native.ClassName(Native.GetParent(h)) == "PROJECT") { tree = h; return false; }
                        return true;
                    }, IntPtr.Zero);
                    return tree == IntPtr.Zero;
                }, IntPtr.Zero);
            if (tree == IntPtr.Zero) return;
            IntPtr p = Native.GetParent(tree);
            if (p != parent)
            {
                if (parent != IntPtr.Zero && Native.IsWindow(parent)) Native.RemoveWindowSubclass(parent, parentProc, SubclassId);
                parent = p;
                Native.SetWindowSubclass(parent, parentProc, SubclassId, UIntPtr.Zero);
            }
            ours = IntPtr.Zero; // árvore nova: monta a lista de novo
        }

        // Lista própria: as posições do VBE (trocadas ou copiadas) e as pastas coloridas no fim.
        // Os ícones têm o tamanho dos do VBE (16 px na escala de 100%), o mesmo do VS Code; o que
        // muda é a altura das linhas (RowHeight).
        static IntPtr Build()
        {
            int vbeX, vbeY;
            if (!ImageList_GetIconSize(original, out vbeX, out vbeY) || vbeX <= 0) return IntPtr.Zero;
            int cx = vbeX, cy = vbeY;
            int count = ImageList_GetImageCount(original);
            IntPtr list = ImageList_Create(cx, cy, ILC_COLOR32, count + folderKinds.Length * 2, 4);
            for (int i = 0; i < count; i++)
            {
                IntPtr icon;
                if (!replaced.ContainsKey(i)) icon = Centered(ImageList_GetIcon(original, i, ILD_TRANSPARENT), cx, cy);
                else
                {
                    Bitmap b = ForIndex(i, cx);
                    icon = b != null ? b.GetHicon() : Centered(ImageList_GetIcon(original, i, ILD_TRANSPARENT), cx, cy);
                }
                ImageList_ReplaceIcon(list, -1, icon);
                DestroyIcon(icon);
            }
            folderBase = count;
            for (int k = 0; k < folderKinds.Length; k++)
            {
                foreach (bool opened in new[] { false, true })
                {
                    Bitmap b = Folder(k, opened, cx);
                    IntPtr icon = b != null ? b.GetHicon() : IntPtr.Zero;
                    ImageList_ReplaceIcon(list, -1, icon);
                    if (icon != IntPtr.Zero) DestroyIcon(icon);
                }
            }
            return list;
        }

        // Cada pasta com o ícone do que tem dentro, aberto ou fechado; e o mapa nome -> ícone
        static void FixItems()
        {
            string before = Signature();
            byName.Clear();
            Walk(SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_ROOT, IntPtr.Zero));
            // As abas leem o ícone daqui: redesenha quando os componentes mudam
            if (Signature() != before) EditorTabs.Refresh();
        }

        static string Signature()
        {
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<string, int> p in byName) sb.Append(p.Key).Append('=').Append(p.Value).Append(';');
            return sb.ToString();
        }

        static void Walk(IntPtr item)
        {
            while (item != IntPtr.Zero)
            {
                string text;
                TVITEM it = Get(item, true, out text);
                IntPtr child = SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_CHILD, item);
                bool folder = it.iImage == FolderOpen || it.iImage == FolderClosed ||
                    (folderBase >= 0 && it.iImage >= folderBase && it.iImage < folderBase + folderKinds.Length * 2);
                if (folder)
                {
                    bool expanded = (it.state & TVIS_EXPANDED) != 0;
                    int kind = child == IntPtr.Zero ? KindOfName(text) : KindOf(Get(child).iImage);
                    int want = folderBase + kind * 2 + (expanded ? 1 : 0);
                    if (it.iImage != want || it.iSelectedImage != want)
                    {
                        TVITEM set = new TVITEM { mask = TVIF_HANDLE | TVIF_IMAGE | TVIF_SELECTEDIMAGE, hItem = item, iImage = want, iSelectedImage = want };
                        SendItem(tree, TVM_SETITEMW, IntPtr.Zero, ref set);
                    }
                }
                else
                {
                    if (replaced.ContainsKey(it.iImage) && text != null)
                    {
                        // "Planilha1 (Planilha1)", "VBAProject (Pasta1.xlsm)": o nome vem antes do parêntese
                        string key = text;
                        int p = key.IndexOf(" (", StringComparison.Ordinal);
                        if (p > 0) key = key.Substring(0, p);
                        byName[key] = it.iImage;
                    }
                }
                if (child != IntPtr.Zero) Walk(child);
                item = SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_NEXT, item);
            }
        }

        // Pelo ícone do primeiro item dentro da pasta
        static int KindOf(int image)
        {
            switch (image)
            {
                case 20: case 21: case 22: return 1; // Microsoft Excel Objetos
                case 4: return 2;                     // Formulários
                case 7: return 3;                     // Módulos
                case 8: return 4;                     // Módulos de classe
            }
            return image >= 0 && image < 3 ? 5 : 0;  // Referências (e o resto: pasta comum)
        }

        // Pasta ainda sem itens: o VBE só os põe ao expandir (como depois de "Alternar pastas",
        // que refaz a árvore com as pastas fechadas). O tipo vem do nome, no VBE em português ou inglês.
        static int KindOfName(string text)
        {
            switch ((text ?? "").Trim().ToLowerInvariant())
            {
                case "microsoft excel objetos": case "microsoft excel objects": return 1;
                case "formulários": case "forms": return 2;
                case "módulos": case "modules": return 3;
                case "módulos de classe": case "class modules": return 4;
                case "referências": case "references": return 5;
            }
            return 0;
        }

        static TVITEM Get(IntPtr item)
        {
            string ignored;
            return Get(item, false, out ignored);
        }

        static TVITEM Get(IntPtr item, bool withText, out string text)
        {
            text = null;
            IntPtr buffer = withText ? Marshal.AllocHGlobal(520) : IntPtr.Zero;
            try
            {
                TVITEM it = new TVITEM { mask = TVIF_HANDLE | TVIF_IMAGE | TVIF_SELECTEDIMAGE | TVIF_STATE | (withText ? TVIF_TEXT : 0), hItem = item, stateMask = TVIS_EXPANDED, pszText = buffer, cchTextMax = 259 };
                SendItem(tree, TVM_GETITEMW, IntPtr.Zero, ref it);
                if (withText) text = Marshal.PtrToStringUni(buffer);
                return it;
            }
            finally { if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer); }
        }

        // Ao expandir ou recolher, o VBE volta a pasta para o ícone dele: o Sage a corrige na hora
        static IntPtr ParentProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, UIntPtr id, UIntPtr refData)
        {
            IntPtr result = Native.DefSubclassProc(hwnd, msg, wParam, lParam);
            try
            {
                if (msg == WM_NOTIFY && ours != IntPtr.Zero && Settings.Icons)
                {
                    NMHDR h = (NMHDR)Marshal.PtrToStructure(lParam, typeof(NMHDR));
                    if (h.hwndFrom == tree && (h.code == TVN_ITEMEXPANDEDW || h.code == TVN_ITEMEXPANDEDA)) FixItems();
                }
                else if (msg == Native.WM_NCDESTROY)
                {
                    Native.RemoveWindowSubclass(hwnd, parentProc, SubclassId);
                    if (hwnd == parent) parent = IntPtr.Zero;
                }
            }
            catch (Exception ex) { Log.Error(ex); }
            return result;
        }

        // Volta a lista e os ícones de pasta do VBE (configuração desligada ou add-in descarregado)
        static void Restore()
        {
            if (ours == IntPtr.Zero) return;
            if (tree != IntPtr.Zero && Native.IsWindow(tree) && original != IntPtr.Zero)
            {
                SendMessage(tree, TVM_SETIMAGELIST, (IntPtr)TVSIL_NORMAL, original);
                SendMessage(tree, TVM_SETITEMHEIGHT, (IntPtr)(-1), IntPtr.Zero); // a altura padrão
                RestoreFolders(SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_ROOT, IntPtr.Zero));
            }
            ImageList_Destroy(ours);
            ours = IntPtr.Zero;
            folderBase = -1;
            byName.Clear();
        }

        static void RestoreFolders(IntPtr item)
        {
            while (item != IntPtr.Zero)
            {
                TVITEM it = Get(item);
                if (folderBase >= 0 && it.iImage >= folderBase)
                {
                    int want = (it.state & TVIS_EXPANDED) != 0 ? FolderOpen : FolderClosed;
                    TVITEM set = new TVITEM { mask = TVIF_HANDLE | TVIF_IMAGE | TVIF_SELECTEDIMAGE, hItem = item, iImage = want, iSelectedImage = want };
                    SendItem(tree, TVM_SETITEMW, IntPtr.Zero, ref set);
                }
                IntPtr child = SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_CHILD, item);
                if (child != IntPtr.Zero) RestoreFolders(child);
                item = SendMessage(tree, TVM_GETNEXTITEM, (IntPtr)TVGN_NEXT, item);
            }
        }

        public static void Shutdown()
        {
            Restore();
            if (parent != IntPtr.Zero && Native.IsWindow(parent)) Native.RemoveWindowSubclass(parent, parentProc, SubclassId);
            parent = IntPtr.Zero;
            tree = IntPtr.Zero;
            foreach (Bitmap b in cache.Values) b.Dispose();
            cache.Clear();
        }

        // ------------------------------------------------------------------
        // Imagens
        // ------------------------------------------------------------------

        static readonly int[] sizes = { 16, 20, 24, 28, 32 };
        static readonly Dictionary<string, Bitmap> cache = new Dictionary<string, Bitmap>();

        // O ícone no tamanho pedido: o PNG desse tamanho, ou o maior seguinte reduzido
        public static Bitmap Image(string name, int size)
        {
            string key = name + "_" + size;
            Bitmap b;
            if (cache.TryGetValue(key, out b)) return b;
            int source = sizes[sizes.Length - 1];
            foreach (int s in sizes) if (s >= size) { source = s; break; }
            using (System.IO.Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("icons." + name + "_" + source + ".png"))
            {
                if (stream == null) return null;
                using (Bitmap png = new Bitmap(stream))
                {
                    b = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                    using (Graphics g = Graphics.FromImage(b))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(png, 0, 0, size, size);
                    }
                }
            }
            cache[key] = b;
            return b;
        }

        static IntPtr IconHandle(string name, int size)
        {
            Bitmap b = Image(name, size);
            return b == null ? IntPtr.Zero : b.GetHicon();
        }

        // Um ícone do VBE (sem o PNG do Sage) no tamanho original, no meio da área maior: esticado,
        // ficaria borrado. Libera o ícone recebido.
        static IntPtr Centered(IntPtr icon, int cx, int cy)
        {
            if (icon == IntPtr.Zero) return icon;
            try
            {
                using (Icon source = System.Drawing.Icon.FromHandle(icon))
                using (Bitmap small = source.ToBitmap())
                using (Bitmap b = new Bitmap(cx, cy, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(b))
                        g.DrawImageUnscaled(small, (cx - small.Width) / 2, (cy - small.Height) / 2);
                    return b.GetHicon();
                }
            }
            finally { DestroyIcon(icon); }
        }

        // Ícone de uma aba do código: o do componente na árvore; senão, pelo tipo da janela
        public static Bitmap ForTab(string name, string kind, int size)
        {
            int index;
            if (!byName.TryGetValue(name, out index))
                index = string.Equals(kind, "UserForm", StringComparison.OrdinalIgnoreCase) ? Form : Module;
            return ForIndex(index, size);
        }

        public const int Project = 3, Form = 4, Module = 7, Class = 8;

        // O ícone de um item da janela Projeto (pela posição na lista do VBE): formulário, módulo
        // e classe do Office recoloridos; o resto (e esses, sem os arquivos do Office) do vscode-icons
        public static Bitmap ForIndex(int index, int size)
        {
            string name;
            if (!replaced.TryGetValue(index, out name)) name = "file_type_vba";
            return VbeFile(index, size) ?? Image(name, size);
        }

        // ------------------------------------------------------------------
        // Ícones do Office recoloridos
        // ------------------------------------------------------------------

        static readonly Dictionary<int, string> vbeFiles = new Dictionary<int, string>
        {
            { Form, "form" }, { Module, "module" }, { Class, "class" },
        };

        // O PNG copiado do Office (16 px), recolorido, ou null se o instalador não o achou
        static Bitmap VbeFile(int index, int size)
        {
            string file;
            if (!vbeFiles.TryGetValue(index, out file)) return null;
            string key = "vbe:" + file + "_" + size;
            Bitmap b;
            if (cache.TryGetValue(key, out b)) return b;
            string path = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),
                VbeIconExport.Folder, file + ".png");
            if (!System.IO.File.Exists(path)) return null;
            try
            {
                using (System.IO.Stream stream = System.IO.File.OpenRead(path))
                using (Bitmap png = new Bitmap(stream))
                {
                    Recolor(png, file);
                    b = Fit(png, size);
                }
            }
            catch (Exception ex) { Log.Error(ex); return null; }
            cache[key] = b;
            return b;
        }

        // Troca as cores exatas de cada ícone do Office (conferidas no VBEUIRES.DLL do
        // Office 2016/365). Uma cor que não está na tabela fica como veio.
        //   - formulário: corpo branco, barra de título azul, contorno e campos em preto;
        //   - módulo: fundo branco; o bloco pequeno da esquerda verde, o da direita roxo e o grande azul;
        //   - classe: o laranja vira o verde dos comentários do tema Dark.
        static readonly Color Blue = Color.FromArgb(0x1E, 0x6F, 0xD9), LightBlue = Color.FromArgb(0x7F, 0xB2, 0xF0),
            Green = Color.FromArgb(0x6A, 0x99, 0x55), LightGreen = Color.FromArgb(0xB4, 0xCC, 0xAA),
            Purple = Color.FromArgb(0x72, 0x52, 0xAA), LightPurple = Color.FromArgb(0xAE, 0x7F, 0xE2),
            Black = Color.FromArgb(0x20, 0x20, 0x20);

        static void Recolor(Bitmap b, string file)
        {
            for (int y = 0; y < b.Height; y++)
                for (int x = 0; x < b.Width; x++)
                {
                    Color c = b.GetPixel(x, y);
                    if (c.A == 0) continue;
                    int rgb = c.ToArgb() & 0xFFFFFF;
                    Color? to = null;
                    if (file == "form")
                    {
                        if (rgb == 0x424242) to = y >= 1 && y <= 3 ? Blue : Black; // barra de título / contorno e rótulos
                        else if (rgb == 0xF0EFF1) to = Color.White;   // corpo
                        else if (rgb == 0xC27D1A) to = Black;         // campos
                    }
                    else if (file == "module")
                    {
                        if (rgb == 0xF6F6F6 || rgb == 0xFFFFFF) to = Color.White; // fundo
                        else if (rgb == 0xC27D1A || rgb == 0xD6AA6D)
                        {
                            // os dois blocos pequenos ficam em cima (até a metade), um de cada lado
                            bool small = y < b.Height / 2, left = x < b.Width / 2, dark = rgb == 0xC27D1A;
                            if (!small) to = dark ? Blue : LightBlue;
                            else if (left) to = dark ? Green : LightGreen;
                            else to = dark ? Purple : LightPurple;
                        }
                    }
                    else if (file == "class")
                    {
                        if (rgb == 0xC27D1A) to = Green;
                        else if (rgb == 0xD6AA6D) to = LightGreen;
                    }
                    if (to.HasValue) b.SetPixel(x, y, Color.FromArgb(c.A, to.Value));
                }
        }

        // Pastas: todas com o bege da pasta de classes do vscode-icons (o da pasta comum) e, no canto,
        // o ícone do que têm dentro: planilha, formulário, módulo ou classe. Referências não tem
        // ícone novo: a pasta dela só troca o tom avermelhado pelo bege. kind: posição em folderKinds.
        static Bitmap Folder(int kind, bool opened, int size)
        {
            string key = "folder:" + kind + (opened ? "o" : "") + "_" + size;
            Bitmap b;
            if (cache.TryGetValue(key, out b)) return b;
            string suffix = opened ? "_opened" : "";
            if (kind == 5)
            {
                Bitmap lib = Image(folderKinds[5] + suffix, size);
                if (lib == null) return null;
                b = new Bitmap(lib);
                ShiftFolderHue(b);
            }
            else
            {
                Bitmap folder = Image("default_folder" + suffix, size);
                if (folder == null) return null;
                b = new Bitmap(folder);
                Bitmap badge = null;
                switch (kind)
                {
                    case 1: badge = Image(replaced[21], 32); break; // Microsoft Excel Objetos: a planilha
                    case 2: badge = VbeFile(Form, 16) ?? Image(replaced[Form], 32); break;
                    case 3: badge = VbeFile(Module, 16) ?? Image(replaced[Module], 32); break;
                    case 4: badge = VbeFile(Class, 16) ?? Image(replaced[Class], 32); break;
                }
                if (badge != null) Stamp(b, badge);
            }
            cache[key] = b;
            return b;
        }

        // O ícone reduzido no canto de baixo à direita, com 1 px de folga recortado da pasta
        static void Stamp(Bitmap folder, Bitmap icon)
        {
            int size = folder.Width, bs = Math.Max(8, size * 5 / 8), ox = size - bs, oy = size - bs;
            using (Bitmap small = new Bitmap(bs, bs, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(small))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(icon, new Rectangle(0, 0, bs, bs), 0, 0, icon.Width, icon.Height, GraphicsUnit.Pixel);
                }
                for (int y = 0; y < bs; y++)
                    for (int x = 0; x < bs; x++)
                    {
                        if (small.GetPixel(x, y).A < 128) continue;
                        for (int dy = -1; dy <= 1; dy++)
                            for (int dx = -1; dx <= 1; dx++)
                            {
                                int fx = ox + x + dx, fy = oy + y + dy;
                                if (fx >= 0 && fy >= 0 && fx < size && fy < size) folder.SetPixel(fx, fy, Color.Transparent);
                            }
                    }
                using (Graphics g = Graphics.FromImage(folder)) g.DrawImageUnscaled(small, ox, oy);
            }
        }

        // O laranja-avermelhado da pasta de bibliotecas (matiz perto de 24°) vira o bege da pasta
        // comum (36°); os livros, de outras cores, ficam como estão
        static void ShiftFolderHue(Bitmap b)
        {
            for (int y = 0; y < b.Height; y++)
                for (int x = 0; x < b.Width; x++)
                {
                    Color c = b.GetPixel(x, y);
                    if (c.A == 0) continue;
                    float h = c.GetHue(), s = c.GetSaturation(), l = c.GetBrightness();
                    if (h < 12 || h > 32 || s < 0.15f) continue;
                    b.SetPixel(x, y, Color.FromArgb(c.A, FromHsl(h + 12, s, l)));
                }
        }

        static Color FromHsl(float h, float s, float l)
        {
            float q = l < 0.5f ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
            h /= 360f;
            return Color.FromArgb(Channel(p, q, h + 1f / 3), Channel(p, q, h), Channel(p, q, h - 1f / 3));
        }

        static int Channel(float p, float q, float t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            float v = t < 1f / 6 ? p + (q - p) * 6 * t : t < 0.5f ? q : t < 2f / 3 ? p + (q - p) * (2f / 3 - t) * 6 : p;
            return Math.Max(0, Math.Min(255, (int)Math.Round(v * 255)));
        }

        // Ícones de 16 px desenhados pixel a pixel: ampliados só em múltiplos inteiros (2x a partir
        // de 32 px), sem suavizar, e centralizados; esticados para 20 px ficariam borrados
        static Bitmap Fit(Bitmap source, int size)
        {
            Bitmap b = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(b))
            {
                int factor = Math.Max(1, size / Math.Max(1, source.Width));
                int w = source.Width * factor, h = source.Height * factor;
                if (w > size || h > size)
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(source, 0, 0, size, size);
                }
                else
                {
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.DrawImage(source, (size - w) / 2, (size - h) / 2, w, h);
                }
            }
            return b;
        }

        // ------------------------------------------------------------------

        const int TV_FIRST = 0x1100, TVM_GETIMAGELIST = TV_FIRST + 8, TVM_SETIMAGELIST = TV_FIRST + 9, TVM_GETNEXTITEM = TV_FIRST + 10,
            TVM_GETITEMW = TV_FIRST + 62, TVM_SETITEMW = TV_FIRST + 63, TVM_SETITEMHEIGHT = TV_FIRST + 27, TVM_GETITEMHEIGHT = TV_FIRST + 28;
        const int TVSIL_NORMAL = 0, TVGN_ROOT = 0, TVGN_NEXT = 1, TVGN_CHILD = 4;
        const uint TVIF_TEXT = 1, TVIF_IMAGE = 2, TVIF_STATE = 8, TVIF_HANDLE = 0x10, TVIF_SELECTEDIMAGE = 0x20, TVIS_EXPANDED = 0x20;
        const int WM_NOTIFY = 0x004E, TVN_ITEMEXPANDEDA = -415, TVN_ITEMEXPANDEDW = -455;
        const uint ILC_COLOR32 = 0x20, ILD_TRANSPARENT = 1;

        [StructLayout(LayoutKind.Sequential)]
        struct TVITEM
        {
            public uint mask; public IntPtr hItem; public uint state, stateMask; public IntPtr pszText; public int cchTextMax, iImage, iSelectedImage, cChildren; public IntPtr lParam;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct NMHDR { public IntPtr hwndFrom; public UIntPtr idFrom; public int code; }

        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
        [DllImport("user32.dll", EntryPoint = "SendMessageW")] static extern IntPtr SendItem(IntPtr h, int m, IntPtr w, ref TVITEM l);
        [DllImport("comctl32.dll")] static extern IntPtr ImageList_Create(int cx, int cy, uint flags, int initial, int grow);
        [DllImport("comctl32.dll")] static extern bool ImageList_Destroy(IntPtr il);
        [DllImport("comctl32.dll")] static extern int ImageList_GetImageCount(IntPtr il);
        [DllImport("comctl32.dll")] static extern bool ImageList_GetIconSize(IntPtr il, out int cx, out int cy);
        [DllImport("comctl32.dll")] static extern IntPtr ImageList_GetIcon(IntPtr il, int i, uint flags);
        [DllImport("comctl32.dll")] static extern int ImageList_ReplaceIcon(IntPtr il, int i, IntPtr icon);
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr h);
    }
}
