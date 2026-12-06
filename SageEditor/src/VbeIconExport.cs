using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace SageEditor
{
    // Os ícones da barra de ferramentas do VBE (Inserir UserForm, Módulo e Módulo de classe), que
    // o ProjectIcons recolore. São da Microsoft: não vão no Sage.
    // O instalador (SageSetup) e o install.ps1 os copiam do Office da máquina para icons\vbe, ao
    // lado do SageEditor.dll, como PNG de 16 px com transparência.
    //
    // Ficam no VBEUIRES.DLL, em bitmaps de 32 bits com 16 px de largura e vários ícones empilhados
    // (os ícones do Office, pelo FaceId do botão). O FaceId não indica a posição: ela foi achada
    // comparando com a imagem de cada botão (CommandBarButton.Picture). Cada ícone é procurado pelo
    // hash dos pixels, primeiro na posição conhecida e depois em todos os bitmaps (outra versão do
    // Office pode mudar a ordem); se não achar, fica sem o arquivo e o Sage usa o do vscode-icons.
    public static class VbeIconExport
    {
        public const string Folder = @"icons\vbe";

        sealed class Wanted
        {
            public string Name; public int Resource, Row; public uint Hash;
            public Wanted(string name, int resource, int row, uint hash) { Name = name; Resource = resource; Row = row; Hash = hash; }
        }

        // FaceId 512 (UserForm), 3039 (Módulo) e 2579 (Módulo de classe)
        static readonly Wanted[] wanted =
        {
            new Wanted("form", 5152, 13, 0x3FE207E1u),
            new Wanted("module", 5153, 11, 0x22AECA6Du),
            new Wanted("class", 5153, 10, 0x1CD191D9u),
        };

        // Clique para Executar (root\vfs) ou MSI (Arquivos Comuns), só 64 bits
        public static string FindDll()
        {
            string programs = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string common = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles);
            foreach (string path in new[]
            {
                Path.Combine(programs, @"Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBEUIRES.DLL"),
                Path.Combine(common, @"Microsoft Shared\VBA\VBA7.1\VBEUIRES.DLL"),
            })
                if (File.Exists(path)) return path;
            return null;
        }

        // Grava os ícones achados em <pasta>\icons\vbe e devolve quantos. A pasta é refeita: um
        // ícone que não foi achado não fica com a versão antiga.
        public static int Export(string editorDir, Action<string> log)
        {
            string target = Path.Combine(editorDir, Folder);
            if (Directory.Exists(target)) Directory.Delete(target, true);
            string dll = FindDll();
            if (dll == null) { log("Ícones do VBE: VBEUIRES.DLL não encontrado"); return 0; }
            IntPtr module = LoadLibraryEx(dll, IntPtr.Zero, LOAD_LIBRARY_AS_DATAFILE | LOAD_LIBRARY_AS_IMAGE_RESOURCE);
            if (module == IntPtr.Zero) { log("Ícones do VBE: não abriu " + dll); return 0; }
            try
            {
                Dictionary<int, byte[]> cache = new Dictionary<int, byte[]>();
                List<int> all = null;
                int saved = 0;
                foreach (Wanted w in wanted)
                {
                    byte[] tile = Tile(Resource(module, w.Resource, cache), w.Row);
                    if (tile == null || Hash(tile) != w.Hash)
                    {
                        tile = null;
                        if (all == null) all = Bitmaps(module);
                        foreach (int id in all)
                        {
                            byte[] dib = Resource(module, id, cache);
                            for (int row = 0; tile == null && row < Rows(dib); row++)
                            {
                                byte[] t = Tile(dib, row);
                                if (t != null && Hash(t) == w.Hash) tile = t;
                            }
                            if (tile != null) break;
                        }
                    }
                    if (tile == null) { log("Ícones do VBE: " + w.Name + " não encontrado"); continue; }
                    Directory.CreateDirectory(target);
                    using (Bitmap b = ToBitmap(tile)) b.Save(Path.Combine(target, w.Name + ".png"), ImageFormat.Png);
                    saved++;
                }
                log("Ícones do VBE: " + saved + " de " + wanted.Length + " em " + target);
                return saved;
            }
            finally { FreeLibrary(module); }
        }

        // ------------------------------------------------------------------
        // Bitmaps do DLL: BITMAPINFOHEADER e os pixels BGRA (de baixo para cima)
        // ------------------------------------------------------------------

        static byte[] Resource(IntPtr module, int id, Dictionary<int, byte[]> cache)
        {
            byte[] data;
            if (cache.TryGetValue(id, out data)) return data;
            data = null;
            IntPtr res = FindResource(module, (IntPtr)id, (IntPtr)RT_BITMAP);
            if (res != IntPtr.Zero)
            {
                int size = SizeofResource(module, res);
                IntPtr p = LockResource(LoadResource(module, res));
                if (p != IntPtr.Zero && size > 40)
                {
                    data = new byte[size];
                    Marshal.Copy(p, data, 0, size);
                }
            }
            cache[id] = data;
            return data;
        }

        static List<int> Bitmaps(IntPtr module)
        {
            List<int> ids = new List<int>();
            EnumResourceNames(module, (IntPtr)RT_BITMAP, delegate(IntPtr m, IntPtr type, IntPtr name, IntPtr l)
            {
                long n = name.ToInt64();
                if ((n >> 16) == 0) ids.Add((int)n);
                return true;
            }, IntPtr.Zero);
            return ids;
        }

        // Quantos ícones de 16 px o bitmap tem (0: não é uma faixa de ícones de 32 bits)
        static int Rows(byte[] dib)
        {
            if (dib == null) return 0;
            int header = BitConverter.ToInt32(dib, 0), width = BitConverter.ToInt32(dib, 4), height = Math.Abs(BitConverter.ToInt32(dib, 8));
            if (width != 16 || BitConverter.ToInt16(dib, 14) != 32 || height % 16 != 0) return 0;
            if (dib.Length < header + width * height * 4) return 0;
            return height / 16;
        }

        // Os 16x16 pixels BGRA da linha pedida, de cima para baixo
        static byte[] Tile(byte[] dib, int row)
        {
            if (row < 0 || row >= Rows(dib)) return null;
            int header = BitConverter.ToInt32(dib, 0), height = BitConverter.ToInt32(dib, 8);
            bool bottomUp = height > 0;
            height = Math.Abs(height);
            byte[] tile = new byte[16 * 16 * 4];
            for (int y = 0; y < 16; y++)
            {
                int line = row * 16 + y;
                int source = header + (bottomUp ? height - 1 - line : line) * 16 * 4;
                Buffer.BlockCopy(dib, source, tile, y * 16 * 4, 16 * 4);
            }
            return tile;
        }

        // FNV-1a
        public static uint Hash(byte[] data)
        {
            uint h = 2166136261;
            foreach (byte b in data) { h ^= b; h *= 16777619; }
            return h;
        }

        static Bitmap ToBitmap(byte[] tile)
        {
            // Os pixels do Office vêm com o alfa já aplicado nas cores (pré-multiplicado)
            Bitmap b = new Bitmap(16, 16, PixelFormat.Format32bppPArgb);
            BitmapData data = b.LockBits(new Rectangle(0, 0, 16, 16), ImageLockMode.WriteOnly, PixelFormat.Format32bppPArgb);
            try
            {
                for (int y = 0; y < 16; y++) Marshal.Copy(tile, y * 64, data.Scan0 + y * data.Stride, 64);
            }
            finally { b.UnlockBits(data); }
            return b;
        }

        // Para conferir os hashes (script de teste)
        public static string Describe(string dll, int id, int row)
        {
            IntPtr module = LoadLibraryEx(dll, IntPtr.Zero, LOAD_LIBRARY_AS_DATAFILE | LOAD_LIBRARY_AS_IMAGE_RESOURCE);
            try
            {
                byte[] tile = Tile(Resource(module, id, new Dictionary<int, byte[]>()), row);
                if (tile == null) return "-";
                bool premultiplied = true;
                for (int i = 0; i < tile.Length; i += 4)
                    if (tile[i] > tile[i + 3] || tile[i + 1] > tile[i + 3] || tile[i + 2] > tile[i + 3]) premultiplied = false;
                return "0x" + Hash(tile).ToString("X8") + "u premultiplied=" + premultiplied;
            }
            finally { FreeLibrary(module); }
        }

        // ------------------------------------------------------------------

        const int RT_BITMAP = 2;
        const uint LOAD_LIBRARY_AS_DATAFILE = 0x2, LOAD_LIBRARY_AS_IMAGE_RESOURCE = 0x20;

        delegate bool EnumResNameProc(IntPtr module, IntPtr type, IntPtr name, IntPtr param);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr LoadLibraryEx(string file, IntPtr reserved, uint flags);
        [DllImport("kernel32.dll")] static extern bool FreeLibrary(IntPtr module);
        [DllImport("kernel32.dll")] static extern IntPtr FindResource(IntPtr module, IntPtr name, IntPtr type);
        [DllImport("kernel32.dll")] static extern IntPtr LoadResource(IntPtr module, IntPtr res);
        [DllImport("kernel32.dll")] static extern IntPtr LockResource(IntPtr data);
        [DllImport("kernel32.dll")] static extern int SizeofResource(IntPtr module, IntPtr res);
        [DllImport("kernel32.dll")] static extern bool EnumResourceNames(IntPtr module, IntPtr type, EnumResNameProc proc, IntPtr param);
    }
}
