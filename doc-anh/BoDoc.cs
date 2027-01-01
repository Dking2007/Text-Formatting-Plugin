// Gọi Tesseract đọc từng dòng, rồi xét chữ nào đáng ngờ, chỗ nào là viết tay.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

static class BoDoc
{
    static readonly string DAY = Path.GetDirectoryName(new Uri(typeof(BoDoc).Assembly.CodeBase).LocalPath);
    static byte[] duLieu; static readonly object khoa = new object();

    public static void Doc(List<Dong> dong)
    {
        string dll = Path.Combine(DAY, "tesseract", "libtesseract-5.dll"), vie = Path.Combine(DAY, "tessdata", "vie.traineddata");
        if (!File.Exists(dll) || !File.Exists(vie)) throw new Loi("Thiếu bộ đọc chữ. Cài lại ND30 bản đầy đủ rồi thử lại.");
        int luong = Math.Max(1, Math.Min(4, Environment.ProcessorCount / 2));
        if (Environment.Is64BitProcess)
            lock (khoa)
            {
                if (duLieu == null) duLieu = File.ReadAllBytes(vie);
                // Đọc thẳng trong tiến trình, không mở chương trình khác. Cờ 8: tìm thư viện phụ ở cạnh file này.
                if (LoadLibraryEx(dll, IntPtr.Zero, 8) == IntPtr.Zero) throw new Loi("Không nạp được bộ đọc chữ, có thể máy đang chặn. Hỏi bộ phận CNTT.");
            }
        Action<List<Viec>> chay = ds =>
        {
            var phan = Enumerable.Range(0, luong).Select(i => ds.Where((v, j) => j % luong == i).ToList()).Where(p => p.Count > 0).ToList();
            Parallel.ForEach(phan, new ParallelOptions { MaxDegreeOfParallelism = luong }, Environment.Is64BitProcess ? (Action<List<Viec>>)TrongTienTrinh : NgoaiTienTrinh);
        };
        var viec = dong.SelectMany(d => d.Dai).SelectMany(CacKieu).ToList();
        chay(viec);
        // Kiểu đọc theo dòng đôi khi trả về dòng trống: đọc lại theo kiểu thô
        var lai = viec.GroupBy(v => v.D).Where(g => g.Key.SoChu > 3 && g.All(v => v.Ra.Count == 0)).Select(g => new Viec { D = g.Key, A = g.Key.A, Kieu = 13 }).ToList();
        chay(lai); viec.AddRange(lai);
        var cua = viec.ToLookup(v => v.D);
        foreach (var d in dong)
        {
            foreach (var v in d.Dai) d.Ds.AddRange(Bau(cua[v].ToList()));
            SuaTheoCap(d);
            KieuChu.Do(d);
            XetChu(d);
        }
        KieuChu.Chot(dong);
        foreach (var d in dong) { d.SoKhoi = d.Khoi.Count; d.Dai = null; d.Khoi = null; }
    }

    // Một lần đọc: dải nào, ảnh nào, kiểu nào. Co, Lech để đưa vị trí chữ về dải gốc. Tu >= 0 là đọc riêng chữ thứ Tu.
    class Viec { public Dai D; public Anh A; public int Kieu = 7, Lech, Tu = -1; public double Co = 1; public List<Chu> Ra = new List<Chu>(); }

    // Mỗi kiểu sai ở chữ khác nhau nên đọc ba kiểu rồi bầu chọn từng chữ
    static IEnumerable<Viec> CacKieu(Dai d)
    {
        // Cụm một hai chữ như số thứ tự rất dễ đọc sai
        if (d.SoChu <= 3) { foreach (int k in new[] { 7, 8, 10 }) yield return new Viec { D = d, A = d.A, Kieu = k }; yield break; }
        yield return new Viec { D = d, A = d.A };
        yield return new Viec { D = d, A = Nan.ThuNho(d.A, 0.75), Co = 0.75 };
        yield return new Viec { D = d, A = Nan.LamNet(d.A) };
        // Dòng ngắn thì bộ đọc hay nuốt dấu cách, "Ví dụ 1:" thành "Vidụl:": đọc thêm từng chữ
        if (d.SoChu > 14 || d.Tu.Count < 2) yield break;
        int them = d.A.H / 6, vt = 0; var g = new Anh(d.A.W + them * (d.Tu.Count - 1), d.A.H);
        for (int i = 0; i < d.Tu.Count; i++)
        {
            int den = i + 1 < d.Tu.Count ? (d.Tu[i][1] + d.Tu[i + 1][0]) / 2 - d.X0 : d.A.W;
            for (int y = 0; y < g.H; y++)
            {
                Buffer.BlockCopy(d.A.P, y * d.A.W + vt, g.P, y * g.W + vt + i * them, den - vt);
                if (i + 1 < d.Tu.Count) for (int x = 0; x < them; x++) g.P[y * g.W + den + i * them + x] = 255;
            }
            vt = den;
        }
        yield return new Viec { D = d, A = g, Tu = GIAN };
        for (int i = 0; i < d.Tu.Count; i++)
        {
            int a = Math.Max(0, d.Tu[i][0] - d.X0 - 3), b = Math.Min(d.A.W, d.Tu[i][1] - d.X0 + 3); const int LE = 20;
            var c = new Anh(b - a + 2 * LE, d.A.H);
            for (int y = 0; y < c.H; y++) for (int x = 0; x < c.W; x++) c.P[y * c.W + x] = x < LE || x >= LE + b - a ? (byte)255 : d.A.P[y * d.A.W + a + x - LE];
            yield return new Viec { D = d, A = c, Kieu = 8, Tu = i, Lech = a - LE };
        }
    }

    const int GIAN = 1000;

    static string Loi1(string s) { return Regex.Replace(s, @"^[\W_]+|[\W_]+$", ""); }
    static double DiemDong(List<Chu> ds) { return ds.Sum(c => c.Diem * c.S.Length) / Math.Max(1, ds.Sum(c => c.S.Length)) - (ds.Any(c => c.S.All(k => !char.IsLetterOrDigit(k))) ? 5 : 0); }

    static List<Chu> Bau(List<Viec> viec)
    {
        var ds = viec.Where(v => v.Tu < 0 && v.Ra.Count > 0).Select(v => v.Ra).ToList();
        // Bộ đọc đôi khi trả khung một chữ kéo trùm cả mấy chữ sau, xếp theo vị trí thì đảo chữ: cắt ở đầu chữ kế tiếp
        foreach (var r in ds) for (int i = 0; i + 1 < r.Count; i++) if (r[i + 1].X1 > r[i].X1) r[i].X2 = Math.Min(r[i].X2, r[i + 1].X1);
        if (viec.Count > 0 && viec[0].D.SoChu <= 3)
            return ds.Count == 0 ? new List<Chu>() : ds.OrderByDescending(r => Math.Max(0, r.Average(c => c.Diem) - (r.Any(c => c.S.All(k => !char.IsLetterOrDigit(k))) ? 60 : 0))).First();
        // Ghép các chữ đọc riêng thành một bản đọc, chỉ dùng khi bản đọc cả dòng bị dính chữ
        var rieng = viec.Where(v => v.Tu >= 0 && v.Tu < GIAN).OrderBy(v => v.Tu).ToList(); var gian = viec.FirstOrDefault(v => v.Tu == GIAN);
        if (rieng.Count > 0 && ds.All(r => r.Count < rieng.Count)) foreach (var r in new[] { gian.Ra, rieng.SelectMany(v => v.Ra).ToList() })
        {
            for (int i = 1; i < r.Count; i++) if (Loi1(r[i - 1].S) == "dụ" && Regex.IsMatch(r[i].S, "^[1Ilt|]{1,2}:$")) r[i].S = "1:";
            if (r.Count != rieng.Count && (r != gian.Ra || ds.Any(v => v.Count >= r.Count))) continue;
            if (r.Count == rieng.Count) for (int i = 0; i < r.Count; i++) { r[i].X1 = viec[0].D.Tu[i][0]; r[i].X2 = viec[0].D.Tu[i][1]; }
            // Một ký tự đứng riêng chỉ nhận ở cuối dòng, kẻo ngày tháng rời ra từng số
            if (r.Count(c => c.S.Any(char.IsLetter)) >= 2 && r.All(c => Loi1(c.S) != "" && (Loi1(c.S).Length == 1 && c == r[r.Count - 1] || Loi1(c.S).Length > 1 && (Loi1(c.S).All(char.IsDigit) || LaTieng(Loi1(c.S))))) && (ds.Count == 0 || DiemDong(r) > ds.Max(v => DiemDong(v)) - 15)) return r;
        }
        if (ds.Count == 0) return new List<Chu>();
        var nen = ds.OrderByDescending(DiemDong).First();
        var o = nen.Select(c => new List<Chu> { c }).ToList();
        foreach (var r in ds)
        {
            if (r == nen) continue;
            // Cùng chỗ trên dòng, cùng bề rộng thì là cùng một chữ
            for (int i = 0; i < nen.Count; i++)
            {
                var a = nen[i]; double rong = Math.Max(8, a.X2 - a.X1);
                var b = r.FirstOrDefault(c => Math.Abs(c.X1 - a.X1) < 0.3 * rong + 4 && Math.Abs(c.X2 - a.X2) < 0.3 * rong + 4);
                if (b != null) o[i].Add(b);
            }
        }
        Func<List<Chu>, string, double> diem = (x, s) => { string l = Loi1(s); return x.Where(c => c.S == s).Sum(c => c.Diem) / 100 - (l != "" && l.All(char.IsLetter) && !LaTieng(l) ? 0.2 * x.Count : 0); };
        var chon = o.Select(x => x.Select(c => c.S).OrderByDescending(s => diem(x, s)).First()).ToList();
        for (int lan = 0; lan < 2; lan++)
            for (int i = 0; i < o.Count; i++)
                if (o[i].Any(c => c.S != chon[i])) chon[i] = o[i].Select(c => c.S).OrderByDescending(s => diem(o[i], s) + 0.22 * (Math.Min(2, SoCap(i > 0 ? chon[i - 1] : "", s)) + Math.Min(2, SoCap(s, i + 1 < o.Count ? chon[i + 1] : "")))).First();
        return nen.Select((c, i) => new Chu { S = chon[i], X1 = c.X1, X2 = c.X2, Diem = o[i].Where(v => v.S == chon[i]).Max(v => v.Diem), Khop = o[i].Count > 1 && o[i].All(v => v.S == chon[i]) }).ToList();
    }

    // ---------- Cặp chữ hay đi liền nhau ----------
    static readonly Dictionary<string, int> Cap = DocCap();
    static readonly Dictionary<string, HashSet<string>> CungChu = Cap.Keys.SelectMany(k => k.Split(' ')).Distinct().GroupBy(BoDau).ToDictionary(g => g.Key, g => new HashSet<string>(g));
    static Dictionary<string, int> DocCap()
    {
        using (var r = new StreamReader(typeof(BoDoc).Assembly.GetManifestResourceStream("cap-chu.txt"), Encoding.UTF8))
            return r.ReadToEnd().Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(d => d.Trim().Split(' ')).ToDictionary(d => d[0] + " " + d[1], d => int.Parse(d[2]));
    }

    // Hai chữ cách nhau bằng dấu câu thì không thành cặp
    static int SoCap(string a, string b)
    {
        int n;
        if (a == "" || b == "" || !char.IsLetter(a[a.Length - 1]) || !char.IsLetter(b[0])) return 0;
        return Cap.TryGetValue(Loi1(a).ToLower() + " " + Loi1(b).ToLower(), out n) ? n : 0;
    }

    // Chữ không hợp với chữ hai bên, mà đổi dấu thì thành cụm quen: đổi, và ghi lại để người dùng xem
    static readonly Dictionary<string, string> CapTron = Cap.Where(c => c.Value >= 6).GroupBy(c => BoDau(c.Key)).Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => g.First().Key);

    static void SuaTheoCap(Dong d)
    {
        for (int i = 0; i + 1 < d.Ds.Count; i++)
        {
            string a = Loi1(d.Ds[i].S).ToLower(), b = Loi1(d.Ds[i + 1].S).ToLower(), moi;
            if (a == "" || b == "" || SoCap(d.Ds[i].S, d.Ds[i + 1].S) > 0 || !CapTron.TryGetValue(BoDau(a) + " " + BoDau(b), out moi)) continue;
            // Cả hai chữ cùng mất dấu, hoặc cùng viết hoa và mỗi chữ lệch ít: chữ hoa thì dấu dính vào thân nên hay đọc sai
            int k1 = KhacDau(a, moi.Split(' ')[0]), k2 = KhacDau(b, moi.Split(' ')[1]);
            bool hoa = a.Length > 1 && b.Length > 1 && d.Ds[i].S == d.Ds[i].S.ToUpper() && d.Ds[i + 1].S == d.Ds[i + 1].S.ToUpper();
            if (k1 == 0 || k2 == 0 || !(a == BoDau(a) && b == BoDau(b) || hoa && k1 <= 2 && k2 <= 2)) continue;
            string cu = d.Ds[i].S + " " + d.Ds[i + 1].S;
            if (ThayChu(d.Ds[i], moi.Split(' ')[0]) | ThayChu(d.Ds[i + 1], moi.Split(' ')[1])) d.Nghi += (d.Nghi == "" ? "" : ", ") + "đã sửa từ: " + cu;
        }
        for (int i = 0; i < d.Ds.Count; i++)
        {
            var c = d.Ds[i]; c.S = SuaMa(c.S);
            if (i > 0 && Regex.IsMatch(c.S, "^[Ilt|]:$") && Loi1(d.Ds[i - 1].S) == "dụ") c.S = "1:";
            string l = Loi1(c.S).ToLower(), tr = i > 0 ? d.Ds[i - 1].S : "", sa = i + 1 < d.Ds.Count ? d.Ds[i + 1].S : ""; HashSet<string> cung;
            var vd = i == 0 ? Regex.Match(BoDau(c.S.ToLower()), @"^vidu+([\dil|t])?:$") : Match.Empty;                // "Ví dụ 1:" dính liền vì khe quá hẹp
            if (vd.Success) { string so = vd.Groups[1].Value; c.S = "Ví dụ" + (so == "" ? "" : " " + (char.IsDigit(so, 0) ? so : "1")) + ":"; continue; }
            if (i == 0 && BoDau(c.S) == "vi" && Loi1(sa) == "dụ") { c.S = "Ví"; continue; }
            if (i == 0 && Regex.IsMatch(c.S, @"^V[^\s]{0,2}v$")) { c.S = "V/v"; continue; }                 // không tiếng Việt nào kết thúc bằng v
            if (l == "" || !l.All(char.IsLetter) || !CungChu.TryGetValue(BoDau(l), out cung)) continue;
            Func<string, int> diem = s => SoCap(tr, s) + (char.IsLetter(c.S[c.S.Length - 1]) ? SoCap(s, sa) : 0);
            // Chữ thường mà lần nào cũng đọc ra như nhau thì tin: "các thầy, cô quan tâm" không phải "cơ quan". Chữ hoa thì bộ đọc hay sai dấu cả ba lần.
            if (!char.IsLetter(c.S[0]) || diem(l) > 0 || c.Khop && c.Diem >= 70 && !(c.S.Length > 1 && c.S == c.S.ToUpper())) continue;
            var x = cung.Where(s => s != l).Select(s => new { s, n = diem(s) }).OrderByDescending(v => v.n).ToList();
            if (x.Count == 0 || x[0].n < 3 || x.Count > 1 && x[1].n * 4 > x[0].n || KhacDau(l, x[0].s) > (x[0].n >= 6 ? 3 : 2)) continue;
            string cu = c.S;
            if (ThayChu(c, x[0].s)) { c.Diem = Math.Max(c.Diem, 80); d.Nghi += (d.Nghi == "" ? "" : ", ") + "đã sửa từ: " + cu; }
        }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr LoadLibraryEx(string s, IntPtr h, uint co);
    const string T = "libtesseract-5.dll"; const CallingConvention C = CallingConvention.Cdecl;
    [DllImport(T, CallingConvention = C)] static extern IntPtr TessBaseAPICreate();
    [DllImport(T, CallingConvention = C)] static extern void TessBaseAPIDelete(IntPtr h);
    [DllImport(T, CallingConvention = C, CharSet = CharSet.Ansi)] static extern int TessBaseAPIInit5(IntPtr h, byte[] d, int n, string ngu, int mode, IntPtr c, int soC, IntPtr k, IntPtr v, UIntPtr soV, int khong);
    [DllImport(T, CallingConvention = C)] static extern void TessBaseAPISetPageSegMode(IntPtr h, int m);
    [DllImport(T, CallingConvention = C)] static extern void TessBaseAPISetImage(IntPtr h, byte[] d, int w, int c, int soByte, int hang);
    [DllImport(T, CallingConvention = C)] static extern void TessBaseAPISetSourceResolution(IntPtr h, int dpi);
    [DllImport(T, CallingConvention = C)] static extern IntPtr TessBaseAPIGetTsvText(IntPtr h, int trang);
    [DllImport(T, CallingConvention = C)] static extern void TessBaseAPIClear(IntPtr h);
    [DllImport(T, CallingConvention = C)] static extern void TessDeleteText(IntPtr s);

    static void TrongTienTrinh(List<Viec> ds)
    {
        IntPtr h = TessBaseAPICreate();
        try
        {
            if (TessBaseAPIInit5(h, duLieu, duLieu.Length, "vie", 1, IntPtr.Zero, 0, IntPtr.Zero, IntPtr.Zero, UIntPtr.Zero, 0) != 0) throw new Loi("Không mở được dữ liệu tiếng Việt. Cài lại ND30 bản đầy đủ.");
            foreach (var v in ds)
            {
                TessBaseAPISetPageSegMode(h, v.Kieu);
                TessBaseAPISetImage(h, v.A.P, v.A.W, v.A.H, 1, v.A.W);
                TessBaseAPISetSourceResolution(h, 300);
                IntPtr s = TessBaseAPIGetTsvText(h, 0);
                if (s == IntPtr.Zero) continue;
                int n = 0; while (Marshal.ReadByte(s, n) != 0) n++;
                var b = new byte[n]; Marshal.Copy(s, b, 0, n); TessDeleteText(s);
                NhanTsv(Encoding.UTF8.GetString(b), i => v);
                TessBaseAPIClear(h);
            }
        }
        finally { TessBaseAPIDelete(h); }
    }

    // Word 32 bit không nạp được thư viện 64 bit, nên gọi tesseract.exe với danh sách ảnh dòng, mỗi kiểu đọc một lần
    static void NgoaiTienTrinh(List<Viec> tat)
    {
        foreach (var nhom in tat.GroupBy(v => v.Kieu))
        {
            var ds = nhom.ToList();
            string tam = Path.Combine(Path.GetTempPath(), "nd30-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tam);
            try
            {
                for (int i = 0; i < ds.Count; i++) using (var b = Nan.RaBitmap(ds[i].A)) b.Save(Path.Combine(tam, i + ".png"), ImageFormat.Png);
                File.WriteAllLines(Path.Combine(tam, "ds"), Enumerable.Range(0, ds.Count).Select(i => i + ".png"));
                var p = new ProcessStartInfo(Path.Combine(DAY, "tesseract", "tesseract.exe"), "ds stdout -l vie --dpi 300 --psm " + nhom.Key + " -c tessedit_create_tsv=1")
                { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = tam, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8 };
                p.EnvironmentVariables["OMP_THREAD_LIMIT"] = "1"; p.EnvironmentVariables["TESSDATA_PREFIX"] = Path.Combine(DAY, "tessdata");
                using (var t = Process.Start(p))
                {
                    var chu = t.StandardOutput.ReadToEndAsync(); var loi = t.StandardError.ReadToEndAsync();
                    if (!t.WaitForExit(180000)) { t.Kill(); throw new Loi("Đọc ảnh quá lâu nên đã dừng. Thử ảnh rõ hơn."); }
                    if (t.ExitCode != 0) throw new Loi("Bộ đọc chữ báo lỗi: " + loi.Result.Trim());
                    NhanTsv(chu.Result, i => ds[i - 1]);
                }
            }
            finally { try { Directory.Delete(tam, true); } catch (IOException) { } }
        }
    }

    static void NhanTsv(string tsv, Func<int, Viec> cua)
    {
        foreach (string hang in tsv.Split('\n'))
        {
            var c = hang.TrimEnd('\r').Split('\t');
            if (c.Length < 12 || c[0] != "5") continue;
            string s = c[11].Trim().Normalize(NormalizationForm.FormC).Replace('\u00D0', '\u0110');     // Ð của tiếng Iceland nhìn giống Đ
            s = Regex.Replace(s, "/?[\u2044\u2215]/?", "/");                                          // gạch phân số nhìn giống "/", làm cả ngày tháng bị coi là rác
            if (s == "") continue;
            var v = cua(int.Parse(c[1])); int x = int.Parse(c[6]), goc = v.D.X0 + v.Lech;
            v.Ra.Add(new Chu { S = s, Diem = double.Parse(c[10], CultureInfo.InvariantCulture), X1 = goc + (int)(x / v.Co), X2 = goc + (int)((x + int.Parse(c[8])) / v.Co) });
        }
    }

    // ---------- Chữ nào đáng ngờ ----------
    static readonly HashSet<string> SauDe = new HashSet<string>("nghị xuất án tài cương ra cập cao phòng mục bạt cử thi bài đạt tên thám".Split(' '));
    static readonly HashSet<string> HayNham = new HashSet<string>("kiềm thề tồng bán phú chí ĐÓC TÍNH TRƯỚNG".Split(' '));
    // Âm tiết tiếng Việt: phụ âm đầu + vần. Chữ không ghép được theo bảng này gần như chắc là đọc sai hoặc viết tay.
    static readonly Regex AmTiet = new Regex("^(b|ch|c|d|đ|gh|gi|g|h|kh|k|l|m|ngh|ng|nh|n|ph|p|qu|r|s|th|tr|t|v|x)?(a|ac|ach|ai|am|an|ang|anh|ao|ap|at|au|ay|ăc|ăm|ăn|ăng|ăp|ăt|âc|âm|ân|âng|âp|ât|âu|ây|e|ec|em|en|eng|eo|ep|et|ê|êch|êm|ên|êng|ênh|êp|êt|êu|i|ia|ich|iêc|iêm|iên|iêng|iêp|iêt|iêu|im|in|inh|ip|it|iu|o|oa|oac|oach|oai|oam|oan|oang|oanh|oao|oap|oat|oay|oăc|oăm|oăn|oăng|oăt|oc|oe|oen|oeo|oet|oi|om|on|ong|oong|oc|op|ot|ô|ôc|ôi|ôm|ôn|ông|ôp|ôt|ơ|ơi|ơm|ơn|ơp|ơt|u|ua|uân|uâng|uât|uây|uc|uê|uêch|uênh|ui|um|un|ung|uôc|uôi|uôm|uôn|uông|uôt|up|ut|uơ|uy|uya|uych|uyên|uyêt|uynh|uyp|uyt|uyu|ư|ưa|ưc|ưi|ưm|ưn|ưng|ươc|ươi|ươm|ươn|ương|ươp|ươt|ươu|ưt|ưu|y|ych|yêm|yên|yêng|yêt|yêu|ynh|yt)$", RegexOptions.Compiled);

    public static bool LaTieng(string s)
    {
        s = Regex.Replace(s.ToLowerInvariant().Normalize(NormalizationForm.FormD), "[\u0300\u0301\u0303\u0309\u0323]", "").Normalize(NormalizationForm.FormC);
        return s.Length > 0 && AmTiet.IsMatch(s);
    }

    // 0 là ổn, 1 là nên xem, 2 là rác
    static int Ngo(Chu c)
    {
        string s = c.S.Trim(",.;:!?()[]\"'“”‘’…-–/|".ToCharArray());
        if (s == "") return c.S.All(k => ",.;:!?()\"“”…-–/".IndexOf(k) >= 0) ? (c.Diem < 40 ? 2 : 0) : 2;
        // Đủ dạng ngày/tháng/năm thì không phải rác dù điểm thấp: giữ lại và nhắc xem, chữ điền tay trên hàng chấm vẫn bị bỏ ở XetChu
        if (Regex.IsMatch(s, @"^(0?[1-9]|[12]\d|3[01])/(0?[1-9]|1[0-2])/(19|20)\d\d$")) return 1;
        if (s.Any(char.IsDigit)) return Regex.IsMatch(s, @"^[\dA-ZĐa-zđƯ.,/:%\-–&()]+$") ? (c.Diem < 45 ? 2 : 1) : 2;
        if (s.Split('/', '-', '–').All(p => p == "" || LaTieng(p))) return c.Diem < 30 ? 2 : c.Diem < 80 ? 1 : 0;
        if (Regex.IsMatch(s, @"^[A-ZĐƯ&/.,\-]{1,10}$")) return c.Diem < 50 ? 2 : c.Diem < 85 ? 1 : 0;       // chữ viết tắt
        return c.Diem < 65 ? 2 : 1;
    }

    // Bộ đọc hay nhầm dấu của các cụm quen thuộc trong văn bản hành chính. So khi đã bỏ hết dấu, chỉ nhận cụm không có nghĩa khác.
    static readonly Dictionary<string, string> Quen = ("cộng hòa|hòa xã|xã hội|hội chủ|chủ nghĩa|nghĩa việt|việt nam|độc lập|hạnh phúc|ủy ban|nhân dân|kiểm tra|tổng hợp|huấn luyện|hướng dẫn|thực hiện|quyết định|nghị định|nghị quyết|kế hoạch|báo cáo|"
        + "thể thức|kỹ thuật|văn bản|đơn vị|trưởng phòng|trưởng khoa|phó trưởng|giám đốc|hiệu trưởng|đề nghị|đề xuất|triển khai|tổ chức|trách nhiệm|nhiệm vụ|quản lý|kính gửi|nơi nhận|căn cứ|điều khoản|hiệu lực|thi hành|"
        + "giải quyết|giải thể|chuyên môn|nghiệp vụ|hồ sơ|đối chiếu|kiến nghị|tổng cục|chủ tịch|chủ nhiệm|thủ trưởng|thủ tướng|chính phủ|bộ trưởng|địa chỉ|điện thoại|số điện|liên hệ|cảm ơn|trân trọng|phụ trách|cán bộ|giảng viên|sinh viên|"
        + "tỉnh ủy|đảng ủy|đảng viên|chi bộ|ngành nghề|thời gian|địa điểm|kinh phí|thành lập|thành phần|thành viên|quy định|quy chế|phê duyệt|chỉ đạo|chỉ thị|lưu trữ|hoàn thành|bảo đảm|đảm bảo|phát triển|đào tạo|giáo dục|tổ trưởng|tổ phó|tổ kiểm|kể từ|sơ gốc|nguồn chi|ủy viên|bản sao|trung đội|đại đội|tiểu đoàn")
        .Split('|').ToDictionary(BoDau);

    public static string BoDau(string s) { return new string(s.ToLowerInvariant().Replace('đ', 'd').Normalize(NormalizationForm.FormD).Where(c => c < 0x300 || c > 0x36F).ToArray()); }

    // Thay chữ mà giữ kiểu hoa thường và dấu câu hai bên
    static bool ThayChu(Chu c, string moi)
    {
        var m = Regex.Match(c.S, @"^(\W*)(\w+)(\W*)$");
        if (!m.Success || m.Groups[2].Value.ToLower() == moi) return false;
        string cu = m.Groups[2].Value;
        c.S = m.Groups[1].Value + (cu.Length > 1 && cu == cu.ToUpper() ? moi.ToUpper() : char.IsUpper(cu[0]) ? char.ToUpper(moi[0]) + moi.Substring(1) : moi) + m.Groups[3].Value;
        return true;
    }

    // Số dấu khác nhau giữa hai chữ: thay một dấu là 2, thừa hay thiếu một dấu là 1
    static int KhacDau(string a, string b)
    {
        Func<string, List<string>> dau = x =>
        {
            var kq = new List<string>(); int vt = -1;
            foreach (char c in x.ToLowerInvariant().Replace("đ", "d\u0335").Normalize(NormalizationForm.FormD)) if (c >= 0x300 && c <= 0x36F) kq.Add(vt + "" + c); else vt++;
            return kq;
        };
        var p = dau(a); var q = dau(b);
        return p.Except(q).Count() + q.Except(p).Count();
    }

    // Chữ hay đứng ngay sau "để", và chữ đứng trước "đề" trong "vấn đề", "chủ đề"
    static readonly HashSet<string> SauDeHoi = new HashSet<string>("tổng được thực đảm bảo phục triển các có làm xử giải xem nâng tạo theo kịp báo biết tham hoàn góp trình thống tiếp giúp tránh".Split(' '));
    static readonly HashSet<string> TruocDe = new HashSet<string>("vấn chủ đầu tiêu chuyên mệnh đặt dàn nan luận nhan tựa số câu ra theo".Split(' '));

    // Sửa nhầm chữ đúng thì hại hơn để nguyên chữ sai, nên chỉ sửa khi cả cụm lệch đúng một dấu
    static void SuaQuen(Dong d, List<string> nghi)
    {
        Func<int, string> tron = i => Regex.Replace(d.Ds[i].S.ToLower(), @"^\W+|\W+$", "");
        Func<int, string> cum = i => { string t; return Regex.IsMatch(d.Ds[i].S, @"\w$") && Regex.IsMatch(d.Ds[i + 1].S, @"^\w") && Quen.TryGetValue(BoDau(tron(i)) + " " + BoDau(tron(i + 1)), out t) ? t : null; };
        var chot = new HashSet<int>();
        for (int i = 0; i + 1 < d.Ds.Count; i++) if (cum(i) == tron(i) + " " + tron(i + 1)) { chot.Add(i); chot.Add(i + 1); }
        for (int i = 0; i + 1 < d.Ds.Count; i++)
        {
            Chu a = d.Ds[i], b = d.Ds[i + 1]; string dung = cum(i), cu = a.S + " " + b.S;
            if (dung != null)
            {
                var t = dung.Split(' '); int ka = KhacDau(tron(i), t[0]), kb = KhacDau(tron(i + 1), t[1]);
                if (ka + kb == 0 || ka + kb > 2 || (ka > 0 && (kb > 0 || chot.Contains(i) || tron(i) == "trường")) || (kb > 0 && (chot.Contains(i + 1) || tron(i + 1) == "trường"))) continue;
                if (ThayChu(a, t[0]) | ThayChu(b, t[1])) nghi.Add("đã sửa từ: " + cu);
            }
            else if (a.S == "đề" && i > 0 && !TruocDe.Contains(tron(i - 1)) && SauDeHoi.Contains(tron(i + 1))) { a.S = "để"; nghi.Add("đã sửa từ: " + cu); }
        }
    }

    // Chỉ để thử: đưa một câu qua phần sửa dấu
    // Ký hiệu và ngày tháng chỉ có một cách viết đúng
    static string SuaMa(string s)
    {
        s = Regex.Replace(s, @"(?<=\d/)QD(?=-)", "QĐ");
        s = Regex.Replace(s, @"(?<=/\d{4}/)N[D0O](?=-)|(?<=\d/)N[D0O](?=-CP)", "NĐ");
        s = Regex.Replace(s, @"(?<=/\d{4}/NĐ-)\(['’‘]?P", "CP");
        return Regex.Replace(s, @"^(0?[1-9]|[12]\d|3[01])[:/](0?[1-9]|1[0-2])[:/]((?:19|20)\d\d)(?=\W*$)", "$1/$2/$3");
    }

    // Trong khối tiêu đề, dòng chỉ có "…… /SYT-VP" là dòng số: chữ "Số:" bị nét bút của con số chèn vào nên đọc hỏng
    public static void SuaDongSo(Dong d)
    {
        var m = Regex.Match(d.ToString(), @"^(?!Số)\S{0,5}\s*(……|\d+)\s*(/[A-ZĐ]{2,}[A-ZĐ&-]*)$");
        if (!m.Success) return;
        d.Nghi = "chữ “Số:” đọc không rõ" + (d.Nghi == "" ? "" : ", " + d.Nghi); d.Co = 14;
        d.Ds = new List<Chu> { new Chu { S = "Số:", Diem = 50, X1 = d.X1, X2 = d.X1 }, new Chu { S = m.Groups[1].Value + m.Groups[2].Value, Diem = 50, X1 = d.X1 + 1, X2 = d.X2, Xem = true } };
    }

    public static string ThuSua(string cau)
    {
        var d = new Dong(); d.Ds.AddRange(cau.Split(' ').Select(s => new Chu { S = s, Diem = 90 }));
        SuaQuen(d, new List<string>());
        foreach (var c in d.Ds) c.S = SuaMa(c.S);
        SuaDongSo(d);
        return d.ToString();
    }

    static void XetChu(Dong d)
    {
        // Mẩu chấm chấm còn sót giữa các nét bút
        foreach (var c in d.Ds.ToList())
        {
            if (!Regex.IsMatch(c.S, @"[.…·]{4,}|^[.…·]{2,}$")) continue;
            string s = Regex.Replace(c.S, @"[.…·]{4,}|^[.…·]{2,}$", "");
            d.Trong.Add(new[] { s == "" ? c.X1 : (c.X1 + c.X2) / 2, c.X2, 1 });
            if (s == "") d.Ds.Remove(c); else c.S = s;
        }
        // Nét bút cắt hàng chấm chấm thành nhiều mẩu: giữa hai mẩu không có chữ in chắc chắn thì vẫn là một chỗ điền
        Func<Chu, double, bool> chac = (c, muc) => Ngo(c) == 0 && c.Diem >= muc && c.S.Count(char.IsLetter) >= 2;
        var mau = d.Trong.Where(v => v[2] == 1).OrderBy(v => v[0]).ToList();
        for (int i = 0; i + 1 < mau.Count; )
        {
            int a = mau[i][1], b = mau[i + 1][0], cao = Math.Max(20, d.Cao);
            if (b - a < 12 * cao && !d.Ds.Any(c => (c.X1 + c.X2) / 2 > a && (c.X1 + c.X2) / 2 < b && chac(c, 85))) { mau[i][1] = Math.Max(a, mau[i + 1][1]); d.Trong.Remove(mau[i + 1]); mau.RemoveAt(i + 1); }
            else i++;
        }
        // Chữ nằm trên chỗ chấm chấm mà không thật chắc là chữ điền tay
        var bo = d.Ds.Where(c => d.Trong.Any(v => v[2] == 1 && (c.X1 + c.X2) / 2 > v[0] && (c.X1 + c.X2) / 2 < v[1]) && !chac(c, 93)).ToList();
        // Dòng khuôn "- Lưu: VT", "Số: 12/..." và cụm quen đọc ra đúng từng dấu thì là chữ in, dù ảnh mờ làm điểm thấp
        var khuon = new HashSet<Chu>();
        if (Regex.IsMatch(d.ToString(), @"^(-\s*Lưu\s*:\s*VT\b|Số\s*:\s*\d+\s*/?\s*[A-ZĐ])")) khuon.UnionWith(d.Ds);
        for (int i = 0; i + 1 < d.Ds.Count; i++)
        {
            string a = d.Ds[i].S.ToLower(), b = d.Ds[i + 1].S.ToLower().TrimEnd(",.;:".ToCharArray()), t;
            if (Quen.TryGetValue(BoDau(a + " " + b), out t) && t == a + " " + b) { khuon.Add(d.Ds[i]); khuon.Add(d.Ds[i + 1]); }
        }
        khuon.ExceptWith(bo);
        // Các chữ đứng đều trên một đường, không có mực màu hay chấm chấm: là chữ in, đọc chưa chắc thì nhắc xem chứ không xóa
        bool chuIn = d.Trong.All(v => v[2] == 0) && KieuChu.DeuDong(d);
        Func<Chu, bool> rac = c => !chuIn && Ngo(c) == 2 && !khuon.Contains(c);
        // Ba chữ rác liền nhau, hoặc quá nửa dòng là rác: viết tay, chữ ký, hoa văn
        for (int i = 0; i < d.Ds.Count; )
        {
            int j = i; while (j < d.Ds.Count && rac(d.Ds[j])) j++;
            if (j - i >= 3) { bo.AddRange(d.Ds.GetRange(i, j - i)); d.Trong.Add(new[] { d.Ds[i].X1, d.Ds[j - 1].X2, 1 }); }
            i = Math.Max(j, i + 1);
        }
        if (d.Ds.Count > 0 && d.Ds.Where(rac).Sum(c => c.S.Length) > 0.5 * d.Ds.Sum(c => c.S.Length)) 
        {
            // Trong dòng nhiều rác chỉ giữ chữ thật chắc
            var giu = d.Ds.Where(c => khuon.Contains(c) || (Ngo(c) == 0 && c.Diem >= 88 && c.S.Count(char.IsLetter) >= 2)).ToList();
            if (giu.Count < 2) giu.Clear();
            bo.AddRange(d.Ds.Except(giu));
            // Vài ký tự rác không kèm chỗ điền nào: vết bẩn, mép giấy
            if (giu.Count == 0 && d.Trong.Count == 0 && d.Ds.Sum(c => c.S.Count(char.IsLetterOrDigit)) <= 3) { d.Ds.Clear(); d.May = ""; return; }
            if (giu.Count == 0) d.Trong.Clear();
            foreach (var c in d.Ds.Except(giu)) d.Trong.Add(new[] { c.X1, c.X2, 1 });
        }
        bo = bo.Distinct().ToList();
        d.May = string.Join(" ", bo.OrderBy(c => c.X1).Select(c => c.S));
        d.Ds = d.Ds.Except(bo).Where(c => c.S.Any(char.IsLetterOrDigit) || c.S.All(k => ",.;:!?()\"“”…-–/+".IndexOf(k) >= 0)).OrderBy(c => c.X1).ToList();

        // Một hai mẩu lẻ đọc kém ngoài bảng là dấu rơi hoặc vết bẩn
        if (d.Vung == 0 && d.Trong.Count == 0 && d.Khoi.Count <= 3 && !d.Ds.Any(c => c.S.Any(char.IsDigit)) && d.Ds.All(c => c.Diem < 85)) { d.Ds.Clear(); return; }
        var nghi = d.Nghi == "" ? new List<string>() : new List<string> { d.Nghi };
        // Bộ đọc hay nuốt dấu cách sau dấu phẩy: "phút,ngày", "VT,HC."
        foreach (var c in d.Ds) c.S = Regex.Replace(c.S, @"(?<=[\p{L}]{2})([,;:])(?=\p{L}{2})", "$1 ");
        if (d.Ds.Count > 0) d.Ds[0].S = Regex.Replace(d.Ds[0].S, @"^-(?=\p{L})", "- ");           // "-Lưu: VT"
        // "gIỜ": chữ in thường mà bộ đọc trả về lẫn hoa
        foreach (var c in d.Ds) if (Regex.IsMatch(c.S, @"^\p{Ll}+\p{Lu}") && LaTieng(c.S.Trim(",.;:".ToCharArray()))) c.S = c.S.ToLower();
        SuaQuen(d, nghi);
        for (int i = 0; i < d.Ds.Count; i++)
        {
            string s = d.Ds[i].S, sau = i + 1 < d.Ds.Count ? d.Ds[i + 1].S.ToLower().Trim(',', '.', ';') : "";
            if (Ngo(d.Ds[i]) > 0 || HayNham.Contains(s.Trim(',', '.', ';')) || (s.ToLower() == "đề" && sau != "" && !SauDe.Contains(sau))) nghi.Add(s);
            // Tô trong văn bản: chữ đọc chưa chắc mà cũng không thành cụm quen với chữ bên cạnh. Còn lại chỉ nhắc trong khung, kẻo vàng cả trang.
            d.Ds[i].Xem = s.Any(char.IsLetterOrDigit) && Ngo(d.Ds[i]) > 0 && d.Ds[i].Diem < 80 && SoCap(i > 0 ? d.Ds[i - 1].S : "", s) + SoCap(s, i + 1 < d.Ds.Count ? d.Ds[i + 1].S : "") == 0;
        }
        // Chỗ điền tay thành "……" để người dùng gõ vào, không ghi chữ máy đoán bừa
        var cho = new List<int[]>();
        foreach (var v in d.Trong.OrderBy(v => v[0]))
        {
            int phu = d.Ds.Sum(c => Math.Max(0, Math.Min(c.X2, v[1]) - Math.Max(c.X1, v[0])));
            if (phu > 0.5 * (v[1] - v[0])) continue;                          // bút ký đè lên chữ in vẫn đọc được
            var truoc = cho.LastOrDefault();
            if (truoc != null && !d.Ds.Any(c => (c.X1 + c.X2) / 2 > truoc[0] && (c.X1 + c.X2) / 2 < v[1])) truoc[1] = Math.Max(truoc[1], v[1]); else cho.Add(new[] { v[0], v[1] });
        }
        foreach (var v in cho) d.Ds.Add(new Chu { S = "……", Diem = 100, X1 = v[0], X2 = v[1] });
        d.Ds = d.Ds.OrderBy(c => c.X1 + c.X2).ToList();
        if (cho.Count > 0) nghi.Insert(0, "viết tay hoặc bỏ trống" + (d.May != "" ? ", máy đoán: " + d.May : ""));
        d.Nghi = string.Join(", ", nghi);
    }

    static bool Chac(Chu k) { return k.Diem >= 60 && k.S.Count(char.IsLetter) >= 2 && LaTieng(k.S.Trim(",.;:()/-".ToCharArray())); }
    public static int SoChac(IEnumerable<Dong> ds) { return ds.SelectMany(d => d.Ds).Count(Chac); }

    public static double DoTin(IEnumerable<Dong> ds)
    {
        var c = ds.SelectMany(d => d.Ds).Where(k => k.S != "……").ToList();
        // Tỷ lệ ký tự nằm trong âm tiết tiếng Việt rõ ràng. Trang nằm ngang đọc ra toàn mẩu lẻ và số.
        return c.Count < 5 ? 0 : 100.0 * c.Where(Chac).Sum(k => k.S.Length) / c.Sum(k => k.S.Length);
    }
}
