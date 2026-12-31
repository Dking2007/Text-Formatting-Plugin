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
        var phan = Enumerable.Range(0, luong).Select(i => dong.Where((d, j) => j % luong == i).ToList()).Where(p => p.Count > 0).ToList();
        if (Environment.Is64BitProcess)
        {
            lock (khoa)
            {
                if (duLieu == null) duLieu = File.ReadAllBytes(vie);
                // Đọc thẳng trong tiến trình, không mở chương trình khác. Cờ 8: tìm thư viện phụ ở cạnh file này.
                if (LoadLibraryEx(dll, IntPtr.Zero, 8) == IntPtr.Zero) throw new Loi("Không nạp được bộ đọc chữ, có thể máy đang chặn. Hỏi bộ phận CNTT.");
            }
            Parallel.ForEach(phan, new ParallelOptions { MaxDegreeOfParallelism = luong }, TrongTienTrinh);
        }
        else Parallel.ForEach(phan, new ParallelOptions { MaxDegreeOfParallelism = luong }, NgoaiTienTrinh);
        foreach (var d in dong) { XetChu(d); d.Dai = null; d.Khoi = null; }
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

    static void TrongTienTrinh(List<Dong> ds)
    {
        IntPtr h = TessBaseAPICreate();
        try
        {
            if (TessBaseAPIInit5(h, duLieu, duLieu.Length, "vie", 1, IntPtr.Zero, 0, IntPtr.Zero, IntPtr.Zero, UIntPtr.Zero, 0) != 0) throw new Loi("Không mở được dữ liệu tiếng Việt. Cài lại ND30 bản đầy đủ.");
            foreach (var d in ds)
            {
                foreach (var dai in d.Dai)
                {
                    // Cụm một hai chữ như số thứ tự rất dễ đọc sai: đọc theo ba kiểu, lấy kiểu chắc nhất
                    var tot = new List<Chu>(); double diem = -1;
                    foreach (int kieu in dai.SoChu <= 3 ? new[] { 7, 8, 10 } : new[] { 7, 13 })
                    {
                        if (kieu == 13 && diem >= 0) break;                      // kiểu 7 đôi khi trả về dòng trống
                        TessBaseAPISetPageSegMode(h, kieu);
                        TessBaseAPISetImage(h, dai.A.P, dai.A.W, dai.A.H, 1, dai.A.W);
                        TessBaseAPISetSourceResolution(h, 300);
                        IntPtr s = TessBaseAPIGetTsvText(h, 0);
                        if (s == IntPtr.Zero) continue;
                        int n = 0; while (Marshal.ReadByte(s, n) != 0) n++;
                        var b = new byte[n]; Marshal.Copy(s, b, 0, n); TessDeleteText(s);
                        var ra = NhanTsv(Encoding.UTF8.GetString(b), i => dai).Select(v => v.Value).ToList();
                        TessBaseAPIClear(h);
                        if (ra.Count == 0) continue;
                        double t = Math.Max(0, ra.Average(c => c.Diem) - (ra.Any(c => c.S.All(k => !char.IsLetterOrDigit(k))) ? 60 : 0));
                        if (t > diem) { diem = t; tot = ra; }
                    }
                    d.Ds.AddRange(tot);
                }
            }
        }
        finally { TessBaseAPIDelete(h); }
    }

    // Word 32 bit không nạp được thư viện 64 bit, nên gọi tesseract.exe với danh sách ảnh dòng
    static void NgoaiTienTrinh(List<Dong> ds)
    {
        var dai = ds.SelectMany(d => d.Dai.Select(v => new { d, v })).ToList();
        if (dai.Count == 0) return;
        string tam = Path.Combine(Path.GetTempPath(), "nd30-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tam);
        try
        {
            for (int i = 0; i < dai.Count; i++) using (var b = Nan.RaBitmap(dai[i].v.A)) b.Save(Path.Combine(tam, i + ".png"), ImageFormat.Png);
            File.WriteAllLines(Path.Combine(tam, "ds"), Enumerable.Range(0, dai.Count).Select(i => i + ".png"));
            var p = new ProcessStartInfo(Path.Combine(DAY, "tesseract", "tesseract.exe"), "ds stdout -l vie --dpi 300 --psm 7 -c tessedit_create_tsv=1")
            { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = tam, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8 };
            p.EnvironmentVariables["OMP_THREAD_LIMIT"] = "1"; p.EnvironmentVariables["TESSDATA_PREFIX"] = Path.Combine(DAY, "tessdata");
            using (var t = Process.Start(p))
            {
                var chu = t.StandardOutput.ReadToEndAsync(); var loi = t.StandardError.ReadToEndAsync();
                if (!t.WaitForExit(180000)) { t.Kill(); throw new Loi("Đọc ảnh quá lâu nên đã dừng. Thử ảnh rõ hơn."); }
                if (t.ExitCode != 0) throw new Loi("Bộ đọc chữ báo lỗi: " + loi.Result.Trim());
                foreach (var k in NhanTsv(chu.Result, i => dai[i - 1].v)) dai.First(v => v.v == k.Key).d.Ds.Add(k.Value);
            }
        }
        finally { try { Directory.Delete(tam, true); } catch (IOException) { } }
    }

    static List<KeyValuePair<Dai, Chu>> NhanTsv(string tsv, Func<int, Dai> cua)
    {
        var kq = new List<KeyValuePair<Dai, Chu>>();
        foreach (string hang in tsv.Split('\n'))
        {
            var c = hang.TrimEnd('\r').Split('\t');
            if (c.Length < 12 || c[0] != "5") continue;
            string s = c[11].Trim().Normalize(NormalizationForm.FormC).Replace('\u00D0', '\u0110');     // Ð của tiếng Iceland nhìn giống Đ
            s = Regex.Replace(s, "/?[\u2044\u2215]/?", "/");                                          // gạch phân số nhìn giống "/", làm cả ngày tháng bị coi là rác
            if (s == "") continue;
            var d = cua(int.Parse(c[1])); int x = int.Parse(c[6]) + d.X0;
            kq.Add(new KeyValuePair<Dai, Chu>(d, new Chu { S = s, Diem = double.Parse(c[10], CultureInfo.InvariantCulture), X1 = x, X2 = x + int.Parse(c[8]) }));
        }
        return kq;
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

    static string BoDau(string s) { return new string(s.ToLowerInvariant().Replace('đ', 'd').Normalize(NormalizationForm.FormD).Where(c => c < 0x300 || c > 0x36F).ToArray()); }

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
    public static string ThuSua(string cau)
    {
        var d = new Dong(); d.Ds.AddRange(cau.Split(' ').Select(s => new Chu { S = s, Diem = 90 }));
        SuaQuen(d, new List<string>());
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
        Func<Chu, bool> rac = c => Ngo(c) == 2 && !khuon.Contains(c);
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
        var nghi = new List<string>();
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

    public static double DoTin(IEnumerable<Dong> ds)
    {
        var c = ds.SelectMany(d => d.Ds).Where(k => k.S != "……").ToList();
        // Tỷ lệ ký tự nằm trong âm tiết tiếng Việt rõ ràng. Trang nằm ngang đọc ra toàn mẩu lẻ và số.
        return c.Count < 5 ? 0 : 100.0 * c.Where(k => k.Diem >= 60 && k.S.Count(char.IsLetter) >= 2 && LaTieng(k.S.Trim(",.;:()/-".ToCharArray()))).Sum(k => k.S.Length) / c.Sum(k => k.S.Length);
    }
}
