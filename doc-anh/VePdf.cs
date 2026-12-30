// Vẽ trang PDF thành ảnh bằng CPU. Cách vẽ thường của Windows dùng card đồ họa; trong Word, cách đó làm tiến trình Word kẹt lại sau khi đóng.
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using Windows.Data.Pdf;

[ComImport, Guid("7d9dcd91-d277-4947-8527-07a0daeda94a"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IPdfRendererNative
{
    void RenderPageToSurface([MarshalAs(UnmanagedType.IUnknown)] object trang, IntPtr mat, Point goc, ref VePdf.ThamSo t);
    void RenderPageToDeviceContext([MarshalAs(UnmanagedType.IUnknown)] object trang, IntPtr dc, ref VePdf.ThamSo t);
}

static class VePdf
{
    [StructLayout(LayoutKind.Sequential)] internal struct ThamSo { public float X1, Y1, X2, Y2; public uint Rong, Cao; public float R, G, B, A; public byte BoTuongPhan; }
    [StructLayout(LayoutKind.Sequential)] struct MoTa { public uint Rong, Cao, Muc, Lop, Kieu, Mau, ChatMau, Dung, Gan, Cpu, Khac; }
    [StructLayout(LayoutKind.Sequential)] struct Vung { public IntPtr P; public uint Hang, Sau; }

    [DllImport("d3d11.dll")] static extern int D3D11CreateDevice(IntPtr card, int loai, IntPtr pm, uint co, IntPtr muc, uint soMuc, uint sdk, out IntPtr may, IntPtr mucRa, out IntPtr lenh);
    [DllImport("Windows.Data.Pdf.dll")] static extern int PdfCreateRenderer(IntPtr dxgi, out IPdfRendererNative ve);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int TaoAnh(IntPtr o, ref MoTa m, IntPtr dau, out IntPtr ra);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int Mo(IntPtr o, IntPtr anh, uint lop, uint kieu, uint co, out Vung v);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate void Dong(IntPtr o, IntPtr anh, uint lop);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate void Chep(IntPtr o, IntPtr dich, IntPtr nguon);

    // Số thứ tự hàm trong bảng của ID3D11Device và ID3D11DeviceContext (d3d11.h)
    static T Ham<T>(IntPtr o, int stt) { return (T)(object)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(Marshal.ReadIntPtr(o), stt * IntPtr.Size), typeof(T)); }
    static void Kiem(int hr) { if (hr < 0) Marshal.ThrowExceptionForHR(hr); }
    static void Tha(IntPtr p) { if (p != IntPtr.Zero) Marshal.Release(p); }
    static IntPtr Hoi(IntPtr p, string ma) { var g = new Guid(ma); IntPtr r; Kiem(Marshal.QueryInterface(p, ref g, out r)); return r; }

    public static Bitmap Ve(PdfPage trang, int w, int h)
    {
        IntPtr may = IntPtr.Zero, lenh = IntPtr.Zero, dxgi = IntPtr.Zero, anh = IntPtr.Zero, mat = IntPtr.Zero, doc = IntPtr.Zero; IPdfRendererNative ve = null;
        try
        {
            Kiem(D3D11CreateDevice(IntPtr.Zero, 5, IntPtr.Zero, 0x20, IntPtr.Zero, 0, 7, out may, IntPtr.Zero, out lenh));   // 5: WARP, 0x20: BGRA
            dxgi = Hoi(may, "54ec77fa-1377-44e6-8c32-88fd5f44c84c");
            Kiem(PdfCreateRenderer(dxgi, out ve));
            var m = new MoTa { Rong = (uint)w, Cao = (uint)h, Muc = 1, Lop = 1, Kieu = 87, Mau = 1, Gan = 0x20 };              // 87: B8G8R8A8, 0x20: vẽ lên được
            var tao = Ham<TaoAnh>(may, 5);
            Kiem(tao(may, ref m, IntPtr.Zero, out anh));
            mat = Hoi(anh, "cafcb56c-6ac3-4889-bf47-9e23bbd260ec");
            var t = new ThamSo { Rong = (uint)w, Cao = (uint)h, R = 1, G = 1, B = 1, A = 1, BoTuongPhan = 1 };
            ve.RenderPageToSurface(trang, mat, new Point(0, 0), ref t);
            m.Dung = 3; m.Gan = 0; m.Cpu = 0x20000;                                                                          // bản chép cho CPU đọc
            Kiem(tao(may, ref m, IntPtr.Zero, out doc));
            Ham<Chep>(lenh, 47)(lenh, doc, anh);
            Vung v; Kiem(Ham<Mo>(lenh, 14)(lenh, doc, 0, 1, 0, out v));
            try { using (var b = new Bitmap(w, h, (int)v.Hang, PixelFormat.Format32bppRgb, v.P)) return new Bitmap(b); }
            finally { Ham<Dong>(lenh, 15)(lenh, doc, 0); }
        }
        finally { if (ve != null) Marshal.FinalReleaseComObject(ve); Tha(doc); Tha(mat); Tha(anh); Tha(dxgi); Tha(lenh); Tha(may); }
    }
}
