// Thế chỗ libcurl trong gói đọc ảnh. Tesseract chỉ dùng libcurl để tải ảnh từ địa chỉ web, ND30 không dùng việc đó.
// File này có đủ 6 hàm Tesseract đòi lúc khởi động nhưng không làm gì: hàm nào cũng trả về 0, tức là "không mở được kết nối".
.assembly extern mscorlib { .ver 4:0:0:0 }
.assembly 'libcurl-4' { .ver 0:0:0:0 }
.module 'libcurl-4.dll'
.corflags 0x00000000
.vtfixup [6] int64 fromunmanaged at VT
.data VT = int64(0)[6]
.class public abstract sealed KhongMang
{
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_easy_init() cil managed { .vtentry 1:1 .export [1] as curl_easy_init .maxstack 1 ldc.i4.0 conv.i ret }
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_easy_setopt() cil managed { .vtentry 1:2 .export [2] as curl_easy_setopt .maxstack 1 ldc.i4.0 conv.i ret }
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_easy_perform() cil managed { .vtentry 1:3 .export [3] as curl_easy_perform .maxstack 1 ldc.i4.0 conv.i ret }
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_easy_strerror() cil managed { .vtentry 1:4 .export [4] as curl_easy_strerror .maxstack 1 ldc.i4.0 conv.i ret }
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_easy_cleanup() cil managed { .vtentry 1:5 .export [5] as curl_easy_cleanup .maxstack 1 ldc.i4.0 conv.i ret }
  .method public static native int modopt([mscorlib]System.Runtime.CompilerServices.CallConvCdecl) curl_version() cil managed { .vtentry 1:6 .export [6] as curl_version .maxstack 1 ldc.i4.0 conv.i ret }
}
