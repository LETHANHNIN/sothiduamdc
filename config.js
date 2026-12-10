// =========================================================================
// CẤU HÌNH HỆ THỐNG
// Quyền truy cập (ai được vào, vai trò gì) được quản lý trong bảng allowed_users
// trên Supabase, KHÔNG nằm trong file này.
// =========================================================================
const APP_CONFIG = {
  appVersion: "v40",
  schoolName: "TRƯỜNG THPT MỸ ĐỨC C",
  schoolYear: "2026 - 2027",

  // Supabase → Project Settings → API
  // Anon public key là khóa công khai, an toàn khi đưa lên web vì đã bật RLS.
  supabaseUrl: "https://tknyhuphewlckzqqnyxz.supabase.co",
  supabaseAnonKey: "sb_publishable_xF6aZthfuY21HFBzLBpzNg_vtD77YUh"
};
