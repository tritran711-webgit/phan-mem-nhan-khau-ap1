/**
 * CẤU HÌNH KẾT NỐI SUPABASE (MODULE 5)
 * - Chỉ chứa Project URL & Publishable Key CÔNG KHAI (an toàn khi đẩy GitHub).
 * - Đã xác minh trên Supabase:
 *   + Đã tắt tự đăng ký công khai (`disable_signup: true`).
 *   + Đã bật Row Level Security (RLS) chặn 401 mọi truy cập chưa đăng nhập.
 *   + Dữ liệu nhân khẩu thật được mã hóa AES-256-GCM ngay trên trình duyệt.
 * - TUYỆT ĐỐI KHÔNG bao giờ đặt khóa bí mật `service_role` / Secret key vào đây!
 */
export const DEFAULT_CLOUD_CONFIG = {
  supabaseUrl: "https://mybvxrrlwhrogthdsktn.supabase.co",
  supabaseAnonKey: "sb_publishable_EvCjlCEJBuOwIlUK9ag2_Q_AZv1rdJv"
};
