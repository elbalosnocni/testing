/* Cấu hình dùng chung cho index.html và sw.js (điền khi bật thông báo đẩy).
 * Lấy trong Firebase Console → Project settings → General → "Your apps" (Web app),
 * và Cloud Messaging → Web configuration → Web Push certificates → Key pair (VAPID).
 * Để trống FIREBASE/VAPID_KEY thì web vẫn chạy, chỉ tắt nút "Bật thông báo". */
self.LLV_CONFIG = {
  FIREBASE: { apiKey: 'AIzaSyBXtX8Y99bfp_DtlZy1dSIImMlg3Lx627M', authDomain: 'lichlamviec-lww.firebaseapp.com', projectId: 'lichlamviec-lww', messagingSenderId: '354344594502', appId: '1:354344594502:web:4c0327fdcf68aa5aaf6e47' },
  VAPID_KEY: 'BNraL1QGvXTBFTrqY2m2IPskNz0tJPrpS6Rc4k0lOvRiNnz17s9BofP9CacU69zkNXV4aMsCD3uvy_2i0S9AJss'
};
