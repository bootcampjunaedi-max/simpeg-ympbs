/* ============================================================
   SIMPEG PB Soedirman — Konfigurasi Frontend
   SATU-SATUNYA nilai yang boleh ada di frontend: URL /exec Web App Apps Script.
   URL ini BUKAN rahasia — keamanan dijaga token sesi HMAC + cek peran di server.
   Jangan pernah menaruh token Fonnte, kata sandi, atau ID spreadsheet di berkas ini.
   ============================================================ */
window.APP_CONFIG = {
  GAS_URL: 'https://script.google.com/macros/s/AKfycbwWObtz_lqJ9SNMHIRTI9XPRJmBbBeezu0ffPQN8tP_w50oQQtPz5yr32LvLR7Q2uC4rg/exec'
};
