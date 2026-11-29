/* ============================================================
   SIMPEG PB Soedirman — Konfigurasi Frontend
   SATU-SATUNYA nilai yang boleh ada di frontend: URL /exec Web App Apps Script.
   URL ini BUKAN rahasia — keamanan dijaga token sesi HMAC + cek peran di server.
   Jangan pernah menaruh token Fonnte, kata sandi, atau ID spreadsheet di berkas ini.
   ============================================================ */
window.APP_CONFIG = {
  GAS_URL: 'https://script.google.com/macros/s/AKfycbywV93q1Og0vODymoAoEiPr4ErIiDZW5Hv6_PngjwoU4VMtkalE6g_nlPJJ4TJmae98/exec'
};
