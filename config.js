/* ============================================================
   SIMPEG PB Soedirman — Konfigurasi Frontend
   SATU-SATUNYA nilai yang boleh ada di frontend: URL /exec Web App Apps Script.
   URL ini BUKAN rahasia — keamanan dijaga token sesi HMAC + cek peran di server.
   Jangan pernah menaruh token Fonnte, kata sandi, atau ID spreadsheet di berkas ini.
   ============================================================ */
window.APP_CONFIG = {
  GAS_URL: 'https://script.google.com/macros/s/AKfycbw1wDPGZQ6j0uH_crJfiZvYuQsiJhaoup92yrASdfL834HpHGq42BV-bq9feM9KrhPU/exec'
};
