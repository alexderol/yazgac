// Arka planda çalışan ısıtma süreci: ağır kütüphaneleri bir kez yükleyerek dosyaların işletim sistemi
// disk önbelleğine girmesini sağlar (ana süreci bloklamaz), sonra kendiliğinden çıkar.
for (const m of ['exceljs', 'xlsx', 'mammoth', 'docx']) {
  try { require(m); } catch (_) { /* yoksa atla */ }
}
process.exit(0);
