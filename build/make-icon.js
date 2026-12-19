// build/icon-kaynak.png (1024×1024, saydam köşeli) dosyasından icon.png ve çok boyutlu icon.ico üretir.
// Çalıştırma: node_modules\electron\dist\electron.exe build\make-icon.js
const { app, nativeImage } = require('electron');
const fs = require('fs');
const path = require('path');

const SIZES = [256, 128, 64, 48, 32, 24, 16];

app.whenReady().then(() => {
  const kaynak = nativeImage.createFromPath(path.join(__dirname, 'icon-kaynak.png'));
  if (kaynak.isEmpty()) { console.error('icon-kaynak.png okunamadı'); app.exit(1); return; }
  const pngs = SIZES.map((s) => kaynak.resize({ width: s, height: s, quality: 'best' }).toPNG());
  fs.writeFileSync(path.join(__dirname, 'icon.png'), pngs[0]);

  // ICO: başlık + dizin + PNG verileri
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); header.writeUInt16LE(1, 2); header.writeUInt16LE(SIZES.length, 4);
  const dir = Buffer.alloc(16 * SIZES.length);
  let offset = 6 + dir.length;
  SIZES.forEach((s, i) => {
    const e = i * 16;
    dir.writeUInt8(s === 256 ? 0 : s, e); dir.writeUInt8(s === 256 ? 0 : s, e + 1);
    dir.writeUInt8(0, e + 2); dir.writeUInt8(0, e + 3);
    dir.writeUInt16LE(1, e + 4); dir.writeUInt16LE(32, e + 6);
    dir.writeUInt32LE(pngs[i].length, e + 8); dir.writeUInt32LE(offset, e + 12);
    offset += pngs[i].length;
  });
  fs.writeFileSync(path.join(__dirname, 'icon.ico'), Buffer.concat([header, dir, ...pngs]));
  console.log('icon.png ve icon.ico üretildi');
  app.exit(0);
});
