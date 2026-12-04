# Jet ECU Remap HONDA K-line

โปรแกรม PC (VB.NET, .NET 8 WinForms) ดูด/อัดไฟล์ ECU Honda Keihin K-line — By เปรียว จูนเนอร์

## ปล่อยเวอร์ชันใหม่ (อัตโนมัติด้วย GitHub Actions)
1. แก้เลข `<Version>` ใน `HondaKLineFlasher.vbproj` และเพิ่มหัวข้อ `## vX.Y.Z — วันที่` ใน `CHANGELOG_TH.md`
2. commit + push ขึ้น branch `main`
3. GitHub Actions build ตัวติดตั้ง (`JetECURemap_Setup.exe`) แล้วออก Release `vX.Y.Z` ให้เอง
4. ลูกค้าเปิดโปรแกรม → กดปุ่ม ⟳ ที่แถบบนสุด → "⬆ อัปเดต" → ติดตั้งทับเอง

ถ้ามี Release เลขเวอร์ชันนั้นอยู่แล้ว push จะไม่ build ซ้ำ ขั้นตอนเต็มดู `UPDATE_GUIDE_TH.md`

## ไฟล์สำคัญ
- `HondaKLineFlasher.vbproj` — ไฟล์โปรเจกต์ + เลขเวอร์ชัน
- `Updater.vb` — เช็คอัปเดตจาก Release ล่าสุดของ repo นี้ (`UpdateService.Repo`)
- `installer.iss` — สคริปต์ Inno Setup · `BUILD_INSTALLER.bat` — build ตัวติดตั้งบนเครื่อง
- `.github/workflows/release.yml` — build + ออก Release อัตโนมัติ
- `CHANGELOG_TH.md` — ประวัติเวอร์ชัน (ใช้เป็นหมายเหตุใน Release ด้วย)
