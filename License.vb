' ============================================================================
'  License.vb  -  ระบบ License แบบง่าย (ออฟไลน์ ไม่ต้องมีเซิร์ฟเวอร์)
'  ขั้นตอน: ลูกค้าเปิดหน้า License -> ส่ง "รหัสเครื่อง" ให้ร้าน -> ร้านออกคีย์ด้วยโปรแกรม LicenseMaker -> ลูกค้าวางคีย์ -> กดเปิดใช้งาน
'  คีย์ผูกกับเครื่อง + แพ็กเกจ (KLINE / FULL) + วันหมดอายุ (หรือถาวร) เซ็นด้วย ECDSA P-256
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Security.Cryptography
Imports System.Drawing
Imports System.Windows.Forms

Public Enum LicPlan
    None = 0
    KLine = 1
    Full = 2
End Enum

Public Class LicenseInfo
    Public Valid As Boolean
    Public Plan As LicPlan = LicPlan.None
    Public Name As String = ""
    Public Expiry As Date = Date.MinValue      ' MinValue = ถาวร
    Public Message As String = "ยังไม่ได้เปิดใช้งาน (โหมดทดลอง)"

    Public ReadOnly Property StatusText As String
        Get
            If Not Valid Then Return "License: โหมดทดลอง (ดูดรอม/อัด/CAN ถูกล็อก)"
            Dim p = If(Plan = LicPlan.Full, "FULL (K-line + CAN)", "K-LINE")
            Dim ex = If(Expiry = Date.MinValue, "ถาวร", "ถึง " & Expiry.ToString("dd/MM/yyyy"))
            Return $"License: {p} · {ex}" & If(Name = "", "", " · " & Name)
        End Get
    End Property
End Class

Public NotInheritable Class LicenseManager
    Friend Const PublicKeyB64 As String = "MFkwEwYHKoZIzj0CAQYIKoZIzj0DAQcDQgAE0KF7bRMBwEpP+Z7CzORa1aLoMaZq0sO/AtdSkGgj6uVa8RepTGhPpM6knkoDgVBseFoTOAa76ZS7X01yIQyMAA=="

    Public Shared ReadOnly Property DirPath As String
        Get
            Dim d = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "JetECURemap")
            Directory.CreateDirectory(d)
            Return d
        End Get
    End Property
    Private Shared ReadOnly Property LicFile As String
        Get
            Return Path.Combine(DirPath, "license.dat")
        End Get
    End Property
    Private Shared ReadOnly Property SeenFile As String
        Get
            Return Path.Combine(DirPath, "seen.dat")
        End Get
    End Property

    ' รหัสเครื่อง 16 ตัว (จาก MachineGuid ของ Windows)
    Public Shared Function MachineId() As String
        Dim g = ""
        Try
            Using bk = Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, Microsoft.Win32.RegistryView.Registry64)
                Using k = bk.OpenSubKey("SOFTWARE\Microsoft\Cryptography")
                    If k IsNot Nothing Then g = CStr(k.GetValue("MachineGuid", ""))
                End Using
            End Using
        Catch
        End Try
        If String.IsNullOrEmpty(g) Then g = Environment.MachineName & Environment.UserName
        Using sha = SHA256.Create()
            Dim h = sha.ComputeHash(Encoding.UTF8.GetBytes("JETECU|" & g))
            Dim hex = BitConverter.ToString(h, 0, 8).Replace("-", "")
            Return hex.Substring(0, 4) & "-" & hex.Substring(4, 4) & "-" & hex.Substring(8, 4) & "-" & hex.Substring(12, 4)
        End Using
    End Function

    Private Shared Function B64UrlDecode(s As String) As Byte()
        s = s.Replace("-", "+").Replace("_", "/")
        Select Case s.Length Mod 4
            Case 2 : s &= "=="
            Case 3 : s &= "="
        End Select
        Return Convert.FromBase64String(s)
    End Function

    Public Shared Function Verify(key As String) As LicenseInfo
        Dim r As New LicenseInfo
        Try
            key = New String(key.Where(Function(c) Not Char.IsWhiteSpace(c)).ToArray())
            If key.StartsWith("JET1-") Then key = key.Substring(5) Else r.Message = "รูปแบบคีย์ไม่ถูกต้อง" : Return r
            Dim parts = key.Split("."c)
            If parts.Length <> 2 Then r.Message = "รูปแบบคีย์ไม่ถูกต้อง" : Return r
            Dim payload = B64UrlDecode(parts(0))
            Dim sig = B64UrlDecode(parts(1))
            Using ec = ECDsa.Create()
                Dim n As Integer
                ec.ImportSubjectPublicKeyInfo(Convert.FromBase64String(PublicKeyB64), n)
                If Not ec.VerifyData(payload, sig, HashAlgorithmName.SHA256) Then r.Message = "คีย์ไม่ถูกต้อง (ลายเซ็นไม่ผ่าน)" : Return r
            End Using
            Dim f = Encoding.UTF8.GetString(payload).Split("|"c)
            If f.Length < 4 Then r.Message = "คีย์เสียหาย" : Return r
            If f(1) <> "Jet ECU Remap" Then r.Message = "คีย์นี้ไม่ใช่ของ Jet ECU Remap" : Return r
            If f(0) <> MachineId().Replace("-", "") Then r.Message = "คีย์นี้ไม่ใช่ของเครื่องนี้" : Return r
            r.Plan = LicPlan.Full
            If f(2) <> "0" Then r.Expiry = Date.ParseExact(f(2), "yyyyMMdd", Globalization.CultureInfo.InvariantCulture)
            r.Name = f(3)
            If r.Expiry <> Date.MinValue Then
                If Date.Today > r.Expiry Then r.Message = "คีย์หมดอายุแล้ว (" & r.Expiry.ToString("dd/MM/yyyy") & ")" : Return r
                If ClockRolledBack() Then r.Message = "ตรวจพบการย้อนวันที่เครื่อง — ตั้งวันที่ให้ถูกต้อง" : Return r
            End If
            r.Valid = True
            r.Message = "เปิดใช้งานแล้ว"
        Catch ex As Exception
            r.Message = "คีย์ไม่ถูกต้อง: " & ex.Message
        End Try
        Return r
    End Function

    Private Shared Function ClockRolledBack() As Boolean
        Try
            Dim today = Date.Today
            If File.Exists(SeenFile) Then
                Dim last = Date.ParseExact(File.ReadAllText(SeenFile).Trim(), "yyyyMMdd", Globalization.CultureInfo.InvariantCulture)
                If today < last.AddDays(-1) Then Return True
                If today > last Then File.WriteAllText(SeenFile, today.ToString("yyyyMMdd"))
            Else
                File.WriteAllText(SeenFile, today.ToString("yyyyMMdd"))
            End If
        Catch
        End Try
        Return False
    End Function

    Public Shared Function Load() As LicenseInfo
        Try
            If File.Exists(LicFile) Then Return Verify(File.ReadAllText(LicFile))
        Catch
        End Try
        Return New LicenseInfo
    End Function

    Public Shared Function Activate(key As String) As LicenseInfo
        Dim r = Verify(key)
        If r.Valid Then
            Try
                File.WriteAllText(LicFile, key.Trim())
            Catch ex As Exception
                r.Valid = False : r.Message = "บันทึกคีย์ไม่ได้: " & ex.Message
            End Try
        End If
        Return r
    End Function

    Public Shared Sub Remove()
        Try
            If File.Exists(LicFile) Then File.Delete(LicFile)
        Catch
        End Try
    End Sub
End Class

' ---------------------------------------------------------------- หน้าต่าง License
Public Class LicenseDialog
    Inherits Form

    Private txtKey As New TextBox With {.Multiline = True, .Height = 90, .Dock = DockStyle.Top, .BackColor = Theme.PanelC, .ForeColor = Theme.TextC,
                                        .BorderStyle = BorderStyle.FixedSingle, .Font = New Font("Consolas", 10), .ScrollBars = ScrollBars.Vertical}
    Private lblStatus As New Label With {.AutoSize = False, .Dock = DockStyle.Top, .Height = 40, .ForeColor = Theme.Warn, .Font = Theme.UiFont(11, True)}
    Public Result As LicenseInfo

    Public Sub New(cur As LicenseInfo)
        Text = "License — Jet ECU Remap"
        BackColor = Theme.Bg : ForeColor = Theme.TextC : Font = Theme.UiFont(10.5F)
        Size = New Size(620, 470) : StartPosition = FormStartPosition.CenterScreen
        FormBorderStyle = FormBorderStyle.FixedDialog : MaximizeBox = False : MinimizeBox = False
        Result = cur
        Dim box As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(18)}
        Dim id As New TextBox With {.Text = LicenseManager.MachineId(), .ReadOnly = True, .Font = New Font("Consolas", 18, FontStyle.Bold),
                                    .Dock = DockStyle.Top, .BackColor = Theme.PanelC, .ForeColor = Theme.Accent2, .BorderStyle = BorderStyle.FixedSingle,
                                    .TextAlign = HorizontalAlignment.Center}
        Dim btnCopy As New NeonButton With {.Text = "คัดลอกรหัสเครื่อง", .Width = 200, .Height = 44}
        Dim btnPaste As New NeonButton With {.Text = "วางคีย์", .Width = 120, .Height = 44}
        Dim btnGo As New NeonButton With {.Text = "เปิดใช้งาน", .Width = 160, .Height = 44, .Glow = Theme.Good}
        Dim row1 As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 54, .WrapContents = False}
        row1.Controls.Add(btnCopy)
        Dim row2 As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 54, .WrapContents = False}
        row2.Controls.AddRange(New Control() {btnPaste, btnGo})
        lblStatus.Text = cur.StatusText
        lblStatus.ForeColor = If(cur.Valid, Theme.Good, Theme.Warn)
        ' Dock Top: เพิ่มจากล่างขึ้นบน
        box.Controls.Add(row2)
        box.Controls.Add(txtKey)
        box.Controls.Add(New Label With {.Text = "3) วางคีย์ที่ร้านส่งให้ แล้วกด 'เปิดใช้งาน'", .Dock = DockStyle.Top, .Height = 30, .ForeColor = Theme.TextC, .Padding = New Padding(0, 8, 0, 0)})
        box.Controls.Add(row1)
        box.Controls.Add(New Label With {.Text = "1) ส่ง 'รหัสเครื่อง' นี้ให้ร้าน (Almond / เปรียว จูนเนอร์)" & vbCrLf & "2) ร้านจะออกคีย์ให้เฉพาะเครื่องนี้", .Dock = DockStyle.Top, .Height = 52, .ForeColor = Theme.DimC, .Padding = New Padding(0, 8, 0, 0)})
        box.Controls.Add(id)
        box.Controls.Add(lblStatus)
        Controls.Add(box)
        AddHandler btnCopy.Click, Sub() Clipboard.SetText(id.Text)
        AddHandler btnPaste.Click, Sub()
                                       If Clipboard.ContainsText() Then txtKey.Text = Clipboard.GetText()
                                   End Sub
        AddHandler btnGo.Click, Sub()
                                    Dim r = LicenseManager.Activate(txtKey.Text)
                                    lblStatus.Text = If(r.Valid, r.StatusText, r.Message)
                                    lblStatus.ForeColor = If(r.Valid, Theme.Good, Theme.Bad)
                                    If r.Valid Then Result = r
                                End Sub
    End Sub
End Class
