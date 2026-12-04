' ============================================================================
'  Updater.vb  -  เช็คเวอร์ชัน + ดาวน์โหลดตัวติดตั้งใหม่ (ฝั่งลูกค้า)
'
'  หลักการ (v1.4.0 — ทำแบบเดียวกับแอป Jet อื่นของร้าน: Jet Honda App / Jet Flash)
'   - ร้านแก้เลข <Version> ใน HondaKLineFlasher.vbproj แล้ว push ขึ้น GitHub (branch main)
'   - GitHub Actions (.github/workflows/release.yml) build ตัวติดตั้ง แล้วออก Release ชื่อ vX.Y.Z
'     พร้อมแนบไฟล์ JetECURemap_Setup.exe และ JetECURemap_Setup.exe.sha256
'   - โปรแกรมถาม Release ล่าสุดของ repo ที่ฝังไว้ในตัวโปรแกรม (Repo ด้านล่าง) — ลูกค้าไม่ต้องตั้งลิงก์อะไรเอง
'   - โหลดตัวติดตั้งเสร็จต้องได้ SHA-256 ตรงกับที่ GitHub บันทึกไว้กับไฟล์นั้น ถึงจะยอมรันติดตั้ง
'   - repo ต้องเป็นสาธารณะ (ถ้าเป็น private โปรแกรมลูกค้าเช็ค Release ไม่ได้)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Net.Http
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.Json
Imports System.Threading
Imports System.Threading.Tasks

Public Class UpdateInfo
    Public Version As Version
    Public VersionText As String = ""
    Public Url As String = ""
    Public Sha256 As String = ""
    Public Notes As String = ""
End Class

Public NotInheritable Class UpdateService

    ' repo GitHub ของร้านที่เก็บซอร์ส + Releases (สร้างเป็นสาธารณะ ชื่อต้องตรงกับที่นี่)
    Public Const Repo As String = "preay25715-a11y/JetECURemap"
    ' ชื่อไฟล์ตัวติดตั้งที่แนบใน Release (ต้องตรงกับ OutputBaseFilename ใน installer.iss + workflow)
    Public Const SetupAsset As String = "JetECURemap_Setup.exe"

    Public Shared ReadOnly Property CurrentVersion As Version
        Get
            Dim v = Assembly.GetExecutingAssembly().GetName().Version
            If v Is Nothing Then Return New Version(1, 0, 0)
            Return New Version(v.Major, Math.Max(v.Minor, 0), Math.Max(v.Build, 0))
        End Get
    End Property

    Private Shared Function NewClient(timeout As TimeSpan) As HttpClient
        Dim c As New HttpClient() With {.Timeout = timeout}
        c.DefaultRequestHeaders.UserAgent.ParseAdd("JetECURemap/" & CurrentVersion.ToString())
        c.DefaultRequestHeaders.CacheControl = New System.Net.Http.Headers.CacheControlHeaderValue() With {.NoCache = True}
        Return c
    End Function

    Private Shared Function JStr(r As JsonElement, name As String) As String
        Dim el As JsonElement
        If r.TryGetProperty(name, el) AndAlso el.ValueKind = JsonValueKind.String Then Return el.GetString()
        Return ""
    End Function

    ' รับ "abc…", "sha256:abc…" หรือ "abc…  ชื่อไฟล์" -> hex 64 ตัวพิมพ์เล็ก (ไม่ถูกต้อง = "")
    Private Shared Function CleanHex(s As String) As String
        s = If(s, "").Trim().TrimStart(ChrW(&HFEFF))
        If s.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase) Then s = s.Substring(7)
        Dim parts = s.Split(New Char() {" "c, ChrW(9), ChrW(13), ChrW(10)}, StringSplitOptions.RemoveEmptyEntries)
        If parts.Length = 0 Then Return ""
        Dim h = parts(0).ToLowerInvariant()
        If h.Length <> 64 OrElse Not h.All(Function(c) Uri.IsHexDigit(c)) Then Return ""
        Return h
    End Function

    ' ถาม GitHub ว่า Release ล่าสุดของร้านคือเวอร์ชันอะไร + ลิงก์ตัวติดตั้ง + SHA-256
    Public Shared Async Function CheckAsync(ct As CancellationToken) As Task(Of UpdateInfo)
        Dim json As String
        Using http = NewClient(TimeSpan.FromSeconds(20))
            http.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json")
            Dim api = "https://api.github.com/repos/" & Repo & "/releases/latest?t=" & DateTime.UtcNow.Ticks
            Using resp = Await http.GetAsync(api, ct)
                If resp.StatusCode = System.Net.HttpStatusCode.NotFound Then Throw New Exception("ยังไม่มีเวอร์ชันที่ร้านปล่อยไว้ (ยังไม่มี Release บน GitHub)")
                If resp.StatusCode = System.Net.HttpStatusCode.Forbidden OrElse CInt(resp.StatusCode) = 429 Then Throw New Exception("GitHub จำกัดจำนวนครั้งที่เช็ค — รอสักครู่แล้วลองใหม่")
                resp.EnsureSuccessStatusCode()
                json = Await resp.Content.ReadAsStringAsync(ct)
            End Using
            Return Await ParseReleaseAsync(http, json, ct)
        End Using
    End Function

    Private Shared Async Function ParseReleaseAsync(http As HttpClient, json As String, ct As CancellationToken) As Task(Of UpdateInfo)
        Dim tag As String, notes As String
        Dim url As String = "", sha As String = "", shaUrl As String = ""
        Using doc = JsonDocument.Parse(json)
            Dim r = doc.RootElement
            tag = JStr(r, "tag_name").Trim()
            notes = JStr(r, "body")
            Dim assets As JsonElement
            If r.TryGetProperty("assets", assets) AndAlso assets.ValueKind = JsonValueKind.Array Then
                For Each a In assets.EnumerateArray()
                    Dim nm = JStr(a, "name")
                    If String.Equals(nm, SetupAsset, StringComparison.OrdinalIgnoreCase) Then
                        url = JStr(a, "browser_download_url")
                        sha = CleanHex(JStr(a, "digest"))        ' GitHub คำนวณให้เองตอนอัปโหลด ("sha256:…")
                    ElseIf String.Equals(nm, SetupAsset & ".sha256", StringComparison.OrdinalIgnoreCase) Then
                        shaUrl = JStr(a, "browser_download_url") ' ไฟล์ที่ workflow แนบให้ (สำรองกรณีไม่มี digest)
                    End If
                Next
            End If
        End Using

        Dim v As Version = Nothing
        If Not Version.TryParse(tag.TrimStart("v"c, "V"c), v) Then Throw New Exception("เลขเวอร์ชันของ Release อ่านไม่ได้: " & tag)
        If url = "" Then Throw New Exception("Release " & tag & " ยังไม่มีไฟล์ตัวติดตั้ง (" & SetupAsset & ") — รอ GitHub สร้างไฟล์เสร็จสักครู่แล้วลองใหม่")

        ' ลิงก์ต้องเป็นไฟล์ใน Release ของ repo ร้านเท่านั้น
        Dim prefix = "https://github.com/" & Repo & "/releases/download/"
        If Not url.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then Throw New Exception("ลิงก์ตัวติดตั้งไม่ใช่ของร้าน — ไม่อัปเดตให้")
        If sha = "" AndAlso shaUrl.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then
            sha = CleanHex(Await http.GetStringAsync(shaUrl, ct))
        End If
        If sha = "" Then Throw New Exception("Release " & tag & " ไม่มีค่า SHA-256 ให้ตรวจไฟล์ — ไม่อัปเดตให้")

        notes = If(notes, "").Replace(vbCrLf, vbLf).Trim()
        If notes.Length > 600 Then notes = notes.Substring(0, 600).TrimEnd() & "…"
        Return New UpdateInfo With {.Version = v, .VersionText = tag.TrimStart("v"c, "V"c), .Url = url, .Sha256 = sha, .Notes = notes}
    End Function

    ' โหลดตัวติดตั้งลงโฟลเดอร์ชั่วคราว + ตรวจ SHA-256 (progress(โหลดแล้ว, ทั้งหมด หรือ -1))
    Public Shared Async Function DownloadAsync(info As UpdateInfo, progress As Action(Of Long, Long), ct As CancellationToken) As Task(Of String)
        Dim dir = Path.Combine(Path.GetTempPath(), "JetECURemap_Update")
        Directory.CreateDirectory(dir)
        Dim dest = Path.Combine(dir, "JetECURemap_Setup_" & info.Version.ToString() & ".exe")
        Dim tmp = dest & ".part"
        Dim hex As String = ""
        Try
            Using http = NewClient(Timeout.InfiniteTimeSpan)
                Using resp = Await http.GetAsync(info.Url, HttpCompletionOption.ResponseHeadersRead, ct)
                    resp.EnsureSuccessStatusCode()
                    Dim total As Long = -1
                    If resp.Content.Headers.ContentLength.HasValue Then total = resp.Content.Headers.ContentLength.Value
                    Using src = Await resp.Content.ReadAsStreamAsync(ct)
                        Using fs As New FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 81920, True)
                            Using sha = SHA256.Create()
                                Dim buf(81919) As Byte
                                Dim done As Long = 0
                                Do
                                    Dim n = Await src.ReadAsync(buf, 0, buf.Length, ct)
                                    If n <= 0 Then Exit Do
                                    sha.TransformBlock(buf, 0, n, Nothing, 0)
                                    Await fs.WriteAsync(buf, 0, n, ct)
                                    done += n
                                    If progress IsNot Nothing Then progress.Invoke(done, total)
                                Loop
                                sha.TransformFinalBlock(buf, 0, 0)
                                hex = BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant()
                            End Using
                        End Using
                    End Using
                End Using
            End Using
        Catch
            Try
                If File.Exists(tmp) Then File.Delete(tmp)
            Catch
            End Try
            Throw
        End Try
        If hex <> info.Sha256 Then
            Try
                File.Delete(tmp)
            Catch
            End Try
            Throw New Exception("ไฟล์ที่โหลดมาไม่ตรงกับ SHA-256 ของ Release (ไฟล์เสียหาย/ถูกแก้) — ไม่ติดตั้งให้")
        End If
        If File.Exists(dest) Then File.Delete(dest)
        File.Move(tmp, dest)
        Return dest
    End Function
End Class
