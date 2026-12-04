' ============================================================================
'  HondaKLine.vb  -  โปรโตคอล K-line ของ Honda (Keihin ECU) สำหรับรถมอเตอร์ไซค์
'
'  อ้างอิงโปรโตคอลจากโปรเจกต์โอเพนซอร์ส HondaECU (github.com/RyanHope/HondaECU)
'  ที่ถอดโปรโตคอลไว้สาธารณะ
'
'  รูปแบบแพ็กเก็ต:  [ชนิด(1-3 ไบต์)] [ความยาวทั้งแพ็กเก็ต] [ข้อมูล...] [checksum]
'  checksum      :  ผลรวมทุกไบต์ในแพ็กเก็ต (รวม checksum) mod 256 = 0
'  ความเร็ว       :  10400 baud, 8N1
'  ปลุก ECU       :  ดึงสาย K-line ลง LOW 70ms แล้วปล่อย รอ 130ms
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO.Ports
Imports System.Threading
Imports System.Linq

Public Class KResponse
    Public Property RType As Byte()      ' ชนิดแพ็กเก็ตที่ ECU ตอบ
    Public Property Length As Integer    ' ไบต์ความยาว
    Public Property Data As Byte()       ' ข้อมูล (ไม่รวม checksum)
End Class

Public Class LiveData
    Public Valid As Boolean
    Public Rpm As Double, Tps As Double, Ect As Double, Iat As Double, Map As Double
    Public Batt As Double, Speed As Double, Inj As Double, Ign As Double
    Public O2 As Double, Eot As Double, Afr As Double = Double.NaN
    Public Stft As Double = Double.NaN, Ltft As Double = Double.NaN
    Public HasInj As Boolean, HasO2 As Boolean
End Class

Public Enum EcuState
    Unknown = 0
    OK = 1             ' ECU ปกติ (โหมดวินิจฉัย)
    ReadMode = 2       ' ตอบคำสั่งอ่านแฟลช (82 82 00) ได้
    WriteMode = 3      ' อยู่ในโหมดเขียน (bootloader)
    RecoverMode = 4    ' โหมดกู้แบบเก่า (RECOVER_OLD)
    Off = 5            ' ไม่มีการตอบสนอง
    RecoverNew = 6     ' โหมดกู้แบบใหม่ (RECOVER_NEW)
    WriteError = 7     ' bootloader รายงานข้อผิดพลาด
End Enum

Public Class HondaKLine
    Implements IDisposable

    Private _port As SerialPort
    Public Property HasEcho As Boolean = True        ' สาย KKL ส่วนใหญ่สะท้อนไบต์ที่ส่งกลับมา
    Public Property Log As Action(Of String)
    Public Property FastReadChunk As Integer = 128   ' ขนาดบล็อกสูงสุดที่ลอง (128/64/32) — 12 = ช้า/ปลอดภัยตามต้นฉบับ HondaECU
    Public Property LastDebug As String = ""         ' ไบต์ล่าสุดที่ส่ง/รับ ไว้ดูตอนผิดพลาด
    Public Property ErasedStarted As Boolean = False ' True = เริ่มสั่งลบแฟลชแล้ว (ถ้าหลังจากนี้ล้มเหลว กล่องจะไม่มีโปรแกรมจนกว่าจะเขียนสำเร็จ)

    Private Sub WriteLog(msg As String)
        If Log IsNot Nothing Then Log.Invoke(msg)
    End Sub

    ' ------------------------------------------------------------------ พอร์ต
    Public Sub Open(portName As String)
        Close()
        _port = New SerialPort(portName, 10400, Parity.None, 8, StopBits.One)
        _port.Handshake = Handshake.None
        _port.ReadTimeout = 300
        _port.ReadBufferSize = 16384
        _port.WriteTimeout = 1000
        _port.Open()
        _port.DiscardInBuffer()
    End Sub

    Public Sub Close()
        If _port IsNot Nothing Then
            Try
                If _port.IsOpen Then _port.Close()
            Catch
            End Try
            _port.Dispose()
            _port = Nothing
        End If
    End Sub

    Public ReadOnly Property IsOpen As Boolean
        Get
            Return _port IsNot Nothing AndAlso _port.IsOpen
        End Get
    End Property

    Public Sub Dispose() Implements IDisposable.Dispose
        Close()
    End Sub

    ' ------------------------------------------------------------- checksum
    ' checksum8bitHonda : ค่าที่ทำให้ผลรวมทั้งหมด mod 256 = 0
    Public Shared Function ChecksumHonda(data As IEnumerable(Of Byte)) As Byte
        Dim s As Integer = 0
        For Each b In data
            s += b
        Next
        Return CByte(((s Xor &HFF) + 1) And &HFF)
    End Function

    ' checksum8bit แบบที่ HondaECU ใช้ในบล็อกเขียนแฟลช
    Public Shared Function Checksum8bit(data As IEnumerable(Of Byte)) As Byte
        Dim s As Integer = 0
        For Each b In data
            s += b
        Next
        Return CByte((&HFF - ((s - 1) >> 8)) And &HFF)
    End Function

    Public Shared Function Cat(ParamArray parts As Byte()()) As Byte()
        Dim res As New List(Of Byte)
        For Each p In parts
            If p IsNot Nothing Then res.AddRange(p)
        Next
        Return res.ToArray()
    End Function

    Public Shared Function BuildMessage(mtype As Byte(), data As Byte()) As Byte()
        Dim msgLen As Integer = mtype.Length + 1 + data.Length + 1
        Dim body = Cat(mtype, New Byte() {CByte(msgLen)}, data)
        Return Cat(body, New Byte() {ChecksumHonda(body)})
    End Function

    Public Shared Function ToHex(b As IEnumerable(Of Byte)) As String
        If b Is Nothing Then Return "(none)"
        Return String.Join(" ", b.Select(Function(x) x.ToString("X2")))
    End Function

    ' -------------------------------------------------------------- ปลุก ECU
    ' ล็อกพอร์ต: คำสั่ง K-line ต้องทีละคำสั่ง (กันเธรด Live Data ชนกับงานดูด/อัด)
    Private ReadOnly _io As New Object()
    Private _partial As Byte() = Nothing

    Public Sub Wakeup()
        SyncLock _io
            ' ใช้ Break เพื่อดึง TX ลง LOW 70 ms (เหมือน bit-bang ของ HondaECU) แล้วปล่อย 130 ms
            Try
                _port.BreakState = True
                Thread.Sleep(70)
                _port.BreakState = False
            Catch
                Try
                    _port.BreakState = False
                Catch
                End Try
            End Try
            Thread.Sleep(130)
            _port.DiscardInBuffer()
        End SyncLock
    End Sub

    ' ปลุกอีกแบบสำหรับสาย/ไดรเวอร์ที่ไม่รองรับ Break: ส่งไบต์ 0x00 ที่ 128 baud = TX อยู่ LOW ราว 70 ms
    Public Sub WakeupBaud()
        SyncLock _io
            Dim old As Integer = _port.BaudRate
            Try
                _port.BaudRate = 128
                _port.Write(New Byte() {0}, 0, 1)
                Thread.Sleep(100)           ' รอส่งจบ (10 บิต @128 = ~78 ms)
            Catch ex As Exception
                WriteLog("ปลุกแบบ baud ไม่ได้: " & ex.Message)
            Finally
                Try
                    _port.BaudRate = old
                Catch
                End Try
            End Try
            Thread.Sleep(110)
            _port.DiscardInBuffer()
        End SyncLock
    End Sub

    ' --------------------------------------------------------- อ่านตามจำนวน
    Private Function ReadExact(count As Integer, timeoutMs As Integer) As Byte()
        ' อ่านแบบบล็อก (ตื่นทันทีที่ไบต์มา) — เร็วกว่า Sleep(1) วนรอบ ซึ่งบน Windows หน่วงได้ถึง ~15 ms ต่อครั้ง
        Dim buf(count - 1) As Byte
        Dim got As Integer = 0
        _partial = Nothing
        Dim sw = System.Diagnostics.Stopwatch.StartNew()
        While got < count
            Dim left As Integer = timeoutMs - CInt(sw.ElapsedMilliseconds)
            If left <= 0 Then Exit While
            _port.ReadTimeout = left
            Try
                got += _port.Read(buf, got, count - got)
            Catch ex As TimeoutException
                Exit While
            End Try
        End While
        If got < count Then
            If got > 0 Then _partial = buf.Take(got).ToArray()
            Return Nothing
        End If
        Return buf
    End Function

    Private Function PartialText() As String
        Return If(_partial Is Nothing, "", " (ได้บางส่วน: " & ToHex(_partial) & ")")
    End Function

    ' ------------------------------------------------------- ส่งคำสั่ง/รับคำตอบ
    ' รูปแบบเดียวกับ eculib.send_command ของ HondaECU: ส่ง -> (อ่าน echo) -> ชนิดตอบ -> ความยาว -> ที่เหลือ -> เช็ค checksum
    Public Function SendCommand(mtype As Byte(), data As Byte(), Optional retries As Integer = 1,
                                Optional timeoutMs As Integer = 500) As KResponse
        SyncLock _io
            Return SendCommandLocked(mtype, data, retries, timeoutMs)
        End SyncLock
    End Function

    Private Function SendCommandLocked(mtype As Byte(), data As Byte(), retries As Integer, timeoutMs As Integer) As KResponse
        If _port Is Nothing OrElse Not _port.IsOpen Then
            LastDebug = "พอร์ตยังไม่เปิด"
            Return Nothing
        End If
        Dim msg = BuildMessage(mtype, data)
        For attempt = 0 To retries
            Try
                _port.DiscardInBuffer()
                _port.Write(msg, 0, msg.Length)
                LastDebug = "ส่ง: " & ToHex(msg)

                If HasEcho Then
                    Dim echo = ReadExact(msg.Length, timeoutMs)
                    If echo Is Nothing Then
                        LastDebug &= "  | ไม่ได้ echo กลับ (เช็คสาย/ติ๊ก Echo)" & PartialText()
                        Continue For
                    End If
                    If Not echo.SequenceEqual(msg) Then
                        LastDebug &= "  | echo ไม่ตรงที่ส่ง: " & ToHex(echo) & " (สัญญาณรบกวน/ตั้ง Echo ผิด)"
                        Continue For
                    End If
                End If

                Dim rtype = ReadExact(mtype.Length, timeoutMs)
                If rtype Is Nothing Then
                    LastDebug &= "  | ECU ไม่ตอบ (timeout)" & PartialText()
                    Continue For
                End If
                ' ECU ไม่เคยตอบด้วยชนิดเดียวกับที่ส่ง — ถ้าเหมือนกันแปลว่าเป็น echo ของสายเอง (ติ๊ก Echo ผิด)
                If mtype.Length <> 2 AndAlso rtype.SequenceEqual(mtype) Then
                    LastDebug &= "  | ได้รับ echo ของสายเอง ไม่ใช่คำตอบ ECU — ต้องติ๊ก 'สายมี Echo'"
                    Continue For
                End If
                Dim lenB = ReadExact(1, timeoutMs)
                If lenB Is Nothing Then LastDebug &= "  | ได้รับ: " & ToHex(rtype) & " (ไม่ครบ)" : Continue For
                Dim total As Integer = lenB(0)
                Dim remain As Integer = total - mtype.Length - 1
                If remain < 1 Then
                    LastDebug &= "  | ได้รับ: " & ToHex(Cat(rtype, lenB)) & " (ความยาวผิด)"
                    Continue For
                End If
                Dim rest = ReadExact(remain, timeoutMs)
                If rest Is Nothing Then
                    LastDebug &= "  | ได้รับ: " & ToHex(Cat(rtype, lenB)) & " (ข้อมูลไม่ครบ)" & PartialText()
                    Continue For
                End If

                Dim full = Cat(rtype, lenB, rest)
                LastDebug &= "  | ได้รับ: " & ToHex(full)
                Dim s As Integer = 0
                For Each b In full : s += b : Next
                If (s And &HFF) <> 0 Then
                    LastDebug &= " (checksum ผิด)"
                    WriteLog("checksum ไม่ถูกต้อง: " & ToHex(full))
                    Continue For
                End If

                ' ตรวจชนิดคำตอบตามกฎของ eculib (แจ้งเตือนอย่างเดียว ไม่ทิ้งคำตอบ)
                Dim hdrOk As Boolean
                If mtype.Length >= 3 Then
                    hdrOk = (rtype(0) = (mtype(0) Or &H10)) AndAlso (rtype(1) = (mtype(1) Or &H10))
                ElseIf mtype.Length = 2 Then
                    hdrOk = (rtype(0) = mtype(0)) AndAlso (rtype(1) = mtype(1))
                Else
                    hdrOk = (rtype(0) = (mtype(0) And &HF))
                End If
                If Not hdrOk Then LastDebug &= " (ชนิดตอบไม่ตรงรูปแบบ HondaECU)"

                Dim payload(remain - 2) As Byte
                Array.Copy(rest, 0, payload, 0, remain - 1)
                Return New KResponse With {.RType = rtype, .Length = total, .Data = payload}
            Catch ex As TimeoutException
                ' ลองใหม่
            End Try
        Next
        Return Nothing
    End Function

    ' ================================================================ คำสั่งหลัก
    Public Function Ping() As Boolean
        Return SendCommand(New Byte() {&HFE}, New Byte() {&H72}, 0) IsNot Nothing
    End Function

    Public Function Init() As Boolean
        SyncLock _io
            ' ปลุกด้วย Break ก่อน ถ้าไม่ตอบลองปลุกแบบ baud 128 (สายบางรุ่น/ไดรเวอร์ไม่รองรับ Break)
            Wakeup()
            If Not Ping() Then
                Thread.Sleep(200)
                WakeupBaud()
                If Not Ping() Then Return False
            End If
            ' เข้าโหมดวินิจฉัย
            SendCommand(New Byte() {&H72}, New Byte() {&H0, &HF0})
            Return True
        End SyncLock
    End Function

    ' ตรวจสถานะ ECU ตามลำดับเดียวกับ eculib.detect_ecu_state ของ HondaECU
    '   OK         : ตอบตาราง 72 71 00 และ ECM ID ไม่ว่าง
    '   ที่เหลือ    : ECU อยู่โหมด bootloader (กู้เก่า/กู้ใหม่/เขียน/อ่าน)
    Public Function DetectState() As EcuState
        SyncLock _io
            Dim t0 = SendCommand(New Byte() {&H72}, New Byte() {&H71, &H0}, 0)
            If t0 Is Nothing Then
                Wakeup() : Ping()
                t0 = SendCommand(New Byte() {&H72}, New Byte() {&H71, &H0}, 0)
            End If
            If t0 IsNot Nothing Then
                Dim d = t0.Data
                Dim emptyId As Boolean = d.Length >= 7 AndAlso d(5) = 0 AndAlso d(6) = 0
                If Not emptyId Then Return EcuState.OK
            End If
            If SendCommand(New Byte() {&H7D}, New Byte() {&H1, &H1, &H0}, 0) IsNot Nothing Then Return EcuState.RecoverMode
            If SendCommand(New Byte() {&H7B}, New Byte() {&H0, &H1, &H1}, 0) IsNot Nothing Then Return EcuState.RecoverNew
            Dim ws = SendCommand(New Byte() {&H7E}, New Byte() {&H1, &H1, &H0}, 0)
            If ws IsNot Nothing Then
                If ws.Data.Length > 1 AndAlso ws.Data(1) = &HF0 Then Return EcuState.WriteError
                Return EcuState.WriteMode
            End If
            If SendCommand(New Byte() {&H82, &H82, &H0}, New Byte() {&H0, &H0, &H0, &H8}, 0) IsNot Nothing Then Return EcuState.ReadMode
            Return If(t0 IsNot Nothing, EcuState.Unknown, EcuState.Off)
        End SyncLock
    End Function

    Public Shared Function StateText(s As EcuState) As String
        Select Case s
            Case EcuState.OK : Return "ปกติ (วินิจฉัย)"
            Case EcuState.ReadMode : Return "โหมดอ่านแฟลช"
            Case EcuState.WriteMode : Return "โหมดเขียน (bootloader)"
            Case EcuState.RecoverMode : Return "โหมดกู้ (เก่า)"
            Case EcuState.RecoverNew : Return "โหมดกู้ (ใหม่)"
            Case EcuState.WriteError : Return "bootloader แจ้งผิดพลาด"
            Case EcuState.Off : Return "ไม่ตอบสนอง"
            Case Else : Return "ไม่ทราบสถานะ"
        End Select
    End Function

    ' =============================================================== ปลดล็อก / ตรวจว่าอ่านแฟลชได้ไหม
    ' ลองอ่าน 8 ไบต์ที่ตำแหน่ง addr ด้วย 82 82 00 (คำสั่งเดียวกับที่ HondaECU ใช้ตรวจโหมดอ่าน)
    Public Function ProbeRead(Optional addr As Integer = 0) As Boolean
        Dim r = SendCommand(New Byte() {&H82, &H82, &H0}, Cat(FormatRead(addr), New Byte() {&H8}), 0, 400)
        Return r IsNot Nothing AndAlso r.Length = 13
    End Function

    ' ปลดล็อก ECU แบบ HondaECU: ส่ง service 0x27 สองเฟรม = E0 + รหัสไบต์ 0-6, E0 + รหัสไบต์ 7 เป็นต้นไป
    ' (รหัสเป็นของกล่องแต่ละตัว — ไม่ได้อยู่ในโอเพนซอร์ส ผู้ใช้ต้องใส่เอง)
    Public Function Unlock(password As Byte()) As Boolean
        If password Is Nothing OrElse password.Length < 8 Then Return False
        SyncLock _io
            Dim p1 = SendCommand(New Byte() {&H27}, Cat(New Byte() {&HE0}, password.Take(7).ToArray()))
            Dim p2 = SendCommand(New Byte() {&H27}, Cat(New Byte() {&HE0}, password.Skip(7).ToArray()))
            Return p1 IsNot Nothing AndAlso p2 IsNot Nothing
        End SyncLock
    End Function

    ''' <summary>เตรียมอ่านแฟลช: คืนตำแหน่งเริ่มอ่านที่ ECU ตอบ (จากรายการ candidates) หรือ -1 ถ้าอ่านไม่ได้</summary>
    Public Function PrepareRead(candidates As Integer(), password As Byte()) As Integer
        For Each a In candidates
            If ProbeRead(a) Then Return a
        Next
        If password IsNot Nothing Then
            WriteLog("ECU ยังไม่ตอบคำสั่งอ่าน — ส่งรหัสปลดล็อก (0x27)...")
            If Unlock(password) Then
                WriteLog("ECU รับรหัสปลดล็อกแล้ว")
                For Each a In candidates
                    If ProbeRead(a) Then Return a
                Next
                WriteLog("ปลดล็อกแล้วแต่ยังอ่านแฟลชไม่ได้ [" & LastDebug & "]")
            Else
                WriteLog("ECU ไม่ตอบรหัสปลดล็อก [" & LastDebug & "]")
            End If
        End If
        Return -1
    End Function

    ' อ่านตารางแบบเร็ว (ไม่ retry) ใช้สแกนหาตารางที่ ECU ตอบ
    Public Function ReadTableFast(table As Byte, Optional timeoutMs As Integer = 150) As Byte()
        Dim r = SendCommand(New Byte() {&H72}, New Byte() {&H71, table}, 0, timeoutMs)
        If r Is Nothing Then Return Nothing
        Return r.Data
    End Function

    ' อ่านตารางข้อมูล (0x00 = ECU ID, 0x11 = ข้อมูลเครื่องยนต์ ฯลฯ)
    Public Function ReadTable(table As Byte) As Byte()
        Dim r = SendCommand(New Byte() {&H72}, New Byte() {&H71, table})
        If r Is Nothing Then Return Nothing
        Return r.Data
    End Function

    ' รหัสปัญหา DTC : current = 0x74, past = 0x73
    Public Function ReadDtc() As List(Of String)
        Dim result As New List(Of String)
        For Each kind As Byte In New Byte() {&H74, &H73}
            For idx As Integer = 0 To 15
                Dim r = SendCommand(New Byte() {&H72}, New Byte() {kind, CByte(idx)})
                If r Is Nothing OrElse r.Data.Length < 3 Then Exit For
                Dim any As Boolean = False
                For j = 3 To r.Data.Length - 1
                    If r.Data(j) <> 0 Then
                        any = True
                        result.Add(If(kind = &H74, "ปัจจุบัน: ", "อดีต: ") & r.Data(j).ToString("X2"))
                    End If
                Next
                If Not any Then Exit For
            Next
        Next
        Return result
    End Function

    ' อ่านค่าสดจากตาราง 0x11 (+0x13 ถ้ามี)
    ' หมายเหตุ: ตำแหน่ง/สเกลอ้างอิงจาก HondaECU รุ่นทั่วไป ถ้ารุ่นไหนค่าเพี้ยนให้แก้ที่นี่ที่เดียว
    Public Property LastTable11 As Byte()

    Public Function ReadLive() As LiveData
        Dim t = ReadTable(&H11)
        If t Is Nothing Then Return Nothing
        LastTable11 = t
        If t.Length < 16 Then Return Nothing
        Dim d = t.Skip(2).ToArray()       ' ตัด [71 11] ออก
        Dim L As New LiveData With {.Valid = True}
        L.Rpm = (CInt(d(0)) << 8) Or d(1)
        L.Tps = d(3) / 1.6
        L.Ect = d(5) - 40
        L.Iat = d(7) - 40
        L.Map = d(9)
        L.Batt = d(12) / 10.0
        L.Speed = d(13)
        If d.Length > 16 Then
            L.HasInj = True
            L.Inj = ((CInt(d(14)) << 8) Or d(15)) / 1000.0
            L.Ign = d(16) / 2.0 - 64
        End If
        Dim t13 = ReadTable(&H13)
        If t13 IsNot Nothing AndAlso t13.Length > 4 Then
            L.HasO2 = True
            L.O2 = t13(2) / 51.2           ' 0-5V
            L.Eot = t13(4) - 40
        End If
        Return L
    End Function

    Public Function ClearDtc() As Boolean
        Return SendCommand(New Byte() {&H72}, New Byte() {&H60, &H3}) IsNot Nothing
    End Function

    ' =============================================================== ดูดไฟล์
    ' ลำดับไบต์ที่อยู่ตาม HondaECU: [บิต16-23, บิต0-7, บิต8-15]
    Private Shared Function FormatRead(location As Integer) As Byte()
        Return New Byte() {CByte((location >> 16) And &HFF), CByte(location And &HFF), CByte((location >> 8) And &HFF)}
    End Function

    ''' <param name="startAddr">ตำแหน่งเริ่มอ่าน (ไบต์)</param>
    ''' <param name="maxSize">0 = ตรวจขนาดอัตโนมัติ (อ่านจนกว่า ECU ไม่ตอบ)</param>
    Public Function ReadFlash(startAddr As Integer, maxSize As Integer, progress As Action(Of Integer, Integer),
                              ct As CancellationToken) As Byte()
        ' โหมดเร็ว: ขอทีละ 128 ไบต์ — ถ้า ECU ไม่รับจะถอยทีละขั้น 128 -> 64 -> 32 -> 12 (12 = ตามต้นฉบับ HondaECU)
        ' คอขวดจริงคือสาย K-line 10400 baud (~1 KB/วินาที) การใหญ่ขึ้นช่วยลดส่วนหัวคำสั่งที่ต้องส่งซ้ำ ๆ เท่านั้น
        Dim ladder As Integer() = {128, 64, 32, 12}
        Dim rung As Integer = 0
        While rung < ladder.Length - 1 AndAlso ladder(rung) > FastReadChunk
            rung += 1
        End While
        Dim okAtRung As Integer = 0
        Dim retried As Boolean = False
        Dim total As Integer = If(maxSize > 0, maxSize, 1024 * 1024)
        Dim out As New List(Of Byte)(total)
        Dim done As Integer = 0
        Dim lastReport As Long = 0
        Dim sw = System.Diagnostics.Stopwatch.StartNew()
        While done < total
            ct.ThrowIfCancellationRequested()
            Dim chunk As Integer = ladder(rung)
            Dim size As Integer = Math.Min(chunk, total - done)
            Dim loc = startAddr + done
            Dim fast As Boolean = chunk > 12
            Dim r = SendCommand(New Byte() {&H82, &H82, &H0}, Cat(FormatRead(loc), New Byte() {CByte(size)}),
                                If(fast, 0, 3), If(fast, 400, 500))
            If r Is Nothing OrElse r.Length <> size + 5 Then
                If fast Then
                    ' เคยอ่านผ่านมาหลายบล็อกแล้วเพิ่งพลาด = น่าจะสัญญาณรบกวนชั่วคราว ลองซ้ำที่ขนาดเดิมอีกครั้งก่อนถอย
                    If okAtRung >= 8 AndAlso Not retried Then
                        retried = True
                        WriteLog($"บล็อก {chunk} ไบต์พลาดที่ 0x{loc:X6} -> ลองซ้ำที่ขนาดเดิม  [{LastDebug}]")
                        Continue While
                    End If
                    rung += 1 : okAtRung = 0 : retried = False
                    WriteLog($"บล็อก {chunk} ไบต์ไม่ผ่านที่ 0x{loc:X6} -> ลดเป็น {ladder(rung)} ไบต์  [{LastDebug}]")
                    Continue While
                End If
                If maxSize = 0 AndAlso done >= 16 * 1024 Then
                    WriteLog($"ECU หยุดตอบที่ 0x{loc:X6} -> ถือว่าเป็นขนาดแฟลช")
                    If done Mod &H1000 <> 0 Then WriteLog($"เตือน: ขนาดที่ได้ {done} ไบต์ ไม่ลงตัว 4 KB — ตรวจไฟล์ให้ดี")
                    Exit While
                End If
                Dim hint As String = If(done = 0, "ECU ไม่ตอบคำสั่งอ่านแฟลช (ส่วนใหญ่เพราะ ECU ยังล็อก/อยู่โหมดปกติ ต้องปลดล็อกก่อน)" & vbCrLf,
                                        If(maxSize = 0, $"ได้ข้อมูลแค่ {done} ไบต์แล้วหยุด (สายหลุด/ไฟตก?)" & vbCrLf, ""))
                Throw New Exception(hint & $"อ่านไม่สำเร็จที่ตำแหน่ง 0x{loc:X6}  [{LastDebug}]")
            End If
            out.AddRange(r.Data)
            done += size
            okAtRung += 1 : retried = False
            If progress IsNot Nothing AndAlso (sw.ElapsedMilliseconds - lastReport > 200 OrElse done >= total) Then
                lastReport = sw.ElapsedMilliseconds
                progress(done, If(maxSize > 0, maxSize, 0))
            End If
        End While
        If progress IsNot Nothing Then progress(done, If(maxSize > 0, maxSize, 0))
        Return out.ToArray()
    End Function

    ' =============================================================== อัดไฟล์
    '  ลำดับคำสั่งตรงกับ eculib (HondaECU): do_init_write -> get_write_status -> รอ 11 วิ -> do_erase -> เขียนบล็อก -> do_post_write
    Private Sub Pause(ms As Integer)
        Thread.Sleep(ms)
    End Sub

    ' ECU ปกติ -> เข้าโหมดเขียน (eculib.do_init_write: type 7D, หน่วง 0.5 วิ ทุกคำสั่ง)
    Public Function EnterWriteMode() As Boolean
        Dim cmds As Byte()() = {
            New Byte() {&H1, &H1, &H1},
            New Byte() {&H1, &H1, &H2},
            New Byte() {&H1, &H1, &H3},
            New Byte() {&H1, &H2, &H50, &H47, &H4D},
            New Byte() {&H1, &H3, &H2D, &H46, &H49}}
        Dim okCount As Integer = 0
        For Each c In cmds
            If SendCommand(New Byte() {&H7D}, c) Is Nothing Then
                WriteLog("ไม่ตอบคำสั่ง 7D " & ToHex(c))
            Else
                okCount += 1
            End If
            Pause(500)
        Next
        Pause(100)
        Return okCount > 0
    End Function

    ' ECU โหมดกู้ใหม่ (RECOVER_NEW) -> เข้าโหมดเขียน (eculib.do_init_recover + 72 00 F1 + 27 00 01 00)
    Public Function EnterRecoverMode() As Boolean
        Dim cmds As Byte()() = {
            New Byte() {&H0, &H1, &H1},
            New Byte() {&H0, &H1, &H2},
            New Byte() {&H0, &H1, &H3},
            New Byte() {&H0, &H2, &H76, &H3, &H17},
            New Byte() {&H0, &H3, &H75, &H5, &H13}}
        Dim okCount As Integer = 0
        For Each c In cmds
            If SendCommand(New Byte() {&H7B}, c) Is Nothing Then
                WriteLog("ไม่ตอบคำสั่ง 7B " & ToHex(c))
            Else
                okCount += 1
            End If
            Pause(500)
        Next
        SendCommand(New Byte() {&H72}, New Byte() {&H0, &HF1})
        Pause(1000)
        SendCommand(New Byte() {&H27}, New Byte() {&H0, &H1, &H0})
        Pause(100)
        Return okCount > 0
    End Function

    ' สถานะ bootloader (7E 01 01 00): Nothing = ไม่ตอบ, data(1)=0xF0 = ผิดพลาด
    Public Function GetWriteStatus() As KResponse
        Return SendCommand(New Byte() {&H7E}, New Byte() {&H1, &H1, &H0})
    End Function

    ' รอ 11 วิ -> สั่งลบแฟลช -> รอจน ECU รายงานลบเสร็จ (7E 01 05 ตอบ 0x00)
    Public Function PreWrite(ct As CancellationToken) As Boolean
        Dim ws = GetWriteStatus()
        If ws Is Nothing Then
            WriteLog("ECU ไม่ตอบสถานะโหมดเขียน (7E 01 01 00) [" & LastDebug & "]")
            Return False
        End If
        If ws.Data.Length > 1 AndAlso ws.Data(1) = &HF0 Then
            WriteLog("bootloader แจ้งผิดพลาด (0xF0) — ปิด/เปิดกุญแจแล้วลองใหม่")
            Return False
        End If

        WriteLog("รอ ECU เตรียมตัว 11 วินาที...")
        For i = 1 To 110
            ct.ThrowIfCancellationRequested()
            Thread.Sleep(100)
        Next

        ' จากจุดนี้ไม่เช็คการยกเลิกอีก (ลบแฟลชค้างครึ่งๆ กลางๆ อันตรายกว่า)
        ErasedStarted = True
        Dim cmds As Byte()() = {
            New Byte() {&H1, &H2},
            New Byte() {&H1, &H3, &H0, &H0},
            New Byte() {&H1, &HB, &H0, &H0, &H0, &HFF, &HFF, &HFF},
            New Byte() {&H1, &HE, &H1, &H90},
            New Byte() {&H1, &H1, &H1},
            New Byte() {&H1, &H4, &HFF}}
        Dim lastOk As Boolean = False
        For Each c In cmds
            lastOk = SendCommand(New Byte() {&H7E}, c) IsNot Nothing
            If Not lastOk Then WriteLog("ไม่ตอบคำสั่งลบ 7E " & ToHex(c))
            Pause(500)
        Next
        If Not lastOk Then
            WriteLog("ECU ไม่รับคำสั่งลบแฟลช [" & LastDebug & "]")
            Return False
        End If

        WriteLog("กำลังลบแฟลช...")
        Pause(2000)
        Dim sw = System.Diagnostics.Stopwatch.StartNew()
        Dim misses As Integer = 0
        While sw.Elapsed.TotalSeconds < 90
            Dim r = SendCommand(New Byte() {&H7E}, New Byte() {&H1, &H5})
            If r Is Nothing Then
                misses += 1
                If misses >= 5 Then
                    WriteLog("ECU เงียบระหว่างลบแฟลช [" & LastDebug & "]")
                    Return False
                End If
            Else
                misses = 0
                If r.Data.Length > 1 Then
                    If r.Data(1) = &H0 Then
                        GetWriteStatus()
                        Return True
                    End If
                    If r.Data(1) = &HFA Then
                        WriteLog("ลบแฟลชผิดพลาด (บล็อกเสีย 0xFA)")
                        Return False
                    End If
                End If
            End If
            Pause(100)
        End While
        WriteLog("ลบแฟลชนานเกินไป (เกิน 90 วินาที)")
        Return False
    End Function

    Private Shared Function Addr2(v As Integer) As Byte()
        Return New Byte() {CByte((v >> 8) And &HFF), CByte(v And &HFF)}
    End Function

    ''' <param name="startOffset">ตำแหน่งเริ่มเขียน (ไบต์ ต้องหาร 16 ลงตัว) เช่น 0x8000 สำหรับไฟล์ 64KB</param>
    Public Function WriteFlashBlocks(bin As Byte(), startOffset As Integer, progress As Action(Of Integer, Integer),
                                     ct As CancellationToken) As Boolean
        ' ตามต้นฉบับ: เริ่มที่บล็อก 128 ไบต์ ถ้าบล็อกแรกไม่ผ่านลดเป็น 64 ไบต์ (ขยับที่อยู่ทีละ 4 หน่วย + ส่ง 7E 01 07 ทุก 2 บล็อก)
        Dim blk As Integer = 128
        Dim z As Integer = 8                       ' ก้าวที่อยู่ในหน่วย 16 ไบต์
        Dim offU As Integer = startOffset \ 16
        Dim maxi As Integer = bin.Length \ blk
        Dim i As Integer = 0
        While i < maxi
            ct.ThrowIfCancellationRequested()
            Dim startAddr As Integer = offU + z * i
            Dim nextAddr As Integer = offU + z * (i + 1)
            Dim endAddr As Integer = If(i = maxi - 1, 0, nextAddr)
            Dim chunk(blk - 1) As Byte
            Array.Copy(bin, i * blk, chunk, 0, blk)
            Dim x = Cat(Addr2(startAddr), chunk, Addr2(endAddr))
            Dim payload = Cat(New Byte() {&H1, &H6}, x, New Byte() {Checksum8bit(x), ChecksumHonda(x)})

            Dim r = SendCommand(New Byte() {&H7E}, payload, 1, 1000)
            If r Is Nothing Then
                If i = 0 AndAlso blk = 128 Then
                    WriteLog("บล็อก 128 ไบต์ไม่ผ่าน -> ลองบล็อก 64 ไบต์  [" & LastDebug & "]")
                    blk = 64 : z = 4 : maxi = bin.Length \ blk
                    Continue While
                End If
                WriteLog($"เขียนบล็อก {i} (0x{i * blk:X6}) ไม่สำเร็จ  [{LastDebug}]")
                Return False
            End If
            If r.Length = 7 Then
                ' ECU ตอบกลับที่อยู่ — ต้องเป็นบล็อกถัดไป ถ้าไม่ตรงถือว่าลำดับเพี้ยน
                Dim got As Integer = If(r.Data.Length > 3, (CInt(r.Data(2)) << 8) Or r.Data(3), -1)
                If got <> (nextAddr And &HFFFF) Then
                    WriteLog($"ECU ตอบที่อยู่ไม่ตรงบล็อก {i}: ได้ 0x{got:X4} ต้องเป็น 0x{(nextAddr And &HFFFF):X4}")
                    Return False
                End If
            End If
            i += 1
            If blk = 64 AndAlso i Mod 2 = 0 Then
                SendCommand(New Byte() {&H7E}, New Byte() {&H1, &H7})
                Pause(200)
            End If
            If progress IsNot Nothing AndAlso (i Mod 4 = 0 OrElse i = maxi) Then
                progress(Math.Min(i * blk, bin.Length), bin.Length)
            End If
        End While
        Return True
    End Function

    ' eculib.do_post_write: 7E 01 09 / 0A / 0C / 0D (หน่วง 0.5 วิ) สำเร็จเมื่อ 0D ตอบ 0x0F
    Public Function PostWrite() As Boolean
        For Each c As Byte In New Byte() {&H9, &HA, &HC}
            SendCommand(New Byte() {&H7E}, New Byte() {&H1, c})
            Pause(500)
        Next
        Dim r = SendCommand(New Byte() {&H7E}, New Byte() {&H1, &HD})
        Pause(500)
        Return r IsNot Nothing AndAlso r.Data.Length > 1 AndAlso r.Data(1) = &HF
    End Function

    ' ===================================================== checksum ของไฟล์ BIN
    ' ไฟล์ Honda: ผลรวมทุกไบต์ mod 256 ต้องเท่ากับ 0 (มีไบต์ checksum อยู่ที่ตำแหน่งหนึ่งในไฟล์)
    Public Shared Function FileSum(bin As Byte()) As Integer
        Dim s As Integer = 0
        For Each b In bin : s += b : Next
        Return s And &HFF
    End Function

    Public Shared Sub FixChecksum(bin As Byte(), offset As Integer)
        bin(offset) = 0
        bin(offset) = CByte((256 - FileSum(bin)) And &HFF)
    End Sub
End Class
