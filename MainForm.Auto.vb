' ============================================================================
'  MainForm.Auto.vb  -  เชื่อมต่ออัตโนมัติเมื่อเปิดสวิตช์กุญแจ + แสดง ECU ID / BIN ID / รหัสกล่อง ในช่องหน้า FLASH
'
'  ทำงานอย่างไร
'   1) เสียบสาย K-line แล้วบิดกุญแจ ON  -> โปรแกรมตรวจหา ECU เองทุก ~2.5 วินาที (เบื้องหลัง ไม่เขียน Log รบกวน)
'   2) ECU ตอบ -> เชื่อมต่อ + อ่านรหัสกล่องทันที -> ช่องข้อมูลบนหน้า FLASH (infoK) แสดง ECU ID / BIN ID / รหัสกล่อง
'   3) ปิดสวิตช์กุญแจ / สายหลุด -> Ping ไม่ตอบ 3 รอบติด -> ตัดการเชื่อมต่อ ล้างช่อง แล้วรอจับ ECU ใหม่เอง
'   4) กดปุ่ม "ตัดการเชื่อมต่อ" เอง = หยุดต่ออัตโนมัติ จนกว่าจะกด "เชื่อมต่อ" ใหม่ (หรือติ๊กในหน้า ตั้งค่า)
'
'  ความหมายของช่อง
'   ECU ID    = ข้อมูล ID ที่กล่องตอบกลับมา (ตาราง 0x00 ไม่รวมหัว 71 00)
'   BIN ID    = ECM ID 5 ไบต์ — รหัสเดียวกับที่ฝังอยู่ในไฟล์ BIN ของกล่องนี้ (ใช้เทียบกับไฟล์ตอนอัด)
'   รหัสกล่อง = Part Code + รุ่น จากตารางรุ่น (ecudb.csv + ตารางในตัวจาก HondaECU)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO.Ports
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private chkAutoWatch As New CheckBox With {.Text = "ต่อ ECU อัตโนมัติเมื่อเปิดกุญแจ", .Checked = True, .ForeColor = Theme.TextC,
                                               .AutoSize = True, .Margin = New Padding(4, 10, 4, 0)}
    Private autoWatch As Boolean = True       ' False = ผู้ใช้กด "ตัดการเชื่อมต่อ" เอง จึงไม่ต่อให้ใหม่
    Private autoBusy As Boolean = False       ' กำลังตรวจรอบนี้อยู่ (กันซ้อน)
    Private connecting As Boolean = False     ' กำลังค้นหา/ต่อ ECU
    Private quietProbe As Boolean = False     ' การค้นหาครั้งนี้เป็นแบบเงียบ (โปรแกรมทำเอง ไม่ใช่ผู้ใช้กดต่อ) — ไม่ขวางการอัปเดต
    Private autoFails As Integer = 0          ' Ping ไม่ตอบติดกันกี่รอบ
    Private lastPortSet As String = Nothing   ' รายชื่อพอร์ตรอบก่อน (ไว้ดูว่าเพิ่งเสียบสาย)
    Private lastWaitMsg As String = ""
    Private autoTimer As System.Windows.Forms.Timer

    Private Sub NoLog(s As String)
    End Sub

    ' ------------------------------------------------------------- ช่อง ECU ID / BIN ID / รหัสกล่อง (infoK หน้า FLASH)
    Private Sub ClearBoxInfo(reason As String)
        If InvokeRequired Then
            BeginInvoke(New MethodInvoker(Sub() ClearBoxInfo(reason)))
            Return
        End If
        For i = 0 To 2 : infoK.SetValue(i, "—") : Next
        ecuModelKey = "" : detectedModel = "" : ecuReadable = -1
        lblReadModel.Text = "ยังไม่ทราบรุ่น"
        SetEcuInfo("ยังไม่ได้อ่านข้อมูล ECU")
        If reason <> "" Then SetState(reason, Theme.Warn)
    End Sub

    Private Sub ShowWait(msg As String)
        If msg = lastWaitMsg Then Return
        lastWaitMsg = msg
        SetState(msg, Theme.Warn)
    End Sub

    ' ------------------------------------------------------------- รายการพอร์ตที่จะลอง
    ' พอร์ตที่เลือกไว้ก่อน; allPorts = ไล่ลองพอร์ตอื่นด้วย (ข้ามพอร์ต Wideband ที่เปิดใช้อยู่)
    Private Function BuildPortList(allPorts As Boolean) As List(Of String)
        Dim ports As New List(Of String)
        Dim skip As String = Nothing
        If wbPort IsNot Nothing Then skip = wbPort.PortName
        Dim sel = TryCast(cboPort.SelectedItem, String)
        If Not String.IsNullOrEmpty(sel) AndAlso sel <> skip Then ports.Add(sel)
        If allPorts Then
            Dim all = SerialPort.GetPortNames().ToList()
            all.Sort() : all.Reverse()
            For Each pn In all
                If pn <> skip AndAlso Not ports.Contains(pn) Then ports.Add(pn)
            Next
        End If
        Return ports
    End Function

    ' ------------------------------------------------------------- ต่อ ECU
    ' ใช้ร่วมกันทั้งปุ่ม "เชื่อมต่อ" และการตรวจจับอัตโนมัติ (quiet = เงียบ: ไม่เขียน Log/สถานะเมื่อยังไม่พบ ECU)
    Private Async Function TryConnect(ports As List(Of String), quiet As Boolean) As Task(Of Boolean)
        If connected Then Return True
        If connecting Then Return False
        connecting = True
        quietProbe = quiet
        Dim foundPort = ""
        Dim ok = False
        Try
            If quiet Then
                ecu.Log = AddressOf NoLog
            Else
                btnConnect.Enabled = False
                SetState("กำลังค้นหาสาย K-line / ECU...", Theme.Accent2)
            End If
            ecu.FastReadChunk = If(chkFastRead.Checked, 128, 12)
            ecu.HasEcho = chkEcho.Checked
            ok = Await Task.Run(Function()
                                    For Each pn In ports
                                        Try
                                            ecu.Log.Invoke("ลองพอร์ต " & pn)
                                            ecu.Open(pn)
                                            If ecu.Init() Then foundPort = pn : Return True
                                            ecu.HasEcho = Not ecu.HasEcho
                                            Thread.Sleep(300)
                                            If ecu.Init() Then foundPort = pn : Return True
                                            ecu.HasEcho = Not ecu.HasEcho
                                        Catch ex As Exception
                                            ecu.Log.Invoke(pn & ": " & ex.Message)
                                        End Try
                                        ecu.Close()
                                    Next
                                    Return False
                                End Function)
        Finally
            ecu.Log = AddressOf Log
            connecting = False
            quietProbe = False
            If Not quiet Then btnConnect.Enabled = True
        End Try

        If ok Then
            If Not cboPort.Items.Contains(foundPort) Then cboPort.Items.Add(foundPort)
            cboPort.SelectedItem = foundPort
            If ecu.HasEcho <> chkEcho.Checked Then
                chkEcho.Checked = ecu.HasEcho
                Log("ตรวจพบสายแบบ " & If(ecu.HasEcho, "มี Echo", "ไม่มี Echo") & " — ตั้งค่าอัตโนมัติแล้ว")
            End If
            connected = True
            autoFails = 0
            lastWaitMsg = ""
            UpdateConnUi()
            Log($"ตรวจพบ ECU ทาง {foundPort} — เชื่อมต่อสำเร็จ")
            SetState("เชื่อมต่อแล้ว — กำลังอ่านรหัสกล่อง...", Theme.Good)
            RunOp("อ่านข้อมูล ECU (ตรวจรุ่นอัตโนมัติ)", AddressOf DoReadId)
        Else
            ecu.Close()
            If Not quiet Then
                Log("ECU ไม่ตอบ — เช็คสาย, บิดกุญแจ ON, สวิตช์ RUN, ลองสลับ Echo")
                SetState("ECU ไม่ตอบสนอง" & If(autoWatch, " — เปิดสวิตช์กุญแจแล้วโปรแกรมจะต่อให้เอง", ""), Theme.Bad)
                UpdateConnUi()
            End If
        End If
        Return ok
    End Function

    ' ใช้ก่อนงานที่ต้องมี ECU (เช่นปุ่มดูดไฟล์): ถ้ายังไม่เชื่อมต่อ ลองต่อให้เอง แล้วรองานอ่านรหัสกล่องหลังต่อจบก่อน
    Private Async Function EnsureConnected() As Task(Of Boolean)
        Dim t0 = DateTime.UtcNow
        While connecting AndAlso (DateTime.UtcNow - t0).TotalSeconds < 15
            Await Task.Delay(100)
        End While
        If Not connected Then
            Dim ports = BuildPortList(True)
            If ports.Count = 0 Then
                SetState("ไม่พบพอร์ต COM — เสียบสาย K-line (USB) แล้วกด ↻", Theme.Bad)
                Return False
            End If
            autoWatch = chkAutoWatch.Checked
            Await TryConnect(ports, False)
        End If
        If Not connected Then Return False
        t0 = DateTime.UtcNow
        While busy AndAlso (DateTime.UtcNow - t0).TotalSeconds < 30
            Await Task.Delay(100)
        End While
        Return connected AndAlso Not busy
    End Function

    Private Async Function WaitIdle(maxSec As Integer) As Task
        Dim t0 = DateTime.UtcNow
        While busy AndAlso (DateTime.UtcNow - t0).TotalSeconds < maxSec
            Await Task.Delay(100)
        End While
    End Function

    ' ------------------------------------------------------------- ตรวจจับตอนเปิดสวิตช์กุญแจ
    Private Sub StartAutoWatch()
        autoWatch = chkAutoWatch.Checked
        AddHandler chkAutoWatch.CheckedChanged, Sub() autoWatch = chkAutoWatch.Checked
        lastPortSet = String.Join(",", SerialPort.GetPortNames().OrderBy(Function(x) x))   ' ตอนเปิดโปรแกรมเพิ่งลองทุกพอร์ตไปแล้ว
        autoTimer = New System.Windows.Forms.Timer With {.Interval = 2500}
        AddHandler autoTimer.Tick, AddressOf OnAutoTick
        autoTimer.Start()
    End Sub

    Private Async Sub OnAutoTick(sender As Object, e As EventArgs)
        If autoBusy OrElse busy OrElse connecting Then Return
        autoBusy = True
        Try
            If connected Then
                ' ECU ยังตอบอยู่ไหม (ปิดสวิตช์กุญแจ/สายหลุด = ไม่ตอบ)
                Dim alive = Await Task.Run(Function() ecu.IsOpen AndAlso ecu.Ping())
                If busy OrElse Not connected Then Return
                If alive Then
                    autoFails = 0
                Else
                    autoFails += 1
                    If autoFails >= 3 Then Await DropConnection("ECU เงียบ (ปิดสวิตช์กุญแจหรือสายหลุด) — เปิดสวิตช์แล้วโปรแกรมจะต่อให้เอง")
                End If
            ElseIf autoWatch Then
                Dim names = SerialPort.GetPortNames()
                Dim setKey = String.Join(",", names.OrderBy(Function(x) x))
                Dim changed = (lastPortSet Is Nothing OrElse setKey <> lastPortSet)
                lastPortSet = setKey
                If changed Then RefreshPorts()
                If names.Length = 0 Then
                    ShowWait("ไม่พบสาย K-line — เสียบสาย USB แล้วเปิดสวิตช์กุญแจ")
                    Return
                End If
                Dim sel = TryCast(cboPort.SelectedItem, String)
                Dim selOk = (sel IsNot Nothing AndAlso names.Contains(sel))
                ' เพิ่งเสียบสาย (รายชื่อพอร์ตเปลี่ยน) = ลองทุกพอร์ต; ปกติลองเฉพาะพอร์ตที่เลือกไว้
                If Not changed AndAlso Not selOk Then Return
                Dim ports = BuildPortList(changed)
                If ports.Count = 0 Then Return
                ShowWait("รอเปิดสวิตช์กุญแจ… (โปรแกรมกำลังตรวจหา ECU ให้อัตโนมัติ)")
                Await TryConnect(ports, True)
            End If
        Catch
        Finally
            autoBusy = False
        End Try
    End Sub

    Private Async Function DropConnection(reason As String) As Task
        Await Task.Run(Sub() StopLive())
        ecu.Close()
        connected = False
        autoFails = 0
        live = New LiveData()
        UpdateConnUi()
        ClearBoxInfo(reason)
        Log("ตัดการเชื่อมต่อ: " & reason)
        lastWaitMsg = ""
        ShowWait("รอเปิดสวิตช์กุญแจ… (โปรแกรมกำลังตรวจหา ECU ให้อัตโนมัติ)")
    End Function
End Class
