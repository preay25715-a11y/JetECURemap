' ============================================================================
'  MainForm.Tune.vb  -  หน้า TUNE (ตาราง 2D/3D, Undo/Redo, Copy/Paste, ชุดตาราง)
'                      และหน้า AFR LOG (บันทึก AFR ตามช่องตาราง + แก้น้ำมันอัตโนมัติ)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private Class TablePreset
        Public Name As String
        Public Offset As String
        Public Rows As Integer
        Public Cols As Integer
        Public Type As String
        Public Scale As String
        Public RpmAxis As String
        Public TpsAxis As String
    End Class

    Private ReadOnly tablesFile As String = Path.Combine(Application.StartupPath, "tables.ini")
    Private presets As New List(Of TablePreset)
    Private lastTableName As String = ""

    Private bin As Byte()
    Private binOriginal As Byte()
    Private binPath As String = ""
    Private grid As New DataGridView
    Private surface As New Surface3D With {.Dock = DockStyle.Fill, .Visible = False}
    Private cboTable As ComboBox = DarkCombo(New String() {}, 180)
    Private txtTblName As TextBox = DarkText("น้ำมัน 1-4", 110)
    Private txtOffset As TextBox = DarkText("0x2000", 76)
    Private numRows As NumericUpDown = DarkNum(29, 1, 64)
    Private numCols As NumericUpDown = DarkNum(25, 1, 64)
    Private cboType As ComboBox = DarkCombo(New String() {"U16 BE", "U16 LE", "U8"}, 80)
    Private txtScale As TextBox = DarkText("0.004", 60)
    Private txtRpmAxis As TextBox = DarkText("840,1100,1200,1300,1400,1500,1600,1800,2000,2250,2500,2750,3000,3250,3500,4000,4500,5000,5500,6000,6500,7000,7500,7750,8000,8500,9000,9500,9800", 170)
    Private txtTpsAxis As TextBox = DarkText("0,0.4,0.8,1.2,1.9,2.5,3,3.5,4,4.9,5.9,7.9,9.9,11.9,13.9,15.9,18.6,20.9,26.4,31.8,39.5,44.7,50,59.3,72", 170)
    Private lblBin As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .Text = "BIN: (ยังไม่ได้เปิดไฟล์)", .Margin = New Padding(6, 6, 6, 0)}
    Private lblLiveTune As New Label With {.Dock = DockStyle.Fill, .ForeColor = Theme.TextC, .TextAlign = ContentAlignment.MiddleRight}
    Private btnLive As New NeonButton With {.Text = "● LIVE", .Width = 96, .Selected = True, .Glow = Theme.Good}
    Private btn3D As New NeonButton With {.Text = "3D", .Width = 64}
    Private liveOn As Boolean = True

    Private tblOffset, tblRows, tblCols As Integer
    Private tblType As String = "U16 BE"
    Private tblScale As Double = 1
    Private rpmAxis As Double() = {}
    Private tpsAxis As Double() = {}
    Private undoStack As New Stack(Of List(Of Integer()))     ' แต่ละรายการ {r, c, old, new}
    Private redoStack As New Stack(Of List(Of Integer()))
    Private clipBuf As Double(,)
    Private liveRow As Integer = -1, liveCol As Integer = -1
    Private loadingGrid As Boolean = False
    Private tMin As Double = 0, tMax As Double = 1

    ' AFR LOG
    Private afrGrid As New DataGridView
    Private afrSum As Double(,)
    Private afrCnt As Integer(,)
    Private afrRec As Boolean = False
    Private btnRec As New NeonButton With {.Text = "● REC", .Width = 100, .Glow = Theme.Good}
    Private lblAfrInfo As New Label With {.AutoSize = True, .ForeColor = Theme.Warn, .Margin = New Padding(10, 16, 6, 0), .Font = Theme.UiFont(11)}
    Private numAfrTarget As New NumericUpDown With {.Minimum = 10, .Maximum = 16, .DecimalPlaces = 1, .Increment = 0.1D, .Value = 13.0D,
                                                    .Width = 70, .BackColor = Theme.PanelC, .ForeColor = Theme.TextC, .Margin = New Padding(4, 13, 4, 0)}
    Private numAfrMin As NumericUpDown = DarkNum(3, 1, 100)
    Private afrTick As Integer = 0

    ' ======================================================================= UI
    Private Sub StyleGrid(g As DataGridView)
        With g
            .Dock = DockStyle.Fill
            .BackgroundColor = Theme.PanelC
            .BorderStyle = BorderStyle.None
            .GridColor = Color.FromArgb(8, 12, 22)
            .EnableHeadersVisualStyles = False
            .AllowUserToAddRows = False : .AllowUserToDeleteRows = False
            .AllowUserToResizeRows = False : .AllowUserToResizeColumns = False
            .SelectionMode = DataGridViewSelectionMode.CellSelect
            .RowHeadersWidth = 70
            .ColumnHeadersHeight = 34
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            .RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            .AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
            .DefaultCellStyle.Font = New Font("Consolas", 9.5F, FontStyle.Bold)
            .DefaultCellStyle.ForeColor = Color.Black
            .DefaultCellStyle.BackColor = Theme.PanelC
            .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            .DefaultCellStyle.SelectionBackColor = Color.White
            .DefaultCellStyle.SelectionForeColor = Color.Black
            .ColumnHeadersDefaultCellStyle.BackColor = Theme.Panel2C
            .ColumnHeadersDefaultCellStyle.ForeColor = Theme.TextC
            .ColumnHeadersDefaultCellStyle.Font = Theme.NumFont(10)
            .ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            .RowHeadersDefaultCellStyle.BackColor = Theme.Panel2C
            .RowHeadersDefaultCellStyle.ForeColor = Theme.TextC
            .RowHeadersDefaultCellStyle.Font = Theme.NumFont(10)
            .RowHeadersDefaultCellStyle.SelectionBackColor = Theme.Panel2C
            .TopLeftHeaderCell.Style.BackColor = Theme.Panel2C
        End With
    End Sub

    Private Sub BuildTune()
        ' แถว 1 : เครื่องมือ
        Dim row1 As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = Theme.Bg, .WrapContents = False}
        Dim btnFile As New NeonButton With {.Text = "ไฟล์ ▾", .Width = 92}
        Dim btnOk As New NeonButton With {.Text = "✔ บันทึก", .Width = 100, .Glow = Theme.Good}
        Dim btnRevert As New NeonButton With {.Text = "✖ คืนค่า", .Width = 100, .Glow = Theme.Bad}
        Dim btnAdj As New NeonButton With {.Text = "✎ ปรับค่า ▾", .Width = 120}
        Dim btnUndo As New NeonButton With {.Text = "↶", .Width = 54}
        Dim btnRedo As New NeonButton With {.Text = "↷", .Width = 54}
        Dim btnCopy As New NeonButton With {.Text = "COPY", .Width = 80}
        Dim btnPaste As New NeonButton With {.Text = "PASTE", .Width = 84}
        Dim btnAfr As New NeonButton With {.Text = "AFR", .Width = 70, .Glow = Theme.Good}
        Dim btnFit As New NeonButton With {.Text = "FIT", .Width = 64}
        cboTable.Margin = New Padding(4, 14, 4, 0)
        row1.Controls.AddRange(New Control() {btnFile, cboTable, btnOk, btnRevert, btnAdj, btnUndo, btnRedo,
                                              btnCopy, btnPaste, btnAfr, btnFit, btn3D, btnLive})

        ' แถว 2 : นิยามตาราง
        Dim row2 As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Theme.Bg, .WrapContents = False}
        Dim btnLoad As New NeonButton With {.Text = "โหลด", .Width = 74, .Height = 40}
        Dim btnSaveDef As New NeonButton With {.Text = "บันทึกตาราง", .Width = 112, .Height = 40}
        Dim btnDelDef As New NeonButton With {.Text = "ลบ", .Width = 56, .Height = 40, .Glow = Theme.Bad}
        numRows.Width = 52 : numCols.Width = 52
        row2.Controls.AddRange(New Control() {Lbl("ชื่อ"), txtTblName, Lbl("Offset"), txtOffset, Lbl("แถว"), numRows, Lbl("คอลัมน์"), numCols,
                                              Lbl("ชนิด"), cboType, Lbl("สเกล"), txtScale, Lbl("RPM"), txtRpmAxis, Lbl("TPS"), txtTpsAxis,
                                              btnLoad, btnSaveDef, btnDelDef})

        ' แถว 3 : สถานะ
        Dim row3 As New TableLayoutPanel With {.Dock = DockStyle.Top, .Height = 28, .ColumnCount = 2, .BackColor = Theme.Bg}
        row3.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 70))
        row3.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30))
        row3.Controls.Add(lblBin)
        row3.Controls.Add(lblLiveTune)

        StyleGrid(grid)
        AddHandler grid.CellFormatting, AddressOf OnCellFormatting
        AddHandler grid.CellPainting, AddressOf OnCellPainting
        AddHandler grid.CellEndEdit, AddressOf OnCellEndEdit
        AddHandler grid.KeyDown, AddressOf OnGridKeyDown
        AddHandler grid.Resize, Sub() FitRows(grid)

        Dim holder As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.PanelC}
        holder.Controls.Add(grid)
        holder.Controls.Add(surface)
        pageTune.Controls.Add(AccentFrame(holder))
        pageTune.Controls.Add(row3)
        pageTune.Controls.Add(row2)
        pageTune.Controls.Add(row1)

        ' เมนูไฟล์
        Dim mFile As New ContextMenuStrip With {.BackColor = Theme.PanelC, .ForeColor = Theme.TextC, .ShowImageMargin = False}
        mFile.Items.Add("เปิด BIN...", Nothing, AddressOf OnOpenBin)
        mFile.Items.Add("เปิดจากคลัง (หน้า FLASH ที่เลือก)", Nothing, Sub()
                                                                          Dim p = SelectedLibFile()
                                                                          If p IsNot Nothing Then OpenBin(p)
                                                                      End Sub)
        mFile.Items.Add("บันทึกเข้าคลัง", Nothing, AddressOf OnSaveBinToLibrary)
        mFile.Items.Add("บันทึกเป็นไฟล์...", Nothing, AddressOf OnSaveBinAs)
        AddHandler btnFile.Click, Sub() mFile.Show(btnFile, 0, btnFile.Height)

        ' เมนูปรับค่า
        Dim mAdj As New ContextMenuStrip With {.BackColor = Theme.PanelC, .ForeColor = Theme.TextC, .ShowImageMargin = False}
        mAdj.Items.Add("+1%   (ปุ่ม +)", Nothing, Sub() AdjustSelected(Function(v) v * 1.01))
        mAdj.Items.Add("-1%   (ปุ่ม -)", Nothing, Sub() AdjustSelected(Function(v) v * 0.99))
        mAdj.Items.Add("+5%", Nothing, Sub() AdjustSelected(Function(v) v * 1.05))
        mAdj.Items.Add("-5%", Nothing, Sub() AdjustSelected(Function(v) v * 0.95))
        mAdj.Items.Add("บวก/ลบ ค่า...", Nothing, Sub()
                                                     Dim d = AskNumber("บวกค่า (ใส่ติดลบเพื่อลด)")
                                                     If Not Double.IsNaN(d) Then AdjustSelected(Function(v) v + d)
                                                 End Sub)
        mAdj.Items.Add("คูณ %...", Nothing, Sub()
                                                Dim d = AskNumber("เปลี่ยนกี่ % (เช่น 3 หรือ -2)")
                                                If Not Double.IsNaN(d) Then AdjustSelected(Function(v) v * (1 + d / 100))
                                            End Sub)
        mAdj.Items.Add("ตั้งค่า...", Nothing, Sub()
                                                 Dim d = AskNumber("ค่าใหม่")
                                                 If Not Double.IsNaN(d) Then AdjustSelected(Function(v) d)
                                             End Sub)
        mAdj.Items.Add("เกลี่ย (Smooth)", Nothing, Sub() SmoothSelected())
        mAdj.Items.Add("ไล่ค่าแนวนอน (Interpolate)", Nothing, Sub() InterpolateSelected())
        AddHandler btnAdj.Click, Sub() mAdj.Show(btnAdj, 0, btnAdj.Height)

        AddHandler btnOk.Click, AddressOf OnSaveBinToLibrary
        AddHandler btnRevert.Click, Sub() RevertAll()
        AddHandler btnUndo.Click, Sub() UndoLast()
        AddHandler btnRedo.Click, Sub() RedoLast()
        AddHandler btnCopy.Click, Sub() DoCopy()
        AddHandler btnPaste.Click, Sub() DoPaste()
        AddHandler btnAfr.Click, Sub() ShowPage(pageAfr, btnTune)
        AddHandler btnFit.Click, Sub()
                                     surface.Fit()
                                     FitRows(grid)
                                 End Sub
        AddHandler btn3D.Click, Sub()
                                    Dim is3D = Not surface.Visible
                                    surface.Visible = is3D : grid.Visible = Not is3D
                                    btn3D.Text = If(is3D, "2D", "3D")
                                    btn3D.Selected = is3D : btn3D.Invalidate()
                                    RefreshSurface()
                                End Sub
        AddHandler btnLive.Click, Sub()
                                      liveOn = Not liveOn
                                      btnLive.Selected = liveOn : btnLive.Invalidate()
                                      liveRow = -1 : liveCol = -1
                                      grid.Invalidate() : surface.LiveRow = -1 : surface.Invalidate()
                                  End Sub
        AddHandler btnLoad.Click, Sub() LoadTable()
        AddHandler btnSaveDef.Click, Sub() SavePresetFromFields()
        AddHandler btnDelDef.Click, Sub() DeletePreset()
        AddHandler cboTable.SelectedIndexChanged, Sub() OnPresetSelected()
    End Sub

    Private Function AskNumber(prompt As String) As Double
        Dim s = Microsoft.VisualBasic.Interaction.InputBox(prompt, "ปรับค่า", "")
        Dim v As Double
        If Double.TryParse(s, v) Then Return v
        Return Double.NaN
    End Function

    ' ================================================================ ชุดตาราง
    Private Sub LoadTablePresets()
        presets.Clear()
        If File.Exists(tablesFile) Then
            For Each line In File.ReadAllLines(tablesFile)
                Dim p = line.Split("|"c)
                If p.Length < 8 Then Continue For
                Try
                    presets.Add(New TablePreset With {.Name = p(0), .Offset = p(1), .Rows = CInt(p(2)), .Cols = CInt(p(3)),
                                                      .Type = p(4), .Scale = p(5), .RpmAxis = p(6), .TpsAxis = p(7)})
                Catch
                End Try
            Next
        End If
        If presets.Count = 0 Then
            ' ค่าตัวอย่าง: Offset ต้องแก้ให้ตรงกับไฟล์ XDF ของรุ่นนั้น
            presets.Add(PresetFromFields())
        End If
        RefreshPresetCombo(If(lastTableName <> "", lastTableName, presets(0).Name))
    End Sub

    Private Sub SaveTablePresets()
        Try
            File.WriteAllLines(tablesFile, presets.Select(Function(p) String.Join("|", p.Name, p.Offset, p.Rows, p.Cols, p.Type, p.Scale, p.RpmAxis, p.TpsAxis)).ToArray())
        Catch
        End Try
    End Sub

    Private Function PresetFromFields() As TablePreset
        Return New TablePreset With {.Name = txtTblName.Text.Trim().Replace("|", "/"), .Offset = txtOffset.Text.Trim(),
                                     .Rows = CInt(numRows.Value), .Cols = CInt(numCols.Value), .Type = cboType.SelectedItem.ToString(),
                                     .Scale = txtScale.Text.Trim(), .RpmAxis = txtRpmAxis.Text.Trim(), .TpsAxis = txtTpsAxis.Text.Trim()}
    End Function

    Private Sub RefreshPresetCombo(selectName As String)
        cboTable.Items.Clear()
        For Each p In presets : cboTable.Items.Add(p.Name) : Next
        If cboTable.Items.Contains(selectName) Then
            cboTable.SelectedItem = selectName
        ElseIf cboTable.Items.Count > 0 Then
            cboTable.SelectedIndex = 0
        End If
    End Sub

    Private Sub OnPresetSelected()
        Dim name = TryCast(cboTable.SelectedItem, String)
        Dim p = presets.FirstOrDefault(Function(x) x.Name = name)
        If p Is Nothing Then Return
        txtTblName.Text = p.Name : txtOffset.Text = p.Offset
        numRows.Value = Math.Max(numRows.Minimum, Math.Min(numRows.Maximum, p.Rows))
        numCols.Value = Math.Max(numCols.Minimum, Math.Min(numCols.Maximum, p.Cols))
        If cboType.Items.Contains(p.Type) Then cboType.SelectedItem = p.Type
        txtScale.Text = p.Scale : txtRpmAxis.Text = p.RpmAxis : txtTpsAxis.Text = p.TpsAxis
        If bin IsNot Nothing Then LoadTable()
    End Sub

    Private Sub SavePresetFromFields()
        Dim p = PresetFromFields()
        If p.Name = "" Then MessageBox.Show(Me, "ใส่ชื่อตารางก่อน") : Return
        presets.RemoveAll(Function(x) x.Name = p.Name)
        presets.Add(p)
        SaveTablePresets()
        RefreshPresetCombo(p.Name)
        Log($"บันทึกตาราง '{p.Name}'")
    End Sub

    Private Sub DeletePreset()
        Dim name = TryCast(cboTable.SelectedItem, String)
        If name Is Nothing OrElse presets.Count <= 1 Then Return
        If MessageBox.Show(Me, $"ลบตาราง '{name}' ?", "ลบ", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        presets.RemoveAll(Function(x) x.Name = name)
        SaveTablePresets()
        RefreshPresetCombo(presets(0).Name)
    End Sub

    ' ================================================================ ไฟล์ BIN
    Private Sub OnOpenBin(sender As Object, e As EventArgs)
        Using dlg As New OpenFileDialog With {.Filter = "ECU bin (*.bin)|*.bin|All files|*.*", .InitialDirectory = libDir}
            If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
            OpenBin(dlg.FileName)
        End Using
    End Sub

    Private Sub OpenBin(p As String)
        bin = File.ReadAllBytes(p)
        binOriginal = CType(bin.Clone(), Byte())
        binPath = p
        undoStack.Clear() : redoStack.Clear()
        UpdateBinLabel()
        ShowPage(pageTune, btnTune)
        LoadTable()
    End Sub

    Private Sub UpdateBinLabel()
        If bin Is Nothing Then Return
        lblBin.Text = $"BIN: {Path.GetFileName(binPath)}   ({bin.Length \ 1024} KB · ผลรวม 0x{HondaKLine.FileSum(bin):X2})   •   ตาราง: {txtTblName.Text}"
    End Sub

    Private Sub RevertAll()
        If binOriginal Is Nothing Then Return
        If MessageBox.Show(Me, "คืนค่าตารางทั้งหมดเป็นค่าตอนเปิดไฟล์?", "คืนค่า", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        bin = CType(binOriginal.Clone(), Byte())
        undoStack.Clear() : redoStack.Clear()
        LoadTable()
        Log("คืนค่าเดิมทั้งหมดแล้ว")
    End Sub

    Private Function PrepareOutBin() As Byte()
        Dim outBin = CType(bin.Clone(), Byte())
        Dim ck = GetChecksumOffset(outBin.Length)
        If ck >= 0 Then
            HondaKLine.FixChecksum(outBin, ck)
        ElseIf HondaKLine.FileSum(outBin) <> 0 Then
            MessageBox.Show(Me, "ยังไม่ได้ตั้งตำแหน่ง checksum (หน้า SETTING) — บันทึกได้ แต่ต้องแก้ checksum ก่อนอัด", "Checksum")
        End If
        Return outBin
    End Function

    Private Sub OnSaveBinToLibrary(sender As Object, e As EventArgs)
        If bin Is Nothing Then Return
        Dim name = Microsoft.VisualBasic.Interaction.InputBox("ชื่อไฟล์ในคลัง", "บันทึกเข้าคลัง",
                       Path.GetFileNameWithoutExtension(binPath) & "_tune")
        If String.IsNullOrWhiteSpace(name) Then Return
        Dim outBin = PrepareOutBin()
        Dim p = Path.Combine(libDir, name & ".bin")
        File.WriteAllBytes(p, outBin)
        Log($"บันทึก {p} (ผลรวม 0x{HondaKLine.FileSum(outBin):X2})")
        RefreshLibrary(Path.GetFileName(p))
    End Sub

    Private Sub OnSaveBinAs(sender As Object, e As EventArgs)
        If bin Is Nothing Then Return
        Using dlg As New SaveFileDialog With {.Filter = "ECU bin (*.bin)|*.bin", .FileName = Path.GetFileNameWithoutExtension(binPath) & "_tune.bin"}
            If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
            File.WriteAllBytes(dlg.FileName, PrepareOutBin())
            Log("บันทึก " & dlg.FileName)
        End Using
    End Sub

    ' ================================================================ ตาราง
    Private Shared Function ParseAxis(s As String) As Double()
        Dim res As New List(Of Double)
        For Each part In s.Split(New Char() {","c, " "c, ";"c}, StringSplitOptions.RemoveEmptyEntries)
            Dim v As Double
            If Double.TryParse(part, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, v) Then res.Add(v)
        Next
        Return res.ToArray()
    End Function

    Private Function CellSize() As Integer
        Return If(tblType = "U8", 1, 2)
    End Function

    Private Function ReadRaw(r As Integer, c As Integer) As Integer
        Dim a = tblOffset + (r * tblCols + c) * CellSize()
        Select Case tblType
            Case "U8" : Return bin(a)
            Case "U16 LE" : Return bin(a) Or (CInt(bin(a + 1)) << 8)
            Case Else : Return (CInt(bin(a)) << 8) Or bin(a + 1)
        End Select
    End Function

    Private Sub WriteRaw(r As Integer, c As Integer, raw As Integer)
        Dim a = tblOffset + (r * tblCols + c) * CellSize()
        Dim mx = If(tblType = "U8", 255, 65535)
        raw = Math.Max(0, Math.Min(mx, raw))
        Select Case tblType
            Case "U8" : bin(a) = CByte(raw)
            Case "U16 LE" : bin(a) = CByte(raw And &HFF) : bin(a + 1) = CByte(raw >> 8)
            Case Else : bin(a) = CByte(raw >> 8) : bin(a + 1) = CByte(raw And &HFF)
        End Select
    End Sub

    Private Function CellVal(r As Integer, c As Integer) As Double
        Return ReadRaw(r, c) * tblScale
    End Function

    Private Sub LoadTable()
        If bin Is Nothing Then
            MessageBox.Show(Me, "เปิดไฟล์ BIN ก่อน (ไฟล์ ▾)", "TUNE") : Return
        End If
        Dim newRows, newCols, newOff As Integer
        Dim newScale As Double
        Try
            newOff = Convert.ToInt32(txtOffset.Text.Trim().Replace("0x", "").Replace("0X", ""), 16)
            newRows = CInt(numRows.Value) : newCols = CInt(numCols.Value)
            newScale = Double.Parse(txtScale.Text, System.Globalization.CultureInfo.InvariantCulture)
        Catch
            MessageBox.Show(Me, "ค่า Offset/สเกล ไม่ถูกต้อง") : Return
        End Try
        Dim newType = cboType.SelectedItem.ToString()
        If newOff + newRows * newCols * If(newType = "U8", 1, 2) > bin.Length Then
            MessageBox.Show(Me, "ตารางเกินขนาดไฟล์ — เช็ค Offset") : Return
        End If
        If newRows <> tblRows OrElse newCols <> tblCols Then
            afrSum = New Double(newRows - 1, newCols - 1) {}
            afrCnt = New Integer(newRows - 1, newCols - 1) {}
        End If
        tblOffset = newOff : tblRows = newRows : tblCols = newCols : tblType = newType : tblScale = newScale
        rpmAxis = ParseAxis(txtRpmAxis.Text)
        tpsAxis = ParseAxis(txtTpsAxis.Text)

        loadingGrid = True
        SetupAxisGrid(grid)
        For r = 0 To tblRows - 1
            For c = 0 To tblCols - 1
                grid(c, r).Value = CellVal(r, c).ToString("0.000")
            Next
        Next
        grid.TopLeftHeaderCell.Value = $"{tblRows}×{tblCols}"
        loadingGrid = False
        SetupAxisGrid(afrGrid)
        afrGrid.TopLeftHeaderCell.Value = "RPM\TPS"
        TableRange(tMin, tMax)
        FitRows(grid)
        RefreshSurface()
        RefreshAfrGrid()
        UpdateBinLabel()
        Log($"โหลดตาราง '{txtTblName.Text}' 0x{tblOffset:X} {tblRows}x{tblCols} {tblType}")
    End Sub

    Private Sub SetupAxisGrid(g As DataGridView)
        g.Columns.Clear()
        For c = 0 To tblCols - 1
            g.Columns.Add(New DataGridViewTextBoxColumn With {
                .HeaderText = If(c < tpsAxis.Length, tpsAxis(c).ToString("0.0"), c.ToString()),
                .SortMode = DataGridViewColumnSortMode.NotSortable, .MinimumWidth = 36})
        Next
        g.Rows.Add(tblRows)
        For r = 0 To tblRows - 1
            g.Rows(r).HeaderCell.Value = If(r < rpmAxis.Length, rpmAxis(r).ToString("0"), r.ToString())
        Next
        FitRows(g)
    End Sub

    Private Shared Sub FitRows(g As DataGridView)
        If g.Rows.Count = 0 Then Return
        Dim h = Math.Max(16, (g.ClientSize.Height - g.ColumnHeadersHeight - 2) \ g.Rows.Count)
        For Each r As DataGridViewRow In g.Rows
            r.Height = h
        Next
    End Sub

    Private Sub TableRange(ByRef mn As Double, ByRef mx As Double)
        mn = Double.MaxValue : mx = Double.MinValue
        For r = 0 To tblRows - 1
            For c = 0 To tblCols - 1
                Dim v = CellVal(r, c)
                mn = Math.Min(mn, v) : mx = Math.Max(mx, v)
            Next
        Next
        If mx <= mn Then mx = mn + 1
    End Sub

    Private Sub RefreshSurface()
        If bin Is Nothing OrElse tblRows < 2 Then Return
        Dim d(tblRows - 1, tblCols - 1) As Double
        For r = 0 To tblRows - 1
            For c = 0 To tblCols - 1
                d(r, c) = CellVal(r, c)
            Next
        Next
        surface.Data = d
        surface.Title = txtTblName.Text
        surface.RowLabels = rpmAxis.Select(Function(x) x.ToString("0")).ToArray()
        surface.ColLabels = tpsAxis.Select(Function(x) x.ToString("0.0")).ToArray()
        surface.Invalidate()
    End Sub

    Private Sub OnCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
        If bin Is Nothing OrElse e.RowIndex < 0 OrElse e.ColumnIndex < 0 OrElse e.RowIndex >= tblRows Then Return
        e.CellStyle.BackColor = Theme.HeatColor((CellVal(e.RowIndex, e.ColumnIndex) - tMin) / (tMax - tMin))
    End Sub

    Private Sub OnCellPainting(sender As Object, e As DataGridViewCellPaintingEventArgs)
        If liveOn AndAlso e.RowIndex = liveRow AndAlso e.ColumnIndex = liveCol AndAlso e.RowIndex >= 0 Then
            e.Paint(e.CellBounds, DataGridViewPaintParts.All)
            Using pen As New Pen(Color.White, 3)
                e.Graphics.DrawRectangle(pen, e.CellBounds.X + 1, e.CellBounds.Y + 1, e.CellBounds.Width - 4, e.CellBounds.Height - 4)
            End Using
            e.Graphics.FillEllipse(Brushes.White, e.CellBounds.Right - 14, e.CellBounds.Y + (e.CellBounds.Height - 9) \ 2, 9, 9)
            e.Handled = True
        End If
    End Sub

    ' ------------------------------------------------------------ แก้ค่า + Undo
    Private Sub ApplyChanges(changes As List(Of Integer()))     ' {r, c, newRaw}
        If changes.Count = 0 Then Return
        Dim entry As New List(Of Integer())
        For Each ch In changes
            Dim old = ReadRaw(ch(0), ch(1))
            WriteRaw(ch(0), ch(1), ch(2))
            entry.Add(New Integer() {ch(0), ch(1), old, ReadRaw(ch(0), ch(1))})
        Next
        undoStack.Push(entry)
        redoStack.Clear()
        AfterEdit(entry)
    End Sub

    Private Sub AfterEdit(entry As List(Of Integer()))
        loadingGrid = True
        For Each u In entry
            grid(u(1), u(0)).Value = CellVal(u(0), u(1)).ToString("0.000")
        Next
        loadingGrid = False
        TableRange(tMin, tMax)
        grid.Invalidate()
        RefreshSurface()
        UpdateBinLabel()
    End Sub

    Private Sub OnCellEndEdit(sender As Object, e As DataGridViewCellEventArgs)
        If loadingGrid OrElse bin Is Nothing Then Return
        Dim v As Double
        Dim cell = grid(e.ColumnIndex, e.RowIndex)
        If Double.TryParse(Convert.ToString(cell.Value), v) Then
            ApplyChanges(New List(Of Integer()) From {New Integer() {e.RowIndex, e.ColumnIndex, CInt(Math.Round(v / tblScale))}})
        Else
            cell.Value = CellVal(e.RowIndex, e.ColumnIndex).ToString("0.000")
        End If
    End Sub

    Private Sub AdjustSelected(fn As Func(Of Double, Double))
        If bin Is Nothing OrElse grid.SelectedCells.Count = 0 Then Return
        Dim ch As New List(Of Integer())
        For Each cell As DataGridViewCell In grid.SelectedCells
            ch.Add(New Integer() {cell.RowIndex, cell.ColumnIndex, CInt(Math.Round(fn(CellVal(cell.RowIndex, cell.ColumnIndex)) / tblScale))})
        Next
        ApplyChanges(ch)
    End Sub

    Private Sub SmoothSelected()
        If bin Is Nothing OrElse grid.SelectedCells.Count = 0 Then Return
        Dim ch As New List(Of Integer())
        For Each cell As DataGridViewCell In grid.SelectedCells
            Dim sum = 0.0, n = 0
            For dr = -1 To 1
                For dc = -1 To 1
                    Dim r = cell.RowIndex + dr, c = cell.ColumnIndex + dc
                    If r >= 0 AndAlso r < tblRows AndAlso c >= 0 AndAlso c < tblCols Then sum += ReadRaw(r, c) : n += 1
                Next
            Next
            ch.Add(New Integer() {cell.RowIndex, cell.ColumnIndex, CInt(Math.Round(sum / n))})
        Next
        ApplyChanges(ch)
    End Sub

    ' ไล่ค่าเป็นเส้นตรงระหว่างช่องซ้ายสุด-ขวาสุดของแต่ละแถวที่เลือก
    Private Sub InterpolateSelected()
        If bin Is Nothing OrElse grid.SelectedCells.Count < 3 Then Return
        Dim ch As New List(Of Integer())
        For Each grp In grid.SelectedCells.Cast(Of DataGridViewCell)().GroupBy(Function(x) x.RowIndex)
            Dim c0 = grp.Min(Function(x) x.ColumnIndex), c1 = grp.Max(Function(x) x.ColumnIndex)
            If c1 - c0 < 2 Then Continue For
            Dim r = grp.Key
            Dim v0 = ReadRaw(r, c0), v1 = ReadRaw(r, c1)
            For c = c0 + 1 To c1 - 1
                ch.Add(New Integer() {r, c, CInt(Math.Round(v0 + (v1 - v0) * (c - c0) / (c1 - c0)))})
            Next
        Next
        ApplyChanges(ch)
    End Sub

    Private Sub UndoLast()
        If undoStack.Count = 0 OrElse bin Is Nothing Then Return
        Dim entry = undoStack.Pop()
        For Each u In entry : WriteRaw(u(0), u(1), u(2)) : Next
        redoStack.Push(entry)
        AfterEdit(entry)
    End Sub

    Private Sub RedoLast()
        If redoStack.Count = 0 OrElse bin Is Nothing Then Return
        Dim entry = redoStack.Pop()
        For Each u In entry : WriteRaw(u(0), u(1), u(3)) : Next
        undoStack.Push(entry)
        AfterEdit(entry)
    End Sub

    ' ------------------------------------------------------------ Copy / Paste
    Private Sub DoCopy()
        If bin Is Nothing OrElse grid.SelectedCells.Count = 0 Then Return
        Dim cells = grid.SelectedCells.Cast(Of DataGridViewCell)().ToList()
        Dim r0 = cells.Min(Function(x) x.RowIndex), r1 = cells.Max(Function(x) x.RowIndex)
        Dim c0 = cells.Min(Function(x) x.ColumnIndex), c1 = cells.Max(Function(x) x.ColumnIndex)
        clipBuf = New Double(r1 - r0, c1 - c0) {}
        Dim sb As New System.Text.StringBuilder()
        For r = r0 To r1
            Dim parts As New List(Of String)
            For c = c0 To c1
                clipBuf(r - r0, c - c0) = CellVal(r, c)
                parts.Add(CellVal(r, c).ToString("0.000", System.Globalization.CultureInfo.InvariantCulture))
            Next
            sb.AppendLine(String.Join(vbTab, parts))
        Next
        Try
            Clipboard.SetText(sb.ToString())
        Catch
        End Try
        Log($"คัดลอก {r1 - r0 + 1}x{c1 - c0 + 1} ช่อง")
    End Sub

    Private Sub DoPaste()
        If bin Is Nothing OrElse grid.SelectedCells.Count = 0 Then Return
        Dim src = clipBuf
        ' ถ้ามีข้อความใน Clipboard (เช่นจาก Excel) ใช้ค่านั้น
        Try
            If Clipboard.ContainsText() Then
                Dim lines = Clipboard.GetText().Replace(vbCr, "").Split(New Char() {ControlChars.Lf}, StringSplitOptions.RemoveEmptyEntries)
                Dim rowsL = lines.Select(Function(l) l.Split(New Char() {ControlChars.Tab, ","c, " "c}, StringSplitOptions.RemoveEmptyEntries)).ToList()
                Dim nC = rowsL.Max(Function(x) x.Length)
                Dim tmp = New Double(rowsL.Count - 1, nC - 1) {}
                Dim ok = True
                For i = 0 To rowsL.Count - 1
                    For j = 0 To nC - 1
                        Dim v As Double = Double.NaN
                        If j < rowsL(i).Length AndAlso Not Double.TryParse(rowsL(i)(j), System.Globalization.NumberStyles.Float,
                                                                           System.Globalization.CultureInfo.InvariantCulture, v) Then ok = False
                        tmp(i, j) = v
                    Next
                Next
                If ok Then src = tmp
            End If
        Catch
        End Try
        If src Is Nothing Then Return
        Dim cells = grid.SelectedCells.Cast(Of DataGridViewCell)().ToList()
        Dim r0 = cells.Min(Function(x) x.RowIndex), c0 = cells.Min(Function(x) x.ColumnIndex)
        Dim ch As New List(Of Integer())
        For i = 0 To src.GetLength(0) - 1
            For j = 0 To src.GetLength(1) - 1
                Dim r = r0 + i, c = c0 + j
                If r < tblRows AndAlso c < tblCols AndAlso Not Double.IsNaN(src(i, j)) Then
                    ch.Add(New Integer() {r, c, CInt(Math.Round(src(i, j) / tblScale))})
                End If
            Next
        Next
        ApplyChanges(ch)
        Log($"วาง {ch.Count} ช่อง")
    End Sub

    Private Sub OnGridKeyDown(sender As Object, e As KeyEventArgs)
        If e.Control AndAlso e.KeyCode = Keys.C Then DoCopy() : e.Handled = True : e.SuppressKeyPress = True
        If e.Control AndAlso e.KeyCode = Keys.V Then DoPaste() : e.Handled = True : e.SuppressKeyPress = True
        If e.Control AndAlso e.KeyCode = Keys.Z Then UndoLast() : e.Handled = True : e.SuppressKeyPress = True
        If e.Control AndAlso e.KeyCode = Keys.Y Then RedoLast() : e.Handled = True : e.SuppressKeyPress = True
        If Not e.Control AndAlso (e.KeyCode = Keys.Add OrElse e.KeyCode = Keys.Oemplus) Then
            AdjustSelected(Function(v) v * 1.01) : e.Handled = True : e.SuppressKeyPress = True
        End If
        If Not e.Control AndAlso (e.KeyCode = Keys.Subtract OrElse e.KeyCode = Keys.OemMinus) Then
            AdjustSelected(Function(v) v * 0.99) : e.Handled = True : e.SuppressKeyPress = True
        End If
    End Sub

    ' ------------------------------------------------------------ ค่าสดบนตาราง
    Private Shared Function Nearest(axis As Double(), v As Double) As Integer
        If axis.Length = 0 Then Return -1
        Dim best = 0
        For i = 1 To axis.Length - 1
            If Math.Abs(axis(i) - v) < Math.Abs(axis(best) - v) Then best = i
        Next
        Return best
    End Function

    Private Sub UpdateTuneLive(L As LiveData)
        If tblRows = 0 Then Return
        Dim r = Nearest(rpmAxis, L.Rpm), c = Nearest(tpsAxis, L.Tps)
        If r >= tblRows Then r = -1
        If c >= tblCols Then c = -1

        ' บันทึก AFR
        If afrRec AndAlso r >= 0 AndAlso c >= 0 AndAlso Not Double.IsNaN(L.Afr) AndAlso L.Rpm > 500 AndAlso afrCnt IsNot Nothing Then
            afrSum(r, c) += L.Afr
            afrCnt(r, c) += 1
        End If

        If pageTune.Visible Then
            lblLiveTune.Text = $"RPM {L.Rpm:0} · TPS {L.Tps:0.0}" & If(Double.IsNaN(L.Afr), "", $" · AFR {L.Afr:0.0}")
            If liveOn AndAlso (r <> liveRow OrElse c <> liveCol) Then
                liveRow = r : liveCol = c
                grid.Invalidate()
                surface.LiveRow = r : surface.LiveCol = c
                If surface.Visible Then surface.Invalidate()
            End If
        End If
        If pageAfr.Visible Then
            If r <> liveRow OrElse c <> liveCol Then liveRow = r : liveCol = c
            afrTick += 1
            If afrTick Mod 5 = 0 Then RefreshAfrGrid()
        End If
    End Sub

    ' =============================================================== AFR LOG
    Private Sub BuildAfrLog()
        Dim top As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 56, .BackColor = Theme.Bg, .WrapContents = False}
        Dim btnBack As New NeonButton With {.Text = "‹ TUNE", .Width = 96}
        Dim title As New Label With {.Text = "AFR LOG", .AutoSize = True, .Font = Theme.NumFont(18), .ForeColor = Theme.Accent2,
                                     .Margin = New Padding(8, 12, 4, 0)}
        Dim btnClear As New NeonButton With {.Text = "ล้าง", .Width = 80}
        Dim btnApply As New NeonButton With {.Text = "แก้น้ำมันตาม AFR", .Width = 170, .Glow = Theme.Warn}
        top.Controls.AddRange(New Control() {btnBack, title, btnRec, btnClear, Lbl("AFR เป้าหมาย"), numAfrTarget,
                                             Lbl("ขั้นต่ำ (ครั้ง)"), numAfrMin, btnApply, lblAfrInfo})
        numAfrMin.Width = 60

        StyleGrid(afrGrid)
        afrGrid.ReadOnly = True
        afrGrid.DefaultCellStyle.ForeColor = Color.White
        afrGrid.DefaultCellStyle.Font = New Font("Consolas", 9.0F, FontStyle.Bold)
        afrGrid.GridColor = Color.FromArgb(20, 28, 44)
        AddHandler afrGrid.CellFormatting, AddressOf OnAfrCellFormatting
        AddHandler afrGrid.CellPainting, Sub(s, e)
                                             If e.RowIndex = liveRow AndAlso e.ColumnIndex = liveCol AndAlso e.RowIndex >= 0 Then
                                                 e.Paint(e.CellBounds, DataGridViewPaintParts.All)
                                                 Using pen As New Pen(Color.White, 3)
                                                     e.Graphics.DrawRectangle(pen, e.CellBounds.X + 1, e.CellBounds.Y + 1, e.CellBounds.Width - 4, e.CellBounds.Height - 4)
                                                 End Using
                                                 e.Handled = True
                                             End If
                                         End Sub
        AddHandler afrGrid.Resize, Sub() FitRows(afrGrid)
        AddHandler afrGrid.CellClick, AddressOf OnAfrCellClick

        Dim legend As New Label With {.Dock = DockStyle.Bottom, .Height = 28, .ForeColor = Theme.DimC, .TextAlign = ContentAlignment.MiddleLeft,
                                      .Text = "สี: แดง = รวย (11.5) · เขียว = 14.7 · น้ำเงิน = บาง (16.5)   •   ช่องทึบ = บันทึกหลายครั้ง · ช่องมืด = ยังไม่มีข้อมูล · กรอบขาว = ตำแหน่งเครื่องตอนนี้ · คลิกช่อง = ดูรายละเอียด"}

        pageAfr.Controls.Add(AccentFrame(afrGrid))
        pageAfr.Controls.Add(legend)
        pageAfr.Controls.Add(top)

        AddHandler btnBack.Click, Sub() ShowPage(pageTune, btnTune)
        AddHandler btnRec.Click, Sub()
                                     afrRec = Not afrRec
                                     btnRec.Selected = afrRec
                                     btnRec.Text = If(afrRec, "● REC ON", "● REC")
                                     btnRec.Invalidate()
                                 End Sub
        AddHandler btnClear.Click, Sub()
                                       If afrCnt Is Nothing Then Return
                                       afrSum = New Double(tblRows - 1, tblCols - 1) {}
                                       afrCnt = New Integer(tblRows - 1, tblCols - 1) {}
                                       RefreshAfrGrid()
                                   End Sub
        AddHandler btnApply.Click, Sub() ApplyAfrCorrection()
    End Sub

    Private Sub RefreshAfrGrid()
        Dim cells = 0
        If afrCnt IsNot Nothing Then
            For r = 0 To afrCnt.GetLength(0) - 1
                For c = 0 To afrCnt.GetLength(1) - 1
                    If afrCnt(r, c) > 0 Then cells += 1
                Next
            Next
        End If
        Dim hasLive = demoOn OrElse (DateTime.Now - wbLast).TotalSeconds < 1
        lblAfrInfo.Text = If(tblRows = 0, "เปิด BIN และโหลดตารางในหน้า TUNE ก่อน",
                             $"{tblRows}×{tblCols} · แกนจาก ""{txtTblName.Text}"" · บันทึกแล้ว {cells} ช่อง" &
                             If(hasLive, "", " · ยังไม่มีข้อมูล AFR (ต่อ Wideband/เปิด DEMO)"))
        afrGrid.Invalidate()
    End Sub

    Private Sub OnAfrCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
        If afrCnt Is Nothing OrElse e.RowIndex < 0 OrElse e.ColumnIndex < 0 OrElse e.RowIndex >= afrCnt.GetLength(0) OrElse e.ColumnIndex >= afrCnt.GetLength(1) Then Return
        Dim n = afrCnt(e.RowIndex, e.ColumnIndex)
        If n = 0 Then
            e.Value = ""
            e.CellStyle.BackColor = Color.FromArgb(14, 18, 28)
        Else
            Dim avg = afrSum(e.RowIndex, e.ColumnIndex) / n
            e.Value = avg.ToString("0.0")
            e.CellStyle.BackColor = Theme.Mix(Color.FromArgb(14, 18, 28), Theme.AfrColor(avg), Math.Min(1, 0.45 + n / 40.0))
        End If
        e.FormattingApplied = True
    End Sub

    Private Sub OnAfrCellClick(sender As Object, e As DataGridViewCellEventArgs)
        If afrCnt Is Nothing OrElse e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
        Dim n = afrCnt(e.RowIndex, e.ColumnIndex)
        Dim rpm = If(e.RowIndex < rpmAxis.Length, rpmAxis(e.RowIndex).ToString("0"), e.RowIndex.ToString())
        Dim tps = If(e.ColumnIndex < tpsAxis.Length, tpsAxis(e.ColumnIndex).ToString("0.0"), e.ColumnIndex.ToString())
        If n = 0 Then
            lblAfrInfo.Text = $"RPM {rpm} / TPS {tps} : ยังไม่มีข้อมูล"
        Else
            Dim avg = afrSum(e.RowIndex, e.ColumnIndex) / n
            Dim target = CDbl(numAfrTarget.Value)
            lblAfrInfo.Text = $"RPM {rpm} / TPS {tps} : AFR เฉลี่ย {avg:0.00} ({n} ครั้ง) · ค่าตาราง {CellVal(e.RowIndex, e.ColumnIndex):0.000} → แนะนำ {CellVal(e.RowIndex, e.ColumnIndex) * avg / target:0.000}"
        End If
    End Sub

    ' ปรับค่าน้ำมัน: ค่าใหม่ = ค่าเดิม × (AFR ที่วัดได้ / AFR เป้าหมาย)
    Private Sub ApplyAfrCorrection()
        If bin Is Nothing OrElse afrCnt Is Nothing Then Return
        Dim target = CDbl(numAfrTarget.Value)
        Dim minN = CInt(numAfrMin.Value)
        Dim ch As New List(Of Integer())
        For r = 0 To tblRows - 1
            For c = 0 To tblCols - 1
                If afrCnt(r, c) >= minN Then
                    Dim avg = afrSum(r, c) / afrCnt(r, c)
                    Dim f = Math.Max(0.8, Math.Min(1.2, avg / target))     ' จำกัดไม่เกิน ±20% ต่อครั้ง
                    ch.Add(New Integer() {r, c, CInt(Math.Round(ReadRaw(r, c) * f))})
                End If
            Next
        Next
        If ch.Count = 0 Then MessageBox.Show(Me, "ยังไม่มีช่องที่บันทึกครบตามจำนวนขั้นต่ำ") : Return
        If MessageBox.Show(Me, $"ปรับค่าน้ำมัน {ch.Count} ช่อง ให้ได้ AFR {target:0.0}?" & vbCrLf &
                           "(จำกัดไม่เกิน ±20% ต่อครั้ง กด Undo ได้)", "แก้น้ำมันตาม AFR", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        ApplyChanges(ch)
        Log($"ปรับน้ำมันตาม AFR {ch.Count} ช่อง (เป้าหมาย {target:0.0})")
        ShowPage(pageTune, btnTune)
    End Sub
End Class
