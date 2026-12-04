' ============================================================================
'  NavControls.vb  -  NavTab (แท็บเมนูแถบล่างแบบ Jet Honda App), SegBar (แถบ 6 ช่องใต้หัว), ShellPanel/TabBarPanel (กรอบหลักมุมมน),
'                    InfoStrip (แถบข้อมูลกล่อง), RingButton (ปุ่มวงกลม ENTER)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

' ---------------------------------------------------------------- แท็บเมนูแถบล่าง (แบบแอป)
Public Class NavTab
    Inherits NeonButton

    Public Property Num As String = ""          ' เลิกใช้แล้ว (คงไว้ให้โค้ดเดิมคอมไพล์ได้)
    Public Property EnText As String = ""       ' ชื่ออังกฤษ ไม่แสดงบนแท็บ (แสดงเป็นคำใบ้เมื่อชี้เมาส์)
    Private hov As Boolean

    Public Sub New()
        Size = New Size(180, 56)
        Margin = New Padding(5, 10, 5, 8)
        Font = Theme.UiFont(12.5F, True)
    End Sub

    Protected Overrides Sub OnMouseEnter(e As EventArgs)
        hov = True : MyBase.OnMouseEnter(e)
    End Sub
    Protected Overrides Sub OnMouseLeave(e As EventArgs)
        hov = False : MyBase.OnMouseLeave(e)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Under(Me))
        Dim gc = If(Glow.IsEmpty, Theme.Accent, Glow)
        Dim r As New RectangleF(3, 3, Width - 7, Height - 7)
        If r.Width < 20 OrElse r.Height < 20 Then Return
        Dim rad As Single = Math.Min(18.0F, r.Height / 2)
        Dim baseTxt As Color = Color.FromArgb(142, 166, 207)
        Dim txt As Color = baseTxt
        If Selected Then
            Theme.DrawSoftGlow(g, r, rad, gc)
            Using b As New SolidBrush(Color.FromArgb(11, 26, 51))
                Using p = Theme.RoundRect(r, rad)
                    g.FillPath(b, p)
                End Using
            End Using
            Using pen As New Pen(gc, 2.0F)
                Using p = Theme.RoundRect(r, rad)
                    g.DrawPath(pen, p)
                End Using
            End Using
            txt = Color.White
        Else
            If hov Then
                Using b As New SolidBrush(Color.FromArgb(26, gc))
                    Using p = Theme.RoundRect(r, rad)
                        g.FillPath(b, p)
                    End Using
                End Using
            End If
            If Not Glow.IsEmpty Then txt = Theme.Mix(baseTxt, Glow, 0.55)
            If hov Then txt = Theme.Mix(txt, Color.White, 0.6)
        End If
        TextRenderer.DrawText(g, Text, Font, Rectangle.Round(r), txt,
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)
    End Sub
End Class

' ---------------------------------------------------------------- แถบ 6 ช่องใต้หัวโปรแกรม (ช่องที่ติดสว่าง = หน้าปัจจุบัน)
Public Class SegBar
    Inherits DbControl

    Public Property Count As Integer = 6
    Private idx As Integer = 0
    Public Property Index As Integer
        Get
            Return idx
        End Get
        Set(v As Integer)
            idx = v
            Invalidate()
        End Set
    End Property

    Public Sub New()
        Height = 22
        Dock = DockStyle.Top
        BackColor = Theme.Outer
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        If Count < 1 Then Return
        Dim gap As Single = 8.0F
        Dim x0 As Single = 12.0F
        Dim w As Single = (Width - 2 * x0 - gap * (Count - 1)) / Count
        If w < 4 Then Return
        For i = 0 To Count - 1
            Dim rc As New RectangleF(x0 + i * (w + gap), 8, w, 7)
            If i = idx Then
                Theme.DrawSoftGlow(g, rc, 3.5F, Theme.Accent)
                Using b As New SolidBrush(Theme.Accent)
                    Using p = Theme.RoundRect(rc, 3.5F)
                        g.FillPath(b, p)
                    End Using
                End Using
            Else
                Using b As New SolidBrush(Color.FromArgb(19, 38, 68))
                    Using p = Theme.RoundRect(rc, 3.5F)
                        g.FillPath(b, p)
                    End Using
                End Using
            End If
        Next
    End Sub
End Class

' ---------------------------------------------------------------- กรอบหลักมุมมน (ใส่หน้าต่างๆ + แถบแท็บล่างไว้ข้างใน)
Public Class ShellPanel
    Inherits Panel

    Public Sub New()
        DoubleBuffered = True
        ResizeRedraw = True
        BackColor = Theme.Outer
        Padding = New Padding(9)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim r As New RectangleF(1, 1, Width - 3, Height - 3)
        If r.Width < 40 OrElse r.Height < 40 Then Return
        Using b As New SolidBrush(Theme.Bg)
            Using p = Theme.RoundRect(r, 22)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 22, Theme.LineC)
    End Sub
End Class

' แถบแท็บล่าง: พื้นเดียวกับกรอบหลัก มีเส้นคั่นด้านบน
Public Class TabBarPanel
    Inherits Panel

    Public Sub New()
        DoubleBuffered = True
        ResizeRedraw = True
        BackColor = Theme.Bg
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        MyBase.OnPaint(e)
        Using pen As New Pen(Theme.LineC, 1.5F)
            e.Graphics.DrawLine(pen, 4, 1, Width - 4, 1)
        End Using
    End Sub
End Class

' ---------------------------------------------------------------- แถบข้อมูลกล่อง 4 ช่อง
Public Class InfoStrip
    Inherits DbControl

    Private titles As String()
    Private vals As String()

    Public Sub New(ParamArray t As String())
        titles = t
        ReDim vals(t.Length - 1)
        For i = 0 To vals.Length - 1
            vals(i) = "—"
        Next
        Height = 66
        Dock = DockStyle.Top
    End Sub

    Public Sub SetValue(i As Integer, v As String)
        If i < 0 OrElse i >= vals.Length Then Return
        If InvokeRequired Then
            BeginInvoke(New Action(Of Integer, String)(AddressOf SetValue), i, v) : Return
        End If
        vals(i) = If(String.IsNullOrEmpty(v), "—", v)
        Invalidate()
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim r As New RectangleF(2, 4, Width - 5, Height - 9)
        Using b As New SolidBrush(Theme.PanelC)
            Using p = Theme.RoundRect(r, 14)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 14, Theme.LineC)
        Dim n = titles.Length
        Dim w = r.Width / n
        Using f1 = Theme.UiFont(9), f2 = Theme.NumFont(12.5F), b1 As New SolidBrush(Theme.DimC), b2 As New SolidBrush(Theme.TextC),
              pn As New Pen(Theme.LineC)
            For i = 0 To n - 1
                Dim x = r.X + i * w
                If i > 0 Then g.DrawLine(pn, x, r.Y + 8, x, r.Bottom - 8)
                g.DrawString(titles(i), f1, b1, x + 12, r.Y + 7)
                Dim s = vals(i)
                Dim rc As New RectangleF(x + 12, r.Y + 27, w - 18, 24)
                Using sf As New StringFormat With {.Trimming = StringTrimming.EllipsisCharacter, .FormatFlags = StringFormatFlags.NoWrap}
                    g.DrawString(s, f2, b2, rc, sf)
                End Using
            Next
        End Using
    End Sub
End Class

' ---------------------------------------------------------------- ปุ่มวงกลม ENTER
Public Class RingButton
    Inherits DbControl

    Public Property SubText As String = "ENTER"
    Public Property RingColor As Color = Color.Empty
    Private hov As Boolean

    Public Sub New()
        Size = New Size(140, 140)
        Cursor = Cursors.Hand
        Font = Theme.UiFont(18, True)
        ForeColor = Theme.TextC
        Margin = New Padding(8)
    End Sub

    Protected Overrides Sub OnMouseEnter(e As EventArgs)
        hov = True : Invalidate() : MyBase.OnMouseEnter(e)
    End Sub
    Protected Overrides Sub OnMouseLeave(e As EventArgs)
        hov = False : Invalidate() : MyBase.OnMouseLeave(e)
    End Sub
    Protected Overrides Sub OnEnabledChanged(e As EventArgs)
        Invalidate() : MyBase.OnEnabledChanged(e)
    End Sub
    Protected Overrides Sub OnTextChanged(e As EventArgs)
        Invalidate() : MyBase.OnTextChanged(e)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim c = If(RingColor.IsEmpty, Theme.Accent, RingColor)
        If Not Enabled Then c = Color.FromArgb(70, 80, 100)
        Dim d = Math.Min(Width, Height) - 16
        Dim rc As New RectangleF((Width - d) / 2.0F, (Height - d) / 2.0F, d, d)
        For i = 4 To 1 Step -1
            Using pn As New Pen(Color.FromArgb(If(hov, 28, 16) * (5 - i), c), 3 + i * 3)
                g.DrawEllipse(pn, rc)
            End Using
        Next
        Using b As New SolidBrush(Color.FromArgb(If(hov, 60, 28), c))
            g.FillEllipse(b, rc)
        End Using
        Using pn As New Pen(c, 4)
            g.DrawEllipse(pn, rc)
        End Using
        Dim tc = If(Enabled, ForeColor, Theme.DimC)
        TextRenderer.DrawText(g, Text, Font, New Rectangle(CInt(rc.X), CInt(rc.Y + d * 0.2), CInt(d), CInt(d * 0.4)), tc,
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
        Using f = Theme.UiFont(10)
            TextRenderer.DrawText(g, SubText, f, New Rectangle(CInt(rc.X), CInt(rc.Y + d * 0.55), CInt(d), CInt(d * 0.22)), Theme.DimC,
                                  TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
        End Using
    End Sub
End Class

' ---------------------------------------------------------------- หลอด % สถานะงาน ดูด/อัด
' บรรทัดบน: ชื่อขั้นตอน (ซ้าย) + เปอร์เซ็นต์ใหญ่ (ขวา) · กลาง: หลอด · ล่าง: รายละเอียด (KB / ความเร็ว / เวลา)
Public Class OpProgress
    Inherits DbControl

    Private _phase As String = "พร้อม"
    Private _phaseColor As Color = Theme.DimC
    Private _pct As Double = 0          ' 0..1 · ค่าลบ = ยังไม่ทราบขนาด (วิ่งเป็นแถบเลื่อน)
    Private _detail As String = ""

    Public Property Phase As String
        Get
            Return _phase
        End Get
        Set(v As String)
            If _phase <> v Then _phase = v : Invalidate()
        End Set
    End Property
    Public Property PhaseColor As Color
        Get
            Return _phaseColor
        End Get
        Set(v As Color)
            _phaseColor = v : Invalidate()
        End Set
    End Property
    Public Property Percent As Double
        Get
            Return _pct
        End Get
        Set(v As Double)
            _pct = v : Invalidate()
        End Set
    End Property
    Public Property Detail As String
        Get
            Return _detail
        End Get
        Set(v As String)
            If _detail <> v Then _detail = v : Invalidate()
        End Set
    End Property

    Public Sub New()
        Size = New Size(340, 84)
        Margin = New Padding(2, 4, 2, 4)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Under(Me))
        If Width < 120 Then Return
        ' เปอร์เซ็นต์ (ขวาบน)
        Dim pctTxt = If(_pct < 0, "…", $"{Math.Floor(Math.Min(1.0, _pct) * 100):0}%")
        Dim pw = 84
        Using fp = Theme.NumFont(18)
            TextRenderer.DrawText(g, pctTxt, fp, New Rectangle(Width - pw, 0, pw, 32), Theme.TextC,
                                  TextFormatFlags.Right Or TextFormatFlags.VerticalCenter)
        End Using
        ' ชื่อขั้นตอน (ซ้ายบน)
        Using fh = Theme.UiFont(10.5F, True)
            TextRenderer.DrawText(g, _phase, fh, New Rectangle(0, 0, Width - pw, 32), _phaseColor,
                                  TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)
        End Using
        ' หลอด
        Dim tr As New RectangleF(1, 36, Width - 3, 16)
        Using b As New SolidBrush(Color.FromArgb(20, 40, 74))
            Using p = Theme.RoundRect(tr, 8)
                g.FillPath(b, p)
            End Using
        End Using
        Dim c1 As Color = Theme.Accent, c2 As Color = Theme.Accent2
        If _phaseColor = Theme.Good Then
            c1 = Theme.Mix(Theme.Good, Color.Black, 0.25) : c2 = Theme.Good
        ElseIf _phaseColor = Theme.Bad Then
            c1 = Theme.Mix(Theme.Bad, Color.Black, 0.25) : c2 = Theme.Bad
        ElseIf _phaseColor = Theme.Warn Then
            c1 = Theme.Mix(Theme.Warn, Color.Black, 0.25) : c2 = Theme.Warn
        End If
        Dim fr As RectangleF
        If _pct < 0 Then
            Dim bw As Single = tr.Width * 0.3F
            Dim t As Double = ((Environment.TickCount And &H7FFFFFFF) Mod 1400) / 1400.0
            fr = New RectangleF(tr.X + CSng((tr.Width - bw) * t), tr.Y, bw, tr.Height)
        ElseIf _pct > 0 Then
            fr = New RectangleF(tr.X, tr.Y, CSng(Math.Max(16, tr.Width * Math.Min(1.0, _pct))), tr.Height)
        End If
        If fr.Width > 1 Then
            Using b As New LinearGradientBrush(fr, c1, c2, 0.0F)
                Using p = Theme.RoundRect(fr, 8)
                    g.FillPath(b, p)
                End Using
            End Using
        End If
        ' รายละเอียด
        Using fd = Theme.UiFont(9)
            TextRenderer.DrawText(g, _detail, fd, New Rectangle(0, 56, Width, 24), Theme.DimC,
                                  TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)
        End Using
    End Sub
End Class
