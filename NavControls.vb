' ============================================================================
'  NavControls.vb  -  คอนโทรลใหม่: NavTab (แถบเมนูซ้าย), InfoStrip (แถบข้อมูลกล่อง), RingButton (ปุ่มวงกลม ENTER)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

' ---------------------------------------------------------------- แท็บเมนูด้านซ้าย
Public Class NavTab
    Inherits NeonButton

    Public Property Num As String = ""          ' ว่าง = ไม่แสดงเลขหน้าชื่อเมนู
    Public Property EnText As String = ""
    Private hov As Boolean

    Public Sub New()
        Size = New Size(214, 58)
        Margin = New Padding(3)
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
        g.Clear(BackColor)
        Dim gc = If(Glow.IsEmpty, Theme.Accent, Glow)
        Dim r As New RectangleF(3, 3, Width - 7, Height - 7)
        Dim fill = If(Selected, Color.FromArgb(85, gc), If(hov, Color.FromArgb(35, gc), Theme.PanelC))
        Using b As New SolidBrush(fill)
            Using p = Theme.RoundRect(r, 10)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 10, If(Selected, gc, Color.FromArgb(60, gc)))
        If Not String.IsNullOrEmpty(Num) Then
            Using f = Theme.NumFont(15), b As New SolidBrush(If(Selected, Color.White, gc))
                g.DrawString(Num, f, b, r.X + 10, r.Y + (r.Height - 26) / 2)
            End Using
        End If
        Dim tx As Single = If(String.IsNullOrEmpty(Num), 16, 52)
        Using f1 = Theme.UiFont(12, True), f2 = Theme.UiFont(8.5F), b1 As New SolidBrush(Theme.TextC), b2 As New SolidBrush(Theme.DimC)
            g.DrawString(Text, f1, b1, r.X + tx, r.Y + 6)
            g.DrawString(EnText, f2, b2, r.X + tx + 1, r.Y + 30)
        End Using
        If Selected Then
            Using pn As New Pen(Color.White, 2)
                g.DrawLine(pn, r.Right - 16, r.Y + r.Height / 2 - 6, r.Right - 10, r.Y + r.Height / 2)
                g.DrawLine(pn, r.Right - 10, r.Y + r.Height / 2, r.Right - 16, r.Y + r.Height / 2 + 6)
            End Using
        End If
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
            Using p = Theme.RoundRect(r, 9)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 9, Color.FromArgb(90, Theme.Accent))
        Dim n = titles.Length
        Dim w = r.Width / n
        Using f1 = Theme.UiFont(9), f2 = Theme.NumFont(12.5F), b1 As New SolidBrush(Theme.DimC), b2 As New SolidBrush(Theme.TextC),
              pn As New Pen(Color.FromArgb(50, Theme.Accent))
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
