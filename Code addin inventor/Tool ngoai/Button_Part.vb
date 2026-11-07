Option Explicit On
Option Strict Off

Imports System.Collections.Generic
Imports System.Windows.Forms
Imports System.Drawing
Imports Inventor

Namespace ToolInventor2025.Toolngoai

    Public Module Button_Part

        Private Const FORM_WIDTH As Integer = 760
        Private Const BTN_H As Integer = 34
        Private Const BTN_GAP As Integer = 5
        Private Const COLS As Integer = 2
        Private Const GB_PADDING As Integer = 12

        Private Class MenuButton
            Public Text As String
            Public Handler As Action(Of NameValueMap)
            Public Sub New(text As String, handler As Action(Of NameValueMap))
                Me.Text = text
                Me.Handler = handler
            End Sub
        End Class

        Private Class MenuGroup
            Public Title As String
            Public Buttons As New List(Of MenuButton)
            Public Sub New(title As String, ParamArray items() As MenuButton)
                Me.Title = title
                Me.Buttons.AddRange(items)
            End Sub
        End Class

        Private Function BuildMenu() As List(Of MenuGroup)
            Dim list As New List(Of MenuGroup)()

            list.Add(New MenuGroup("✏️   Sketch & Feature",
                New MenuButton("Thêm dung sai vào dim sketch", Sub(c As NameValueMap) Part.Buttons.TSketch.Part_Sketch_1.OnExecute(c)),
                New MenuButton("Xóa fix all sketch", Sub(c As NameValueMap) Part.Buttons.TSketch.Part_Sketch_2.OnExecute(c)),
                New MenuButton("Tạo coil line 3D", Sub(c As NameValueMap) Part.Buttons.TSketch.Part_Sketch_3.OnExecute(c)),
                New MenuButton("Xóa dimension trong sketch đang mở", Sub(c As NameValueMap) Part.Buttons.TSketch.Part_Sketch_4.OnExecute(c))))

            list.Add(New MenuGroup("🔤   Body",
                New MenuButton("Thay tên body", Sub(c As NameValueMap) Part.Buttons.solid.Part_Solid_1.OnExecute(c)),
                New MenuButton("Export từng body sang định dạng khác", Sub(c As NameValueMap) Part.Buttons.solid.Part_Solid_2.OnExecute(c)),
                New MenuButton("Thay tên body theo thứ tự", Sub(c As NameValueMap) Part.Buttons.solid.Part_Solid_3.OnExecute(c))))

            list.Add(New MenuGroup("📁   File & Link",
                New MenuButton("Import step to part", Sub(c As NameValueMap) Assembly.Buttons.Lenhngoaicumlap.Im_EX_step_part.OnExecute(c))))

            list.Add(New MenuGroup("🎨   Hiển thị",
                New MenuButton("Thay màu part (theo vật liệu Steel)", Sub(c As NameValueMap) Part.Buttons.solid.Part_Solid_4.OnExecute(c))))

            list.Add(New MenuGroup("📂   Mở / Xóa link",
                New MenuButton("Mở nơi lưu File", Sub(c As NameValueMap) Toolngoai.Vitrifile.Vitrifile()),
                New MenuButton("Xóa Link OLE", Sub(c As NameValueMap) Toolngoai.delete_link_OLE.OnExecute(c))))

            Return list
        End Function

        Public Sub OnExecute(ByVal Context As NameValueMap)
            Try
                Dim groups As List(Of MenuGroup) = BuildMenu()
                Dim chosen As Action(Of NameValueMap) = ShowMenuForm(groups)
                If chosen IsNot Nothing Then chosen(Context)
            Catch ex As Exception
                MessageBox.Show("Button_Part lỗi:" & vbCrLf & ex.ToString(), "Error")
            End Try
        End Sub

        Private Function ShowMenuForm(groups As List(Of MenuGroup)) As Action(Of NameValueMap)
            Dim selectedAction As Action(Of NameValueMap) = Nothing

            Using form As New Form()
                form.Text = "Tool Inventor 2025  -  Part Tools"
                form.Width = FORM_WIDTH
                form.Height = 850
                form.StartPosition = FormStartPosition.CenterScreen
                form.FormBorderStyle = FormBorderStyle.FixedDialog
                form.MaximizeBox = False
                form.MinimizeBox = False
                form.BackColor = System.Drawing.Color.FromArgb(245, 248, 252)
                form.Font = New Font("Segoe UI", 9.0!)

                Dim banner As New Label() With {
                    .Text = "⚙   TỔNG HỢP CÔNG CỤ PART",
                    .Left = 0, .Top = 0, .Width = FORM_WIDTH, .Height = 52,
                    .TextAlign = ContentAlignment.MiddleCenter,
                    .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold),
                    .BackColor = System.Drawing.Color.FromArgb(0, 122, 204),
                    .ForeColor = System.Drawing.Color.White}
                form.Controls.Add(banner)

                Dim y As Integer = 62
                Dim buttonIndex As Integer = 1
                For Each grp As MenuGroup In groups
                    y = AddGroup(form, grp, y, buttonIndex)
                    buttonIndex += grp.Buttons.Count
                Next

                Dim cancel As New Button() With {
                    .Text = "✕   HỦY", .Left = 15, .Top = y, .Width = FORM_WIDTH - 45, .Height = 38,
                    .BackColor = System.Drawing.Color.FromArgb(230, 70, 70), .ForeColor = System.Drawing.Color.White,
                    .FlatStyle = FlatStyle.Flat, .Font = New Font("Segoe UI", 9.5!, FontStyle.Bold), .Cursor = Cursors.Hand}
                cancel.FlatAppearance.BorderSize = 0
                AddHandler cancel.Click, Sub() form.Close()
                form.Controls.Add(cancel)

                form.Height = y + 75
                form.ShowDialog()

                selectedAction = TryCast(form.Tag, Action(Of NameValueMap))
            End Using

            Return selectedAction
        End Function

        Private Function AddGroup(form As Form, grp As MenuGroup, top As Integer, startValue As Integer) As Integer
            Const GB_WIDTH As Integer = FORM_WIDTH - 30

            ' ⚠️ KHÔNG dùng lại tên "cols" / "COLS" ở đây — trước đây gây lỗi self-reference
            Dim numCols As Integer = If(grp.Buttons.Count = 1, 1, COLS)
            Dim rows As Integer = CInt(Math.Ceiling(grp.Buttons.Count / CDbl(numCols)))
            Dim gbHeight As Integer = 22 + rows * (BTN_H + BTN_GAP) + 8

            Dim gb As New GroupBox() With {
                .Text = "  " & grp.Title, .Left = 15, .Top = top, .Width = GB_WIDTH, .Height = gbHeight,
                .Font = New Font("Segoe UI", 9.5!, FontStyle.Bold),
                .ForeColor = System.Drawing.Color.FromArgb(0, 100, 170), .BackColor = System.Drawing.Color.Transparent}
            form.Controls.Add(gb)

            Dim colWidth As Integer = CInt((GB_WIDTH - 2 * GB_PADDING - (numCols - 1) * 6) / numCols)
            For i As Integer = 0 To grp.Buttons.Count - 1
                Dim col As Integer = i Mod numCols
                Dim row As Integer = i \ numCols
                Dim value As Integer = startValue + i
                Dim btnInfo As MenuButton = grp.Buttons(i)
                Dim b As New Button() With {
                    .Text = value.ToString("00") & ".   " & btnInfo.Text,
                    .Left = GB_PADDING + col * (colWidth + 6), .Top = 22 + row * (BTN_H + BTN_GAP),
                    .Width = colWidth, .Height = BTN_H, .TextAlign = ContentAlignment.MiddleLeft,
                    .BackColor = System.Drawing.Color.White, .ForeColor = System.Drawing.Color.FromArgb(30, 30, 30),
                    .FlatStyle = FlatStyle.Flat, .Font = New Font("Segoe UI", 9.0!), .Cursor = Cursors.Hand,
                    .Padding = New Padding(8, 0, 0, 0)}
                b.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(200, 212, 224)
                b.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(217, 236, 255)
                b.FlatAppearance.MouseDownBackColor = System.Drawing.Color.FromArgb(180, 215, 250)
                AddHandler b.Click, Sub()
                                        form.Tag = btnInfo.Handler
                                        form.Close()
                                    End Sub
                gb.Controls.Add(b)
            Next
            Return top + gbHeight + 8
        End Function
    End Module
End Namespace