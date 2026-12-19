Option Explicit On
Option Strict Off

Imports System.Collections.Generic
Imports System.Drawing
Imports System.Globalization
Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports Inventor
Imports Drw = System.Drawing

Namespace ToolInventor2025.Assembly.Buttons.Part

    Public Module Ass_Part_10

        Private isUpdatingGrid As Boolean = False

        Public Sub OnExecute(ByVal Context As NameValueMap)
            Try
                EditPartParametersFromAssembly()
            Catch ex As Exception
                MessageBox.Show("Lỗi: " & ex.Message, "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub EditPartParametersFromAssembly()
            Dim oApp As Inventor.Application = g_inventorApplication
            If oApp Is Nothing Then Return

            Dim oDoc As Document = oApp.ActiveDocument
            If oDoc Is Nothing Then Return

            If Not TypeOf oDoc Is AssemblyDocument Then
                MessageBox.Show("Vui lòng mở một tài liệu Assembly trước.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                Return
            End If

            Dim oOcc As ComponentOccurrence = Nothing
            Try
                oOcc = oApp.CommandManager.Pick(SelectionFilterEnum.kAssemblyLeafOccurrenceFilter, "Chọn một Part để chỉnh sửa tham số FX")
            Catch
                Return
            End Try

            If oOcc Is Nothing Then Return

            If oOcc.DefinitionDocumentType <> DocumentTypeEnum.kPartDocumentObject Then
                MessageBox.Show("Đối tượng được chọn không phải là Part.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim oPartDef As PartComponentDefinition = DirectCast(oOcc.Definition, PartComponentDefinition)
            Dim oPartDoc As PartDocument = DirectCast(oPartDef.Document, PartDocument)

            If Not oPartDoc.IsModifiable Then
                MessageBox.Show("Part này không thể chỉnh sửa (có thể là thư viện hoặc Content Center).", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim oParams As Parameters = oPartDef.Parameters
            Dim oModelParams As ModelParameters = oParams.ModelParameters

            If oModelParams.Count = 0 Then
                MessageBox.Show("Part này không có Model Parameter nào.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim result As Boolean = ShowParameterEditForm(oModelParams, oPartDoc)

            If result Then
                Try
                    oPartDoc.Update2(True)
                    oDoc.Update2(True)
                Catch
                End Try
                '  MessageBox.Show("Đã cập nhật tham số cho Part: " & oPartDoc.DisplayName, "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Else
                Try
                    oPartDoc.Update2(True)
                    oDoc.Update2(True)
                Catch
                End Try
            End If
        End Sub

        ''' <summary>
        ''' Form chỉnh sửa FX Parameters: chỉ sửa Expression, Nominal tự cập nhật kèm đơn vị, có ô tìm kiếm.
        ''' Bấm Cancel, Esc hoặc đóng Form sẽ khôi phục toàn bộ giá trị ban đầu.
        ''' </summary>
        Private Function ShowParameterEditForm(ByVal oModelParams As ModelParameters, ByVal oPartDoc As PartDocument) As Boolean
            Dim result As Boolean = False

            ' Lưu lại toàn bộ Expression gốc để hoàn tác khi Cancel/Esc
            Dim originalExpressions As New List(Of KeyValuePair(Of Parameter, String))()
            For Each oParam As Parameter In oModelParams
                Try
                    originalExpressions.Add(New KeyValuePair(Of Parameter, String)(oParam, oParam.Expression))
                Catch
                End Try
            Next

            Using frm As New Form()
                frm.Text = "Chỉnh sửa FX Parameters - " & oPartDoc.DisplayName
                frm.Size = New Size(860, 580)
                frm.MinimumSize = New Size(720, 460)
                frm.StartPosition = FormStartPosition.CenterScreen
                frm.FormBorderStyle = FormBorderStyle.Sizable
                frm.MaximizeBox = True
                frm.MinimizeBox = True
                frm.ShowInTaskbar = False
                frm.TopMost = True
                frm.Padding = New Padding(10)
                frm.BackColor = SystemColors.Control

                ' --- PANEL TIÊU ĐỀ HƯỚNG DẪN ---
                Dim pnlTop As New Panel()
                pnlTop.Dock = DockStyle.Top
                pnlTop.Height = 36
                pnlTop.Padding = New Padding(2, 0, 2, 4)

                Dim lblGuide As New Label()
                lblGuide.Dock = DockStyle.Fill
                lblGuide.Text = "Chỉ sửa cột Expression (nhập số hoặc công thức). Cột Nominal Value tự động cập nhật kèm đơn vị. Bấm OK để lưu, Cancel/Esc để hủy."
                lblGuide.TextAlign = ContentAlignment.MiddleLeft
                lblGuide.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular)
                pnlTop.Controls.Add(lblGuide)

                ' --- PANEL BỌC BẢNG CÓ VIỀN ---
                Dim pnlGridBorder As New Panel()
                pnlGridBorder.Dock = DockStyle.Fill
                pnlGridBorder.Padding = New Padding(2)
                pnlGridBorder.BorderStyle = BorderStyle.FixedSingle
                pnlGridBorder.BackColor = SystemColors.Window

                Dim dgv As New DataGridView()
                dgv.Dock = DockStyle.Fill
                dgv.BorderStyle = BorderStyle.None
                dgv.BackgroundColor = SystemColors.Window
                dgv.GridColor = SystemColors.ControlDark
                dgv.CellBorderStyle = DataGridViewCellBorderStyle.Single
                dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                dgv.AllowUserToAddRows = False
                dgv.AllowUserToDeleteRows = False
                dgv.AllowUserToResizeRows = False
                dgv.RowHeadersVisible = False
                dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dgv.SelectionMode = DataGridViewSelectionMode.CellSelect
                dgv.MultiSelect = False
                dgv.ScrollBars = ScrollBars.Both
                dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
                dgv.EnableHeadersVisualStyles = False

                dgv.ColumnHeadersDefaultCellStyle.BackColor = SystemColors.ControlLight
                dgv.ColumnHeadersDefaultCellStyle.ForeColor = System.Drawing.Color.Black
                dgv.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold)
                dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft

                dgv.DefaultCellStyle.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular)
                dgv.DefaultCellStyle.BackColor = System.Drawing.Color.White
                dgv.DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                dgv.AlternatingRowsDefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(245, 245, 245)

                ' Cột 0: Tên tham số (Chỉ đọc)
                Dim colName As New DataGridViewTextBoxColumn()
                colName.HeaderText = "Parameter Name"
                colName.ReadOnly = True
                colName.FillWeight = 110
                colName.MinimumWidth = 130
                dgv.Columns.Add(colName)

                ' Cột 1: Công thức / Equation (Được phép sửa)
                Dim colExpr As New DataGridViewTextBoxColumn()
                colExpr.HeaderText = "Expression (Equation)"
                colExpr.ReadOnly = False
                colExpr.FillWeight = 180
                colExpr.MinimumWidth = 200
                dgv.Columns.Add(colExpr)

                ' Cột 2: Nominal Value (Không được sửa, có đơn vị phía sau)
                Dim colValue As New DataGridViewTextBoxColumn()
                colValue.HeaderText = "Nominal Value"
                colValue.ReadOnly = True
                colValue.FillWeight = 100
                colValue.MinimumWidth = 120
                colValue.DefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(235, 235, 235)
                colValue.DefaultCellStyle.ForeColor = System.Drawing.Color.DimGray
                dgv.Columns.Add(colValue)

                ' Đổ dữ liệu ban đầu
                For Each oParam As Parameter In oModelParams
                    Dim rowIndex As Integer = dgv.Rows.Add()
                    dgv.Rows(rowIndex).Tag = oParam
                    Try : dgv.Rows(rowIndex).Cells(0).Value = oParam.Name : Catch : End Try
                    Try : dgv.Rows(rowIndex).Cells(1).Value = oParam.Expression : Catch : End Try
                    dgv.Rows(rowIndex).Cells(2).Value = FormatNominalWithUnit(oParam)
                Next

                ' Sự kiện cập nhật ngay khi sửa xong cột Expression
                AddHandler dgv.CellEndEdit, Sub(s, e)
                                                If isUpdatingGrid Then Return
                                                If e.RowIndex < 0 OrElse e.ColumnIndex <> 1 Then Return

                                                Dim row As DataGridViewRow = dgv.Rows(e.RowIndex)
                                                Dim oParam As Parameter = TryCast(row.Tag, Parameter)
                                                If oParam Is Nothing Then Return

                                                Dim cellVal As Object = row.Cells(1).Value
                                                Dim newStr As String = If(cellVal IsNot Nothing, cellVal.ToString().Trim(), "")

                                                Dim oldExpr As String = ""
                                                Try
                                                    oldExpr = oParam.Expression
                                                Catch
                                                    Return
                                                End Try

                                                ' Nếu để trống hoặc không đổi (vd: nhấn Esc hủy sửa ô) thì thoát ngay
                                                If String.IsNullOrEmpty(newStr) OrElse newStr = oldExpr Then
                                                    Return
                                                End If

                                                Dim changed As Boolean = False
                                                Try
                                                    isUpdatingGrid = True

                                                    Dim exprToSet As String = newStr
                                                    Dim numTest As Double
                                                    If newStr.Contains(",") AndAlso Double.TryParse(newStr.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, numTest) Then
                                                        exprToSet = newStr.Replace(",", ".")
                                                    End If

                                                    If exprToSet <> oldExpr Then
                                                        oParam.Expression = exprToSet
                                                        oPartDoc.Update()
                                                        changed = True
                                                    End If

                                                Catch ex As Exception
                                                    MessageBox.Show("Không thể cập nhật công thức cho tham số " & oParam.Name & ":" & vbCrLf & ex.Message, "Lỗi tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                                                    changed = True
                                                Finally
                                                    isUpdatingGrid = False
                                                    If changed Then
                                                        RefreshGrid(dgv)
                                                    End If
                                                End Try
                                            End Sub

                pnlGridBorder.Controls.Add(dgv)

                ' --- PANEL NÚT BẤM + TÌM KIẾM DƯỚI CÙNG ---
                Dim pnlBottom As New Panel()
                pnlBottom.Dock = DockStyle.Bottom
                pnlBottom.Height = 46
                pnlBottom.Padding = New Padding(0, 9, 0, 9)

                Dim lblCount As New Label()
                lblCount.Dock = DockStyle.Left
                lblCount.Width = 185
                lblCount.AutoSize = False
                lblCount.Text = "Tổng số Model Parameters: " & oModelParams.Count
                lblCount.TextAlign = ContentAlignment.MiddleLeft
                lblCount.Padding = New Padding(2, 0, 0, 0)

                ' --- KHU VỰC TÌM KIẾM (TÁCH NÚT X XA Ô TÌM KIẾM) ---
                Dim pnlSearch As New Panel()
                pnlSearch.Dock = DockStyle.Fill
                pnlSearch.Padding = New Padding(6, 0, 10, 0)

                Dim lblSearch As New Label()
                lblSearch.Dock = DockStyle.Left
                lblSearch.Width = 40
                lblSearch.Text = "Tìm:"
                lblSearch.TextAlign = ContentAlignment.MiddleLeft
                lblSearch.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold)

                Dim pnlInputWrap As New Panel()
                pnlInputWrap.Dock = DockStyle.Fill
                pnlInputWrap.Padding = New Padding(0, 2, 0, 2)

                Dim btnClearSearch As New Button()
                btnClearSearch.Dock = DockStyle.Right
                btnClearSearch.Width = 24
                btnClearSearch.Text = "✕"
                btnClearSearch.TextAlign = ContentAlignment.MiddleCenter
                btnClearSearch.Padding = New Padding(0)
                btnClearSearch.Margin = New Padding(0)
                btnClearSearch.FlatStyle = FlatStyle.Flat
                btnClearSearch.FlatAppearance.BorderSize = 1
                btnClearSearch.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(180, 180, 180)
                btnClearSearch.BackColor = System.Drawing.Color.FromArgb(242, 242, 242)
                btnClearSearch.Cursor = Cursors.Hand
                btnClearSearch.Font = New Font("Segoe UI", 8.5F, FontStyle.Bold)
                btnClearSearch.UseCompatibleTextRendering = False

                ' Khoảng cách tách nút X khỏi ô tìm kiếm (đổi 14 thành 20/24 nếu muốn xa hơn)
                Dim pnlSpacer As New Panel()
                pnlSpacer.Dock = DockStyle.Right
                pnlSpacer.Width = 4
                pnlSpacer.BackColor = SystemColors.Control

                Dim txtSearch As New System.Windows.Forms.TextBox()
                txtSearch.Dock = DockStyle.Fill
                txtSearch.Font = New Font("Segoe UI", 9.5F, FontStyle.Regular)
                txtSearch.BorderStyle = BorderStyle.FixedSingle
                txtSearch.Margin = New Padding(0)

                ' Thứ tự Add quan trọng trong WinForms Dock:
                ' Fill thêm trước, sau đó Spacer (Right), cuối cùng Button (Right)
                pnlInputWrap.Controls.Add(txtSearch)
                pnlInputWrap.Controls.Add(pnlSpacer)
                pnlInputWrap.Controls.Add(btnClearSearch)

                pnlSearch.Controls.Add(pnlInputWrap)
                pnlSearch.Controls.Add(lblSearch)

                Dim totalCount As Integer = dgv.Rows.Count

                Dim applyFilter As Action = Sub()
                                                Try
                                                    dgv.SuspendLayout()
                                                    dgv.CurrentCell = Nothing
                                                    dgv.ClearSelection()
                                                Catch
                                                End Try

                                                Dim q As String = txtSearch.Text.Trim()
                                                Dim visibleCount As Integer = 0

                                                Try
                                                    isUpdatingGrid = True
                                                    For Each r As DataGridViewRow In dgv.Rows
                                                        Dim nameStr As String = If(r.Cells(0).Value IsNot Nothing, r.Cells(0).Value.ToString(), "")
                                                        Dim exprStr As String = If(r.Cells(1).Value IsNot Nothing, r.Cells(1).Value.ToString(), "")
                                                        Dim valStr As String = If(r.Cells(2).Value IsNot Nothing, r.Cells(2).Value.ToString(), "")

                                                        Dim isMatch As Boolean = String.IsNullOrEmpty(q) OrElse
                                                            nameStr.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                                                            exprStr.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                                                            valStr.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0

                                                        r.Visible = isMatch
                                                        If isMatch Then visibleCount += 1
                                                    Next
                                                Finally
                                                    isUpdatingGrid = False
                                                    dgv.ResumeLayout()
                                                End Try

                                                If String.IsNullOrEmpty(q) Then
                                                    lblCount.Text = "Tổng số Model Parameters: " & totalCount
                                                Else
                                                    lblCount.Text = "Hiển thị: " & visibleCount & " / " & totalCount & " Parameters"
                                                End If
                                            End Sub

                AddHandler txtSearch.TextChanged, Sub() applyFilter()
                AddHandler btnClearSearch.Click, Sub()
                                                     txtSearch.Clear()
                                                     txtSearch.Focus()
                                                 End Sub

                Dim flpButtons As New FlowLayoutPanel()
                flpButtons.Dock = DockStyle.Right
                flpButtons.FlowDirection = FlowDirection.RightToLeft
                flpButtons.WrapContents = False
                flpButtons.AutoSize = True

                Dim btnCancel As New Button()
                btnCancel.Text = "Cancel"
                btnCancel.Size = New Size(85, 28)
                btnCancel.DialogResult = DialogResult.Cancel
                btnCancel.Margin = New Padding(8, 0, 0, 0)

                Dim btnOK As New Button()
                btnOK.Text = "OK"
                btnOK.Size = New Size(85, 28)
                btnOK.Margin = New Padding(0)
                AddHandler btnOK.Click, Sub(s, e)
                                            Try
                                                If dgv.IsCurrentCellInEditMode Then
                                                    dgv.EndEdit()
                                                End If
                                            Catch
                                            End Try
                                            frm.DialogResult = DialogResult.OK
                                        End Sub

                flpButtons.Controls.Add(btnCancel)
                flpButtons.Controls.Add(btnOK)

                pnlBottom.Controls.Add(pnlSearch)
                pnlBottom.Controls.Add(lblCount)
                pnlBottom.Controls.Add(flpButtons)

                frm.Controls.Add(pnlGridBorder)
                frm.Controls.Add(pnlTop)
                frm.Controls.Add(pnlBottom)

                frm.AcceptButton = btnOK
                frm.CancelButton = btnCancel

                ' Xử lý an toàn khi đóng Form bằng Esc hoặc nút X
                AddHandler frm.FormClosing, Sub(s, e)
                                                Try
                                                    If dgv.IsCurrentCellInEditMode Then
                                                        dgv.CancelEdit()
                                                    End If
                                                Catch
                                                End Try
                                            End Sub

                Dim dlgRes As DialogResult = frm.ShowDialog()

                If dlgRes = DialogResult.OK Then
                    result = True
                Else
                    ' HỦY BỎ: khôi phục toàn bộ Expression gốc an toàn
                    RollbackChanges(originalExpressions, oPartDoc)
                    result = False
                End If
            End Using

            Return result
        End Function

        ''' <summary>
        ''' Khôi phục toàn bộ Expression về giá trị ban đầu khi Cancel/Esc/đóng Form.
        ''' </summary>
        Private Sub RollbackChanges(ByVal originalExpressions As List(Of KeyValuePair(Of Parameter, String)), ByVal oPartDoc As PartDocument)
            isUpdatingGrid = True
            Try
                ' Chạy 3 lượt để xử lý chuỗi phụ thuộc chéo giữa các tham số
                For pass As Integer = 1 To 3
                    For Each kvp In originalExpressions
                        Try
                            If kvp.Key.Expression <> kvp.Value Then
                                kvp.Key.Expression = kvp.Value
                            End If
                        Catch
                        End Try
                    Next
                Next

                Try
                    oPartDoc.Update2(True)
                Catch
                End Try
            Catch
            Finally
                isUpdatingGrid = False
            End Try
        End Sub

        ''' <summary>
        ''' Làm mới toàn bộ giá trị trên DataGridView an toàn.
        ''' </summary>
        Private Sub RefreshGrid(ByVal dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.IsDisposed OrElse dgv.Disposing Then Return
            isUpdatingGrid = True
            Try
                For Each row As DataGridViewRow In dgv.Rows
                    Dim oParam As Parameter = TryCast(row.Tag, Parameter)
                    If oParam Is Nothing Then Continue For

                    Try : row.Cells(0).Value = oParam.Name : Catch : End Try
                    Try : row.Cells(1).Value = oParam.Expression : Catch : End Try
                    row.Cells(2).Value = FormatNominalWithUnit(oParam)
                Next
            Catch
            Finally
                isUpdatingGrid = False
            End Try
        End Sub

        ''' <summary>
        ''' Lấy chuỗi đơn vị chuẩn (mm, cm, deg, ul...) từ Parameter.
        ''' </summary>
        Private Function GetNormalizedUnit(ByVal oParam As Parameter) As String
            Dim raw As String = ""
            Try
                raw = oParam.UnitType
            Catch
            End Try

            If String.IsNullOrEmpty(raw) Then
                Try
                    raw = oParam.Units.ToString()
                Catch
                End Try
            End If

            If String.IsNullOrEmpty(raw) Then Return ""

            Dim u As String = raw.Trim().ToLowerInvariant()

            If u = "ul" OrElse u = "mm" OrElse u = "cm" OrElse u = "m" OrElse u = "in" OrElse
               u = "ft" OrElse u = "deg" OrElse u = "rad" OrElse u = "kg" OrElse u = "g" OrElse
               u = "lb" OrElse u = "oz" OrElse u = "grad" OrElse u = "yd" OrElse u = "µm" OrElse u = "um" Then
                If u = "um" Then u = "µm"
                Return u
            End If

            If u.Contains("millimeter") Then Return "mm"
            If u.Contains("centimeter") Then Return "cm"
            If u.Contains("meter") Then Return "m"
            If u.Contains("inch") Then Return "in"
            If u.Contains("foot") Then Return "ft"
            If u.Contains("micron") Then Return "µm"
            If u.Contains("yard") Then Return "yd"
            If u.Contains("degree") Then Return "deg"
            If u.Contains("radian") Then Return "rad"
            If u.Contains("grad") Then Return "grad"
            If u.Contains("steradian") Then Return "sr"
            If u.Contains("kilogram") Then Return "kg"
            If u.Contains("gram") Then Return "g"
            If u.Contains("lbmass") OrElse u.Contains("pound") Then Return "lb"
            If u.Contains("ounce") Then Return "oz"
            If u.Contains("unitless") Then Return "ul"
            If u.Contains("text") Then Return ""

            Return raw
        End Function

        ''' <summary>
        ''' Quy đổi giá trị nội bộ của Inventor sang đơn vị hiển thị và nối đuôi đơn vị.
        ''' </summary>
        Private Function FormatNominalWithUnit(ByVal oParam As Parameter) As String
            Try
                Dim unitStr As String = GetNormalizedUnit(oParam)
                Dim rawVal As Double = oParam.Value ' Inventor lưu trong: cm, rad, kg, ul
                Dim displayVal As Double = rawVal

                Select Case unitStr
                    Case "mm" : displayVal = rawVal * 10.0
                    Case "cm" : displayVal = rawVal
                    Case "m" : displayVal = rawVal / 100.0
                    Case "in" : displayVal = rawVal / 2.54
                    Case "ft" : displayVal = rawVal / 30.48
                    Case "µm" : displayVal = rawVal * 10000.0
                    Case "yd" : displayVal = rawVal / 91.44

                    Case "deg" : displayVal = rawVal * 180.0 / Math.PI
                    Case "rad" : displayVal = rawVal
                    Case "grad" : displayVal = rawVal * 200.0 / Math.PI
                    Case "sr" : displayVal = rawVal

                    Case "kg" : displayVal = rawVal
                    Case "g" : displayVal = rawVal * 1000.0
                    Case "lb" : displayVal = rawVal * 2.20462262185
                    Case "oz" : displayVal = rawVal * 35.27396195

                    Case Else : displayVal = rawVal
                End Select

                Dim rounded As Double = Math.Round(displayVal, 6)
                Dim numStr As String = rounded.ToString("0.######", CultureInfo.InvariantCulture)

                If String.IsNullOrEmpty(unitStr) Then
                    Return numStr
                Else
                    Return numStr & " " & unitStr
                End If
            Catch
                Return ""
            End Try
        End Function

    End Module
End Namespace