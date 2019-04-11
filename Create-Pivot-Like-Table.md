`Private Sub CreateSpreadSheet()`
        `Me.EmployeeList11TableAdapter.FillByFieldService(Me.Fsr.EmployeeList11)`
        `Dim weekofarray As New ArrayList`
        `Dim dcount As Boolean = False`
        `Dim dcounts As Integer = 0`
        `Dim tMain As New TableLayoutPanel`
        `Dim tl As New TableLayoutPanel`



        `Dim ColCount, RowCount As Integer`
        `Dim datelist As New ArrayList`
        `Dim replist As New ArrayList`

        `ColCount = 11`
        `RowCount = EmployeeList11BindingSource.Count`
        `Dim datenames As Date`
        `tl = New TableLayoutPanel`
        `tl.CellBorderStyle = TableLayoutPanelCellBorderStyle.Single`
        `tl.AutoScroll = True`

        `tl.Dock = DockStyle.Fill`
        `tl.ColumnCount = ColCount`
        `tl.RowCount = RowCount`
        `tl.AutoSizeMode = Windows.Forms.AutoSizeMode.GrowAndShrink`
        `Dim row2 As DataRowView = Nothing`
        `Dim rowID As DataRowView = Nothing`
        `For rowNo As Integer = 0 To tl.RowCount - 1`
            `For columnNo = 0 To tl.ColumnCount - 1`
                `'Top Row Dates`
                `If rowNo = 0 Then`
                    `If columnNo = 0 Then`

                    `Else`
                        `Dim datename As String = ""`
                        `If dcount = False Then`
                            `dcount = True`
                            `dchooser = cboChooseDate.Text`
                            `Dim today As Date = cboChooseDate.Text 'Date.Today`
                            `Dim dayDiff As Integer = today.DayOfWeek - DayOfWeek.Sunday`
                            `Dim monday As Date = today.AddDays(-dayDiff)`
                            `datenames = cboChooseDate.Text 'monday`
                            `datename = "Week " & columnNo & ": " & monday.ToString`
                        `Else`
                            `Dim monday As Date = datenames.AddDays(7)`
                            `datenames = monday`
                            `datename = "Week " & columnNo & ": " & monday.ToString`

                        `End If`
                        `datelist.Add(datenames)`
                        `Dim label As Control = New Label`
                        `label.Size = New Size(120, 20)`
                        `label.Name = datename`
                        `label.Text = datename`
                        `tl.Controls.Add(label, columnNo, rowNo)`

                    `End If`
                `Else`
                    `'Left Column Reps`
                    `If columnNo = 0 Then`
                        `Dim repname As String`
                        `Dim row As DataRowView = DirectCast(EmployeeList11BindingSource.Item(rowNo - 1), DataRowView)`
                        `repname = row.Item(2).ToString`
                        `replist.Add(repname)`

                        `Dim label As Control = New Label`
                        `label.Size = New Size(120, 20)`
                        `label.Name = repname`
                        `label.Text = repname`
                        `' tl.BackColor = Color.LightGray`
                        `tl.Controls.Add(label, columnNo, rowNo)`
                    `Else`
                        `'Cells `
                        `Dim tg As Boolean = False`
                        `Dim ColCount2, RowCount2 As Integer`
                        `Dim tcell As New TableLayoutPanel`
                        `tcell.AutoScroll = True`
                        `tcell.Dock = DockStyle.None`
                        `tcell.Size = New Point(130, 210)`
                        `tcell.AutoSizeMode = Windows.Forms.AutoSizeMode.GrowAndShrink`
                        `ColCount2 = 1`
                        `RowCount2 = 9`
                        `tcell.ColumnCount = ColCount2`
                        `tcell.RowCount = RowCount2`
                        `For rowNo2 As Integer = 0 To tcell.RowCount - 1`
                            `'Get Data for each cell for Tech & Week Column`
                            `For columnNo2 As Integer = 0 To tcell.ColumnCount - 1`
                                `Try`
                                    `Dim edate = datelist.Item(columnNo - 1).ToString`
                                    `edate = edate.Replace("#", "")`
                                    `edate = edate.Substring(0, edate.IndexOf(" "))`
                                    `edate = Convert.ToDateTime(edate)`
                                    `Dim tech As String = replist.Item(rowNo - 1)`
                                    `Me.FieldServiceRequest1TableAdapter.FillBy1(Me.Fsr1.FieldServiceRequest1, tech, edate, tech, tech, tech, tech, tech, tech)`

                                    `If Me.Fsr1.FieldServiceRequest1.Count > 0 Then`
                                        `FieldServiceRequest1BindingSource.DataSource = Me.Fsr1.FieldServiceRequest1`
                                        `Try`
                                            `'Data from FieldServiceRequest table`
                                            `row2 = DirectCast(FieldServiceRequest1BindingSource.Item(0), DataRowView)`
                                        `Catch ex As Exception`

                                        `Finally`
                                            `Me.TechTrips2TableAdapter.Fill(Me.Fsr1.TechTrips2, row2.Item(0).ToString, replist.Item(rowNo - 1))`
                                            `If Me.Fsr1.TechTrips2.Count > 0 Then`
                                                `TechTrips2BindingSource.DataSource = Me.Fsr1.TechTrips2`
                                                `Try`
                                                    `'Data from Tech Trips table`
                                                    `rowID = DirectCast(TechTrips2BindingSource.Item(0), DataRowView)`
                                                    `tg = True`
                                                `Catch ex As Exception`
                                                    `tg = False`
                                                    `'TechTrips2BindingSource.Clear()`
                                                `End Try`
                                            `Else`

                                                `tg = False`
                                            `End If`

                                        `End Try`
                                    `Else`
                                        `Try`

                                            `tg = False`
                                        `Catch ex As Exception`

                                        `End Try`
                                    `End If`
                                `Catch ex As Exception`
                                    `'MsgBox(ex.Message)`
                                `End Try`
                                `Dim buttonname As String = ""`
                                `Dim s As String = ""`
                                `Dim btag As String = ""`
                                `Dim button As Control = New Button`
                                `Dim lbl As Control = New Label`
                                `Select Case rowNo2`
                                    `Case 0`

                                        `buttonname = "Week of " & ": " & datelist.Item(columnNo - 1)`

                                        `lbl.Size = New Size(120, 20)`
                                        `lbl.Name = buttonname`
                                        `lbl.Text = buttonname`
                                        `tcell.Controls.Add(lbl, columnNo2, rowNo2)`

                                    `Case 1`
                                        `If TechTrips2BindingSource.Count = 0 Or tg = False Then`
                                            `s = ""`
                                        `Else`
                                            `s = ""`
                                            `If rowID.Item(1) = True Then`
                                                `s = "Su"`
                                            `End If`
                                            `If rowID.Item(2) = True Then`
                                                `If s = "" Then`
                                                    `s = "M"`
                                                `Else`
                                                    `s = s & ",M"`
                                                `End If`

                                            `End If`
                                            `If rowID.Item(3) = True Then`
                                                `If s = "" Then`
                                                    `s = "T"`
                                                `Else`
                                                    `s = s & ",T"`
                                                `End If`

                                            `End If`
                                            `If rowID.Item(4) = True Then`
                                                `If s = "" Then`
                                                    `s = "W"`
                                                `Else`
                                                    `s = s & ",W"`
                                                `End If`
                                            `End If`
                                            `If rowID.Item(5) = True Then`
                                                `If s = "" Then`
                                                    `s = "Th"`
                                                `Else`
                                                    `s = s & ",Th"`
                                                `End If`
                                            `End If`
                                            `If rowID.Item(6) = True Then`
                                                `If s = "" Then`
                                                    `s = "F"`
                                                `Else`
                                                    `s = s & ",F"`
                                                `End If`
                                            `End If`
                                            `If rowID.Item(7) = True Then`
                                                `If s = "" Then`
                                                    `s = "Sa"`
                                                `Else`
                                                    `s = s & ",Sa"`
                                                `End If`
                                            `End If`
                                            `If s <> "" Then`
                                                `buttonname = "TripDays: " & s`
                                            `Else`
                                                `buttonname = s`
                                            `End If`

                                            `s = ""`
                                            `Select Case row2.Item(50).ToString`
                                                `Case "Tentative"`
                                                    `tcell.BackColor = Color.LightBlue`
                                                `Case "Book"`
                                                    `tcell.BackColor = Color.LightGreen`

                                                `Case "Hold"`
                                                    `tcell.BackColor = Color.LightYellow`
                                                `Case "Future"`
                                                    `tcell.BackColor = Color.White`

                                            `End Select`
                                            `lbl.Size = New Size(120, 20)`
                                            `lbl.Name = buttonname`
                                            `lbl.Text = buttonname`
                                            `tcell.Controls.Add(lbl, columnNo2, rowNo2)`
                                        `End If`
                                    `Case 2`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "PID: " '& row2.Item(7).ToString`
                                            `btag = ""`
                                        `Else`
                                            `If row2.Item(7).ToString = "" Or row2.Item(7).ToString = "NULL" Then`
                                                `buttonname = "PID: " & "N/A"`
                                            `Else`
                                                `buttonname = "PID: " & row2.Item(7).ToString`
                                            `End If`

                                            `btag = row2.Item(0).ToString`
                                            `button.Size = New Size(120, 20)`
                                            `button.Tag = btag`
                                            `button.Name = buttonname`
                                            `button.Text = buttonname`
                                            `tcell.Controls.Add(button, columnNo2, rowNo2)`
                                        `End If`

                                    `Case 3`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "PN: " ' & row2.Item(8).ToString`
                                            `btag = ""`
                                        `Else`
                                            `If row2.Item(8).ToString = "NULL" Or row2.Item(8).ToString = "" Then`
                                                `buttonname = "PN: " & "N/A"`
                                            `Else`
                                                `buttonname = "PN: " & row2.Item(8).ToString`
                                            `End If`

                                            `btag = row2.Item(0).ToString`
                                            `button.Size = New Size(120, 20)`
                                            `button.Name = buttonname`
                                            `button.Tag = btag`
                                            `button.Text = buttonname`
                                            `tcell.Controls.Add(button, columnNo2, rowNo2)`
                                        `End If`


                                    `Case 4`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "PM: " '& row2.Item(10).ToString`
                                            `btag = ""`
                                        `Else`
                                            `If row2.Item(10).ToString = "" Or row2.Item(10).ToString = "NULL" Then`
                                                `buttonname = "PM: " & "N/A"`
                                            `Else`
                                                `buttonname = "PM: " & row2.Item(10).ToString`
                                            `End If`

                                            `btag = row2.Item(0).ToString`
                                            `button.Size = New Size(120, 20)`
                                            `button.Name = buttonname`
                                            `button.Tag = btag`
                                            `button.Text = buttonname`
                                            `tcell.Controls.Add(button, columnNo2, rowNo2)`
                                        `End If`


                                    `Case 5`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "Clm#: " ' & row2.Item(4).ToString`
                                            `btag = ""`
                                        `Else`
                                            `If row2.Item(4).ToString = "" Or row2.Item(4).ToString = "NULL" Then`
                                                `buttonname = "Clm#: " & "N/A"`
                                            `Else`
                                                `buttonname = "Clm#: " & row2.Item(4).ToString`
                                            `End If`
                                            `btag = row2.Item(0).ToString`
                                            `button.Size = New Size(120, 20)`
                                            `button.Tag = btag`
                                            `button.Name = buttonname`
                                            `button.Text = buttonname`
                                            `tcell.Controls.Add(button, columnNo2, rowNo2)`
                                        `End If`


                                    `Case 6`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "SO#: " ' & row2.Item(9).ToString`
                                            `btag = ""`
                                        `Else`
                                            `If row2.Item(9).ToString = "" Or row2.Item(9).ToString = "NULL" Then`
                                                `buttonname = "SO#: " & "N/A"`
                                            `Else`
                                                `buttonname = "SO#: " & row2.Item(9).ToString`
                                            `End If`

                                            `btag = row2.Item(0).ToString`
                                            `button.Size = New Size(120, 20)`
                                            `button.Tag = btag`
                                            `button.Name = buttonname`
                                            `button.Text = buttonname`
                                            `tcell.Controls.Add(button, columnNo2, rowNo2)`
                                        `End If`

                                    `Case 7`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "Purp: " '& row2.Item(54).ToString`

                                        `Else`
                                            `If row2.Item(54).ToString = "" Or row2.Item(54).ToString = "NULL" Then`
                                                `buttonname = "Purp: " & "N/A"`
                                            `Else`
                                                `buttonname = "Purp: " & row2.Item(54).ToString`
                                            `End If`
                                            `lbl.Size = New Size(120, 20)`
                                            `lbl.Name = buttonname`
                                            `lbl.Text = buttonname`
                                            `tcell.Controls.Add(lbl, columnNo2, rowNo2)`
                                        `End If`


                                    `Case 8`
                                        `If FieldServiceRequest1BindingSource.Count = 0 Then`
                                            `buttonname = "No Trips Scheduled"`
                                        `Else`
                                            `If row2.Item(43).ToString = "" Or row2.Item(43).ToString = "NULL" Then`
                                                `buttonname = "Serv: " & "N/A"`
                                            `Else`
                                                `buttonname = "Serv: " & row2.Item(43).ToString`
                                            `End If`


                                        `End If`

                                        `lbl.Size = New Size(120, 20)`
                                        `lbl.Name = buttonname`
                                        `lbl.Text = buttonname`
                                        `tcell.Controls.Add(lbl, columnNo2, rowNo2)`


                                `End Select`
                                `AddHandler button.Click, AddressOf buttonname_Click`
                            `Next`
                        `Next`

                        `tl.Controls.Add(tcell, columnNo, rowNo)`

                    `End If`

                `End If`

            `Next`
        `Next`
        `tbgMain.Controls.Add(tl)`


    `End Sub`