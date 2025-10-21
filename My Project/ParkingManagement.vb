Imports MySql.Data.MySqlClient

Public Class ParkingManagement

    ' 🔹 Shared instance so UC_DATAINPUT can call UpdateSlotColors
    Public Shared CurrentInstance As ParkingManagement

    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"

    Private Sub ParkingManagement_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        CurrentInstance = Me
        UpdateSlotColors()
        UpdateSlotCount(lblAvailableValue, lblOccupiedValue)
        Me.DoubleBuffered = True

    End Sub

    ' ✅ Function to color the slot labels based on database
    Public Sub UpdateSlotColors()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                ' Get occupied slots (no time_out yet)
                Dim query As String = "SELECT spot_number FROM parking_records WHERE time_out IS NULL"
                Using cmd As New MySqlCommand(query, con)
                    Using reader As MySqlDataReader = cmd.ExecuteReader()
                        Dim occupiedSlots As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

                        While reader.Read()
                            occupiedSlots.Add(reader("spot_number").ToString())
                        End While

                        ' Loop through all controls, including inside panels
                        UpdateLabelsRecursive(Me.Controls, occupiedSlots)
                    End Using
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error updating slot colors: " & ex.Message,
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    ' 🔹 Recursive helper to handle nested panels and group boxes
    Private Sub UpdateLabelsRecursive(ctrls As Control.ControlCollection, occupiedSlots As HashSet(Of String))
        For Each ctrl As Control In ctrls
            If TypeOf ctrl Is Label Then
                Dim lbl As Label = CType(ctrl, Label)

                ' Match slot labels only (e.g. A1, B5, C3)
                If lbl.Name Like "[A-Z]#" OrElse lbl.Name Like "[A-Z]##" Then
                    If occupiedSlots.Contains(lbl.Text.ToUpper()) Then
                        ' 🔴 Occupied
                        lbl.BackColor = Color.Firebrick
                        lbl.ForeColor = Color.White
                    Else
                        ' 🟢 Available
                        lbl.BackColor = Color.LimeGreen
                        lbl.ForeColor = Color.Black
                    End If
                End If
            ElseIf ctrl.HasChildren Then
                ' Recurse for nested containers
                UpdateLabelsRecursive(ctrl.Controls, occupiedSlots)
            End If
        Next
    End Sub

    ' ✅ Show UC_DATAINPUT when clicking label
    Private Sub Label_Click(sender As Object, e As EventArgs) _
        Handles A1.Click, A2.Click, A3.Click, A4.Click, A5.Click, A6.Click, A7.Click, A8.Click,
                B1.Click, B2.Click, B3.Click, B4.Click, B5.Click, B6.Click, B7.Click, B8.Click,
                C1.Click, C2.Click, C3.Click, C4.Click, C5.Click, C6.Click, C7.Click, C8.Click

        Dim clickedLabel As Label = CType(sender, Label)
        Dim dataInput As New UC_DATAINPUT(clickedLabel.Text)
        ShowControl(dataInput)
    End Sub

    Private Sub ShowControl(ctrl As UserControl)
        panelin.Controls.Clear()
        ctrl.Dock = DockStyle.Fill
        panelin.Controls.Add(ctrl)
    End Sub
    Public Sub New()
        InitializeComponent()
        Me.DoubleBuffered = True
    End Sub

End Class
