Imports System.Runtime
Imports MySql.Data.MySqlClient

Public Class dashboardcontrol
    ' ✅ MySQL connection string
    Dim connection As New MySqlConnection("server=localhost;user id=root;password=;database=parking")

    Private Sub dashboardcontrol_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadParkingData()
        LoadUserControl(New panela1())
        DataGridView1.ClearSelection()
        DataGridView1.CurrentCell = Nothing
        DataGridView1.DefaultCellStyle.SelectionBackColor = DataGridView1.DefaultCellStyle.BackColor
        DataGridView1.DefaultCellStyle.SelectionForeColor = DataGridView1.DefaultCellStyle.ForeColor
        UpdateSlotCount(lblAvailableValue, lblOccupiedValue)
        LoadTodayRevenue()
    End Sub

    ' ✅ Function to load MySQL data into DataGridView (read-only)
    Private Sub LoadParkingData()
        Try
            connection.Open()
            Dim query As String = "SELECT time_in, vehicle_plate_number, vehicle_type, zone, spot_number, time_out FROM parking_records ORDER BY id DESC"
            Dim cmd As New MySqlCommand(query, connection)
            Dim adapter As New MySqlDataAdapter(cmd)
            Dim table As New DataTable()
            adapter.Fill(table)
            DataGridView1.DataSource = table

            ' ✅ View-only settings
            With DataGridView1
                .Columns(0).HeaderText = "Time In"
                .Columns(1).HeaderText = "Vehicle Plate Number"
                .Columns(2).HeaderText = "Vehicle Type"
                .Columns(3).HeaderText = "Zone"
                .Columns(4).HeaderText = "Spot Number"
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

                ' ✨ Make it display-only (no clicks or edits)
                .ReadOnly = True
                .Enabled = False
                .AllowUserToAddRows = False
                .AllowUserToDeleteRows = False
                .AllowUserToResizeColumns = False
                .AllowUserToResizeRows = False
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .RowHeadersVisible = False
            End With

        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub

    Private Sub LoadUserControl(uc As UserControl)
        panelpanel.Controls.Clear()
        uc.Dock = DockStyle.Fill
        panelpanel.Controls.Add(uc)
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles a1btn.Click
        LoadUserControl(New panela1())
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles b1btn.Click
        LoadUserControl(New panelb1())
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles c1btn.Click
        LoadUserControl(New panelc1())
    End Sub


    Public Sub LoadTodayRevenue()
        Try
            Using conn As MySqlConnection = GetConnection()
                conn.Open()
                ' Sum total_due where time_out is today
                Dim query As String = "SELECT IFNULL(SUM(total_due), 0) FROM transaction_logs WHERE DATE(time_out) = CURDATE()"
                Using cmd As New MySqlCommand(query, conn)
                    Dim result As Object = cmd.ExecuteScalar()
                    Dim todayRevenue As Decimal = 0

                    If result IsNot DBNull.Value Then
                        todayRevenue = Convert.ToDecimal(result)
                    End If

                    lblTodayRevenue.Text = "₱" & todayRevenue.ToString("N2")
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading today's revenue: " & ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

End Class
