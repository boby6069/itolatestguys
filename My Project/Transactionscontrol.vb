
Imports MySql.Data.MySqlClient

Public Class Transactionscontrol
    Public Shared CurrentInstance As Transactionscontrol
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"

    Private Sub Transactionscontrol_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        CurrentInstance = Me
        LoadTransactions()
        CurrentInstance = Me
        LoadTransactions("") ' Load all on start
        LoadWeeklyRevenue()
    End Sub

    Public Sub LoadTransactions()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                Dim query As String = "
                    SELECT 
                        transaction_id AS 'Transaction ID',
                        spot_number AS 'Spot',
                        vehicle_id AS 'Vehicle ID',
                        vehicle_type AS 'Type',
                        time_in AS 'Time In',
                        time_out AS 'Time Out',
                        duration_minutes AS 'Duration',
                        total_due AS 'Total Due',
                        amount_paid AS 'Amount Paid',
                        change_due AS 'Change',
                       date_logged  AS 'Date Logged'
                    FROM transaction_logs
                    ORDER BY id DESC"

                Using da As New MySqlDataAdapter(query, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    DGV_Transactions.DataSource = dt
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading transactions: " & ex.Message)
        End Try
    End Sub

    Private Sub DGV_Transactions_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DGV_Transactions.CellContentClick

    End Sub

    Private Sub btnSearch_Click(sender As Object, e As EventArgs) Handles btnSearch.Click
        Dim searchText As String = txtSearchPlate.Text.Trim()

        If searchText = "" Then
            LoadTransactions() ' reload all if empty
            Return
        End If
        Try
            Dim query As String =
                "SELECT transaction_id AS 'Transaction ID',
                spot_number AS 'Spot',
                vehicle_id AS 'Vehicle ID',
                vehicle_type AS 'Type',
                time_in AS 'Time In',
                time_out AS 'Time Out',
                duration_minutes AS 'Duration',
                total_due AS 'Total Due',
                amount_paid AS 'Amount Paid',
                change_due AS 'Change',
                date_logged AS 'Date Logged'
         FROM transaction_logs
         WHERE vehicle_id LIKE @plate
            OR spot_number LIKE @plate
            OR vehicle_type LIKE @plate
         ORDER BY id DESC"

            Using con As New MySqlConnection(connectionString)
                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@plate", "%" & searchText & "%")

                    Dim da As New MySqlDataAdapter(cmd)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    DGV_Transactions.DataSource = dt
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Search error: " & ex.Message)
        End Try

    End Sub
    Private Sub txtSearchPlate_TextChanged(sender As Object, e As EventArgs) Handles txtSearchPlate.TextChanged
        If txtSearchPlate.Text.Trim() = "" Then
            LoadTransactions()
        End If
    End Sub
    Public Sub LoadTransactions(filter As String)
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                Dim query As String =
                "SELECT transaction_id, spot_number, vehicle_id, vehicle_type,
                        duration_minutes, total_due, time_in, time_out,
                        payment_method, amount_paid, change_due, date_logged
                 FROM transaction_logs
                 WHERE spot_number LIKE @filter
                    OR vehicle_id LIKE @filter
                    OR vehicle_type LIKE @filter
                    OR time_in LIKE @filter
                    OR time_out LIKE @filter
                 ORDER BY date_logged DESC"

                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@filter", "%" & filter & "%")

                    Dim adapter As New MySqlDataAdapter(cmd)
                    Dim table As New DataTable()
                    adapter.Fill(table)
                    DGV_Transactions.DataSource = table
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading transactions: " & ex.Message)
        End Try
    End Sub
    Public Sub LoadWeeklyRevenue()
        Try
            Using con As MySqlConnection = GetConnection()
                con.Open()

                Dim query As String =
                "SELECT IFNULL(SUM(total_due), 0) AS WeeklyRevenue 
                 FROM transaction_logs 
                 WHERE time_out >= DATE_SUB(CURDATE(), INTERVAL WEEKDAY(CURDATE()) DAY)
                   AND time_out < DATE_ADD(DATE_SUB(CURDATE(), INTERVAL WEEKDAY(CURDATE()) DAY), INTERVAL 7 DAY)"

                Using cmd As New MySqlCommand(query, con)
                    Dim result As Object = cmd.ExecuteScalar()
                    Dim weeklyRevenue As Decimal = If(IsDBNull(result), 0D, Convert.ToDecimal(result))
                    lblWeeklyRevenue.Text = "₱" & weeklyRevenue.ToString("N2")
                End Using
            End Using
        Catch ex As Exception
            lblWeeklyRevenue.Text = "Error"
        End Try
    End Sub


    Private Sub lblWeeklyRevenue_Paint(sender As Object, e As PaintEventArgs) Handles lblWeeklyRevenue.Paint

    End Sub
End Class
