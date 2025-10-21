Imports MySql.Data.MySqlClient

Public Class AccountManagement
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"

    Private Sub AccountManagement_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadAccounts()
    End Sub

    ' Load all accounts to DataGridView
    Public Sub LoadAccounts()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String = "SELECT account_id, fullname, username, role, status FROM accounts"
                Using da As New MySqlDataAdapter(query, con)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    DGV_Accounts.DataSource = dt
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading accounts: " & ex.Message)
        End Try
    End Sub

    ' When clicking "Add Account"
    Private Sub btnAddAccount_Click(sender As Object, e As EventArgs) Handles btnAddAccount.Click
        Dim addForm As New CreateAdminAccountForm()
        If addForm.ShowDialog() = DialogResult.OK Then
            LoadAccounts() ' Refresh list after adding
        End If
    End Sub

    ' When clicking "Edit Account"
    Private Sub btnEdit_Click(sender As Object, e As EventArgs) Handles btnEdit.Click
        If DGV_Accounts.CurrentRow Is Nothing Then
            MessageBox.Show("Please select an account to edit.")
            Return
        End If

        Dim accountID As Integer = Convert.ToInt32(DGV_Accounts.CurrentRow.Cells("account_id").Value)
        Dim editForm As New CreateAdminAccountForm(accountID) ' Pass ID to edit mode
        If editForm.ShowDialog() = DialogResult.OK Then
            LoadAccounts() ' Refresh list after editing
        End If
    End Sub
End Class
