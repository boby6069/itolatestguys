Imports MySql.Data.MySqlClient

Public Class CreateAdminAccountForm
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"
    Private accountID As Integer = -1

    ' Constructor for Add
    Public Sub New()
        InitializeComponent()
        lblTitle.Text = "Create Admin Account"
    End Sub

    ' Constructor for Edit
    Public Sub New(id As Integer)
        InitializeComponent()
        accountID = id
        lblTitle.Text = "Edit Admin Account"
        LoadAccountDetails()
    End Sub

    Private Sub LoadAccountDetails()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String = "SELECT fullname, username, password FROM accounts WHERE account_id = @id"
                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@id", accountID)
                    Using dr As MySqlDataReader = cmd.ExecuteReader()
                        If dr.Read() Then
                            txtFullname.Text = dr("fullname").ToString()
                            txtUsername.Text = dr("username").ToString()
                            txtPassword.Text = dr("password").ToString()
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading account: " & ex.Message)
        End Try
    End Sub

    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        If txtFullname.Text = "" Or txtUsername.Text = "" Or txtPassword.Text = "" Then
            MessageBox.Show("Please fill in all fields.")
            Return
        End If

        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String

                If accountID = -1 Then
                    ' Add new admin account
                    query = "INSERT INTO accounts (fullname, username, password, role, status) VALUES (@fullname, @username, @password, 'Admin', 'Active')"
                Else
                    ' Edit existing account
                    query = "UPDATE accounts SET fullname=@fullname, username=@username, password=@password WHERE account_id=@id"
                End If

                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@fullname", txtFullname.Text)
                    cmd.Parameters.AddWithValue("@username", txtUsername.Text)
                    cmd.Parameters.AddWithValue("@password", txtPassword.Text)
                    If accountID <> -1 Then cmd.Parameters.AddWithValue("@id", accountID)
                    cmd.ExecuteNonQuery()
                End Using
            End Using

            MessageBox.Show("Account saved successfully!")
            DialogResult = DialogResult.OK
            Close()

        Catch ex As MySqlException
            If ex.Number = 1062 Then
                MessageBox.Show("Username already exists!")
            Else
                MessageBox.Show("Error saving account: " & ex.Message)
            End If
        End Try
    End Sub

    Private Sub btnCancel_Click(sender As Object, e As EventArgs) Handles btnCancel.Click
        Me.Close()
    End Sub
End Class
