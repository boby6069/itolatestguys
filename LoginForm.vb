Imports MySql.Data.MySqlClient

Public Class LoginForm
    Dim connectionString As String = "server=localhost;user id=root;password=;database=parking"

    Private Sub btnLogin_Click(sender As Object, e As EventArgs) Handles loginbtn.Click
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                Dim query As String = "SELECT * FROM accounts WHERE username=@username AND password=@password AND status='Active'"
                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@username", txtName.Text)
                    cmd.Parameters.AddWithValue("@password", txtpass.Text)

                    Dim rd As MySqlDataReader = cmd.ExecuteReader()

                    If rd.Read() Then
                        Dim role As String = rd("role").ToString()

                        If role = "Admin" Or role = "SuperAdmin" Then
                            MessageBox.Show("Login Success! Welcome " & role)
                            Me.Hide()
                            Form11.Show() ' or your Admin Dashboard
                        End If

                    Else
                        MessageBox.Show("Invalid username or password!")
                    End If
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Login Error: " & ex.Message)
        End Try
    End Sub

    Private Sub btnCancel_Click(sender As Object, e As EventArgs) Handles btnCancel.Click
        Me.Hide()
        Form2.Show()
    End Sub


End Class
