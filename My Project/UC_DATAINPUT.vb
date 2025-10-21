Imports MySql.Data.MySqlClient

Public Class UC_DATAINPUT
    Public Shared CurrentInstance As UC_DATAINPUT
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"
    Private sectionName As String

    ' Make sure this is inside UC_DATAINPUT class
    Public Sub ClearAllFields()
        ' Use the actual control names from your UC (as you posted earlier)
        If Me.InvokeRequired Then
            Me.Invoke(Sub() ClearAllFields())
            Return
        End If

        Try
            ' Clear plate & type controls
            VehicleIDtxt.Clear()
            VehicleTypeCmb.SelectedIndex = -1
            VehicleTypeCmb.Text = "Select Vehicle Type"

            ' Reset the Time In label
            LabelTimeIn.Text = "Time In: —"
        Catch ex As Exception
            ' If control names mismatch, this will help debug
            MessageBox.Show("Error clearing DataInput fields: " & ex.Message)
        End Try
    End Sub


    Public Sub New(section As String)
        InitializeComponent()
        sectionName = section
    End Sub

    Private Sub UC_DATAINPUT_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        CurrentInstance = Me
        LabelSection.Text = "Currently Viewing: " & sectionName

        ' 🔹 Force Vehicle Plate Number to uppercase
        VehicleIDtxt.CharacterCasing = CharacterCasing.Upper

        ' 🔹 Populate ComboBox for Vehicle Type
        VehicleTypeCmb.Items.Clear()
        VehicleTypeCmb.Items.AddRange(New Object() {
            "CAR",
            "MOTORCYCLE",
            "TRUCK",
            "SUV",
            "VAN"
        })
        VehicleTypeCmb.Text = "Select Vehicle Type"

        LoadCurrentSlotData()
    End Sub

    ' ✅ Load existing slot info if already occupied
    Public Sub LoadCurrentSlotData()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String = "SELECT vehicle_plate_number, vehicle_type, time_in FROM parking_records WHERE spot_number=@spot AND time_out IS NULL"
                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@spot", sectionName)
                    Using reader As MySqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            VehicleIDtxt.Text = reader("vehicle_plate_number").ToString()
                            VehicleTypeCmb.Text = reader("vehicle_type").ToString().ToUpper()
                            LabelTimeIn.Text = "Time In: " & Convert.ToDateTime(reader("time_in")).ToString("yyyy-MM-dd HH:mm:ss")
                        Else
                            VehicleIDtxt.Clear()
                            VehicleTypeCmb.Text = "Select Vehicle Type"
                            LabelTimeIn.Text = "Time In: —"
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading slot data: " & ex.Message)
        End Try
    End Sub

    ' ✅ SAVE BUTTON
    Private Sub SaveBtn_Click(sender As Object, e As EventArgs) Handles Savebtn.Click
        Try
            If String.IsNullOrWhiteSpace(VehicleIDtxt.Text) OrElse VehicleTypeCmb.Text = "Select Vehicle Type" Then
                MessageBox.Show("Please enter all required fields.", "Missing Information", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String = "
                    INSERT INTO parking_records (time_in, vehicle_plate_number, vehicle_type, zone, spot_number)
                    VALUES (@time_in, @plate, @type, @zone, @spot)"
                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@time_in", DateTime.Now)
                    cmd.Parameters.AddWithValue("@plate", VehicleIDtxt.Text.Trim())
                    cmd.Parameters.AddWithValue("@type", VehicleTypeCmb.Text.Trim())
                    cmd.Parameters.AddWithValue("@zone", sectionName.Substring(0, 1))
                    cmd.Parameters.AddWithValue("@spot", sectionName)
                    cmd.ExecuteNonQuery()
                End Using
            End Using

            MessageBox.Show("Vehicle successfully added!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            LoadCurrentSlotData()
            If ParkingManagement.CurrentInstance IsNot Nothing Then
                ParkingManagement.CurrentInstance.UpdateSlotColors()
            End If

        Catch ex As Exception
            MessageBox.Show("Error saving data: " & ex.Message)
        End Try
    End Sub

    ' ✅ PROCEED TO CHECKOUT BUTTON
    Private Sub CheckoutBtn_Click(sender As Object, e As EventArgs) Handles CheckoutBtn.Click
        Try
            ' Check if the slot is occupied before showing billing form
            If String.IsNullOrWhiteSpace(VehicleIDtxt.Text) OrElse VehicleTypeCmb.Text = "Select Vehicle Type" Then
                MessageBox.Show("No active vehicle in this slot to check out.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            ' Open billing form
            Dim billingForm As New BillingForm(sectionName)
            billingForm.ShowDialog()

            ' After closing billing form, refresh the slot data & colors
            LoadCurrentSlotData()
            If ParkingManagement.CurrentInstance IsNot Nothing Then
                ParkingManagement.CurrentInstance.UpdateSlotColors()
            End If

        Catch ex As Exception
            MessageBox.Show("Error opening billing form: " & ex.Message)
        End Try
    End Sub

End Class
