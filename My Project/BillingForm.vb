Imports MySql.Data.MySqlClient

Public Class BillingForm
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"
    Private spotName As String
    Private ratePerHour As Decimal = 20 ' 💲 Change this if your rate is different

    Public Property transactionID As String
    Public Property SpotID As String
    Public Property VehicleID As String
    Public Property VehicleType As String
    Public Property totalDue As Decimal
    Public Property durationMinutes As Integer
    Public Property amountPaid As Decimal
    Public Property changeDue As Decimal
    Public Property paymentMethod As String
    Public Property TimeIn As DateTime

    Public Sub New(spot As String)
        InitializeComponent()
        spotName = spot
    End Sub

    ' 🔹 On load
    Private Sub BillingForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RateTxt.Text = ratePerHour.ToString("F2")
        SpotIDtxt.Text = spotName
        TextBoxTimeOut.Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        LoadVehicleData()
    End Sub

    ' 🔹 Load vehicle details from DB
    Private Sub LoadVehicleData()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim query As String =
                    "SELECT vehicle_plate_number, vehicle_type, time_in 
                     FROM parking_records 
                     WHERE spot_number=@spot AND time_out IS NULL"

                Using cmd As New MySqlCommand(query, con)
                    cmd.Parameters.AddWithValue("@spot", spotName)
                    Using reader As MySqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            VehicleIDtxt.Text = reader("vehicle_plate_number").ToString()
                            VehicleTypeTxt.Text = reader("vehicle_type").ToString()

                            ' ✅ Safe handling of null time_in
                            If Not IsDBNull(reader("time_in")) Then
                                TimeIn = Convert.ToDateTime(reader("time_in"))
                                TimeInTxt.Text = timeIn.ToString("yyyy-MM-dd HH:mm:ss")
                            Else
                                MessageBox.Show("Missing Time In for this vehicle.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                                Exit Sub
                            End If

                            ' 🔹 Calculate fees only if data found
                            CalculateFee()
                        Else
                            MessageBox.Show("No active record found for this spot.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information)
                            Exit Sub
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading data: " & ex.Message)
        End Try
    End Sub

    ' 🔹 Compute duration and total due
    Private Sub CalculateFee()
        Try
            ' ✅ Prevent null timeIn
            If timeIn = DateTime.MinValue Then
                MessageBox.Show("Time In is not available. Please check the record.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim timeOut As DateTime = DateTime.Now
            TextBoxTimeOut.Text = timeOut.ToString("yyyy-MM-dd HH:mm:ss")

            Dim duration As TimeSpan = timeOut - TimeIn
            Dim totalHours As Double = Math.Ceiling(duration.TotalHours)
            durationMinutes = CInt(duration.TotalMinutes)
            DurationTxt.Text = totalHours.ToString() & " hr(s)"

            Dim totalDue As Decimal = totalHours * ratePerHour
            TotalDueTxt.Text = totalDue.ToString("F2")
            If Decimal.TryParse(ChangeDueTxt.Text, changeDue) = False Then
                changeDue = 0D
            End If

            paymentMethod = paymentcmb.Text ' (or whatever your control name is)

        Catch ex As Exception
            MessageBox.Show("Error calculating fee: " & ex.Message)
        End Try
    End Sub

    ' 💰 Update change in real time
    Private Sub AmountPaidTxt_TextChanged(sender As Object, e As EventArgs) Handles AmountPaidTxt.TextChanged
        Dim received As Decimal
        Dim due As Decimal

        If Decimal.TryParse(AmountPaidTxt.Text, received) AndAlso
       Decimal.TryParse(TotalDueTxt.Text, due) Then

            ChangeDueTxt.Text = (received - due).ToString("F2")
        Else
            ChangeDueTxt.Text = "0.00"
        End If
    End Sub


    ' ✅ Confirm checkout button
    Private Sub BtnDone_Click(sender As Object, e As EventArgs) Handles BtnDone.Click
        Try
            ' --- Safely parse/collect values from BillingForm controls ---
            Dim parsedAmountPaid As Decimal = 0D
            Decimal.TryParse(AmountPaidTxt.Text, parsedAmountPaid)

            Dim parsedChangeDue As Decimal = 0D
            Decimal.TryParse(ChangeDueTxt.Text, parsedChangeDue)

            Dim parsedTotalDue As Decimal = 0D
            Decimal.TryParse(TotalDueTxt.Text, parsedTotalDue)

            Dim parsedRate As Decimal = 0D
            Decimal.TryParse(RateTxt.Text, parsedRate)

            Dim parsedTimeIn As DateTime = DateTime.MinValue
            DateTime.TryParse(TimeInTxt.Text, parsedTimeIn)

            ' durationMinutes should be a BillingForm field set in CalculateFee
            Dim parsedDurationMinutes As Integer = 0
            Try
                parsedDurationMinutes = Me.durationMinutes
            Catch
                Integer.TryParse(DurationTxt.Text.Split(" "c)(0), parsedDurationMinutes)
            End Try

            Dim paymentMethodValue As String = paymentcmb.Text

            ' Generate transaction id here (optional — ReceiptForm will also generate if you prefer)
            Dim transactionIDLocal As String = "TXN-" & DateTime.Now.ToString("yyyyMMddHHmmss")

            ' --- Create ReceiptForm and pass properties ---
            Dim receipt As New ReceiptForm()
            With receipt
                .SpotID = SpotIDtxt.Text
                .VehicleID = VehicleIDtxt.Text
                .VehicleType = VehicleTypeTxt.Text
                .TimeIn = parsedTimeIn
                .RatePerHour = parsedRate
                .AmountPaid = parsedAmountPaid
                .DurationMinutes = parsedDurationMinutes
                .ChangeDue = parsedChangeDue
                .PaymentMethod = paymentMethodValue
                ' optional: if you want to predefine transaction ID in receipt:
                ' .TransactionID = transactionIDLocal
            End With

            ' Hide billing so it doesn't remain visible behind receipt
            Me.Hide()

            ' Show receipt modally; receipt will perform final DB write on its Confirm button
            Dim result As DialogResult = receipt.ShowDialog()

            ' After receipt closes, close billing as well
            Me.Close()

        Catch ex As Exception
            MessageBox.Show("Error during checkout: " & ex.Message)
        End Try
    End Sub

End Class
