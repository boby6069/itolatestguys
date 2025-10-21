Imports MySql.Data.MySqlClient
Imports QRCoder
Imports System.Drawing
Imports System.IO
Imports System.Net
Imports iTextSharp.text
Imports iTextSharp.text.pdf
Imports System.Drawing.Imaging

Public Class ReceiptForm

    ' Connection string
    Private connectionString As String = "server=localhost;user id=root;password=;database=parking"

    ' Data passed from BillingForm
    Public Property SpotID As String
    Public Property VehicleID As String
    Public Property VehicleType As String
    Public Property TimeIn As DateTime
    Public Property RatePerHour As Decimal
    Public Property AmountPaid As Decimal
    Public Property DurationMinutes As Integer
    Public Property ChangeDue As Decimal
    Public Property PaymentMethod As String

    ' Internal fields
    Private totalDue As Decimal
    Private duration As TimeSpan
    Private transactionID As String
    Private qrImage As Bitmap

    ' ----- FTP / hosting config (OPTIONAL) -----
    Private enableFtpUpload As Boolean = False
    Private ftpHost As String = "ftp.yourhost.com"         ' e.g. ftp.yourhost.com
    Private ftpUser As String = "ftpusername"
    Private ftpPass As String = "ftppassword"
    Private publicUrlBase As String = "https://yourdomain.com/receipts/" ' must end with '/'

    Private Sub ReceiptForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' Generate Transaction ID
        transactionID = "TXN-" & DateTime.Now.ToString("yyyyMMddHHmmss")

        ' Fill Summary Labels
        lblTransID.Text = transactionID
        lblDate.Text = DateTime.Now.ToString("yyyy-MM-dd")
        lblTime.Text = DateTime.Now.ToString("hh:mm:ss tt")

        lblVehicle.Text = VehicleID
        lblSpot.Text = SpotID
        lblType.Text = VehicleType
        lblTimeIn.Text = TimeIn.ToString("yyyy-MM-dd HH:mm:ss")
        lblTimeOut.Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")

        ' Duration & Total Calculation
        Dim timeOut As DateTime = DateTime.Now
        duration = timeOut - TimeIn
        DurationMinutes = CInt(Math.Ceiling(duration.TotalMinutes))
        Dim totalHours As Decimal = Math.Ceiling(duration.TotalHours)
        totalDue = totalHours * RatePerHour

        lblDuration.Text = $"{Math.Floor(duration.TotalHours)} hr {duration.Minutes} min"
        lblRate.Text = $"₱{RatePerHour:N2}"
        lblTotal.Text = $"₱{totalDue:N2}"

        lblAmountPaid.Text = If(AmountPaid > 0, $"₱{AmountPaid:N2}", "₱0.00")
        ChangeDue = If(ChangeDue <> 0, ChangeDue, AmountPaid - totalDue)
        lblChange.Text = $"₱{ChangeDue:N2}"

        ' We won't generate final QR yet — after PDF/upload we will set it.
    End Sub

    ' Generates a Qr image for a given string and sets PictureBoxQR
    Private Sub GenerateQRCode(data As String)
        Try
            Dim qrGen As New QRCodeGenerator()
            Dim qrData As QRCodeData = qrGen.CreateQrCode(data, QRCodeGenerator.ECCLevel.Q)
            Dim qrCode As New QRCode(qrData)
            qrImage = qrCode.GetGraphic(6)
            PictureBoxQR.Image = qrImage
        Catch ex As Exception
            MessageBox.Show("Error generating QR: " & ex.Message)
        End Try
    End Sub

    ' Create PDF at localPath; if qrLink provided the QR will be embedded (points to qrLink)
    Private Sub CreatePDFReceipt(localPath As String, Optional qrLink As String = "")
        Try
            Dim doc As New iTextSharp.text.Document(iTextSharp.text.PageSize.A5, 36, 36, 36, 36)
            Dim writer As PdfWriter = PdfWriter.GetInstance(doc, New FileStream(localPath, FileMode.Create))
            doc.Open()

            Dim titleFont As iTextSharp.text.Font = FontFactory.GetFont(FontFactory.HELVETICA_BOLD, 14)
            Dim normalFont As iTextSharp.text.Font = FontFactory.GetFont(FontFactory.HELVETICA, 11)

            doc.Add(New Paragraph("PARKING RECEIPT", titleFont))
            doc.Add(New Paragraph($"Transaction ID: {transactionID}", normalFont))
            doc.Add(New Paragraph($"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss}", normalFont))
            doc.Add(New Paragraph(" "))

            Dim table As New PdfPTable(2)
            table.WidthPercentage = 100
            table.SetWidths(New Single() {40.0F, 60.0F})

            table.AddCell(New PdfPCell(New Phrase("Spot:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(SpotID, normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Vehicle:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(VehicleID, normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Type:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(VehicleType, normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Time In:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(TimeIn.ToString("yyyy-MM-dd HH:mm:ss"), normalFont)) With {.Border = 0})

            Dim timeOut As DateTime = DateTime.Now
            table.AddCell(New PdfPCell(New Phrase("Time Out:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(timeOut.ToString("yyyy-MM-dd HH:mm:ss"), normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Duration (min):", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(DurationMinutes.ToString(), normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Rate/hr:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase($"₱{RatePerHour:N2}", normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Total Due:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase($"₱{totalDue:N2}", normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Amount Paid:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase($"₱{AmountPaid:N2}", normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Change Due:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase($"₱{ChangeDue:N2}", normalFont)) With {.Border = 0})

            table.AddCell(New PdfPCell(New Phrase("Payment Method:", normalFont)) With {.Border = 0})
            table.AddCell(New PdfPCell(New Phrase(If(String.IsNullOrEmpty(PaymentMethod), "N/A", PaymentMethod), normalFont)) With {.Border = 0})

            doc.Add(table)
            doc.Add(New Paragraph(" "))
            doc.Add(New Paragraph("Thank you for parking with us.", normalFont))

            ' Embed QR if we have a link
            If Not String.IsNullOrWhiteSpace(qrLink) Then
                Try
                    ' generate a QR bitmap for the link to embed
                    Dim qrGen As New QRCodeGenerator()
                    Dim qrData As QRCodeData = qrGen.CreateQrCode(qrLink, QRCodeGenerator.ECCLevel.Q)
                    Dim qrCode As New QRCode(qrData)
                    Using bmp As Bitmap = qrCode.GetGraphic(6)
                        Using ms As New MemoryStream()
                            bmp.Save(ms, Imaging.ImageFormat.Png)
                            Dim itextImg As iTextSharp.text.Image = iTextSharp.text.Image.GetInstance(ms.ToArray())
                            itextImg.Alignment = iTextSharp.text.Image.ALIGN_RIGHT
                            itextImg.ScaleAbsolute(100, 100)
                            doc.Add(itextImg)
                        End Using
                    End Using
                Catch
                    ' don't crash PDF if QR fails
                End Try
            End If

            doc.Close()
            writer.Close()
        Catch ex As Exception
            MessageBox.Show("Error creating PDF: " & ex.Message, "PDF Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    ' Creates local PDF, optionally uploads it, then (if uploaded) regenerates PDF to embed the public QR
    Private Function GeneratePDFAndMaybeUpload(txnId As String) As Tuple(Of String, String)
        Dim localFolder As String = Path.Combine(Application.StartupPath, "Receipts")
        If Not Directory.Exists(localFolder) Then Directory.CreateDirectory(localFolder)

        Dim fileName As String = $"{txnId}.pdf"
        Dim localPath As String = Path.Combine(localFolder, fileName)
        Dim publicUrl As String = String.Empty

        ' 1) create base PDF (no QR)
        CreatePDFReceipt(localPath, String.Empty)

        ' 2) if upload enabled, try to upload
        If enableFtpUpload Then
            Try
                Dim ftpUri As String = $"ftp://{ftpHost}/receipts/{fileName}"
                Dim request As FtpWebRequest = CType(WebRequest.Create(ftpUri), FtpWebRequest)
                request.Method = WebRequestMethods.Ftp.UploadFile
                request.Credentials = New NetworkCredential(ftpUser, ftpPass)
                request.UseBinary = True
                request.KeepAlive = False

                Dim fileContents() As Byte = File.ReadAllBytes(localPath)
                request.ContentLength = fileContents.Length
                Using reqStream As Stream = request.GetRequestStream()
                    reqStream.Write(fileContents, 0, fileContents.Length)
                End Using

                ' After upload, build public URL
                publicUrl = publicUrlBase & fileName

                ' 3) regenerate PDF to embed QR pointing to publicUrl (overwrite)
                CreatePDFReceipt(localPath, publicUrl)
            Catch ex As Exception
                ' upload failed: keep local PDF and return empty publicUrl
                MessageBox.Show("Warning: Upload failed. PDF saved locally. Error: " & ex.Message, "Upload Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                publicUrl = String.Empty
            End Try
        End If

        Return Tuple.Create(localPath, publicUrl)
    End Function

    ' Finalize checkout: update DB, insert transaction, generate pdf/upload, generate QR, refresh UI
    Private Sub BtnConfirm_Click(sender As Object, e As EventArgs) Handles BtnConfirm.Click
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                ' Update parking_records set time_out
                Dim updateSql As String =
                    "UPDATE parking_records
                     SET time_out = @timeOut
                     WHERE spot_number = @spot AND time_out IS NULL"
                Using updCmd As New MySqlCommand(updateSql, con)
                    updCmd.Parameters.AddWithValue("@timeOut", DateTime.Now)
                    updCmd.Parameters.AddWithValue("@spot", SpotID)
                    updCmd.ExecuteNonQuery()
                End Using

                ' Insert into transaction_logs
                If String.IsNullOrWhiteSpace(transactionID) Then
                    transactionID = "TXN-" & DateTime.Now.ToString("yyyyMMddHHmmss")
                End If

                Dim insertSql As String =
                    "INSERT INTO transaction_logs
                     (transaction_id, spot_number, vehicle_id, vehicle_type, duration_minutes, total_due, time_in, time_out, payment_method, amount_paid, change_due)
                     VALUES (@tid, @spot, @vid, @vtype, @duration, @total, @timein, @timeout, @method, @paid, @change)"
                Using insCmd As New MySqlCommand(insertSql, con)
                    insCmd.Parameters.AddWithValue("@tid", transactionID)
                    insCmd.Parameters.AddWithValue("@spot", SpotID)
                    insCmd.Parameters.AddWithValue("@vid", VehicleID)
                    insCmd.Parameters.AddWithValue("@vtype", VehicleType)
                    insCmd.Parameters.AddWithValue("@duration", DurationMinutes)
                    insCmd.Parameters.AddWithValue("@total", totalDue)
                    insCmd.Parameters.AddWithValue("@timein", TimeIn)
                    insCmd.Parameters.AddWithValue("@timeout", DateTime.Now)
                    insCmd.Parameters.AddWithValue("@method", If(String.IsNullOrWhiteSpace(PaymentMethod), DBNull.Value, PaymentMethod))
                    insCmd.Parameters.AddWithValue("@paid", AmountPaid)
                    insCmd.Parameters.AddWithValue("@change", ChangeDue)
                    insCmd.ExecuteNonQuery()
                End Using
            End Using

            ' Generate PDF and optionally upload it
            Dim result As Tuple(Of String, String) = GeneratePDFAndMaybeUpload(transactionID)
            Dim localPdfPath As String = result.Item1
            Dim publicUrl As String = result.Item2

            ' If uploaded, use publicUrl for QR; otherwise, use local path (note: local path won't be accessible on phones)
            Dim qrTarget As String = If(String.IsNullOrWhiteSpace(publicUrl), localPdfPath, publicUrl)

            ' Generate QR that points to the PDF
            If Not String.IsNullOrWhiteSpace(qrTarget) Then
                GenerateQRCode(qrTarget)
            End If

            ' Optionally open the local PDF for operator
            If Not String.IsNullOrWhiteSpace(localPdfPath) AndAlso File.Exists(localPdfPath) Then
                Try
                    Process.Start(localPdfPath)
                Catch
                    ' ignore if cannot open
                End Try
            End If

            ' Inform user + Refresh UI
            MessageBox.Show("Checkout completed successfully! PDF receipt generated.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

            If Transactionscontrol.CurrentInstance IsNot Nothing Then Transactionscontrol.CurrentInstance.LoadTransactions()
            If ParkingManagement.CurrentInstance IsNot Nothing Then ParkingManagement.CurrentInstance.UpdateSlotColors()

            If UC_DATAINPUT.CurrentInstance IsNot Nothing Then
                Try
                    UC_DATAINPUT.CurrentInstance.ClearAllFields()
                    UC_DATAINPUT.CurrentInstance.LoadCurrentSlotData()
                Catch ex As Exception
                    MessageBox.Show("Error refreshing DataInput after checkout: " & ex.Message)
                End Try
            End If

            ' Refresh revenue labels (best-effort)
            Try
                For Each f As Form In Application.OpenForms
                    For Each ctrl As Control In f.Controls
                        If TypeOf ctrl Is dashboardcontrol Then
                            DirectCast(ctrl, dashboardcontrol).LoadTodayRevenue()
                        ElseIf TypeOf ctrl Is Transactionscontrol Then
                            DirectCast(ctrl, Transactionscontrol).LoadWeeklyRevenue()
                        End If
                    Next
                Next
            Catch
            End Try

            Me.DialogResult = DialogResult.OK
            Me.Close()

        Catch ex As Exception
            MessageBox.Show("Error finalizing checkout: " & ex.Message, "Checkout Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

End Class
