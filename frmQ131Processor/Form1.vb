Imports System.Data.SqlClient
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

Public Class Form1
    ' Connection string - update with your server details
    Private connString As String = "Data Source=PRAEDICTA-SQL;Initial Catalog=K131_DB;Integrated Security=True;"
    Private currentFilePath As String = ""
    Private dt As DataTable

    ' Form controls
    Private WithEvents btnChooseFile As Button
    Private WithEvents btnChooseAllFiles As Button
    Private WithEvents btnTestConnection As Button
    Private WithEvents btnShowData As Button
    Private WithEvents btnInsertData As Button
    Private WithEvents btnDeleteData As Button
    Private WithEvents btnShowAllData As Button
    Private WithEvents dgvData As DataGridView
    Private txtSelectedRow As TextBox
    'Private lblStatus As Label
    Private lblFilePath As Label
    Private lblProgress As Label

    ' Data fields
    Private fundData As Dictionary(Of String, String)
    Private allFiles As List(Of String)

    Public Sub New()
        InitializeComponent()
        InitializeCustomControls()
        fundData = New Dictionary(Of String, String)()
        allFiles = New List(Of String)()
    End Sub

    Private Sub InitializeCustomControls()
        ' Set form properties
        Me.Text = "ק131 Fund Data Manager"
        Me.Size = New Size(1400, 850)
        Me.RightToLeft = RightToLeft.Yes
        Me.RightToLeftLayout = True
        Me.StartPosition = FormStartPosition.CenterScreen

        ' Status Label



        ' File Path Label
        lblFilePath = New Label()
        lblFilePath.Location = New Point(20, 50)
        lblFilePath.Size = New Size(1350, 25)
        lblFilePath.Text = "לא נבחר קובץ"
        lblFilePath.Font = New Font("Arial", 9)
        Me.Controls.Add(lblFilePath)

        ' Progress Label
        lblProgress = New Label()
        lblProgress.Location = New Point(20, 75)
        lblProgress.Size = New Size(1350, 25)
        lblProgress.Text = ""
        lblProgress.Font = New Font("Arial", 9, FontStyle.Bold)
        lblProgress.ForeColor = Color.DarkGreen
        Me.Controls.Add(lblProgress)

        ' Choose File Button
        btnChooseFile = New Button()
        btnChooseFile.Location = New Point(20, 110)
        btnChooseFile.Size = New Size(180, 40)
        btnChooseFile.Text = "בחר קובץ אחד"
        btnChooseFile.Font = New Font("Arial", 11, FontStyle.Bold)
        btnChooseFile.BackColor = Color.LightGreen
        Me.Controls.Add(btnChooseFile)

        ' Choose All Files Button
        btnChooseAllFiles = New Button()
        btnChooseAllFiles.Location = New Point(210, 110)
        btnChooseAllFiles.Size = New Size(180, 40)
        btnChooseAllFiles.Text = "בחר כל הקבצים"
        btnChooseAllFiles.Font = New Font("Arial", 11, FontStyle.Bold)
        btnChooseAllFiles.BackColor = Color.LightBlue
        Me.Controls.Add(btnChooseAllFiles)

        ' Test Connection Button
        btnTestConnection = New Button()
        btnTestConnection.Location = New Point(400, 110)
        btnTestConnection.Size = New Size(180, 40)
        btnTestConnection.Text = "בדוק חיבור"
        btnTestConnection.Font = New Font("Arial", 11, FontStyle.Bold)
        btnTestConnection.BackColor = Color.LightYellow
        Me.Controls.Add(btnTestConnection)

        ' Show Data Button
        btnShowData = New Button()
        btnShowData.Location = New Point(590, 110)
        btnShowData.Size = New Size(180, 40)
        btnShowData.Text = "הצג נתונים"
        btnShowData.Font = New Font("Arial", 11, FontStyle.Bold)
        Me.Controls.Add(btnShowData)

        ' Insert Data Button
        btnInsertData = New Button()
        btnInsertData.Location = New Point(780, 110)
        btnInsertData.Size = New Size(180, 40)
        btnInsertData.Text = "הכנס לטבלה"
        btnInsertData.Font = New Font("Arial", 11, FontStyle.Bold)
        btnInsertData.BackColor = Color.LightCoral
        Me.Controls.Add(btnInsertData)

        ' Delete Data Button
        btnDeleteData = New Button()
        btnDeleteData.Location = New Point(970, 110)
        btnDeleteData.Size = New Size(180, 40)
        btnDeleteData.Text = "מחק נתונים"
        btnDeleteData.Font = New Font("Arial", 11, FontStyle.Bold)
        btnDeleteData.BackColor = Color.LightSalmon
        Me.Controls.Add(btnDeleteData)

        ' Show All Data Button
        btnShowAllData = New Button()
        btnShowAllData.Location = New Point(1160, 110)
        btnShowAllData.Size = New Size(180, 40)
        btnShowAllData.Text = "הצג כל הנתונים"
        btnShowAllData.Font = New Font("Arial", 11, FontStyle.Bold)
        btnShowAllData.BackColor = Color.LightCyan
        Me.Controls.Add(btnShowAllData)

        ' DataGridView
        'dgvData = New DataGridView()
        'dgvData.Location = New Point(20, 160)
        'dgvData.Size = New Size(2000, 350)
        'dgvData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        'dgvData.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        'dgvData.MultiSelect = False
        'dgvData.ReadOnly = True
        'dgvData.AllowUserToAddRows = False
        'dgvData.RightToLeft = RightToLeft.Yes
        'Me.Controls.Add(dgvData)

        dgvData = New DataGridView()
        dgvData.Location = New Point(20, 160)
        dgvData.Size = New Size(1350, 350)
        dgvData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
        dgvData.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvData.MultiSelect = False
        dgvData.ReadOnly = True
        dgvData.AllowUserToAddRows = False
        dgvData.RightToLeft = RightToLeft.Yes
        dgvData.ScrollBars = ScrollBars.Both
        dgvData.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
        dgvData.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
        dgvData.RowHeadersWidth = 50
        dgvData.ColumnHeadersHeight = 30
        dgvData.DefaultCellStyle.WrapMode = DataGridViewTriState.False
        dgvData.AllowUserToResizeColumns = True
        dgvData.AllowUserToResizeRows = False
        Me.Controls.Add(dgvData)

        ' Selected Row TextBox
        Dim lblSelectedRow As New Label()
        lblSelectedRow.Location = New Point(20, 520)
        lblSelectedRow.Size = New Size(150, 25)
        lblSelectedRow.Text = "שורה נבחרת:"
        lblSelectedRow.Font = New Font("Arial", 10, FontStyle.Bold)
        Me.Controls.Add(lblSelectedRow)

        txtSelectedRow = New TextBox()
        txtSelectedRow.Location = New Point(20, 550)
        txtSelectedRow.Size = New Size(1350, 220)
        txtSelectedRow.Multiline = True
        txtSelectedRow.ScrollBars = ScrollBars.Both
        'txtSelectedRow.ScrollBars = ScrollBars.Horizontal
        txtSelectedRow.Font = New Font("Courier New", 15)
        txtSelectedRow.RightToLeft = RightToLeft.Yes
        txtSelectedRow.ReadOnly = True
        Me.Controls.Add(txtSelectedRow)
    End Sub

    Private Sub BtnChooseFile_Click(sender As Object, e As EventArgs) Handles btnChooseFile.Click
        Try
            Using openFileDialog As New OpenFileDialog()
                openFileDialog.InitialDirectory = "P:\alexs\ק131\"
                openFileDialog.Filter = "HTM Files (*.htm)|*.htm|All Files (*.*)|*.*"
                openFileDialog.Title = "בחר קובץ ק131"

                If openFileDialog.ShowDialog() = DialogResult.OK Then
                    currentFilePath = openFileDialog.FileName
                    lblFilePath.Text = "קובץ נבחר: " & currentFilePath
                    lblStatus.Text = "קובץ נבחר בהצלחה"
                    lblStatus.ForeColor = Color.Green
                    allFiles.Clear()
                End If
            End Using
        Catch ex As Exception
            MessageBox.Show("שגיאה בבחירת קובץ: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "שגיאה בבחירת קובץ"
            lblStatus.ForeColor = Color.Red
        End Try
    End Sub

    Private Sub BtnChooseAllFiles_Click(sender As Object, e As EventArgs) Handles btnChooseAllFiles.Click
        Try
            Dim folderPath As String = "P:\alexs\ק131\"

            If Not Directory.Exists(folderPath) Then
                MessageBox.Show("התיקייה לא נמצאה: " & folderPath, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            allFiles.Clear()
            Dim files() As String = Directory.GetFiles(folderPath, "*.htm", SearchOption.TopDirectoryOnly)
            allFiles.AddRange(files)

            If allFiles.Count = 0 Then
                MessageBox.Show("לא נמצאו קבצי HTM בתיקייה", "אזהרה", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            lblFilePath.Text = String.Format("נמצאו {0} קבצים בתיקייה", allFiles.Count)
            lblStatus.Text = String.Format("מוכן לעיבוד {0} קבצים", allFiles.Count)
            lblStatus.ForeColor = Color.Blue

            Dim result As DialogResult = MessageBox.Show(
                String.Format("נמצאו {0} קבצי HTM.{1}{1}לחץ כן להציג רשימת קבצים{1}לחץ לא לעיבוד אוטומטי של כל הקבצים",
                allFiles.Count, Environment.NewLine),
                "בחר פעולה",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question)

            Select Case result
                Case DialogResult.Yes
                    ShowFilesList()
                Case DialogResult.No
                    ProcessAllFiles()
                Case DialogResult.Cancel
                    lblStatus.Text = "פעולה בוטלה"
                    lblStatus.ForeColor = Color.Orange
            End Select

        Catch ex As Exception
            MessageBox.Show("שגיאה בטעינת קבצים: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "שגיאה בטעינת קבצים"
            lblStatus.ForeColor = Color.Red
        End Try
    End Sub

    Private Sub ShowFilesList()
        Dim dtFiles As New DataTable()
        dtFiles.Columns.Add("מספר", GetType(Integer))
        dtFiles.Columns.Add("שם קובץ", GetType(String))
        dtFiles.Columns.Add("תאריך שינוי", GetType(String))
        dtFiles.Columns.Add("גודל (KB)", GetType(String))

        Dim i As Integer = 1
        For Each filePath As String In allFiles
            Dim fileInfo As New FileInfo(filePath)
            dtFiles.Rows.Add(
                i,
                fileInfo.Name,
                fileInfo.LastWriteTime.ToString("dd/MM/yyyy HH:mm"),
                Math.Round(fileInfo.Length / 1024, 2).ToString()
            )
            i += 1
        Next

        dgvData.DataSource = dtFiles
        lblStatus.Text = String.Format("מוצגים {0} קבצים", allFiles.Count)
        lblStatus.ForeColor = Color.Green

        MessageBox.Show(
            String.Format("רשימת הקבצים מוצגת.{0}{0}לחץ על 'הכנס לטבלה' כדי לעבד את כל הקבצים", Environment.NewLine),
            "מידע",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information)
    End Sub

    Private Sub ProcessAllFiles()
        If allFiles.Count = 0 Then
            MessageBox.Show("לא נבחרו קבצים לעיבוד", "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show(
            String.Format("האם אתה בטוח שברצונך לעבד {0} קבצים ולהכניס אותם למסד הנתונים?", allFiles.Count),
            "אישור עיבוד",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question)

        If result = DialogResult.No Then Return

        SetButtonsEnabled(False)

        Dim successCount As Integer = 0
        Dim errorCount As Integer = 0
        Dim errors As New StringBuilder()

        Try
            Using conn As New SqlConnection(connString)
                conn.Open()

                For i As Integer = 0 To allFiles.Count - 1
                    Try
                        Dim filePath As String = allFiles(i)
                        Dim fileName As String = Path.GetFileName(filePath)

                        lblProgress.Text = String.Format("מעבד קובץ {0} מתוך {1}: {2}", i + 1, allFiles.Count, fileName)
                        lblProgress.Refresh()
                        Application.DoEvents()

                        ParseHTMFile(filePath)

                        If Not RecordExists(conn, fundData("HeaderProofValue")) Then
                            InsertToDatabase(conn)
                            successCount += 1
                        Else
                            errors.AppendLine(String.Format("{0} - כבר קיים במסד הנתונים", fileName))
                            errorCount += 1
                        End If

                    Catch ex As Exception
                        errorCount += 1
                        errors.AppendLine(String.Format("{0} - {1}", Path.GetFileName(allFiles(i)), ex.Message))
                    End Try
                Next
            End Using

            Dim message As New StringBuilder()
            message.AppendLine("עיבוד הסתיים!")
            message.AppendLine(String.Format("הצלחות: {0}", successCount))
            message.AppendLine(String.Format("כשלונות/כפולים: {0}", errorCount))

            If errors.Length > 0 Then
                message.AppendLine()
                message.AppendLine("שגיאות:")
                message.AppendLine(errors.ToString())
            End If

            MessageBox.Show(message.ToString(), "סיכום עיבוד", MessageBoxButtons.OK, MessageBoxIcon.Information)

            lblStatus.Text = String.Format("עיבוד הסתיים - {0} הצלחות, {1} כשלונות", successCount, errorCount)
            lblStatus.ForeColor = If(errorCount = 0, Color.Green, Color.Orange)
            lblProgress.Text = ""

            BtnShowAllData_Click(Nothing, Nothing)

        Catch ex As Exception
            MessageBox.Show("שגיאה כללית בעיבוד: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "שגיאה בעיבוד קבצים"
            lblStatus.ForeColor = Color.Red
        Finally
            SetButtonsEnabled(True)
            lblProgress.Text = ""
        End Try
    End Sub

    Private Function RecordExists(conn As SqlConnection, headerProof As String) As Boolean
        Dim sql As String = "SELECT COUNT(*) FROM KUF_131FORM WHERE HeaderProofValue = @HeaderProofValue"
        Using cmd As New SqlCommand(sql, conn)
            cmd.Parameters.AddWithValue("@HeaderProofValue", headerProof)
            Return CInt(cmd.ExecuteScalar()) > 0
        End Using
    End Function

    Private Sub SetButtonsEnabled(enabled As Boolean)
        btnChooseFile.Enabled = enabled
        btnChooseAllFiles.Enabled = enabled
        btnTestConnection.Enabled = enabled
        btnShowData.Enabled = enabled
        btnInsertData.Enabled = enabled
        btnDeleteData.Enabled = enabled
        btnShowAllData.Enabled = enabled
    End Sub

    Private Sub BtnTestConnection_Click(sender As Object, e As EventArgs) Handles btnTestConnection.Click
        Try
            Using conn As New SqlConnection(connString)
                conn.Open()
                lblStatus.Text = "חיבור למסד נתונים הצליח!"
                lblStatus.ForeColor = Color.Green
                MessageBox.Show("חיבור למסד נתונים הצליח!", "הצלחה", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End Using
        Catch ex As Exception
            lblStatus.Text = "שגיאה בחיבור למסד נתונים"
            lblStatus.ForeColor = Color.Red
            MessageBox.Show("שגיאה בחיבור: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnShowData_Click(sender As Object, e As EventArgs) Handles btnShowData.Click
        If String.IsNullOrEmpty(currentFilePath) Then
            MessageBox.Show("אנא בחר קובץ תחילה", "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            ParseHTMFile(currentFilePath)
            DisplayParsedData()
            lblStatus.Text = "נתונים הוצגו בהצלחה"
            lblStatus.ForeColor = Color.Green
        Catch ex As Exception
            MessageBox.Show("שגיאה בהצגת נתונים: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblStatus.Text = "שגיאה בהצגת נתונים"
            lblStatus.ForeColor = Color.Red
        End Try
    End Sub

    Private Sub ParseHTMFile(filePath As String)
        fundData.Clear()
        Dim content As String = File.ReadAllText(filePath, Encoding.GetEncoding("windows-1255"))

        ' Header Information
        fundData("ShemYeshutIvrit") = ExtractValue(content, "ShemYeshutIvrit")
        fundData("ShemYeshutLoazit") = ExtractValue(content, "ShemYeshutLoazit")
        fundData("HeaderMisparBaRasham") = ExtractValue(content, "HeaderMisparBaRasham")
        fundData("HeaderEntityID") = ExtractValue(content, "MezahehHotem")
        fundData("KodSugYeshut") = ExtractValue(content, "KodSugYeshut")
        fundData("HeaderFormID") = ExtractValue(content, "MezahehTofes")
        fundData("MisparTofes") = ExtractValue(content, "MisparTofes")
        fundData("HeaderProofValue") = ExtractSpan(content, "HeaderProofValue")
        fundData("ShaaShidur") = ExtractValue(content, "ShaaShidur")
        fundData("HeaderSendDate") = ExtractValue(content, "TaarichErua")
        fundData("IssueDate") = ExtractValue(content, "TaarichErua")

        ' Header Address
        fundData("HeaderRehov") = ExtractValue(content, "HeaderRehov")
        fundData("HeaderMisparBait") = ExtractValue(content, "HeaderMisparBait")
        fundData("HeaderYeshuv") = ExtractValue(content, "HeaderYeshuv")
        fundData("HeaderMikud") = ExtractValue(content, "HeaderMikud")
        fundData("HeaderTelephone1") = ExtractValue(content, "HeaderTelephone1")
        fundData("HeaderTelephone2") = ExtractValue(content, "HeaderTelephone2")
        fundData("HeaderFax1") = ExtractValue(content, "HeaderFax1")
        fundData("HeaderDoarElectroniMedaveach") = ExtractValue(content, "HeaderDoarElectroniMedaveach")
        fundData("CompanyUrl") = ExtractValue(content, "CompanyUrl")

        ' Footer Information
        fundData("FooterShemMedaveach") = ExtractValue(content, "FooterShemMedaveach")
        fundData("TafkidBaTaagid") = ExtractValue(content, "TafkidBaTaagid")
        fundData("FooterShemHevra") = ExtractValue(content, "FooterShemHevra")
        fundData("Street") = ExtractValue(content, "Street")
        fundData("StreetNumber") = ExtractValue(content, "StreetNumber")
        fundData("City") = ExtractValue(content, "City")
        fundData("ZipCode") = ExtractValue(content, "ZipCode")
        fundData("Telephone") = ExtractValue(content, "Telephone")
        fundData("FooterFax1") = ExtractValue(content, "FooterFax1")
        fundData("FooterDoarElectroniMedaveach") = ExtractValue(content, "FooterDoarElectroniMedaveach")
        fundData("TaarichIdkunMivne") = ExtractValue(content, "TaarichIdkunMivne")
        fundData("ShemYeshutKodem") = ExtractValue(content, "ShemYeshutKodem")
        fundData("TextHofshi") = ExtractTextArea(content, "TextHofshi")

        ' Fund Details
        fundData("Hanadon") = ExtractValue(content, "Hanadon")
        fundData("Fund") = ExtractValue(content, "Fund")
        fundData("FundNumber") = ExtractFundNumber(content)
        fundData("FundEnglishName") = ExtractTextArea(content, "FundEnglishName")
        fundData("ShortHebrewName") = ExtractValue(content, "ShortHebrewName")
        fundData("ShortEnglishName") = ExtractValue(content, "ShortEnglishName")
        fundData("IDHebrewName") = ExtractValue(content, "IDHebrewName")
        fundData("IDEnglishName") = ExtractValue(content, "IDEnglishName")
        fundData("FundShortName") = ExtractTextArea(content, "FundShortName")
        fundData("TrackingFundToEtfCB") = ExtractCheckbox(content, "TrackingFundToEtfCB")
        fundData("ChangeManagerCB") = ExtractCheckbox(content, "ChangeManagerCB")
        fundData("TaarichErua") = ExtractValue(content, "TaarichErua")
        fundData("FundOfferedFromDate") = ExtractValue(content, "FundOfferedFromDate")
        fundData("FundOfferedToDate") = ExtractValue(content, "FundOfferedToDate")

        ' Attachments
        fundData("ProspectusAttachment") = ExtractFileName(content, "ProspectusAttachment")
        fundData("ProspectusAttachmentPath") = ExtractLocalPath(content, "ProspectusAttachment")
        fundData("FoundationAgreementAttachment") = ExtractFileName(content, "FoundationAgreementAttachment")
        fundData("FoundationAgreementPath") = ExtractLocalPath(content, "FoundationAgreementAttachment")

        ' Fund Structure
        fundData("TrusteeTable") = ExtractValue(content, "TrusteeTable681")
        fundData("OpenClosedTable") = ExtractValue(content, "FundTypeTable814")
        fundData("ExternalEmployedTypeTable") = ExtractValue(content, "ExternalEmployedTypeTable518")
        fundData("ExternalEmployedName") = ExtractTextArea(content, "ExternalEmployedName")
        fundData("IDTypeTable") = ExtractValue(content, "IDNumberTypeTable772")
        fundData("IDNumber") = ExtractValue(content, "IDNumber")
        fundData("ServeAsTable") = ExtractValue(content, "ManagerOrAdviserTable815")
        fundData("ServeAsForTable") = ExtractValue(content, "AlInvestmentPortfolioTable632")
        fundData("InvestmentPortfolioPart") = ExtractTextArea(content, "InvestmentPortfolioPartText")

        ' Manager Information
        fundData("NoManagerRadio") = ExtractRadio(content, "RBNoManager")
        fundData("ManagerDetailsRadio") = ExtractRadio(content, "RBManagerDetails")
        fundData("ManagerName") = ExtractTextArea(content, "ManagerName")
        fundData("IsLicensedManager") = ExtractValue(content, "IsOrIsNotTable10")
        fundData("LicenseNumber") = ExtractValue(content, "LicenseNumber")

        ' Fees
        fundData("ManageFee") = ExtractValue(content, "ManageFee")
        fundData("VariableFee") = ExtractValue(content, "VariableFee")
        fundData("TrusteeFee") = ExtractValue(content, "TrusteeFee")
        fundData("MonthsTable") = ExtractValue(content, "MonthsTable302")
        fundData("PaymentsPolicyTable") = ExtractValue(content, "PaymentsPolicyTable812")
        fundData("DistributionFeeTable") = ExtractValue(content, "DistributionFeeTable690")
        fundData("AdditionPercentage") = ExtractValue(content, "AdditionPercentage")
        fundData("LimitedUnlimtedPeriodTable") = ExtractValue(content, "LimitedUnlimtedPeriodTable813")
        fundData("PeriodEndDate") = ExtractValue(content, "PeriodEndDate")
        fundData("FinalAdditionPercentage") = ExtractValue(content, "FinalAdditionPercentage")
        fundData("CreationAndRedemptionFeeType") = ExtractValue(content, "ManagmentFeeTable1096")
        fundData("IsFeeExist") = ExtractValue(content, "YesNoTable12")

        ' Timing
        fundData("AppointedTimeSunday") = ExtractValue(content, "AppointedTimeSunday")
        fundData("AppointedTimeOtherDays") = ExtractValue(content, "AppointedTimeOtherDays")

        ' Fund Units
        fundData("RBWithoutRestriction") = ExtractRadio(content, "RBWithoutRestriction")
        fundData("RBWithRestriction") = ExtractRadio(content, "RBWithRestriction")
        fundData("MaxFundUnits") = ExtractValue(content, "MaxFundUnits")
        fundData("IsExistNumberOfMinimalUnits") = ExtractValue(content, "IsExistNumberOfMinimalUnits948Table")
        fundData("MinimalPurchaseUnits") = ExtractValue(content, "MinimalPurchaseUnits")
        fundData("IsExistNumberOfMaximalUnits") = ExtractValue(content, "IsExistNumberOfMinimalUnits948Table_1")
        fundData("MaximalPurchaseUnits") = ExtractValue(content, "MaximalPurchaseUnits")

        ' Tax and Classification
        fundData("TaxTypeTable") = ExtractValue(content, "TaxTypeTable742")
        fundData("PlaceClassificationTable") = ExtractValue(content, "PlaceClassificationTable867")
        fundData("PropertyTypeTable") = ExtractValue(content, "PropertyTypeTable901")
        fundData("AttributedAssetsTable") = ExtractValue(content, "AttributedAssetsTable816")
        fundData("OutherAttributedAssets") = ExtractTextArea(content, "OutherAttributedAssets")
        fundData("IndexEditorTable") = ExtractValue(content, "IndexEditorTable1101")
        fundData("IndexIdTypeTable") = ExtractValue(content, "IndexIdTypeTable1102")
        fundData("CountryTable") = ExtractValue(content, "CountryTable1103")
        fundData("FormOfCalculationTable") = ExtractValue(content, "FormOfCalculationTable883")
        fundData("Symbol") = ExtractTextArea(content, "Symbol")
        fundData("CurrencyTable") = ExtractValue(content, "CurrencyTable1104")
        fundData("AssetWeightPercentage") = ExtractValue(content, "AssetWeightPercentage")
        fundData("ReferenceAssetCode") = ExtractValue(content, "ReferenceAssetCode")
        fundData("InternetSite") = ExtractTextArea(content, "InternetSite")
        fundData("InternetSite1") = ExtractTextArea(content, "InternetSite1")
        fundData("TrackingFundBalanceTable") = ExtractValue(content, "TrackingFundBalanceTable1099")
        fundData("ReferenceAssetFreeText") = ExtractTextArea(content, "ReferenceAssetFreeText")

        ' Custodian
        fundData("CustodianName") = ExtractValue(content, "CreditRiskTable1130_1")
        fundData("CustodianOther") = ExtractTextArea(content, "OtherCustodian")
        fundData("CustodianLEI") = ExtractValue(content, "LEI")

        ' Credit Risks
        fundData("CreditRisks") = ExtractCreditRisks(content)

        ' Classification
        fundData("MainClassificationTable") = ExtractValue(content, "MainClassificationTable693")
        fundData("SubClassificationTable") = ExtractValue(content, "SubClassificationTable61")
        fundData("SecondaryClassification") = ExtractValue(content, "MainClassificationTable693_1")
        fundData("ExposureProfile") = ExtractValue(content, "ExposureProfile")
        fundData("EquityExposureTable") = ExtractValue(content, "EquityExposureTable701")
        fundData("ForeignCurrencyExposureTable") = ExtractValue(content, "ForeignCurrencyExposureTable708")

        ' Fund Characteristics
        fundData("CBUnrestrictedFund") = ExtractCheckbox(content, "Field90")
        fundData("CBLeveragedFund") = ExtractCheckbox(content, "Field92")
        fundData("CBTrackingFund") = ExtractCheckbox(content, "Field94")
        fundData("CBInvertedExposureFund") = ExtractCheckbox(content, "Field96")
        fundData("CBBankPortfolioTracking") = ExtractCheckbox(content, "Field146")
        fundData("TASEMembersTable") = ExtractValue(content, "TASEMembersTable691")
        fundData("CBFixedDatesFund") = ExtractCheckbox(content, "Field98")
        fundData("RBFixedDates") = ExtractRadio(content, "RBFixedDates")
        fundData("FirstOrLast") = ExtractValue(content, "FirstOrLast")
        fundData("OtherFixedDate") = ExtractTextArea(content, "Other")
        fundData("Period") = ExtractValue(content, "Period")
        fundData("OtherPeriod") = ExtractTextArea(content, "Other1")
        fundData("RBOther") = ExtractRadio(content, "RBOther")
        fundData("OtherText") = ExtractTextArea(content, "Text")
        fundData("DaysNumber") = ExtractValue(content, "DaysNumber")
        fundData("CBFundsDenominated") = ExtractCheckbox(content, "Field100")
        fundData("CBForeignInvestmentFund") = ExtractCheckbox(content, "102")
        fundData("CurrencyTypeTable") = ExtractValue(content, "CurrencyTypeTable709")
        fundData("CBTaxExemptionForForeignResidents") = ExtractCheckbox(content, "Field140")
        fundData("CBKosherFund") = ExtractCheckbox(content, "Field237")
        fundData("CBFundIntegratedFunds") = ExtractCheckbox(content, "Field239")
        fundData("InvestmentPolicy") = ExtractTextArea(content, "InvestmentPolicy")

        ' Performance Fee
        fundData("PerformanceFeeAfterChange") = ExtractValue(content, "PerformanceFeeAfterChange")
        fundData("RBDeductionHurdleRate") = ExtractRadio(content, "RBDeductionHurdleRate")
        fundData("RBCatchUp") = ExtractRadio(content, "RBCatchUp")
        fundData("RBWithoutDeductionHurdleRate") = ExtractRadio(content, "RBWithoutDeductionHurdleRate")
        fundData("RBNoHurdleRate") = ExtractRadio(content, "RBNoHurdleRate")
        fundData("RBFixedRate") = ExtractRadio(content, "RBFixedRate")
        fundData("FixedRate") = ExtractValue(content, "FixedRate")
        fundData("AnnualOrNotAnnual") = ExtractValue(content, "AnnualOrNotAnnual")
        fundData("RBInterest") = ExtractRadio(content, "RBInterest")
        fundData("Interest") = ExtractValue(content, "Interest")
        fundData("RBIndex") = ExtractRadio(content, "RBIndex")
        fundData("AttributedAssetsTablePF") = ExtractValue(content, "AttributedAssetsTable_1")
        fundData("CBCurrencyAdjacent") = ExtractCheckbox(content, "CBCurrencyAdjacent")
        fundData("CurrencyTypeTablePF") = ExtractValue(content, "CurrencyTypeTable902")
        fundData("OtherCurrencyText") = ExtractTextArea(content, "OtherCurrencyText")
        fundData("CBMaxPerformanceFee") = ExtractCheckbox(content, "CBMaxPerformanceFee")
        fundData("MaxPerformanceFeeRate") = ExtractValue(content, "MaxPerformanceFeeRate")
        fundData("RBResetDate") = ExtractRadio(content, "RBResetDate")
        fundData("ResetPeriod") = ExtractValue(content, "ResetPeriod")
        fundData("RBWithoutReset") = ExtractRadio(content, "RBWithoutReset")

        ' Market Maker
        fundData("MarketMakerName") = ExtractTextArea(content, "MarketMakerName")
        fundData("MarketMakerIDNumber") = ExtractValue(content, "MarketMakerID")
        fundData("MarketMakerRegistrarCorporationsNo") = ExtractValue(content, "MarketMakerRegistrarCorporationsNo")
        fundData("IsRelatedCompany") = ExtractValue(content, "YesNoTable12_1")

        ' Operators
        fundData("OperatorsTable") = ExtractValue(content, "OperatorsTable1034")
        fundData("OperatorsOther") = ExtractTextArea(content, "OperatorsOther")
        fundData("TimingOfPublication") = ExtractValue(content, "DateOfPublicationTable1035")

        ' Changes
        fundData("RBNoSignificantChanges") = ExtractRadio(content, "RBNoSignificantChanges")
        fundData("RBSignificantChanges") = ExtractRadio(content, "RBSignificantChanges")
        fundData("ProspectusPublishedDate") = ExtractValue(content, "ProspectusPublishedDate")
        fundData("MainProspectusDate") = ExtractValue(content, "MainProspectusDate")
        fundData("ProspectusChanges") = ExtractProspectusChanges(content)

        ' Generate SecurityNumber
        fundData("SecurityNumber") = GenerateSecurityNumber(fundData)
    End Sub

    Private Function ExtractValue(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("FieldAlias=""{0}""[^>]*>([^<]+)<", fieldAlias)
        Dim match As Match = Regex.Match(content, pattern)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractSpan(content As String, id As String) As String
        Dim pattern As String = String.Format("<span id=""{0}"">([^<]+)</span>", id)
        Dim match As Match = Regex.Match(content, pattern, RegexOptions.IgnoreCase)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractTextArea(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("FieldAlias=""{0}""[^>]*>([^<]+)</TEXTAREA>", fieldAlias)
        Dim match As Match = Regex.Match(content, pattern)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractCheckbox(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("id={0}[^>]+CHECKED[^>]*type=checkbox", fieldAlias)
        Return If(Regex.IsMatch(content, pattern, RegexOptions.IgnoreCase), "1", "0")
    End Function

    Private Function ExtractRadio(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("id={0}[^>]+CHECKED[^>]*type=radio", fieldAlias)
        Return If(Regex.IsMatch(content, pattern, RegexOptions.IgnoreCase), "1", "0")
    End Function

    Private Function ExtractFileName(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("FieldAlias=""{0}""[^>]*>(?:<[^>]+>)*([^<]+\.(?:pdf|htm|html))", fieldAlias)
        Dim match As Match = Regex.Match(content, pattern, RegexOptions.IgnoreCase)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractLocalPath(content As String, fieldAlias As String) As String
        Dim pattern As String = String.Format("FieldAlias=""{0}""[^>]+localPath=""([^""]+)""", fieldAlias)
        Dim match As Match = Regex.Match(content, pattern)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractFundNumber(content As String) As String
        Dim pattern As String = "מספר קרן:\s*(\d+)"
        Dim match As Match = Regex.Match(content, pattern)
        If match.Success Then
            Return match.Groups(1).Value.Trim()
        End If
        Return String.Empty
    End Function

    Private Function ExtractCreditRisks(content As String) As String
        Dim risks As New List(Of String)
        Dim pattern As String = "Row\d+Field233[^>]+FieldAlias=""CreditRiskTable2""[^>]*>([^<]+)<"
        Dim matches As MatchCollection = Regex.Matches(content, pattern)

        For Each match As Match In matches
            If match.Success Then
                risks.Add(match.Groups(1).Value.Trim())
            End If
        Next

        Return String.Join("; ", risks)
    End Function

    Private Function ExtractProspectusChanges(content As String) As String
        Dim changes As New StringBuilder()
        Dim pattern As String = "Row(\d+)Field119[^>]+FieldAlias=""ProspectusPageNumber""[^>]*>([^<]+)<.*?" &
                               "Row\1Field120[^>]+FieldAlias=""ProspectusChangeNature""[^>]*>([^<]+)<.*?" &
                               "Row\1Field121[^>]+FieldAlias=""ProspectusChangeDate""[^>]*>([^<]+)<.*?" &
                               "Row\1Field122[^>]+FieldAlias=""ProspectusChangeProofNumber""[^>]*>([^<]+)<"

        Dim matches As MatchCollection = Regex.Matches(content, pattern, RegexOptions.Singleline)

        For Each match As Match In matches
            If match.Success Then
                changes.AppendLine(String.Format("עמוד: {0}, שינוי: {1}, תאריך: {2}, אסמכתא: {3}",
                                 match.Groups(2).Value.Trim(), match.Groups(3).Value.Trim(),
                                 match.Groups(4).Value.Trim(), match.Groups(5).Value.Trim()))
            End If
        Next

        Return changes.ToString()
    End Function

    Private Function GenerateSecurityNumber(data As Dictionary(Of String, String)) As String
        Dim fundNum As String = If(data.ContainsKey("FundNumber"), data("FundNumber"), "")
        Dim proof As String = If(data.ContainsKey("HeaderProofValue"), data("HeaderProofValue"), "")
        Return String.Format("{0}", fundNum)
    End Function

    Private Sub DisplayParsedData()
        dt = New DataTable()
        dt.Columns.Add("שדה", GetType(String))
        dt.Columns.Add("ערך", GetType(String))

        For Each kvp In fundData
            dt.Rows.Add(kvp.Key, kvp.Value)
        Next

        dgvData.DataSource = dt
    End Sub

    Private Sub BtnInsertData_Click(sender As Object, e As EventArgs) Handles btnInsertData.Click
        If fundData.Count = 0 AndAlso allFiles.Count = 0 Then
            MessageBox.Show("אנא הצג נתונים תחילה או בחר כל הקבצים", "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        If allFiles.Count > 0 Then
            ProcessAllFiles()
            Return
        End If

        Try
            Using conn As New SqlConnection(connString)
                conn.Open()

                If RecordExists(conn, fundData("HeaderProofValue")) Then
                    Dim result As DialogResult = MessageBox.Show(
                        "רשומה עם אסמכתא זו כבר קיימת במסד הנתונים. להחליף?",
                        "רשומה קיימת",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question)

                    If result = DialogResult.No Then Return

                    Dim sqlDelete As String = "DELETE FROM KUF_131FORM WHERE HeaderProofValue = @HeaderProofValue"
                    Using cmdDel As New SqlCommand(sqlDelete, conn)
                        cmdDel.Parameters.AddWithValue("@HeaderProofValue", fundData("HeaderProofValue"))
                        cmdDel.ExecuteNonQuery()
                    End Using
                End If

                InsertToDatabase(conn)
            End Using

            lblStatus.Text = "נתונים הוכנסו בהצלחה"
            lblStatus.ForeColor = Color.Green
            MessageBox.Show("נתונים הוכנסו בהצלחה", "הצלחה", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            lblStatus.Text = "שגיאה בהכנסת נתונים"
            lblStatus.ForeColor = Color.Red
            MessageBox.Show("שגיאה בהכנסת נתונים: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub InsertToDatabase(conn As SqlConnection)
        Dim sql As String = "INSERT INTO KUF_131FORM (" &
            "SecurityNumber, HeaderProofValue, IssueDate, ShemYeshutIvrit, ShemYeshutLoazit, " &
            "HeaderMisparBaRasham, HeaderEntityID, KodSugYeshut, HeaderFormID, ShaaShidur, " &
            "HeaderSendDate, HeaderRehov, HeaderMisparBait, HeaderYeshuv, HeaderMikud, " &
            "HeaderTelephone1, HeaderTelephone2, HeaderFax1, HeaderDoarElectroniMedaveach, CompanyUrl, " &
            "FooterShemMedaveach, TafkidBaTaagid, FooterShemHevra, Street, StreetNumber, " &
            "City, ZipCode, Telephone, FooterFax1, FooterDoarElectroniMedaveach, " &
            "TaarichIdkunMivne, ShemYeshutKodem, TextHofshi, Hanadon, Fund, " &
            "FundNumber, FundEnglishName, ShortHebrewName, ShortEnglishName, IDHebrewName, " &
            "IDEnglishName, FundShortName, TrackingFundToEtfCB, ChangeManagerCB, TaarichErua, " &
            "FundOfferedFromDate, FundOfferedToDate, ProspectusAttachment, ProspectusAttachmentPath, " &
            "FoundationAgreementAttachment, FoundationAgreementPath, TrusteeTable, OpenClosedTable, " &
            "ExternalEmployedTypeTable, ExternalEmployedName, IDTypeTable, IDNumber, ServeAsTable, " &
            "ServeAsForTable, InvestmentPortfolioPart, NoManagerRadio, ManagerDetailsRadio, ManagerName, " &
            "IsLicensedManager, LicenseNumber, ManageFee, VariableFee, TrusteeFee, " &
            "MonthsTable, PaymentsPolicyTable, DistributionFeeTable, AdditionPercentage, " &
            "LimitedUnlimtedPeriodTable, PeriodEndDate, FinalAdditionPercentage, CreationAndRedemptionFeeType, " &
            "IsFeeExist, AppointedTimeSunday, AppointedTimeOtherDays, RBWithoutRestriction, RBWithRestriction, " &
            "MaxFundUnits, IsExistNumberOfMinimalUnits, MinimalPurchaseUnits, IsExistNumberOfMaximalUnits, " &
            "MaximalPurchaseUnits, TaxTypeTable, PlaceClassificationTable, PropertyTypeTable, " &
            "AttributedAssetsTable, OutherAttributedAssets, IndexEditorTable, IndexIdTypeTable, CountryTable, " &
            "FormOfCalculationTable, Symbol, CurrencyTable, AssetWeightPercentage, ReferenceAssetCode, " &
            "InternetSite, InternetSite1, TrackingFundBalanceTable, ReferenceAssetFreeText, " &
            "CustodianName, CustodianOther, CustodianLEI, CreditRisks, MainClassificationTable, " &
            "SubClassificationTable, SecondaryClassification, ExposureProfile, EquityExposureTable, " &
            "ForeignCurrencyExposureTable, CBUnrestrictedFund, CBLeveragedFund, CBTrackingFund, " &
            "CBInvertedExposureFund, CBBankPortfolioTracking, TASEMembersTable, CBFixedDatesFund, " &
            "RBFixedDates, FirstOrLast, OtherFixedDate, Period, OtherPeriod, " &
            "RBOther, OtherText, DaysNumber, CBFundsDenominated, CBForeignInvestmentFund, " &
            "CurrencyTypeTable, CBTaxExemptionForForeignResidents, CBKosherFund, CBFundIntegratedFunds, " &
            "InvestmentPolicy, PerformanceFeeAfterChange, RBDeductionHurdleRate, RBCatchUp, " &
            "RBWithoutDeductionHurdleRate, RBNoHurdleRate, RBFixedRate, FixedRate, AnnualOrNotAnnual, " &
            "RBInterest, Interest, RBIndex, AttributedAssetsTablePF, CBCurrencyAdjacent, " &
            "CurrencyTypeTablePF, OtherCurrencyText, CBMaxPerformanceFee, MaxPerformanceFeeRate, " &
            "RBResetDate, ResetPeriod, RBWithoutReset, MarketMakerName, MarketMakerIDNumber, " &
            "MarketMakerRegistrarCorporationsNo, IsRelatedCompany, OperatorsTable, OperatorsOther, " &
            "TimingOfPublication, RBNoSignificantChanges, RBSignificantChanges, ProspectusPublishedDate, " &
            "MainProspectusDate, ProspectusChanges, CreatedDate, ModifiedDate" &
            ") VALUES (" &
            "@SecurityNumber, @HeaderProofValue, @IssueDate, @ShemYeshutIvrit, @ShemYeshutLoazit, " &
            "@HeaderMisparBaRasham, @HeaderEntityID, @KodSugYeshut, @HeaderFormID, @ShaaShidur, " &
            "@HeaderSendDate, @HeaderRehov, @HeaderMisparBait, @HeaderYeshuv, @HeaderMikud, " &
            "@HeaderTelephone1, @HeaderTelephone2, @HeaderFax1, @HeaderDoarElectroniMedaveach, @CompanyUrl, " &
            "@FooterShemMedaveach, @TafkidBaTaagid, @FooterShemHevra, @Street, @StreetNumber, " &
            "@City, @ZipCode, @Telephone, @FooterFax1, @FooterDoarElectroniMedaveach, " &
            "@TaarichIdkunMivne, @ShemYeshutKodem, @TextHofshi, @Hanadon, @Fund, " &
            "@FundNumber, @FundEnglishName, @ShortHebrewName, @ShortEnglishName, @IDHebrewName, " &
            "@IDEnglishName, @FundShortName, @TrackingFundToEtfCB, @ChangeManagerCB, @TaarichErua, " &
            "@FundOfferedFromDate, @FundOfferedToDate, @ProspectusAttachment, @ProspectusAttachmentPath, " &
            "@FoundationAgreementAttachment, @FoundationAgreementPath, @TrusteeTable, @OpenClosedTable, " &
            "@ExternalEmployedTypeTable, @ExternalEmployedName, @IDTypeTable, @IDNumber, @ServeAsTable, " &
            "@ServeAsForTable, @InvestmentPortfolioPart, @NoManagerRadio, @ManagerDetailsRadio, @ManagerName, " &
            "@IsLicensedManager, @LicenseNumber, @ManageFee, @VariableFee, @TrusteeFee, " &
            "@MonthsTable, @PaymentsPolicyTable, @DistributionFeeTable, @AdditionPercentage, " &
            "@LimitedUnlimtedPeriodTable, @PeriodEndDate, @FinalAdditionPercentage, @CreationAndRedemptionFeeType, " &
            "@IsFeeExist, @AppointedTimeSunday, @AppointedTimeOtherDays, @RBWithoutRestriction, @RBWithRestriction, " &
            "@MaxFundUnits, @IsExistNumberOfMinimalUnits, @MinimalPurchaseUnits, @IsExistNumberOfMaximalUnits, " &
            "@MaximalPurchaseUnits, @TaxTypeTable, @PlaceClassificationTable, @PropertyTypeTable, " &
            "@AttributedAssetsTable, @OutherAttributedAssets, @IndexEditorTable, @IndexIdTypeTable, @CountryTable, " &
            "@FormOfCalculationTable, @Symbol, @CurrencyTable, @AssetWeightPercentage, @ReferenceAssetCode, " &
            "@InternetSite, @InternetSite1, @TrackingFundBalanceTable, @ReferenceAssetFreeText, " &
            "@CustodianName, @CustodianOther, @CustodianLEI, @CreditRisks, @MainClassificationTable, " &
            "@SubClassificationTable, @SecondaryClassification, @ExposureProfile, @EquityExposureTable, " &
            "@ForeignCurrencyExposureTable, @CBUnrestrictedFund, @CBLeveragedFund, @CBTrackingFund, " &
            "@CBInvertedExposureFund, @CBBankPortfolioTracking, @TASEMembersTable, @CBFixedDatesFund, " &
            "@RBFixedDates, @FirstOrLast, @OtherFixedDate, @Period, @OtherPeriod, " &
            "@RBOther, @OtherText, @DaysNumber, @CBFundsDenominated, @CBForeignInvestmentFund, " &
            "@CurrencyTypeTable, @CBTaxExemptionForForeignResidents, @CBKosherFund, @CBFundIntegratedFunds, " &
            "@InvestmentPolicy, @PerformanceFeeAfterChange, @RBDeductionHurdleRate, @RBCatchUp, " &
            "@RBWithoutDeductionHurdleRate, @RBNoHurdleRate, @RBFixedRate, @FixedRate, @AnnualOrNotAnnual, " &
            "@RBInterest, @Interest, @RBIndex, @AttributedAssetsTablePF, @CBCurrencyAdjacent, " &
            "@CurrencyTypeTablePF, @OtherCurrencyText, @CBMaxPerformanceFee, @MaxPerformanceFeeRate, " &
            "@RBResetDate, @ResetPeriod, @RBWithoutReset, @MarketMakerName, @MarketMakerIDNumber, " &
            "@MarketMakerRegistrarCorporationsNo, @IsRelatedCompany, @OperatorsTable, @OperatorsOther, " &
            "@TimingOfPublication, @RBNoSignificantChanges, @RBSignificantChanges, @ProspectusPublishedDate, " &
            "@MainProspectusDate, @ProspectusChanges, GETDATE(), GETDATE())"

        Using cmd As New SqlCommand(sql, conn)
            AddParameter(cmd, "@SecurityNumber", "SecurityNumber")
            AddParameter(cmd, "@HeaderProofValue", "HeaderProofValue")
            AddDateParameter(cmd, "@IssueDate", "IssueDate")
            AddParameter(cmd, "@ShemYeshutIvrit", "ShemYeshutIvrit")
            AddParameter(cmd, "@ShemYeshutLoazit", "ShemYeshutLoazit")
            AddParameter(cmd, "@HeaderMisparBaRasham", "HeaderMisparBaRasham")
            AddParameter(cmd, "@HeaderEntityID", "HeaderEntityID")
            AddParameter(cmd, "@KodSugYeshut", "KodSugYeshut")
            AddParameter(cmd, "@HeaderFormID", "HeaderFormID")
            AddParameter(cmd, "@ShaaShidur", "ShaaShidur")
            AddParameter(cmd, "@HeaderSendDate", "HeaderSendDate")
            AddParameter(cmd, "@HeaderRehov", "HeaderRehov")
            AddParameter(cmd, "@HeaderMisparBait", "HeaderMisparBait")
            AddParameter(cmd, "@HeaderYeshuv", "HeaderYeshuv")
            AddParameter(cmd, "@HeaderMikud", "HeaderMikud")
            AddParameter(cmd, "@HeaderTelephone1", "HeaderTelephone1")
            AddParameter(cmd, "@HeaderTelephone2", "HeaderTelephone2")
            AddParameter(cmd, "@HeaderFax1", "HeaderFax1")
            AddParameter(cmd, "@HeaderDoarElectroniMedaveach", "HeaderDoarElectroniMedaveach")
            AddParameter(cmd, "@CompanyUrl", "CompanyUrl")
            AddParameter(cmd, "@FooterShemMedaveach", "FooterShemMedaveach")
            AddParameter(cmd, "@TafkidBaTaagid", "TafkidBaTaagid")
            AddParameter(cmd, "@FooterShemHevra", "FooterShemHevra")
            AddParameter(cmd, "@Street", "Street")
            AddParameter(cmd, "@StreetNumber", "StreetNumber")
            AddParameter(cmd, "@City", "City")
            AddParameter(cmd, "@ZipCode", "ZipCode")
            AddParameter(cmd, "@Telephone", "Telephone")
            AddParameter(cmd, "@FooterFax1", "FooterFax1")
            AddParameter(cmd, "@FooterDoarElectroniMedaveach", "FooterDoarElectroniMedaveach")
            AddDateParameter(cmd, "@TaarichIdkunMivne", "TaarichIdkunMivne")
            AddParameter(cmd, "@ShemYeshutKodem", "ShemYeshutKodem")
            AddParameter(cmd, "@TextHofshi", "TextHofshi")
            AddParameter(cmd, "@Hanadon", "Hanadon")
            AddParameter(cmd, "@Fund", "Fund")
            AddParameter(cmd, "@FundNumber", "FundNumber")
            AddParameter(cmd, "@FundEnglishName", "FundEnglishName")
            AddParameter(cmd, "@ShortHebrewName", "ShortHebrewName")
            AddParameter(cmd, "@ShortEnglishName", "ShortEnglishName")
            AddParameter(cmd, "@IDHebrewName", "IDHebrewName")
            AddParameter(cmd, "@IDEnglishName", "IDEnglishName")
            AddParameter(cmd, "@FundShortName", "FundShortName")
            AddBitParameter(cmd, "@TrackingFundToEtfCB", "TrackingFundToEtfCB")
            AddBitParameter(cmd, "@ChangeManagerCB", "ChangeManagerCB")
            AddDateParameter(cmd, "@TaarichErua", "TaarichErua")
            AddDateParameter(cmd, "@FundOfferedFromDate", "FundOfferedFromDate")
            AddDateParameter(cmd, "@FundOfferedToDate", "FundOfferedToDate")
            AddParameter(cmd, "@ProspectusAttachment", "ProspectusAttachment")
            AddParameter(cmd, "@ProspectusAttachmentPath", "ProspectusAttachmentPath")
            AddParameter(cmd, "@FoundationAgreementAttachment", "FoundationAgreementAttachment")
            AddParameter(cmd, "@FoundationAgreementPath", "FoundationAgreementPath")
            AddParameter(cmd, "@TrusteeTable", "TrusteeTable")
            AddParameter(cmd, "@OpenClosedTable", "OpenClosedTable")
            AddParameter(cmd, "@ExternalEmployedTypeTable", "ExternalEmployedTypeTable")
            AddParameter(cmd, "@ExternalEmployedName", "ExternalEmployedName")
            AddParameter(cmd, "@IDTypeTable", "IDTypeTable")
            AddParameter(cmd, "@IDNumber", "IDNumber")
            AddParameter(cmd, "@ServeAsTable", "ServeAsTable")
            AddParameter(cmd, "@ServeAsForTable", "ServeAsForTable")
            AddParameter(cmd, "@InvestmentPortfolioPart", "InvestmentPortfolioPart")
            AddBitParameter(cmd, "@NoManagerRadio", "NoManagerRadio")
            AddBitParameter(cmd, "@ManagerDetailsRadio", "ManagerDetailsRadio")
            AddParameter(cmd, "@ManagerName", "ManagerName")
            AddParameter(cmd, "@IsLicensedManager", "IsLicensedManager")
            AddParameter(cmd, "@LicenseNumber", "LicenseNumber")
            AddDecimalParameter(cmd, "@ManageFee", "ManageFee")
            AddDecimalParameter(cmd, "@VariableFee", "VariableFee")
            AddDecimalParameter(cmd, "@TrusteeFee", "TrusteeFee")
            AddParameter(cmd, "@MonthsTable", "MonthsTable")
            AddParameter(cmd, "@PaymentsPolicyTable", "PaymentsPolicyTable")
            AddParameter(cmd, "@DistributionFeeTable", "DistributionFeeTable")
            AddDecimalParameter(cmd, "@AdditionPercentage", "AdditionPercentage")
            AddParameter(cmd, "@LimitedUnlimtedPeriodTable", "LimitedUnlimtedPeriodTable")
            AddDateParameter(cmd, "@PeriodEndDate", "PeriodEndDate")
            AddDecimalParameter(cmd, "@FinalAdditionPercentage", "FinalAdditionPercentage")
            AddParameter(cmd, "@CreationAndRedemptionFeeType", "CreationAndRedemptionFeeType")
            AddParameter(cmd, "@IsFeeExist", "IsFeeExist")
            AddParameter(cmd, "@AppointedTimeSunday", "AppointedTimeSunday")
            AddParameter(cmd, "@AppointedTimeOtherDays", "AppointedTimeOtherDays")
            AddBitParameter(cmd, "@RBWithoutRestriction", "RBWithoutRestriction")
            AddBitParameter(cmd, "@RBWithRestriction", "RBWithRestriction")
            AddInt64Parameter(cmd, "@MaxFundUnits", "MaxFundUnits")
            AddParameter(cmd, "@IsExistNumberOfMinimalUnits", "IsExistNumberOfMinimalUnits")
            AddIntParameter(cmd, "@MinimalPurchaseUnits", "MinimalPurchaseUnits")
            AddParameter(cmd, "@IsExistNumberOfMaximalUnits", "IsExistNumberOfMaximalUnits")
            AddIntParameter(cmd, "@MaximalPurchaseUnits", "MaximalPurchaseUnits")
            AddParameter(cmd, "@TaxTypeTable", "TaxTypeTable")
            AddParameter(cmd, "@PlaceClassificationTable", "PlaceClassificationTable")
            AddParameter(cmd, "@PropertyTypeTable", "PropertyTypeTable")
            AddParameter(cmd, "@AttributedAssetsTable", "AttributedAssetsTable")
            AddParameter(cmd, "@OutherAttributedAssets", "OutherAttributedAssets")
            AddParameter(cmd, "@IndexEditorTable", "IndexEditorTable")
            AddParameter(cmd, "@IndexIdTypeTable", "IndexIdTypeTable")
            AddParameter(cmd, "@CountryTable", "CountryTable")
            AddParameter(cmd, "@FormOfCalculationTable", "FormOfCalculationTable")
            AddParameter(cmd, "@Symbol", "Symbol")
            AddParameter(cmd, "@CurrencyTable", "CurrencyTable")
            AddDecimalParameter(cmd, "@AssetWeightPercentage", "AssetWeightPercentage")
            AddParameter(cmd, "@ReferenceAssetCode", "ReferenceAssetCode")
            AddParameter(cmd, "@InternetSite", "InternetSite")
            AddParameter(cmd, "@InternetSite1", "InternetSite1")
            AddParameter(cmd, "@TrackingFundBalanceTable", "TrackingFundBalanceTable")
            AddParameter(cmd, "@ReferenceAssetFreeText", "ReferenceAssetFreeText")
            AddParameter(cmd, "@CustodianName", "CustodianName")
            AddParameter(cmd, "@CustodianOther", "CustodianOther")
            AddParameter(cmd, "@CustodianLEI", "CustodianLEI")
            AddParameter(cmd, "@CreditRisks", "CreditRisks")
            AddParameter(cmd, "@MainClassificationTable", "MainClassificationTable")
            AddParameter(cmd, "@SubClassificationTable", "SubClassificationTable")
            AddParameter(cmd, "@SecondaryClassification", "SecondaryClassification")
            AddParameter(cmd, "@ExposureProfile", "ExposureProfile")
            AddParameter(cmd, "@EquityExposureTable", "EquityExposureTable")
            AddParameter(cmd, "@ForeignCurrencyExposureTable", "ForeignCurrencyExposureTable")
            AddBitParameter(cmd, "@CBUnrestrictedFund", "CBUnrestrictedFund")
            AddBitParameter(cmd, "@CBLeveragedFund", "CBLeveragedFund")
            AddBitParameter(cmd, "@CBTrackingFund", "CBTrackingFund")
            AddBitParameter(cmd, "@CBInvertedExposureFund", "CBInvertedExposureFund")
            AddBitParameter(cmd, "@CBBankPortfolioTracking", "CBBankPortfolioTracking")
            AddParameter(cmd, "@TASEMembersTable", "TASEMembersTable")
            AddBitParameter(cmd, "@CBFixedDatesFund", "CBFixedDatesFund")
            AddBitParameter(cmd, "@RBFixedDates", "RBFixedDates")
            AddParameter(cmd, "@FirstOrLast", "FirstOrLast")
            AddParameter(cmd, "@OtherFixedDate", "OtherFixedDate")
            AddParameter(cmd, "@Period", "Period")
            AddParameter(cmd, "@OtherPeriod", "OtherPeriod")
            AddBitParameter(cmd, "@RBOther", "RBOther")
            AddParameter(cmd, "@OtherText", "OtherText")
            AddIntParameter(cmd, "@DaysNumber", "DaysNumber")
            AddBitParameter(cmd, "@CBFundsDenominated", "CBFundsDenominated")
            AddBitParameter(cmd, "@CBForeignInvestmentFund", "CBForeignInvestmentFund")
            AddParameter(cmd, "@CurrencyTypeTable", "CurrencyTypeTable")
            AddBitParameter(cmd, "@CBTaxExemptionForForeignResidents", "CBTaxExemptionForForeignResidents")
            AddBitParameter(cmd, "@CBKosherFund", "CBKosherFund")
            AddBitParameter(cmd, "@CBFundIntegratedFunds", "CBFundIntegratedFunds")
            AddParameter(cmd, "@InvestmentPolicy", "InvestmentPolicy")
            AddDecimalParameter(cmd, "@PerformanceFeeAfterChange", "PerformanceFeeAfterChange")
            AddBitParameter(cmd, "@RBDeductionHurdleRate", "RBDeductionHurdleRate")
            AddBitParameter(cmd, "@RBCatchUp", "RBCatchUp")
            AddBitParameter(cmd, "@RBWithoutDeductionHurdleRate", "RBWithoutDeductionHurdleRate")
            AddBitParameter(cmd, "@RBNoHurdleRate", "RBNoHurdleRate")
            AddBitParameter(cmd, "@RBFixedRate", "RBFixedRate")
            AddDecimalParameter(cmd, "@FixedRate", "FixedRate")
            AddParameter(cmd, "@AnnualOrNotAnnual", "AnnualOrNotAnnual")
            AddBitParameter(cmd, "@RBInterest", "RBInterest")
            AddParameter(cmd, "@Interest", "Interest")
            AddBitParameter(cmd, "@RBIndex", "RBIndex")
            AddParameter(cmd, "@AttributedAssetsTablePF", "AttributedAssetsTablePF")
            AddBitParameter(cmd, "@CBCurrencyAdjacent", "CBCurrencyAdjacent")
            AddParameter(cmd, "@CurrencyTypeTablePF", "CurrencyTypeTablePF")
            AddParameter(cmd, "@OtherCurrencyText", "OtherCurrencyText")
            AddBitParameter(cmd, "@CBMaxPerformanceFee", "CBMaxPerformanceFee")
            AddDecimalParameter(cmd, "@MaxPerformanceFeeRate", "MaxPerformanceFeeRate")
            AddBitParameter(cmd, "@RBResetDate", "RBResetDate")
            AddParameter(cmd, "@ResetPeriod", "ResetPeriod")
            AddBitParameter(cmd, "@RBWithoutReset", "RBWithoutReset")
            AddParameter(cmd, "@MarketMakerName", "MarketMakerName")
            AddParameter(cmd, "@MarketMakerIDNumber", "MarketMakerIDNumber")
            AddParameter(cmd, "@MarketMakerRegistrarCorporationsNo", "MarketMakerRegistrarCorporationsNo")
            AddParameter(cmd, "@IsRelatedCompany", "IsRelatedCompany")
            AddParameter(cmd, "@OperatorsTable", "OperatorsTable")
            AddParameter(cmd, "@OperatorsOther", "OperatorsOther")
            AddParameter(cmd, "@TimingOfPublication", "TimingOfPublication")
            AddBitParameter(cmd, "@RBNoSignificantChanges", "RBNoSignificantChanges")
            AddBitParameter(cmd, "@RBSignificantChanges", "RBSignificantChanges")
            AddDateParameter(cmd, "@ProspectusPublishedDate", "ProspectusPublishedDate")
            AddDateParameter(cmd, "@MainProspectusDate", "MainProspectusDate")
            AddParameter(cmd, "@ProspectusChanges", "ProspectusChanges")

            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub AddParameter(cmd As SqlCommand, paramName As String, dataKey As String)
        cmd.Parameters.AddWithValue(paramName, GetValueOrDBNull(dataKey))
    End Sub

    Private Sub AddBitParameter(cmd As SqlCommand, paramName As String, dataKey As String)
        Dim value As Object = GetValueOrDBNull(dataKey)
        If value Is DBNull.Value Then
            cmd.Parameters.AddWithValue(paramName, DBNull.Value)
        Else
            cmd.Parameters.AddWithValue(paramName, If(value.ToString() = "1", 1, 0))
        End If
    End Sub

    Private Sub AddIntParameter(cmd As SqlCommand, paramName As String, dataKey As String)
        Dim value As Object = GetValueOrDBNull(dataKey)
        If value Is DBNull.Value OrElse Not IsNumeric(value) Then
            cmd.Parameters.AddWithValue(paramName, DBNull.Value)
        Else
            cmd.Parameters.AddWithValue(paramName, CInt(value))
        End If
    End Sub

    Private Sub AddInt64Parameter(cmd As SqlCommand, paramName As String, dataKey As String)
        Dim value As Object = GetValueOrDBNull(dataKey)
        If value Is DBNull.Value OrElse Not IsNumeric(value) Then
            cmd.Parameters.AddWithValue(paramName, DBNull.Value)
        Else
            cmd.Parameters.AddWithValue(paramName, CLng(value))
        End If
    End Sub

    Private Sub AddDecimalParameter(cmd As SqlCommand, paramName As String, dataKey As String)
        Dim value As Object = GetValueOrDBNull(dataKey)
        If value Is DBNull.Value OrElse Not IsNumeric(value) Then
            cmd.Parameters.AddWithValue(paramName, DBNull.Value)
        Else
            cmd.Parameters.AddWithValue(paramName, CDec(value))
        End If
    End Sub

    Private Sub AddDateParameter(cmd As SqlCommand, paramName As String, dataKey As String)
        Dim value As Object = GetValueOrDBNull(dataKey)
        Dim dateValue As Date
        If value Is DBNull.Value OrElse Not Date.TryParse(value.ToString(), dateValue) Then
            cmd.Parameters.AddWithValue(paramName, DBNull.Value)
        Else
            cmd.Parameters.AddWithValue(paramName, dateValue)
        End If
    End Sub

    Private Function GetValueOrDBNull(key As String) As Object
        If fundData.ContainsKey(key) AndAlso Not String.IsNullOrEmpty(fundData(key)) Then
            Return fundData(key)
        End If
        Return DBNull.Value
    End Function

    Private Sub BtnDeleteData_Click(sender As Object, e As EventArgs) Handles btnDeleteData.Click
        If dgvData.SelectedRows.Count = 0 Then
            MessageBox.Show("אנא בחר שורה למחיקה", "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim result As DialogResult = MessageBox.Show("האם אתה בטוח שברצונך למחוק את הרשומה?", "אישור מחיקה", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
        If result = DialogResult.No Then Return

        Try
            Dim headerProof As String = dgvData.SelectedRows(0).Cells("HeaderProofValue").Value.ToString()

            Using conn As New SqlConnection(connString)
                conn.Open()
                Dim sql As String = "DELETE FROM KUF_131FORM WHERE HeaderProofValue = @HeaderProofValue"
                Using cmd As New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@HeaderProofValue", headerProof)
                    cmd.ExecuteNonQuery()
                End Using
            End Using

            lblStatus.Text = "נתונים נמחקו בהצלחה"
            lblStatus.ForeColor = Color.Green
            MessageBox.Show("נתונים נמחקו בהצלחה", "הצלחה", MessageBoxButtons.OK, MessageBoxIcon.Information)
            BtnShowAllData_Click(sender, e)
        Catch ex As Exception
            lblStatus.Text = "שגיאה במחיקת נתונים"
            lblStatus.ForeColor = Color.Red
            MessageBox.Show("שגיאה במחיקת נתונים: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnShowAllData_Click(sender As Object, e As EventArgs) Handles btnShowAllData.Click
        Try
            Using conn As New SqlConnection(connString)
                conn.Open()
                Dim sql As String = "SELECT * FROM KUF_131FORM ORDER BY HeaderSendDate DESC"
                Using adapter As New SqlDataAdapter(sql, conn)
                    Dim dataTable As New DataTable()
                    adapter.Fill(dataTable)
                    dgvData.DataSource = dataTable
                End Using
            End Using

            lblStatus.Text = "כל הנתונים הוצגו בהצלחה"
            lblStatus.ForeColor = Color.Green
        Catch ex As Exception
            lblStatus.Text = "שגיאה בהצגת נתונים"
            lblStatus.ForeColor = Color.Red
            MessageBox.Show("שגיאה בהצגת נתונים: " & ex.Message, "שגיאה", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub DgvData_SelectionChanged(sender As Object, e As EventArgs) Handles dgvData.SelectionChanged
        If dgvData.SelectedRows.Count > 0 Then
            Dim sb As New StringBuilder()
            Dim row = dgvData.SelectedRows(0)

            For Each cell As DataGridViewCell In row.Cells
                sb.AppendLine(String.Format("{0}: {1}", dgvData.Columns(cell.ColumnIndex).HeaderText, If(cell.Value?.ToString(), "")))
            Next

            txtSelectedRow.Text = sb.ToString()
        End If
    End Sub

End Class
