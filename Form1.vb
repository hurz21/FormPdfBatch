'Imports System.Runtime.InteropServices
'Imports Microsoft.Office.Interop.Excel
Imports System.Data
'Imports Acrobat
'Imports Microsoft.Office.Interop
'Imports Microsoft.Office.Interop.Word

Imports System.Data.SqlClient
Imports System.Diagnostics.Eventing.Reader
Imports System.Drawing.Imaging
Imports System.IO
Imports System.Runtime.Serialization.Formatters
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Xml
Imports iText.Forms.Form.Element
Imports Microsoft.Office.Interop.Excel
Imports Microsoft.Office.Interop.Word
Imports Microsoft.VisualBasic.Logging
Imports Mono.Security.Protocol
Imports OfficeOpenXml
Public Class Form1
    Private grunddaten As List(Of PrimeKey)
    'Public wordVorlagen As New Microsoft.Office.Interop.Word.Application 'habe hier new ergänzt ????
    'Public docVorlagen As New Microsoft.Office.Interop.Word.Document
    Private immerUeberschreiben As Boolean
    Private nichtUeberschreibenAusserWennNeuer As Boolean
    Property dt As New Data.DataTable
    Private count As Integer = 0

    Public Shared inndir, outdir, vid, checkoutRoot As String
    Public Shared nichtUeberschreiben As Boolean = True
    Public Shared sw As IO.StreamWriter
    Public Shared swfehlt As IO.StreamWriter
    Public batchmode As Boolean = False
    Private icntREADONLYentfernt As Integer

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        'Me.WindowState = FormWindowState.Minimized
        'protokoll()
        ' stammdaten()
        ' fullpathdokumenteErzeugen()
        'PDFumwandeln()
        '  strassenabgleichIngradaProsoz()
        'DOCXumwandeln(2113, False)

        'macheStichprobe()
    End Sub
    Public Sub protokoll()
        With My.Application.Log.DefaultFileLogWriter
#If DEBUG Then
            .CustomLocation = "D:\probaug_Ausgabe\logs\" & ""
#Else
            .CustomLocation = "D:\probaug_Ausgabe\logs\" & ""
            .CustomLocation = "O:\UMWELT\B\Proumwelt_Migration\dokumente\test\Release\"
#End If

            .BaseFileName = "form2pdf" & "_" & Environment.UserName & "-" & Now.ToString("yyyy-MM-dd_HH_mm_ss")
            .AutoFlush = True
            .Append = False
        End With
        ' zeitStart = Now
        l("protokoll now: " & Now)
    End Sub
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Try
            PDFumwandeln()
        Catch ex As Exception
            Debug.Print("")
        End Try


    End Sub
    Private Shared Function RevSicherdokumentDatenHolen(sql As String) As System.Data.DataTable

        Dim dt As New System.Data.DataTable
        Try

            dt = getDT(sql)

            'l("nach getDT")
            Return dt
        Catch ex As Exception
            Return Nothing
        End Try
    End Function
    Private Shared Function PDFdokumentDatenHolen() As System.Data.DataTable
        Dim Sql As String
        Dim dt As New System.Data.DataTable
        Try
            Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  " and ( Vorhaben='pdf') order by ort desc "

            dt = getDT(Sql)

            'l("nach getDT")
            Return dt
        Catch ex As Exception
            Return Nothing
        End Try
    End Function
    Private Shared Function alleDokumentDatenHolen(sql As String) As System.Data.DataTable

        Dim dt As New System.Data.DataTable
        Try


            dt = getDT(sql)

            'l("nach getDT")
            Return dt
        Catch ex As Exception
            Return Nothing
        End Try
    End Function
    Private Shared Function alleDokumentDatenHolenohnemb() As System.Data.DataTable
        Dim Sql As String
        Dim dt As New System.Data.DataTable
        Try
            Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  "  and mb =0 " &
                  "  order by ort desc "

            dt = getDT(Sql)

            'l("nach getDT")
            Return dt
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

    Friend Shared Function getFileSize4Length(mySize As Double) As String
        Dim result As String = ""
        Try
            l(" MOD getFileSize4Length anfang")
            Select Case mySize
                Case 0 To 1023
                    Return mySize & " Bytes"
                Case 1024 To 1048575
                    Return Format(mySize / 1024, "###0.00") & " KB"
                Case 1048576 To 1043741824
                    Return Format(mySize / 1024 ^ 2, "###0.00") & " MB"
                Case Is > 1043741824
                    Return Format(mySize / 1024 ^ 3, "###0.00") & " GB"
            End Select
            Return "0 bytes"
            l(" MOD getFileSize4Length ende")

        Catch ex As Exception
            l("Fehler in getFileSize4Length: " & ex.ToString())
            Return result
        End Try
    End Function

    'Private Shared Function convertPDF(ByVal filename As String, outfilename As String) As Boolean
    '    'http://www.codeproject.com/Articles/37637/View-PDF-files-in-C-using-the-Xpdf-and-muPDF-libra
    '    Dim _pdfdoc = New PDFLibNet.PDFWrapper
    '    Dim pic As PictureBox = New PictureBox
    '    Dim backbuffer As Bitmap
    '    Try
    '        _pdfdoc.LoadPDF(filename)
    '        _pdfdoc.CurrentPage = 1
    '        pic.Width = 800
    '        pic.Height = 1024
    '        _pdfdoc.FitToWidth(pic.Handle)
    '        pic.Height = _pdfdoc.PageHeight
    '        _pdfdoc.RenderPage(pic.Handle)
    '        backbuffer = New Bitmap(_pdfdoc.PageWidth, _pdfdoc.PageHeight)
    '        Using g As Graphics = Graphics.FromImage(backbuffer)
    '            _pdfdoc.RenderPage(g.GetHdc)
    '            g.ReleaseHdc()
    '        End Using
    '        pic.Image = backbuffer
    '        'filename = getJPGfilename(filename, outdir, vid)
    '        _pdfdoc.ExportJpg(outfilename, 1, 1, 150, 5, -1)
    '        ' _pdfdoc.ExportText(filename, 1, 1, True, True)
    '        Return True
    '    Catch ex As Exception
    '        Return False
    '    Finally
    '        backbuffer.Dispose()
    '        backbuffer = Nothing
    '        pic.Dispose()
    '        pic = Nothing
    '        _pdfdoc.Dispose()
    '        _pdfdoc = Nothing
    '        GC.Collect()
    '        GC.WaitForFullGCComplete()
    '    End Try
    'End Function


    Private Shared Function getJPGfilename(filename As String, outdir As String, vid As String) As String
        Dim fi As New IO.FileInfo(filename)
        Dim outfile As String = outdir & vid & "\" & fi.Name.Replace(".pdf", ".jpg")
        fi = Nothing
        Return outfile
    End Function

    Private Sub DokExistsMain()
        Dim DT As System.Data.DataTable
        Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\dokuFehlt_" & Format(Now, "ddhhmmss") & ".txt"
        'logfile = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\thumbnailer.log"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)
        If vid = "fehler" Then End
        Dim Sql As String
        Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  "  order by ort desc "
        DT = alleDokumentDatenHolen(Sql)
        l("vor prüfung")
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        Dim ic As Integer = 0
        Dim eid As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim beschreibung As String
        Dim fullfilename As String
        Dim dbdatum As Date
        Dim eingang As Date
        Dim initial As String
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                '   l(vid & " " & CStr(ort) & " " & ic & " (" & DT.Rows.Count & ")")
                '   sw.WriteLine(vid & " " & CStr(ort) & " " & ic & " (" & DT.Rows.Count & ")")
                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If

                If istRevisionssicher Then
                    If CheckBox1.Checked Then
                        inputFileReadonlysetzen(inputfile)
                    End If
                Else
                    If inputFileReadonlyEntfernen(inputfile) Then
                        icntREADONLYentfernt += 1
                        l("icntREADONLYentfernt: " & inputfile)
                    End If

                End If
                Dim fo As New IO.FileInfo(inputfile)
                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                If fo.Exists Then
                    'l("exists")
                    'inputFileReadonlyEntfernen(Vorhabensmerkmal)
                    Continue For
                Else
                    ic += 1
                    l("dokument fehlt: " & ic.ToString & Environment.NewLine & " " &
                                     inputfile & Environment.NewLine &
                                     vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")")


                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                      inputfile & Environment.NewLine &
                      vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                      TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End If

            Catch ex As Exception
                l("fehler1: " & ex.ToString)
            End Try
        Next
        Debug.Print(icntREADONLYentfernt)
        Process.Start(logfile)
    End Sub
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        DokExistsMain()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        'DOCXumwandeln(2113, False)
    End Sub



    'Private Sub PDFSverarbeiten(outdir As String, vid As String, dt as System.Data.datatable)
    '    Dim ic As Integer = 0
    '    Dim PUsachgebiet As String = "", Verfahrensart As String = "", Vorhaben As String, batchfile As String
    '    Dim newsavemode As Boolean
    '    Dim dbdatum As Date
    '    Dim Vorhabensmerkmal, checkoutfile, bearbeiter As String
    '    Dim ort As String
    '    For Each drr As DataRow In dt.Rows
    '        Try
    '            ic += 1
    '            DbMetaDatenDokumentHolen(vid, PUsachgebiet, Verfahrensart, Vorhaben, newsavemode, ort, drr, dbdatum)
    '            l(vid & " " & ort.ToString & " " & ic & " (" & dt.Rows.Count & ")")
    '            TextBox1.Text = TextBox1.Text & vid & " " & ort.ToString & " " & ic & " (" & dt.Rows.Count & ")"
    '            If newsavemode Then
    '                Vorhabensmerkmal = GetInputfile(inndir, PUsachgebiet, CInt(ort))
    '            Else
    '                Vorhabensmerkmal = GetInputfile1(inndir, PUsachgebiet, Verfahrensart)
    '            End If
    '            bearbeiter = modPrep.GetOutfile(CInt(vid), outdir, CInt(ort), ".jpg")
    '            Dim fi As New IO.FileInfo(bearbeiter.Replace(Chr(34), ""))

    '            If fi.Exists Then
    '                l("exists")
    '                Continue For
    '            End If
    '            If Not IO.Directory.Exists(outdir & vid.ToString) Then
    '                IO.Directory.CreateDirectory(outdir & vid.ToString)
    '            End If

    '        Catch ex As Exception
    '            l("fehler1: " & ex.ToString)
    '        End Try
    '        Try
    '            convertPDF(Vorhabensmerkmal.Replace(Chr(34), ""), bearbeiter)
    '        Catch ex As Exception
    '            l("fehler2: " & ex.ToString)
    '        End Try
    '    Next
    'End Sub
    Private Sub PDFumwandeln()
        Dim DT As System.Data.DataTable

        l("PDFumwandeln ")
        'Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\PDFlog" & Format(Now, "ddhhmmss") & ".txt"

        Dim dateifehlt As String = "\\file-paradigma\paradigma\test\thumbnails\dateifehlt_pdf" & Environment.UserName & ".txt"
        swfehlt = New IO.StreamWriter(dateifehlt)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now)



        Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\PDFlog_" & Environment.UserName & ".txt"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)
        'outdir = "L:\cache\paradigma\thumbnails\"
        outdir = "\\file-paradigma\paradigma\test\thumbnails\"

        checkoutRoot = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\"
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()

        sw.WriteLine(vid)
        If vid = "fehler" Then End
        DT = PDFdokumentDatenHolen()
        'teil1 = pdf -----------------------------------------------

        l("vor pdfverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim eid As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim eingang As Date
        Dim initial As String
        Dim beschreibung As String
        Dim fullfilename As String

        l("PDFumwandeln 2 ")
        l("PDFumwandeln 2 ")
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid, beschreibung, eingang, fullfilename)
                l(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")
                sw.WriteLine(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")


                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If
                outfile = modPrep.GetOutfileName(CInt(vid), outdir, CInt(dokumentid), ".jpg")
                Dim fo As New IO.FileInfo(outfile.Replace(Chr(34), ""))
                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                If fo.Exists Then
                    ' l("exists")
                    Continue For
                End If


                TextBox1.Text = ic.ToString & " / " & dateinameext & Environment.NewLine & " " &
                inputfile & Environment.NewLine &
                vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")"
                System.Windows.Forms.Application.DoEvents()


                If Not IO.Directory.Exists(outdir & vid.ToString) Then
                    IO.Directory.CreateDirectory(outdir & vid.ToString)
                End If
            Catch ex As Exception
                l("fehler1: " & ex.ToString)
            End Try
            Try
                sw.WriteLine(inputfile)
                System.Windows.Forms.Application.DoEvents()
                If dokumentid = "60091" Then
                    'Continue For
                    Debug.Print("")
                End If
                'If ort = "77828" Then Continue For
                'If ort = "80043" Then Continue For
                'If ort = "80071" Then Continue For
                Dim fi As New IO.FileInfo(inputfile.Replace(Chr(34), ""))
                If Not fi.Exists Then
                    swfehlt.WriteLine(vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext & ", " & inputfile & "")
                    Continue For
                Else

                End If

                If convertPDF2(inputfile, outfile) Then
                    l("erfolg")
                    ic += 1
                    TextBox1.Text = ic.ToString & " / " & dateinameext & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")"
                    System.Windows.Forms.Application.DoEvents()
                Else
                    l("erfolglos " & ic.ToString & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")")
                    TextBox2.Text = ic.ToString & " / " & dateinameext & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                        TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End If
            Catch ex As Exception
                l("fehler2: " & ex.ToString)
                TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                       inputfile & Environment.NewLine &
                       vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                System.Windows.Forms.Application.DoEvents()
            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()

        Next
        If batchmode = True Then

        End If
        swfehlt.Close()
        l("logfile  " & logfile)
        Process.Start(logfile)
    End Sub



    Private Function convertPDF2(inputfile As String, outputfile As String) As Boolean
        ' Acrobat objects
        Dim pdfDoc As Acrobat.CAcroPDDoc
        Dim pdfPage As Acrobat.CAcroPDPage
        Dim pdfRect As Acrobat.CAcroRect
        Dim pdfRectTemp As Object



        Dim pdfInputPath As String
        Dim pngOutputPath As String
        Dim pageCount As Integer
        Dim ret As Integer

        Try
            ' Could skip if thumbnail already exists in output path
            ''Dim fi As New FileInfo(inputFile)
            ''If Not fi.Exists() Then
            ''
            ''End If
            pdfDoc = CreateObject("AcroExch.PDDoc")

            ' Open the document
            ret = pdfDoc.Open(inputfile)

            If ret = False Then
                Return False
            End If

            ' Get the number of pages
            pageCount = pdfDoc.GetNumPages()

            ' Get the first page
            pdfPage = pdfDoc.AcquirePage(0)

            ' Get the size of the page
            ' This is really strange bug/documentation problem
            ' The PDFRect you get back from GetSize has properties
            ' x and y, but the PDFRect you have to supply CopyToClipboard
            ' has left, right, top, bottom
            pdfRectTemp = pdfPage.GetSize

            ' Create PDFRect to hold dimensions of the page
            pdfRect = CreateObject("AcroExch.Rect")

            pdfRect.Left = 0
            pdfRect.right = pdfRectTemp.x
            pdfRect.Top = 0
            pdfRect.bottom = pdfRectTemp.y

            ' Render to clipboard, scaled by 100 percent (ie. original size)
            ' Even though we want a smaller image, better for us to scale in .NET
            ' than Acrobat as it would greek out small text
            ' see http://www.adobe.com/support/techdocs/1dd72.htm

            Call pdfPage.CopyToClipboard(pdfRect, 0, 0, 100)

            Dim clipboardData As IDataObject = Clipboard.GetDataObject()

            If (clipboardData.GetDataPresent(DataFormats.Bitmap)) Then

                Dim pdfBitmap As Bitmap = clipboardData.GetData(DataFormats.Bitmap)

                ' Size of generated thumbnail in pixels
                Dim thumbnailWidth As Integer = 600
                Dim thumbnailHeight As Integer = 900

                Dim templateFile As String

                ' Switch between portrait and landscape
                If (pdfRectTemp.x < pdfRectTemp.y) Then
                    thumbnailWidth = 600
                    thumbnailHeight = 900
                    thumbnailWidth = 3700
                    thumbnailHeight = 5800
                    thumbnailWidth = pdfRectTemp.x * 1
                    thumbnailHeight = pdfRectTemp.y * 1
                Else
                    thumbnailWidth = 900
                    thumbnailHeight = 600
                    thumbnailWidth = 5800
                    thumbnailHeight = 3700
                    thumbnailWidth = pdfRectTemp.y * 1
                    thumbnailHeight = pdfRectTemp.x * 1
                End If


                ' Load the template graphic
                'Dim templateBitmap As Bitmap = New Bitmap(templateFile)
                'Dim templateImage As Image = Image.FromFile(templateFile)
                Dim myImageCodecInfo As ImageCodecInfo
                Dim myEncoder As Imaging.Encoder
                Dim myEncoderParameter As Imaging.EncoderParameter
                Dim myEncoderParameters As Imaging.EncoderParameters

                ' Render to small image using the bitmap class
                Dim pdfImage As Image = pdfBitmap.GetThumbnailImage(thumbnailWidth,
                                                                    thumbnailHeight,
                                                                    Nothing, Nothing)

                ' Create new blank bitmap (+ 7 for template border)
                Dim thumbnailBitmap As Bitmap = New Bitmap(thumbnailWidth + 7,
                                                           thumbnailHeight + 7,
                                                           Imaging.PixelFormat.Format16bppRgb565
                                                           )
                'Format32bppArgb,Format24bppRgb,Format16bppRgb565
                ' To overlayout the template with the image, we need to set the transparency
                ' http://www.sellsbrothers.com/writing/default.aspx?content=dotnetimagerecoloring.htm
                '  templateBitmap.MakeTransparent()

                Dim thumbnailGraphics As Graphics = Graphics.FromImage(thumbnailBitmap)

                ' Draw rendered pdf image to new blank bitmap
                thumbnailGraphics.DrawImage(pdfImage, 2, 2, thumbnailWidth, thumbnailHeight)

                ' Draw template outline over the bitmap (pdf with show through the transparent area)
                '  thumbnailGraphics.DrawImage(templateImage, 0, 0)

                myImageCodecInfo = GetEncoderInfo(ImageFormat.Jpeg)

                ' Create an Encoder object based on the GUID
                ' for the Quality parameter category.
                'myEncoder = System.Text.Encoder.Quality

                ' Create an EncoderParameters object.
                ' An EncoderParameters object has an array of EncoderParameter
                ' objects. In this case, there is only one
                ' EncoderParameter object in the array.
                myEncoderParameters = New EncoderParameters(1)

                '            Dim ep As Imaging.EncoderParameters = New Imaging.EncoderParameters
                'ep.Param(0) = New System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, komprimierung)

                ' Save the bitmap as a JPEG file with quality level 25.
                'myEncoderParameter = New EncoderParameter(myEncoder, CType(5L, Int32))
                'myEncoderParameters.Param(0) = myEncoderParameter
                myEncoderParameters.Param(0) = New EncoderParameter(myEncoder, 15)
                '    myBitmap.Save("Shapes025.jpg", myImageCodecInfo, myEncoderParameters)


                ' Save as .png file
                thumbnailBitmap.Save(outputfile, myImageCodecInfo, myEncoderParameters)

                Console.WriteLine("Generated thumbnail... {0}", outputfile)
                thumbnailGraphics.Dispose()


            End If
            Return True


        Catch ex As Exception
            Console.WriteLine("fehler in convert2pdf: " & ex.ToString)

            Return False

        Finally


            pdfDoc.Close()
            'If pdfPage IsNot Nothing Then Marshal.ReleaseComObject(pdfPage)
            'If pdfRect IsNot Nothing Then Marshal.ReleaseComObject(pdfRect)
            'If pdfDoc IsNot Nothing Then Marshal.ReleaseComObject(pdfDoc)
        End Try
    End Function
    Function GetEncoderInfo(ByVal format As ImageFormat) As ImageCodecInfo
        Dim j As Integer
        Dim encoders() As ImageCodecInfo
        encoders = ImageCodecInfo.GetImageEncoders()

        j = 0
        While j < encoders.Length
            If encoders(j).FormatID = format.Guid Then
                Return encoders(j)
            End If
            j += 1
        End While
        Return Nothing

    End Function 'GetEncoderInfo

    Private Sub CheckBox1_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox1.CheckedChanged

    End Sub

    'Friend Sub DOCXumwandeln(vid As Integer, isDebugmode As Boolean)
    '    '    If Not IsNumeric(vid) Then Exit Sub
    '    Dim inputfile, outfileJPG, parameter As String
    '    Dim innDir, outDir, checkoutfile, pdffile As String
    '    'Dim checkoutRoot As String = "C:\muell\" 
    '    parameter = " /1 1"
    '    Dim dateifehlt As String = "\\file-paradigma\paradigma\test\thumbnails\dateifehlt_doc2" & Environment.UserName & ".txt"
    '    swfehlt = New IO.StreamWriter(dateifehlt)
    '    swfehlt.AutoFlush = True
    '    swfehlt.WriteLine(Now)


    '    Dim checkoutRoot As String = "C:\muell\"
    '    innDir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv" '"\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
    '    outDir = "\\file-paradigma\paradigma\test\thumbnails\"
    '    'outDir = "c:\muell\"
    '    l("DOCXumwandeln         ")
    '    l(innDir)
    '    l(outDir)
    '    If isDebugmode Then
    '        '  outDir = "l:\cache\paradigma\thumbnails\"
    '    End If


    '    '  DBfestlegen()
    '    l("in getallin")
    '    Dim Sql As String
    '    Dim oben, unten As String
    '    ' oben = "200000" : unten = "142568" ' muss am schluss nachgeholt werden
    '    oben = "2000000" : unten = "0"
    '    '  oben = "139340" : unten = "0"
    '    'oben = "134133" : unten = "0"
    '    'oben = "40777" : unten = "0"

    '    Sql = "SELECT * FROM dokumente where   ort > " & unten & "  and ort < " & oben & "  " &
    '          "and ( Vorhaben='docx' or  Vorhaben='doc'  or  Vorhaben='rtf' )  " &
    '          "order by ort desc"
    '    'Sql = "SELECT * FROM dokumente where   vid=9609 " &
    '    '      "and ( Vorhaben='docx' or  Vorhaben='doc' or  Vorhaben='rtf')  " &
    '    '      "order by ort desc"
    '    l(Sql)

    '    immerUeberschreiben = True
    '    dt = getDT(Sql)

    '    l("nach getDT")
    '    Dim relativpfad As String = "", dateinameext As String = "", typ As String, logfile As String
    '    Dim newsavemode As Boolean

    '    Dim dokumentid As Integer = 0
    '    'l("nach 1: " & outDir & vid.ToString)
    '    IO.Directory.CreateDirectory(outDir & vid.ToString)
    '    'l("nach 2")
    '    logfile = outDir & "\tnmaker_" & Environment.UserName & "wordgen.txt"
    '    'l("nach 3")
    '    Dim ic As Integer = 0
    '    Dim ierfolg As Integer = 0
    '    Dim soll As Integer = 0
    '    Dim dbdatum As Date
    '    Dim initial As String
    '    typ = "1"
    '    Using sw As New IO.StreamWriter(logfile)
    '        sw.AutoFlush = True
    '       System.Windows.Forms.Application.DoEvents()
    '        For Each drr As DataRow In dt.Rows
    '            TextBox3.Text = ic & " von " & dt.Rows.Count


    '            ic += 1
    '            TextBox2.Text = " " & ierfolg & "   konvertierungen von word nach jpg erfolgreich von " & soll & Environment.NewLine
    '           System.Windows.Forms.Application.DoEvents()
    '            datenholden(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, initial)


    '            If vid < 1000 Then
    '                Continue For
    '            End If
    '            If dokumentid = 174865 Then
    '                Debug.Print("")

    '            End If
    '            Console.Write(vid & "/" & dokumentid & "----")
    '            If newsavemode Then
    '                inputfile = GetInputfileWordFullPath(innDir, relativpfad, dokumentid)
    '            Else
    '                inputfile = GetInputfile1WordFullPath(innDir, relativpfad, dateinameext)
    '            End If

    '            Dim fi As New IO.FileInfo(inputfile.Replace(Chr(34), ""))
    '            If Not fi.Exists Then
    '                'swfehlt.WriteLine(vid & "," & ort & ", " & dbdatum & "," & initial & ", " & Vorhabensmerkmal & "")
    '                swfehlt.WriteLine(vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext & ", " & inputfile & "")
    '                Continue For
    '            Else
    '                TextBox1.Text = dateinameext & " ist dran  " & Environment.NewLine
    '               System.Windows.Forms.Application.DoEvents()
    '            End If

    '            'inputFileReadonlyEntfernen(Vorhabensmerkmal)
    '            checkoutfile = getCheckoutfileWord(inputfile, checkoutRoot, dokumentid, vid, Format(Now, "yyMMddmm_"))

    '            'checkoutfile = checkoutfile.Replace("\muell\", "\muell\AA_")


    '            pdffile = checkoutfile & ".pdf"
    '            checkoutfile = checkoutfile & "." & typ

    '            outfileJPG = GetOutfileWORD(vid, outDir, dokumentid)
    '            Dim fo As New IO.FileInfo(outfileJPG)
    '            fi = New IO.FileInfo(inputfile)
    '            If fo.Exists Then
    '                If fo.LastWriteTime > fi.LastWriteTime Then
    '                    'keine änderung
    '                    Continue For
    '                Else

    '                End If

    '            End If
    '            soll += 1
    '            IO.Directory.CreateDirectory(checkoutRoot & vid.ToString)

    '            If Not auscheckenword(inputfile, checkoutfile, sw, CType(vid, String), CType(dokumentid, String)) Then
    '                l("-- " & dateinameext)
    '                'sw.WriteLine("-- " & Verfahrensart)
    '                Continue For
    '            Else
    '                'l(" ")
    '                'sw.WriteLine("-- " & Verfahrensart)
    '                inputFileReadonlyEntfernen(checkoutfile)
    '            End If
    '            TextBox1.Text = checkoutfile & " checkout erfolgreich   " & Environment.NewLine
    '           System.Windows.Forms.Application.DoEvents()
    '            If clsWordTest.konvOneDoc2pdf(checkoutfile, pdffile) Then
    '                TextBox1.Text = TextBox1.Text & " " & pdffile & " pdf erfolgreich" & Environment.NewLine
    '               System.Windows.Forms.Application.DoEvents()
    '                If convertPDF2(pdffile, outfileJPG) Then
    '                    l("erfolg")
    '                    ic += 1
    '                    TextBox1.Text = TextBox1.Text & " / " & dateinameext & " " & "jpg erfolgreich: " & ic.ToString & Environment.NewLine & " " &
    '                        outfileJPG & Environment.NewLine &
    '                        vid & "/" & dokumentid & " " & ic & "(" & dt.Rows.Count.ToString & ")"
    '                   System.Windows.Forms.Application.DoEvents()
    '                    ierfolg += 1
    '                Else
    '                    l("pdf2jpg erfolglos " & ic.ToString & Environment.NewLine & " " &
    '                        outfileJPG & Environment.NewLine &
    '                        vid & "/" & dokumentid & " " & ic & "(" & dt.Rows.Count.ToString & ")")
    '                    TextBox2.Text = TextBox1.Text & " " & "jpg nicht erfolgreich: " & ic.ToString & Environment.NewLine & " " &
    '                        inputfile & Environment.NewLine &
    '                        vid & "/" & dokumentid & " " & ic & "(" & dt.Rows.Count.ToString & ")" & Environment.NewLine &
    '                        TextBox2.Text
    '                    sw.WriteLine("fehlerin convertPDF2: " & vid & "/" & dokumentid & " " & outfileJPG & " " & inputfile)
    '                   System.Windows.Forms.Application.DoEvents()
    '                End If
    '            Else
    '                l("word2pdf erfolglos " & ic.ToString & Environment.NewLine & " " &
    '                    outfileJPG & Environment.NewLine &
    '                    vid & "/" & dokumentid & " " & ic & "(" & dt.Rows.Count.ToString & ")")
    '                sw.WriteLine("fehlerin word2pdf: " & vid & "/" & dokumentid & " " & outfileJPG & " " & inputfile)
    '               System.Windows.Forms.Application.DoEvents()
    '            End If




    '            GC.Collect()
    '            GC.WaitForFullGCComplete()
    '            IO.Directory.CreateDirectory(outDir & vid.ToString)

    '            deleteCheckoutfileWord(checkoutfile)
    '            deleteCheckoutfileWord(pdffile)

    '            Threading.Thread.Sleep(1000)
    '            Try
    '                IO.Directory.Delete(checkoutRoot & "\" & vid)
    '            Catch ex As Exception

    '            End Try

    '        Next
    '    End Using
    '    swfehlt.Close()
    '    Try
    '        Process.Start(logfile)
    '    Catch ex As Exception
    '        l("fehler : " & ex.ToString)
    '    End Try
    'End Sub



    Public Function inputFileReadonlyEntfernen(inputfile As String) As Boolean
        Dim retval As Boolean = False
        Try
            Dim fi As New IO.FileInfo(inputfile)
            If CBool(fi.Attributes And IO.FileAttributes.ReadOnly) Then
                ' Datei ist schreibgeschützt
                ' Jetzt Schreibschutz-Attribut entfernen
                '  fi.Attributes = fi.Attributes Xor IO.FileAttributes.ReadOnly
                fi.IsReadOnly = False
                retval = True
            End If
            fi = Nothing
            Return retval
        Catch ex As Exception
            Return False
        End Try
    End Function
    Public Sub inputFileReadonlysetzen(inputfile As String)
        Try
            Dim fi As New IO.FileInfo(inputfile)
            If CBool(fi.Attributes And Not IO.FileAttributes.ReadOnly) Then
                ' Datei ist nicht schreibgeschützt
                ' Jetzt Schreibschutz-Attribut setzen
                fi.IsReadOnly = True
                ' fi.Attributes = fi.Attributes Or IO.FileAttributes.ReadOnly
                fi = Nothing
            End If
        Catch ex As Exception
            nachricht("inputFileReadonlysetzen " & inputfile & " / " & ex.ToString)
        End Try
    End Sub
    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        Xls2XlsxKonv(9609, True)
    End Sub
    Friend Sub Xls2XlsxKonv(vid As Integer, isDebugmode As Boolean)
        '    If Not IsNumeric(vid) Then Exit Sub
        Dim inputfile, outfile, parameter As String
        Dim innDir, outDir, checkoutfile, pdffile As String
        'Dim checkoutRoot As String = "C:\muell\"

        Dim dateifehlt As String = "\\file-paradigma\paradigma\test\thumbnails\dateifehltDoc_" & Environment.UserName & ".txt"
        swfehlt = New IO.StreamWriter(dateifehlt)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now)

        parameter = " /1 1"
        Dim checkoutRoot As String = "C:\muell\"
        innDir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv" '"\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        outDir = "\\file-paradigma\paradigma\test\thumbnails\"
        'outDir = "c:\muell\"
        If isDebugmode Then
            '  outDir = "l:\cache\paradigma\thumbnails\"
        End If


        '  DBfestlegen()
        l("in getallin")
        Dim Sql As String
        Dim oben, unten As String
        ' oben = "200000" : unten = "142568" ' muss am schluss nachgeholt werden
        oben = "2000000" : unten = "0"
        '  oben = "139340" : unten = "0"
        'oben = "134133" : unten = "0"
        'oben = "40777" : unten = "0"

        Sql = "SELECT * FROM dokumente where   ort > " & unten & "  and ort < " & oben & "  " &
              "and (  lower(Verfahrensart) like '%.xls' )  " &
              "order by ort desc"
        'Sql = "SELECT * FROM dokumente where   vid=9609 " &
        '      "and ( Vorhaben='docx' or  Vorhaben='doc' or  Vorhaben='rtf')  " &
        '      "order by ort desc"


        immerUeberschreiben = True
        dt = getDT(Sql)

        l("nach getDT")
        Dim relativpfad As String = "", dateinameext As String = "", typ As String, logfile As String
        Dim newsavemode As Boolean

        Dim dokumentid As Integer = 0
        'l("nach 1: " & outDir & vid.ToString)
        IO.Directory.CreateDirectory(outDir & vid.ToString)
        'l("nach 2")
        logfile = outDir & "\tnmaker_" & "wordgen.txt"
        'l("nach 3")
        Dim ic As Integer = 0
        Dim ierfolg As Integer = 0
        Dim soll As Integer = 0
        Dim dbdatum As Date
        Dim initial As String
        typ = "1"
        Using sw As New IO.StreamWriter(logfile)
            sw.AutoFlush = True
            System.Windows.Forms.Application.DoEvents()

            For Each drr As DataRow In dt.Rows
                TextBox3.Text = ic & " von " & dt.Rows.Count

                ic += 1
                TextBox2.Text = " " & ierfolg & "   konvertierungen von word nach jpg erfolgreich von " & soll & Environment.NewLine
                System.Windows.Forms.Application.DoEvents()
                datenholden(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, initial)
                If dokumentid = 174865 Then
                    Debug.Print("")

                End If
                Console.Write(vid & "/" & dokumentid & "----")
                'sw.WriteLine(vid & "/" & ort & "----")
                If newsavemode Then
                    inputfile = GetInputfileWordFullPath(innDir, relativpfad, dokumentid)
                Else
                    inputfile = GetInputfile1WordFullPath(innDir, relativpfad, dateinameext)
                End If

                'inputFileReadonlyEntfernen(Vorhabensmerkmal)
                checkoutfile = getCheckoutfileWord(inputfile, checkoutRoot, dokumentid, vid, Format(Now, "yyMMddmm_"))

                'checkoutfile = checkoutfile.Replace("\muell\", "\muell\AA_")


                pdffile = checkoutfile & ".pdf"
                checkoutfile = checkoutfile & "." & typ

                outfile = GetOutfileEXCEL(vid, checkoutRoot, dokumentid)
                Dim fo As New IO.FileInfo(outfile)
                Dim fi As New IO.FileInfo(inputfile)
                If fo.Exists Then
                    If fo.LastWriteTime > fi.LastWriteTime Then
                        'keine änderung
                        Continue For
                    Else

                    End If

                End If
                soll += 1
                IO.Directory.CreateDirectory(checkoutRoot & vid.ToString)


                fi = New IO.FileInfo(inputfile.Replace(Chr(34), ""))
                If Not fi.Exists Then
                    'swfehlt.WriteLine(vid & "," & ort & ", " & dbdatum & "," & initial & ", " & Vorhabensmerkmal & "")
                    swfehlt.WriteLine(vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext & ", " & inputfile & "")
                    Continue For
                Else

                End If

                If Not auscheckenword(inputfile, checkoutfile, sw, CType(vid, String), CType(dokumentid, String)) Then
                    l("-- " & dateinameext)
                    'sw.WriteLine("-- " & Verfahrensart)
                    Continue For
                Else
                    'l(" ")
                    'sw.WriteLine("-- " & Verfahrensart)
                    inputFileReadonlyEntfernen(checkoutfile)
                End If
                TextBox1.Text = checkoutfile & " checkout erfolgreich   " & Environment.NewLine
                System.Windows.Forms.Application.DoEvents()
                If clsExcel.konvOne(checkoutfile, outfile) Then
                    TextBox1.Text = TextBox1.Text & " " & pdffile & " xls erfolgreich" & Environment.NewLine
                    System.Windows.Forms.Application.DoEvents()
                    'altearchivdatei umbenennen
                    'neuedatei im archiv speichern
                    'in db: Vorhaben anpassen
                    'in db: Vorhaben in Verfahrensart anpassen
                    If newsavemode Then
                        If altearchivdatei_umbenennen(newsavemode, inputfile) Then
                            If neuedatei_im_archiv_speichern(inputfile, outfile) Then
                                If db_eintragExcelAendern(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr) Then
                                End If
                            End If
                        End If
                    End If
                End If
            Next
        End Using
        Try
            Process.Start(logfile)
        Catch ex As Exception
            l("fehler : " & ex.ToString)
        End Try
    End Sub



    Private Function neuedatei_im_archiv_speichern(inputfile As String, outfile As String) As Boolean
        Try
            FileSystem.FileCopy(outfile, inputfile)
            Return True
        Catch ex As Exception
            l("fehelr in neuedatei_im_archiv_speichern " & ex.ToString)
            Return False
        End Try

    End Function

    Private Function altearchivdatei_umbenennen(newsavemode As Boolean, inputfile As String) As Boolean
        Dim neuername As String
        Try
            neuername = inputfile & "_xls"
            FileSystem.Rename(inputfile, neuername)
            Return True
        Catch ex As Exception
            l("fehelr in altearchivdatei_umbenennen" & ex.ToString)
            Return False
        End Try
    End Function
    Private Function db_eintragExcelAendern(vid As Integer, relativpfad As String, dateinameext As String, typ As String, newsavemode As Boolean, dokumentid As Integer, drr As DataRow) As Boolean
        'modOracle.setExcelAttribute2(vid, PUsachgebiet, Verfahrensart, Vorhaben, newsavemode, ort, drr)
    End Function
    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        'doc2docx
        Dim quellverz, zielverzeichnis As String
        quellverz = "O:\UMWELT\B\Vordruck_paradigma\"
        zielverzeichnis = "O:\UMWELT-PARADIGMA\Vordruck_paradigmaNEU\"

        quellverz = "O:\UMWELT\B\Vordrucke\"
        zielverzeichnis = "O:\UMWELT-PARADIGMA\Vordrucke\"


        doc2docxKonv(quellverz.ToLower, zielverzeichnis.ToLower)
    End Sub

    Private Sub doc2docxKonv(quellverz As String, zielverzeichnis As String)
        dirSearch(quellverz, zielverzeichnis)
    End Sub

    Private Sub Button6_Click(sender As Object, e As EventArgs) Handles Button6.Click
        bplantn()
    End Sub

    Private Sub bplantn()
        Dim DT As System.Data.DataTable


        Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\PDFlog" & Format(Now, "ddhhmmss") & ".txt"
        'logfile = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\thumbnailer.log"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)
        'outdir = "L:\cache\paradigma\thumbnails\"
        outdir = "\\file-paradigma\paradigma\test\thumbnails\"

        checkoutRoot = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\"
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()

        sw.WriteLine(vid)
        If vid = "fehler" Then End
        DT = PDFdokumentDatenHolen()
        'teil1 = pdf -----------------------------------------------

        l("vor pdfverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim eingang As Date
        Dim initial As String
        Dim beschreibung As String
        Dim fullfilename As String
        Dim eid As Integer = 0
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                If vid = 8930 Then
                    Debug.Print("")
                End If
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                l(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")

                sw.WriteLine(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")
                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If
                outfile = modPrep.GetOutfileName(CInt(vid), outdir, CInt(dokumentid), ".jpg")
                Dim fo As New IO.FileInfo(outfile.Replace(Chr(34), ""))
                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                If fo.Exists Then
                    l("exists")
                    Continue For
                End If
                If Not IO.Directory.Exists(outdir & vid.ToString) Then
                    IO.Directory.CreateDirectory(outdir & vid.ToString)
                End If
            Catch ex As Exception
                l("fehler1: " & ex.ToString)
            End Try
            Try
                sw.WriteLine(inputfile)
                System.Windows.Forms.Application.DoEvents()
                If dokumentid = "60091" Then
                    'Continue For
                    Debug.Print("")
                End If
                'If ort = "77828" Then Continue For
                'If ort = "80043" Then Continue For
                'If ort = "80071" Then Continue For
                If convertPDF2(inputfile, outfile) Then
                    l("erfolg")
                    ic += 1
                    TextBox1.Text = ic.ToString & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")"
                    System.Windows.Forms.Application.DoEvents()
                Else
                    l("erfolglos " & ic.ToString & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")")
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                        inputfile & Environment.NewLine &
                        vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                        TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End If
            Catch ex As Exception
                l("fehler2: " & ex.ToString)
                TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                       inputfile & Environment.NewLine &
                       vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                System.Windows.Forms.Application.DoEvents()
            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()

        Next
        If batchmode = True Then
            End
        End If
        Process.Start(logfile)
    End Sub

    Private Sub Button7_Click(sender As Object, e As EventArgs) Handles Button7.Click
        'Try
        '    PDFumwandeln()
        '    DOCXumwandeln(2113, False)
        'Catch ex As Exception
        '    Debug.Print("")
        'End Try
    End Sub

    Public Sub dirSearch(strDir As String, zieldir As String)
        Dim zielname As String = ""
        Try
            For Each strDirectory As String In IO.Directory.GetDirectories(strDir)
                ' mach etwas....
                For Each strFile As String In IO.Directory.GetFiles(strDirectory, "*.doc*")
                    Debug.Print(strFile)
                    'dateiImZielVerzLoeschen
                    If dateiImZielVerzLoeschen(strFile, strDir, zieldir, zielname) Then
                        If zielname.EndsWith(".doc") Then
                            zielname = zielname.Replace(".doc", ".docx")
                        End If

                        If worddateiAlsDocxSpeichern(strFile, strDir, zieldir, zielname) Then
                        Else
                            Debug.Print("problem1 mit " & strFile)
                        End If
                    Else
                        Debug.Print("problem2 mit " & strFile)
                    End If
                Next
                dirSearch(strDirectory, zieldir)
            Next
        Catch ex As Exception
            Console.WriteLine(ex.Message)
        End Try
    End Sub
    Public Sub dirSearchVorlagen(strDir As String)
        Dim zielname As String = ""
        Dim cntBookmark As Integer
        Dim fi As IO.FileInfo
        Try
            For Each strDirectory As String In IO.Directory.GetDirectories(strDir)
                'If Not strDirectory.Contains("allgemein") Then Continue For
                For Each strFile As String In IO.Directory.GetFiles(strDirectory, "*.docx")
                    TextBox1.Text = ""
                    TextBox2.Text = TextBox2.Text & " " & strFile & Environment.NewLine
                    count += 1
                    System.Windows.Forms.Application.DoEvents()
                    If strFile.Contains("~$") Then Continue For
                    Debug.Print(strFile)
                    fi = New IO.FileInfo(strFile)
                    If fi.LastWriteTime.Day = Now.Day And fi.LastWriteTime.Month = Now.Month And fi.LastWriteTime.Year = Now.Year Then
                        Continue For
                    End If
                    'cntBookmark = TM_ernteBookmarksAusVorlagenDoc(strFile)
                    TextBox3.Text = count.ToString & ", " & cntBookmark
                    '  If cntBookmark > 0 Then loescheBookmarktsAusDocX(strFile)
                Next
                dirSearchVorlagen(strDirectory)
            Next
        Catch ex As Exception
            Console.WriteLine(ex.Message)
        End Try
    End Sub

    'Private Function loescheBookmarktsAusDocX(vorlageFullname As String) As Integer
    '    nachricht("cropBookmarksList ---------------------- ")
    '    Dim obj As Object
    '    Try
    '        Dim int As Integer
    '        nachricht("cropBookmarksList vor öffnen ")
    '        obj = vorlageFullname
    '        docVorlagen = wordVorlagen.Documents.OpenNoRepairDialog(obj)
    '        docVorlagen.Activate()
    '        nachricht("cropBookmarksList nach activate - vor schleife")
    '        nachricht("cropBookmarksList anzahl textmarken: " & docVorlagen.Bookmarks.Count)
    '        TextBox1.Text = TextBox1.Text & " " & "loeschen " & Environment.NewLine
    '        'ReDim bookmarkArray(.Bookmarks.Count - 1)
    '        For int = 1 To docVorlagen.Bookmarks.Count
    '            'bookmarkArray(int - 1) = .Bookmarks(int).Name
    '            nachricht("Textmarke gefunden: " & docVorlagen.Bookmarks(int).Name)
    '            TextBox1.Text = TextBox1.Text & " " & "löschen " & docVorlagen.Bookmarks(int).Name
    '            DeleteBookmark(docVorlagen.Bookmarks(int).Name, "#" & docVorlagen.Bookmarks(int).Name & "#", docVorlagen)
    '        Next
    '        Return docVorlagen.Bookmarks.Count
    '    Catch ex As Exception
    '        nachricht("cropBookmarksList: " & ex.ToString)
    '        If docVorlagen IsNot Nothing Then
    '            docVorlagen.Close()
    '            docVorlagen = Nothing
    '        End If
    '        'wordVorla
    '        'wordVorlagen.Application.Quit()
    '        'wordVorlagen = Nothing
    '        Return -1
    '    Finally
    '        If docVorlagen IsNot Nothing Then
    '            docVorlagen.Close()
    '            docVorlagen = Nothing
    '        End If
    '        'wordVorlagen.Application.Quit()
    '        'wordVorlagen = Nothing
    '        'ReleaseComObj(word)
    '        'ReleaseComObj(doc)
    '        ' Die Speichert freigeben
    '        GC.Collect()
    '        GC.WaitForPendingFinalizers()
    '        GC.Collect()
    '        'GC.WaitForPendingFinalizers() 
    '    End Try
    'End Function

    'Public Function TM_ernteBookmarksAusVorlagenDoc(vorlageFullname As String) As Integer 'liefert leere bookmarks
    '    nachricht("cropBookmarksList ---------------------- ")
    '    Dim obj As Object
    '    Try
    '        Dim int As Integer
    '        nachricht("cropBookmarksList vor öffnen ")
    '        obj = vorlageFullname
    '        docVorlagen = wordVorlagen.Documents.OpenNoRepairDialog(obj)
    '        docVorlagen.Activate()
    '        TextBox1.Text = TextBox1.Text & " " & "geöffnet" & docVorlagen.Bookmarks.Count & Environment.NewLine
    '        nachricht("cropBookmarksList nach activate - vor schleife " & docVorlagen.Bookmarks.Count)
    '        nachricht("cropBookmarksList anzahl textmarken: " & docVorlagen.Bookmarks.Count)

    '        For int = 1 To docVorlagen.Bookmarks.Count
    '            'bookmarkArray(int - 1) = .Bookmarks(int).Name
    '            nachricht("Textmarke gefunden: " & docVorlagen.Bookmarks(int).Name)
    '            TextBox1.Text = TextBox1.Text & " " & "change" & docVorlagen.Bookmarks(int).Name
    '            changeAndDeleteBookmark(docVorlagen.Bookmarks(int).Name, "#" & docVorlagen.Bookmarks(int).Name & "#", docVorlagen)
    '            TextBox1.Text = TextBox1.Text & " " & "change fertig" & Environment.NewLine
    '        Next
    '        Return docVorlagen.Bookmarks.Count
    '    Catch ex As Exception
    '        nachricht("cropBookmarksList: " & ex.ToString)
    '        If docVorlagen IsNot Nothing Then
    '            docVorlagen.Close()
    '            docVorlagen = Nothing
    '        End If
    '        'wordVorla
    '        'wordVorlagen.Application.Quit()
    '        'wordVorlagen = Nothing
    '        Return -1
    '    Finally
    '        If docVorlagen IsNot Nothing Then
    '            docVorlagen.Close()
    '            docVorlagen = Nothing
    '        End If
    '        'wordVorlagen.Application.Quit()
    '        'wordVorlagen = Nothing
    '        'ReleaseComObj(word)
    '        'ReleaseComObj(doc)
    '        ' Die Speichert freigeben
    '        'GC.Collect()
    '        'GC.WaitForPendingFinalizers()
    '        'GC.Collect()
    '        'GC.WaitForPendingFinalizers() 
    '    End Try
    'End Function
    'Private Shared Function changeAndDeleteBookmark(ByVal textmarke As String, ByVal textm_value As String, ByVal doc As Microsoft.Office.Interop.Word.Document) As Integer
    '    Try
    '        '   nachricht("In changeBookmark------------------")
    '        Dim test = textm_value.Trim.Replace("""", "")

    '        If test = "0" Then
    '            Return 0
    '        End If
    '        If doc.Range.Bookmarks.Exists(textmarke) Then
    '            doc.Bookmarks().Item(textmarke).Range.Text = textm_value
    '            doc.Bookmarks().Item(textmarke).Delete()
    '            Return 1
    '        Else
    '            Return 0
    '        End If
    '    Catch ex As Exception
    '        nachricht(String.Format("Fehler in changeBookmark:{0}{1}", vbCrLf, ex))
    '        nachricht("Fehler bei: " & textmarke & "_" & textm_value)
    '        Return -1
    '    End Try
    'End Function
    'Private Shared Function DeleteBookmark(ByVal textmarke As String, ByVal textm_value As String, ByVal doc As Microsoft.Office.Interop.Word.Document) As Integer
    '    Try
    '        Dim test = textm_value.Trim.Replace("""", "")
    '        If test = "0" Then
    '            Return 0
    '        End If
    '        If doc.Range.Bookmarks.Exists(textmarke) Then
    '            doc.Bookmarks().Item(textmarke).Delete()
    '            Return 1
    '        Else
    '            '  nachricht("Warnung:changeBookmark: Textmarke nicht vorhanden: " & textmarke)
    '            Return 0
    '        End If
    '    Catch ex As Exception
    '        nachricht(String.Format("Fehler in changeBookmark:{0}{1}", vbCrLf, ex))
    '        nachricht("Fehler bei: " & textmarke & "_" & textm_value)
    '        Return -1
    '    End Try
    'End Function
    Private Sub Button8_Click(sender As Object, e As EventArgs) Handles Button8.Click
        Dim quellverz As String
        quellverz = "O:\UMWELT\B\Vordruck_paradigma_hashtag"
        quellverz = "C:\3\Vordruck_paradigma_hashtag"

        dirSearchVorlagen(quellverz)
        'dirSearch(quellverz.ToLower, zielverzeichnis.ToLower)
    End Sub

    Private Sub Button9_Click(sender As Object, e As EventArgs) Handles Button9.Click
        '    If Not IsNumeric(vid) Then Exit Sub
        Dim inputfile, outfile, parameter As String
        Dim innDir, outDir, checkoutfile, pdffile As String
        parameter = " /1 1"
        Dim checkoutRoot As String = "C:\muell\"
        innDir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv" '"\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        outDir = "\\file-paradigma\paradigma\test\thumbnailsOOOO\"
        '  DBfestlegen()
        l("in getallin")
        Dim Sql As String
        Dim oben, unten As String
        Dim relativpfad As String = "", dateinameext As String = "", typ As String, logfile As String
        Dim newsavemode As Boolean

        Dim dokumentid As Integer = 0
        oben = "2000000" : unten = "0"
        Sql = "SELECT *   FROM [Paradigma].[dbo].[DOKUMENTE] where lower(Vorhaben)='docx' or lower(Vorhaben)='doc' or lower(Vorhaben)='pdf' "
        immerUeberschreiben = True
        dt = getDT(Sql)

        l("nach getDT")

        'l("nach 1: " & outDir & vid.ToString)
        IO.Directory.CreateDirectory(outDir)
        'l("nach 2")
        logfile = outDir & "\" & "dok.txt"
        'l("nach 3")
        Dim ic As Integer = 0
        Dim ierfolg As Integer = 0
        Dim soll As Integer = 0
        typ = "1"
        Dim sizeSumme As Long
        Dim dbdatum As Date
        Dim initial As Long
        Dim fi As IO.FileInfo
        Using sw As New IO.StreamWriter(logfile)
            sw.AutoFlush = True
            System.Windows.Forms.Application.DoEvents()

            For Each drr As DataRow In dt.Rows
                TextBox3.Text = ic & " von " & dt.Rows.Count

                ic += 1
                TextBox2.Text = " " & ierfolg & "   konvertierungen von word nach jpg erfolgreich von " & soll & Environment.NewLine
                System.Windows.Forms.Application.DoEvents()
                datenholden(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, initial)
                If dokumentid = 174865 Then
                    Debug.Print("")

                End If
                Console.Write(vid & "/" & dokumentid & "----")
                'sw.WriteLine(vid & "/" & ort & "----")
                If newsavemode Then
                    inputfile = GetInputfileWordFullPath(innDir, relativpfad, dokumentid)
                Else
                    inputfile = GetInputfile1WordFullPath(innDir, relativpfad, dateinameext)
                End If
                fi = New IO.FileInfo(inputfile)
                If Not fi.Exists Then
                    Continue For
                End If
                sizeSumme += fi.Length
                TextBox1.Text = TextBox1.Text & ic & " " & inputfile & " " & fi.Length & Environment.NewLine
                '   sw.WriteLine(TextBox1.Text)
                System.Windows.Forms.Application.DoEvents()
                'If ic = 1000 Then Exit For

            Next
        End Using
        MsgBox("anzahl:" & Environment.NewLine &
               dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
                ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        sw.WriteLine("Vorhaben:" & typ & ", anzahl:" & Environment.NewLine &
               dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
                ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        Try
            Process.Start(logfile)
        Catch ex As Exception
            l("fehler : " & ex.ToString)
        End Try
    End Sub

    Private Sub Button10_Click(sender As Object, e As EventArgs) Handles Button10.Click
        Dim summe As String = ""
        Dim summe2 As String = ""
        Dim kuerzel As String = ""
        Dim inputfile, outfile, parameter As String
        Dim innDir, outDir, checkoutfile, pdffile As String
        Dim bearbeiterDT As System.Data.DataTable
        parameter = " /1 1"
        Dim checkoutRoot As String = "C:\muell\"
        innDir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv" '"\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        outDir = "\\file-paradigma\paradigma\test\thumbnailsOOOO\"
        '  DBfestlegen()
        l("in getallin")
        Dim Sql As String
        Dim oben, unten As String
        Dim bearbeiter As String = "", dateinameext As String = "", typ As String, logfile As String
        Dim newsavemode As Boolean

        Dim initial_ As String = 0
        oben = "2000000" : unten = "0"
        Sql = "SELECT *  FROM [Paradigma].[dbo].[t05]   "
        immerUeberschreiben = True
        dt = getDT(Sql)


        'Sql = "SELECT bearbeiter  FROM [Paradigma].[dbo].[t41] where bearbeiterid=0 "
        'immerUeberschreiben = True
        'dt = getDT(Sql)

        l("nach getDT")

        'l("nach 1: " & outDir & vid.ToString)
        IO.Directory.CreateDirectory(outDir)
        'l("nach 2")
        logfile = outDir & "\" & "bearbeiterid.txt"
        'l("nach 3")
        Dim ic As Integer = 0
        Dim ierfolg As Integer = 0
        Dim bearbeiterid As Integer = 0
        typ = "1"
        Dim sizeSumme As Long
        Dim fi As IO.FileInfo
        Using sw As New IO.StreamWriter(logfile)
            sw.AutoFlush = True
            System.Windows.Forms.Application.DoEvents()

            For Each drr As DataRow In dt.Rows
                TextBox3.Text = ic & " von " & dt.Rows.Count

                ic += 1
                'TextBox2.Text = " " & ierfolg & "   konvertierungen von word nach jpg erfolgreich von " & soll & Environment.NewLine
                System.Windows.Forms.Application.DoEvents()
                initial_ = (drr.Item("initial_"))
                'If initial_.ToLower <> "kosh" Then Continue For
                bearbeiterid = CInt(drr.Item("bearbeiterid"))
                kuerzel = CStr(drr.Item("kuerzel1"))

                Sql = "update t41 set bearbeiterid=" & bearbeiterid &
                    " where lower(bearbeiter)='" & initial_.ToLower & "' and bearbeiterid<>" & bearbeiterid & ";" & Environment.NewLine
                summe += Sql
                Sql = "update t41 set bearbeiterid=" & bearbeiterid &
                    " where lower(bearbeiter)='" & kuerzel.ToLower & "' and bearbeiterid<>" & bearbeiterid & ";" & Environment.NewLine
                summe2 += Sql

                Console.Write(Form1.vid & "/" & initial_ & "----")
                'sw.WriteLine(vid & "/" & ort & "----")

                'sizeSumme += fi.Length
                'TextBox1.Text = TextBox1.Text & ic & " " & Vorhabensmerkmal & " " & fi.Length & Environment.NewLine
                '   sw.WriteLine(TextBox1.Text)
                System.Windows.Forms.Application.DoEvents()
                'If ic = 1000 Then Exit For

            Next
            TextBox1.Text = summe
            TextBox2.Text = summe2
            sw.WriteLine(summe)
            sw.WriteLine(summe2)
        End Using
        'MsgBox("anzahl:" & Environment.NewLine &
        '       dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
        '        ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        'sw.WriteLine("Vorhaben:" & Vorhaben & ", anzahl:" & Environment.NewLine &
        '       dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
        '        ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        Try
            Process.Start(logfile)
        Catch ex As Exception
            l("fehler : " & ex.ToString)
        End Try
    End Sub

    Private Sub Button11_Click(sender As Object, e As EventArgs) Handles Button11.Click
        Dim summe As String = ""
        Dim summe2 As String = ""
        Dim kuerzel As String = ""
        Dim inputfile, outfile, parameter As String
        Dim innDir, outDir, checkoutfile, pdffile As String
        Dim bearbeiterDT As System.Data.DataTable
        parameter = " /1 1"
        Dim checkoutRoot As String = "C:\muell\"
        innDir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv" '"\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        outDir = "\\file-paradigma\paradigma\test\thumbnailsOOOO\"
        '  DBfestlegen()
        l("in getallin")
        Dim Sql As String
        Dim oben, unten As String
        Dim bearbeiter As String = "", dateinameext As String = "", typ As String, logfile As String
        Dim newsavemode As Boolean

        Dim initial_ As String = 0
        oben = "2000000" : unten = "0"
        Sql = "SELECT *  FROM [Paradigma].[dbo].[t05]   "
        immerUeberschreiben = True
        bearbeiterDT = getDT(Sql)


        Sql = "SELECT vorgangsid,weitereBearb  FROM [Paradigma].[dbo].[t41] where len(weitereBearb)>0 "
        immerUeberschreiben = True
        dt = getDT(Sql)

        l("nach getDT")

        'l("nach 1: " & outDir & vid.ToString)
        IO.Directory.CreateDirectory(outDir)
        'l("nach 2")
        logfile = outDir & "\" & "bearbeiterid.sql"
        'l("nach 3")
        Dim ic As Integer = 0
        Dim ierfolg As Integer = 0
        Dim bearbeiterid As Integer = 0
        typ = "1"
        Dim sizeSumme As Long
        Dim weitere As String
        Dim fi As IO.FileInfo
        Dim b() As String
        Dim bids() As Integer
        Using sw As New IO.StreamWriter(logfile)
            sw.AutoFlush = True
            System.Windows.Forms.Application.DoEvents()

            For Each drr As DataRow In dt.Rows
                TextBox3.Text = ic & " von " & dt.Rows.Count

                ic += 1
                'TextBox2.Text = " " & ierfolg & "   konvertierungen von word nach jpg erfolgreich von " & soll & Environment.NewLine
                System.Windows.Forms.Application.DoEvents()
                weitere = (drr.Item("weitereBearb")).tolower
                Form1.vid = (drr.Item("vorgangsid"))
                b = weitere.Split(New Char() {";"c},
                        StringSplitOptions.RemoveEmptyEntries)
                ReDim bids(b.Length - 1)
                For i = 0 To b.Length - 1
                    bids(i) = getBearbeiterID(b(i), bearbeiterDT)
                    sw.WriteLine(getinsertSql(bids(i), Form1.vid))
                    Console.Write(Form1.vid & "/" & initial_ & "----")
                Next






                'sw.WriteLine(vid & "/" & ort & "----")

                'sizeSumme += fi.Length
                'TextBox1.Text = TextBox1.Text & ic & " " & Vorhabensmerkmal & " " & fi.Length & Environment.NewLine
                '   sw.WriteLine(TextBox1.Text)
                System.Windows.Forms.Application.DoEvents()
                'If ic = 1000 Then Exit For

            Next
            'TextBox1.Text = summe
            'sw.WriteLine(summe)
        End Using
        'MsgBox("anzahl:" & Environment.NewLine &
        '       dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
        '        ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        'sw.WriteLine("Vorhaben:" & Vorhaben & ", anzahl:" & Environment.NewLine &
        '       dt.Rows.Count & ", sizesumme: " & getFileSize4Length(sizeSumme) & Environment.NewLine &
        '        ", im schnitt: " & getFileSize4Length(sizeSumme / dt.Rows.Count))
        Try
            Process.Start(logfile)
        Catch ex As Exception
            l("fehler : " & ex.ToString)
        End Try
    End Sub

    Private Function getinsertSql(bearbeiterid As Integer, vid As String) As String
        Dim Sql = "INSERT INTO [dbo].[t47] ([VORGANGSID],[BEARBEITERID]) VALUES (" & vid & "," & bearbeiterid & ");" & Environment.NewLine

        Return Sql

    End Function

    Private Function getBearbeiterID(initial As String, bearbeiterDT As System.Data.DataTable) As Integer
        For i = 0 To bearbeiterDT.Rows.Count - 1
            If CStr(bearbeiterDT.Rows(i).Item("INITIAL_")).ToLower = initial Then
                Return bearbeiterDT.Rows(i).Item("BEARBEITERID")
            End If
        Next
        Return 0
    End Function

    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button12.Click

        'alle dokus auf vorhandensein prüfen
        Dim DT As System.Data.DataTable
        l("PDFumwandeln ")
        'Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\PDFlog" & Format(Now, "ddhhmmss") & ".txt"

        Dim dateifehlt As String = "\\file-paradigma\paradigma\test\thumbnails\dateifehlt_alle1" & Environment.UserName & ".txt"
        swfehlt = New IO.StreamWriter(dateifehlt)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now)

        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()


        If vid = "fehler" Then End
        Dim Sql As String
        Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  "  order by ort desc "
        DT = alleDokumentDatenHolen(Sql)
        'teil1 = pdf -----------------------------------------------

        l("vor pdfverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim eingang As Date
        Dim initial As String
        Dim fullfilename As String
        Dim beschreibung As String
        Dim eid As Integer = 0
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()

        l("PDFumwandeln 2 ")
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                l(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")

                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If
                'clsBlob.dokufull_speichern(ort, myoracle, Vorhabensmerkmal)
                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                Dim fi As New IO.FileInfo(inputfile.Replace(Chr(34), ""))
                If Not fi.Exists Then
                    swfehlt.WriteLine(vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext & ", " & inputfile & "")
                    Continue For
                Else

                End If
            Catch ex As Exception
                l("fehler2: " & ex.ToString)
                TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                       inputfile & Environment.NewLine &
                       vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                System.Windows.Forms.Application.DoEvents()
            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()
        Next
        If batchmode = True Then

        End If
        swfehlt.Close()
        l("dateifehlt  " & dateifehlt)
        Process.Start(dateifehlt)
    End Sub



    Private Function dateiImZielVerzLoeschen(strFile As String, quellstrDir As String, zieldir As String, ByRef zielname As String) As Boolean
        Dim qfile As New IO.FileInfo(strFile)
        Dim zielunterverzeichnis As String
        zielname = qfile.Name
        zielunterverzeichnis = qfile.DirectoryName
        zielunterverzeichnis = zielunterverzeichnis.Replace(quellstrDir, zieldir)
        zielname = zielunterverzeichnis & "\" & zielname
        Dim zfile As New IO.FileInfo(zielname)
        Try
            If zfile.Exists Then
                zfile.Delete()
            End If
            Return True
        Catch ex As Exception
            Debug.Print("fehler beim löschen: " & zielname)
            Return False
        End Try
    End Function
    Private Function worddateiAlsDocxSpeichern(strFile As String, quellDir As String, zieldir As String, zielname As String) As Boolean
        'clsWordTest.konvOneDoc2Docx(strFile, zielname)
        Return True
    End Function



    Private Sub Form1_Shown(sender As Object, e As EventArgs) Handles Me.Shown
        'IO.Directory.SetCurrentDirectory("L:\system\batch\margit")
        ''MessageBox.Show("You are in the Form.Shown event.")
        'If Environment.CommandLine.ToLower.Contains("batchmode=true") Then
        '   System.Windows.Forms.Application.DoEvents()
        '    batchmode = True
        '    PDFumwandeln()
        '    Button7.Text = "jetzt DOCXs"
        '    DOCXumwandeln(2113, False)
        '    BackColor = Color.Aquamarine
        '    '  MessageBox.Show("fertig")
        '    End
        'End If
    End Sub
    Private Sub Button13_Click(sender As Object, e As EventArgs) Handles Button13.Click
        'revisionssichere Dokumente zusätzlich nach BLOB sichern
        Dim DT As System.Data.DataTable
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim initial As String
        Dim fullfilename As String
        Dim eid As Integer
        l("revisionssicher ")
        Dim logfile As String = "C:\tempout\blob\in_" & Environment.UserName & ".txt"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)
        'outdir = "L:\cache\paradigma\thumbnails\"
        outdir = "C:\tempout\blob\"

        checkoutRoot = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\"
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()

        sw.WriteLine(vid)
        If vid = "fehler" Then End
        Dim Sql As String
        Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  " and (revisionssicher=1) order by ort desc "
        Sql = "SELECT * FROM dokumente " &
            " LEFT JOIN t08 " &
            " ON dokumente.DOKUMENTID = t08.DOKID " &
            " where  (dokid is null) and (revisionssicher=1) and lower(Vorhaben)<>'jpg' and lower(Vorhaben)<>'png'"
        DT = RevSicherdokumentDatenHolen(Sql)
        'teil1 = pdf -----------------------------------------------
        Dim igesamt As Integer = 0
        Dim ic As Integer = 0

        Dim myoracle As SqlClient.SqlConnection
        Dim beschreibung As String
        myoracle = getMSSQLCon()
        Dim eingang As Date
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                If igesamt > 500 Then
                    Debug.Print("top")
                End If
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                l(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")
                sw.WriteLine(vid & " did: " & CStr(dokumentid) & " " & ic & " (count: " & DT.Rows.Count & ")")
                If istFoto(dateinameext) Then
                    Continue For
                End If
                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If
                Dim blobid As Long
                blobid = clsBlob.db_speichern(inputfile, dokumentid, myoracle, eid, vid)

            Catch ex As Exception
                l("fehler1: " & ex.ToString)
            End Try
        Next
    End Sub

    Shared Function getMSSQLCon() As SqlClient.SqlConnection
        Dim myoracle As SqlClient.SqlConnection
        Dim host, datenbank, schema, tabelle, dbuser, dbpw, dbport As String
        host = "kh-w-sql02" : schema = "Paradigma" : dbuser = "sgis" : dbpw = "Grunt8-Cornhusk-Reporter"
        Dim conbuil As New SqlClient.SqlConnectionStringBuilder
        Dim v = "Data Source=" & host & ";User ID=" & dbuser & ";Password=" & dbpw & ";" +
                "Initial Catalog=" & schema & ";"

        myoracle = New SqlClient.SqlConnection(v)
        Return myoracle
    End Function

    Private Shared Function istFoto(dateinameext As String) As Boolean
        Return dateinameext.ToLower.EndsWith(".jpg") Or
                            dateinameext.ToLower.EndsWith(".jpeg") Or
                            dateinameext.ToLower.EndsWith(".png") Or
                            dateinameext.ToLower.EndsWith(".tif") Or
                            dateinameext.ToLower.EndsWith(".tiff")
    End Function

    Private Sub Button15_Click(sender As Object, e As EventArgs) Handles Button15.Click
        Dim DT As System.Data.DataTable
        Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnailsOOOO\dokufilesize_" & Format(Now, "ddhhmmss") & ".txt"
        'logfile = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\thumbnailer.log"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        'sw.WriteLine(Now)
        If vid = "fehler" Then End
        DT = alleDokumentDatenHolenohnemb()
        'DT = alleDokumentDatenHolen()
        l("vor prüfung")
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        Dim ic As Integer = 0
        Dim eid As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim str As String

        Dim initial As String
        '  Using sw As New IO.StreamWriter(logfile)
        Dim Sql As String
        getvidAufnahemdatum(DT, Sql)

        Dim altdatum As Date = Today
        Dim altvid As Integer = 0
        Dim days As Long
        'For i = 50000 To 1 Step -1
        '    If CStr(drr.Item("vid")) Then
        'Next
        For Each drr As DataRow In DT.Rows
            If CDate(drr.Item("aufnahme")) > altdatum Then
                Debug.Print("zualt " & drr.Item("vorgangsid") & " " & drr.Item("aufnahme"))
                ' Determine the number of days between the two dates.
                days = DateDiff(DateInterval.Day, drr.Item("aufnahme"), altdatum)
                If days > 1 Then
                    Debug.Print("zualt " & drr.Item("vorgangsid") & " " & drr.Item("aufnahme"))
                End If
            Else
                Debug.Print("istok " & drr.Item("vorgangsid") & " " & drr.Item("aufnahme"))

            End If
            altdatum = drr.Item("aufnahme")
            altvid = drr.Item("vorgangsid")
        Next
    End Sub

    Private Shared Sub getvidAufnahemdatum(ByRef DT As System.Data.DataTable, ByRef Sql As String)
        Try
            Sql = "SELECT  [VORGANGSID]    ,[aufnahme]" &
                "  FROM [Paradigma].[dbo].[t41]" &
                "  order by VORGANGSID desc "
            DT = getDT(Sql)
            l("nach getDT")

        Catch ex As Exception

        End Try
    End Sub



    Private Sub Button14_Click(sender As Object, e As EventArgs) Handles Button14.Click
        DokFileSize()
    End Sub
    Private Sub DokFileSize()
        Dim DT As System.Data.DataTable
        Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnailsOOOO\dokufilesize_" & Format(Now, "ddhhmmss") & ".txt"
        'logfile = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\thumbnailer.log"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        'sw.WriteLine(Now)
        If vid = "fehler" Then End
        DT = alleDokumentDatenHolenohnemb()
        'DT = alleDokumentDatenHolen()
        l("vor prüfung")
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        Dim ic As Integer = 0
        Dim eid As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim beschreibung As String
        Dim eingang As Date
        Dim str As String
        Dim fullfilename As String
        Dim initial As String
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                '   l(vid & " " & CStr(ort) & " " & ic & " (" & DT.Rows.Count & ")")
                '   sw.WriteLine(vid & " " & CStr(ort) & " " & ic & " (" & DT.Rows.Count & ")")
                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If
                If istRevisionssicher Then
                    If CheckBox1.Checked Then
                        inputFileReadonlysetzen(inputfile)
                    End If
                Else
                    If inputFileReadonlyEntfernen(inputfile) Then
                        icntREADONLYentfernt += 1
                        l("icntREADONLYentfernt: " & inputfile)
                    End If
                End If
                Dim fo As New IO.FileInfo(inputfile)
                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                If fo.Exists Then
                    str = GetFileSizeInMB(fo.FullName)
                    If str = "0" Then
                        'Continue For
                        str = "0,00001"
                    End If
                    sw.WriteLine("update dokumente set MB=" & str.Replace(",", ".") &
                         " where ort=" & dokumentid & ";")
                Else
                    Continue For
                    ic += 1
                    l("dokument fehlt: " & ic.ToString & Environment.NewLine & " " &
                                     inputfile & Environment.NewLine &
                                     vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")")
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                      inputfile & Environment.NewLine &
                      vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                      TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End If
            Catch ex As Exception
                l("fehler1: " & ex.ToString)
            End Try
        Next
        sw.Close()
        Debug.Print(icntREADONLYentfernt)
        Process.Start(logfile)
    End Sub
    Public Function GetFileSizeInMB(ByVal path As String) As Double
        Dim myFile As IO.FileInfo
        Dim mySize As Single
        Try
            myFile = New IO.FileInfo(path)
            If Not myFile.Exists Then
                mySize = 0
                Return 0
            Else
                mySize = myFile.Length
                Return Format(mySize / 1024 ^ 2, "###0.000") ' & " MB"
            End If
            'Select Case mySize 
            'Case 0 To 1023
            '    Return mySize & " Bytes"
            'Case 1024 To 1048575
            '    Return Format(mySize / 1024, "###0.00") & " KB"
            'Case 1048576 To 1043741824
            'Case Is > 1043741824
            '    Return Format(mySize / 1024 ^ 3, "###0.00") & " GB"
            'End Select
            myFile = Nothing
            Return "0 bytes"
        Catch ex As Exception
            Return "0 bytes"
        End Try
    End Function

    Private Sub Button16_Click(sender As Object, e As EventArgs) Handles Button16.Click
        fullpathdokumenteErzeugen()
        End
    End Sub

    Private Sub fullpathdokumenteErzeugen()
        Dim dateifehlt As String = "O:\UMWELT\B\Proumwelt_Migration\doku\auffueller" & Environment.UserName & ".log"
        dateifehlt = "O:\UMWELT\B\Proumwelt_Migration\doku\auffueller_undfehlendeDokus.log.log"
        dateifehlt = "T:\dokumente\auffueller_undfehlendeDokus.log.log"
        swfehlt = New IO.StreamWriter(dateifehlt)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now)
        ' S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        swfehlt.WriteLine("wechsel")
        dokumenteMitFullpathTabelleErstellen(swfehlt)

        swfehlt.Close()
        l("fertig  " & dateifehlt)
        Process.Start(dateifehlt)
    End Sub

    Private Sub S1020dokumenteMitFullpathTabelleErstellen(zieltabelle As String, swfehlt As IO.StreamWriter)
        'alle dokus auf vorhandensein prüfen
        Dim DT As System.Data.DataTable
        l("PDFumwandeln ")
        'Dim logfile As String = "\\file-paradigma\paradigma\test\thumbnails\PDFlog" & Format(Now, "ddhhmmss") & ".txt"


        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()

        swfehlt.WriteLine("Teil1 referenz  Dokumente ausschreiben ---------------------")
        If vid = "fehler" Then End

        Dim Sql As String

        ' 'alle vorgänge mit referenzfällen
        ' proVorgang:  referenzverwandte zum vorgang
        ' proVorgang:  alle referenzdokus zu einem vorgang
        Dim alleVorgaengeMitReferenzen As System.Data.DataTable
        Dim tempReferenzVorgaenge As System.Data.DataTable
        Dim tempREfDokumente As System.Data.DataTable
        Sql = "SELECT  [VORGANGSID]" &
                 " FROM [Paradigma].[dbo].[t44]" &
                 " where FREMDVORGANGSID in" &
                  "(" &
                 " SELECT   VORGANGSID" &
                 " FROM [Paradigma].[dbo].[VORGANG_T43] a, DOKUMENTE b" &
                 " where a.SACHGEBIETNR='1020'" &
                 " and a.VORGANGSID=b.VID" &
                 " ) order by vorgangsid desc"
        alleVorgaengeMitReferenzen = alleDokumentDatenHolen(Sql)
        ' proVorgang:  referenzverwandte zum vorgang
        ' proVorgang:  alle referenzdokus zu einem vorgang

        'Sql = "SELECT * FROM dokumentefull where   ort<2000000 and ort>0  and fullname is null " &
        '          "  order by ort desc "
        'DT = alleDokumentDatenHolen(Sql)
        'teil1 = pdf -----------------------------------------------

        l("vor pdfverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim eingang As Date
        Dim initial As String
        Dim eid As Integer = 0
        Dim fullfilename As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        '
        Dim beschreibung As String
        Dim aktVID As Integer = 0
        Dim fremdvorgangsid As Integer = 0
        Dim fremddokumentid As Integer = 0

        swfehlt.WriteLine("Teil1 alleVorgaengeMitReferenzen.Rows: " & alleVorgaengeMitReferenzen.Rows.Count.ToString)
        'Dim max As Integer
        'max = alleVorgaengeMitReferenzen.Rows.Count
        'max = 1000
        'swfehlt.WriteLine("Teit masx:" & max)
        Dim idok As Integer = 0
        For Each drr As DataRow In alleVorgaengeMitReferenzen.Rows
            Try
                igesamt += 1
                TextBox3.Text = aktVID & "  " & igesamt & " von " & alleVorgaengeMitReferenzen.Rows.Count
                TextBox2.Text = dateinameext
                System.Windows.Forms.Application.DoEvents()
                aktVID = CStr(drr.Item("VORGANGSID"))
                Sql = "  SELECT   FREMDVORGANGSID  FROM [Paradigma].[dbo].t44 a" &
                     " where     VORGANGSID= " & aktVID & "" &
                     " and FREMDVORGANGSID in (" &
                    "	 SELECT  VORGANGSID" &
                    "	  FROM [Paradigma].[dbo].[VORGANG_T43] b" &
                    "	  where  b.SACHGEBIETNR='1020' " &
                     " )"
                tempReferenzVorgaenge = alleDokumentDatenHolen(Sql)
                For Each fremdv As DataRow In tempReferenzVorgaenge.Rows
                    Try
                        '   igesamt += 1
                        fremdvorgangsid = CStr(fremdv.Item("FREMDVORGANGSID"))
                        Debug.Print(igesamt & ", " &
                                    alleVorgaengeMitReferenzen.Rows.Count.ToString & "/" &
                                    CStr(fremdv.Item("FREMDVORGANGSID")))

                        Sql = " Select distinct  b.*  " &
                                "   FROM [Paradigma].[dbo].[VORGANG_T43] a, DOKUMENTE b" &
                                "   where a.SACHGEBIETNR='1020'" &
                                "   and b.vid=" & fremdvorgangsid & " "
                        tempREfDokumente = alleDokumentDatenHolen(Sql)
                        For Each fremddokus As DataRow In tempREfDokumente.Rows
                            Try
                                fremddokumentid = CStr(fremddokus.Item("DOKUMENTID"))
                                Debug.Print(CStr(fremddokumentid))


                                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, fremddokus, dbdatum,
                                                         istRevisionssicher, initial, eid, beschreibung,
                                                eingang, fullfilename)
                                vid = aktVID
                                'l(vid & " " & CStr(ort) & " " & ic & " (" & DT.Rows.Count & ")")

                                If newsavemode Then
                                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                                Else
                                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                                End If

                                Dim fi As New IO.FileInfo(inputfile.Replace(Chr(34), ""))
                                If Not fi.Exists Then
                                    swfehlt.WriteLine(vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext & ", " & inputfile & "")
                                    Continue For
                                Else
                                    If clsBlob.dokufull_speichern(dokumentid, myoracle, inputfile, vid, zieltabelle) <> 0 Then
                                        MsgBox("Fehler")
                                    Else

                                    End If
                                End If
                                idok += 1
                                swfehlt.WriteLine(idok & " eingefügt/ref")
                            Catch ex3 As Exception
                                Debug.Print(ex3.ToString)
                            End Try
                            l(igesamt & " (" & alleVorgaengeMitReferenzen.Rows.Count & ") " & " aktvid: " & aktVID & " docid" & CStr(dokumentid) & " ")
                            Debug.Print(igesamt & " (" & alleVorgaengeMitReferenzen.Rows.Count & ") " & " aktvid: " & aktVID & " docid" & CStr(dokumentid) & " ")
                        Next
                    Catch ex2 As Exception
                        Debug.Print(ex2.ToString)
                    End Try
                Next
            Catch ex As Exception

                Debug.Print(ex.ToString)

            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()

        Next
        l("PDFumwandeln 2 ")

        If batchmode = True Then

        End If
        swfehlt.WriteLine(idok & " Teil1 fertig  --------------------- " & igesamt)
    End Sub
    Private Sub dokumenteMitFullpathTabelleErstellen(swfehlt As IO.StreamWriter)

        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        l("PDFumwandeln ")
        swfehlt.WriteLine("Teil2 normale Dokumente ausschreiben ---------------------")

        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        If vid = "fehler" Then End
        Dim Sql As String
        Sql = "SELECT * FROM dokumentefull where   dokumentid<20000000 and dokumentid>0  and fullname is null " &
                  "  order by dokumentid desc "
        Sql = "SELECT * FROM dokusmiteingang where   dokumentid<20000000 and dokumentid>0  and (tooltip ='' or    tooltip is null) " &
                  "  order by dokumentid desc "
        DT = alleDokumentDatenHolen(Sql)
        'teil1 = pdf -----------------------------------------------

        l("vor pdfverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim beschreibung As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim eingang As Date
        Dim initial As String
        Dim fullfilename As String
        Dim eid As Integer = 0
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        l("PDFumwandeln 2 ")
        l("PDFumwandeln 2 ")
        '  Using sw As New IO.StreamWriter(logfile)
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher, initial, eid,
                                 beschreibung, eingang, fullfilename)
                l(vid & " " & CStr(dokumentid) & " " & ic & " (" & DT.Rows.Count & ")")
                If dateinameext = "img_2925.jpg" Then
                    Debug.Print("stop")
                End If
                If newsavemode Then
                    inputfile = GetInputfilename(inndir, relativpfad, CInt(dokumentid))
                Else
                    inputfile = GetInputfile1Name(inndir, relativpfad, dateinameext)
                End If

                TextBox3.Text = igesamt & " von " & DT.Rows.Count
                System.Windows.Forms.Application.DoEvents()
                Dim fi As New IO.FileInfo(inputfile.Replace(Chr(34), ""))
                If Not fi.Exists Then
                    swfehlt.WriteLine("FEhlt: " & vid & "," & dokumentid & ", " & dbdatum & "," & initial & "," & dateinameext) '& ", " & Vorhabensmerkmal & "")
                    Continue For
                Else
                    'If clsBlob.dokufull_speichern(ort, myoracle, Vorhabensmerkmal, vid, zieltabelle) <> 0 Then
                    '    MsgBox("Fehler")
                    'Else

                    'End If
                    If clsBlob.saveDokumenteTooltip(dokumentid, myoracle, inputfile) <> 0 Then
                        'MsgBox("Fehler")
                    Else
                        'MsgBox("Fehler")
                    End If
                    idok += 1
                    If idok > maxobj Then Exit For
                    swfehlt.WriteLine(idok & " eingefügt/norm")
                End If
            Catch ex As Exception
                l("fehler2: " & ex.ToString)
                TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                       inputfile & Environment.NewLine &
                       vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                System.Windows.Forms.Application.DoEvents()
            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()
        Next
        If batchmode = True Then

        End If
        swfehlt.WriteLine(idok & "Teil2 fertig  --------------------- " & igesamt)
    End Sub

    Private Sub Button19_Click(sender As Object, e As EventArgs) Handles Button19.Click

        Dim dateifehlt As String = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\logs\referenzdokus" & Environment.UserName & ".log"
        dateifehlt = "O:\UMWELT\B\Proumwelt_Migration\dokumente\referenz\referenzdokus.log"
        dateifehlt = "t:\dokumente\referenz\referenzdokus.log"
        swfehlt = New IO.StreamWriter(dateifehlt)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now)
        MsgBox("Bitte zuerst die Tabelle DOKUFULLNAME  löschen oder leeren  delete   FROM [Paradigma].[dbo].[DOKUFULLNAME]")
        S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        swfehlt.WriteLine("feddich")
        'dokumenteMitFullpathTabelleErstellen(swfehlt) 
        swfehlt.Close()
        l("fertig  " & dateifehlt)
        Process.Start(dateifehlt)
        End
    End Sub

    Private Sub Button20_Click(sender As Object, e As EventArgs) Handles Button20.Click
        'Dim batchfile As String
        Dim puFehlt As String ' = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\logs\Dokumain.log"
        Dim puAusgabe As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\" & "dokumente" & ".csv"
        '   dateifehlt = "L:\system\batch\margit\auffueller" & Environment.UserName & ".log"

        '  swfehlt.WriteLine(Now)
        ' S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        ' swfehlt.WriteLine("wechsel")
        ' dokumenteMitFullpathTabelleErstellen(swfehlt)
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim untergrenze = 0
        If maxobj - 10000 < 0 Then
            untergrenze = 0
        Else
            If maxobj > 200000 Then
                untergrenze = 0
            Else

                untergrenze = maxobj - 10000
            End If
            'untergrenze = maxobj - 10000
        End If
#If DEBUG Then
        '  untergrenze = maxobj - 3
#End If
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'puFehlt = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\logs\" & "dokumente_ab_" & maxobj & ".log"
        'batchfile = "O:\UMWELT\B\Proumwelt_Migration\dokumente\main\dokumente_ab_" & maxobj & ".bat"
        'puFehlt = "O:\UMWELT\B\Proumwelt_Migration\dokumente\main\dokumente_ab_" & maxobj & ".log"
        'puFehlt = "\\kh-w-fs02\M\Proumwelt_Migration\dokumente\main\dokumente_ab_" & maxobj & ".log"


        'batchfile = "e:\Proumwelt\dokumente\main\dokumente_ab_" & maxobj & ".bat"
        '\\KH-W-FS02\Proumwelt_Migration
        'batchfile = "\\kh-w-fs02\Proumwelt_Migration\dokumente\main\dokumente_ab_" & maxobj & ".bat"
        puFehlt = "t:\dokumente\main\dokumente_ab_" & maxobj & ".log"


        'Dim batchstream = New IO.StreamWriter(batchfile)
        'batchstream.AutoFlush = True
        swfehlt = New IO.StreamWriter(puFehlt)
        swfehlt.AutoFlush = True
        'puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_ab_" & maxobj & ".csv"
        'puAusgabe = "O:\UMWELT\B\Proumwelt_Migration\dokumente\main\dokumentMain_ab_" & maxobj & ".xlsx"
        puAusgabe = "t:\dokumente\main\dokumentMain_ab_" & maxobj & ".xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))

        Sql = "SELECT * FROM [Paradigma].[dbo].[probaug_dokumente_vorgang]  order by dokumentid desc "
        Sql = "SELECT   *   FROM (select vid from [Paradigma].[dbo].[dokumentfullpath2] " &
              "union all  SELECT  vid from [Paradigma].[dbo].dokumente) as a order by dokumentid desc "

        'Sql = "SELECT  *   FROM " &
        '      "(select vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ from [Paradigma].[dbo].[dokumentfullpath2] " &
        'bis hierher sind das nur die refenezdokus

        '      "union all  " &
        '      "SELECT  vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ from [Paradigma].[dbo].dokumente) as a " &
        '      "where vid <" & maxobj & " and vid>" & untergrenze & " order by vid,checkindatum desc;"

        Sql = "SELECT  *   FROM " &
              "(select vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
              "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ from [Paradigma].[dbo].[dokumentfullpath2] " &
              "union all  " &
              "SELECT  vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
              "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ from [Paradigma].[dbo].dokumente) as a " &
              "where vid <" & maxobj & " and vid>" & untergrenze & " order by vid,checkindatum desc;"



        Sql = "SELECT  *   FROM " &
              "(select vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
              "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].[dokumentfullpath2] " &
              "union all  " &
              "SELECT  vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
              "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].DokusMitEingang) as a " &
              "where vid <=" & maxobj & " and vid>" & untergrenze & " order by vid,checkindatum desc;"


        'Sql = "SELECT  *   FROM " &
        '      "(select vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].[dokumentfullpath2] " &
        '      "union all  " &
        '      "SELECT  vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].DokusMitEingang) as a " &
        '      "where vid =78849  order by vid,checkindatum desc;"


        'Sql = "SELECT  *   FROM " &
        '      "(select vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].[dokumentfullpath2] " &
        '      "union all  " &
        '      "SELECT  vid,dokumentid,eid,relativpfad,dateinameext,newsavemode," &
        '      "checkindatum,initial_,revisionssicher,Beschreibung,tooltip,typ,eingang from [Paradigma].[dbo].DokusMitEingang) as a " &
        '      "where vid <" & 2000 & " and vid>" & 1860 & " order by vid,checkindatum desc;"

        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        Dim altunderledigtDokumente = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\erledigtUndAlt.txt"
        'MsgBox("max. objekte für test: " & maxobj)
        Dim dateiausgabe ' = "O:\UMWELT\B\Proumwelt_Migration\dokumente\files"
        'dateiausgabe = "e:\Proumwelt\dokumente\files"
        '
        dateiausgabe = "t:\dokumente\files"
        'dateiausgabe = "O:\UMWELT\B\Proumwelt_Migration\dokumente\files"

        '
        puAusgabe = "t:\dokumente\main\dokumentMain_ab_" & maxobj & ".xlsx"
        writeDokumentePU(puFehlt, puAusgabe, Sql, maxobj, dateiausgabe, altunderledigtDokumente, altpruefung:=False) ' "E:\proumwelt\dokmain"
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        'Process.Start(puAusgabe)
        '######


        'puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_referenz" & ".csv"
        puAusgabe = "O:\UMWELT\B\Proumwelt_Migration\dokumente\main\dokumente_referenz.xlsx"
        'puAusgabeStream = New IO.StreamWriter(puAusgabe)
        Sql = "SELECT * FROM [Paradigma].[dbo].[probaug_dokumente_referenz]  order by vid desc "
        TextBox1.Text = TextBox1.Text & Environment.NewLine & puAusgabe
        TextBox2.Text = TextBox2.Text & Environment.NewLine & Sql
        '   writeDokumentePU(puFehlt, puAusgabe, Sql, maxobj)
        'writeDokumentePU(batchstream, puFehlt, puAusgabe, Sql, maxobj, "O:\UMWELT\B\Proumwelt_Migration\dokumente\files", altunderledigtDokumente) ' "E:\proumwelt\dokmain"
        swfehlt.Close()
        l("fertig  " & puFehlt)

        'Process.Start(puAusgabe)

    End Sub

    Private Function setMaxObj(maxobj As Integer) As Integer
        If (TextBox4.Text) = "0" Or TextBox4.Text = "" Then
            maxobj = 100000
        Else
            If IsNumeric(TextBox4.Text) Then
                maxobj = CInt(TextBox4.Text)
            End If
        End If

        Return maxobj
    End Function

    Private Sub writeDokumentePU(puFehler As String, puAusgabe As String, sql As String,
                                 maxobj As Integer, outdirroot As String, altunderledigtDokumente As String,
                                 altpruefung As Boolean)
        '####
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        Dim row As Integer = 2
        Dim schreib = 0
        Dim fii As FileInfo
        TextBox1.Text = "writeDokumentePU" & Environment.NewLine & "Grunddaten einlesen"

        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= " fertig"
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        'puAusgabeStream.AutoFlush = True
        'ausgabeAntragsteller.WriteLine(Now)
        l("PDFumwandeln ")
        swfehlt.WriteLine("Teil2 normale Dokumente ausschreiben ---------------------")

        'inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        ' Dim outdirROOT = "E:\proumwelt\dokmain"
        If vid = "fehler" Then End

        DT = alleDokumentDatenHolen(sql)

        l("vor csvverarbeiten")
        Dim mediencenterOrdner As String = "Bilder"
        Dim igesamt As Integer = 0
        Dim relativpfad, dateinameext, typ, dokumentid, bearbeiterid As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim initial As String
        Dim beschreibung As String
        Dim eingang As Date
        Dim eid As String = 0
        Dim myoracle As SqlClient.SqlConnection
        Dim existiertschon As Boolean = False
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim alt As New List(Of String)
        If altpruefung Then
            alt = altunderledigtDokumenteEinlesen(altunderledigtDokumente)
        End If
        'Dim row As New Text.StringBuilder
        'Dim block As New Text.StringBuilder 
        'Dim blockMAX As Int16 = 50
        'Dim iblock As Int16 = 0
        Dim fullfilename As String
        Dim t As String = ";"
        l("PDFumwandeln 2 ")
        '  Using sw As New IO.StreamWriter(logfile)
        bearbeiterid = 0
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")
            'kopfzeile

            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "datum"
            ws.Cells("e1").Value = "oberbegriff"
            ws.Cells("f1").Value = "bezeichnung"
            ws.Cells("g1").Value = "relativer pfad"
            ws.Cells("h1").Value = "ordner im mc"
            ws.Cells("i1").Value = "dokumentid"
            ws.Cells("j1").Value = "revisionssicher"
            Dim vorhanden As Boolean
            Dim neuEingang As String
            Dim newdir As String
            Dim erfolg As Boolean
            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1
                    vid = ""
                    DbMetaDatenDokumentHolen(vid, relativpfad, dateinameext, typ, newsavemode, dokumentid, drr, dbdatum, istRevisionssicher,
                                         initial, eid,
                                 beschreibung, eingang, fullfilename)

                    If vid = String.Empty Then
                        Continue For
                    End If
                    If beschreibung Is Nothing OrElse beschreibung.Trim = String.Empty Then
                        fii = New IO.FileInfo(dateinameext)
                        beschreibung = fii.Name.Trim
                    End If
#If debug Then

                    If dokumentid <> 608951 Then
                    Continue For
                    End If
                    'If dateinameext = "img_2934.jpg" Then
                    '    Debug.Print("vid 78849")
                    'End If
#End If
                    neuEingang = getNeueingang4vid(vid)
                    If neuEingang = String.Empty Then
                        'keine grunddaten gefunden upps
                        l(vid & " keine grunddaten gefunden upps ")
                        Continue For
                    End If
                    If altpruefung Then
                        If alt.Contains(vid) Then
                            'nicht kopiert
                            Debug.Print("kein eintrag in xls und kein eintrag in die batch-copierdatei")
                            Continue For
                        End If
                    End If
                    'If fullfilename.Contains("?") Then
                    '    fullfilename = fullfilename.Replace("?", "F")
                    '    l(vid & " ?????? " & fullfilename)
                    'End If
                    If dateinameext.Contains("?") Then
                        dateinameext = cleanString(dateinameext.Replace("?", "_"))
                        l(vid & " ?????? " & dateinameext)
                    End If
                    If dateinameext.Contains(";") Then
                        dateinameext = cleanString(dateinameext.Replace(";", ""))
                        l(vid & " ; " & dateinameext)
                    End If
                    If dateinameext.Contains(",") Then
                        dateinameext = cleanString(dateinameext.Replace(",", ""))
                        l(vid & " , " & dateinameext)
                    End If
                    If dateinameext.Contains("&") Then
                        dateinameext = cleanString(dateinameext.Replace("&", "u"))
                        l(vid & " u " & dateinameext)
                    End If
                    If fullfilename = String.Empty Then
                        l("fehler bei fullfilename ist leer: " & vid & "/" & dokumentid & ", " & dbdatum & ", " & initial & ", " & dateinameext)
                        Continue For
                    End If

                    'dateiUmkopieren
                    newdir = IO.Path.Combine(outdirroot, eingang.ToString("yyyy"))
                    If Not IO.Directory.Exists(newdir) Then
                        IO.Directory.CreateDirectory(newdir)
                    End If
                    newdir = IO.Path.Combine(newdir, vid)
                    If Not IO.Directory.Exists(newdir) Then
                        IO.Directory.CreateDirectory(newdir)
                    End If
                    newdir = IO.Path.Combine(newdir, dokumentid)
                    If Not IO.Directory.Exists(newdir) Then
                        IO.Directory.CreateDirectory(newdir)
                    End If
                    Dim ts = dbdatum.ToString("yyyyMMdd_hhmmss") & "_"
                    newdir = IO.Path.Combine(newdir, ts & "_" & dateinameext)

                    Dim fo As New IO.FileInfo(newdir)
                    existiertschon = fo.Exists
                    'existiertschon = False
                    If existiertschon Then
                        'mit eintrag  in die xls 
                        'kein eintrag in die batch-copierdatei
                    Else
                        'mit eintrag  in die xls 
                        'mit eintrag in die batch-copierdatei
                        Try
                            IO.File.Copy(fullfilename, newdir, False)
                        Catch ex As Exception
                            MsgBox("fehler bei copy: " & ex.ToString & Environment.NewLine &
                                Now.ToLongTimeString & Environment.NewLine &
                                   "weiter mit leertaste")
                        End Try
                        Debug.Print(fullfilename)
                        Debug.Print(newdir)
                        'batchfile.WriteLine("copy " & Chr(34) & fullfilename & Chr(34) & " " & Chr(34) & newdir & Chr(34))
                        'batchfile.WriteLine("rem cnt  " & igesamt & " " & DT.Rows.Count)
                        schreib += 1
                    End If
                    mediencenterOrdner = "Dokumente"
                    If isBilder(fullfilename) Then mediencenterOrdner = "Bilder"
                    If isEmail(fullfilename) Then mediencenterOrdner = "Posteingang"

                    TextBox3.Text = vid & ", " & igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ] schreib=" & schreib
                    System.Windows.Forms.Application.DoEvents()
                    'zeilebilden
                    ws.Cells("A" & row).Value = vid
                    ws.Cells("b" & row).Value = neuEingang 'neueingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = ""
                    ws.Cells("d" & row).Value = dbdatum.ToString("dd.MM.yyyy")
                    ws.Cells("e" & row).Value = clsString.removeSemikolon(typ.ToLower.Trim)
                    ws.Cells("f" & row).Value = (cleanString(beschreibung))
                    ws.Cells("g" & row).Value = clsString.removeSemikolon(newdir)
                    'ws.Cells("h" & row).Value = dbdatum.ToString("yyyyMMdd") & "_" & cleanString(dateinameext).Trim
                    ws.Cells("h" & row).Value = mediencenterOrdner 'dbdatum.ToString("yyyyMMdd") & "_" & cleanString(dateinameext).Trim
                    ws.Cells("i" & row).Value = ""
                    ws.Cells("j" & row).Value = CInt(istRevisionssicher)

                    idok += 1
                    row += 1
                    'If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = idok.ToString & " " & ex.ToString & Environment.NewLine & " " &
                       fullfilename & Environment.NewLine &
                       vid & "/" & dokumentid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'batchfile.WriteLine("pause ")
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt & ", neu ausgeschrieben: " & schreib)
        l("fertig  " & puFehler)
    End Sub

    Private Function getNeueingang4vid(vid As String) As String
        Try
            If grunddaten Is Nothing Then
                Return ""
            End If
            For Each eintrag As PrimeKey In grunddaten
                If eintrag.az = vid Then
                    Return eintrag.jahr
                End If
            Next
            Return ""
        Catch ex As Exception
            MsgBox("istvorhanden  Fehler beim Testen von " & vid & vbCrLf &
           ex.Message)
            Return ""
        End Try
    End Function

    Private Function isEmail(fullfilename As String) As Boolean
        Try
            If fullfilename.ToLower.EndsWith(".msg") Or fullfilename.ToLower.EndsWith(".eml") Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function

    Private Function isBilder(fullfilename As String) As Boolean
        Try
            If fullfilename.ToLower.EndsWith(".jpg") Or fullfilename.ToLower.EndsWith(".jpeg") Or fullfilename.ToLower.EndsWith(".png") Or fullfilename.ToLower.EndsWith(".tif") Or fullfilename.ToLower.EndsWith(".tiff") Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function

    Private Function altunderledigtDokumenteEinlesen(altunderledigtDokumente As String) As List(Of String)
        Try
            Dim liste As List(Of String) = IO.File.ReadAllLines(altunderledigtDokumente).ToList()
            Return liste
        Catch ex As Exception
            l("fehler in altunderledigtDokumenteEinlesen   " & ex.ToString)
            Return Nothing
        End Try
    End Function
    Private Function cleanStringMitZeilenUmbruch(Text As String) As String
        Try
            If Text Is Nothing Then Text = " "
            Text = Text.Replace(Chr(34), " ")
            Text = Text.Replace(";", "_")
            'Text = Text.Replace(vbCrLf, vbCrLf)
            Text = clsString.noWhiteSpace(Text, " ")
            Return Text.Trim
        Catch ex As Exception
            Return "clean_error"
        End Try
    End Function
    Private Function cleanString(Text As String) As String
        Try
            If Text Is Nothing Then Text = " "
            Text = Text.Replace(Chr(34), " ")
            Text = Text.Replace("?", "_")
            Text = Text.Replace("|", "_")
            Text = Text.Replace(";", "_")
            Text = Text.Replace(vbCrLf, "")
            Text = clsString.noWhiteSpace(Text, " ")
            Return Text.Trim
        Catch ex As Exception
            Return "clean_error"
        End Try
    End Function

    Private Function csvzeileSpeichern(zeile As String, puausgabestream As IO.StreamWriter) As Boolean
        Try
            puausgabestream.WriteLine(zeile)
            Return True
        Catch ex As Exception
            Debug.Print("error " & ex.ToString)
            Return False
        End Try
    End Function
    ' Funktion zum Escapen von CSV-Feldern
    Function CSVFormat(text As String) As String
        If text Is Nothing Then text = ""
        If text.Contains(";") OrElse text.Contains("""") OrElse text.Contains(vbCrLf) Then
            ' Doppelte Anführungszeichen verdoppeln
            text = text.Replace("""", """""")

            ' In doppelte Anführungszeichen einschließen
            text = $"""{text}"""
        End If
        Return text
    End Function

    Private Sub Button21_Click(sender As Object, e As EventArgs) Handles Button21.Click

        stammdaten()
    End Sub
    Private Sub stammdaten()
        'probaugstammdaten
        Dim puFehler As String = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\grunddaten.log"
        Dim puAusgabe As String '= "e:\proumwelt\xls\" & "grunddaten" & ".xlsx"
        'puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\grunddaten.xlsx"
        'puAusgabe = "e:\proumwelt\xls\grunddaten.xlsx"
        'puAusgabe = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\grunddaten.xlsx"
        puAusgabe = "t:\grunddaten.xlsx"

        puFehler = "t:\grunddaten\grunddaten.log"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 1000
        maxobj = setMaxObj(maxobj)

        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        Sql = "SELECT * FROM [Paradigma].[dbo].[stammdaten_tutti] " &
            " where vorgangsid< " & maxobj &
            " order by vorgangsid desc  "

        Sql = "SELECT  b.*, s.* " &
            " From [Paradigma].[dbo].[BEARBEITER_T5] b " &
            " right OUTER Join [Paradigma].[dbo].[stammdaten_tutti] s " &
            " On b.bearbeiterid = s.bearbeiterid " &
            " Order By vorgangsid desc  ;"
        '" where vorgangsid>70000 " &

        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        writeStammdatenPU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln, swfehlt, rohausgabe:=False)
        System.Diagnostics.Process.Start("explorer", puFehler)
        System.Diagnostics.Process.Start("explorer", puAusgabe) '"e:\proumwelt\xls\grunddaten.xlsx")
        End
    End Sub
    Public Class zeile

        Public paradigmaSGNR As String
        Public PUsachgebiet As String
        Public Verfahrensart As String
        Public vorhaben As String
        Public bezeichnung As String

    End Class
    Private Sub getCollection(sgfile As String, swfehlt As IO.StreamWriter, coll As List(Of zeile))
        Dim tmpstream As StreamReader = File.OpenText(sgfile)
        Dim strlines() As String
        Dim p() As String
        'Dim sachgebietCollection As New List(Of row)
        Dim row As New zeile
        Dim num_rows
        Dim icnt As Integer
        Try
            strlines = tmpstream.ReadToEnd().Split(Environment.NewLine)
            num_rows = UBound(strlines)
            For x = 1 To num_rows - 1
                row = New zeile
                strlines(x) = strlines(x).Replace(vbCrLf, "").Replace(vbLf, "")
                p = (strlines(x)).Split(";")

                row.paradigmaSGNR = p(0).Trim
                row.PUsachgebiet = p(1).Trim
                row.Verfahrensart = p(2).Trim
                row.vorhaben = p(3).Trim
                row.bezeichnung = p(5).Trim


                If row.paradigmaSGNR.ToLower.Contains("x") Then Continue For
                If row.paradigmaSGNR.Count < 4 Then

                    swfehlt.WriteLine(x & " row.paradigmaSGNR.Count < 4 ")
                End If

                If row.Verfahrensart.Trim.Count < 3 Then
                    swfehlt.WriteLine(row.paradigmaSGNR & "  Verfahrensart fehlt . => ignore " & x)
                    Continue For
                End If
                If row.vorhaben.Trim.Count < 3 Then
                    swfehlt.WriteLine(row.paradigmaSGNR & "  vorhaben fehlt . => ignore" & x)
                    Continue For
                End If
                icnt += 1
                coll.Add(row)
                'dictionary.Add(cleanString(p(0)), cleanString(p(1)))
                Debug.Print("")

            Next
            Debug.Print("")
        Catch ex As Exception
            l("error " & ex.ToString)
        End Try

    End Sub

    Private Sub writeStammdatenPU(puFehler As String, puAusgabe As String, sql As String,
                                  maxobj As Integer, umlautwandeln As Boolean, swfehlt As IO.StreamWriter,
                                  rohausgabe As Boolean)
        Dim DT, alleVIDmitVerwandten, alleFremdvorgaengeMitSGNR As System.Data.DataTable
        Dim idok As Integer = 0
        swfehlt.WriteLine("writeStammdatenPU---")
        Dim sgfile As String
        'sgfile = "E:\proumwelt\s2.txt"
        sgfile = "T:\HILFS_TABELLEN\SachgebieteTEST.csv"
        Dim kontrolldatei = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\Grundaten_gueltigeSGnummern.txt"
        Dim abgewiesendat = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\Grundaten_abgewieseneVorgaenge.txt"
        Dim gueltigeVorgaenge = "O:\UMWELT\B\Proumwelt_Migration\grunddaten\Grundaten_gueltigeVorgaenge.txt"

        kontrolldatei = "t:\grunddaten\Grundaten_gueltigeSGnummern.txt"
        abgewiesendat = "t:\grunddaten\Grundaten_abgewieseneVorgaenge.txt"
        gueltigeVorgaenge = "t:\grunddaten\Grundaten_gueltigeVorgaenge.txt"
        Dim erledigtUndAlt = "t:\grunddaten\erledigtUndAlt.txt"
        Dim kontrollstream As New IO.StreamWriter(kontrolldatei)
        Dim geloeschteVorgaengeStream As New IO.StreamWriter(abgewiesendat)
        Dim gueltigeVorgaengeStream As New IO.StreamWriter(gueltigeVorgaenge)
        Dim erledigtUndAltStream As New IO.StreamWriter(erledigtUndAlt)
        gueltigeVorgaengeStream.AutoFlush = True
        geloeschteVorgaengeStream.AutoFlush = True
        erledigtUndAltStream.AutoFlush = True
        kontrollstream.AutoFlush = True

        TextBox1.Text += Environment.NewLine & "sgfile: " & sgfile
        Dim sachgebietCollection As New List(Of zeile)
        If rohausgabe Then
        Else
            getCollection(sgfile, swfehlt, sachgebietCollection)
            writeCollectionKontrollfile(kontrollstream, sachgebietCollection)
            kontrollstream.Close()
        End If
        '########################  raumbezugabstrakt  ############
        Dim sql_Raumbezugabstrakt = "SELECT vorgangsid, CONCAT('(', [TITEL], ', ', [ABSTRACT], ', ', [FREITEXT], '. ', [FLAECHEQM], ' qm)')  as RaumbezugabstraktText_spalteV " &
                                        "FROM [Paradigma].[dbo].[raumbezugplus]  " &
                                        "WHERE [FREITEXT] <> '' " &
                                        "ORDER BY [VORGANGSID] DESC;"
        Dim RaumbezugabstraktText_spalteV As String
        Dim raumbezugDT As System.Data.DataTable
        raumbezugDT = alleDokumentDatenHolen(sql_Raumbezugabstrakt)


        'illegale #########################################
        Dim sql_illegale = "SELECT * FROM [Paradigma].[dbo].[t17] " & " order by vorgangsid desc  "
        Dim illStatus, illText As String
        Dim illegaleDT As System.Data.DataTable
        illegaleDT = alleDokumentDatenHolen(sql_illegale)
        '#########################################
        Dim sql_natureg = "SELECT   [VORGANGSID] ,     [NUMMER]      ,[ART]      ,[TYP]      ,[BESCHREIBUNG]      ,[QUELLE]      ,[TS]     ,[NOTIZ]      " &
                            ",[MASSNAHMENNR]" &
                            " FROM [Paradigma].[dbo].[NATUREG]  order by ts desc"
        Dim naturegStatus, naturegText As String
        Dim naturegDT As System.Data.DataTable
        naturegDT = alleDokumentDatenHolen(sql_natureg)
        '#########################################

        DT = alleDokumentDatenHolen(sql)
        sql = "Select s.[VORGANGSID] ,[FREMDVORGANGSID] " &
                     "From [Paradigma].[dbo].[stammdaten_tutti]  s, [Paradigma].[dbo].[verwandte_t44] v " &
                     " where s.VORGANGSID = v.VORGANGSID  " &
                     " order by s.vorgangsid desc  "
        alleVIDmitVerwandten = alleDokumentDatenHolen(sql)
        sql = "Select distinct  s.[VORGANGSID] ,v.FREMDVORGANGSID     ,  s.[SACHGEBIETNR]" &
                 " FROM [Paradigma].[dbo].[VORGANG_T43] As s,  [Paradigma].[dbo].[verwandte_t44] v " &
                 " where v.FREMDVORGANGSID=s.VORGANGSID  " &
                 " order by  s.VORGANGSID desc"
        alleFremdvorgaengeMitSGNR = alleDokumentDatenHolen(sql)
        Dim tcount As Integer = 0
        Dim sgnr As String = ""
        Dim az2 As String = ""
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim PUsachgebiet, Verfahrensart, Vorhaben, Bezeichnung, Vorhabensmerkmal, Notiz, sachbearbeiter As String
        Dim newsavemode As Boolean
        Dim verwandteString As String
        Dim istRevisionssicher As Boolean
        Dim dbdatum, hauptaktenjahr As Date
        Dim Hauptaktenzeichen, stotitel As String
        Dim beschreibung As String
        Dim eingang, antrag, vollstaendig As Date ', bescheid,abgeschlossen As Date
        Dim eingangS, antragS, vollstaendigS, bescheidS, abgeschlossenDatumString As String
        Dim dokuskip As Integer = 0
        Dim aktenstandort As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim zeile As New Text.StringBuilder
        Dim fullfilename As String
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        Dim row As Integer = 1
        Dim test As Integer
        Dim zusatz1, zusatz2, zusatz3 As String
        l("stammdaten")

        ' Lizenz kontext (erforderlich ab EPPlus 5)
        'ExcelPackage.LicenseContext = LicenseContext.NonCommercial
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        ' Neues Excel-Dokument
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")

            ' Kopfzeile
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "fachschale"
            ws.Cells("e1").Value = "bezeichnung"
            ws.Cells("f1").Value = "datum eingang"
            ws.Cells("g1").Value = "datum antrag"
            ws.Cells("h1").Value = "datum vollständig"
            ws.Cells("i1").Value = "datum bescheid"
            ws.Cells("j1").Value = "datum abgeschlossen"
            ws.Cells("k1").Value = "aktenstandort"
            ws.Cells("l1").Value = "aktenstandortSachbearb"

            ws.Cells("m1").Value = "PUsachgebiet".Trim("-")
            ws.Cells("n1").Value = "verfahrensart".Trim("-")
            ws.Cells("o1").Value = "vorhaben".Trim("-")
            ws.Cells("p1").Value = "vorhmerkmal".Trim("-")
            ws.Cells("q1").Value = "ZusSachbearbeiter"
            ws.Cells("r1").Value = "Objektnummer"
            ws.Cells("s1").Value = "hauptaz"
            ws.Cells("t1").Value = "hauptazjahr"
            ws.Cells("u1").Value = "hauptaktObergr"
            ws.Cells("v1").Value = "notiz"
            ws.Cells("w1").Value = "ZusatzZ1"
            ws.Cells("x1").Value = "ZusatzZ2"
            ws.Cells("y1").Value = "ZusatzZ3"
            ws.Cells("z1").Value = "dokuskip"
            Dim jump = 0

            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1

                    vid = CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSID")))
#If DEBUG Then

                    If vid <> 31576 Then
                        'Continue For
                    Else
                        Debug.Print("")
                    End If
#End If
                    eingang = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))
                    'Bezeichnung = cleanString(makeStammBezeichnung(CStr(clsDBtools.fieldvalue(drr.Item("SACHGEBIETSTEXT"))),
                    '                                               CStr(clsDBtools.fieldvalue(drr.Item("PARAGRAF"))),
                    '                                               CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSGEGENSTAND"))),
                    '                                               CStr(clsDBtools.fieldvalue(drr.Item("az2")))))

                    Bezeichnung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("beschreibung"))))
                    If Bezeichnung.Length < 3 Or Bezeichnung Is Nothing Then
                        Bezeichnung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("az2"))))
                        If Bezeichnung.Length < 3 Or Bezeichnung Is Nothing Then
                            igesamt -= 1
                            geloeschteVorgaengeStream.WriteLine("Keine bezeichnung az2 is null: " & vid & ";" & sgnr & ";" & az2) ' & ";" & str.pAlt & ";" &)
                            Continue For
                        End If
                    End If


                    az2 = CStr(clsDBtools.fieldvalue(drr.Item("az2")))
                    eingang = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))
                    antrag = CDate(clsDBtools.fieldvalueDate(drr.Item("aufnahme")))
                    vollstaendigS = "" '"CDate(clsDBtools.fieldvalueDate(drr.Item("LETZTEBEARBEITUNG")))
                    bescheidS = "" '"CDate(clsDBtools.fieldvalueDate(drr.Item("aufnahme")))
                    abgeschlossenDatumString = makeAbgeschlossen(CDate(clsDBtools.fieldvalueDate(drr.Item("LETZTEBEARBEITUNG"))),
                                                      CStr(clsDBtools.fieldvalue(drr.Item("erledigt")))) 'falls erledigt
                    'dokuskip = makeDokuskip(CDate(clsDBtools.fieldvalueDate(drr.Item("LETZTEBEARBEITUNG"))),
                    '                        CDate(clsDBtools.fieldvalueDate(drr.Item("AUFNAHME"))),
                    '                                  CStr(clsDBtools.fieldvalue(drr.Item("erledigt"))))
                    dokuskip = 0
                    aktenstandort = CStr(clsDBtools.fieldvalue(drr.Item("STORAUMNR")))
                    stotitel = CStr(clsDBtools.fieldvalue(drr.Item("STOTITEL"))).Trim

                    sgnr = clsDBtools.fieldvalue(drr.Item("SACHGEBIETNR"))
                    Weber142Minus(tcount, sgnr, swfehlt, az2)

                    If sgnr.Length = 3 Then sgnr = sgnr & "0"
                    If sgnr.Length = 2 Then sgnr = sgnr & "00"
                    If sgnr.Length = 1 Then sgnr = sgnr & "000"
                    'If vid = 78849 Then
                    '    Debug.Print("")
                    'End If
                    'gisMapping(sgnr, test)  
                    If dokuskip > 0 Then
                        erledigtUndAltStream.WriteLine(vid, ";", sgnr)
                    End If

                    If rohausgabe Then
                        Verfahrensart = sgnr
                        Vorhaben = sgnr
                        Vorhabensmerkmal = sgnr
                    Else
                        getVerfahrensartUndVorhaben(sgnr, PUsachgebiet, Verfahrensart, Vorhaben, Vorhabensmerkmal, sachgebietCollection)
                    End If

                    If Verfahrensart = "????" Or Vorhaben = "????" Then
                        Verfahrensart = "9999"
                        Vorhaben = "9999"
                        geloeschteVorgaengeStream.WriteLine("Keine verfahrensart/vorhaben: " & vid & ";" & sgnr & ";" & az2) ' & ";" & str.pAlt & ";" &)
                        Continue For
                    End If



                    '#########################################################################
                    gueltigeVorgaengeStream.WriteLine(vid & ";" & az2 & ";" & eingang.ToString("yyyy"))
                    row += 1
                    'PUsachgebiet = "67" & sgnr.Substring(0, 1) '& "-" & PUsachgebiet   leider nicht machbar

                    'sachbearbeiter = CStr(clsDBtools.fieldvalue(drr.Item("bearbeiter"))) ' & "," & CStr(clsDBtools.fieldvalue(drr.Item("weiterebearb")))
                    sachbearbeiter = CStr(clsDBtools.fieldvalue(drr.Item("kuerzel1"))) ' & "," & CStr(clsDBtools.fieldvalue(drr.Item("weiterebearb")))
                    Hauptaktenzeichen = ""
                    'hauptaktenjahr = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))
                    geschlossen = CStr(clsDBtools.fieldvalue(drr.Item("erledigt")))


                    'raumbezugabstrakt
                    RaumbezugabstraktText_spalteV = ""
                    Dim raumbezugtreffer() As DataRow = raumbezugDT.Select("VORGANGSID = '" & vid & "'")
                    If raumbezugtreffer.Length > 0 Then
                        For i = 0 To raumbezugtreffer.Length - 1
                            Debug.Print("")
                            RaumbezugabstraktText_spalteV = RaumbezugabstraktText_spalteV & ", " & cleanString(raumbezugtreffer(i)("RaumbezugabstraktText_spalteV").ToString())
                            Debug.Print("")
                            'RaumbezugabstraktText_spalteV = cleanString(RaumbezugabstraktText_spalteV) 
                        Next
                    Else
                        RaumbezugabstraktText_spalteV = ""
                    End If
                    verwandteString = makeVerwandteString(vid, alleVIDmitVerwandten, alleFremdvorgaengeMitSGNR, jump).Trim
                    If verwandteString = "(Verwandte:" Then
                        verwandteString = ""
                    Else
                        verwandteString = verwandteString.Trim & ")"
                    End If
                    'If vid = 48217 Then
                    '    Debug.Print("")
                    'End If
                    If verwandteString.Count > 2 Then
                        Debug.Print("")
                    End If
                    'Notiz = cleanString(makeStammNotiz(CStr(clsDBtools.fieldvalue(drr.Item("az2"))),
                    '                                   CStr(clsDBtools.fieldvalue(drr.Item("altaz"))),
                    '                                   CStr(clsDBtools.fieldvalue(drr.Item("internenr"))),
                    '                                   CStr(clsDBtools.fieldvalue(drr.Item("beschreibung"))),
                    '                                    verwandteString, vid))
                    Notiz = cleanString(makeStammNotiz(CStr(clsDBtools.fieldvalue(drr.Item("az2"))),
                                                       CStr(clsDBtools.fieldvalue(drr.Item("altaz"))),
                                                       CStr(clsDBtools.fieldvalue(drr.Item("internenr"))),
                                                       CStr(clsDBtools.fieldvalue(drr.Item("beschreibung"))),
                                                        verwandteString, vid, stotitel,
                                                        CStr(clsDBtools.fieldvalue(drr.Item("bemerkung"))))) 'beschreibung hab ich in der funktion ausgeschaltet
                    Notiz = Notiz & " " & cleanString(makeStammBezeichnung(CStr(clsDBtools.fieldvalue(drr.Item("SACHGEBIETSTEXT"))),
                                                 CStr(clsDBtools.fieldvalue(drr.Item("PARAGRAF"))),
                                                 CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSGEGENSTAND"))),
                                                 CStr(clsDBtools.fieldvalue(drr.Item("az2"))))) 'az2 wird nicht verwendet
                    Notiz = Notiz.Trim
                    'natureg
                    Dim naturegresult As String = ""
                    If Verfahrensart.StartsWith("3") Then
                        ' In der DataTable nach derselben VorgangsID suchen
                        Dim treffer() As DataRow = naturegDT.Select("VORGANGSID = '" & vid & "'")

                        If treffer.Length > 0 Then
                            naturegresult = " (Natureg: "
                            naturegresult = naturegresult & "Natnr: " & treffer(0)("Nummer").ToString()
                            naturegresult = naturegresult & ",Typ: " & treffer(0)("Typ").ToString()
                            naturegresult = naturegresult & ",Qul: " & treffer(0)("Quelle").ToString()
                            naturegresult = naturegresult & ",Maßn: " & treffer(0)("MASSNAHMENNR").ToString()
                            naturegresult = naturegresult & ",Beschr: " & treffer(0)("beschreibung").ToString()
                            naturegresult = naturegresult & ",Notiz: " & treffer(0)("notiz").ToString()
                            naturegresult = naturegresult & ")"
                            Notiz = Notiz & naturegresult
                        End If

                    Else
                        naturegresult = ""
                    End If
                    'illegale
                    If sgnr = "3307" Then
                        Debug.Print("")
                        If getIllegaleHuette(vid, illegaleDT, illStatus, illText) Then
                            Notiz = Notiz & " (ill.: " & illText & ") "
                            Vorhabensmerkmal = illStatus + 100
                            Verfahrensart = "305"
                        End If
                    Else
                        Vorhabensmerkmal = "999"
                    End If
                    'If verwandteString.Count > 0 Then
                    '    Notiz = Notiz & verwandteString & ") "
                    'End If
                    zusatz1 = az2 '.Substring(0, 16) 'vid 'CStr(clsDBtools.fieldvalue(drr.Item("az2")))
                    zusatz2 = CStr(clsDBtools.fieldvalue(drr.Item("bemerkung")))
                    zusatz3 = "" ' CStr(clsDBtools.fieldvalue(drr.Item("probaugaz")))
                    If clsDBtools.fieldvalue(drr.Item("probaugaz")) = String.Empty Then
                        zusatz3 = ""
                    Else
                        zusatz3 = "(Aaz: " & CStr(clsDBtools.fieldvalue(drr.Item("probaugaz"))) & ")"
                    End If
                    zusatz3 = zusatz3 & " " & Notiz

                    If umlautwandeln Then
                        sgnr = clsString.removeSemikolon(sgnr)
                        Hauptaktenzeichen = clsString.removeSemikolon(Hauptaktenzeichen)
                        geschlossen = clsString.removeSemikolon(geschlossen)
                        Bezeichnung = clsString.removeSemikolon(Bezeichnung)
                        aktenstandort = clsString.removeSemikolon(aktenstandort)
                        PUsachgebiet = clsString.removeSemikolon(PUsachgebiet)
                        Verfahrensart = clsString.removeSemikolon(Verfahrensart)
                        Vorhaben = clsString.removeSemikolon(Vorhaben)
                        Vorhabensmerkmal = clsString.removeSemikolon(Vorhabensmerkmal)
                        sachbearbeiter = clsString.removeSemikolon(sachbearbeiter)
                        Notiz = clsString.removeSemikolon(Notiz)
                        ' Bezeichnung = clsString.umlaut2ue(Bezeichnung)
                    End If

                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]"
                    System.Windows.Forms.Application.DoEvents()
                    ' Datenzeilen 
                    ws.Cells("A" & row).Value = vid 'az2
                    ws.Cells("b" & row).Value = eingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = "~"
                    ws.Cells("d" & row).Value = "Proumwelt"
                    ws.Cells("e" & row).Value = Bezeichnung '& " / " & cleanString(Notiz)
                    ws.Cells("f" & row).Value = eingang.ToString("dd.MM.yyyy")
                    ws.Cells("g" & row).Value = antrag.ToString("dd.MM.yyyy")
                    ws.Cells("h" & row).Value = vollstaendigS '.ToString("dd.MM.yyyy")
                    ws.Cells("i" & row).Value = bescheidS '.ToString("dd.MM.yyyy")
                    ws.Cells("j" & row).Value = abgeschlossenDatumString '.ToString("dd.MM.yyyy")
                    ws.Cells("k" & row).Value = aktenstandort
                    ws.Cells("m" & row).Value = PUsachgebiet
                    ws.Cells("n" & row).Value = Verfahrensart.TrimEnd("-")
                    ws.Cells("o" & row).Value = Vorhaben 'Vorhaben.TrimEnd("-")
                    ws.Cells("p" & row).Value = Vorhabensmerkmal.TrimEnd("-").TrimEnd(";").TrimEnd(",")
                    ws.Cells("q" & row).Value = sachbearbeiter.TrimEnd("-").TrimEnd(";").TrimEnd(",")
                    ws.Cells("s" & row).Value = Hauptaktenzeichen
                    ws.Cells("t" & row).Value = "" 'hauptaktenjahr.ToString("dd.MM.yyyy")
                    ws.Cells("v" & row).Value = RaumbezugabstraktText_spalteV 'verwandteString  'spalte v heisst NOTIZ im original
                    ws.Cells("w" & row).Value = cleanString(zusatz1) 'w=zusatz1
                    ws.Cells("x" & row).Value = cleanString(zusatz2) 'x=zusatz2
                    ws.Cells("y" & row).Value = cleanString(zusatz3) 'y=zusatz3
                    ws.Cells("z" & row).Value = (dokuskip)

                    idok += 1
                    If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                           Vorhabensmerkmal & Environment.NewLine &
                           vid & "/" & Bezeichnung & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                    row -= 1
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt & ", tcount: " & tcount)

            ' Datei speichern
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
            geloeschteVorgaengeStream.Close()
            Process.Start(abgewiesendat)
            Process.Start(kontrolldatei)
            Process.Start(gueltigeVorgaenge)
        End Using
        l("fertig  " & puFehler)
    End Sub

    Private Function getIllegaleHuette(vid As String, illegaleDT As System.Data.DataTable, ByRef illStatus As String, ByRef illText As String) As Boolean
        l("getIllegaleHuette  " & vid)
        Dim statustext, gebietstext, raeumungstyptext As String
        Try
            For i = 0 To illegaleDT.Rows.Count - 1
                If illegaleDT.Rows(i).Item("vorgangsid").ToString = vid Then
                    illStatus = illegaleDT.Rows(i).Item("status").ToString
                    Select Case illStatus
                        Case illStatus = ""
                            statustext = "0"
                        Case "1"
                            statustext = "planmäßig"
                        Case "2"
                            statustext = "laufend"
                        Case "3"
                            statustext = "erledigt"
                        Case "4"
                            statustext = "recherche"
                        Case Else
                            statustext = "0"
                    End Select
                    Select Case illegaleDT.Rows(i).Item("gebiet").ToString
                        Case "0"
                            gebietstext = ""
                        Case "1"
                            gebietstext = "Außenbereich"
                        Case "2"
                            gebietstext = "LSG Kreis Offenbach"
                        Case "3"
                            gebietstext = "LSG Hess. Mainauen"
                        Case "4"
                            gebietstext = "LSG Zellerbruch"
                        Case "5"
                            gebietstext = "NSG"
                        Case Else
                            gebietstext = ""
                    End Select
                    Select Case illegaleDT.Rows(i).Item("raeumungstyp").ToString
                        Case "0"
                            raeumungstyptext = ""
                        Case "1"
                            raeumungstyptext = "freiwillig"
                        Case "2"
                            raeumungstyptext = "Abräumvertrag"
                        Case "3"
                            raeumungstyptext = "Rechtsstreit"
                        Case Else
                            raeumungstyptext = ""
                    End Select

                    illText = "stat:" & statustext & ",gebiet:" & gebietstext & ",räumtyp:" & raeumungstyptext &
                       ",anhöD: " & clsDBtools.fieldvalueDate(illegaleDT.Rows(i).Item("anhoerung")).ToString("yyyy-MM-dd").Replace("1900-01-01", "") &
                       ",räumBis: " & clsDBtools.fieldvalueDate(illegaleDT.Rows(i).Item("raeumungbisdatum")).ToString("yyyy-MM-dd").Replace("1900-01-01", "") &
                       ",räumD: " & clsDBtools.fieldvalueDate(illegaleDT.Rows(i).Item("raeumung")).ToString("yyyy-MM-dd").Replace("1900-01-01", "") &
                       ",verfD: " & clsDBtools.fieldvalueDate(illegaleDT.Rows(i).Item("verfuegung")).ToString("yyyy-MM-dd").Replace("1900-01-01", "") &
                       ",erledigt: " & clsDBtools.fieldvalueDate(illegaleDT.Rows(i).Item("fallerledigt")).ToString("yyyy-MM-dd").Replace("1900-01-01", "") &
                       ",verm: " & illegaleDT.Rows(i).Item("vermerk").ToString &
                       ",qu: " & illegaleDT.Rows(i).Item("quelle").ToString()
                    Return True
                End If
            Next
            Return False
            l("nichts gefunden")
        Catch ex As Exception
            l("getIllegaleHuette fehler  " & ex.ToString)
            Return False
        End Try
    End Function

    'Private Function makeDokuskip(letztebearbeitung As Date, aufnahme As Date, erledigt As String) As Integer
    '    Try

    '        If letztebearbeitung <= Today.AddYears(-10) And aufnahme <= Today.AddYears(-10) Then
    '            If erledigt = "1" Then
    '                Return 1 'doku kann übersprungen werden, da erledigt und älter als 10 Jahre
    '            Else
    '                Return 0 'doku könnte übersprungen werden, da älter als 10 Jahre, aber nicht erledigt
    '            End If
    '        Else
    '            Return 0 'doku nicht überspringen, da jünger als 10 Jahre
    '        End If

    '    Catch ex As Exception
    '        l("fehler inmakeDokuskip  " & ex.ToString)
    '        Return 0
    '    End Try
    'End Function

    Private Shared Sub writeCollectionKontrollfile(kontrollfile As StreamWriter, coll As List(Of zeile))
        For Each str As zeile In coll
            kontrollfile.WriteLine(str.paradigmaSGNR & ";" & str.Verfahrensart & ";" & str.vorhaben & ";" & str.bezeichnung) ' & ";" & str.pAlt & ";" &)
        Next
    End Sub

    Private Sub getVerfahrensartUndVorhaben(sgnr As String, ByRef PUsachgebiet As String, ByRef verfahrensart As String, ByRef vorhaben As String, ByRef vorhabensmerkmal As String, coll As List(Of zeile))
        Dim dummy As String
        Try
            For Each item As zeile In coll
                dummy = item.paradigmaSGNR.Trim
                If item.paradigmaSGNR.Trim = sgnr Then
                    PUsachgebiet = item.PUsachgebiet
                    verfahrensart = item.Verfahrensart
                    vorhaben = item.vorhaben
                    vorhabensmerkmal = "999"
                    Exit Sub
                End If
            Next
            Debug.Print("nicht gefunden")
            verfahrensart = "????"
            vorhaben = "????"
        Catch ex As Exception
            l("getVerfahrensartUndVorhaben  " & ex.ToString)
        End Try
    End Sub

    Private Shared Sub Weber142Minus(ByRef tcount As Integer, ByRef sgnr As String, swfehlt As IO.StreamWriter, az2 As String)
        Try
            If sgnr.Count < 4 Then
                Debug.Print("")
                swfehlt.WriteLine("plösser <4: " & sgnr)
                sgnr = "9999" '"1101"
                If az2.ToLower.Contains("-plöb") Or
                       az2.ToLower.Contains("-klib") Or
                       az2.ToLower.EndsWith("-kl") Or
                       az2.ToLower.EndsWith("-pl") Then
                    sgnr = "9999" '"5333"
                    Exit Sub
                End If
                If az2.ToLower.Contains("-webs") Or
                       az2.ToLower.Contains("-resl") Or
                       az2.ToLower.EndsWith("-we") Or
                       az2.ToLower.EndsWith("-re") Then
                    sgnr = "9999" '"4000"
                    Exit Sub
                End If
                If az2.ToLower.Contains("-gaig") Or
                    az2.ToLower.Contains("-schu") Or
                    az2.ToLower.Contains("-rotv") Or
                    az2.ToLower.Contains("-maup") Or
                    az2.ToLower.EndsWith("-ri") Or
                    az2.ToLower.EndsWith("-di") Or
                    az2.ToLower.EndsWith("-ja") Or
                    az2.ToLower.EndsWith("-ro") Or
                    az2.ToLower.EndsWith("-gg") Or
                    az2.ToLower.EndsWith("-sm") Then
                    sgnr = "9999" '"3017"
                    Exit Sub
                End If
            End If
            If sgnr.Trim.Substring(3, 1) = "-" Then
                swfehlt.WriteLine("Weber142Minus: " & sgnr)
                If sgnr.Contains("142-") Then
                    Debug.Print("")
                Else
                    Debug.Print("")
                End If
                tcount += 1
                sgnr = "9999" '"4000"
            End If

        Catch ex As Exception
            Debug.Print(ex.ToString)
        End Try
    End Sub

    Private Shared Sub gisMapping(ByRef sgnr As String, ByRef test As Integer)
        If IsNumeric(sgnr) Then
            test = CInt(sgnr)
            If test > 1999 And test < 3000 Then '1030
                sgnr = "1030"
            End If
        End If
    End Sub

    Private Function makeVerwandteString(vid As String, alleVIDmitVerwandten As System.Data.DataTable, alleFremdvorgaengeMitSGNR As System.Data.DataTable, ByRef jump As Integer) As String
        Dim verw As String
        Dim summe As New Text.StringBuilder
        Dim sachg As String
        summe.Append("(Verwandte: ")
        Try
            For i = jump To alleVIDmitVerwandten.Rows.Count - 1
                If CStr(clsDBtools.fieldvalue(alleVIDmitVerwandten(i).Item("VORGANGSID"))) < vid Then
                    jump = i - 10
                    If jump < 1 Then jump = 0
                    If summe.ToString = ",Verwandte: " Then
                        Return " "
                    Else
                        Return summe.ToString
                    End If
                End If
                If vid <> CStr(clsDBtools.fieldvalue(alleVIDmitVerwandten(i).Item("VORGANGSID"))) Then
                    Continue For
                End If

                Debug.Print("treffer")
                'verw = CStr(clsDBtools.fieldvalue(alleVIDmitVerwandten(i).Item("VORGANGSID")))
                verw = CStr(clsDBtools.fieldvalue(alleVIDmitVerwandten(i).Item("FREMDVORGANGSID")))
                sachg = getsachgebiet4Fremdvorgangsid(verw, alleFremdvorgaengeMitSGNR)
                summe.Append(verw & "-" & sachg & " ")
            Next
            If summe.ToString = ",Verwandte-Sachgebiet: " Then
                Return " "
            Else
                Return summe.ToString
            End If
        Catch ex As Exception
            l("error  " & ex.ToString)
            Return "error makeVerwandteString"
        End Try
    End Function

    Private Function getsachgebiet4Fremdvorgangsid(verw As String, alleFremdvorgaengeMitSGNR As System.Data.DataTable) As String
        Dim sachg As String
        Try
            For i = 0 To alleFremdvorgaengeMitSGNR.Rows.Count - 1
                If verw = CStr(clsDBtools.fieldvalue(alleFremdvorgaengeMitSGNR(i).Item("VORGANGSID"))) Then
                    Debug.Print("treffer")
                    sachg = CStr(clsDBtools.fieldvalue(alleFremdvorgaengeMitSGNR(i).Item("SACHGEBIETNR")))
                    Return sachg
                End If
            Next

            Return sachg
        Catch ex As Exception
            l("error  " & ex.ToString)
            Return "error getsachgebiet4Fremdvorgangsid"
        End Try
    End Function

    Private Function makeAbgeschlossen([date] As Date, erledigt As String) As String
        Try
            If erledigt = 1 Then
                Return [date].ToString("dd.MM.yyyy")
            Else
                Return "" '"CDate("")
            End If
        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "error"
        End Try
    End Function

    Private Function makeSachgebiet(sachgebietnr As String, sachgebiettext As String, modus As Integer) As String
        Dim t As Char = ","
        Dim a() As String
        Try
            sachgebietnr = Trim(sachgebietnr)
            sachgebiettext = Trim(sachgebiettext)
            sachgebiettext = sachgebiettext.Replace(sachgebietnr, "")
            If sachgebietnr.Contains("-") Then 'wasserbehörde
                'a = sachgebietnr.Split("-"c)
                If modus = "1" Then
                    If sachgebietnr.Substring(0, 1) Then
                        Return "4-Wasser und Bodenschutz"
                    End If
                Else
                    Return sachgebietnr & " - " & sachgebiettext
                End If
            End If
            If sachgebietnr.Count < 4 Then
                Return sachgebietnr & " - " & sachgebiettext
            End If
            If sachgebietnr.Count = 4 Then
                'normalfall
                If modus = "1" Then
                    Select Case sachgebietnr.Substring(0, 1)
                        Case "1"
                            Return "1-FD Umwelt Allgemein"
                        Case "2"
                            Return "2-Grafische Datenverarbeitung"
                        Case "3"
                            Return "3-Naturschutz"
                        Case "4"
                            Return "4-Wasser und Bodenschutz"
                        Case "5"
                            Return "5-Immissionsschutz"
                        Case "6"
                            Return "6-Umweltschutz"
                        Case "7"
                            Return "7-Abfallwirtschaft"
                        Case Else
                            Return sachgebietnr
                    End Select
                    Return sachgebietnr & " - " & sachgebiettext
                End If
                If modus = "2" Then
                    Return sachgebietnr.Substring(1, 1) '& " - " & sachgebiettext
                End If
                If modus = "3" Then
                    Return sachgebietnr.Substring(2, 1) '& " - " & sachgebiettext
                End If
                If modus = "4" Then
                    Return sachgebietnr.Substring(3, 1) & " - " & sachgebiettext
                End If
            End If
            l("oooo")
        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "error"
        End Try
    End Function

    Private Function makeStammNotiz(az As String, altaz As String, interne As String, beschreibung As String, verw As String, vid As String, stotitel As String, bemerkung As String) As String
        Dim t As Char = " "
        Dim ret As String = ""
        Try
            az = az.Trim
            altaz = altaz.Trim
            interne = interne.Trim
            beschreibung = beschreibung.Trim
            beschreibung = "" ' kommt schon woanders hin
            bemerkung = bemerkung.Trim
            'If vid = 44124 Then
            '    Debug.Print("bemeerkung " & bemerkung)
            'End If
            If altaz.Length < 1 Then
                altaz = ""
            Else
                altaz = " AltAz: " & altaz
            End If
            If interne.Length < 1 Then
                interne = ""
            Else
                interne = " IntNr: " & interne
            End If
            'Return az & altaz & interne & t & " " & beschreibung & " " & verw & "#" & vid & "#"
            Return altaz & interne & t & " " & beschreibung & " " & stotitel & " " & verw

        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "error"
        End Try
    End Function

    Private Function makeStammBezeichnung(sgtext As String, paragraf As String, vgGegenstand As String, az As String) As String
        Dim t As Char = ","
        Dim ret As String = ""
        Try
            sgtext = Trim(sgtext)
            paragraf = Trim(paragraf)
            vgGegenstand = Trim(vgGegenstand)
            If paragraf.Length < 1 Then
                paragraf = ""
            Else
                paragraf = t & " §: " & paragraf
            End If
            ret = sgtext & paragraf & t & " " & vgGegenstand '& " (" & az & ")"
            Return ret
        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "error"
        End Try
    End Function

    Private Sub Button22_Click(sender As Object, e As EventArgs) Handles Button22.Click
        'adresse
        'Dim puFehler As String = "O:\UMWELT\B\Proumwelt_Migration\lageadresse\LageAdresse.log"
        'Dim puAusgabe As String = "O:\UMWELT\B\Proumwelt_Migration\lageadresse\LageAdresse.xlsx"
        Dim puFehler As String = "t:\lageadresse\LageAdresse.log"
        Dim puAusgabe As String = "t:\LageAdresse.xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Sql = "SELECT  *  FROM [Paradigma].[dbo].[PA_SEKID2VID] c inner join [Paradigma].[dbo].PARAADRESSE a  " &
               "     ON c.SEKID = a.ID  " &
               "     order by VORGANGSID desc "
        Sql = "select * from  [Paradigma].[dbo].[PA_mitRH]      order by VORGANGSID desc "
        Sql = "select * from Pa_mitRH as a, raumbezug as r " &
                "where a.id=r.sekid  and typ=1	order by vid desc"  ' bitte ordnung einbauen

        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)

        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        writeAdresseausgabePU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        swfehlt.Dispose()
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        End
    End Sub

    Private Sub writeAdresseausgabePU(puFehler As String, puAusgabe As String, sql As String,
                                      maxobj As Integer, umlautwandeln As Boolean)
        Dim DT As System.Data.DataTable
        TextBox1.Text = "writeDokumentePU" & Environment.NewLine & "Grunddaten einlesen"

        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= " fertig"
        Dim idok As Integer = 0
        'puAusgabeStream.AutoFlush = True
        swfehlt.WriteLine("writeStammdatenPU---")
        DT = alleDokumentDatenHolen(sql)

        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim ortsteil, strasse, gemeindenr, ort, nummer, freitext, funktion, strcode, ost, nord, abstrakt, fs As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, hauptaktenjahr As Date
        Dim spalte1, neueingang As String
        Dim veraltet As String
        Dim eingang, antrag, vollstaendig, bescheid, abgeschlossen As Date
        Dim aktenstandort As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        'Dim row As New Text.StringBuilder
        Dim fullfilename As String
        Dim t As String = ";"
        Dim row As Integer = 1
        Dim geschlossen As String = "0"
        l("stammdaten")
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        ' Neues Excel-Dokument
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")
            'kopfzeile

            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "Ort"
            ws.Cells("e1").Value = "Ortsteil"
            ws.Cells("f1").Value = "Strasse"
            ws.Cells("g1").Value = "hausnummer"
            ws.Cells("h1").Value = "veraltet"
            ws.Cells("i1").Value = "gemeindenr"
            ws.Cells("j1").Value = "strassencode"
            ws.Cells("k1").Value = "rechtswert"
            ws.Cells("l1").Value = "hochwert"

            ws.Cells("m1").Value = "funktion".Trim("-")
            ws.Cells("n1").Value = "freitext".Trim("-")
            ws.Cells("o1").Value = "abstract".Trim("-")
            ws.Cells("p1").Value = "fs".Trim("-")
            'row.Append("az" & t) '       
            'row.Append("jahr" & t) '     
            'row.Append("Ort" & t) '      
            'row.Append("Ortsteil" & t) ' 
            'row.Append("Strasse" & t) '  
            'row.Append("nr" & t) '       
            'row.Append("veraltet" & t) '
            'row.Append("spalte1" & t) '
            'row.Append("gemeindenr" & t)
            'row.Append("strassencode" & t) ' 
            'row.Append("rechtswert" & t)
            'row.Append("hochwert" & t) '
            'row.Append("initial_1" & t) '
            'row.Append("abteilung" & t) '
            'row.Append("abstract" & t) 'telefon
            'row.Append("initial_2" & t) 'fs 

            For Each drr As DataRow In DT.Rows
                Try
                    row += 1
                    igesamt += 1
                    vid = CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSID")))
                    eingang = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))

                    neueingang = getNeueingang4vid(vid)
                    If neueingang = String.Empty Then
                        'keine grunddaten gefunden upps
                        l(vid & "lageadr keine grunddaten gefunden upps " & vid)
                        Continue For
                    End If


                    ort = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("gemeindetext"))))
                    ortsteil = ""
                    strasse = (clsDBtools.fieldvalue(drr.Item("strassenname")))
                    nummer = CStr(clsDBtools.fieldvalue(drr.Item("hausnrkombi")))
                    veraltet = ""
                    spalte1 = ""
                    gemeindenr = CStr(clsDBtools.fieldvalue(drr.Item("gemeindenr")))
                    strcode = CStr(clsDBtools.fieldvalue(drr.Item("strcode")))
                    ost = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rechts"))))
                    nord = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("hoch"))))
                    funktion = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("titel"))))
                    freitext = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("freitext"))))
                    abstrakt = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("abstract"))))
                    fs = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fs"))))


                    If umlautwandeln Then
                        strasse = clsString.removeSemikolon(strasse)
                        nummer = clsString.removeSemikolon(nummer)
                        gemeindenr = clsString.removeSemikolon(gemeindenr)

                        ort = clsString.removeSemikolon(ort)
                        funktion = clsString.removeSemikolon(funktion)
                        freitext = clsString.removeSemikolon(freitext)
                        abstrakt = clsString.removeSemikolon(abstrakt)

                    End If
                    If ort = "Mühlheim" Then
                        ort = "Mühlheim am Main"
                    End If

                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]"
                    System.Windows.Forms.Application.DoEvents()
                    'zeilebilden
                    ws.Cells("A" & row).Value = vid
                    'row.Append(vid & t) 'Az

                    ws.Cells("b" & row).Value = eingang.ToString("yyyy")
                    'row.Append(neueingang.ToString("yyyy") & t) 'jahr

                    ws.Cells("c" & row).Value = "" 'obergruppe 

                    ws.Cells("d" & row).Value = ort
                    'row.Append(ort & t) ' 

                    ws.Cells("e" & row).Value = ortsteil
                    'row.Append(ortsteil & t) ' 

                    ws.Cells("f" & row).Value = strasse
                    'row.Append(strasse & t) '

                    ws.Cells("g" & row).Value = nummer
                    'row.Append(nummer & t) ' 
                    ws.Cells("h" & row).Value = veraltet
                    'row.Append(veraltet & t) ' 

                    ws.Cells("i" & row).Value = gemeindenr
                    'row.Append(gemeindenr & t) '    
                    ws.Cells("j" & row).Value = strcode
                    'row.Append(strcode & t) '
                    ws.Cells("k" & row).Value = ost
                    'row.Append(ost & t) ' 
                    ws.Cells("l" & row).Value = nord
                    'row.Append(nord & t) '  
                    ws.Cells("m" & row).Value = funktion
                    'row.Append(funktion & t) ' 
                    ws.Cells("n" & row).Value = freitext
                    'row.Append(freitext & t) ' 
                    ws.Cells("o" & row).Value = abstrakt
                    'row.Append(abstrakt & t) '     
                    ws.Cells("p" & row).Value = fs
                    'row.Append(fs & t) ' 

                    'If csvzeileSpeichern(row.ToString, puAusgabeStream) Then

                    '    row.Clear()
                    'Else
                    '    Debug.Print("oooo")
                    'End If
                    idok += 1
                    If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                              Environment.NewLine &
                           vid & "/" & ort & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(ws.ToString, ausgabeAntragsteller)
            'row.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        '####
        'swfehlt.Close()
        l("fertig  " & puFehler)
        ' Process.Start(puFehlt)
    End Sub

    Private Sub Button26_Click(sender As Object, e As EventArgs) Handles Button26.Click
        'kataster 
        'Dim puFehler As String = "O:\UMWELT\B\Proumwelt_Migration\kataster\kataster.log"
        'Dim puAusgabe As String = "O:\UMWELT\B\Proumwelt_Migration\kataster\kataster.xlsx"
        Dim puFehler As String = "t:\kataster\kataster.log"
        Dim puAusgabe As String = "t:\kataster.xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        Sql = "select * from PF_mitRH as a, raumbezug as r  where a.id=r.sekid and typ=2      order by vid desc  "
        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        'writeAdresseausgabePU(puFehlt, ausgabeAntragsteller, Sql, maxobj)
        writeKatasterausgabePU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        swfehlt.Dispose()
        End
    End Sub

    Private Sub writeKatasterausgabePU(puFehler As String, puAusgabe As String, sql As String,
                                       maxobj As Integer, umlautwandeln As Boolean)
        TextBox1.Text = "writeKatasterausgabePU" & Environment.NewLine & "Grunddaten einlesen"
        Dim gemparms As New clsGemarkungsParams

        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= "grunddaten gelesen fertig"


        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        'puAusgabeStream.AutoFlush = True
        swfehlt.WriteLine("writeKatasterausgabePU---")
        DT = alleDokumentDatenHolen(sql)

        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim gemarkung, flur, flurstueck, ost, nord, freitext, funktion, gemcode, abstrakt, FS, flaecheqm As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, hauptaktenjahr As Date
        Dim spalte1, bauort As String
        Dim veraltet As String
        Dim eingang, antrag, vollstaendig, bescheid, abgeschlossen As Date
        Dim aktenstandort As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim neueingang As String
        Dim zeile As New Text.StringBuilder
        Dim fullfilename As String
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        l("writeKatasterausgabePU")
        Dim row As Integer = 1
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        ' Neues Excel-Dokument
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")

            ' Kopfzeile
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "gemarkung"
            ws.Cells("e1").Value = "flur"
            ws.Cells("f1").Value = "flurstück"
            ws.Cells("g1").Value = "ost"
            ws.Cells("h1").Value = "nord"
            ws.Cells("i1").Value = "veraltet"
            ws.Cells("j1").Value = "funktion"
            ws.Cells("k1").Value = "bauort"
            ws.Cells("l1").Value = "abstrakt"
            ws.Cells("m1").Value = "gemcode"
            ws.Cells("n1").Value = "fs"
            ws.Cells("o1").Value = "flaeche"
            'kopfzeile
            'row.Append("az" & t) '     vid   
            'row.Append("jahr" & t) '     datum
            'row.Append("Gemarkung" & t) '  gemarkungstext    
            'row.Append("nachname" & t) '  nachname
            'row.Append("vorname" & t) '  znkombi
            'row.Append("ostwert" & t) '   rechts    
            'row.Append("nordwert" & t) ' hoch
            'row.Append("veraltet" & t) '
            'row.Append("spalte1" & t)
            'row.Append("spalte2" & t) ' 
            'row.Append("initial_1" & t) 'titel
            'row.Append("abteilung" & t) 'abteilung
            'row.Append("abstract" & t) 'telefon
            'row.Append("gemarkungscode" & t) 'fax
            'row.Append("initial_2" & t) 'fs
            'row.Append("flaeche" & t) 'flaecheqm
            'ws.Append("Funktion" & t) ' 
            'ws.Append("Freitext" & t) ' 
            'csvzeileSpeichern(row.ToString, puAusgabeStream) : row.Clear()

            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1
                    row += 1
                    vid = CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSID")))
                    eingang = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))

                    neueingang = getNeueingang4vid(vid)
                    If neueingang = String.Empty Then
                        'keine grunddaten gefunden upps
                        l(vid & " keine grunddaten gefunden upps  kataster")
                        igesamt -= 1
                        row -= 1
                        Continue For
                    End If


                    gemarkung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("gemarkungstext"))))
                    If gemarkung = String.Empty Then
                        igesamt -= 1
                        row -= 1
                        Continue For
                    End If

                    'If gemparms.gemarkungstext2gemeindetext(gemarkung.ToString) <> "ERROR" Then

                    bauort = gemparms.gemarkungstext2gemeindetext(gemarkung.ToString)
                    'Else
                    '    bauort = "Dietzenbach000"
                    'End If



                    flur = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("flur"))))
                    flurstueck = cleanString((clsDBtools.fieldvalue(drr.Item("znkombi"))))
                    ost = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rechts"))))
                    nord = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("hoch"))))

                    spalte1 = ""
                    spalte1 = ""
                    funktion = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("titel"))))
                    freitext = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("freitext"))))
                    abstrakt = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("abstract"))))
                    gemcode = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("gemcode"))))
                    FS = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fs"))))
                    flaecheqm = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("flaecheqm"))))
                    If umlautwandeln Then
                        'gemarkung = clsString.umlaut2ue(gemarkung)
                        funktion = clsString.umlaut2ue(funktion)
                        freitext = clsString.umlaut2ue(freitext)
                        abstrakt = clsString.umlaut2ue(abstrakt)
                    End If
                    If gemarkung = "mühlheim" Then
                        gemarkung = "mühlheim am main"
                    End If
                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]"
                    System.Windows.Forms.Application.DoEvents()
                    'zeilebilden

                    ws.Cells("A" & row).Value = vid
                    ws.Cells("b" & row).Value = neueingang ' neueingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = ""


                    'row.Append(vid & t) 'Az
                    'row.Append(neueingang.ToString("yyyy") & t) 'jahr 
                    ws.Cells("d" & row).Value = gemarkung
                    'row.Append(gemarkung & t) ' 
                    ws.Cells("e" & row).Value = flur
                    'row.Append(flur & t)
                    ws.Cells("f" & row).Value = flurstueck ' 
                    'row.Append(flurstueck & t)
                    ws.Cells("g" & row).Value = ost ' 
                    'row.Append(ost & t)
                    ws.Cells("h" & row).Value = nord ' 
                    'row.Append(nord & t)
                    ws.Cells("i" & row).Value = "" ' veraltet
                    'row.Append(spalte1 & t) 
                    ws.Cells("j" & row).Value = funktion ' 
                    'row.Append(funktion & t)
                    ws.Cells("k" & row).Value = bauort ' 
                    'row.Append(freitext & t)
                    ws.Cells("l" & row).Value = abstrakt ' 
                    'row.Append(abstrakt & t)
                    ws.Cells("m" & row).Value = gemcode '    
                    'row.Append(gemcode & t)
                    ws.Cells("n" & row).Value = FS '    
                    'row.Append(FS & t) '    
                    ws.Cells("o" & row).Value = flaecheqm
                    idok += 1
                    If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " & Environment.NewLine &
                           vid & "/" & vid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(ws.ToString, ausgabeAntragsteller)
            zeile.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        '####
        'swfehlt.Close()
        l("fertig  " & puFehler)
        ' Process.Start(puFehlt)

    End Sub

    Private Sub Button23_Click(sender As Object, e As EventArgs) Handles Button23.Click
        'beteiligte 2_stakeholder 
        Dim puFehler As String = "t:\stakeholder\stakeholder" & ".log"
        Dim puAusgabe As String = "t:\stakeholder" & ".csv"
        Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        puAusgabeStream.AutoFlush = True
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Sql = "select * FROM [Paradigma].[dbo].[STAKEHOLDER]    order by rolle desc  "
        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'writeKatasterausgabePU(puFehlt, puAusgabe, Sql, maxobj)
        'writeAntragstellerausgabePU()
        writeStakeholderAusgabePU(puFehler, puAusgabeStream, Sql, maxobj)
        puAusgabeStream.Close()
        puAusgabeStream.Dispose()
        System.Diagnostics.Process.Start("explorer", "t:\stakeholder\")
        swfehlt.Dispose()
        End
    End Sub
    Private Sub Button25_Click(sender As Object, e As EventArgs) Handles Button25.Click
        'wiedervorlagen
        Dim puFehler As String = "t:\wiedervorlage\wiedervorlagen.log"
        Dim puAusgabe As String = "t:\wiedervorlagen.xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Sql = "select DATUM,TODO,w.BEMERKUNG,w.TS,w.VORGANGSID,w.ERLEDIGTAM,w.ERLEDIGT,w.BEARBEITER,w.WARTENAUF,w.BEARBEITERID," &
                    "t.EINGANG as teingang " &
              "From [Paradigma].[dbo].[WIEDERVORLAGE_T45] as w, stammdaten_tutti As t " &
              "where w.VORGANGSID=t.VORGANGSID   order by w.VORGANGSID desc"
        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'writeStakeholderAusgabePU(puFehlt, puAusgabe, Sql, maxobj)
        writeWiedervorlageAusgabePU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        swfehlt.Dispose()
        End
    End Sub
    Private Sub writeWiedervorlageAusgabePU(puFehler As String, puAusgabe As String, sql As String, maxobj As Integer, umlautwandeln As Boolean)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        'puAusgabeStream.AutoFlush = True
        swfehlt.WriteLine("Wiedervorlage---")
        DT = alleDokumentDatenHolen(sql)
        Dim row As Integer = 1
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim gemarkung, flur, flurstueck, ost, info, funktion, gemcode, bearbeiterid, FS, Betreff, todo As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, hauptaktenjahr As Date
        Dim spalte1 As String
        Dim vid As String
        Dim datum, antrag, vollstaendig, eingang As Date
        Dim sachbearbeiter As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        'Dim row As New Text.StringBuilder
        Dim erledigtam As Date
        Dim erledigt As Boolean
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        l("Wiedervorlage")

        'kopfzeile
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        ' Neues Excel-Dokument
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")

            ' Kopfzeile
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "bearbeitungsart" 'todo
            ws.Cells("e1").Value = "datum" 'datum
            ws.Cells("f1").Value = "sachbearbeiter"
            ws.Cells("g1").Value = "betreff"
            'optionale
            ws.Cells("h1").Value = "info"
            'ws.Cells("i1").Value = "erledigtam"
            'ws.Cells("i1").Value = "erledigt"


            'row.Append("az" & t) '     vid   
            'row.Append("jahr" & t) '     datum
            'row.Append("vid" & t) '  gemarkungstext    
            'row.Append("datum" & t) '  nachname
            'row.Append("sachbearbeiter" & t) '  znkombi
            'row.Append("Betreff" & t) '   rechts    
            'row.Append("info" & t) ' hoch

            'row.Append("bearbeiterid" & t) '  
            'row.Append("erledigtam" & t) '  
            'row.Append("erledigt" & t) '  
            'row.Append("angelegtam" & t) '  
            'csvzeileSpeichern(row.ToString, puAusgabeStream) : row.Clear()
            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1
                    row += 1
                    vid = CStr(clsDBtools.fieldvalue(drr.Item("vorgangsid")))
                    eingang = cleanString(CStr(clsDBtools.fieldvalueDate(drr.Item("teingang"))))
                    todo = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("TODO"))))
                    datum = CDate(clsDBtools.fieldvalueDate(drr.Item("datum"))) '==FÄLLIG
                    sachbearbeiter = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("bearbeiter"))))
                    Betreff = "Wartenauf: " & cleanString(CStr(clsDBtools.fieldvalue(drr.Item("wartenauf"))))
                    info = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Bemerkung"))))

                    bearbeiterid = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("bearbeiterid"))))
                    'erledigtam = ((clsDBtools.fieldvalueDate(drr.Item("erledigtam"))))
                    'If drr.Item("erledigtam") IsNot Nothing AndAlso drr.Item("erledigtam") IsNot DBNull.Value Then
                    '    If drr.Item("erledigtam") <> #1/1/0001 01:01:01 AM# Then
                    '        Debug.Print("")
                    '    End If
                    'End If
                    erledigt = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("erledigt"))))
                    If erledigt Then
                        row -= 1
                        Continue For
                    End If
                    'angelegtam = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("weingang"))))
                    If umlautwandeln Then
                        todo = clsString.umlaut2ue(todo)
                        sachbearbeiter = clsString.umlaut2ue(sachbearbeiter)
                        Betreff = clsString.umlaut2ue(Betreff)
                        info = clsString.umlaut2ue(info)
                    End If

                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]"
                    System.Windows.Forms.Application.DoEvents()
                    'zeilebilden
                    ws.Cells("A" & row).Value = vid
                    ws.Cells("b" & row).Value = eingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = ""
                    ws.Cells("d" & row).Value = todo
                    ws.Cells("e" & row).Value = datum.ToString("dd.MM.yyyy")
                    ws.Cells("f" & row).Value = sachbearbeiter
                    ws.Cells("g" & row).Value = Betreff
                    ws.Cells("h" & row).Value = info
                    'ws.Cells("i" & row).Value = erledigtam.ToString("dd.MM.yyyy")
                    'ws.Cells("i" & row).Value = erledigt

                    'row.Append(vid & t) 'Az
                    'row.Append(neueingang.ToString("yyyy") & t) 'jahr .ToString("dd.MM.yyyy") 
                    'row.Append(todo & t) 'Az 
                    'row.Append(datum.ToString("dd.MM.yyyy") & t) ' 
                    'row.Append(sachbearbeiter & t) ' 
                    'row.Append(Betreff & t) ' 
                    'row.Append(info & t) ' 


                    'row.Append(bearbeiterid & t) ' 
                    'row.Append(erledigtam.ToString("yyyy") & t) 'jahr 
                    'row.Append(erledigt & t) ' 
                    'row.Append(angelegtam & t) ' veraltet


                    'If csvzeileSpeichern(row.ToString, puAusgabeStream) Then
                    '    row.Clear()
                    'Else
                    '    Debug.Print("oooo")
                    'End If
                    idok += 1
                    'If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                          Environment.NewLine &
                       Form1.vid & "/" & Form1.vid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(ws.ToString, ausgabeAntragsteller)
            'row.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)
            ' Datei speichern
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        '####
        'swfehlt.Close()
        l("fertig  " & puFehler)
        ' Process.Start(puFehlt)
    End Sub

    Private Sub writeStakeholderAusgabePU(puFehler As String, puAusgabeStream As IO.StreamWriter, sql As String, maxobj As Integer)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        swfehlt.WriteLine("writeStakeholderAusgabePU---")
        DT = alleDokumentDatenHolen(sql)
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim eingang As Date
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim zeileBeteiligte As New Text.StringBuilder
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        l("writeKatasterausgabePU")
        Dim perstemp As New person
        Dim perscoll As New List(Of person)
        'kopfzeile
        bildeKopfZeileStakeholder(zeileBeteiligte, t)
        csvzeileSpeichern(zeileBeteiligte.ToString, puAusgabeStream) : zeileBeteiligte.Clear()
        Dim beteiligter As New person
        Try
            beteiligter = New person
            igesamt += 1
            TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" : System.Windows.Forms.Application.DoEvents()
            vid = 0 'CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSID")))
            eingang = CDate("1911-01-01") ' ""CStr(clsDBtools.fieldvalueDate(drr.Item("datum")))'""
            perscoll = getAllStakeholders(perstemp, DT)

            For Each perso As person In perscoll
                'zeileBeteiligte = bildeZeilePerson(neueingang, t, perso)  
                Dim a = bildezeilebeteiligter(perso, t, eingang)
                If csvzeileSpeichern(a, puAusgabeStream) Then
                    zeileBeteiligte.Clear()
                End If
                igesamt += 1
                TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" : System.Windows.Forms.Application.DoEvents()
            Next
        Catch ex As Exception
            l("ddd" & ex.ToString)
        End Try
        'Next
    End Sub

    Private Function bildezeilebeteiligter(perso As person, t As String, eingang As Date) As String
        Dim a As New Text.StringBuilder
        Try
            a.Append("vid" & t)
            a.Append(eingang.ToString("yyyy") & t)
            a.Append("" & t)
            a.Append("" & t)
            a.Append(perso.Anrede & t)
            a.Append(bildeFirma(perso) & t)
            a.Append(perso.Namenszusatz & t)
            a.Append(perso.Vorname & t)
            a.Append(perso.Name & t)
            a.Append(perso.Kontakt.Anschrift.Strasse & t)
            a.Append(perso.Kontakt.Anschrift.Hausnr & t)
            a.Append(perso.Kontakt.Anschrift.Hausnr & t)
            a.Append("hessen" & t)
            a.Append(perso.Kontakt.Anschrift.PLZ & t)
            a.Append(perso.Kontakt.Anschrift.Gemeindename & t)
            a.Append(perso.Bemerkung & t)
            a.Append("" & perso.Kontakt.Anschrift.Postfach & t)
            a.Append(perso.Kontakt.elektr.Telefon1 & t)
            a.Append(perso.Kontakt.elektr.Fax1 & t)
            a.Append(perso.Kontakt.elektr.MobilFon & t)
            a.Append(perso.Kontakt.elektr.Email & t)
            a.Append("" & t)
            a.Append(perso.Kontakt.elektr.Homepage & t)
            a.Append("" & t)
            a.Append("" & t)
            a.Append(perso.Kassenkonto & t)
            a.Append(perso.Rolle & t)
            Return a.ToString
        Catch ex As Exception
            l(" " & ex.ToString)
        End Try
    End Function

    Private Function getAllStakeholders(perstemp As person, dt As System.Data.DataTable) As List(Of person)
        Dim perlist As New List(Of person)
        Dim per As New person
        Try

            For Each drr As DataRow In dt.Rows
                per = New person
                per.Rolle = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rolle"))))
                per.Name = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("nachname"))))
                per.Vorname = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("vorname"))))
                per.Bemerkung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("bemerkung"))))
                per.Namenszusatz = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Namenszusatz"))))
                per.Anrede = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Anrede"))))
                per.Kontakt.Anschrift.Gemeindename = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Gemeindename"))))
                per.Kontakt.Anschrift.Strasse = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Strasse"))))
                per.Kontakt.Anschrift.Hausnr = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Hausnr"))))
                per.Kontakt.Anschrift.Postfach = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Postfach"))))
                per.Kontakt.Anschrift.PLZ = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("plz"))))
                per.Kontakt.Org.Name = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgname"))))
                per.Kontakt.Org.Zusatz = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgzusatz"))))
                per.Kontakt.Org.Typ1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgtyp1"))))
                per.Kontakt.Org.Typ2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgtyp2"))))
                per.Kontakt.Org.Eigentuemer = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgEigentuemer"))))
                per.Quelle = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("quelle"))))
                per.Kontakt.Org.Bemerkung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgBemerkung"))))
                per.Kontakt.GesellFunktion = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("GesellFunktion"))))
                per.Kontakt.elektr.Telefon1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fftelefon1"))))
                per.Kontakt.elektr.Telefon2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fftelefon2"))))
                per.Kontakt.elektr.Fax1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFFax1"))))
                per.Kontakt.elektr.Fax2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFFax2"))))
                per.Kontakt.elektr.MobilFon = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFMOBILFON"))))
                per.Kontakt.elektr.Email = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFemail"))))
                per.Kontakt.elektr.Homepage = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFhomepage"))))

                per.Kassenkonto = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Kassenkonto"))))
                per.VERTRETENDURCH = "" 'cleanString(CStr(clsDBtools.fieldvalue(drr.Item("VERTRETENDURCH"))))

                'für die sepa daten muss man über die personenid holen

                per.Kontakt.BankkontoID = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("personenid"))))
                perlist.Add(per)
            Next
            Return perlist
        Catch ex As Exception
            'swfehlt.Close()
            l("fertig  " & ex.ToString)
            Return Nothing
        End Try
    End Function
    Private Sub bildeKopfZeileWiedervorlage(zeileBeteiligte As System.Text.StringBuilder, t As String)
        zeileBeteiligte.Append("az" & t) '     vid   
        zeileBeteiligte.Append("jahr" & t) '     datum
        zeileBeteiligte.Append("Obergruppe" & t) '  rolle    
        zeileBeteiligte.Append("Anrede" & t) '   
        zeileBeteiligte.Append("Firma" & t) '  znkombi
        zeileBeteiligte.Append("Titel" & t) '   rechts    
        zeileBeteiligte.Append("Vorname" & t) ' hoch
        zeileBeteiligte.Append("nachname" & t) '
        zeileBeteiligte.Append("strasse" & t)
        zeileBeteiligte.Append("hausnr" & t) ' 
        zeileBeteiligte.Append("hausnr bis" & t) 'titel
        zeileBeteiligte.Append("land" & t) 'abteilung
        zeileBeteiligte.Append("plz" & t) 'telefon
        zeileBeteiligte.Append("ort" & t) 'fax
        zeileBeteiligte.Append("adreszusatzzeile1" & t) 'fs
        zeileBeteiligte.Append("adreszusatzzeile2" & t) 'fs
        zeileBeteiligte.Append("telefon" & t) 'fs
        zeileBeteiligte.Append("fax" & t) 'fs
        zeileBeteiligte.Append("mobil" & t) 'fs
        zeileBeteiligte.Append("email" & t) 'fs
        zeileBeteiligte.Append("de-mail" & t) 'fs
        zeileBeteiligte.Append("web" & t) 'fs
        zeileBeteiligte.Append("zeichen" & t) 'fs
        zeileBeteiligte.Append("personennummer" & t) 'fs
        zeileBeteiligte.Append("spalte1" & t)
        zeileBeteiligte.Append("KASSENKONTO" & t)
    End Sub
    Private Sub bildeKopfZeileStakeholder(zeileBeteiligte As System.Text.StringBuilder, t As String)
        zeileBeteiligte.Append("" & t) '     vid   
        zeileBeteiligte.Append("" & t) '     datum
        zeileBeteiligte.Append("" & t) '     datum
        zeileBeteiligte.Append("Obergruppe" & t) '  rolle    
        zeileBeteiligte.Append("Anrede" & t) '   
        zeileBeteiligte.Append("Firma" & t) '  znkombi
        zeileBeteiligte.Append("Titel" & t) '   rechts    
        zeileBeteiligte.Append("Vorname" & t) ' hoch
        zeileBeteiligte.Append("nachname" & t) '
        zeileBeteiligte.Append("strasse" & t)
        zeileBeteiligte.Append("hausnr" & t) ' 
        zeileBeteiligte.Append("hausnr bis" & t) 'titel
        zeileBeteiligte.Append("land" & t) 'abteilung
        zeileBeteiligte.Append("plz" & t) 'telefon
        zeileBeteiligte.Append("ort" & t) 'fax
        zeileBeteiligte.Append("adreszusatzzeile1" & t) 'fs
        zeileBeteiligte.Append("adreszusatzzeile2" & t) 'fs
        zeileBeteiligte.Append("telefon" & t) 'fs
        zeileBeteiligte.Append("fax" & t) 'fs
        zeileBeteiligte.Append("mobil" & t) 'fs
        zeileBeteiligte.Append("email" & t) 'fs
        zeileBeteiligte.Append("de-mail" & t) 'fs
        zeileBeteiligte.Append("web" & t) 'fs
        zeileBeteiligte.Append("zeichen" & t) 'fs
        zeileBeteiligte.Append("personennummer" & t) 'fs
        zeileBeteiligte.Append("spalte1" & t)
        zeileBeteiligte.Append("KASSENKONTO" & t)
    End Sub

    Private Sub Button30_Click(sender As Object, e As EventArgs) Handles Button30.Click
        'antragsteller
        'Dim puFehler As String = "O:\UMWELT\B\Proumwelt_Migration\antragsteller\antragsteller.log"
        'Dim puAusgabe As String = "O:\UMWELT\B\Proumwelt_Migration\antragsteller\antragsteller.xlsx"
        'Dim pubeteiligte As String = "O:\UMWELT\B\Proumwelt_Migration\antragsteller\beteiligte_1.xlsx"

        Dim puFehler As String = "t:\antragsteller\antragsteller.log"
        Dim puAusgabe As String = "t:\antragsteller.xlsx"
        Dim pubeteiligte As String = "t:\antragsteller\bloedsinn.xlsx"
        'Dim ausgabeAntragsteller As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        'Dim ausgabeBeteiligte As New IO.StreamWriter(pubeteiligte, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'Sql = "select vorgangsid,datum from stammdaten_tutti     order by vorgangsid desc   "
        Sql = "select vorgangsid,eingang from stammdaten_tutti     order by vorgangsid desc   "
        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        writeAntragstellerausgabePU(puFehler, puAusgabe, pubeteiligte, Sql, maxobj, umlautwandeln)
        'ausgabeAntragsteller.Close()
        'ausgabeAntragsteller.Dispose()
        'ausgabeBeteiligte.Close()
        'ausgabeBeteiligte.Dispose()
        swfehlt.Dispose()
        System.Diagnostics.Process.Start("explorer", "t:\")
        End
    End Sub

    Private Sub writeAntragstellerausgabePU(puFehler As String, ausgabeAntragsteller As String, ausgabeBeteiligte As String,
                                            sql As String, maxobj As Integer, umlautwandeln As Boolean)
        TextBox1.Text = "writeAntragstellerausgabePU" & Environment.NewLine & "Grunddaten einlesen"

        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= " fertig"

        Dim DT As System.Data.DataTable
        Dim rowAntrag As Integer = 1
        Dim rowBeteiligt As Integer = 1
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        Dim erfolg As Boolean
        Dim idok As Integer = 0
        'ausgabeAntragsteller.AutoFlush = True
        swfehlt.WriteLine("writeKatasterausgabePU---")
        DT = alleDokumentDatenHolen(sql)

        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim neueingang As String
        Dim eingang As Date
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        'Dim ws As New Text.StringBuilder
        'Dim zeileBeteiligte As New Text.StringBuilder
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        l("writeKatasterausgabePU")
        Dim perstemp As New person
        Dim perscoll As New List(Of person)
        'kopfzeile
        Using package As New ExcelPackage()
            Dim wsAntragst = package.Workbook.Worksheets.Add("Antragsteller")
            Dim wsBeteiligte = package.Workbook.Worksheets.Add("Beteiligte")
            bildeKopfZeileAntragsteller(wsAntragst, t)
            bildeKopfZeileBeteiligt(wsBeteiligte, t)
            'csvzeileSpeichern(zeileAntragsteller.ToString, ausgabeAntragsteller) : zeileAntragsteller.Clear()
            'csvzeileSpeichern(zeileBeteiligte.ToString, ausgabeBeteiligte) : zeileBeteiligte.Clear()
            Dim antragsteller As New person
            Dim beteiligter As New person
            For Each drr As DataRow In DT.Rows  'alle vorgänge
                Try

                    antragsteller = New person
                    igesamt += 1
                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" : System.Windows.Forms.Application.DoEvents()
                    vid = CStr(clsDBtools.fieldvalue(drr.Item("VORGANGSID")))
                    If vid = 81799 Then
                        Debug.Print("")
                    End If
                    eingang = CStr(clsDBtools.fieldvalueDate(drr.Item("eingang")))

                    neueingang = getNeueingang4vid(vid)
                    If neueingang = String.Empty Then
                        'keine grunddaten gefunden upps
                        l(vid & " keine grunddaten gefunden upps antragsteller " & vid)
                        Continue For
                    End If


                    perscoll = getAllBeteiligte4vorgang(perstemp, vid, umlautwandeln, True) 'ohne EmailEmpfänger =true
                    If hatAntragsteller(perscoll) Then
                        antragsteller = getAntragsteller(perscoll)
                        If antragsteller Is Nothing Then Exit For
                        rowAntrag += 1
                        erfolg = bildeZeileantragsteller(neueingang, wsAntragst, antragsteller, rowAntrag)
                        'row Nach antragsteller ausschreiben
                        'csvzeileSpeichern(zeileAntragsteller.ToString, ausgabeAntragsteller)
                        'zeileAntragsteller.Clear()
                    Else
                        'getErstenEintragOrDummy(persocoll)
                        antragsteller = getErstenEintrag(perscoll)
                        If antragsteller Is Nothing Then
                            antragsteller = New person
                            antragsteller.Name = "dummy"
                            antragsteller.Vorname = "dummy"
                            antragsteller.Rolle = "dummy"
                        End If
                        rowAntrag += 1
                        erfolg = bildeZeileantragsteller(neueingang, wsAntragst, antragsteller, rowAntrag)
                        'row Nach antragsteller ausschreiben
                        'csvzeileSpeichern(zeileAntragsteller.ToString, ausgabeAntragsteller)
                        'zeileAntragsteller.Clear()
                    End If
                    For Each perso As person In perscoll
                        rowBeteiligt += 1
                        erfolg = bildeZeilePerson(eingang, wsBeteiligte, perso, rowBeteiligt)
                        If Not erfolg Then
                            rowBeteiligt -= 1
                        End If
                        'If csvzeileSpeichern(zeileBeteiligte.ToString, ausgabeBeteiligte) Then
                        '    zeileBeteiligte.Clear()
                        'End If
                    Next
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                              Environment.NewLine &
                           vid & "/" & vid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
                idok += 1
                If idok > maxobj Then Exit For
            Next
            'csvzeileSpeichern(ws.ToString, ausgabeAntragsteller)
            'zeileAntragsteller.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)
            Dim fi As New FileInfo(ausgabeAntragsteller)
            package.SaveAs(fi)
        End Using
        '####
        'swfehlt.Close()
        l("fertig  " & puFehler)
        ' Process.Start(puFehlt)
    End Sub

    Private Sub bildeKopfZeileAntragsteller(ws As ExcelWorksheet, t As String)
        ws.Cells("A1").Value = "az"
        ws.Cells("B1").Value = "jahr"
        ws.Cells("c1").Value = "obergruppe"
        ws.Cells("d1").Value = "Anrede"
        ws.Cells("e1").Value = "Firma"
        ws.Cells("f1").Value = "Titel1"
        ws.Cells("g1").Value = "Vorname1"
        ws.Cells("h1").Value = "nachname1"
        ws.Cells("l1").Value = "strasse"
        ws.Cells("m1").Value = "hausnr"
        ws.Cells("n1").Value = "hausnrbis"
        ws.Cells("o1").Value = "land"
        ws.Cells("p1").Value = "plz"
        ws.Cells("q1").Value = "ort"
        ws.Cells("r1").Value = "adreszusatzzeile1"
        ws.Cells("s1").Value = "adreszusatzzeile2"
        ws.Cells("t1").Value = "telefon"
        ws.Cells("u1").Value = "fax"
        ws.Cells("v1").Value = "mobil"
        ws.Cells("w1").Value = "email"
        ws.Cells("x1").Value = "demail"
        ws.Cells("y1").Value = "web"
        ws.Cells("z1").Value = "zeichen"
        ws.Cells("aa1").Value = "personennummer"
        ws.Cells("ab1").Value = "kassenkonto"
        ws.Cells("ac1").Value = "rolle"


        'ws.Append("Anrede" & t) '   
        'ws.Append("Firma" & t) '  znkombi
        'ws.Append("Titel" & t) '   rechts    
        'ws.Append("Vorname" & t) ' hoch
        'ws.Append("nachname" & t) '
        'ws.Append("strasse" & t)
        'ws.Append("hausnr" & t) ' 
        'ws.Append("hausnr bis" & t) 'titel
        'ws.Append("land" & t) 'abteilung
        'ws.Append("plz" & t) 'telefon
        'ws.Append("ort" & t) 'fax
        'ws.Append("adreszusatzzeile1" & t) 'fs
        'ws.Append("adreszusatzzeile2" & t) 'fs
        'ws.Append("telefon" & t) 'fs
        'ws.Append("fax" & t) 'fs
        'ws.Append("mobil" & t) 'fs
        'ws.Append("email" & t) 'fs
        'ws.Append("de-mail" & t) 'fs
        'ws.Append("web" & t) 'fs
        'ws.Append("zeichen" & t) 'fs
        'ws.Append("personennummer" & t) 'fs
        'ws.Append("spalte1" & t)
        'ws.Append("KASSENKONTO" & t)
    End Sub

    Private Function getErstenEintrag(perscoll As List(Of person)) As person
        Try
            For Each perso As person In perscoll
                If Not (perso.Rolle.ToLower.Contains("ntragsteller") Or perso.Rolle.ToLower.Contains("eschwerde")) Then
                    Return perso
                End If
            Next
            If perscoll IsNot Nothing AndAlso perscoll.Count > 0 Then
                Return perscoll(0)
            Else
                Return Nothing
            End If
            Return perscoll(0)
            Return Nothing
        Catch ex As Exception
            l("fertig  " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Private Function getAntragsteller(perscoll As List(Of person)) As person
        Try
            For Each perso As person In perscoll
                If perso.Rolle.ToLower.Contains("ntragsteller") Or perso.Rolle.ToLower.Contains("eschwerde") Then
                    Return perso
                End If
            Next
            Return Nothing
        Catch ex As Exception
            l("fertig  " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Private Shared Sub bildeKopfZeileBeteiligt(ws As ExcelWorksheet, t As String)
        ws.Cells("A1").Value = "az"
        ws.Cells("B1").Value = "jahr"
        ws.Cells("c1").Value = "obergruppe"
        ws.Cells("d1").Value = "adressobergruppe"
        ws.Cells("e1").Value = "Anrede"
        ws.Cells("f1").Value = "Firma"
        ws.Cells("g1").Value = "Titel1"
        ws.Cells("h1").Value = "Vorname1"
        ws.Cells("i1").Value = "nachname1"
        ws.Cells("m1").Value = "strasse"
        ws.Cells("n1").Value = "hausnr"
        ws.Cells("o1").Value = "hausnrbis"
        ws.Cells("p1").Value = "land"
        ws.Cells("q1").Value = "plz"
        ws.Cells("r1").Value = "ort"
        ws.Cells("s1").Value = "adreszusatzzeile1"
        ws.Cells("t1").Value = "adreszusatzzeile2"
        ws.Cells("u1").Value = "telefon"
        ws.Cells("v1").Value = "fax"
        ws.Cells("w1").Value = "mobil"
        ws.Cells("x1").Value = "email"
        ws.Cells("y1").Value = "demail"
        ws.Cells("z1").Value = "web"
        ws.Cells("aa1").Value = "zeichen"
        ws.Cells("ab1").Value = "personennummer"
        ws.Cells("ac1").Value = "kassenkonto"
        ws.Cells("ad1").Value = "rolle"
        'ws.Append("az" & t) '     vid   
        'ws.Append("jahr" & t) '     datum
        'ws.Append("Obergruppe" & t) '  rolle    
        'ws.Append("Anrede" & t) '   
        'ws.Append("Firma" & t) '  znkombi
        'ws.Append("Titel" & t) '   rechts    
        'ws.Append("Vorname" & t) ' hoch
        'ws.Append("nachname" & t) '
        'ws.Append("strasse" & t)
        'ws.Append("hausnr" & t) ' 
        'ws.Append("hausnr bis" & t) 'titel
        'ws.Append("land" & t) 'abteilung
        'ws.Append("plz" & t) 'telefon
        'ws.Append("ort" & t) 'fax
        'ws.Append("adreszusatzzeile1" & t) 'fs
        'ws.Append("adreszusatzzeile2" & t) 'fs
        'ws.Append("telefon" & t) 'fs
        'ws.Append("fax" & t) 'fs
        'ws.Append("mobil" & t) 'fs
        'ws.Append("email" & t) 'fs
        'ws.Append("de-mail" & t) 'fs
        'ws.Append("web" & t) 'fs
        'ws.Append("zeichen" & t) 'fs
        'ws.Append("personennummer" & t) 'fs
        'ws.Append("spalte1" & t)
        'ws.Append("KASSENKONTO" & t)
    End Sub

    Private Function hatAntragsteller(perscoll As List(Of person)) As Boolean
        Try
            For Each perso As person In perscoll
                If perso.Rolle.ToLower.Contains("ntragsteller") Or perso.Rolle.ToLower.Contains("eschwerde") Then
                    Return True
                End If
            Next
            Return False
        Catch ex As Exception
            l("fertig  " & ex.ToString)
            Return False
        End Try
    End Function

    Private Shared Function bildeZeilePerson(eingang As Date, ws As ExcelWorksheet, perso As person, row As Integer) As Boolean
        If perso.Rolle.ToLower.Contains("ntragsteller") Then
            Return False
        End If
        ws.Cells("A" & row).Value = vid
        ws.Cells("b" & row).Value = eingang.ToString("yyyy")
        ws.Cells("c" & row).Value = perso.Rolle.Trim
        ws.Cells("d" & row).Value = "" ' "???" 'adressog
        ws.Cells("e" & row).Value = perso.Anrede
        ws.Cells("f" & row).Value = bildeFirma(perso)
        ws.Cells("g" & row).Value = perso.Namenszusatz
        ws.Cells("h" & row).Value = perso.Vorname
        'ws.Cells("i" & row).Value = perso.Name
        ws.Cells("i" & row).Value = perso.Name '& " (" & perso.Rolle & ")"
        ws.Cells("m" & row).Value = perso.Kontakt.Anschrift.Strasse
        ws.Cells("n" & row).Value = perso.Kontakt.Anschrift.Hausnr
        ws.Cells("o" & row).Value = "" 'perso.Kontakt.Anschrift.Hausnr
        ws.Cells("p" & row).Value = "hessen"
        ws.Cells("q" & row).Value = perso.Kontakt.Anschrift.PLZ
        ws.Cells("r" & row).Value = perso.Kontakt.Anschrift.Gemeindename
        ws.Cells("s" & row).Value = perso.Bemerkung
        ws.Cells("t" & row).Value = "" & perso.Kontakt.Anschrift.Postfach
        ws.Cells("u" & row).Value = perso.Kontakt.elektr.Telefon1
        ws.Cells("x" & row).Value = perso.Kontakt.elektr.Fax1
        ws.Cells("w" & row).Value = perso.Kontakt.elektr.MobilFon
        ws.Cells("x" & row).Value = perso.Kontakt.elektr.Email
        ws.Cells("y" & row).Value = ""
        ws.Cells("z" & row).Value = perso.Kontakt.elektr.Homepage
        ws.Cells("aa" & row).Value = ""
        ws.Cells("ab" & row).Value = ""
        ws.Cells("ac" & row).Value = perso.Kassenkonto
        'ws.Cells("ad" & row).Value = perso.Rolle


        'zeileAntragsteller.Append(vid & t) 'Az
        'zeileAntragsteller.Append(neueingang.ToString("yyyy") & t) 'jahr 
        'zeileAntragsteller.Append(perso.Rolle & t) ' 
        'zeileAntragsteller.Append(perso.Anrede & t) ' 
        'zeileAntragsteller.Append(bildeFirma(perso) & t) ' 
        'zeileAntragsteller.Append(perso.Namenszusatz & t) ' 
        'zeileAntragsteller.Append(perso.Vorname & t) ' 
        'zeileAntragsteller.Append(perso.Name & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Strasse & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Hausnr & t) ' hausnr
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Hausnr & t) ' hausnr bis
        'zeileAntragsteller.Append("Deutschland" & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.PLZ & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Gemeindename & t) ' 
        'zeileAntragsteller.Append(perso.Bemerkung & t) ' zusatz1
        'zeileAntragsteller.Append("" & perso.Kontakt.Anschrift.Postfach & t) ' zusatz2
        'zeileAntragsteller.Append((perso.Kontakt.elektr.Telefon1 & ", " & perso.Kontakt.elektr.Telefon2).Replace(", ", "") & t) ' 
        'zeileAntragsteller.Append((perso.Kontakt.elektr.Fax1 & ", " & perso.Kontakt.elektr.Fax2).Replace(", ", "") & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.elektr.MobilFon & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.elektr.Email & t) ' 
        'zeileAntragsteller.Append("" & t) ' de-mail
        'zeileAntragsteller.Append(perso.Kontakt.elektr.Homepage & t) ' 
        'zeileAntragsteller.Append(perso.Kassenkonto & t) ' ZEICHEN IHAH
        'zeileAntragsteller.Append(perso.PersonenID & t) ' 
        'zeileAntragsteller.Append("" & t) ' spalte1
        'zeileAntragsteller.Append(perso.Kassenkonto & t) '  
        Return True
    End Function
    Private Shared Function bildeZeileantragsteller(neueingang As String, ws As ExcelWorksheet, perso As person, row As Integer) As Boolean
        ws.Cells("A" & row).Value = vid
        ws.Cells("b" & row).Value = neueingang 'eingang.ToString("yyyy")
        ws.Cells("c" & row).Value = ""
        ws.Cells("d" & row).Value = perso.Anrede
        ws.Cells("e" & row).Value = bildeFirma(perso)
        ws.Cells("f" & row).Value = perso.Namenszusatz
        ws.Cells("g" & row).Value = perso.Vorname
        ws.Cells("h" & row).Value = perso.Name
        ws.Cells("l" & row).Value = perso.Kontakt.Anschrift.Strasse
        ws.Cells("m" & row).Value = perso.Kontakt.Anschrift.Hausnr
        ws.Cells("n" & row).Value = "" 'perso.Kontakt.Anschrift.Hausnr
        ws.Cells("o" & row).Value = "hessen"
        ws.Cells("p" & row).Value = perso.Kontakt.Anschrift.PLZ
        ws.Cells("q" & row).Value = perso.Kontakt.Anschrift.Gemeindename
        ws.Cells("r" & row).Value = perso.Bemerkung
        If perso.Kontakt.Anschrift.Postfach IsNot Nothing AndAlso perso.Kontakt.Anschrift.Postfach <> String.Empty Then
            ws.Cells("s" & row).Value = " " & perso.Kontakt.Anschrift.Postfach
        Else
            ws.Cells("s" & row).Value = ""
        End If
        'ws.Cells("s" & row).Value = "pf: " & perso.Kontakt.Anschrift.Postfach
        ws.Cells("t" & row).Value = perso.Kontakt.elektr.Telefon1
        ws.Cells("u" & row).Value = perso.Kontakt.elektr.Fax1
        ws.Cells("x" & row).Value = perso.Kontakt.elektr.MobilFon
        ws.Cells("w" & row).Value = perso.Kontakt.elektr.Email
        ws.Cells("x" & row).Value = ""
        ws.Cells("y" & row).Value = perso.Kontakt.elektr.Homepage
        ws.Cells("z" & row).Value = perso.Rolle
        ws.Cells("aa" & row).Value = perso.Rolle
        ws.Cells("ab" & row).Value = perso.Kassenkonto
        ws.Cells("ac" & row).Value = perso.Rolle
        'Dim zeileAntragsteller As New Text.StringBuilder
        'zeileAntragsteller.Clear()
        'zeileAntragsteller.Append(vid & t) 'Az
        'zeileAntragsteller.Append(neueingang.ToString("yyyy") & t) 'jahr  
        'zeileAntragsteller.Append(perso.Anrede & t) ' 
        'zeileAntragsteller.Append(bildeFirma(perso) & t) ' 
        'zeileAntragsteller.Append(perso.Namenszusatz & t) ' 
        'zeileAntragsteller.Append(perso.Vorname & t) ' 
        'zeileAntragsteller.Append(perso.Name & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Strasse & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Hausnr & t) ' hausnr
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Hausnr & t) ' hausnr bis
        'zeileAntragsteller.Append("Deutschland" & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.PLZ & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.Anschrift.Gemeindename & t) ' 
        'zeileAntragsteller.Append(perso.Bemerkung & t) ' zusatz1
        'zeileAntragsteller.Append("" & perso.Kontakt.Anschrift.Postfach & t) ' zusatz2
        'zeileAntragsteller.Append((perso.Kontakt.elektr.Telefon1 & ", " & perso.Kontakt.elektr.Telefon2).Replace(", ", "") & t) ' 
        'zeileAntragsteller.Append((perso.Kontakt.elektr.Fax1 & ", " & perso.Kontakt.elektr.Fax2).Replace(", ", "") & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.elektr.MobilFon & t) ' 
        'zeileAntragsteller.Append(perso.Kontakt.elektr.Email & t) ' 
        'zeileAntragsteller.Append("" & t) ' de-mail
        'zeileAntragsteller.Append(perso.Kontakt.elektr.Homepage & t) ' 
        'zeileAntragsteller.Append(perso.Kassenkonto & t) ' ZEICHEN IHAH
        'zeileAntragsteller.Append(perso.PersonenID & t) ' 
        'zeileAntragsteller.Append("" & t) ' spalte1
        'zeileAntragsteller.Append(perso.Kassenkonto & t) '  
        'Return zeileAntragsteller
        Return True
    End Function

    Private Shared Function bildeFirma(perso As person) As String
        Return (perso.Kontakt.Org.Name & ", " & perso.Kontakt.Org.Zusatz & ", " & perso.Kontakt.Org.Bemerkung & ", " & perso.Kontakt.GesellFunktion).Replace(", , , ", "")
    End Function

    Private Function getAllBeteiligte4vorgang(perstemp As person, vid As String, umlautwandeln As Boolean, ohneEmailEmpfaenger As Boolean) As List(Of person)
        Dim sql As String = "select * from beteiligte_t6 where vorgangsid=" & vid
        Dim per As New person
        Dim perlist As New List(Of person)
        Try
            'myoracle = getMSSQLCon()
            'myoracle.Open()
            dt = alleDokumentDatenHolen(sql)
            For Each drr As DataRow In dt.Rows
                per = New person
                per.Rolle = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rolle"))))
                If per.Rolle = "EmailEmpfänger" And ohneEmailEmpfaenger = True Then
                    per.Name = "dummy_e"
                    per.Anrede = ""
                    per.Rolle = ""
                    per.Kontakt.Org.Name = ""
                    per.Kontakt.elektr.Email = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFemail"))))
                    If per.Kontakt.elektr.Email.Contains("@") Then
                        per.Kontakt.elektr.Email = per.Kontakt.elektr.Email.ToLower
                        Dim a() As String = per.Kontakt.elektr.Email.Split("@")
                        per.Name = a(1).Replace(".", "_").Trim
                        per.Vorname = a(0).Replace(".", "_").Trim
                    Else
                        Continue For
                    End If

                Else
                    per.Name = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("nachname"))))
                    per.Anrede = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Anrede"))))
                    per.Vorname = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("vorname"))))
                    per.Kontakt.Org.Name = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgname"))))
                End If

                per.Bemerkung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("bemerkung"))))
                per.Namenszusatz = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Namenszusatz"))))
                per.Kontakt.Anschrift.Gemeindename = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Gemeindename"))))
                per.Kontakt.Anschrift.Strasse = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Strasse"))))
                per.Kontakt.Anschrift.Hausnr = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Hausnr"))))
                per.Kontakt.Anschrift.Postfach = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Postfach"))))
                per.Kontakt.Anschrift.PLZ = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("plz"))))
                per.Kontakt.Org.Zusatz = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgzusatz"))))
                per.Kontakt.Org.Typ1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgtyp1"))))
                per.Kontakt.Org.Typ2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgtyp2"))))
                per.Kontakt.Org.Eigentuemer = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgEigentuemer"))))
                per.Quelle = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("quelle"))))
                per.Kontakt.Org.Bemerkung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("orgBemerkung"))))
                per.Kontakt.GesellFunktion = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("GesellFunktion"))))
                per.Kontakt.elektr.Telefon1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fftelefon1"))))
                per.Kontakt.elektr.Telefon2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fftelefon2"))))
                per.Kontakt.elektr.Fax1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFFax1"))))
                per.Kontakt.elektr.Fax2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFFax2"))))
                per.Kontakt.elektr.MobilFon = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFMOBILFON"))))
                per.Kontakt.elektr.Email = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFemail"))))
                per.Kontakt.elektr.Homepage = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("FFhomepage"))))

                per.Kassenkonto = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Kassenkonto"))))
                per.VERTRETENDURCH = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("VERTRETENDURCH"))))

                'für die sepa daten muss man über die personenid holen

                per.Kontakt.BankkontoID = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("personenid"))))
                If umlautwandeln Then
                    per.Rolle = clsString.umlaut2ue(per.Rolle)
                    per.Name = clsString.umlaut2ue(per.Name)
                    per.Vorname = clsString.umlaut2ue(per.Vorname)
                    per.Bemerkung = clsString.umlaut2ue(per.Bemerkung)
                    per.Namenszusatz = clsString.umlaut2ue(per.Namenszusatz)
                    per.Kontakt.Anschrift.Gemeindename = clsString.umlaut2ue(per.Kontakt.Anschrift.Gemeindename)
                    per.Kontakt.Anschrift.Strasse = clsString.umlaut2ue(per.Kontakt.Anschrift.Strasse)
                    per.Kontakt.Org.Name = clsString.umlaut2ue(per.Kontakt.Org.Name)
                    per.Kontakt.Org.Zusatz = clsString.umlaut2ue(per.Kontakt.Org.Zusatz)
                    per.Kontakt.Org.Typ1 = clsString.umlaut2ue(per.Kontakt.Org.Typ1)
                    per.Kontakt.Org.Typ2 = clsString.umlaut2ue(per.Kontakt.Org.Typ2)
                    per.Kontakt.Org.Eigentuemer = clsString.umlaut2ue(per.Kontakt.Org.Eigentuemer)
                    per.Kontakt.Org.Bemerkung = clsString.umlaut2ue(per.Kontakt.Org.Bemerkung)
                    per.Quelle = clsString.umlaut2ue(per.Quelle)
                    per.Kontakt.GesellFunktion = clsString.umlaut2ue(per.Kontakt.GesellFunktion)
                End If
                perlist.Add(per)
            Next
            Return perlist
        Catch ex As Exception
            'swfehlt.Close()
            l("fertig  " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Private Sub Button24_Click(sender As Object, e As EventArgs) Handles Button24.Click

    End Sub

    Private Sub Button27_Click(sender As Object, e As EventArgs) Handles Button27.Click
        'sachbearbeiter 
        Dim puFehler As String = "t:\sachbearbeiter" & ".log"
        Dim puAusgabe As String = "t:\" & "sachbearbeiter" & ".csv"
        Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        Sql = "select *   FROM [Paradigma].[dbo].[BEARBEITER_T5] where aktiv=1      order by abteilung desc  "
        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        writeSachbearbeiterPU(puFehler, puAusgabeStream, Sql, maxobj)
        puAusgabeStream.Close()
        puAusgabeStream.Dispose()
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        swfehlt.Dispose()
        End
    End Sub

    Private Sub writeSachbearbeiterPU(puFehler As String, puAusgabeStream As IO.StreamWriter, sql As String, maxobj As Integer)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        puAusgabeStream.AutoFlush = True
        swfehlt.WriteLine("writeKatasterausgabePU---")
        DT = alleDokumentDatenHolen(sql)

        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim Username, nachname, vorname, rang, raum, abteilung, initial_1, fax, telefon, initial_2, flaecheqm As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, hauptaktenjahr As Date
        Dim spalte1 As String
        Dim veraltet As String
        Dim eingang, antrag, vollstaendig, bescheid, abgeschlossen As Date
        Dim aktenstandort As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim zeile As New Text.StringBuilder
        Dim fullfilename As String
        Dim t As String = ";"
        Dim geschlossen As String = "0"
        l("writeKatasterausgabePU")
        'kopfzeile
        zeile.Append("vid" & t) '     vid   
        zeile.Append("Username" & t) '     datum
        zeile.Append("nachname" & t) '  gemarkungstext    
        zeile.Append("vorname" & t) '  nachname
        zeile.Append("rang" & t) '  znkombi
        zeile.Append("raum" & t) '   rechts    
        zeile.Append("initial_1" & t) ' hoch
        zeile.Append("abteilung" & t) '
        zeile.Append("telefon" & t)
        zeile.Append("fax" & t) '  
        zeile.Append("initial_2" & t) 'abteilung
        zeile.Append("titel" & t) 'telefon
        zeile.Append("email" & t) 'fax
        zeile.Append("rolle" & t) 'fs
        zeile.Append("PUsachgebiet" & t) ' 
        csvzeileSpeichern(zeile.ToString, puAusgabeStream) : zeile.Clear()
        Dim titel, email, rolle, sachgebiet As String
        For Each drr As DataRow In DT.Rows
            Try
                igesamt += 1
                'vid = CStr(clsDBtools.fieldvalue(drr.Item("vid")))
                Username = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("Username"))))
                nachname = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("nachname"))))
                vorname = cleanString((clsDBtools.fieldvalue(drr.Item("vorname"))))
                rang = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rang"))))
                raum = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rites"))))

                initial_1 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("initial_"))))
                abteilung = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("abteilung"))))
                telefon = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("telefon"))))
                fax = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("fax"))))
                initial_2 = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("kuerzel1"))))
                titel = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("kuerzel1"))))
                email = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("email"))))
                rolle = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("rolle"))))
                sachgebiet = cleanString(CStr(clsDBtools.fieldvalue(drr.Item("EXPANDHEADERINSACHGEBIET"))))

                TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]"
                System.Windows.Forms.Application.DoEvents()
                'zeilebilden
                zeile.Append(vid & t) 'Az 
                zeile.Append(Username & t) ' 
                zeile.Append(nachname & t) ' 
                zeile.Append(vorname & t) ' 
                zeile.Append(rang & t) ' 
                zeile.Append(raum & t) '   
                zeile.Append(initial_1 & t) ' 
                zeile.Append(abteilung & t) ' 
                zeile.Append(telefon & t) '    
                zeile.Append(fax & t) '    
                zeile.Append(initial_2 & t) '    
                zeile.Append(titel & t) '    
                zeile.Append(email & t) '    
                zeile.Append(rolle & t) '    
                zeile.Append(sachgebiet & t) '    

                If csvzeileSpeichern(zeile.ToString, puAusgabeStream) Then
                    zeile.Clear()
                Else
                    Debug.Print("oooo")
                End If
                idok += 1
                If idok > maxobj Then Exit For
            Catch ex As Exception
                l("fehler2: " & ex.ToString)
                TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                          Environment.NewLine &
                       vid & "/" & vid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                       TextBox2.Text
                System.Windows.Forms.Application.DoEvents()
            End Try
            GC.Collect()
            GC.WaitForFullGCComplete()
        Next
        'csvzeileSpeichern(ws.ToString, ausgabeAntragsteller)
        zeile.Clear()

        swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)

        '####
        'swfehlt.Close()
        l("fertig  " & puFehler)
        ' Process.Start(puFehlt)
    End Sub



    Private Sub GroupBox1_Enter(sender As Object, e As EventArgs) Handles GroupBox1.Enter

    End Sub

    Private Sub Button28_Click(sender As Object, e As EventArgs) Handles Button28.Click
        Dim puFehler As String = "t:\dokumente\ereignisse\ausgabeEreignisse" & ".log"
        'Dim puAusgabe As String = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_ereignisse" & ".xlsx"
        Dim puAusgabe As String = "t:\dokumente\ereignisse\dokumente_ereignisse.xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        '   dateifehlt = "L:\system\batch\margit\auffueller" & Environment.UserName & ".log"

        '  swfehlt.WriteLine(Now)
        ' S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        ' swfehlt.WriteLine("wechsel")
        ' dokumenteMitFullpathTabelleErstellen(swfehlt)
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim untergrenze = maxobj - 10000
        puFehler = "t:\dokumente\ereignisse\ausgabeEreignisse_" & maxobj & ".log"
        puAusgabe = "t:\dokumente\ereignisse\dokumente_ereignisse_" & maxobj & ".xlsx"

        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True

        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'Sql = "SELECT *  FROM [Paradigma].[dbo].[EREIGNIS_T16]  where not( art like '%email%' or art like '%wiederv%')  order by id desc "
        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where Not (art Like '%email%' or art like '%wiederv%') " &
                " And e.VORGANGSID = s.VORGANGSID " &
                " order by e.id desc "
        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where  " &
                "   e.VORGANGSID = s.VORGANGSID " &
                "  and    not( art like '%email%' or art like '%wiederv%' or  (NOTIZ) is  null  ) " &
                " order by    e.VORGANGSID desc,  e.DATUM desc"

        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where  " &
                "   e.VORGANGSID = s.VORGANGSID " &
                "  and    not( art like '%email%' or art like '%wiederv%' or  (NOTIZ) is  null  ) " &
                " and s.VORGANGSID <=" & maxobj & " and s.VORGANGSID>" & untergrenze &
                " order by    e.VORGANGSID desc,  e.DATUM desc"


        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where  " &
                "   e.VORGANGSID = s.VORGANGSID " &
                "  and    not( art like '%email%' or art like '%wiederv%' or  (NOTIZ) is  null  ) " &
                " and s.VORGANGSID <=" & 9999999 & " and s.VORGANGSID>" & 0 &
                " order by    e.VORGANGSID desc,  e.DATUM desc"


        'vid <=" & maxobj & " and vid>" & untergrenze & "

        'Sql = "  SELECT e.id,e.BESCHREIBUNG,datum,art,richtung,notiz,typnr,e.VORGANGSID,s.EINGANG,dateinameext " &
        '        " FROM [Paradigma].[dbo].EREIGNIS_und_DOK e,   " &
        '        "   [Paradigma].[dbo].[stammdaten_tutti] s  " &
        '        "   Where   " &
        '        "     e.VORGANGSID = s.VORGANGSID  " &
        '        "  and    not( art like '%email%' or art like '%wiederv%' or  (NOTIZ) is  null  ) " &
        '        "  order by VORGANGSID desc,datum desc "


        Dim relativpfad As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\ereignisse\"
        relativpfad = "t:\dokumente\ereignisse\files\"

        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        'MsgBox("max. objekte für test: " & maxobj)
        writeEreignissePU(puFehler, puAusgabe, Sql, maxobj, relativpfad)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        swfehlt.Close()
        l("fertig  " & puFehler)
        End
    End Sub

    Private Sub writeEreignissePU(puFehler As String, puAusgabe As String, sql As String, maxobj As Integer, relativpfad As String)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        Dim row As Integer = 1
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        'puAusgabeStream.AutoFlush = True
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        If Form1.vid = "fehler" Then End
        Dim mediencenterordner = "Ereignisse"
        DT = alleDokumentDatenHolen(sql)
        l("vor csvverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim dateinameext, art, richtung, inputfile, outfile, typnr, outstring, summary As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim notiz As String
        Dim beschreibung As String
        Dim eingang As Date
        Dim eid, vid As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        'Dim row As New Text.StringBuilder
        'Dim block As New Text.StringBuilder 
        'Dim blockMAX As Int16 = 50
        'Dim iblock As Int16 = 0
        Dim fullfilename As String
        Dim t As String = ";"
        l("PDFumwandeln 2 ")
        l("PDFumwandeln 2 ")
        '  Using sw As New IO.StreamWriter(logfile)

        'kopfzeile
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")

            ' Kopfzeile
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "datum"
            ws.Cells("e1").Value = "oberbegriff"
            ws.Cells("f1").Value = "bezeichnung"
            ws.Cells("g1").Value = "relativer pfad"
            ws.Cells("h1").Value = "ordner im mediencenter"
            ws.Cells("i1").Value = "dokumentid"
            ws.Cells("j1").Value = "revisionssicher"


            'row.Append("az" & t) 'Az
            'row.Append("jahr" & t) 'jahr
            'row.Append("datum" & t) 'datum
            'row.Append("oberbegriff" & t) 'oberbegriff Protokolle
            'row.Append((cleanString("bezeichnung")) & t) 'bezeichnung beschreibung
            'row.Append(("pfad") & t) 'pfad
            'row.Append("ordner" & t) 'ordner im mediencenter
            'row.Append("revisionssicher" & t) ' 
            'row.Append("bearbeiterid" & t) ' 
            'csvzeileSpeichern(row.ToString, puAusgabeStream)
            'row.Clear()

            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1

                    DbMetaDatenEreignisHolen(art, richtung, notiz, typnr, dbdatum, eingang, vid,
                                           eid, beschreibung, drr)
                    If Trim(notiz) = String.Empty Then
                        Continue For
                    End If
                    row += 1
                    l(eid & " " & CStr(art) & " " & ic)
                    'outfile = dbdatum.ToString("yyyyMMdd_hhmmss") & "_Ereignis_" & cleanString(art) & "_" & cleanString(richtung) & ".txt"
                    outfile = dbdatum.ToString("yyyyMMdd_hhmmss") & "_"
                    outfile = outfile & cleanString(art) & "_" & cleanString(richtung).Trim & clsString.normalize_Filename(clsString.kuerzeTextauf(cleanString(beschreibung), 100).Trim.Replace("\", "_").Replace("/", "_"))
                    outfile = outfile.Replace("/", "_").Replace("/", "_").Replace(" ", "_").Replace(".", "_")
                    outfile = outfile & ".txt"
                    outfile = relativpfad & vid & "\" & eid & "\" & outfile
                    If Not IO.Directory.Exists(relativpfad & vid & "\" & eid) Then
                        IO.Directory.CreateDirectory(relativpfad & vid & "\" & eid)
                    End If
                    outstring = erzeugeEreignisString(beschreibung, richtung, art, dbdatum, vid, eid, typnr, notiz)
                    If schreibeEreignisdatei(outfile, outstring) Then
                        If setzeDatumfuerEreignisdatei(outfile, dbdatum) Then
                        Else
                            l("fehler beim setzeDatumfuerEreignisdatei ")
                        End If
                    Else
                        l("fehler beim erzeugeEreignisString ")
                    End If

                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" & "  / " & vid
                    System.Windows.Forms.Application.DoEvents()
                    If vid = 66633 Then
                        Debug.Print("vid=66633")
                    End If
                    'zeilebilden
                    ws.Cells("A" & row).Value = vid
                    ws.Cells("b" & row).Value = eingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = ""
                    ws.Cells("d" & row).Value = dbdatum.ToString("dd.MM.yyyy")
                    ws.Cells("e" & row).Value = "ereignis"
                    ws.Cells("f" & row).Value = art & " " & (cleanString(beschreibung))
                    ws.Cells("g" & row).Value = outfile
                    ws.Cells("h" & row).Value = "ereignisse"
                    ws.Cells("i" & row).Value = ""
                    ws.Cells("j" & row).Value = "false"

                    'row.Append(vid & t) 'Az
                    'row.Append(eingang.ToString("yyyy") & t) 'jahr
                    'row.Append(dbdatum.ToString("dd.MM.yyyy") & t) 'datum
                    'row.Append(art & t) 'oberbegriff Protokolle
                    'row.Append((cleanString(beschreibung)) & t) 'bezeichnung beschreibung
                    'row.Append((outfile) & t) 'pfad
                    'row.Append("" & t) 'ordner im mediencenter
                    'row.Append("" & t) 'ordner im mediencenter
                    'row.Append("" & t) 'ordner im mediencenter

                    ''If iblock < blockMAX Then
                    ''    block.AppendLine(ws.ToString)
                    ''    ws.Clear()
                    ''    iblock += 1
                    ''Else
                    'If csvzeileSpeichern(row.ToString, puAusgabeStream) Then
                    '    'iblock = 0
                    '    'block.Clear()
                    '    row.Clear()
                    'Else
                    '    Debug.Print("oooo")
                    'End If


                    'ws.Clear()
                    idok += 1
                    If idok > maxobj Then Exit For
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                           inputfile & Environment.NewLine &
                           vid & "/" & eid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    System.Windows.Forms.Application.DoEvents()
                End Try
                'GC.Collect()
                'GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(row.ToString, puAusgabeStream)
            'row.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)

            ' Datei speichern
            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        l("fertig  " & puFehler)
    End Sub

    Private Function setzeDatumfuerEreignisdatei(outfile As String, dbdatum As Date) As Boolean
        Try
            If File.Exists(outfile) Then
                File.SetLastWriteTime(outfile, dbdatum)
                Return True
            End If
            Return False
        Catch ex As Exception
            l("fertig  " & ex.ToString)
            Return False
        End Try
    End Function

    Private Function schreibeEreignisdatei(outfile As String, outstring As String) As Boolean
        Try
            My.Computer.FileSystem.WriteAllText(outfile, outstring, False)
            Return True
        Catch ex As Exception
            l("fertig  " & ex.ToString)
            Return False
        End Try
    End Function

    Private Function erzeugeEreignisString(beschreibung As String, richtung As String, art As String,
                                           dbdatum As Date,
                                           vid As String, eid As String, typnr As String, notiz As String) As String
        Dim pu As New Text.StringBuilder
        Try
            pu.Append("vorgang: " & vid & " ereignis: " & eid & Environment.NewLine & "\n")
            pu.Append("richtung: " & cleanString(richtung) & " art: " & cleanString(art) & Environment.NewLine)
            pu.Append("datum: " & dbdatum.ToString("yyyyMMdd_hhmmss") & Environment.NewLine)
            pu.Append("typnr: " & cleanString(typnr) & Environment.NewLine)
            pu.Append("beschreibung: " & cleanStringMitZeilenUmbruch(beschreibung) & Environment.NewLine)
            pu.Append("notiz: " & cleanStringMitZeilenUmbruch(notiz) & Environment.NewLine)
            Return pu.ToString
        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "fehler"
        End Try
    End Function

    Private Sub Button36_Click(sender As Object, e As EventArgs) Handles Button36.Click
        Dim puFehler As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\PU_verlauf" & Environment.UserName & ".log"
        Dim puAusgabe As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_verlaufSummary" & ".xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        '   dateifehlt = "L:\system\batch\margit\auffueller" & Environment.UserName & ".log"

        '  swfehlt.WriteLine(Now)
        ' S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        ' swfehlt.WriteLine("wechsel")
        ' dokumenteMitFullpathTabelleErstellen(swfehlt)
        Dim Sql As String
        Dim maxobj As Integer = 10000000
        Dim endvid As Integer
        Dim startvid = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        puFehler = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\PU_verlauf_" & startvid & ".log"
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        If startvid - 10000 < 1 Then
            endvid = 0
        Else
            endvid = startvid - 10000
        End If
        puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_verlaufSummary_" & startvid & ".xlsx"
        puAusgabe = "e:\proumwelt\xls\" & "dokumente_verlaufSummary_" & startvid & ".xlsx"
        'puAusgabeStream = New IO.StreamWriter(puAusgabe)

        'Sql = "SELECT *  FROM [Paradigma].[dbo].[EREIGNIS_T16]  where not( art like '%email%' or art like '%wiederv%')  order by id desc "
        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where Not (art Like '%email%' or art like '%wiederv%') " &
                " And e.VORGANGSID = s.VORGANGSID " &
                " order by e.id desc "
        ' top 100

        Sql = "  Select   " &
            "  e.VORGANGSID,EINGANG,e.beschreibung,datum,art,richtung, notiz,quelle, " &
            "  DATEINAMEEXT,d_beschreibung, " &
            "  FILEDATUM, typ, CHECKINDATUM, REVISIONSSICHER " &
            "  FROM [Paradigma].[dbo].[EREIGNIS_und_dok]    e,   " &
            "   [Paradigma].[dbo].[stammdaten_tutti] s  " &
            "   where         e.VORGANGSID = s.VORGANGSID    " &
            "  and e.VORGANGSID<" & startvid & " " &
            "  and e.VORGANGSID>" & endvid & " " &
            "   order by    e.VORGANGSID desc,  e.DATUM desc"

        TextBox3.Text = puAusgabe

        Dim relativpfad As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\ereignisse\"
        relativpfad = "e:\proumwelt\summary\"


        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        writeVerlaufPU(puFehler, puAusgabe, Sql, maxobj, relativpfad, startvid)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()

        swfehlt.Close()
        l("fertig  " & puFehler)
        End
    End Sub

    Private Sub writeVerlaufPU(puFehler As String, puAusgabe As String, sql As String, maxobj As Integer, relativpfad As String, startVID As String)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0
        'puAusgabe.AutoFlush = True
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        If Form1.vid = "fehler" Then End
        Dim row As Integer = 1
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        DT = alleDokumentDatenHolen(sql)
        l("vor csvverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim dateinameext, art, richtung, inputfile, summaryOutfile, typnr, outstring, summary As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, FILEDATUM, CHECKINDATUM As Date
        Dim notiz As String
        Dim beschreibung As String
        Dim eingang As Date
        Dim eid, vid As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim zeile As New Text.StringBuilder
        Dim excelkopf As New Text.StringBuilder
        Dim fullfilename, quelle, d_beschreibung, typ, REVISIONSSICHER As String
        Dim t As String = ";"
        excelkopf.Append("Ereignis" & t) 'Az
        excelkopf.Append("datum" & t) 'jahr
        excelkopf.Append("richtung" & t) 'datum
        excelkopf.Append("quelle" & t) 'oberbegriff Protokolle
        excelkopf.Append((cleanString("beschreibung")) & t) 'bezeichnung beschreibung
        excelkopf.Append(("dateiname") & t) 'pfad
        excelkopf.Append("dateibeschreibung" & t) 'ordner im mediencenter
        excelkopf.Append("dateityp" & t) ' 
        excelkopf.Append("revisionssicher" & t) ' 
        excelkopf.Append("filedatum" & t) ' 
        excelkopf.Append("checkindatum" & Environment.NewLine) '  
        'excelkopf.Clear()
        'kopfzeile
        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "datum"
            ws.Cells("e1").Value = "oberbegriff"
            ws.Cells("f1").Value = "bezeichnung"
            ws.Cells("g1").Value = "relativer pfad"
            ws.Cells("h1").Value = "ordner im mediencenter"
            ws.Cells("i1").Value = "dokumentid"
            ws.Cells("j1").Value = "revisionssicher"
            'row.Append("az" & t) 'Az
            'row.Append("jahr" & t) 'jahr
            'row.Append("datum" & t) 'datum
            'row.Append("oberbegriff" & t) 'oberbegriff Protokolle
            'row.Append((cleanString("bezeichnung")) & t) 'bezeichnung beschreibung
            'row.Append(("pfad") & t) 'pfad
            'row.Append("ordner" & t) 'ordner im mediencenter
            'row.Append("revisionssicher" & t) ' 
            'row.Append("bearbeiterid" & t) ' 
            'csvzeileSpeichern(row.ToString, puAusgabe)
            'row.Clear()
            Dim aktvorgangsid As String = "0"
            Dim alter_eingang As Date
            Dim summe As New Text.StringBuilder
            summaryOutfile = makeAktOutfile(dbdatum, aktvorgangsid, relativpfad)
            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1

                    DbMetaDatenVerlaufDokumentHolen(art, richtung, notiz, typnr, dbdatum, eingang, vid,
                                               eid, beschreibung, quelle, dateinameext, d_beschreibung,
                                               FILEDATUM, typ, CHECKINDATUM, REVISIONSSICHER, drr)
                    If vid = aktvorgangsid Then
                        'alte summary weiterschreiben

                        outstring = erzeugeverlaufZeile(beschreibung, richtung, art, dbdatum, dateinameext, quelle, d_beschreibung, typ, REVISIONSSICHER, FILEDATUM, CHECKINDATUM)
                        'summe.Append(excelkopf.ToString)
                        summe.Append(outstring)

                    Else
                        'alte summary schliessen
                        schreibeEreignisdatei(summaryOutfile, summe.ToString)
                        summe.Clear()
                        row += 1
                        'eintrag ins logbuch
                        'zeilebilden

                        ws.Cells("A" & row).Value = aktvorgangsid
                        ws.Cells("b" & row).Value = alter_eingang.ToString("yyyy")
                        ws.Cells("c" & row).Value = ""
                        ws.Cells("d" & row).Value = dbdatum.ToString("dd.MM.yyyy")
                        ws.Cells("e" & row).Value = "summary"
                        ws.Cells("f" & row).Value = art & " " & (cleanString(beschreibung))
                        ws.Cells("g" & row).Value = summaryOutfile
                        ws.Cells("h" & row).Value = "ereignisse"
                        ws.Cells("i" & row).Value = ""
                        ws.Cells("j" & row).Value = "false"

                        'row.Append(aktvorgangsid & t) 'Az
                        'row.Append(alter_eingang.ToString("yyyy") & t) 'jahr
                        'row.Append(t) 'datum
                        'row.Append(t) 'oberbegriff Protokolle
                        'row.Append(t) 'bezeichnung beschreibung
                        'row.Append((summaryOutfile) & t) 'pfad
                        'row.Append("" & t) 'ordner im mediencenter
                        'row.Append("" & t) 'ordner im mediencenter
                        'row.Append("" & t) 'ordner im mediencenter

                        'If csvzeileSpeichern(row.ToString, puAusgabe) Then
                        '    row.Clear()
                        'Else
                        '    Debug.Print("oooo")
                        'End If
                        'neue aufmachen
                        summaryOutfile = makeAktOutfile(dbdatum, vid, relativpfad)
                        alter_eingang = eingang
                        summe = New Text.StringBuilder
                        summe.Append(excelkopf.ToString)
                        aktvorgangsid = vid
                        outstring = erzeugeverlaufZeile(beschreibung, richtung, art, dbdatum, dateinameext, quelle, d_beschreibung, typ, REVISIONSSICHER, FILEDATUM, CHECKINDATUM)
                        summe.Append(outstring)
                    End If
                    l(eid & " " & CStr(art) & " " & ic)
                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" & " vid: " & aktvorgangsid
                    If igesamt Mod 100 = 0 Then
                        System.Windows.Forms.Application.DoEvents()
                    End If


                    idok += 1
                    'If idok > maxobj Then
                    '    Exit For
                    'End If
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                           inputfile & Environment.NewLine &
                           vid & "/" & eid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    'Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(row.ToString, puAusgabe)
            'row.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)

            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        l("fertig  " & puFehler)
    End Sub

    Private Function erzeugeverlaufZeile(beschreibung As String, richtung As String, art As String,
                                           dbdatum As Date,
                                           dateinameext As String, quelle As String, d_beschreibung As String, typ As String, REVISIONSSICHER As String,
                                         FILEDATUM As Date, CHECKINDATUM As Date) As String
        Dim pu As New Text.StringBuilder
        Dim t = ";"
        'dbdatum, dateinameext, quelle, d_beschreibung, typ, REVISIONSSICHER, FILEDATUM, CHECKINDATUM
        Try
            pu.Append(art & t)
            pu.Append(dbdatum.ToString("yyyyMMdd_hhmmss") & t)
            pu.Append(clsString.removeSemikolon(cleanString(richtung)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(quelle)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(beschreibung)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(dateinameext)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(d_beschreibung)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(typ)) & t)
            pu.Append(clsString.removeSemikolon(cleanString(REVISIONSSICHER)) & t)
            If clsDBtools.fieldvalueDate(FILEDATUM) < "1/1/1990" Then
                pu.Append("" & t)
            Else
                pu.Append(cleanString(clsDBtools.fieldvalueDate(FILEDATUM).ToString("yyyyMMdd_hhmmss")) & t)
            End If
            If clsDBtools.fieldvalueDate(CHECKINDATUM) < "1/1/1990" Then
                pu.Append("" & t & Environment.NewLine)
            Else
                pu.Append(cleanString(clsDBtools.fieldvalueDate(CHECKINDATUM).ToString("yyyyMMdd_hhmmss")) & Environment.NewLine)
            End If

            Return pu.ToString
        Catch ex As Exception
            l("fehler  " & ex.ToString)
            Return "fehler"
        End Try
    End Function

    Private Function makeAktOutfile(ByRef dbdatum As Date, vid As String, relativpfad As String) As String
        Dim out As String

        Try
            out = ("Summary") & "_" & cleanString(vid) & ".csv"
            out = relativpfad & vid & "\" & out
            If Not IO.Directory.Exists(relativpfad & vid) Then
                IO.Directory.CreateDirectory(relativpfad & vid)
            End If
            Return out
        Catch ex As Exception
            l("fertig  " & ex.ToString)
        End Try
    End Function

    Private Sub DbMetaDatenVerlaufDokumentHolen(ByRef art As String, ByRef richtung As String, ByRef notiz As String, ByRef typnr As String, ByRef dbdatum As Date, ByRef eingang As Date,
                                               ByRef vid As String, ByRef eid As String, ByRef beschreibung As String, ByRef quelle As String, ByRef dateinameext As String,
                                                ByRef d_beschreibung As String, ByRef fILEDATUM As Date, ByRef typ As String, ByRef cHECKINDATUM As Date,
                                                ByRef rEVISIONSSICHER As String, drr As DataRow)
        Try
            vid = CStr(clsDBtools.fieldvalue(drr.Item("vorgangsid"))) 'vid 
            'eid = CStr(clsDBtools.fieldvalue(drr.Item("eid")))
            richtung = (CStr(clsDBtools.fieldvalue(drr.Item("richtung"))))
            'typnr = (CStr(clsDBtools.fieldvalue(drr.Item("typnr"))))
            notiz = (CStr(clsDBtools.fieldvalue(drr.Item("notiz"))))
            dbdatum = CDate(clsDBtools.fieldvalueDate(drr.Item("datum")))
            eingang = CDate(clsDBtools.fieldvalueDate(drr.Item("eingang")))
            beschreibung = (CStr(clsDBtools.fieldvalue(drr.Item("Beschreibung"))))

            d_beschreibung = (CStr(clsDBtools.fieldvalue(drr.Item("d_beschreibung"))))
            typ = (CStr(clsDBtools.fieldvalue(drr.Item("typ"))))
            dateinameext = (CStr(clsDBtools.fieldvalue(drr.Item("dateinameext"))))
            quelle = (CStr(clsDBtools.fieldvalue(drr.Item("quelle"))))
            'quelle = CStr(clsDBtools.fieldvalue(drr.Item("kuerzel1"))) '
            fILEDATUM = CDate(clsDBtools.fieldvalueDate(drr.Item("fILEDATUM")))
            cHECKINDATUM = CDate(clsDBtools.fieldvalueDate(drr.Item("cHECKINDATUM")))
            rEVISIONSSICHER = (CStr(clsDBtools.fieldvalue(drr.Item("rEVISIONSSICHER"))))

            art = CStr(clsDBtools.fieldvalue(drr.Item("art")))
        Catch ex As Exception
            l("fehler in DbMetaDatenDokumentHolen:" & vid & ex.ToString)
        End Try
    End Sub

    Private Sub Button33_Click(sender As Object, e As EventArgs) Handles Button33.Click
        Dim puFehler As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\PU_verlauf" & Environment.UserName & ".log"
        Dim puAusgabe As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_verlaufSummary" & ".xlsx"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        '   dateifehlt = "L:\system\batch\margit\auffueller" & Environment.UserName & ".log"

        '  swfehlt.WriteLine(Now)
        ' S1020dokumenteMitFullpathTabelleErstellen("DOKUFULLNAME", swfehlt) 'referenzfälleNeuZuweisen
        ' swfehlt.WriteLine("wechsel")
        ' dokumenteMitFullpathTabelleErstellen(swfehlt)
        Dim starttime As Date = Now
        Dim Sql As String
        Dim maxobj As Integer = 0
        Dim endvid As Integer
        Dim startvid = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        'puFehler = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\PU_verlauf_" & startvid & ".log"
        puFehler = "t:\chronologie\chronologie" & startvid & ".log"
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        swfehlt.WriteLine(Now.ToString("yyyyMMdd_hhmmss"))
        If startvid - 10000 < 1 Then
            endvid = 0
        Else
            endvid = startvid - 10000
        End If
        'puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\" & "dokumente_verlaufSummary_" & startvid & ".xlsx"
        puAusgabe = "t:\chronologie\chronologie_" & startvid & ".xlsx"
        'puAusgabeStream = New IO.StreamWriter(puAusgabe)

        'Sql = "SELECT *  FROM [Paradigma].[dbo].[EREIGNIS_T16]  where not( art like '%email%' or art like '%wiederv%')  order by id desc "
        Sql = "    Select   * FROM [Paradigma].[dbo].[EREIGNIS_T16]    e, " &
                "  [Paradigma].[dbo].[stammdaten_tutti] s " &
                " where Not (art Like '%email%' or art like '%wiederv%') " &
                " And e.VORGANGSID = s.VORGANGSID " &
                " order by e.id desc "
        ' top 100

        Sql = "  Select   " &
            "  e.VORGANGSID,EINGANG,e.beschreibung,datum,art,richtung, notiz,quelle, " &
            "  DATEINAMEEXT,d_beschreibung, " &
            "  FILEDATUM, typ, CHECKINDATUM, REVISIONSSICHER " &
            "  FROM [Paradigma].[dbo].[EREIGNIS_und_dok]    e,   " &
            "   [Paradigma].[dbo].[stammdaten_tutti] s  " &
            "   where         e.VORGANGSID = s.VORGANGSID    " &
            "  and e.VORGANGSID<" & startvid & " " &
            "  and e.VORGANGSID>" & endvid & " " &
            "   order by    e.VORGANGSID desc,  e.DATUM desc"

        TextBox3.Text = puAusgabe

        Dim relativpfad As String '= "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\ereignisse\"
        relativpfad = "\\KH-W-FS02\Proumwelt_Migration\chronologie\"


        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        'writeVerlaufPU(puFehler, puAusgabe, Sql, maxobj, relativpfad, startvid)
        writechronologie(puFehler, puAusgabe, Sql, maxobj, relativpfad, startvid)
        'puAusgabeStream.Close()
        'puAusgabeStream.Dispose()
        swfehlt.WriteLine(Now.ToString("yyyyMMdd_hhmmss"))
        swfehlt.Close()
        Dim intervall As Long
        intervall = DateDiff(DateInterval.Minute, Now, starttime)
        l("dauer min " & intervall)
        l("fertig  " & puFehler)
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        System.Diagnostics.Process.Start("explorer", puFehler)
        End
    End Sub

    Private Sub writechronologie(puFehler As String, puAusgabe As String, sql As String, maxobj As Integer, relativpfad As String, startvid As Integer)
        Dim DT As System.Data.DataTable
        Dim idok As Integer = 0

        TextBox1.Text = "writeDokumentePU" & Environment.NewLine & "Grunddaten einlesen"
        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= " fertig"

        'puAusgabe.AutoFlush = True
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        If Form1.vid = "fehler" Then End
        Dim row As Integer = 1
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        DT = alleDokumentDatenHolen(sql)
        l("vor csvverarbeiten")
        Dim ic As Integer = 0
        Dim igesamt As Integer = 0
        Dim dateinameext, art, richtung, inputfile, summaryOutfile, typnr, outstring, summary As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum, FILEDATUM, CHECKINDATUM As Date
        Dim fristdatum, aCHECKINDATUM As String
        Dim notiz, neueingang As String
        Dim beschreibung As String
        Dim eingang As Date
        Dim eid, vid As String
        Dim myoracle As SqlClient.SqlConnection
        myoracle = getMSSQLCon()
        myoracle.Open()
        Dim zeile As New Text.StringBuilder
        'Dim excelkopf As New Text.StringBuilder
        Dim fullfilename, quelle, d_beschreibung, typ, REVISIONSSICHER As String
        Dim t As String = ";"
        'excelkopf.Append("Ereignis" & t) 'Az
        'excelkopf.Append("datum" & t) 'jahr
        'excelkopf.Append("richtung" & t) 'datum
        'excelkopf.Append("quelle" & t) 'oberbegriff Protokolle
        'excelkopf.Append((cleanString("beschreibung")) & t) 'bezeichnung beschreibung
        'excelkopf.Append(("dateiname") & t) 'pfad
        'excelkopf.Append("dateibeschreibung" & t) 'ordner im mediencenter
        'excelkopf.Append("dateityp" & t) ' 
        'excelkopf.Append("revisionssicher" & t) ' 
        'excelkopf.Append("filedatum" & t) ' 
        'excelkopf.Append("checkindatum" & Environment.NewLine) '  
        'ExcelPackage.LicenseContext = LicenseContext.NonCommercial
        'ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.

        ' Neues Excel-Dokument


        Using package As New ExcelPackage()
            Dim ws = package.Workbook.Worksheets.Add("Daten")
            ws.Cells("A1").Value = "az"
            ws.Cells("B1").Value = "jahr"
            ws.Cells("c1").Value = "obergruppe"
            ws.Cells("d1").Value = "datum"
            ws.Cells("e1").Value = "fristdatum"
            ws.Cells("f1").Value = "zuruckdatum"
            ws.Cells("g1").Value = "typ"
            ws.Cells("h1").Value = "empfaenger"
            ws.Cells("i1").Value = "sachbearbeiter"
            ws.Cells("j1").Value = "textzeile"
            ws.Cells("k1").Value = "vermerk"

            Dim aktvorgangsid As String = "0"
            Dim alter_eingang As String
            'Dim summe As New Text.StringBuilder
            'summaryOutfile = makeAktOutfile(dbdatum, aktvorgangsid, relativpfad)
            For Each drr As DataRow In DT.Rows
                Try
                    igesamt += 1
                    DbMetaDatenVerlaufDokumentHolen(art, richtung, notiz, typnr, dbdatum, eingang, vid,
                                               eid, beschreibung, quelle, dateinameext, d_beschreibung,
                                               FILEDATUM, typ, CHECKINDATUM, REVISIONSSICHER, drr)
                    'If vid = aktvorgangsid Then
                    'outstring = erzeugeverlaufZeile(beschreibung, richtung, art, dbdatum, dateinameext, quelle, d_beschreibung, typ, REVISIONSSICHER, FILEDATUM, CHECKINDATUM)
                    '    'summe.Append(outstring)
                    'Else
                    'alte summary schliessen
                    'schreibeEreignisdatei(summaryOutfile, summe.ToString)
                    'summe.Clear()

                    'CStr(clsDBtools.fieldvalue(drr.Item("kuerzel1"))) '
                    neueingang = getNeueingang4vid(vid)
                    If neueingang = String.Empty Then
                        'keine grunddaten gefunden upps
                        l(vid & " keine grunddaten gefunden upps " & vid)
                        Continue For
                    End If

                    row += 1
                    ws.Cells("A" & row).Value = vid
                    ws.Cells("b" & row).Value = neueingang 'eingang.ToString("yyyy")
                    ws.Cells("c" & row).Value = "-"
                    ws.Cells("d" & row).Value = dbdatum.ToString("dd.MM.yyyy")


                    If clsDBtools.fieldvalueDate(FILEDATUM) < "1/1/1990" Then
                        'pu.Append("" & t)
                        fristdatum = ""
                    Else
                        fristdatum = cleanString(clsDBtools.fieldvalueDate(FILEDATUM).ToString("yyyyMMdd_hhmmss"))
                    End If
                    If clsDBtools.fieldvalueDate(CHECKINDATUM) < "1/1/1990" Then
                        aCHECKINDATUM = ""
                    Else
                        aCHECKINDATUM = cleanString(clsDBtools.fieldvalueDate(CHECKINDATUM).ToString("yyyyMMdd_hhmmss"))
                    End If
                    d_beschreibung = (CStr(clsDBtools.fieldvalue(drr.Item("d_beschreibung"))))


                    ws.Cells("e" & row).Value = fristdatum
                    ws.Cells("f" & row).Value = aCHECKINDATUM
                    ws.Cells("g" & row).Value = art ' & " " & (cleanString(beschreibung))
                    ws.Cells("h" & row).Value = "-"
                    ws.Cells("i" & row).Value = quelle
                    ws.Cells("j" & row).Value = (cleanString(beschreibung))
                    'ws.Cells("k" & row).Value = d_beschreibung & ", " & dateinameext
                    ws.Cells("k" & row).Value = dateinameext

                    'row.Append(aktvorgangsid & t) 'Az
                    'row.Append(alter_eingang.ToString("yyyy") & t) 'jahr
                    'row.Append(t) 'datum
                    'row.Append(t) 'oberbegriff Protokolle
                    'row.Append(t) 'bezeichnung beschreibung
                    'row.Append((summaryOutfile) & t) 'pfad
                    'row.Append("" & t) 'ordner im mediencenter
                    'row.Append("" & t) 'ordner im mediencenter
                    'row.Append("" & t) 'ordner im mediencenter

                    'If csvzeileSpeichern(row.ToString, puAusgabe) Then
                    '    row.Clear()
                    'Else
                    '    Debug.Print("oooo")
                    'End If
                    'neue aufmachen
                    'summaryOutfile = makeAktOutfile(dbdatum, vid, relativpfad)
                    alter_eingang = neueingang
                    'summe = New Text.StringBuilder
                    'summe.Append(excelkopf.ToString)
                    aktvorgangsid = vid
                    'outstring = erzeugeverlaufZeile(beschreibung, richtung, art, dbdatum, dateinameext, quelle, d_beschreibung, typ, REVISIONSSICHER, FILEDATUM, CHECKINDATUM)
                    'summe.Append(outstring)
                    'End If
                    l(eid & " " & CStr(art) & " " & ic)
                    TextBox3.Text = igesamt & " von " & DT.Rows.Count & "   [maxobj4test: " & maxobj & " ]" & " vid: " & aktvorgangsid
                    If igesamt Mod 100 = 0 Then
                        System.Windows.Forms.Application.DoEvents()
                    End If


                    idok += 1
                    'If idok > maxobj Then
                    '    Exit For
                    'End If
                Catch ex As Exception
                    l("fehler2: " & ex.ToString)
                    TextBox2.Text = ic.ToString & Environment.NewLine & " " &
                           inputfile & Environment.NewLine &
                           vid & "/" & eid & " " & igesamt & "(" & DT.Rows.Count.ToString & ")" & Environment.NewLine &
                           TextBox2.Text
                    'Application.DoEvents()
                End Try
                GC.Collect()
                GC.WaitForFullGCComplete()
            Next
            'csvzeileSpeichern(row.ToString, puAusgabe)
            'row.Clear()

            swfehlt.WriteLine(idok & "Teil2 fertig  -------" & Now.ToString & "-------------- " & igesamt)

            Dim fi As New FileInfo(puAusgabe)
            package.SaveAs(fi)
        End Using
        l("fertig  " & puFehler)
    End Sub

    Private Sub Button35_Click(sender As Object, e As EventArgs) Handles Button35.Click
        'probaugstammdaten
        Dim puFehler As String = "T:\grunddaten\illegal.log"
        Dim puAusgabe As String = "e:\proumwelt\xls\" & "illegal" & ".xlsx"
        puAusgabe = "O:\UMWELT\B\GISDatenEkom\proumweltaufbereitung\umsetzung\illegal.xlsx"
        puAusgabe = "T:\grunddaten\illegal.csv"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        Sql = "SELECT * FROM [Paradigma].[dbo].[t17] " &
            " order by vorgangsid desc  "
        'Sql = "SELECT initial_,kuerzel1,aktiv FROM [Paradigma].[dbo].[BEARBEITER_T5] " &
        '    " order by aktiv desc  "
        '[BEARBEITER_T5]
        'Sql = "SELECT        distinct [STORAUMNR] as raum,count(  [STORAUMNR]) as anz  FROM [Paradigma].[dbo].[STAMMDATEN_T41]  group by [STORAUMNR]  order by anz desc"

        TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        'writeStammdatenPU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln, swfehlt)
        'writeIllegalePU(puFehler, puAusgabe, Sql, maxobj, umlautwandeln, swfehlt)

        Dim meineDT As System.Data.DataTable
        meineDT = alleDokumentDatenHolen(Sql)

        Dim dt As System.Data.DataTable = meineDT
        Dim filePath As String = puAusgabe '"e:\illegal.csv"

        Using writer As New StreamWriter(filePath, False, System.Text.Encoding.UTF8)

            ' Spaltennamen schreiben
            Dim columnNames = dt.Columns.Cast(Of DataColumn)().
                      Select(Function(c) c.ColumnName)
            writer.WriteLine(String.Join(";", columnNames))

            ' Zeilen schreiben
            For Each row As DataRow In dt.Rows
                Dim fields = row.ItemArray.Select(Function(f) f.ToString().Replace(";", " ").Replace(vbCrLf, " ").Replace(vbCr, " ").Replace(vbLf, " "))
                writer.WriteLine(String.Join(";", fields))
            Next

        End Using

        'System.Diagnostics.Process.Start("explorer", puFehler)
        System.Diagnostics.Process.Start("explorer", puAusgabe)
        End
    End Sub

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged

    End Sub

    Private Sub Button37_Click(sender As Object, e As EventArgs) Handles Button37.Click
        TextBox1.Text &= "merge " & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()
        'merge excel files
        'T:\dokumente\main
        TextBox1.Text &= "T:\dokumente\ereignisse"
        System.Windows.Forms.Application.DoEvents()
        Mergetest("T:\dokumente\ereignisse", "T:\MERGED_EreignisseDoks.xlsx")

        TextBox1.Text &= "T:\dokumente\main"
        System.Windows.Forms.Application.DoEvents()
        Mergetest("T:\dokumente\main", "T:\MERGED_MainDoks.xlsx")

        TextBox1.Text &= "T:\chronologie"
        System.Windows.Forms.Application.DoEvents()
        Mergetest("T:\chronologie", "T:\MERGED_Chronologie.xlsx")


        'TextBox1.Text &= "dokumente"
        'System.Windows.Forms.Application.DoEvents()
        'Mergetest("T:\mergedDokus", "T:\MERGED_alleDoks.xlsx")
        TextBox1.Text &= "fertig"

    End Sub





    'Private Sub Button16_Click_1(sender As Object, e As EventArgs) Handles Button16.Click

    'End Sub

    Private Sub Button17_Click(sender As Object, e As EventArgs) Handles Button17.Click
        ' BLOB als Datei speichern
        Dim DT As System.Data.DataTable
        Dim relativpfad, dateinameext, typ, dokumentid, inputfile, outfile As String
        Dim newsavemode As Boolean
        Dim istRevisionssicher As Boolean
        Dim dbdatum As Date
        Dim initial As String
        Dim eid As Integer
        Dim ausCheckDokumentid = 414080
        Dim res = InputBox("DOKID: ", "Bitte die DOkID des gewünschten Dokumentes hier angeben!", 414080)
        ausCheckDokumentid = res
        l("revisionssicher ")
        Dim logfile As String = "C:\tempout\blob\Blobout_" & Environment.UserName & ".txt"
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)
        'outdir = "L:\cache\paradigma\thumbnails\"
        outdir = "C:\tempout\blob"

        checkoutRoot = Environment.GetFolderPath(Environment.SpecialFolder.Desktop) & "\paradigma\muell\"
        inndir = "\\file-paradigma\paradigma\test\paradigmaArchiv\backup\archiv"
        '  vid = modPrep.getVid()
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        If vid = "fehler" Then End
        Dim Sql As String
        Sql = "SELECT * FROM dokumente where   ort<2000000 and ort>0  " &
                  " and (revisionssicher=1) order by ort desc "
        Sql = "SELECT * FROM dokumente " &
            " LEFT JOIN t08 " &
            " ON dokumente.DOKUMENTID = t08.DOKID " &
            " where  dokid =" & ausCheckDokumentid
        DT = RevSicherdokumentDatenHolen(Sql)
        dateinameext = CStr(DT.Rows(0).Item("Verfahrensart"))
        'teil1 = pdf -----------------------------------------------
        Dim igesamt As Integer = 0
        Dim ic As Integer = 0
        '##########################
        Dim myoracle = getSQLConnection()
        sw.WriteLine(ausCheckDokumentid)
        outfile = outdir & "\" & dateinameext '"\ausCheckDokumentid.pdf"
        Dim ausgecheckt As Boolean = checkoutNachDatei(ausCheckDokumentid, outfile, myoracle)

        Process.Start(outdir)

    End Sub

    Private Sub Button38_Click(sender As Object, e As EventArgs) Handles Button38.Click
        strassenabgleichIngradaProsoz()
    End Sub
    Private Sub strassenabgleichIngradaProsoz()
        l("initdb  ende")
        Dim Sql As String
        Dim maxobj As Integer = 0
        maxobj = setMaxObj(maxobj)
        Dim umlautwandeln As Boolean = True : umlautwandeln = CBool(CheckBox2.Checked)
        Sql = "use lkof;SELECT  distinct gemeinde,f.lagebezeichnung  FROM   dbo.tbl_lieg_flurstueck AS f  " &
                 "LEFT OUTER JOIN       dbo.tbl_reg_gemeinde AS g   " &
                 "ON f.gemeinde_gemeindeschluessel = g.gemeindeschluessel   " &
                 "where lagebezeichnung is not null    " &
                 "order by gemeinde, lagebezeichnung "
        'TextBox1.Text = puAusgabe
        TextBox2.Text = Sql
        Dim meineDT As System.Data.DataTable
        meineDT = getDTingrada(Sql)

        Dim ingradaRoh As List(Of strassenOrtItem)
        ingradaRoh = ingrada2obj(meineDT)
        ingradaRoh = ingradaKorrekturStrasse(ingradaRoh)
        Dim IngradaEindeutigeListe = ingradaRoh _
                    .GroupBy(Function(x) x.ort & "|" & x.strasse) _
                    .Select(Function(g) g.First()) _
                    .ToList()



        Dim probaugstrassendt As System.Data.DataTable
        Sql = "SELECT  distinct      o.[Bezeichnung] as ort, s.[Bezeichnung]  as strasse       " &
                   "FROM [prosozbau].[dbo].[PBPBauort] o, [prosozbau].[dbo].[PBPStrasse] s  " &
                   "where s.Bauort_Key1=o.id  " &
                   "order by   o.[Bezeichnung] ,  s.[Bezeichnung] "
        probaugstrassendt = alleDokumentDatenHolen(Sql)
        Dim probaugStrassenListe As List(Of strassenOrtItem)
        probaugStrassenListe = ingrada2obj(probaugstrassendt)

        Dim logfile = IO.Path.Combine(Environment.GetFolderPath(System.Environment.SpecialFolder.MyDocuments),
                                           "strassenabgleich" & Format(Now, "yy") & ".log")
        sw = New IO.StreamWriter(logfile)
        sw.AutoFlush = True
        sw.WriteLine(Now)

        For i = 0 To IngradaEindeutigeListe.Count - 1
            If existiertInProbauG(IngradaEindeutigeListe(i), probaugStrassenListe) Then
                Debug.Print(IngradaEindeutigeListe(i).ort & " ; " & IngradaEindeutigeListe(i).strasse)
            Else
                If IngradaEindeutigeListe(i).strasse.Count = 1 Then
                Else
                    sw.WriteLine(IngradaEindeutigeListe(i).ort & " ; " & IngradaEindeutigeListe(i).strasse)
                End If
            End If
        Next
    End Sub

    Private Function existiertInProbauG(ingrada As strassenOrtItem, probaug As List(Of strassenOrtItem)) As Boolean
        Try
            Return probaug.Any(Function(x) x.ort = ingrada.ort AndAlso x.strasse = ingrada.strasse)
        Catch ex As Exception

        End Try
    End Function

    Function StrasseUndHausnummerByFirstDigit(input As String, ByRef hausnr As String) As String
        Dim s = input.Trim()
        ' erste Position finden, an der ein Ziffernzeichen kommt
        Dim pos As Integer = -1
        For i = 0 To s.Length - 1
            If Char.IsDigit(s(i)) Then
                pos = i
                Exit For
            End If
        Next
        If pos = -1 Then
            Return (s)  ' keine Hausnummer gefunden
        End If
        Dim strasse = s.Substring(0, pos).TrimEnd()
        hausnr = s.Substring(pos).Trim()
        Return strasse
    End Function

    Private Function ingradaKorrekturStrasse(ingradaRoh As List(Of strassenOrtItem)) As List(Of strassenOrtItem)
        Dim cmb As New strassenOrtItem
        Dim hausnr As String
        Dim ingradaneu As New List(Of strassenOrtItem)
        For i = 0 To ingradaRoh.Count - 1
            hausnr = ""
            cmb = New strassenOrtItem
            cmb.ort = ingradaRoh(i).ort
            If ingradaRoh(i).ort.Contains("(hessen") Then
                ingradaRoh(i).ort = "langen"
                cmb.ort = "langen"
            End If
            If ingradaRoh(i).strasse.Contains("(") Then
                Continue For
            End If
            If ingradaRoh(i).strasse.StartsWith("am babenhäuser weg links") Then
                Debug.Print("")
            End If
            cmb.strasse = StrasseUndHausnummerByFirstDigit(ingradaRoh(i).strasse, hausnr)
            If hausnr = String.Empty Then
                Continue For
            End If
            ingradaneu.Add(cmb)
        Next
        Return ingradaneu
    End Function

    Private Shared Function ingrada2obj(meineDT As System.Data.DataTable) As List(Of strassenOrtItem)
        Dim cmb As New strassenOrtItem
        Dim internlist As New List(Of strassenOrtItem)(90000)
        For i = 0 To meineDT.Rows.Count - 1
            cmb = New strassenOrtItem
            cmb.ort = CStr(meineDT.Rows(i).Item(0)).ToLower.Trim
            cmb.strasse = CStr(meineDT.Rows(i).Item(1)).ToLower.Trim
            internlist.Add(cmb)
            'If cmb.ort.StartsWith("Seligenstadt") Then

            '    If cmb.strasse.StartsWith("Zwischen d") Then
            '        Debug.Print("zwischen d")
            '    End If

            'End If
        Next
        Return internlist
    End Function

    Private Function getDTingrada(Sql As String) As System.Data.DataTable
        Dim cstring As String = "Server=KH-W-INGRADA;Database=LKOF;User=Ingrada;Pwd=Starry-Footless6-Mashing-Backboned;"
        Dim myConn = New SqlConnection(cstring)
        'Dim myCmd = myConn.CreateCommand
        'myCmd.CommandText = Sql
        l("vor open " & Sql)
        myConn.Open()

        Dim com As New SqlClient.SqlCommand(Sql, myConn)
        Dim da As New SqlClient.SqlDataAdapter(com)
        'da.MissingSchemaAction = MissingSchemaAction.AddWithKey

        Dim mycount As Integer
        mycount = da.Fill(dt)
        Return dt
    End Function

    Private Sub Button39_Click(sender As Object, e As EventArgs) Handles Button39.Click
        PdfMerge.testmerge()
    End Sub

    Private Sub Button18_Click(sender As Object, e As EventArgs)

    End Sub


    Private Shared Function getSQLConnection() As SqlClient.SqlConnection
        Dim myoracle As SqlClient.SqlConnection
        Dim host, datenbank, schema, tabelle, dbuser, dbpw, dbport As String
        host = "kh-w-sql02" : schema = "Paradigma" : dbuser = "sgis" : dbpw = "Grunt8-Cornhusk-Reporter"
        'Dim conbuil As New SqlClient.SqlConnectionStringBuilder
        Dim v = "Data Source=" & host & ";User ID=" & dbuser & ";Password=" & dbpw & ";" +
                "Initial Catalog=" & schema & ";"

        myoracle = New SqlClient.SqlConnection(v)
        Return myoracle
    End Function

    Shared Function checkoutNachDatei(dokmetaDokid As Integer, dateiname As String, myoracle As SqlClient.SqlConnection) As Boolean
        Try
            sw.WriteLine("checkoutNachDatei---------------------- anfang")
            If clsBlob.ausBLOBdbholen(dateiname, dokmetaDokid, myoracle) Then
                Return True
            Else
                Return False
            End If
            sw.WriteLine("checkoutNachDatei---------------------- ende")
        Catch ex As System.Exception
            sw.WriteLine("Fehler in checkoutNachDatei: " & ex.ToString())
            Return False
        End Try
    End Function
    Shared Sub Mergetest(folder As String, folderOUT As String)
        ' Lizenz kontext (erforderlich ab EPPlus 5)
        'ExcelPackage.LicenseContext = LicenseContext.NonCommercial
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        Dim zeilenStarter As Integer = 2 ' Startzeile für das Zusammenführen (1 = erste Zeile, 2 = zweite Zeile usw.)
        'Dim folder = "T:\dokumente\main"
        'Dim outPath = Path.Combine(folder, folderOUT)
        Dim csvdatei As String = folderOUT.Replace(".xlsx", ".csv")
        Dim sw As New IO.StreamWriter(csvdatei)

        sw.AutoFlush = True
        Dim csvZeile As New Text.StringBuilder
        Dim outPath = (folderOUT)
        Dim filecounter As Integer = 0
        Dim istErsteDatei As Boolean = True
        Dim files = Directory.GetFiles(folder) _
            .Where(Function(f)
                       Dim ext = Path.GetExtension(f).ToLowerInvariant()
                       Return ext = ".xlsx"
                   End Function) _
            .OrderBy(Function(f) f) _
            .ToArray()

        If files.Length = 0 Then
            Console.WriteLine("Keine .xlsx-Dateien gefunden.")
            Return
        End If

        Using outPkg As New ExcelPackage()
            Dim outWs = outPkg.Workbook.Worksheets.Add("Merged")
            Dim nextRow As Integer = 1

            For Each file In files

                Using inPkg As New ExcelPackage(New FileInfo(file))
                    Dim inWs = inPkg.Workbook.Worksheets.FirstOrDefault()
                    If inWs Is Nothing Then Continue For

                    Dim endRow As Integer = 0
                    Dim endCol As Integer = 0
                    If inWs.Dimension IsNot Nothing Then
                        endRow = inWs.Dimension.End.Row
                        endCol = inWs.Dimension.End.Column
                    End If

                    If endRow = 0 OrElse endCol = 0 Then Continue For
                    If filecounter > 0 Then zeilenStarter = 2 Else zeilenStarter = 1
                    For r As Integer = zeilenStarter To endRow
                        For c As Integer = 1 To endCol
                            'If inWs.Cells(r, c).Value.tolower() = "az" Then                                 Continue For
                            outWs.Cells(nextRow, c).Value = inWs.Cells(r, c).Value
                            csvZeile.Append(inWs.Cells(r, c).Value.ToString().Replace(";", " ").Replace(vbCrLf, " ").Replace(vbCr, " ").Replace(vbLf, " ") & ";")
                        Next
                        sw.WriteLine(csvZeile.ToString())
                        csvZeile.Clear()
                        nextRow += 1
                    Next
                End Using
                filecounter += 1
            Next
            filecounter = 0
            If File.Exists(outPath) Then File.Delete(outPath)
            outPkg.SaveAs(New FileInfo(outPath))
        End Using
        sw.Close()
        sw.Dispose()
        Console.WriteLine("Fertig: " & outPath)
    End Sub
    Private Sub Button34_Click(sender As Object, e As EventArgs) Handles Button34.Click

        Dim puFehler = "t:\konsistenzz.log"
        'Dim puAusgabeStream As New IO.StreamWriter(puAusgabe, False, System.Text.Encoding.GetEncoding(1252))
        swfehlt = New IO.StreamWriter(puFehler)
        swfehlt.AutoFlush = True


        TextBox1.Text = "konsistenzprüfung" & Environment.NewLine & "Grunddaten einlesen"

        grunddaten = spaltenAufLISTeinlesen("t:\grunddaten.xlsx")
        TextBox1.Text &= " fertig"
        TextBox2.Text = ""

        TextBox1.Text &= "antragsteller " & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()
        testXLS("t:\antragsteller.xlsx", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine

        TextBox1.Text &= "kataster " & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()
        testXLS("t:\kataster.xlsx", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine

        TextBox1.Text &= "lageadresse " & Environment.NewLine
        testXLS("t:\lageadresse.xlsx", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()

        TextBox1.Text &= "wiedervorlagen " & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()
        testXLS("t:\wiedervorlagen.xlsx", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine
        System.Windows.Forms.Application.DoEvents()



        TextBox1.Text &= "merged_chronologie csv" & Environment.NewLine
        swfehlt.WriteLine("merged_chronologie csv")
        System.Windows.Forms.Application.DoEvents()
        testCSV("t:\merged_chronologie.csv", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine


        TextBox1.Text &= "merged_ereignissedoks csv" & Environment.NewLine
        swfehlt.WriteLine("merged_ereignissedoks csv")
        System.Windows.Forms.Application.DoEvents()
        testCSV("t:\merged_ereignissedoks.csv", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine


        TextBox1.Text &= "merged_maindoks csv" & Environment.NewLine
        swfehlt.WriteLine("merged_maindoks csv")
        System.Windows.Forms.Application.DoEvents()
        testCSV("t:\merged_maindoks.csv", swfehlt)
        TextBox1.Text &= " fertig" & Environment.NewLine









        'Environment.Exit(0)
    End Sub
    Public Function spaltenAufLISTeinlesen(dateiname As String) As List(Of PrimeKey)
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        Dim liste As New List(Of PrimeKey)

        Try


            Using package As New ExcelPackage(New FileInfo(dateiname))

                Dim ws As ExcelWorksheet = package.Workbook.Worksheets(0)

                If ws.Dimension Is Nothing Then
                    Return liste
                End If

                ' Ab Zeile 2, da Zeile 1 die Überschriften enthält
                For r As Integer = 2 To ws.Dimension.End.Row

                    Dim az As String = ws.Cells(r, 1).Text.Trim()
                    Dim jahr As String = ws.Cells(r, 2).Text.Trim()

                    ' Leere Zeilen überspringen
                    If az <> "" OrElse jahr <> "" Then

                        Dim z As New PrimeKey With {
                        .az = az,
                        .jahr = jahr
                    }

                        liste.Add(z)

                    End If

                Next

            End Using

        Catch ex As Exception
            MsgBox("Fehler beim Einlesen von " & dateiname & vbCrLf &
               ex.Message)

        End Try

        Return liste

    End Function
    Public Function istvorhanden(z As PrimeKey) As Boolean
        Try
            If grunddaten Is Nothing Then
                Return False
            End If
            For Each eintrag As PrimeKey In grunddaten
                If eintrag.az = z.az AndAlso
           eintrag.jahr = z.jahr Then
                    Return True
                End If
            Next
            Return False
        Catch ex As Exception
            MsgBox("istvorhanden  Fehler beim Testen von " & z.az & vbCrLf &
           ex.Message)
            Return False
        End Try
    End Function

    Private Sub Button32_Click(sender As Object, e As EventArgs) Handles Button32.Click
        macheStichprobe()

    End Sub

    Private Sub macheStichprobe()

        Dim azListe As String = "80103 73715 64689 73448 64758 62431 79464 80873 52780 79500 79950 64799 77210 76077 78096 78849 80196 41706 61928 61928 77698 80315 80479  44124"

        For Each az As String In azListe.Split(" "c).Distinct()
            erstelleStichprobe(az)
            TextBox2.Text = az & " von " & azListe
            System.Windows.Forms.Application.DoEvents()
        Next
        End
    End Sub

    Public Sub testXLS(dateiname As String, logfile As IO.StreamWriter)
        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.
        logfile.WriteLine("xls: " & dateiname & " ")
        Try
            Using package As New ExcelPackage(New FileInfo(dateiname))

                Dim ws As ExcelWorksheet = package.Workbook.Worksheets(0)

                If ws.Dimension Is Nothing Then
                    Exit Sub
                End If

                For r As Integer = 2 To ws.Dimension.End.Row
                    TextBox2.Text = r & " von " & ws.Dimension.End.Row
                    System.Windows.Forms.Application.DoEvents()


                    Dim az As String = ws.Cells(r, 1).Text.Trim()
                    Dim jahr As String = ws.Cells(r, 2).Text.Trim()

                    ' Leere Zeilen ignorieren
                    If az = "" AndAlso jahr = "" Then
                        Continue For
                    End If

                    Dim z As New PrimeKey With {
                    .az = az,
                    .jahr = jahr
                }

                    If Not istvorhanden(z) Then

                        logfile.WriteLine("Zeile nicht in den Grunddaten vorhanden:" &
                           "AZ: " & az &
                           " Jahr: " & jahr &
                           " Excel-Zeile: " & r & dateiname)
                    End If

                Next

            End Using

        Catch ex As Exception

            MsgBox("testXLS  Fehler beim Testen von " & dateiname & vbCrLf &
               ex.Message)

        End Try

    End Sub
    Public Sub testCSV(dateiname As String, logfile As IO.StreamWriter)

        Try
            Dim xchronos As Boolean = dateiname.Contains("chronologie")
            TextBox1.Text &= Environment.NewLine & dateiname & Environment.NewLine
            logfile.WriteLine("csv: " & dateiname & " ")
            Dim zeilennummer As Integer = 0

            Using sr As New StreamReader(dateiname, System.Text.Encoding.UTF8)

                ' Überschrift überspringen
                Dim kopf As String = sr.ReadLine()
                zeilennummer += 1

                While Not sr.EndOfStream

                    Dim line As String = sr.ReadLine()
                    zeilennummer += 1

                    If String.IsNullOrWhiteSpace(line) Then
                        Continue While
                    End If
                    TextBox2.Text = zeilennummer & " von "
                    System.Windows.Forms.Application.DoEvents()
                    ' CSV in Spalten zerlegen
                    Dim spalten() As String = line.Split(";"c)

                    ' Mindestens zwei Spalten erforderlich
                    If spalten.Length < 2 Then
                        MsgBox("Ungültige CSV-Zeile " & zeilennummer &
                           " in " & dateiname & vbCrLf &
                           line)
                        Continue While
                    End If

                    Dim az As String = spalten(0).Trim()
                    Dim jahr As String = spalten(1).Trim()
                    Dim dokudateiname As String = spalten(6).Trim


                    If xchronos Then
                    Else
                        If Not File.Exists(dokudateiname) Then
                            logfile.WriteLine("Dokumentdatei nicht vorhanden: " & dokudateiname & " " & az & " " & jahr)
                        End If
                    End If



                    If az = "" AndAlso jahr = "" Then
                        Continue While
                    End If

                    Dim z As New PrimeKey With {
                    .az = az,
                    .jahr = jahr
                }

                    If Not istvorhanden(z) Then

                        logfile.WriteLine("Zeile nicht in den Grunddaten vorhanden:" &
                           " AZ: " & az &
                           " Jahr: " & jahr &
                           " CSV-Zeile: " & zeilennummer & " " & dateiname)

                    End If

                End While

            End Using

        Catch ex As Exception

            MsgBox("Fehler beim Lesen von " & dateiname & vbCrLf &
               ex.Message)

        End Try

    End Sub
    Public Class PrimeKey
        Public Property az As String
        Public Property jahr As String

        Public Function KeyString() As String
            Return az.Trim() & "|" & jahr.Trim()
        End Function
    End Class
    ' Primekey aus AZ + Jahr
    'Public Class PrimeKey

    '    Public Property az As String
    '    Public Property jahr As String

    '    Public Function KeyString() As String
    '        Return az.Trim() & "|" & jahr.Trim()
    '    End Function

    'End Class

    'Public Sub erstelleStichprobealt(az As String)

    '    Dim basis As String = "O:\UMWELT\B\Proumwelt_Migration"

    '    Dim grunddatenDatei As String =
    '        Path.Combine(basis, "grunddaten.xlsx")

    '    Dim ergebnisVerzeichnis As String =
    '        Path.Combine(basis, "stichproben")

    '    ergebnisVerzeichnis =
    '        Path.Combine(ergebnisVerzeichnis, az)

    '    Dim ergebnisDatei As String =
    '        Path.Combine(ergebnisVerzeichnis, "zusammenfassung_" & az & ".txt")

    '    ' ---------------------------------------------------------
    '    ' Primekeys aus den Grunddaten
    '    ' ---------------------------------------------------------

    '    Dim primekeys As New List(Of PrimeKey)

    '    Try

    '        If Not Directory.Exists(ergebnisVerzeichnis) Then
    '            Directory.CreateDirectory(ergebnisVerzeichnis)
    '        End If

    '        ' -----------------------------------------------------
    '        ' Ergebnisdatei öffnen
    '        ' -----------------------------------------------------

    '        Using sw As New StreamWriter(
    '            ergebnisDatei,
    '            False,
    '            System.Text.Encoding.UTF8)
    '            sw.AutoFlush = True
    '            ' =================================================
    '            ' 1. GRUNDDATEN
    '            ' =================================================

    '            sw.WriteLine("grunddaten-xlsx")

    '            primekeys = leseGrunddaten(
    '                grunddatenDatei,
    '                az,
    '                sw)

    '            ' =================================================
    '            ' 2. WEITERE TABELLEN
    '            ' =================================================

    '            schreibeTabelle(
    '                Path.Combine(basis, "antragsteller.xlsx"),
    '                "antragsteller-xlsx",
    '                primekeys,
    '                sw)

    '            schreibeTabelle(
    '                Path.Combine(basis, "beteiligte.xlsx"),
    '                "beteiligte-xlsx",
    '                primekeys,
    '                sw)

    '            schreibeTabelle(
    '                Path.Combine(basis, "kataster.xlsx"),
    '                "kataster-xlsx",
    '                primekeys,
    '                sw)

    '            schreibeTabelle(
    '                Path.Combine(basis, "lageadresse.xlsx"),
    '                "lageadresse-xlsx",
    '                primekeys,
    '                sw)



    '            schreibeTabelle(
    '                Path.Combine(basis, "wiedervorlagen.xlsx"),
    '                "wiedervorlagen-xlsx",
    '                primekeys,
    '                sw)



    '            schreibeTabelleCSV(
    '                Path.Combine(basis, "merged_ereignissedoks.csv"),
    '                "merged_ereignissedoks-csv",
    '                primekeys,
    '                sw, ergebnisDatei)

    '            schreibeTabelleCSV(
    '                Path.Combine(basis, "merged_maindoks.csv"),
    '                "merged_maindoks-csv",
    '                primekeys,
    '                sw, ergebnisDatei)


    '            schreibeTabelleCSV(
    '                Path.Combine(basis, "merged_chronologie.csv"),
    '                "merged_chronologie-csv",
    '                primekeys,
    '                sw, ergebnisDatei)
    '        End Using

    '        'MsgBox(
    '        '    "Stichprobe wurde erstellt:" &
    '        '    vbCrLf & vbCrLf &
    '        '    ergebnisDatei)
    '        Process.Start(ergebnisDatei)
    '    Catch ex As Exception

    '        MsgBox(
    '            "Fehler beim Erstellen der Stichprobe:" &
    '            vbCrLf & vbCrLf &
    '            ex.Message)

    '    End Try

    'End Sub

    'Private Function leseGrunddatenALT(
    'dateiname As String,
    'gesuchtesAz As String,
    'sw As StreamWriter) As List(Of PrimeKey)

    '    Dim primekeys As New List(Of PrimeKey)

    '    Try

    '        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.


    '        Using package As New ExcelPackage(
    '            New FileInfo(dateiname))

    '            Dim ws As ExcelWorksheet =
    '                package.Workbook.Worksheets(0)

    '            If ws.Dimension Is Nothing Then
    '                Return primekeys
    '            End If

    '            Dim letzteZeile As Integer =
    '                ws.Dimension.End.Row

    '            Dim letzteSpalte As Integer =
    '                ws.Dimension.End.Column

    '            ' -----------------------------------------------
    '            ' Spaltenüberschriften einlesen
    '            ' -----------------------------------------------

    '            Dim spaltennamen As New List(Of String)

    '            For c As Integer = 1 To letzteSpalte

    '                spaltennamen.Add(
    '                    ws.Cells(1, c).Text.Trim())

    '            Next

    '            ' -----------------------------------------------
    '            ' Daten lesen
    '            ' -----------------------------------------------

    '            For r As Integer = 2 To letzteZeile

    '                Dim az As String =
    '                    ws.Cells(r, 1).Text.Trim()

    '                If az = gesuchtesAz.Trim() Then

    '                    Dim jahr As String =
    '                        ws.Cells(r, 2).Text.Trim()

    '                    ' Primekey merken
    '                    Dim pk As New PrimeKey With {
    '                        .az = az,
    '                        .jahr = jahr
    '                    }

    '                    primekeys.Add(pk)

    '                    ' Komplette Zeile schreiben
    '                    sw.WriteLine(
    '                        excelZeileAlsString(
    '                            ws,
    '                            r,
    '                            spaltennamen))

    '                End If

    '            Next

    '        End Using

    '    Catch ex As Exception

    '        sw.WriteLine(
    '            "FEHLER beim Lesen von " &
    '            Path.GetFileName(dateiname) &
    '            ": " &
    '            ex.Message)

    '    End Try

    '    Return primekeys

    'End Function
    'Private Sub schreibeTabelleALT(
    'dateiname As String,
    'tabellenname As String,
    'primekeys As List(Of PrimeKey),
    'sw As StreamWriter)

    '    ' ---------------------------------------------------------
    '    ' Tabellenname zuerst schreiben
    '    ' ---------------------------------------------------------

    '    sw.WriteLine(Environment.NewLine & tabellenname & "======================================")

    '    Try

    '        If Not File.Exists(dateiname) Then

    '            sw.WriteLine(
    '                "DATEI NICHT GEFUNDEN: " &
    '                dateiname)

    '            Return

    '        End If

    '        ExcelPackage.License.SetNonCommercialOrganization("Kreis Offenbach") ' //This will also Set the Company Property To the organization name provided In the argument.


    '        Using package As New ExcelPackage(
    '            New FileInfo(dateiname))

    '            Dim ws As ExcelWorksheet =
    '                package.Workbook.Worksheets(0)

    '            If ws.Dimension Is Nothing Then
    '                Return
    '            End If

    '            Dim letzteZeile As Integer =
    '                ws.Dimension.End.Row

    '            Dim letzteSpalte As Integer =
    '                ws.Dimension.End.Column

    '            ' -----------------------------------------------
    '            ' Spaltennamen
    '            ' -----------------------------------------------

    '            Dim spaltennamen As New List(Of String)

    '            For c As Integer = 1 To letzteSpalte

    '                spaltennamen.Add(
    '                    ws.Cells(1, c).Text.Trim())

    '            Next

    '            ' -----------------------------------------------
    '            ' Alle Datenzeilen prüfen
    '            ' -----------------------------------------------

    '            For r As Integer = 2 To letzteZeile

    '                Dim az As String =
    '                    ws.Cells(r, 1).Text.Trim()

    '                Dim jahr As String =
    '                    ws.Cells(r, 2).Text.Trim()

    '                If az = "" Then
    '                    Continue For
    '                End If

    '                ' Primekey bilden
    '                Dim key As String =
    '                    az & "|" & jahr

    '                ' Prüfen, ob Primekey aus Grunddaten stammt
    '                If primekeyVorhanden(
    '                    primekeys,
    '                    key) Then

    '                    sw.WriteLine(
    '                        excelZeileAlsString(
    '                            ws,
    '                            r,
    '                            spaltennamen) & Environment.NewLine)

    '                End If

    '            Next

    '        End Using

    '    Catch ex As Exception

    '        sw.WriteLine(
    '            "FEHLER beim Lesen: " &
    '            ex.Message)

    '    End Try

    'End Sub

    Private Function primekeyVorhanden(
    primekeys As List(Of PrimeKey),
    key As String) As Boolean

        For Each pk As PrimeKey In primekeys

            If pk.KeyString() = key Then
                Return True
            End If

        Next

        Return False

    End Function
    Private Function excelZeileAlsString(
    ws As ExcelWorksheet,
    zeilennummer As Integer,
    spaltennamen As List(Of String)) As String

        Dim teile As New List(Of String)

        For c As Integer = 1 To spaltennamen.Count

            Dim spaltenname As String =
                spaltennamen(c - 1)

            Dim wert As String =
                ws.Cells(zeilennummer, c).Text.Trim()

            teile.Add(
                spaltenname & ":" & wert)

            If spaltenname = "relativer pfad" Then
                Debug.Print("")
            End If

        Next

        Return String.Join(";", teile)

    End Function
    Private Sub schreibeTabelleCSVALT(
    dateiname As String,
    tabellenname As String,
    primekeys As List(Of PrimeKey),
    sw As StreamWriter, ergebnisDatei As String)

        ' ---------------------------------------------------------
        ' Tabellenname zuerst schreiben
        ' ---------------------------------------------------------

        sw.WriteLine(Environment.NewLine & tabellenname & "======================================")
        Dim zielverz As String = Path.GetDirectoryName(ergebnisDatei)
        Dim kopieFile As String
        Try

            If Not File.Exists(dateiname) Then

                sw.WriteLine(
                    "DATEI NICHT GEFUNDEN: " &
                    dateiname)

                Return

            End If

            Using sr As New StreamReader(
                dateiname,
                Encoding.UTF8)

                ' -------------------------------------------------
                ' Kopfzeile lesen
                ' -------------------------------------------------

                Dim kopfzeile As String = sr.ReadLine()

                If kopfzeile Is Nothing Then
                    Return
                End If

                ' -------------------------------------------------
                ' Spaltennamen einlesen
                ' -------------------------------------------------

                Dim spaltennamen() As String =
                    kopfzeile.Split(";"c)

                ' -------------------------------------------------
                ' Datenzeilen
                ' -------------------------------------------------

                Dim zeilennummer As Integer = 1

                While Not sr.EndOfStream

                    Dim zeile As String = sr.ReadLine()

                    zeilennummer += 1

                    If String.IsNullOrWhiteSpace(zeile) Then
                        Continue While
                    End If

                    ' ---------------------------------------------
                    ' CSV-Spalten zerlegen
                    ' ---------------------------------------------

                    Dim werte() As String =
                        zeile.Split(";"c)

                    ' Mindestens AZ und Jahr erforderlich
                    If werte.Length < 2 Then
                        Continue While
                    End If

                    Dim az As String =
                        werte(0).Trim()

                    Dim jahr As String =
                        werte(1).Trim()

                    If az = "" Then
                        Continue While
                    End If

                    ' ---------------------------------------------
                    ' Primekey bilden
                    ' ---------------------------------------------

                    Dim key As String =
                        az & "|" & jahr

                    ' ---------------------------------------------
                    ' Prüfen
                    ' ---------------------------------------------

                    If primekeyVorhanden(
                        primekeys,
                        key) Then

                        Dim teile As New List(Of String)

                        For i As Integer = 0 To werte.Length - 1

                            Dim spaltenname As String

                            If i < spaltennamen.Length Then
                                spaltenname =
                                    spaltennamen(i).Trim()
                            Else
                                spaltenname =
                                    "Spalte" & (i + 1).ToString()
                            End If
                            If spaltenname = "relativer pfad" Then
                                Debug.Print("ddd")
                                kopieFile = Path.Combine(zielverz, Path.GetFileName(werte(i).Trim()))
                                File.Copy(werte(i).Trim(), kopieFile, True)
                            End If
                            teile.Add(
                                spaltenname &
                                ":" &
                                werte(i).Trim())

                        Next

                        sw.WriteLine(
                            String.Join(";", teile) & Environment.NewLine)

                    End If

                End While

            End Using

        Catch ex As Exception

            sw.WriteLine(
                "FEHLER beim Lesen: " &
                ex.Message)

        End Try

    End Sub
    Public Sub erstelleStichprobe(az As String)

        Dim basis As String =
            "O:\UMWELT\B\Proumwelt_Migration"

        Dim grunddatenDatei As String =
            Path.Combine(basis, "grunddaten.xlsx")

        Dim ergebnisVerzeichnis As String =
            Path.Combine(basis, "stichproben", az)

        Dim ergebnisDatei As String =
            Path.Combine(
                ergebnisVerzeichnis,
                "zusammenfassung_" & az & ".xlsx")

        Dim primekeys As New List(Of PrimeKey)

        Try

            If Not Directory.Exists(ergebnisVerzeichnis) Then
                Directory.CreateDirectory(ergebnisVerzeichnis)
            End If

            ExcelPackage.License.SetNonCommercialOrganization(
                "Kreis Offenbach")

            ' =========================================================
            ' NEUE ERGEBNIS-XLSX ANLEGEN
            ' =========================================================

            Using package As New ExcelPackage()

                ' =====================================================
                ' 1. GRUNDDATEN
                ' =====================================================

                primekeys = leseGrunddaten(
    grunddatenDatei,
    az,
    package,
    "grunddaten")


                ' =====================================================
                ' 2. ANTRAGSTELLER
                ' =====================================================

                schreibeTabelle(
                    Path.Combine(basis, "antragsteller.xlsx"),
                    "antragsteller",
                    primekeys,
                    package)


                ' =====================================================
                ' 3. BETEILIGTE
                ' =====================================================

                schreibeTabelle(
                    Path.Combine(basis, "beteiligte.xlsx"),
                    "beteiligte",
                    primekeys,
                    package)


                ' =====================================================
                ' 4. KATASTER
                ' =====================================================

                schreibeTabelle(
                    Path.Combine(basis, "kataster.xlsx"),
                    "kataster",
                    primekeys,
                    package)


                ' =====================================================
                ' 5. LAGEADRESSE
                ' =====================================================

                schreibeTabelle(
                    Path.Combine(basis, "lageadresse.xlsx"),
                    "lageadresse",
                    primekeys,
                    package)


                ' =====================================================
                ' 6. WIEDERVORLAGEN
                ' =====================================================

                schreibeTabelle(
                    Path.Combine(basis, "wiedervorlagen.xlsx"),
                    "wiedervorlagen",
                    primekeys,
                    package)


                ' =====================================================
                ' 7. MERGED EREIGNISSEDOKS
                ' =====================================================

                schreibeTabelleCSV(
                    Path.Combine(
                        basis,
                        "merged_ereignissedoks.csv"),
                    "merged_ereignissedoks",
                    primekeys,
                    package,
                    ergebnisVerzeichnis)


                ' =====================================================
                ' 8. MERGED MAINDOKS
                ' =====================================================

                schreibeTabelleCSV(
                    Path.Combine(
                        basis,
                        "merged_maindoks.csv"),
                    "merged_maindoks",
                    primekeys,
                    package,
                    ergebnisVerzeichnis)


                ' =====================================================
                ' 9. MERGED CHRONOLOGIE
                ' =====================================================

                schreibeTabelleCSV(
                    Path.Combine(
                        basis,
                        "merged_chronologie.csv"),
                    "merged_chronologie",
                    primekeys,
                    package,
                    ergebnisVerzeichnis)


                ' =====================================================
                ' XLSX SPEICHERN
                ' =====================================================

                package.SaveAs(
                    New FileInfo(ergebnisDatei))

            End Using


            ' =========================================================
            ' ERGEBNIS ÖFFNEN
            ' =========================================================

            'Process.Start(
            '    New ProcessStartInfo(ergebnisDatei) With {
            '        .UseShellExecute = True
            '    })


        Catch ex As Exception

            MsgBox(
                "Fehler beim Erstellen der Stichprobe:" &
                vbCrLf & vbCrLf &
                ex.ToString())

        End Try

    End Sub

    Private Sub TextBox2_TextChanged(sender As Object, e As EventArgs) Handles TextBox2.TextChanged

    End Sub

    Private Sub Button31_Click(sender As Object, e As EventArgs) Handles Button31.Click
        SqlToWktExportModule.ExportDatabaseToWktFile("Z:\SDF\geopolygon\geopolygone.wkt")
        End
    End Sub

    Private Sub Button18_Click_1(sender As Object, e As EventArgs) Handles Button18.Click
        Dim sql As String =
            "(SELECT *,'unterlager' as ebene FROM planung.beb_ueberlager_f union SELECT *,'unterlager' as ebene FROM planung.beb_unterlager_f)" &
            "ORDER BY gruppe2, gruppe, name_sort ASC;"
        Dim bplanunten As System.Data.DataTable
        bplanunten = PostGisExport.GetBebUeberlagerDataTable(sql)
        'bplanpdfhtml.makeHtml4Gemarkung("l:\fkat", "Z:\data\upload\planung-bauen\bebauungsplaene", bplanunten)
        bplanpdfhtml.makeMasterIndexHtml("Z:\data\upload\planung-bauen\bebauungsplaene")
        End
    End Sub

    Private Sub schreibeTabelle(
    dateiname As String,
    tabellenname As String,
    primekeys As List(Of PrimeKey),
    package As ExcelPackage)

        Try

            If Not File.Exists(dateiname) Then
                Return
            End If

            ' ---------------------------------------------------------
            ' Zielblatt anlegen
            ' ---------------------------------------------------------

            Dim zielWs As ExcelWorksheet =
                package.Workbook.Worksheets.Add(tabellenname)


            ' ---------------------------------------------------------
            ' Quelldatei öffnen
            ' ---------------------------------------------------------

            Using quellePackage As New ExcelPackage(
                New FileInfo(dateiname))

                Dim quelleWs As ExcelWorksheet =
                    quellePackage.Workbook.Worksheets(0)

                If quelleWs.Dimension Is Nothing Then
                    Return
                End If

                Dim letzteZeile As Integer =
                    quelleWs.Dimension.End.Row

                Dim letzteSpalte As Integer =
                    quelleWs.Dimension.End.Column


                ' -----------------------------------------------------
                ' Kopfzeile kopieren
                ' -----------------------------------------------------

                For c As Integer = 1 To letzteSpalte

                    zielWs.Cells(1, c).Value =
                        quelleWs.Cells(1, c).Value

                Next


                Dim zielZeile As Integer = 2


                ' -----------------------------------------------------
                ' Datenzeilen
                ' -----------------------------------------------------

                For r As Integer = 2 To letzteZeile

                    Dim az As String =
                        quelleWs.Cells(r, 1).Text.Trim()

                    Dim jahr As String =
                        quelleWs.Cells(r, 2).Text.Trim()


                    If az = "" Then
                        Continue For
                    End If


                    Dim key As String =
                        az & "|" & jahr


                    If primekeyVorhanden(
                        primekeys,
                        key) Then


                        ' ---------------------------------------------
                        ' komplette Zeile kopieren
                        ' ---------------------------------------------

                        For c As Integer = 1 To letzteSpalte

                            zielWs.Cells(
                                zielZeile,
                                c).Value =
                                    quelleWs.Cells(r, c).Value

                        Next


                        zielZeile += 1

                    End If

                Next

            End Using


            ' ---------------------------------------------------------
            ' Formatierung
            ' ---------------------------------------------------------
            ' ---------------------------------------------------------
            ' Formatierung
            ' ---------------------------------------------------------

            If zielWs.Dimension IsNot Nothing Then

                zielWs.Cells(
                    zielWs.Dimension.Address).AutoFitColumns()

                zielWs.View.FreezePanes(2, 1)

            End If

        Catch ex As Exception

            MsgBox(
                "Fehler beim Schreiben des Blattes '" &
                tabellenname &
                "':" &
                vbCrLf &
                ex.Message)

        End Try

    End Sub
    Private Sub schreibeTabelleCSV(
    dateiname As String,
    tabellenname As String,
    primekeys As List(Of PrimeKey),
    package As ExcelPackage,
    zielverz As String)

        Try

            If Not File.Exists(dateiname) Then
                Return
            End If


            ' ---------------------------------------------------------
            ' Zielblatt anlegen
            ' ---------------------------------------------------------

            Dim ws As ExcelWorksheet =
                package.Workbook.Worksheets.Add(tabellenname)


            Using sr As New StreamReader(
                dateiname,
                Encoding.UTF8)


                ' -----------------------------------------------------
                ' Kopfzeile
                ' -----------------------------------------------------

                Dim kopfzeile As String =
                    sr.ReadLine()

                If kopfzeile Is Nothing Then
                    Return
                End If


                Dim spaltennamen() As String =
                    kopfzeile.Split(";"c)


                ' -----------------------------------------------------
                ' Kopfzeile nach Excel schreiben
                ' -----------------------------------------------------

                For i As Integer = 0 To spaltennamen.Length - 1

                    ws.Cells(1, i + 1).Value =
                        spaltennamen(i).Trim()

                Next


                Dim zielZeile As Integer = 2


                ' -----------------------------------------------------
                ' Daten
                ' -----------------------------------------------------

                While Not sr.EndOfStream

                    Dim zeile As String =
                        sr.ReadLine()

                    If String.IsNullOrWhiteSpace(zeile) Then
                        Continue While
                    End If


                    Dim werte() As String =
                        zeile.Split(";"c)


                    If werte.Length < 2 Then
                        Continue While
                    End If


                    ' -------------------------------------------------
                    ' AZ und Jahr
                    ' -------------------------------------------------

                    Dim az As String =
                        werte(0).Trim()

                    Dim jahr As String =
                        werte(1).Trim()


                    If az = "" Then
                        Continue While
                    End If


                    Dim key As String =
                        az & "|" & jahr


                    ' -------------------------------------------------
                    ' Nur passende Primekeys
                    ' -------------------------------------------------

                    If Not primekeyVorhanden(
                        primekeys,
                        key) Then

                        Continue While

                    End If


                    ' -------------------------------------------------
                    ' Zeile nach Excel schreiben
                    ' -------------------------------------------------

                    For i As Integer = 0 To werte.Length - 1

                        Dim wert As String =
                            werte(i).Trim()


                        ' ---------------------------------------------
                        ' relativer Pfad
                        ' ---------------------------------------------

                        If i < spaltennamen.Length AndAlso
                           spaltennamen(i).Trim().ToLower() =
                           "relativer pfad" Then

                            Try

                                If File.Exists(wert) Then

                                    Dim kopieFile As String =
                                        Path.Combine(
                                            zielverz,
                                            Path.GetFileName(wert))

                                    If Not File.Exists(kopieFile) Then File.Copy(
                                        wert,
                                        kopieFile,
                                        True)

                                End If

                            Catch ex As Exception

                                Debug.Print(
                                    "Dateikopie fehlgeschlagen: " &
                                    wert &
                                    " - " &
                                    ex.Message)

                            End Try

                        End If


                        ' ---------------------------------------------
                        ' Wert nach Excel
                        ' ---------------------------------------------

                        ws.Cells(
                            zielZeile,
                            i + 1).Value = wert

                    Next


                    zielZeile += 1

                End While

            End Using


            ' ---------------------------------------------------------
            ' Formatierung
            ' ---------------------------------------------------------

            If ws.Dimension IsNot Nothing Then

                ws.Cells(
                ws.Dimension.Address
            ).AutoFitColumns()

                ws.View.FreezePanes(2, 1)

            End If


        Catch ex As Exception

            MsgBox(
                "Fehler beim Schreiben des CSV-Blattes '" &
                tabellenname &
                "':" &
                vbCrLf &
                ex.Message)

        End Try

    End Sub
    Private Function leseGrunddaten(
    dateiname As String,
    gesuchtesAz As String,
    ergebnisPackage As ExcelPackage,
    tabellenname As String) As List(Of PrimeKey)

        Dim primekeys As New List(Of PrimeKey)

        Try

            ExcelPackage.License.SetNonCommercialOrganization(
                "Kreis Offenbach")


            ' =========================================================
            ' ZIELBLATT ANLEGEN
            ' =========================================================

            Dim zielWs As ExcelWorksheet =
                ergebnisPackage.Workbook.Worksheets.Add(tabellenname)


            ' =========================================================
            ' QUELLDATEI ÖFFNEN
            ' =========================================================

            Using package As New ExcelPackage(
                New FileInfo(dateiname))

                Dim ws As ExcelWorksheet =
                    package.Workbook.Worksheets(0)


                If ws.Dimension Is Nothing Then
                    Return primekeys
                End If


                Dim letzteZeile As Integer =
                    ws.Dimension.End.Row

                Dim letzteSpalte As Integer =
                    ws.Dimension.End.Column


                ' =====================================================
                ' SPALTENÜBERSCHRIFTEN KOPIEREN
                ' =====================================================

                For c As Integer = 1 To letzteSpalte

                    zielWs.Cells(1, c).Value =
                        ws.Cells(1, c).Value

                Next


                Dim zielZeile As Integer = 2


                ' =====================================================
                ' DATEN LESEN
                ' =====================================================

                For r As Integer = 2 To letzteZeile

                    Dim az As String =
                        ws.Cells(r, 1).Text.Trim()


                    ' -------------------------------------------------
                    ' Nur das gesuchte AZ
                    ' -------------------------------------------------

                    If az = gesuchtesAz.Trim() Then

                        Dim jahr As String =
                            ws.Cells(r, 2).Text.Trim()


                        ' -------------------------------------------------
                        ' Primekey merken
                        ' -------------------------------------------------

                        Dim pk As New PrimeKey With {
                            .az = az,
                            .jahr = jahr
                        }

                        primekeys.Add(pk)


                        ' -------------------------------------------------
                        ' Komplette Zeile ins Ergebnisblatt kopieren
                        ' -------------------------------------------------

                        For c As Integer = 1 To letzteSpalte

                            zielWs.Cells(
                                zielZeile,
                                c).Value =
                                    ws.Cells(r, c).Value

                        Next


                        zielZeile += 1

                    End If

                Next

            End Using


            ' =========================================================
            ' FORMATIERUNG
            ' =========================================================

            If zielWs.Dimension IsNot Nothing Then

                zielWs.Cells(
                    zielWs.Dimension.Address).AutoFitColumns()

                zielWs.View.FreezePanes(2, 1)

            End If


        Catch ex As Exception

            MsgBox(
                "Fehler beim Lesen von " &
                Path.GetFileName(dateiname) &
                ":" &
                vbCrLf &
                ex.Message)

        End Try


        Return primekeys

    End Function
End Class
