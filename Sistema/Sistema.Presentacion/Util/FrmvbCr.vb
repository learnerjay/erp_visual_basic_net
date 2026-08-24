Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports Aspose.Cells
Imports Microsoft.Extensions.Logging
Public Class FrmvbCr
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private Sub btnJustifyText_Click(sender As Object, e As EventArgs) Handles btnJustifyText.Click
		_logger.LogDebug(">>> Entering btnJustifyText_Click(sender={Sender},e={E})", sender, e)
        MyRichTextControl.Text = JustifyText(MyRichTextControl.Text)
		_logger.LogDebug("<<< Exiting btnJustifyText_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Private Function ParseList(ByRef Text As String) As String
		_logger.LogDebug(">>> Entering ParseList(Text={Text})", Text)
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty
        Dim text3 As String = String.Empty
        Dim text4 As String = String.Empty
        Dim text5 As String = String.Empty
        matches = Regex.Matches(Text, "<li>(.*?)</li>", RegexOptions.IgnoreCase)
		_logger.LogDebug("ParseList(Text={Text}): matches → {Matches}", Text, matches)
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text4 = Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
					_logger.LogDebug("ParseList(Text={Text}): text4 → {Text4}", Text, text4)
                    text2 &= text4
                    text2 = text2.Replace("<li>", vbCrLf & " -")
					_logger.LogDebug("ParseList(Text={Text}): text2 → {Text2}", Text, text2)
                    text2 = text2.Replace("<ul>", "")
                    'Text = Replace(Text, Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString(), vbCrLf & "-" & text4)
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					_logger.LogDebug("ParseList(Text={Text}): matches2 → {Matches2}", Text, matches2)
                    If matches2.Count > 0 Then
                        text3 = ParseList(matches2(0).Value.ToString())
						_logger.LogDebug("ParseList(Text={Text}): text3 → {Text3}", Text, text3)
                        text2 &= " " & text3
                        text2 = text2.Replace("<ul>", "")
                        text2 = text2.Replace("<li>", "   -")
                        text2 = text2.Replace("</li>", "")
                        text3 = text3.Replace("</li>", "")
                        ' Text = Replace(Text, matches2(0).Value, "   -" & text3)
                    End If
                ElseIf item.Value.Contains("</ul>") Then
                    text2 = text2.Replace("</li>", "")
                    text2 = text2.Replace("</li>", "")
                    text2 = text2.Replace("<ul>", vbCrLf & "   -")
                Else
                    text2 &= " " & item.Value.Replace("<li>", vbCrLf & "   -")
                    text2 = text2.Replace("</li>", "")
                    text5 = text5.Replace("</li>", "")
					_logger.LogDebug("ParseList(Text={Text}): text5 → {Text5}", Text, text5)
                    'Text = Replace(Text, item.Value, item.Value.Replace("<li>", vbCrLf & "   -"))
                End If
            Next
        End If
		_logger.LogDebug("<<< Exiting ParseList(Text={Text})", Text)
        Return text2
    End Function


    Private Function ParseList3(Text As String) As String
		_logger.LogDebug(">>> Entering ParseList3(Text={Text})", Text)
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty

        matches = Regex.Matches(Text, "<li>(.*?)</li>", RegexOptions.IgnoreCase)
		_logger.LogDebug("ParseList3(Text={Text}): matches → {Matches}", Text, matches)
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text2 &= Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
                    text2 = text2.Replace("<li>", vbCrLf & "-")
					_logger.LogDebug("ParseList3(Text={Text}): text2 → {Text2}", Text, text2)
                    text2 = text2.Replace("<ul>", "")
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					_logger.LogDebug("ParseList3(Text={Text}): matches2 → {Matches2}", Text, matches2)
                    If matches2.Count > 0 Then
                        text2 &= " " & ParseList(matches2(0).Value.ToString())
                        text2 = text2.Replace("<ul>", "")
                        text2 = text2.Replace("<li>", "   -")
                        text2 = text2.Replace("</li>", "")
                    End If
                Else
                    text2 &= " " & item.Value.Replace("<li>", vbCrLf & "   -")
                    text2 = text2.Replace("</li>", "")
                End If
            Next
        End If
		_logger.LogDebug("<<< Exiting ParseList3(Text={Text})", Text)
        Return text2
    End Function

    Private Function ParseList2(ByRef Text As String) As String
		_logger.LogDebug(">>> Entering ParseList2(Text={Text})", Text)
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty

        matches = Regex.Matches(Text, "<ul>(.*?)</ul>", RegexOptions.IgnoreCase)
		_logger.LogDebug("ParseList2(Text={Text}): matches → {Matches}", Text, matches)
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text2 &= Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
                    text2 = text2.Replace("<li>", vbCrLf & "-")
					_logger.LogDebug("ParseList2(Text={Text}): text2 → {Text2}", Text, text2)
                    text2 = text2.Replace("<ul>", "")
                    Replace(Text, Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString(), text2)
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					_logger.LogDebug("ParseList2(Text={Text}): matches2 → {Matches2}", Text, matches2)
                    If matches2.Count > 0 Then
                        text2 &= " " & ParseList(matches2(0).Value.ToString())
                        text2 = text2.Replace("<ul>", "")
                        text2 = text2.Replace("<li>", "   -")
                        text2 = text2.Replace("</li>", "")
                        Replace(Text, matches2(0).Value, text2)
                    End If
                Else
                    text2 &= " " & item.Value.Replace("<li>", vbCrLf & "   -")
                    text2 = text2.Replace("</li>", "")
                    Replace(Text, item.Value, text2)
                End If
            Next
        End If
		_logger.LogDebug("<<< Exiting ParseList2(Text={Text})", Text)
        Return Text
    End Function



    Private Function JustifyText(ByVal Text As String) As String
		_logger.LogDebug(">>> Entering JustifyText(Text={Text})", Text)
        Dim s As String = Text
        s = Replace(s, "\'", "'")
        Dim lines As String() = Split(s, vbCrLf)
		_logger.LogDebug("JustifyText(Text={Text}): lines → {Lines}", Text, lines)
        Dim n As Integer = 0
        Dim pref As String = ""
		_logger.LogDebug("JustifyText(Text={Text}): pref → {Pref}", Text, pref)
        For i As Integer = 0 To lines.GetUpperBound(0)
            s = Trim(lines(i))
            If lines(i).StartsWith(" ") AndAlso s.StartsWith("* ") Then
                's = lines(i)
                pref = lines(i).Substring(0, lines(i).IndexOf("*"))
            Else
                pref = ""
            End If
            If s <> "" Then s = Replace(s, "  ", " ")
            If s <> "" Then
                Dim olen As Integer
                Do
                    olen = s.Length
					_logger.LogDebug("JustifyText(Text={Text}): olen → {Olen}", Text, olen)
                    s = Replace(s, "  ", " ")
                Loop While s.Length < olen
                s = Replace(s, vbTab, "  ")
            End If
            If pref <> "" Then lines(n) = pref & s Else lines(n) = s

            If lines(i) = "" AndAlso (n = 0 OrElse lines(n - 1) = "") Then
            Else
                n += 1
            End If
        Next
        If n = 0 Then Return ""
        ReDim Preserve lines(n - 1)
        s = Join(lines, vbCr)
        's = Replace(s, vbLf, "") & ""
        s = Replace(s, vbCr + vbCr, vbLf)
        s = Replace(s, vbCr, " ")
        s = Replace(s, vbLf, vbCrLf + vbCrLf)
        s = Replace(s, vbLf + " ", vbLf)
        's = Replace(s, "  ", " ")
        s = Trim(s)
        's = DoTextAction("TextReplaceQuotes", s)
        If s Is Nothing Then s = ""
        'Dim b As Byte() = System.Text.Encoding.Unicode.GetBytes(s)
		_logger.LogDebug("JustifyText(Text={Text}): b → {B}", Text, b)
        's = System.Text.Encoding.GetEncoding("iso-850").GetString(b)
        If s.StartsWith("(") Then
            s = vbCrLf & s
        End If
		_logger.LogDebug("<<< Exiting JustifyText(Text={Text})", Text)
        Return s
    End Function

    Private Sub btnLimpiar_Click(sender As Object, e As EventArgs) Handles btnLimpiar.Click
		_logger.LogDebug(">>> Entering btnLimpiar_Click(sender={Sender},e={E})", sender, e)
        'MyRichTextControl.Text = String.Empty
        RichResultTextBox.Text = String.Empty
		_logger.LogDebug("btnLimpiar_Click(sender={Sender},e={E}): RichResultTextBox.Text → {Arg2}", sender, e, RichResultTextBox.Text)
		_logger.LogDebug("<<< Exiting btnLimpiar_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub btnRetrieveLists_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists.Click
		_logger.LogDebug(">>> Entering btnRetrieveLists_Click(sender={Sender},e={E})", sender, e)
        If MyRichTextControl.Text <> String.Empty Then
            RichResultTextBox.Text = ParseList(MyRichTextControl.Text)
        End If
		_logger.LogDebug("<<< Exiting btnRetrieveLists_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub btnRetrieveLists2_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists2.Click
		_logger.LogDebug(">>> Entering btnRetrieveLists2_Click(sender={Sender},e={E})", sender, e)
        If MyRichTextControl.Text <> String.Empty Then
            ParseList2(MyRichTextControl.Text)
            RichResultTextBox.Text = MyRichTextControl.Text
			_logger.LogDebug("btnRetrieveLists2_Click(sender={Sender},e={E}): RichResultTextBox.Text → {Arg2}", sender, e, RichResultTextBox.Text)
        End If
		_logger.LogDebug("<<< Exiting btnRetrieveLists2_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub btnRetrieveLists3_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists3.Click
	_logger.LogDebug(">>> Entering btnRetrieveLists3_Click(sender={Sender},e={E})", sender, e)

        Dim sb As StringBuilder
        Dim matches1 As MatchCollection
        Dim cont As String = MyRichTextControl.Text
        cont = Replace(cont, vbLf, "")
		_logger.LogDebug("btnRetrieveLists3_Click(sender={Sender},e={E}): cont → {Cont}", sender, e, cont)
        cont = Replace(cont, vbTab, "")
        matches1 = Regex.Matches(cont, "<ul>(.*?)</ul>", RegexOptions.IgnoreCase)
		_logger.LogDebug("btnRetrieveLists3_Click(sender={Sender},e={E}): matches1 → {Matches1}", sender, e, matches1)
        For Each item As Match In matches1
            If Not String.IsNullOrEmpty(ParseList(item.Value.ToString())) Then
                cont = Replace(cont, item.Value.ToString(), ParseList(item.Value.ToString()))
            End If
        Next
        If cont <> String.Empty Then
            RichResultTextBox.Text = cont 'ParseList3(MyRichTextControl.Text)
        End If
		_logger.LogDebug("<<< Exiting btnRetrieveLists3_Click(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		_logger.LogDebug(">>> Entering Button1_Click(sender={Sender},e={E})", sender, e)
        ExportListAspose()
		_logger.LogDebug("<<< Exiting Button1_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Private Sub ExportListAspose()
		_logger.LogDebug(">>> Entering ExportListAspose()")
        'Create empty workbook.
        Dim workbook As Workbook = New Workbook()
		_logger.LogDebug("ExportListAspose(): workbook → {Workbook}", workbook)
        workbook.Settings.LanguageCode = DefaultEditLanguage.Auto
        workbook.Settings.CultureInfo = New CultureInfo("de-DE")
        workbook.FileFormat = FileFormatType.Csv
		_logger.LogDebug("ExportListAspose(): workbook.FileFormat → {Arg0}", workbook.FileFormat)
        'workbook.
        Dim Worksheet As Worksheet = workbook.Worksheets(0)
		_logger.LogDebug("ExportListAspose(): Worksheet → {Worksheet}", Worksheet)
        Dim list As List(Of String) = New List(Of String)
        ' Workbook workbook = New Workbook();
        Dim path As String = System.Environment.GetFolderPath(System.Environment.SpecialFolder.Personal) & "\"
        'Put some value in cell C4
		_logger.LogDebug("ExportListAspose(): path → {Path}", path)

        Dim cell As Cell = Worksheet.Cells("A1")
		_logger.LogDebug("ExportListAspose(): cell → {Cell}", cell)
        cell.PutValue("This is XLSX format generated by Aspose.Cells API.")
        'cell.PutValue("",)
        'THis way you can create range on runtime
        Dim rn As Range = Worksheet.Cells.CreateRange("A2:D" + list.Count.ToString())
		_logger.LogDebug("ExportListAspose(): rn → {Rn}", rn)

        For index = 1 To 10

        Next
        ''Iterate all the cells in your range, print their names And values
        'Dim e As IEnumerator = rn.GetEnumerator()
		_logger.LogDebug("ExportListAspose(): e → {E}", e)

        'While e.MoveNext()
        '    Dim c As Cell = e.Current
        'End While

        'While (e.MoveNext())
        '{
        ' cell c = (cell)e.Current;
        ' Console.WriteLine(c.Name + ": " + c.StringValue);

        'Set value to 0
        'c.PutValue(0);
        '
        'Process.Start(path + "JETReport.csv")
        Dim fileWriter As New System.IO.StreamWriter("", True)
        fileWriter.WriteLine("")
        fileWriter.Close()
        'FileStream fs = File.Open(path + "book1_out.xls", FileMode.Open, FileAccess.ReadWrite);
        ' Save file And send to client browser using selected format
        ' workbook.Save(path & "book1_out.xlsx", SaveFormat.Csv)
        'FileSystem.WriteAllText()
        'workbook.Save(HttpContext.Current.Response, "outputSaveToXLSX.xlsx", ContentDisposition.Attachment, New OoxmlSaveOptions(SaveFormat.Xlsx))
		_logger.LogDebug("<<< Exiting ExportListAspose()")
    End Sub
End Class