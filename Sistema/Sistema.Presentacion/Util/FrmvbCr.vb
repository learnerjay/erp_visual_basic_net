Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports Aspose.Cells
Public Class FrmvbCr
    Private Sub btnJustifyText_Click(sender As Object, e As EventArgs) Handles btnJustifyText.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnJustifyText_Click(sender={0},e={1})", sender, e))
        MyRichTextControl.Text = JustifyText(MyRichTextControl.Text)
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnJustifyText_Click(sender={0},e={1})", sender, e))
    End Sub


    Private Function ParseList(ByRef Text As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ParseList(Text={0})", Text))
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty
        Dim text3 As String = String.Empty
        Dim text4 As String = String.Empty
        Dim text5 As String = String.Empty
        matches = Regex.Matches(Text, "<li>(.*?)</li>", RegexOptions.IgnoreCase)
		System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): matches → {1}", Text, matches))
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text4 = Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): text4 → {1}", Text, text4))
                    text2 &= text4
                    text2 = text2.Replace("<li>", vbCrLf & " -")
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): text2 → {1}", Text, text2))
                    text2 = text2.Replace("<ul>", "")
                    'Text = Replace(Text, Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString(), vbCrLf & "-" & text4)
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): matches2 → {1}", Text, matches2))
                    If matches2.Count > 0 Then
                        text3 = ParseList(matches2(0).Value.ToString())
						System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): text3 → {1}", Text, text3))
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
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList(Text={0}): text5 → {1}", Text, text5))
                    'Text = Replace(Text, item.Value, item.Value.Replace("<li>", vbCrLf & "   -"))
                End If
            Next
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ParseList(Text={0})", Text))
        Return text2
    End Function


    Private Function ParseList3(Text As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ParseList3(Text={0})", Text))
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty

        matches = Regex.Matches(Text, "<li>(.*?)</li>", RegexOptions.IgnoreCase)
		System.Diagnostics.Trace.WriteLine(String.Format("ParseList3(Text={0}): matches → {1}", Text, matches))
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text2 &= Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
                    text2 = text2.Replace("<li>", vbCrLf & "-")
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList3(Text={0}): text2 → {1}", Text, text2))
                    text2 = text2.Replace("<ul>", "")
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList3(Text={0}): matches2 → {1}", Text, matches2))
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
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ParseList3(Text={0})", Text))
        Return text2
    End Function

    Private Function ParseList2(ByRef Text As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ParseList2(Text={0})", Text))
        Dim matches, matches2 As MatchCollection
        Dim text2 As String = String.Empty

        matches = Regex.Matches(Text, "<ul>(.*?)</ul>", RegexOptions.IgnoreCase)
		System.Diagnostics.Trace.WriteLine(String.Format("ParseList2(Text={0}): matches → {1}", Text, matches))
        If matches.Count > 0 Then
            For Each item As Match In matches
                If item.Value.Contains("<ul>") Then
                    text2 &= Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString()
                    text2 = text2.Replace("<li>", vbCrLf & "-")
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList2(Text={0}): text2 → {1}", Text, text2))
                    text2 = text2.Replace("<ul>", "")
                    Replace(Text, Regex.Matches(item.Value.ToString(), "<li>(.*?)<ul>", RegexOptions.IgnoreCase)(0).Value.ToString(), text2)
                    matches2 = Regex.Matches(item.Value.ToString(), "<ul>(.*?)</li>", RegexOptions.IgnoreCase)
					System.Diagnostics.Trace.WriteLine(String.Format("ParseList2(Text={0}): matches2 → {1}", Text, matches2))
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
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ParseList2(Text={0})", Text))
        Return Text
    End Function



    Private Function JustifyText(ByVal Text As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering JustifyText(Text={0})", Text))
        Dim s As String = Text
        s = Replace(s, "\'", "'")
        Dim lines As String() = Split(s, vbCrLf)
		System.Diagnostics.Trace.WriteLine(String.Format("JustifyText(Text={0}): lines → {1}", Text, lines))
        Dim n As Integer = 0
        Dim pref As String = ""
		System.Diagnostics.Trace.WriteLine(String.Format("JustifyText(Text={0}): pref → {1}", Text, pref))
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
					System.Diagnostics.Trace.WriteLine(String.Format("JustifyText(Text={0}): olen → {1}", Text, olen))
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
		System.Diagnostics.Trace.WriteLine(String.Format("JustifyText(Text={0}): b → {1}", Text, b))
        's = System.Text.Encoding.GetEncoding("iso-850").GetString(b)
        If s.StartsWith("(") Then
            s = vbCrLf & s
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting JustifyText(Text={0})", Text))
        Return s
    End Function

    Private Sub btnLimpiar_Click(sender As Object, e As EventArgs) Handles btnLimpiar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnLimpiar_Click(sender={0},e={1})", sender, e))
        'MyRichTextControl.Text = String.Empty
        RichResultTextBox.Text = String.Empty
		System.Diagnostics.Trace.WriteLine(String.Format("btnLimpiar_Click(sender={0},e={1}): RichResultTextBox.Text → {2}", sender, e, RichResultTextBox.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnLimpiar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub btnRetrieveLists_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnRetrieveLists_Click(sender={0},e={1})", sender, e))
        If MyRichTextControl.Text <> String.Empty Then
            RichResultTextBox.Text = ParseList(MyRichTextControl.Text)
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnRetrieveLists_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub btnRetrieveLists2_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists2.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnRetrieveLists2_Click(sender={0},e={1})", sender, e))
        If MyRichTextControl.Text <> String.Empty Then
            ParseList2(MyRichTextControl.Text)
            RichResultTextBox.Text = MyRichTextControl.Text
			System.Diagnostics.Trace.WriteLine(String.Format("btnRetrieveLists2_Click(sender={0},e={1}): RichResultTextBox.Text → {2}", sender, e, RichResultTextBox.Text))
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnRetrieveLists2_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub btnRetrieveLists3_Click(sender As Object, e As EventArgs) Handles btnRetrieveLists3.Click
	System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering btnRetrieveLists3_Click(sender={0},e={1})", sender, e))

        Dim sb As StringBuilder
        Dim matches1 As MatchCollection
        Dim cont As String = MyRichTextControl.Text
        cont = Replace(cont, vbLf, "")
		System.Diagnostics.Trace.WriteLine(String.Format("btnRetrieveLists3_Click(sender={0},e={1}): cont → {2}", sender, e, cont))
        cont = Replace(cont, vbTab, "")
        matches1 = Regex.Matches(cont, "<ul>(.*?)</ul>", RegexOptions.IgnoreCase)
		System.Diagnostics.Trace.WriteLine(String.Format("btnRetrieveLists3_Click(sender={0},e={1}): matches1 → {2}", sender, e, matches1))
        For Each item As Match In matches1
            If Not String.IsNullOrEmpty(ParseList(item.Value.ToString())) Then
                cont = Replace(cont, item.Value.ToString(), ParseList(item.Value.ToString()))
            End If
        Next
        If cont <> String.Empty Then
            RichResultTextBox.Text = cont 'ParseList3(MyRichTextControl.Text)
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting btnRetrieveLists3_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Button1_Click(sender={0},e={1})", sender, e))
        ExportListAspose()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Button1_Click(sender={0},e={1})", sender, e))
    End Sub


    Private Sub ExportListAspose()
		System.Diagnostics.Trace.WriteLine(">>> Entering ExportListAspose()")
        'Create empty workbook.
        Dim workbook As Workbook = New Workbook()
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): workbook → {0}", workbook))
        workbook.Settings.LanguageCode = DefaultEditLanguage.Auto
        workbook.Settings.CultureInfo = New CultureInfo("de-DE")
        workbook.FileFormat = FileFormatType.Csv
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): workbook.FileFormat → {0}", workbook.FileFormat))
        'workbook.
        Dim Worksheet As Worksheet = workbook.Worksheets(0)
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): Worksheet → {0}", Worksheet))
        Dim list As List(Of String) = New List(Of String)
        ' Workbook workbook = New Workbook();
        Dim path As String = System.Environment.GetFolderPath(System.Environment.SpecialFolder.Personal) & "\"
        'Put some value in cell C4
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): path → {0}", path))

        Dim cell As Cell = Worksheet.Cells("A1")
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): cell → {0}", cell))
        cell.PutValue("This is XLSX format generated by Aspose.Cells API.")
        'cell.PutValue("",)
        'THis way you can create range on runtime
        Dim rn As Range = Worksheet.Cells.CreateRange("A2:D" + list.Count.ToString())
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): rn → {0}", rn))

        For index = 1 To 10

        Next
        ''Iterate all the cells in your range, print their names And values
        'Dim e As IEnumerator = rn.GetEnumerator()
		System.Diagnostics.Trace.WriteLine(String.Format("ExportListAspose(): e → {0}", e))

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
		System.Diagnostics.Trace.WriteLine("<<< Exiting ExportListAspose()")
    End Sub
End Class