Imports System.IO
Imports System.Text
Imports System.Web
Imports Microsoft.Extensions.Logging

Public Class FrmCSV
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance


    Public Class ItemChart
        Public Property arg As Integer
        Public Property val As Integer
    End Class
    Private Sub LoadCSV(ByVal ficheroCSV As String, ByVal separador As Char, ByVal primeraLineaTitulo As Boolean, ByVal separadorCampos As String)
	_logger.LogDebug(">>> Entering LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos})", ficheroCSV, separador, primeraLineaTitulo, separadorCampos)

        Dim dbTabla As DataTable
        Dim tablaDatos As New DataTable
        ' dbTabla.Rows.Clear()
        Dim inicioFila As Integer = 0
        Dim lineas As String()
        Dim valor As String
        Dim etiquetaTitulos As String()
        Dim primelaLinea As String
        Dim dataGridS As DataRow
        Dim objPopulationList As New List(Of ItemChart)()
        Dim obj1 As ItemChart

        File.WriteAllText(Path.GetTempPath + "doc1", MyRichTextControl.Text.Replace("\n", "\r\n"))
        lineas = File.ReadAllLines(Path.GetTempPath + "doc1")
		_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): lineas → {Lineas}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, lineas)
        If lineas.Length > 0 Then
            'Si la primea línea contiene el título  
            Dim etiquetaTitulosFinal As String()
            If primeraLineaTitulo Then
                primelaLinea = lineas(0)
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): primelaLinea → {PrimelaLinea}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, primelaLinea)
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): etiquetaTitulos → {EtiquetaTitulos}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, etiquetaTitulos)
                etiquetaTitulos = primelaLinea.Split(separador)
                Dim lista As New List(Of String)
                For Each campoActual As String In etiquetaTitulos
                    valor = campoActual
					_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): valor → {Valor}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, valor)
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    tablaDatos.Columns.Add(New DataColumn(valor))
                    lista.Add(valor)
                Next
                etiquetaTitulosFinal = lista.ToArray()
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): etiquetaTitulosFinal → {EtiquetaTitulosFinal}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, etiquetaTitulosFinal)
            Else
                primelaLinea = lineas(0)
                etiquetaTitulos = primelaLinea.Split(separador)
                Dim numero As Integer = 0
                Dim lista As New List(Of String)
                For Each campoActual As String In etiquetaTitulos
                    valor = "C" + Convert.ToString(numero)
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    tablaDatos.Columns.Add(New DataColumn(valor))
                    lista.Add(valor)
                    numero += 1
                Next
                etiquetaTitulosFinal = lista.ToArray()
            End If

            'Resto de filas de datos
            If primeraLineaTitulo Then
                inicioFila = 1
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): inicioFila → {InicioFila}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, inicioFila)
            End If
            Dim Index As Integer = 0
            Dim columnIndex As Integer
            Dim filasDatos As String()

            For Index = inicioFila To lineas.Length
                If Index < lineas.Length Then
                    filasDatos = lineas(Index).Split(separador)
					_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): filasDatos → {FilasDatos}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, filasDatos)
                End If

                dataGridS = tablaDatos.NewRow()
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): dataGridS → {DataGridS}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, dataGridS)
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): columnIndex → {ColumnIndex}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, columnIndex)
                columnIndex = 0
                For Each campoActual As String In etiquetaTitulosFinal
                    valor = filasDatos(columnIndex)
                    columnIndex += 1
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    dataGridS(campoActual) = valor
                Next
                obj1 = New ItemChart()
				_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): obj1 → {Obj1}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, obj1)
                obj1.arg = dataGridS(0)
                obj1.val = dataGridS(1)
                objPopulationList.Add(obj1)
                'tablaDatos.Rows.Add(dataGridS)
            Next
        End If
        'If (tablaDatos.Rows.Count > 0) Then
        '    'dbTabla.DataSource = tablaDatos
        'End If
        Dim objJSSerializer As New System.Web.Script.Serialization.JavaScriptSerializer()
        Dim strJSON As String
        Dim DataGlobal As String
        'Serialization .NET Object to JSON
        strJSON = objJSSerializer.Serialize(objPopulationList)
		_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): strJSON → {StrJSON}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, strJSON)
		_logger.LogDebug("LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): DataGlobal → {DataGlobal}", ficheroCSV, separador, primeraLineaTitulo, separadorCampos, DataGlobal)
        DataGlobal = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(strJSON))
        myRichTextBoxResult.Text = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(DataGlobal))
		_logger.LogDebug("<<< Exiting LoadCSV(ficheroCSV={FicheroCSV},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos})", ficheroCSV, separador, primeraLineaTitulo, separadorCampos)
    End Sub

    Private Sub ReadCSVContent(ByVal Richtext As String, ByVal separador As Char, ByVal primeraLineaTitulo As Boolean, ByVal separadorCampos As String)
	_logger.LogDebug(">>> Entering ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos})", Richtext, separador, primeraLineaTitulo, separadorCampos)

        Dim tablaDatos As New DataTable
        Dim inicioFila As Integer = 0
        Dim lineas As String()
        Dim valor As String
        Dim etiquetaTitulos As String()
        Dim primelaLinea As String
        Dim dataGridS As DataRow
        Dim objPopulationList As New List(Of ItemChart)()
        Dim obj1 As ItemChart
        File.WriteAllText(Path.GetTempPath + "doc1", Richtext)
        lineas = File.ReadAllLines(Path.GetTempPath + "doc1")
		_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): lineas → {Lineas}", Richtext, separador, primeraLineaTitulo, separadorCampos, lineas)
        If lineas.Length > 0 Then
            'Si la primea línea contiene el título  
            Dim etiquetaTitulosFinal As String()
            If primeraLineaTitulo Then
                primelaLinea = lineas(0)
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): primelaLinea → {PrimelaLinea}", Richtext, separador, primeraLineaTitulo, separadorCampos, primelaLinea)
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): etiquetaTitulos → {EtiquetaTitulos}", Richtext, separador, primeraLineaTitulo, separadorCampos, etiquetaTitulos)
                etiquetaTitulos = primelaLinea.Split(separador)
                Dim lista As New List(Of String)
                For Each campoActual As String In etiquetaTitulos
                    valor = campoActual
					_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): valor → {Valor}", Richtext, separador, primeraLineaTitulo, separadorCampos, valor)
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    tablaDatos.Columns.Add(New DataColumn(valor))
                    lista.Add(valor)
                Next
                etiquetaTitulosFinal = lista.ToArray()
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): etiquetaTitulosFinal → {EtiquetaTitulosFinal}", Richtext, separador, primeraLineaTitulo, separadorCampos, etiquetaTitulosFinal)
            Else
                primelaLinea = lineas(0)
                etiquetaTitulos = primelaLinea.Split(separador)
                Dim numero As Integer = 0
                Dim lista As New List(Of String)
                For Each campoActual As String In etiquetaTitulos
                    valor = "C" + Convert.ToString(numero)
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    tablaDatos.Columns.Add(New DataColumn(valor))
                    lista.Add(valor)
                    numero += 1
                Next
                etiquetaTitulosFinal = lista.ToArray()
            End If

            'Resto de filas de datos
            If primeraLineaTitulo Then
                inicioFila = 1
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): inicioFila → {InicioFila}", Richtext, separador, primeraLineaTitulo, separadorCampos, inicioFila)
            End If
            Dim Index As Integer = 0
            Dim columnIndex As Integer
            Dim filasDatos As String()

            For Index = inicioFila To lineas.Length
                If Index < lineas.Length Then
                    filasDatos = lineas(Index).Split(separador)
					_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): filasDatos → {FilasDatos}", Richtext, separador, primeraLineaTitulo, separadorCampos, filasDatos)
                End If

                dataGridS = tablaDatos.NewRow()
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): dataGridS → {DataGridS}", Richtext, separador, primeraLineaTitulo, separadorCampos, dataGridS)
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): columnIndex → {ColumnIndex}", Richtext, separador, primeraLineaTitulo, separadorCampos, columnIndex)
                columnIndex = 0
                For Each campoActual As String In etiquetaTitulosFinal
                    valor = filasDatos(columnIndex)
                    columnIndex += 1
                    'Quitamos el posible carácter de inicio y fin de valor
                    If separadorCampos <> "" Then
                        valor = valor.TrimEnd(Convert.ToChar(separadorCampos))
                        valor = valor.TrimStart(Convert.ToChar(separadorCampos))
                    End If
                    dataGridS(campoActual) = valor
                Next

                obj1 = New ItemChart With {
                    .arg = dataGridS(0),
                    .val = dataGridS(1)
                }
				_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): obj1 → {Obj1}", Richtext, separador, primeraLineaTitulo, separadorCampos, obj1)
                objPopulationList.Add(obj1)
            Next
        End If

        Dim objJSSerializer As New System.Web.Script.Serialization.JavaScriptSerializer()
        Dim strJSON As String
        Dim DataGlobal As String
        'Serialization .NET Object to JSON
        strJSON = objJSSerializer.Serialize(objPopulationList)
		_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): strJSON → {StrJSON}", Richtext, separador, primeraLineaTitulo, separadorCampos, strJSON)
		_logger.LogDebug("ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos}): DataGlobal → {DataGlobal}", Richtext, separador, primeraLineaTitulo, separadorCampos, DataGlobal)
        DataGlobal = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(strJSON))
        myRichTextBoxResult.Text = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(DataGlobal))
		_logger.LogDebug("<<< Exiting ReadCSVContent(Richtext={Richtext},separador={Separador},primeraLineaTitulo={PrimeraLineaTitulo},separadorCampos={SeparadorCampos})", Richtext, separador, primeraLineaTitulo, separadorCampos)
    End Sub

    Private Sub Read_Click(sender As Object, e As EventArgs) Handles Read.Click
		_logger.LogDebug(">>> Entering Read_Click(sender={Sender},e={E})", sender, e)
        Try
            ReadCSVContent(MyRichTextControl.Text.Replace("\n", "\r\n"), ",", False, ",")
        Catch ex As Exception
			_logger.LogError("Exception in Read_Click(sender={Sender},e={E}): {Arg2}", sender, e, ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Read_Click(sender={Sender},e={E})", sender, e)
    End Sub


    Private Function InputFeedJSON() As String
        Dim TempPath As String = String.Empty
        Dim FullTempPath As String = String.Empty
        Dim TargetPath As String = String.Empty
        Dim FullTargetPath As String = String.Empty
        Dim msFileName As String = String.Empty
        ' TempPath = CStr(Me.GetServiceConfigValue("DVSIn_RootPath", "C:\BW2Services\AWP_Special\DVSIn")) & "\Download"
        ' TargetPath = CStr(Me.GetServiceConfigValue("DVSIn_RootPath", "C:\BW2Services\AWP_Special\DVSIn")) & "\Drop"
        TempPath = "C:\Users\raula\Downloads\move1"
		_logger.LogDebug("InputFeedJSON(): TempPath → {TempPath}", TempPath)
		_logger.LogDebug("InputFeedJSON(): TargetPath → {TargetPath}", TargetPath)
        TargetPath = "C:\Users\raula\Downloads\target1"
        Try
            Debug.WriteLine("=======START_ Input_Feed_JSON ==========")
            'if the temp directory not exists ,create a new directory 
            If Not Directory.Exists(TempPath) Then
                MkDir(TempPath)
            End If
            msFileName = "my test" + "_" + Now.ToString("yyyyMMdd_hhmmss_fff") + ".txt"
            FullTempPath = Path.Combine(TempPath, msFileName)
			_logger.LogDebug("InputFeedJSON(): msFileName → {MsFileName}", msFileName)
			_logger.LogDebug("InputFeedJSON(): FullTempPath → {FullTempPath}", FullTempPath)
			_logger.LogDebug("InputFeedJSON(): FullTargetPath → {FullTargetPath}", FullTargetPath)
            FullTargetPath = Path.Combine(TargetPath, msFileName)

            'save in a temp directory
            If Not File.Exists(FullTempPath) Then
                File.WriteAllBytes(FullTempPath, System.Text.Encoding.Default.GetBytes(CStr("nirvana")))
            End If

            'create destination file
            'If Not File.Exists(FullTargetPath) Then
            '    File.Create(FullTargetPath).Dispose()
            'End If

            File.Move(FullTempPath, FullTargetPath)
            'File.Copy(FullTempPath, FullTargetPath, True)
            'copy file to new remote directory 
            'Shell("cmd.exe /k NET USE \\Servidor\RecursoCompartido /user:Dominio\usuario password")
        Catch ex As Exception
            Debug.WriteLine("=======ERROR Input_Feed_JSON ==========" + ex.Message)
        End Try
        Debug.WriteLine("=======END Input_Feed_JSON ==========")
		_logger.LogDebug("<<< Exiting InputFeedJSON()")
        Return "SUCCESS"
    End Function

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
		_logger.LogDebug(">>> Entering Button1_Click(sender={Sender},e={E})", sender, e)
        InputFeedJSON()
		_logger.LogDebug("<<< Exiting Button1_Click(sender={Sender},e={E})", sender, e)
    End Sub
End Class