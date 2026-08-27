
Option Strict On
Option Explicit On
Imports System.IO
Imports System.Reflection
Imports System.Xml

Public Class CustomXMLReader
    Public ArchivoConfig As String = (Path.GetDirectoryName(Assembly.GetExecutingAssembly().GetName().CodeBase)) & "\xmlConfig"
    Public ArchivoParam As String = (Path.GetDirectoryName(Assembly.GetExecutingAssembly().GetName().CodeBase)) & "\xmlParam"
    Public Function GetConnectionStringFromXML(ByVal myfilepath As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering GetConnectionStringFromXML(myfilepath={0})", myfilepath))
		System.Diagnostics.Trace.WriteLine(String.Format("GetConnectionStringFromXML(myfilepath={0}): xtr → {1}", myfilepath, xtr))
        Dim xtr As XmlTextReader = New XmlTextReader(myfilepath)
        Dim constring = String.Empty
        While xtr.Read()
            If xtr.NodeType = XmlNodeType.Element AndAlso xtr.Name Is "codurl" Then
                constring = xtr.ReadElementContentAsString()
            End If
        End While
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting GetConnectionStringFromXML(myfilepath={0})", myfilepath))
        Return constring
    End Function


    Public Shared Function GetRegistryValue(ByVal keyValue As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering GetRegistryValue(keyValue={0})", keyValue))
		System.Diagnostics.Trace.WriteLine(String.Format("GetRegistryValue(keyValue={0}): xtr → {1}", keyValue, xtr))
        Dim xtr As XmlTextReader = New XmlTextReader((Path.GetDirectoryName(Assembly.GetExecutingAssembly().GetName().CodeBase)) & "\xmlConfig")
        Debug.Print((Path.GetDirectoryName(Assembly.GetExecutingAssembly().GetName().CodeBase)))
        Dim constring = String.Empty
        While xtr.Read()
            If xtr.NodeType = XmlNodeType.Element AndAlso xtr.Name = keyValue Then
                constring = xtr.ReadElementContentAsString()
            End If
        End While
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting GetRegistryValue(keyValue={0})", keyValue))
        Return constring
    End Function

    Public Function GetConnectionStringFromXML2(ByVal myfilepath As String) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering GetConnectionStringFromXML2(myfilepath={0})", myfilepath))
		System.Diagnostics.Trace.WriteLine(String.Format("GetConnectionStringFromXML2(myfilepath={0}): xtr → {1}", myfilepath, xtr))
        Dim xtr As XmlTextReader = New XmlTextReader(myfilepath)
        Dim constring = String.Empty
        While xtr.Read()
            If xtr.NodeType = XmlNodeType.Element AndAlso xtr.Name Is "codurl2" Then
                constring = xtr.ReadElementContentAsString()
            End If
        End While
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting GetConnectionStringFromXML2(myfilepath={0})", myfilepath))
        Return constring
    End Function

    Public Function LeerConfiguracionXML(ByVal psNombreArchivo As String, ByVal psTabla As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering LeerConfiguracionXML(psNombreArchivo={0},psTabla={1})", psNombreArchivo, psTabla))
        Try
            Dim dsConfig As DataSet = New DataSet()
			System.Diagnostics.Trace.WriteLine(String.Format("LeerConfiguracionXML(psNombreArchivo={0},psTabla={1}): dsConfig → {2}", psNombreArchivo, psTabla, dsConfig))
			System.Diagnostics.Trace.WriteLine(String.Format("LeerConfiguracionXML(psNombreArchivo={0},psTabla={1}): dtConfig → {2}", psNombreArchivo, psTabla, dtConfig))
            Dim dtConfig As DataTable = New DataTable()
            dsConfig.ReadXml(psNombreArchivo)
            dtConfig = dsConfig.Tables(psTabla)

            If dtConfig Is Nothing Then
                Return Nothing
            End If
            If dtConfig.Rows.Count <= 0 Then
                Return Nothing
            End If
            Return dtConfig
        Catch __unusedException1__ As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in LeerConfiguracionXML(psNombreArchivo={0},psTabla={1}): {2}", psNombreArchivo, psTabla, __unusedException1__.Message))
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting LeerConfiguracionXML(psNombreArchivo={0},psTabla={1})", psNombreArchivo, psTabla))
    End Function

    Public Sub ActualizarConfiguracionXML()
		System.Diagnostics.Trace.WriteLine(">>> Entering ActualizarConfiguracionXML()")
        Try
            If File.Exists(ArchivoConfig) Then
                File.Delete(ArchivoConfig)
            End If

            Dim Xml As XmlTextWriter = New XmlTextWriter(ArchivoConfig, Nothing)
			System.Diagnostics.Trace.WriteLine(String.Format("ActualizarConfiguracionXML(): Xml → {0}", Xml))
			System.Diagnostics.Trace.WriteLine(String.Format("ActualizarConfiguracionXML(): Xml.Indentation → {0}", Xml.Indentation))
			System.Diagnostics.Trace.WriteLine(String.Format("ActualizarConfiguracionXML(): Xml.IndentChar → {0}", Xml.IndentChar))
            Xml.Indentation = 4
            Xml.IndentChar = " "c
            Xml.Formatting = CType(Xml.Indentation, Formatting)
            Xml.WriteStartDocument()
            Xml.WriteStartElement("Config")
            Xml.WriteStartElement("info")
            'Xml.WriteElementString("codurl", Configuracion.ConfigSistema.URL);
            'Xml.WriteElementString("serweb", Configuracion.ConfigSistema.SerWeb);
            '''Print Server
            'Xml.WriteElementString("impbob", Configuracion.ConfigSistema.PrintServerEtiquetaBobina);
            'Xml.WriteElementString("impcab", Configuracion.ConfigSistema.PrintServerEtiquetaCable);
            'Xml.WriteElementString("impposte", Configuracion.ConfigSistema.PrintServerEtiquetaPoste);
            'Xml.WriteElementString("impemp", Configuracion.ConfigSistema.PrintServerEtiquetaEmpaque);
            'Xml.WriteElementString("impind", Configuracion.ConfigSistema.PrintServerEtiquetaIndividual);
            'Xml.WriteElementString("impubi", Configuracion.ConfigSistema.PrintServerEtiquetaUbicacion);
            '''Impresoras
            'Xml.WriteElementString("impresoracab", Configuracion.ConfigSistema.ImpresoraEtiquetaCable);
            'Xml.WriteElementString("impresoraind", Configuracion.ConfigSistema.ImpresoraEtiquetaIndividual);
            'Xml.WriteElementString("impresoraposte", Configuracion.ConfigSistema.ImpresoraEtiquetaPoste);
            'Xml.WriteElementString("impresorabob", Configuracion.ConfigSistema.ImpresoraEtiquetaBobina);
            'Xml.WriteElementString("impresoraemp", Configuracion.ConfigSistema.ImpresoraEtiquetaEmpaque);
            'Xml.WriteElementString("impresoraubi", Configuracion.ConfigSistema.ImpresoraEtiquetaUbicacion);

            'Xml.WriteElementString("tmovil", Configuracion.ConfigSistema.TMovil);
            'Xml.WriteElementString("ultmod", Configuracion.ConfigSistema.UltMod);
            'Xml.WriteElementString("versionsma", Configuracion.ConfigSistema.VersionSMA);
            Xml.WriteEndElement()
            Xml.WriteEndElement()
            Xml.Close()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ActualizarConfiguracionXML(): {0}", ex.Message))
            Throw ex
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting ActualizarConfiguracionXML()")
    End Sub

    'method using XmlTextReader
    Public Function leerConexion(ByVal tipo As Integer) As String
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering leerConexion(tipo={0})", tipo))
        If tipo = 1 Then
            Return GetConnectionStringFromXML(ArchivoConfig)
        Else
            Return GetConnectionStringFromXML2(ArchivoConfig)
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting leerConexion(tipo={0})", tipo))
    End Function

    'method using DataSet readXml
    Public Function leerConexion2() As String
		System.Diagnostics.Trace.WriteLine(">>> Entering leerConexion2()")
        Dim con As String
        Dim dtConfig As DataTable = LeerConfiguracionXML(ArchivoConfig, "info")
		System.Diagnostics.Trace.WriteLine(String.Format("leerConexion2(): dtConfig → {0}", dtConfig))
        If dtConfig Is Nothing Then
            Return ""
        End If
        If dtConfig.Rows.Count <= 0 Then
            Return ""
        End If
        'con = dtConfig.Rows[0]["PRUEBA"].ToString().Trim();
        'ConfigSistema.URL = dtConfig.Rows[0]["codurl"].ToString().Trim();
        con = dtConfig.Rows(0)("codurl").ToString().Trim()
		System.Diagnostics.Trace.WriteLine(String.Format("leerConexion2(): con → {0}", con))
		System.Diagnostics.Trace.WriteLine("<<< Exiting leerConexion2()")
        Return con
    End Function
End Class
