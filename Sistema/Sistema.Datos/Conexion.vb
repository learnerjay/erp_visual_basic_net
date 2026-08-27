Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Public Class Conexion
    Private _Base As String
    Private _Servidor As String
    Private _Usuario As String
    Private _Clave As String
    Private _Seguridad As Boolean = True
    Public conn As SqlConnection
    Public Property Base As String
        Get
            Return _Base
        End Get
        Set(value As String)
            _Base = value
        End Set
    End Property

    Public Property Servidor As String
        Get
            Return _Servidor
        End Get
        Set(value As String)
            _Servidor = value
        End Set
    End Property

    Public Property Usuario As String
        Get
            Return _Usuario
        End Get
        Set(value As String)
            _Usuario = value
        End Set
    End Property

    Public Property Clave As String
        Get
            Return _Clave
        End Get
        Set(value As String)
            _Clave = value
        End Set
    End Property

    Public Property Seguridad As Boolean
        Get
            Return _Seguridad
        End Get
        Set(value As Boolean)
            _Seguridad = value
        End Set
    End Property

    Public Sub New()
		System.Diagnostics.Trace.WriteLine(">>> Entering New()")
		System.Diagnostics.Trace.WriteLine(String.Format("New(): Me.Base → {0}", Me.Base))
		System.Diagnostics.Trace.WriteLine(String.Format("New(): Me.Servidor → {0}", Me.Servidor))
		System.Diagnostics.Trace.WriteLine(String.Format("New(): Me.Usuario → {0}", Me.Usuario))
		System.Diagnostics.Trace.WriteLine(String.Format("New(): Me.Clave → {0}", Me.Clave))
        Me.Base = "dbsistema"
        Me.Servidor = "LAPTOP-D4MPUE8C\SQLEXPRESS"
        Me.Usuario = "sa"
        Me.Clave = "sasasa"
        Me.conn = New SqlConnection(CrearCadena)
		System.Diagnostics.Trace.WriteLine("<<< Exiting New()")
    End Sub

    Public Function CrearCadena() As String
		System.Diagnostics.Trace.WriteLine(">>> Entering CrearCadena()")
        Dim cadena As String
        cadena = "Server=" & Me.Servidor & "; Database=" & Me.Base & ";"
        If Me.Seguridad Then
			System.Diagnostics.Trace.WriteLine(String.Format("CrearCadena(): cadena → {0}", cadena))
            cadena &= "Integrated Security= SSPI"
        Else
            cadena = cadena & "User Id=" & Me.Usuario & ";Password=" & Me.Clave
        End If
		System.Diagnostics.Trace.WriteLine("<<< Exiting CrearCadena()")
        Return cadena
    End Function
End Class
