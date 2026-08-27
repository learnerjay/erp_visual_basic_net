Imports Microsoft.Extensions.Logging
Imports Sistema.Datos
Public Class NRol
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Datos As New DRol
            Dim Tabla As New DataTable
            Tabla = Datos.Listar()
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Tabla → {0}", Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Function
End Class
