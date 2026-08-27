Imports Sistema.Entidades
Imports Sistema.Datos
Public Class NVenta
    Public Function Listar() As DataTable
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Datos As New DVenta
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

    Public Function Buscar(Valor As String) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Buscar(Valor={0})", Valor))
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.Buscar(Valor)
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(Valor={0}): Tabla → {1}", Valor, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Buscar(Valor={0}): {1}", Valor, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Buscar(Valor={0})", Valor))
    End Function

    Public Function ConsultaFechas(FechaInicio As Date, FechaFin As Date) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ConsultaFechas(FechaInicio={0},FechaFin={1})", FechaInicio, FechaFin))
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.ConsultaFechas(FechaInicio, FechaFin)
			System.Diagnostics.Trace.WriteLine(String.Format("ConsultaFechas(FechaInicio={0},FechaFin={1}): Tabla → {2}", FechaInicio, FechaFin, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ConsultaFechas(FechaInicio={0},FechaFin={1}): {2}", FechaInicio, FechaFin, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ConsultaFechas(FechaInicio={0},FechaFin={1})", FechaInicio, FechaFin))
    End Function

    Public Function ListarDetalle(Id As Integer) As DataTable
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ListarDetalle(Id={0})", Id))
        Try
            Dim Datos As New DVenta
            Dim Tabla As New DataTable
            Tabla = Datos.ListarDetalle(Id)
			System.Diagnostics.Trace.WriteLine(String.Format("ListarDetalle(Id={0}): Tabla → {1}", Id, Tabla))
            Return Tabla
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in ListarDetalle(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return Nothing
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ListarDetalle(Id={0})", Id))
    End Function

    Public Function Anular(Id As Integer) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Anular(Id={0})", Id))
        Try
            Dim Datos As New DVenta
            Datos.Anular(Id)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Anular(Id={0}): {1}", Id, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Anular(Id={0})", Id))
    End Function

    Public Function Insertar(Obj As Venta, Det As DataTable) As Boolean
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering Insertar(Obj={0},Det={1})", Obj, Det))
        Try
            Dim Datos As New DVenta
            Datos.Insertar(Obj, Det)
            Return True
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Insertar(Obj={0},Det={1}): {2}", Obj, Det, ex.Message))
            MsgBox(ex.Message)
            Return False
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting Insertar(Obj={0},Det={1})", Obj, Det))
    End Function
End Class
