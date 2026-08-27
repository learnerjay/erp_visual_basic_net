Imports Microsoft.Extensions.Logging
Public Class FrmVenta
    Private DtDetalle As New DataTable
    Private Sub Formato()
		System.Diagnostics.Trace.WriteLine(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(2).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 60
        DgvListado.Columns(3).Width = 150
        DgvListado.Columns(4).Width = 150
        DgvListado.Columns(5).Width = 100
        DgvListado.Columns(6).Width = 70
        DgvListado.Columns(7).Width = 70
        DgvListado.Columns(8).Width = 60
        DgvListado.Columns(9).Width = 100
        DgvListado.Columns(10).Width = 100
        DgvListado.Columns(11).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
        BtnAnular.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): BtnAnular.Visible → {0}", BtnAnular.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): ChkSeleccionar.CheckState → {0}", ChkSeleccionar.CheckState))
        ChkSeleccionar.CheckState = False
		System.Diagnostics.Trace.WriteLine("<<< Exiting Formato()")
    End Sub
    Private Sub FormatoArticulos()
		System.Diagnostics.Trace.WriteLine(">>> Entering FormatoArticulos()")
        DgvArticulos.Columns(0).Visible = False
        DgvArticulos.Columns(1).Visible = False
        DgvArticulos.Columns(2).Width = 100
        DgvArticulos.Columns(3).Width = 100
        DgvArticulos.Columns(4).Width = 150
        DgvArticulos.Columns(5).Width = 100
        DgvArticulos.Columns(6).Width = 100
        DgvArticulos.Columns(7).Width = 200
        DgvArticulos.Columns(8).Width = 100
		System.Diagnostics.Trace.WriteLine("<<< Exiting FormatoArticulos()")
        DgvArticulos.Columns(9).Width = 100

    End Sub
    Private Sub Listar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NVenta
            DgvListado.DataSource = Neg.Listar()
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Listar(): Lbltotal.Text → {0}", Lbltotal.Text))
            Me.Formato()
            Me.Limpiar()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Listar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Listar()")
    End Sub

    Private Sub Buscar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Buscar()")
        Try
            Dim Neg As New Negocio.NVenta
            Dim Valor As String
            Valor = TxtValor.Text
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(): Valor → {0}", Valor))
            DgvListado.DataSource = Neg.Buscar(Valor)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("Buscar(): Lbltotal.Text → {0}", Lbltotal.Text))
            Me.Formato()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in Buscar(): {0}", ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine("<<< Exiting Buscar()")
    End Sub
    Private Sub Limpiar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Limpiar()")
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): BtnInsertar.Visible → {0}", BtnInsertar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtValor.Text → {0}", TxtValor.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtId.Text → {0}", TxtId.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtCodigo.Text → {0}", TxtCodigo.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtIdCliente.Text → {0}", TxtIdCliente.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtNombreCliente.Text → {0}", TxtNombreCliente.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtSerieComprobante.Text → {0}", TxtSerieComprobante.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtNumComprobante.Text → {0}", TxtNumComprobante.Text))
        BtnInsertar.Visible = True
        TxtValor.Text = ""
        TxtId.Text = ""
        TxtCodigo.Text = ""
        TxtIdCliente.Text = ""
        TxtNombreCliente.Text = ""
        TxtSerieComprobante.Text = ""
        TxtNumComprobante.Text = ""
        DtDetalle.Clear()
        TxtSubTotal.Text = 0
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtSubTotal.Text → {0}", TxtSubTotal.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtTotalImpuesto.Text → {0}", TxtTotalImpuesto.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtTotal.Text → {0}", TxtTotal.Text))
        TxtTotalImpuesto.Text = 0
        TxtTotal.Text = 0
		System.Diagnostics.Trace.WriteLine("<<< Exiting Limpiar()")
    End Sub
    Private Sub CrearTablaDetalle()
		System.Diagnostics.Trace.WriteLine(">>> Entering CrearTablaDetalle()")
        Me.DtDetalle = New DataTable("Detalle")
        Me.DtDetalle.Columns.Add("idarticulo", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("codigo", System.Type.GetType("System.String"))
        Me.DtDetalle.Columns.Add("articulo", System.Type.GetType("System.String"))
        Me.DtDetalle.Columns.Add("stock", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("cantidad", System.Type.GetType("System.Int32"))
        Me.DtDetalle.Columns.Add("precio", System.Type.GetType("System.Decimal"))
        Me.DtDetalle.Columns.Add("descuento", System.Type.GetType("System.Decimal"))
        Me.DtDetalle.Columns.Add("importe", System.Type.GetType("System.Decimal"))

        DgvDetalle.DataSource = Me.DtDetalle
		System.Diagnostics.Trace.WriteLine(String.Format("CrearTablaDetalle(): DgvDetalle.DataSource → {0}", DgvDetalle.DataSource))
        DgvDetalle.Columns(0).Visible = False
        DgvDetalle.Columns(1).HeaderText = "CODIGO"
        DgvDetalle.Columns(1).Width = 100
        DgvDetalle.Columns(2).HeaderText = "ARTICULO"
        DgvDetalle.Columns(2).Width = 200
        DgvDetalle.Columns(3).HeaderText = "STOCK"
        DgvDetalle.Columns(3).Width = 100
        DgvDetalle.Columns(4).HeaderText = "CANTIDAD"
        DgvDetalle.Columns(4).Width = 100
        DgvDetalle.Columns(5).HeaderText = "PRECIO"
        DgvDetalle.Columns(5).Width = 100
        DgvDetalle.Columns(6).HeaderText = "DESCUENTO"
        DgvDetalle.Columns(6).Width = 100
        DgvDetalle.Columns(7).HeaderText = "IMPORTE"
        DgvDetalle.Columns(7).Width = 100

        DgvDetalle.Columns(1).ReadOnly = True
        DgvDetalle.Columns(2).ReadOnly = True
        DgvDetalle.Columns(3).ReadOnly = True
        DgvDetalle.Columns(7).ReadOnly = True
		System.Diagnostics.Trace.WriteLine("<<< Exiting CrearTablaDetalle()")
    End Sub
    Private Sub AgregarDetalle(Fila As Entidades.Articulo)
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering AgregarDetalle(Fila={0})", Fila))
        Dim Agregar As Boolean = True

        For Each FilaTemp As DataGridViewRow In DgvDetalle.Rows
            If (Convert.ToInt32(FilaTemp.Cells("idarticulo").Value) = Convert.ToInt32(Fila.IdArticulo)) Then
                Agregar = False
				System.Diagnostics.Trace.WriteLine(String.Format("AgregarDetalle(Fila={0}): Agregar → {1}", Fila, Agregar))
                MsgBox("El artículo ya ha sido agregado", vbOKOnly + vbCritical, "Error agregando detalles")
            End If
        Next
        If (Agregar) Then
            Dim Row As DataRow
            Row = Me.DtDetalle.NewRow()
			System.Diagnostics.Trace.WriteLine(String.Format("AgregarDetalle(Fila={0}): Row → {1}", Fila, Row))
            Row("idarticulo") = Convert.ToString(Fila.IdArticulo)
            Row("codigo") = Convert.ToString(Fila.Codigo)
            Row("articulo") = Convert.ToString(Fila.Nombre)
            Row("stock") = Convert.ToString(Fila.Stock)
            Row("cantidad") = Convert.ToString(1)
            Row("precio") = Convert.ToString(Fila.PrecioVenta)
            Row("descuento") = Convert.ToString(0)
            Row("importe") = Convert.ToString(Fila.PrecioVenta)
            Me.DtDetalle.Rows.Add(Row)
            Me.CalcularTotales()
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting AgregarDetalle(Fila={0})", Fila))
    End Sub
    Private Sub CalcularTotales()
		System.Diagnostics.Trace.WriteLine(">>> Entering CalcularTotales()")
		System.Diagnostics.Trace.WriteLine(String.Format("CalcularTotales(): Total → {0}", Total))
        Dim Total As Decimal = 0
        Dim SubTotal As Decimal = 0
        Dim TotalImpuesto As Decimal = 0

        For Each FilaTemp As DataGridViewRow In DgvDetalle.Rows
            Total += CDec(FilaTemp.Cells("importe").Value)
        Next

        SubTotal = Math.Round((Total / (1 + TxtImpuesto.Text)), 2)
		System.Diagnostics.Trace.WriteLine(String.Format("CalcularTotales(): SubTotal → {0}", SubTotal))
		System.Diagnostics.Trace.WriteLine(String.Format("CalcularTotales(): TxtTotal.Text → {0}", TxtTotal.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("CalcularTotales(): TxtSubTotal.Text → {0}", TxtSubTotal.Text))
        TxtTotal.Text = Total
        TxtSubTotal.Text = SubTotal
        TxtTotalImpuesto.Text = CStr(Total - SubTotal)
		System.Diagnostics.Trace.WriteLine("<<< Exiting CalcularTotales()")

    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscar_Click(sender={0},e={1})", sender, e))
        Me.Buscar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnBuscarCliente_Click(sender As Object, e As EventArgs) Handles BtnBuscarCliente.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscarCliente_Click(sender={0},e={1})", sender, e))
        FrmCliente_Venta.ShowDialog()
        TxtIdCliente.Text = Variables.IdCliente
		System.Diagnostics.Trace.WriteLine(String.Format("BtnBuscarCliente_Click(sender={0},e={1}): TxtIdCliente.Text → {2}", sender, e, TxtIdCliente.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("BtnBuscarCliente_Click(sender={0},e={1}): TxtNombreCliente.Text → {2}", sender, e, TxtNombreCliente.Text))
        TxtNombreCliente.Text = Variables.NombreCliente
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscarCliente_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TxtCodigo_KeyDown(sender As Object, e As KeyEventArgs) Handles TxtCodigo.KeyDown
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TxtCodigo_KeyDown(sender={0},e={1})", sender, e))
        If (e.KeyCode = Keys.Enter) Then
            Try
                Dim Neg As New Negocio.NArticulo
                Dim Obj As New Entidades.Articulo
                Obj = Neg.BuscarCodigoVenta(TxtCodigo.Text)
				System.Diagnostics.Trace.WriteLine(String.Format("TxtCodigo_KeyDown(sender={0},e={1}): Obj → {2}", sender, e, Obj))
                If (Obj Is Nothing) Then
                    MsgBox("No existe artículo con ese código de barras", vbOKOnly + vbCritical, "NO existe artículo")
                Else
                    Me.AgregarDetalle(Obj)
                End If
            Catch ex As Exception
				System.Diagnostics.Trace.WriteLine(String.Format("Exception in TxtCodigo_KeyDown(sender={0},e={1}): {2}", sender, e, ex.Message))
                MsgBox(ex.Message)
            End Try
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TxtCodigo_KeyDown(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnBuscarArticulos_Click(sender As Object, e As EventArgs) Handles BtnBuscarArticulos.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscarArticulos_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("BtnBuscarArticulos_Click(sender={0},e={1}): PanelArticulos.Visible → {2}", sender, e, PanelArticulos.Visible))
        PanelArticulos.Visible = True
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscarArticulos_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnCerrar_Click(sender As Object, e As EventArgs) Handles BtnCerrar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCerrar_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("BtnCerrar_Click(sender={0},e={1}): PanelArticulos.Visible → {2}", sender, e, PanelArticulos.Visible))
        PanelArticulos.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCerrar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnBuscarArticulosDetalle_Click(sender As Object, e As EventArgs) Handles BtnBuscarArticulosDetalle.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscarArticulosDetalle_Click(sender={0},e={1})", sender, e))
        Try
            Dim Neg As New Negocio.NArticulo
            Dim Valor As String
            Valor = TxtBuscarArticulos.Text
			System.Diagnostics.Trace.WriteLine(String.Format("BtnBuscarArticulosDetalle_Click(sender={0},e={1}): Valor → {2}", sender, e, Valor))
            DgvArticulos.DataSource = Neg.BuscarVenta(Valor)
            LblTotalArticulos.Text = "Total Artículos: " & DgvArticulos.DataSource.Rows.Count
			System.Diagnostics.Trace.WriteLine(String.Format("BtnBuscarArticulosDetalle_Click(sender={0},e={1}): LblTotalArticulos.Text → {2}", sender, e, LblTotalArticulos.Text))
            Me.FormatoArticulos()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnBuscarArticulosDetalle_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscarArticulosDetalle_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvArticulos_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvArticulos.CellDoubleClick
        Try
            Dim Obj As New Entidades.Articulo With {
                .IdArticulo = DgvArticulos.SelectedCells.Item(0).Value,
                .Codigo = DgvArticulos.SelectedCells.Item(3).Value,
                .Nombre = DgvArticulos.SelectedCells.Item(4).Value,
                .PrecioVenta = DgvArticulos.SelectedCells.Item(5).Value,
                .Stock = DgvArticulos.SelectedCells.Item(6).Value
            }
            Me.AgregarDetalle(Obj)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub DgvDetalle_CellEndEdit(sender As Object, e As DataGridViewCellEventArgs) Handles DgvDetalle.CellEndEdit
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvDetalle_CellEndEdit(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Fila → {2}", sender, e, Fila))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Precio → {2}", sender, e, Precio))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Cantidad → {2}", sender, e, Cantidad))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Descuento → {2}", sender, e, Descuento))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Stock → {2}", sender, e, Stock))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvDetalle_CellEndEdit(sender={0},e={1}): Articulo → {2}", sender, e, Articulo))
        Dim Fila As DataGridViewRow = CType(DgvDetalle.Rows(e.RowIndex), DataGridViewRow)
        Dim Precio As Decimal = Fila.Cells("precio").Value
        Dim Cantidad As Integer = Fila.Cells("cantidad").Value
        Dim Descuento As Decimal = Fila.Cells("descuento").Value
        Dim Stock As Integer = Fila.Cells("stock").Value
        Dim Articulo As String = Fila.Cells("articulo").Value

        If (Cantidad > Stock) Then
            Cantidad = Stock
            MsgBox("La cantidad de venta del artículo " & Articulo & " supera el stock disponible " & Stock, vbOKOnly + vbCritical, "Stock insuficiente")
        End If

        Fila.Cells("cantidad").Value = Cantidad
        Fila.Cells("importe").Value = (Precio * Cantidad) - Descuento
        Me.CalcularTotales()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvDetalle_CellEndEdit(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvDetalle_RowsRemoved(sender As Object, e As DataGridViewRowsRemovedEventArgs) Handles DgvDetalle.RowsRemoved
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvDetalle_RowsRemoved(sender={0},e={1})", sender, e))
        Me.CalcularTotales()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvDetalle_RowsRemoved(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnInsertar_Click(sender As Object, e As EventArgs) Handles BtnInsertar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnInsertar_Click(sender={0},e={1})", sender, e))
        Try
            If (TxtIdCliente.Text <> "" And CboTipoComprobante.Text <> "" And TxtNumComprobante.Text <> "" And DtDetalle.Rows.Count > 0) Then
                Dim Obj As New Entidades.Venta
                Dim Neg As New Negocio.NVenta

                Obj.IdUsuario = Variables.IdUsuario
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.IdUsuario → {2}", sender, e, Obj.IdUsuario))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.IdCliente → {2}", sender, e, Obj.IdCliente))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.TipoComprobante → {2}", sender, e, Obj.TipoComprobante))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.SerieComprobante → {2}", sender, e, Obj.SerieComprobante))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.NumComprobante → {2}", sender, e, Obj.NumComprobante))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.Impuesto → {2}", sender, e, Obj.Impuesto))
				System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.Total → {2}", sender, e, Obj.Total))
                Obj.IdCliente = TxtIdCliente.Text
                Obj.TipoComprobante = CboTipoComprobante.Text
                Obj.SerieComprobante = TxtSerieComprobante.Text
                Obj.NumComprobante = TxtNumComprobante.Text
                Obj.Impuesto = TxtImpuesto.Text
                Obj.Total = TxtTotal.Text

                If (Neg.Insertar(Obj, DtDetalle)) Then
                    MsgBox("Se ha registrado correctamente", vbOKOnly + vbInformation, "Registro correcto")
                    Me.Listar()
                Else
                    MsgBox("No se ha podido registrar", vbOKOnly + vbCritical, "Registro incorrecto")
                End If

            Else
                MsgBox("Rellene todos los campos obligatorios, agregue al menos un detalle", vbOKOnly + vbCritical, "Falta Ingresar datos")
            End If

        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnInsertar_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnInsertar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnCerrarM_Click(sender As Object, e As EventArgs) Handles BtnCerrarM.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCerrarM_Click(sender={0},e={1})", sender, e))
		System.Diagnostics.Trace.WriteLine(String.Format("BtnCerrarM_Click(sender={0},e={1}): PanelMostrar.Visible → {2}", sender, e, PanelMostrar.Visible))
        PanelMostrar.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCerrarM_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
        Try
            Dim Neg As New Negocio.NVenta
            DgvMostrarDetalle.DataSource = Neg.ListarDetalle(DgvListado.SelectedCells.Item(1).Value)

            Dim Total As Decimal = 0
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): Total → {2}", sender, e, Total))
            Dim SubTotal As Decimal = 0
            Dim TotalImpuesto As Decimal = 0

            Total = DgvListado.SelectedCells.Item(10).Value
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): SubTotal → {2}", sender, e, SubTotal))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): TotalImpuesto → {2}", sender, e, TotalImpuesto))
            SubTotal = Math.Round(Total / (1 + DgvListado.SelectedCells.Item(9).Value), 2)
            TotalImpuesto = Total - SubTotal

            LblTotalM.Text = Total
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblTotalM.Text → {2}", sender, e, LblTotalM.Text))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblTotalImpuestoM.Text → {2}", sender, e, LblTotalImpuestoM.Text))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): LblSubTotalM.Text → {2}", sender, e, LblSubTotalM.Text))
            LblTotalImpuestoM.Text = TotalImpuesto
            LblSubTotalM.Text = SubTotal

            PanelMostrar.Visible = True
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): PanelMostrar.Visible → {2}", sender, e, PanelMostrar.Visible))
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in DgvListado_CellDoubleClick(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCancelar_Click(sender={0},e={1})", sender, e))
        Me.Limpiar()
        TabGeneral.SelectedIndex = 0
		System.Diagnostics.Trace.WriteLine(String.Format("BtnCancelar_Click(sender={0},e={1}): TabGeneral.SelectedIndex → {2}", sender, e, TabGeneral.SelectedIndex))
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCancelar_Click(sender={0},e={1})", sender, e))
    End Sub
    Private Sub ChkSeleccionar_CheckedChanged(sender As Object, e As EventArgs) Handles ChkSeleccionar.CheckedChanged
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ChkSeleccionar_CheckedChanged(sender={0},e={1})", sender, e))
        If ChkSeleccionar.CheckState = CheckState.Checked Then
            DgvListado.Columns.Item("Seleccionar").Visible = True
            BtnAnular.Visible = True
			System.Diagnostics.Trace.WriteLine(String.Format("ChkSeleccionar_CheckedChanged(sender={0},e={1}): BtnAnular.Visible → {2}", sender, e, BtnAnular.Visible))
        Else
            DgvListado.Columns.Item("Seleccionar").Visible = False
            BtnAnular.Visible = False
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting ChkSeleccionar_CheckedChanged(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvListado_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellContentClick
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvListado_CellContentClick(sender={0},e={1})", sender, e))
        If e.ColumnIndex = DgvListado.Columns.Item("Seleccionar").Index Then
            Dim chkcell As DataGridViewCheckBoxCell = DgvListado.Rows(e.RowIndex).Cells("Seleccionar")
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellContentClick(sender={0},e={1}): chkcell → {2}", sender, e, chkcell))
			System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellContentClick(sender={0},e={1}): chkcell.Value → {2}", sender, e, chkcell.Value))
            chkcell.Value = Not chkcell.Value
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvListado_CellContentClick(sender={0},e={1})", sender, e))

    End Sub

    Private Sub BtnAnular_Click(sender As Object, e As EventArgs) Handles BtnAnular.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnAnular_Click(sender={0},e={1})", sender, e))
        If (MsgBox("Estas seguro de Anular las ventas seleccionados?", vbYesNo + vbQuestion, "Anular Ventas") = vbYes) Then
            Try
                Dim Neg As New Negocio.NVenta
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					System.Diagnostics.Trace.WriteLine(String.Format("BtnAnular_Click(sender={0},e={1}): marcado → {2}", sender, e, marcado))
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						System.Diagnostics.Trace.WriteLine(String.Format("BtnAnular_Click(sender={0},e={1}): OneKey → {2}", sender, e, OneKey))
                        Neg.Anular(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnAnular_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
                MsgBox(ex.Message)
            End Try
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnAnular_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub FrmVenta_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmVenta_Load(sender={0},e={1})", sender, e))
        Me.Listar()
        Me.CrearTablaDetalle()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmVenta_Load(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnVerComprobante_Click(sender As Object, e As EventArgs) Handles BtnVerComprobante.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnVerComprobante_Click(sender={0},e={1})", sender, e))
        Try
            Variables.IdVenta = DgvListado.SelectedCells.Item(1).Value
            'FrmReporteComprobanteVenta.ShowDialog()
        Catch ex As Exception
			System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnVerComprobante_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
            MsgBox(ex.Message)
        End Try
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnVerComprobante_Click(sender={0},e={1})", sender, e))
    End Sub
End Class