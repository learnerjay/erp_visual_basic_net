Imports Microsoft.Extensions.Logging
﻿Imports System.IO
Public Class FrmArticulo
	Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance
    Private RutaOrigen As String
    Private RutaDestino As String
    Private ReadOnly Directorio As String = "D:\sistema\"
    Private Sub Formato()
		_logger.LogDebug(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(2).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 100
        DgvListado.Columns(3).Width = 100
        DgvListado.Columns(4).Width = 100
        DgvListado.Columns(5).Width = 150
        DgvListado.Columns(6).Width = 100
        DgvListado.Columns(7).Width = 100
        DgvListado.Columns(8).Width = 200
        DgvListado.Columns(9).Width = 100
        DgvListado.Columns(10).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
        BtnEliminar.Visible = False
		_logger.LogDebug("Formato(): BtnEliminar.Visible → {Arg0}", BtnEliminar.Visible)
		_logger.LogDebug("Formato(): BtnActivar.Visible → {Arg0}", BtnActivar.Visible)
		_logger.LogDebug("Formato(): BtnDesactivar.Visible → {Arg0}", BtnDesactivar.Visible)
		_logger.LogDebug("Formato(): ChkSeleccionar.CheckState → {Arg0}", ChkSeleccionar.CheckState)
        BtnActivar.Visible = False
        BtnDesactivar.Visible = False
        ChkSeleccionar.CheckState = False
		_logger.LogDebug("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		_logger.LogDebug(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NArticulo
            DgvListado.DataSource = Neg.Listar()
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Listar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
            Me.Limpiar()
        Catch ex As Exception
			_logger.LogError("Exception in Listar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Listar()")
    End Sub

    Private Sub Buscar()
		_logger.LogDebug(">>> Entering Buscar()")
        Try
            Dim Neg As New Negocio.NArticulo
            Dim Valor As String
            Valor = TxtValor.Text
			_logger.LogDebug("Buscar(): Valor → {Valor}", Valor)
            DgvListado.DataSource = Neg.Buscar(Valor)
            Lbltotal.Text = "Total Registros: " & DgvListado.DataSource.Rows.Count
			_logger.LogDebug("Buscar(): Lbltotal.Text → {Arg0}", Lbltotal.Text)
            Me.Formato()
        Catch ex As Exception
			_logger.LogError("Exception in Buscar(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting Buscar()")
    End Sub
    Private Sub Limpiar()
		_logger.LogDebug(">>> Entering Limpiar()")
		_logger.LogDebug("Limpiar(): BtnInsertar.Visible → {Arg0}", BtnInsertar.Visible)
		_logger.LogDebug("Limpiar(): BtnActualizar.Visible → {Arg0}", BtnActualizar.Visible)
		_logger.LogDebug("Limpiar(): TxtValor.Text → {Arg0}", TxtValor.Text)
		_logger.LogDebug("Limpiar(): TxtId.Text → {Arg0}", TxtId.Text)
		_logger.LogDebug("Limpiar(): TxtCodigo.Text → {Arg0}", TxtCodigo.Text)
		_logger.LogDebug("Limpiar(): TxtNombre.Text → {Arg0}", TxtNombre.Text)
		_logger.LogDebug("Limpiar(): TxtPrecioVenta.Text → {Arg0}", TxtPrecioVenta.Text)
		_logger.LogDebug("Limpiar(): TxtStock.Text → {Arg0}", TxtStock.Text)
		_logger.LogDebug("Limpiar(): txtImagen.Text → {Arg0}", txtImagen.Text)
		_logger.LogDebug("Limpiar(): PicImagen.Image → {Arg0}", PicImagen.Image)
		_logger.LogDebug("Limpiar(): TxtDescripcion.Text → {Arg0}", TxtDescripcion.Text)
		_logger.LogDebug("Limpiar(): RutaOrigen → {RutaOrigen}", RutaOrigen)
        BtnInsertar.Visible = True
        BtnActualizar.Visible = False
        TxtValor.Text = ""
        TxtId.Text = ""
        TxtCodigo.Text = ""
        TxtNombre.Text = ""
        TxtPrecioVenta.Text = ""
        TxtStock.Text = ""
        txtImagen.Text = ""
        PicImagen.Image = Nothing
        TxtDescripcion.Text = ""
        RutaOrigen = ""
		_logger.LogDebug("<<< Exiting Limpiar()")
    End Sub
    Private Sub CargarCategoria()
		_logger.LogDebug(">>> Entering CargarCategoria()")
        Try
            Dim Neg As New Negocio.NCategoria
            CboCategoria.DataSource = Neg.Seleccionar
			_logger.LogDebug("CargarCategoria(): CboCategoria.DataSource → {Arg0}", CboCategoria.DataSource)
			_logger.LogDebug("CargarCategoria(): CboCategoria.ValueMember → {Arg0}", CboCategoria.ValueMember)
			_logger.LogDebug("CargarCategoria(): CboCategoria.DisplayMember → {Arg0}", CboCategoria.DisplayMember)
            CboCategoria.ValueMember = "idcategoria"
            CboCategoria.DisplayMember = "nombre"
        Catch ex As Exception
			_logger.LogError("Exception in CargarCategoria(): {Arg0}", ex.getMessage())
            MsgBox(ex.Message)
        End Try
		_logger.LogDebug("<<< Exiting CargarCategoria()")
    End Sub
    Private Sub FrmArticulo_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Listar()
        Me.CargarCategoria()
		_logger.LogDebug(">>> Entering FrmArticulo_Load(sender={Sender},e={E})", sender, e)
    End Sub

    Private Sub BtnCargarImagen_Click(sender As Object, e As EventArgs) Handles BtnCargarImagen.Click
        Dim File As New OpenFileDialog With {
            .Filter = "Image Files (*.jpg, *.jpeg, *.jpe, *.jfif, *.png) | *.jpg; *.jpeg; *.jpe; *.jfif; *.png"
        }
        If File.ShowDialog() = DialogResult.OK Then
            PicImagen.Image = Image.FromFile(File.FileName)
            RutaOrigen = File.FileName
            txtImagen.Text = File.FileName.Substring(File.FileName.LastIndexOf("\") + 1)
        End If
    End Sub

    Private Sub BtnInsertar_Click(sender As Object, e As EventArgs) Handles BtnInsertar.Click
        Try
            If Me.ValidateChildren = True And CboCategoria.Text <> "" And TxtNombre.Text <> "" And TxtPrecioVenta.Text <> "" And TxtStock.Text <> "" Then
                Dim Obj As New Entidades.Articulo
                Dim Neg As New Negocio.NArticulo

                Obj.IdCategoria = CboCategoria.SelectedValue
                Obj.Codigo = TxtCodigo.Text
                Obj.Nombre = TxtNombre.Text
                Obj.PrecioVenta = TxtPrecioVenta.Text
                Obj.Stock = TxtStock.Text
                Obj.Imagen = txtImagen.Text
                Obj.Descripcion = TxtDescripcion.Text

                If (Neg.Insertar(Obj)) Then
                    MsgBox("Se ha registrado correctamente", vbOKOnly + vbInformation, "Registro correcto")
                    If (txtImagen.Text <> "") Then
                        RutaDestino = Directorio & txtImagen.Text
                        File.Copy(RutaOrigen, RutaDestino)
                    End If
                    Me.Listar()
                Else
                    MsgBox("No se ha podido registrar", vbOKOnly + vbCritical, "Registro incorrecto")
                End If
            Else
                MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
        Me.Limpiar()
        TabGeneral.SelectedIndex = 0
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
        Try
            TxtId.Text = DgvListado.SelectedCells.Item(1).Value
            CboCategoria.SelectedValue = DgvListado.SelectedCells.Item(2).Value
            TxtCodigo.Text = DgvListado.SelectedCells.Item(4).Value
            TxtNombre.Text = DgvListado.SelectedCells.Item(5).Value
            TxtPrecioVenta.Text = DgvListado.SelectedCells.Item(6).Value
            TxtStock.Text = DgvListado.SelectedCells.Item(7).Value
            TxtDescripcion.Text = DgvListado.SelectedCells.Item(8).Value
            Dim Imagen As String
            Imagen = DgvListado.SelectedCells.Item(9).Value
            If (Imagen <> "") Then
                PicImagen.Image = Image.FromFile(Directorio & Imagen)
                txtImagen.Text = Imagen
            Else
                PicImagen.Image = Nothing
                txtImagen.Text = ""
            End If
            BtnInsertar.Visible = False
            BtnActualizar.Visible = True
            TabGeneral.SelectedIndex = 1
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub BtnActualizar_Click(sender As Object, e As EventArgs) Handles BtnActualizar.Click
        Try
            If Me.ValidateChildren = True And CboCategoria.Text <> "" And TxtNombre.Text <> "" And TxtPrecioVenta.Text <> "" And TxtStock.Text <> "" And TxtId.Text <> "" Then
                Dim Obj As New Entidades.Articulo
                Dim Neg As New Negocio.NArticulo

                Obj.IdArticulo = TxtId.Text
                Obj.IdCategoria = CboCategoria.SelectedValue
                Obj.Codigo = TxtCodigo.Text
                Obj.Nombre = TxtNombre.Text
                Obj.PrecioVenta = TxtPrecioVenta.Text
                Obj.Stock = TxtStock.Text
                Obj.Imagen = txtImagen.Text
                Obj.Descripcion = TxtDescripcion.Text

                If (Neg.Actualizar(Obj)) Then
                    MsgBox("Se ha actualizado correctamente", vbOKOnly + vbInformation, "Actualización correcta")
                    If (txtImagen.Text <> "" And RutaOrigen <> "") Then
                        RutaDestino = Directorio & txtImagen.Text
                        File.Copy(RutaOrigen, RutaDestino)
                    End If
                    Me.Listar()
                Else
                    MsgBox("No se ha podido actualizar", vbOKOnly + vbCritical, "Actualización incorrecta")
                End If
            Else
                MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub DgvListado_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellContentClick
        If e.ColumnIndex = DgvListado.Columns.Item("Seleccionar").Index Then
            Dim chkcell As DataGridViewCheckBoxCell = DgvListado.Rows(e.RowIndex).Cells("Seleccionar")
            chkcell.Value = Not chkcell.Value
        End If
    End Sub

    Private Sub ChkSeleccionar_CheckedChanged(sender As Object, e As EventArgs) Handles ChkSeleccionar.CheckedChanged
        If ChkSeleccionar.CheckState = CheckState.Checked Then
            DgvListado.Columns.Item("Seleccionar").Visible = True
            BtnEliminar.Visible = True
            BtnActivar.Visible = True
            BtnDesactivar.Visible = True
        Else
            DgvListado.Columns.Item("Seleccionar").Visible = False
            BtnEliminar.Visible = False
            BtnActivar.Visible = False
            BtnDesactivar.Visible = False
        End If
    End Sub

    Private Sub BtnEliminar_Click(sender As Object, e As EventArgs) Handles BtnEliminar.Click
        If (MsgBox("Estas seguro de eliminar los registros seleccionados?", vbYesNo + vbQuestion, "Eliminar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NArticulo
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
                        Dim Imagen As String = Convert.ToString(row.Cells("Imagen").Value)
                        Neg.Eliminar(OneKey)
                        File.Delete(Directorio & Imagen)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        End If
    End Sub

    Private Sub BtnActivar_Click(sender As Object, e As EventArgs) Handles BtnActivar.Click
        If (MsgBox("Estas seguro de activar los registros seleccionados?", vbYesNo + vbQuestion, "Eliminar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NArticulo
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
                        Neg.Activar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        End If
    End Sub

    Private Sub BtnDesactivar_Click(sender As Object, e As EventArgs) Handles BtnDesactivar.Click
        If (MsgBox("Estas seguro de desactivar los registros seleccionados?", vbYesNo + vbQuestion, "Eliminar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NArticulo
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
                        Neg.Desactivar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        End If
    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
        Me.Buscar()
    End Sub

    Private Sub BtnReporte_Click(sender As Object, e As EventArgs) Handles BtnReporte.Click
        'FrmReporteArticulos.ShowDialog()
    End Sub
End Class