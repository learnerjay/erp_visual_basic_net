Imports Microsoft.Extensions.Logging
Public Class FrmCategoria
    Private Sub Formato()
		System.Diagnostics.Trace.WriteLine(">>> Entering Formato()")
        DgvListado.Columns(0).Visible = False
        DgvListado.Columns(0).Width = 100
        DgvListado.Columns(1).Width = 100
        DgvListado.Columns(2).Width = 150
        DgvListado.Columns(3).Width = 400
        DgvListado.Columns(4).Width = 100

        DgvListado.Columns.Item("Seleccionar").Visible = False
        BtnEliminar.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): BtnEliminar.Visible → {0}", BtnEliminar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): BtnActivar.Visible → {0}", BtnActivar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): BtnDesactivar.Visible → {0}", BtnDesactivar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Formato(): ChkSeleccionar.CheckState → {0}", ChkSeleccionar.CheckState))
        BtnActivar.Visible = False
        BtnDesactivar.Visible = False
        ChkSeleccionar.CheckState = False
		System.Diagnostics.Trace.WriteLine("<<< Exiting Formato()")
    End Sub
    Private Sub Listar()
		System.Diagnostics.Trace.WriteLine(">>> Entering Listar()")
        Try
            Dim Neg As New Negocio.NCategoria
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
            Dim Neg As New Negocio.NCategoria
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
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): BtnActualizar.Visible → {0}", BtnActualizar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtValor.Text → {0}", TxtValor.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtId.Text → {0}", TxtId.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtNombre.Text → {0}", TxtNombre.Text))
		System.Diagnostics.Trace.WriteLine(String.Format("Limpiar(): TxtDescripcion.Text → {0}", TxtDescripcion.Text))
        BtnInsertar.Visible = True
        BtnActualizar.Visible = False
        TxtValor.Text = ""
        TxtId.Text = ""
        TxtNombre.Text = ""
        TxtDescripcion.Text = ""
		System.Diagnostics.Trace.WriteLine("<<< Exiting Limpiar()")
    End Sub

    Private Sub FrmCategoria_Load(sender As Object, e As EventArgs) Handles MyBase.Load
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering FrmCategoria_Load(sender={0},e={1})", sender, e))
        Me.Listar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting FrmCategoria_Load(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnBuscar_Click(sender As Object, e As EventArgs) Handles BtnBuscar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnBuscar_Click(sender={0},e={1})", sender, e))
        Me.Buscar()
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnBuscar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnInsertar_Click(sender As Object, e As EventArgs) Handles BtnInsertar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnInsertar_Click(sender={0},e={1})", sender, e))
        If Me.ValidateChildren = True And TxtNombre.Text <> "" Then
            Dim Obj As New Entidades.Categoria
            Dim Neg As New Negocio.NCategoria

            Obj.Nombre = TxtNombre.Text
			System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.Nombre → {2}", sender, e, Obj.Nombre))
			System.Diagnostics.Trace.WriteLine(String.Format("BtnInsertar_Click(sender={0},e={1}): Obj.Descripcion → {2}", sender, e, Obj.Descripcion))
            Obj.Descripcion = TxtDescripcion.Text

            If (Neg.Insertar(Obj)) Then
                MsgBox("Se ha registrado correctamente", vbOKOnly + vbInformation, "Registro correcto")
                Me.Listar()
            Else
                MsgBox("No se ha podido registrar", vbOKOnly + vbCritical, "Registro incorrecto")
            End If
        Else
            MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnInsertar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnCancelar_Click(sender As Object, e As EventArgs) Handles BtnCancelar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnCancelar_Click(sender={0},e={1})", sender, e))
        Me.Limpiar()
        TabGeneral.SelectedIndex = 0
		System.Diagnostics.Trace.WriteLine(String.Format("BtnCancelar_Click(sender={0},e={1}): TabGeneral.SelectedIndex → {2}", sender, e, TabGeneral.SelectedIndex))
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnCancelar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub TxtNombre_Validating(sender As Object, e As System.ComponentModel.CancelEventArgs) Handles TxtNombre.Validating
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering TxtNombre_Validating(sender={0},e={1})", sender, e))
        If DirectCast(sender, TextBox).Text.Length > 0 Then
            Me.ErrorIcono.SetError(sender, "")
        Else
            Me.ErrorIcono.SetError(sender, "Ingrese el nombre de la categoría porfavor, este dato es obligatorio")
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting TxtNombre_Validating(sender={0},e={1})", sender, e))
    End Sub

    Private Sub DgvListado_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvListado.CellDoubleClick
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
        TxtId.Text = DgvListado.SelectedCells.Item(1).Value
        TxtNombre.Text = DgvListado.SelectedCells.Item(2).Value
        TxtDescripcion.Text = DgvListado.SelectedCells.Item(3).Value
        BtnInsertar.Visible = False
		System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): BtnInsertar.Visible → {2}", sender, e, BtnInsertar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): BtnActualizar.Visible → {2}", sender, e, BtnActualizar.Visible))
		System.Diagnostics.Trace.WriteLine(String.Format("DgvListado_CellDoubleClick(sender={0},e={1}): TabGeneral.SelectedIndex → {2}", sender, e, TabGeneral.SelectedIndex))
        BtnActualizar.Visible = True
        TabGeneral.SelectedIndex = 1
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting DgvListado_CellDoubleClick(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnActualizar_Click(sender As Object, e As EventArgs) Handles BtnActualizar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnActualizar_Click(sender={0},e={1})", sender, e))
        If Me.ValidateChildren = True And TxtNombre.Text <> "" And TxtId.Text <> "" Then
            Dim Obj As New Entidades.Categoria
            Dim Neg As New Negocio.NCategoria

            Obj.IdCategoria = TxtId.Text
			System.Diagnostics.Trace.WriteLine(String.Format("BtnActualizar_Click(sender={0},e={1}): Obj.IdCategoria → {2}", sender, e, Obj.IdCategoria))
			System.Diagnostics.Trace.WriteLine(String.Format("BtnActualizar_Click(sender={0},e={1}): Obj.Nombre → {2}", sender, e, Obj.Nombre))
			System.Diagnostics.Trace.WriteLine(String.Format("BtnActualizar_Click(sender={0},e={1}): Obj.Descripcion → {2}", sender, e, Obj.Descripcion))
            Obj.Nombre = TxtNombre.Text
            Obj.Descripcion = TxtDescripcion.Text

            If (Neg.Actualizar(Obj)) Then
                MsgBox("Se ha actualizado correctamente", vbOKOnly + vbInformation, "Actualización correcta")
                Me.Listar()
                TabGeneral.SelectedIndex = 0
				System.Diagnostics.Trace.WriteLine(String.Format("BtnActualizar_Click(sender={0},e={1}): TabGeneral.SelectedIndex → {2}", sender, e, TabGeneral.SelectedIndex))
            Else
                MsgBox("No se ha podido actualizar", vbOKOnly + vbCritical, "Actualización incorrecta")
            End If
        Else
            MsgBox("Rellene todos los campos obligatorios (*)", vbOKOnly + vbCritical, "Falta Ingresar datos")
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnActualizar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub ChkSeleccionar_CheckedChanged(sender As Object, e As EventArgs) Handles ChkSeleccionar.CheckedChanged
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering ChkSeleccionar_CheckedChanged(sender={0},e={1})", sender, e))
        If ChkSeleccionar.CheckState = CheckState.Checked Then
            DgvListado.Columns.Item("Seleccionar").Visible = True
            BtnEliminar.Visible = True
			System.Diagnostics.Trace.WriteLine(String.Format("ChkSeleccionar_CheckedChanged(sender={0},e={1}): BtnEliminar.Visible → {2}", sender, e, BtnEliminar.Visible))
			System.Diagnostics.Trace.WriteLine(String.Format("ChkSeleccionar_CheckedChanged(sender={0},e={1}): BtnActivar.Visible → {2}", sender, e, BtnActivar.Visible))
			System.Diagnostics.Trace.WriteLine(String.Format("ChkSeleccionar_CheckedChanged(sender={0},e={1}): BtnDesactivar.Visible → {2}", sender, e, BtnDesactivar.Visible))
            BtnActivar.Visible = True
            BtnDesactivar.Visible = True
        Else
            DgvListado.Columns.Item("Seleccionar").Visible = False
            BtnEliminar.Visible = False
            BtnActivar.Visible = False
            BtnDesactivar.Visible = False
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

    Private Sub BtnEliminar_Click(sender As Object, e As EventArgs) Handles BtnEliminar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnEliminar_Click(sender={0},e={1})", sender, e))
        If (MsgBox("Estas seguro de eliminar los registros seleccionados?", vbYesNo + vbQuestion, "Eliminar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					System.Diagnostics.Trace.WriteLine(String.Format("BtnEliminar_Click(sender={0},e={1}): marcado → {2}", sender, e, marcado))
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						System.Diagnostics.Trace.WriteLine(String.Format("BtnEliminar_Click(sender={0},e={1}): OneKey → {2}", sender, e, OneKey))
                        Neg.Eliminar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnEliminar_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
                MsgBox(ex.Message)
            End Try
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnEliminar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnActivar_Click(sender As Object, e As EventArgs) Handles BtnActivar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnActivar_Click(sender={0},e={1})", sender, e))
        If (MsgBox("Estas seguro de activar los registros seleccionados?", vbYesNo + vbQuestion, "Activar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					System.Diagnostics.Trace.WriteLine(String.Format("BtnActivar_Click(sender={0},e={1}): marcado → {2}", sender, e, marcado))
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						System.Diagnostics.Trace.WriteLine(String.Format("BtnActivar_Click(sender={0},e={1}): OneKey → {2}", sender, e, OneKey))
                        Neg.Activar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnActivar_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
                MsgBox(ex.Message)
            End Try
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnActivar_Click(sender={0},e={1})", sender, e))
    End Sub

    Private Sub BtnDesactivar_Click(sender As Object, e As EventArgs) Handles BtnDesactivar.Click
		System.Diagnostics.Trace.WriteLine(String.Format(">>> Entering BtnDesactivar_Click(sender={0},e={1})", sender, e))
        If (MsgBox("Estas seguro de desactivar los registros seleccionados?", vbYesNo + vbQuestion, "Desactivar registros") = vbYes) Then
            Try
                Dim Neg As New Negocio.NCategoria
                For Each row As DataGridViewRow In DgvListado.Rows
                    Dim marcado As Boolean = Convert.ToBoolean(row.Cells("Seleccionar").Value)
					System.Diagnostics.Trace.WriteLine(String.Format("BtnDesactivar_Click(sender={0},e={1}): marcado → {2}", sender, e, marcado))
                    If marcado Then
                        Dim OneKey As Integer = Convert.ToInt32(row.Cells("ID").Value)
						System.Diagnostics.Trace.WriteLine(String.Format("BtnDesactivar_Click(sender={0},e={1}): OneKey → {2}", sender, e, OneKey))
                        Neg.Desactivar(OneKey)
                    End If
                Next
                Me.Listar()
            Catch ex As Exception
				System.Diagnostics.Trace.WriteLine(String.Format("Exception in BtnDesactivar_Click(sender={0},e={1}): {2}", sender, e, ex.Message))
                MsgBox(ex.Message)
            End Try
        End If
		System.Diagnostics.Trace.WriteLine(String.Format("<<< Exiting BtnDesactivar_Click(sender={0},e={1})", sender, e))
    End Sub
End Class