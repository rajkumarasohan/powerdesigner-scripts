Dim table, column

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        If LCase(column.DataType) = "integer" Then
            column.DataType = "INT"
        End If
    Next
Next

MsgBox "All INTEGER types converted to INT."
