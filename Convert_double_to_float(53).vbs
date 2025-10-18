Dim table, column

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        If LCase(column.DataType) = "double" Then
            column.DataType = "FLOAT(53)"
        End If
    Next
Next

MsgBox "All DOUBLE types converted to FLOAT(53)."
