Dim table, column

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        If LCase(column.DataType) = "float(53)" Then
            column.DataType = "FLOAT"
        End If
    Next
Next

MsgBox "All FLOAT(53) types converted to FLOAT."
