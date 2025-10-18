Dim table, column

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        If LCase(column.DataType) = "datetime" Then
            column.DataType = "timestamp"
        End If
    Next
Next

MsgBox "All datetime types converted to timestamp."
