Dim table, column
Dim dt

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        dt = LCase(column.DataType)
        If Left(dt, 7) = "varchar" Then
            column.DataType = "STRING"
        End If
    Next
Next

MsgBox "All VARCHAR(n) types converted to STRING."
