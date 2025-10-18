Dim table, column
Dim dt

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        dt = LCase(column.DataType)
        If Left(dt, 4) = "char" Or Left(dt, 9) = "character" Or Left(dt, 7) = "varchar" Then
            column.DataType = "STRING"
        End If
    Next
Next

MsgBox "All length-based character types converted to STRING."
