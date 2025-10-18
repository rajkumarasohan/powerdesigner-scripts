Dim table, column
Dim dt

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        dt = LCase(column.DataType)
        If dt = "double precision" Then
            column.DataType = "DOUBLE"
        End If
    Next
Next

MsgBox "All DOUBLE PRECISION types converted to DOUBLE."
