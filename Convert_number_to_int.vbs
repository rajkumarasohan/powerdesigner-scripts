Dim table, column
Dim dt, pattern

pattern = "number("

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        dt = LCase(column.DataType)
        If Left(dt, Len(pattern)) = pattern Then
            column.DataType = "INT"
        End If
    Next
Next

MsgBox "All NUMBER(p,s) types converted to INT."
