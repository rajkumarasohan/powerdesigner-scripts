Dim table, column

For Each table In ActiveModel.Tables
    For Each column In table.Columns
        column.Code = LCase(column.Code)
        column.Name = LCase(column.Name)
    Next
Next

MsgBox "All column names converted to lowercase."
