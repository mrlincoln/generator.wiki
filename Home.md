Reference

# Exel
http://www.excel-easy.com/vba/examples/loop-through-books-sheets.html


# Change snake to camel

' Convert the string into PascalCase.
Public Function ToPascalCase(ByVal the_string As String) As _
    String
Dim words() As String
Dim i As Integer

    ' If there are 0 or 1 characters, just return the
    ' string.
    If Len(the_string) < 2 Then
        ToPascalCase = UCase$(the_string)
        Exit Function
    End If

    ' Split the string into words.
    words = Split(the_string)

    ' Capitalize each word.
    For i = LBound(words) To UBound(words)
        If (Len(words(i)) > 0) Then
            Mid$(words(i), 1, 1) = UCase$(Mid$(words(i), 1, _
                1))
        End If
    Next i

    ' Combine the words.
    ToPascalCase = Join(words, "")
End Function


