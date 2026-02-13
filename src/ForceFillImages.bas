Sub ForceFillImages()

    Dim oDoc As Object
    Dim oPages As Object
    Dim oPage As Object
    Dim oShape As Object
    Dim i As Integer
    Dim j As Integer
    Dim count As Integer
    
    oDoc = ThisComponent
    oPages = oDoc.getDrawPages()
    count = 0
    
    For i = 0 To oPages.getCount() - 1
        oPage = oPages.getByIndex(i)
        
        For j = 0 To oPage.getCount() - 1
            oShape = oPage.getByIndex(j)
            
            If oShape.supportsService("com.sun.star.drawing.GraphicObjectShape") Then
                
                ' Disable any image ratio locks
                On Error Resume Next
                oShape.KeepRatio = False
                oShape.SizeProtect = False
                oShape.PositionProtect = False
                On Error GoTo 0
                
                ' Move to top-left
                oShape.Position = CreateUnoStruct("com.sun.star.awt.Point")
                oShape.Position.X = 0
                oShape.Position.Y = 0
                
                ' Resize to full slide
                Dim newSize As Object
                newSize = CreateUnoStruct("com.sun.star.awt.Size")
                newSize.Width = oPage.Width
                newSize.Height = oPage.Height
                oShape.setSize(newSize)
                
                count = count + 1
            End If
            
        Next j
    Next i
    
    MsgBox count & " images forced to fill slides."

End Sub