






'''
' Name: InsertRedBoxAndArrow
' Purpose: Inserts a centered, thick red-bordered rectangle and a red-filled
'          downward arrow into the active PowerPoint slide.
' Features: Transparent box fill, bold borders, and auto-selection.
'''
Sub InsertRedBoxAndArrow()
    Dim sld As Slide
    Dim shpBox As Shape, shpArrow As Shape
    Dim slideWidth As Single, slideHeight As Single
    Dim boxW As Single, boxH As Single, boxLeft As Single, boxTop As Single
    
    ' Error handling for cases where no presentation/slide is active
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    If sld Is Nothing Then
        MsgBox "Please select a slide first.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    ' Get slide dimensions
    slideWidth = ActivePresentation.PageSetup.slideWidth
    slideHeight = ActivePresentation.PageSetup.slideHeight
    
    ' Dimensions for the rectangle
    boxW = 280
    boxH = 160
    boxLeft = (slideWidth - boxW) / 2
    boxTop = (slideHeight - boxH) / 2

    ' 1. Create Rectangle (No Fill, Red Border)
    Set shpBox = sld.Shapes.AddShape(msoShapeRectangle, boxLeft, boxTop, boxW, boxH)
    With shpBox
        .Fill.Visible = msoFalse
        With .Line
            .Visible = msoTrue
            .ForeColor.RGB = RGB(255, 0, 0)
            .Weight = 4.5
        End With
        .TextFrame.TextRange.Text = ""
    End With

    ' 2. Create Arrow (Red Fill, Red Border)
    ' Positioned slightly above or inside the box (customizable)
    Set shpArrow = sld.Shapes.AddShape(msoShapeDownArrow, boxLeft + (boxW / 2) - 20, boxTop - 50, 40, 40)
    With shpArrow
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = RGB(255, 0, 0)
        With .Line
            .Visible = msoTrue
            .ForeColor.RGB = RGB(255, 0, 0)
            .Weight = 1
        End With
    End With

    ' Select both shapes to allow moving them as a unit
    ActiveWindow.Selection.Unselect
    shpBox.Select (msoTrue)
    shpArrow.Select (msoFalse) ' msoFalse adds to existing selection

    ' Ensure normal view
    If ActiveWindow.ViewType <> ppViewNormal Then ActiveWindow.ViewType = ppViewNormal
End Sub








'''
' Name: InsertBoldCenteredText
' Purpose: Adds a separate bold text box centered on the slide.
'''
Sub InsertBoldCenteredText()
    ' Adds a separate bold text box centered on the slide (not inside any shape)
    Dim sld As Slide
    Dim tb As Shape
    Dim slideWidth As Single, slideHeight As Single
    
    Set sld = ActiveWindow.View.Slide
    
    slideWidth = sld.Master.Width
    slideHeight = sld.Master.Height
    
    ' Create centered textbox (adjust width/height as needed)
    Set tb = sld.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        (slideWidth - 500) / 2, _
        (slideHeight - 80) / 2, _
        500, _
        80)
    
    With tb.TextFrame.TextRange
        .Text = "Your Bold Text Here"   ' ? Change this to whatever you want
        
        With .Font
            .Bold = msoTrue
            .Size = 36
            .Name = "Arial"
            .Color.RGB = RGB(0, 0, 0)   ' black – change if needed
        End With
        
        .ParagraphFormat.Alignment = ppAlignCenter
    End With
    
    ' Center text vertically inside the textbox
    tb.TextFrame.VerticalAnchor = msoAnchorMiddle
    
    ' No border / no fill (clean text only)
    tb.Fill.Visible = msoFalse
    tb.Line.Visible = msoFalse
    
    tb.Select
    
    If ActiveWindow.ViewType <> ppViewNormal Then
        ActiveWindow.ViewType = ppViewNormal
    End If
End Sub








'''
' Name: CycleSelectedTextColor
' Purpose: Cycles the selected text color through Black, Red, Green, Grey, White, and back to Black.
'''
Sub CycleSelectedTextColor()
    ' Cycles selected text color: Black -> Red -> Green -> Grey -> White -> Black
    Dim trg As TextRange
    Dim currentColor As Long
    Dim newColor As Long
    
    ' 1. Check if there is a text selection
    If ActiveWindow.Selection.Type <> ppSelectionText Then
        MsgBox "Please select some text first.", vbExclamation, "No Text Selected"
        Exit Sub
    End If
    
    ' 2. Get the selected text range
    Set trg = ActiveWindow.Selection.TextRange
    
    ' 3. Get current color (RGB value)
    On Error Resume Next
    currentColor = trg.Font.Color.RGB
    If Err.Number <> 0 Then
        ' Fallback if color reading fails (e.g., mixed formatting issues)
        currentColor = -1
        Err.Clear
    End If
    On Error GoTo 0
    
    ' 4. Determine next color in the cycle
    Select Case currentColor
        Case RGB(0, 0, 0)           ' Black
            newColor = RGB(255, 0, 0)   ' -> Red
            
        Case RGB(255, 0, 0)         ' Red
            newColor = RGB(0, 128, 0) ' -> Green
            
        Case RGB(0, 128, 0)         ' Green
            newColor = RGB(128, 128, 128) ' -> Grey
            
        Case RGB(128, 128, 128)     ' Grey
            newColor = RGB(255, 255, 255) ' -> White
            
        Case RGB(255, 255, 255)     ' White
            newColor = RGB(0, 0, 0)   ' -> Black
            
        Case Else                   ' Any other color or error reading
            newColor = RGB(0, 0, 0)   ' -> Reset to Black
    End Select
    
    ' 5. Apply the new color
    ' Direct assignment to the RGB property of the Color object
    trg.Font.Color.RGB = newColor
    
    ' Keep selection active
    trg.Select
End Sub








'''
' Name: CycleShapeSize
' Purpose: Resizes selected shapes by cycling through small, medium, and large predefined heights.
'''
Sub CycleShapeSize()
 
    Dim shp As Shape
    Dim curH As Single
    Dim sH As Single, mH As Single, lH As Single
    Dim tol As Single
    
    ' --- CONFIGURATION: Define your 3 Heights in points (72 pts = 1 inch) ---
    sH = 100 ' Small
    mH = 250 ' Medium
    lH = 450 ' Large
    
    ' 10% Tolerance buffer
    tol = 0.1
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    
    For Each shp In ActiveWindow.Selection.ShapeRange
        curH = shp.Height
        shp.LockAspectRatio = msoTrue ' Maintain proportions
        
        ' Cycle Logic based on Height:
        ' If within 10% of Small -> Go Medium
        If curH >= (sH * (1 - tol)) And curH <= (sH * (1 + tol)) Then
            shp.Height = mH
            
        ' If within 10% of Medium -> Go Large
        ElseIf curH >= (mH * (1 - tol)) And curH <= (mH * (1 + tol)) Then
            shp.Height = lH
            
        ' If within 10% of Large OR any other random size -> Reset to Small
        Else
            shp.Height = sH
        End If
    Next shp
End Sub








'''
' Name: TogglePictureGrayscale
' Purpose: Toggles selected picture(s) between full original color and true grayscale.
'          Checks the current state of each picture and switches it (no overlay).
' Features: Works on one or multiple selected pictures; restores original colors when toggled back.
'''
Sub TogglePictureGrayscale()
    Dim shp As Shape
    Dim applied As Boolean
    
    ' Must be shapes selected
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select a picture first.", vbExclamation, "No Picture Selected"
        Exit Sub
    End If
    
    applied = False
    
    For Each shp In ActiveWindow.Selection.ShapeRange
        If shp.Type = msoPicture Then
            With shp.PictureFormat
                If .ColorType = msoPictureGrayscale Then
                    .ColorType = msoPictureAutomatic   ' Restore full original color
                Else
                    .ColorType = msoPictureGrayscale   ' Turn to grayscale
                End If
            End With
            applied = True
        End If
    Next shp
    
    If Not applied Then
        MsgBox "No pictures were found in the selection." & vbCrLf & _
               "Only picture objects (inserted via Insert ? Pictures) are supported.", _
               vbExclamation, "Not a Picture"
    End If
    
    ' Keep the selection active so the user can immediately see the change
    ActiveWindow.Selection.ShapeRange.Select
End Sub







'''
' Name: RunSelectedMacro
' Purpose: Prompts the user to select one of the defined macros and executes it.
'''
Sub RunSelectedMacro()
    Dim userChoice As String
    userChoice = InputBox( _
        "Please enter the number corresponding to the macro you want to run:" & vbCrLf & _
        "1 - Insert Red Box and Arrow" & vbCrLf & _
        "2 - Insert Bold Centered Text" & vbCrLf & _
        "3 - Cycle Selected Text Color" & vbCrLf & _
        "4 - Cycle Shape Size" & vbCrLf & _
        "5 - Toggle Picture Grayscale / Color", _
        "Select Macro")

    Select Case userChoice
        Case "1"
            InsertRedBoxAndArrow
        Case "2"
            InsertBoldCenteredText
        Case "3"
            CycleSelectedTextColor
        Case "4"
            CycleShapeSize
        Case "5"
            TogglePictureGrayscale
        Case Else
            MsgBox "Invalid selection. Please try again.", vbExclamation, "Invalid Selection"
    End Select
End Sub
