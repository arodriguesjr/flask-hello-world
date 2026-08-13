REM LibreOffice Calc Basic / UNO
REM Paste this entire module into Tools > Macros > Organize Macros > Basic.
REM Then run SplitCsvToA4Tables on the active sheet after importing the CSV.

Option Explicit

Sub SplitCsvToA4Tables()
    Dim oDoc As Object
    Dim oSheet As Object
    Dim oPageStyle As Object
    Dim nLastRow As Long
    Dim nPrintableHeight As Long
    Dim nPrintableWidth As Long
    Dim nHeaderHeight As Long
    Dim nAvailHeight As Long
    Dim nSafety As Long
    Dim nRow As Long
    Dim nRowHeight As Long
    Dim nUsedHeight As Long
    Dim nLastLeftRow As Long
    Dim nRightLastRow As Long
    Dim nRemaining As Long
    Dim nNumColWidth As Long
    Dim nSpacerWidth As Long
    Dim bCappedTextWidth As Boolean
    Dim oSource As Object
    Dim oDest As Object
    Dim oLeftRange As Object
    Dim oRightRange As Object
    Dim oPrintRange As Object
    Dim aPrintAreas(0)
    Dim aDestAddr As com.sun.star.table.CellAddress
    Dim aSourceAddr As com.sun.star.table.CellRangeAddress
    Dim nPrintLastRow As Long
    Dim nFlags As Long

    oDoc = ThisComponent
    If Not oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then
        MsgBox "This macro must be run from a LibreOffice Calc document."
        Exit Sub
    End If

    oSheet = oDoc.getCurrentController().getActiveSheet()
    nLastRow = GetLastUsedRowAB(oSheet)
    If nLastRow < 0 Then
        MsgBox "No data found on the active sheet."
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    oDoc.lockControllers()

    oPageStyle = GetActivePageStyle(oDoc, oSheet)
    ConfigureA4Portrait oPageStyle

    nPrintableHeight = GetPrintableHeightHmm(oPageStyle)
    nPrintableWidth = GetPrintableWidthHmm(oPageStyle)

    REM Copy the original header from A1:B1 to D1:E1 without changing values.
    oSource = oSheet.getCellRangeByPosition(0, 0, 1, 0)
    oDest = oSheet.getCellByPosition(3, 0)
    aDestAddr = oDest.getCellAddress()
    aSourceAddr = oSource.getRangeAddress()
    oSheet.copyRange(aDestAddr, aSourceAddr)

    nNumColWidth = 800
    nSpacerWidth = 250
    bCappedTextWidth = False
    SetCompactColumnWidths oSheet, nPrintableWidth, nNumColWidth, nSpacerWidth, bCappedTextWidth

    FormatHeaderCell oSheet.getCellByPosition(0, 0)
    FormatHeaderCell oSheet.getCellByPosition(1, 0)
    FormatHeaderCell oSheet.getCellByPosition(3, 0)
    FormatHeaderCell oSheet.getCellByPosition(4, 0)

    If bCappedTextWidth And nLastRow >= 1 Then
        WrapDataCellsInColumn oSheet, 0, 1, nLastRow
    End If

    RefreshOptimalRowHeight oSheet, 0
    If bCappedTextWidth Then
        For nRow = 1 To nLastRow
            RefreshOptimalRowHeight oSheet, nRow
        Next nRow
    End If

    nHeaderHeight = GetRowHeightHmm(oSheet, 0)
    nSafety = 100
    nAvailHeight = nPrintableHeight - nHeaderHeight - nSafety
    If nAvailHeight < 0 Then
        nAvailHeight = 0
    End If

    REM Fill the left table with as many complete data rows as fit on one A4 page.
    nLastLeftRow = 0
    nUsedHeight = 0
    For nRow = 1 To nLastRow
        nRowHeight = GetRowHeightHmm(oSheet, nRow)
        If nUsedHeight + nRowHeight > nAvailHeight Then
            Exit For
        End If
        nUsedHeight = nUsedHeight + nRowHeight
        nLastLeftRow = nRow
    Next nRow

    If (nLastLeftRow = 0) And (nLastRow >= 1) Then
        nLastLeftRow = 1
    End If

    nRightLastRow = 0
    If nLastLeftRow < nLastRow Then
        nRemaining = nLastRow - nLastLeftRow
        oSource = oSheet.getCellRangeByPosition(0, nLastLeftRow + 1, 1, nLastRow)
        oDest = oSheet.getCellByPosition(3, 1)
        aDestAddr = oDest.getCellAddress()
        aSourceAddr = oSource.getRangeAddress()
        oSheet.copyRange(aDestAddr, aSourceAddr)

        nFlags = com.sun.star.sheet.CellFlags.VALUE + com.sun.star.sheet.CellFlags.STRING + com.sun.star.sheet.CellFlags.DATETIME + com.sun.star.sheet.CellFlags.FORMULA + com.sun.star.sheet.CellFlags.HARDATTR + com.sun.star.sheet.CellFlags.FORMATTED
        oSource.clearContents(nFlags)
        nRightLastRow = nRemaining
    End If

    oLeftRange = oSheet.getCellRangeByPosition(0, 0, 1, nLastLeftRow)
    ApplyTableBorders oLeftRange

    oRightRange = oSheet.getCellRangeByPosition(3, 0, 4, nRightLastRow)
    ApplyTableBorders oRightRange

    nPrintLastRow = nLastLeftRow
    If nRightLastRow > nPrintLastRow Then
        nPrintLastRow = nRightLastRow
    End If
    oPrintRange = oSheet.getCellRangeByPosition(0, 0, 4, nPrintLastRow)
    aPrintAreas(0) = oPrintRange.getRangeAddress()
    oSheet.setPrintAreas(aPrintAreas())

    oDoc.unlockControllers()
    Exit Sub

ErrorHandler:
    On Error Resume Next
    If Not (oDoc Is Nothing) Then
        If oDoc.hasControllersLocked() Then
            oDoc.unlockControllers()
        End If
    End If
    MsgBox "Error in SplitCsvToA4Tables: " & Error$
End Sub


Function GetActivePageStyle(oDoc As Object, oSheet As Object) As Object
    Dim sName As String
    Dim oFamilies As Object
    Dim oPageStyles As Object

    sName = CStr(oSheet.getPropertyValue("PageStyle"))
    oFamilies = oDoc.getStyleFamilies()
    oPageStyles = oFamilies.getByName("PageStyles")
    GetActivePageStyle = oPageStyles.getByName(sName)
End Function


Sub ConfigureA4Portrait(oPageStyle As Object)
    REM A4 is 210 mm x 297 mm. LibreOffice stores sizes in 1/100 mm.
    oPageStyle.setPropertyValue("IsLandscape", False)
    oPageStyle.setPropertyValue("Width", 21000)
    oPageStyle.setPropertyValue("Height", 29700)
    oPageStyle.setPropertyValue("PageScale", 100)
    oPageStyle.setPropertyValue("ScaleToPages", 0)
End Sub


Function GetPrintableHeightHmm(oPageStyle As Object) As Long
    Dim nHeight As Long

    nHeight = CLng(oPageStyle.getPropertyValue("Height"))
    nHeight = nHeight - CLng(oPageStyle.getPropertyValue("TopMargin"))
    nHeight = nHeight - CLng(oPageStyle.getPropertyValue("BottomMargin"))

    If CBool(oPageStyle.getPropertyValue("HeaderIsOn")) Then
        nHeight = nHeight - CLng(oPageStyle.getPropertyValue("HeaderHeight"))
        nHeight = nHeight - CLng(oPageStyle.getPropertyValue("HeaderBodyDistance"))
    End If

    If CBool(oPageStyle.getPropertyValue("FooterIsOn")) Then
        nHeight = nHeight - CLng(oPageStyle.getPropertyValue("FooterHeight"))
        nHeight = nHeight - CLng(oPageStyle.getPropertyValue("FooterBodyDistance"))
    End If

    If nHeight < 0 Then
        nHeight = 0
    End If
    GetPrintableHeightHmm = nHeight
End Function


Function GetPrintableWidthHmm(oPageStyle As Object) As Long
    Dim nWidth As Long

    nWidth = CLng(oPageStyle.getPropertyValue("Width"))
    nWidth = nWidth - CLng(oPageStyle.getPropertyValue("LeftMargin"))
    nWidth = nWidth - CLng(oPageStyle.getPropertyValue("RightMargin"))
    If nWidth < 0 Then
        nWidth = 0
    End If
    GetPrintableWidthHmm = nWidth
End Function


Function GetLastUsedRowAB(oSheet As Object) As Long
    Dim oCursor As Object
    Dim aAddr As com.sun.star.table.CellRangeAddress
    Dim nProbe As Long
    Dim nRow As Long
    Dim nCol As Long
    Dim oCell As Object

    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    aAddr = oCursor.getRangeAddress()
    nProbe = aAddr.EndRow

    For nRow = nProbe To 0 Step -1
        For nCol = 0 To 1
            oCell = oSheet.getCellByPosition(nCol, nRow)
            If oCell.getType() <> com.sun.star.table.CellContentType.EMPTY Then
                GetLastUsedRowAB = nRow
                Exit Function
            End If
        Next nCol
    Next nRow

    GetLastUsedRowAB = -1
End Function


Sub SetCompactColumnWidths(oSheet As Object, nPrintableWidth As Long, nNumColWidth As Long, nSpacerWidth As Long, bCapped As Boolean)
    Dim oCols As Object
    Dim oColA As Object
    Dim oCol As Object
    Dim nOptA As Long
    Dim nMaxTotal As Long
    Dim nFixed As Long
    Dim nMaxText As Long
    Dim nTextWidth As Long

    bCapped = False
    oCols = oSheet.getColumns()
    oColA = oCols.getByIndex(0)

    oColA.setPropertyValue("OptimalWidth", True)
    nOptA = CLng(oColA.getPropertyValue("Width"))
    nOptA = nOptA + 150

    nMaxTotal = CLng(nPrintableWidth * 0.9)
    nFixed = (nNumColWidth * 2) + nSpacerWidth
    nMaxText = (nMaxTotal - nFixed) \ 2
    If nMaxText < 800 Then
        nMaxText = 800
    End If

    nTextWidth = nOptA
    If nTextWidth > nMaxText Then
        nTextWidth = nMaxText
        bCapped = True
    End If
    If nTextWidth < 800 Then
        nTextWidth = 800
    End If

    oColA.setPropertyValue("OptimalWidth", False)
    oColA.setPropertyValue("Width", nTextWidth)

    oCol = oCols.getByIndex(1)
    oCol.setPropertyValue("OptimalWidth", False)
    oCol.setPropertyValue("Width", nNumColWidth)

    oCol = oCols.getByIndex(2)
    oCol.setPropertyValue("OptimalWidth", False)
    oCol.setPropertyValue("Width", nSpacerWidth)

    oCol = oCols.getByIndex(3)
    oCol.setPropertyValue("OptimalWidth", False)
    oCol.setPropertyValue("Width", nTextWidth)

    oCol = oCols.getByIndex(4)
    oCol.setPropertyValue("OptimalWidth", False)
    oCol.setPropertyValue("Width", nNumColWidth)
End Sub


Sub FormatHeaderCell(oCell As Object)
    Dim nBold As Single
    Dim nTop As Long

    nBold = com.sun.star.awt.FontWeight.BOLD
    nTop = com.sun.star.table.CellVertJustify.TOP

    oCell.setPropertyValue("CharWeight", nBold)
    oCell.setPropertyValue("IsTextWrapped", True)
    oCell.setPropertyValue("VertJustify", nTop)
End Sub


Sub WrapDataCellsInColumn(oSheet As Object, nCol As Long, nStartRow As Long, nEndRow As Long)
    Dim nRow As Long
    Dim oCell As Object

    For nRow = nStartRow To nEndRow
        oCell = oSheet.getCellByPosition(nCol, nRow)
        oCell.setPropertyValue("IsTextWrapped", True)
    Next nRow
End Sub


Sub RefreshOptimalRowHeight(oSheet As Object, nRow As Long)
    Dim oRow As Object

    oRow = oSheet.getRows().getByIndex(nRow)
    oRow.setPropertyValue("OptimalHeight", False)
    oRow.setPropertyValue("OptimalHeight", True)
End Sub


Function GetRowHeightHmm(oSheet As Object, nRow As Long) As Long
    Dim oRow As Object

    oRow = oSheet.getRows().getByIndex(nRow)
    GetRowHeightHmm = CLng(oRow.getPropertyValue("Height"))
End Function


Sub ApplyTableBorders(oRange As Object)
    Dim oLine As com.sun.star.table.BorderLine2
    Dim oBorder As com.sun.star.table.TableBorder2

    oLine = CreateUnoStruct("com.sun.star.table.BorderLine2")
    oLine.Color = 0
    oLine.InnerLineWidth = 0
    oLine.OuterLineWidth = 15
    oLine.LineDistance = 0
    oLine.LineStyle = com.sun.star.table.BorderLineStyle.SOLID
    oLine.LineWidth = 15

    oBorder = CreateUnoStruct("com.sun.star.table.TableBorder2")
    oBorder.TopLine = oLine
    oBorder.BottomLine = oLine
    oBorder.LeftLine = oLine
    oBorder.RightLine = oLine
    oBorder.HorizontalLine = oLine
    oBorder.VerticalLine = oLine
    oBorder.IsTopLineValid = True
    oBorder.IsBottomLineValid = True
    oBorder.IsLeftLineValid = True
    oBorder.IsRightLineValid = True
    oBorder.IsHorizontalLineValid = True
    oBorder.IsVerticalLineValid = True

    oRange.setPropertyValue("TableBorder2", oBorder)
End Sub
