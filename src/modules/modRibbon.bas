Attribute VB_Name = "modRibbon"
Option Explicit

Public Sub RibbonFormat(ByVal control As Office.IRibbonControl)
    FormatSelection
End Sub

Public Sub RibbonPaste(ByVal control As Office.IRibbonControl)
    PasteAndFormat
End Sub

Public Sub RibbonUndo(ByVal control As Office.IRibbonControl)
    UndoLast
End Sub

Public Sub RibbonSettings(ByVal control As Office.IRibbonControl)
    ShowSettings
End Sub

Public Sub RibbonHelp(ByVal control As Office.IRibbonControl)
    ShowHelp
End Sub

Public Sub RibbonAbout(ByVal control As Office.IRibbonControl)
    ShowAbout
End Sub
