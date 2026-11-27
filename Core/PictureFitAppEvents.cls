VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PictureFitAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private WithEvents App As Excel.Application

Public Sub Attach(ByVal instance As Excel.Application)
    Set App = instance
End Sub

Public Sub Detach()
    Set App = Nothing
End Sub

Private Sub App_SheetActivate(ByVal Sh As Object)
    PF2_TrackActive False
End Sub

Private Sub App_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    PF2_TrackActive False
End Sub

Private Sub App_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    PF2_AutoBeforeSave Wb
End Sub

Private Sub App_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    PF2_AutoBeforeClose Wb
End Sub
