VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Excel処理"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
#Const 本番 = 0
#Const デバグ = 1

Option Explicit

Private Const Excel最大行 = 1048576

Private 別Excel As Application

Public Function Excelで処理可能(ファイル As File) As Boolean
  On Error GoTo OnError
  If 巡.アプリ(ファイル) = エクセル Then Excelで処理可能 = True
Exit Function
OnError:
  With Err()
    .Source = "巡庫.Excel処理.Excelで処理可能"
    Debug.Print Now(), .Number, .Source, .Description
    .Raise -1
  End With
End Function

'Workbook.Worksheetsの戻り値はSheetsであることに注意
Public Static Function シート集(パス As String) As Sheets
  On Error GoTo OnError
  With 別Excel.Workbooks
    .Close
    With .Open(パス, UpdateLinks:=False, ReadOnly:=True, IgnoreReadOnlyrecommended:=True)
      Set シート集 = .Worksheets
    End With
  End With
Exit Function
OnError:
  With Err()
    If .Number = 91 Then
      Set 別Excel = ポップアップ抑止(New Application)
      Resume
    End If
    .Source = "巡庫.Excel処理.シート集"
    Debug.Print Now(), .Number, .Source, .Description
    .Raise -1
  End With
End Function

Public Function ポップアップ抑止(ExcelApl As Application) As Application
  On Error GoTo OnError
  With ExcelApl
    .AskToUpdateLinks = False
    .AutomationSecurity = msoAutomationSecurityForceDisable
    .DisplayAlerts = False
    .EnableEvents = False
  End With
  Set ポップアップ抑止 = ExcelApl
Exit Function
OnError:
  With Err()
    .Source = "巡庫.Excel処理.ポップアップ抑止"
    Debug.Print Now(), .Number, .Source, .Description
    .Raise -1
  End With
End Function

Public Function 表領域(シート As Worksheet, 見出アドレス As String, 最終行判定列 As Long) As Range
  On Error GoTo OnError
  With シート
    .AutoFilterMode = False
    Dim 最終行 As Long
    最終行 = .Cells(Excel最大行, 最終行判定列).End(xlUp).Row
    
    Set 表領域 = .Range(見出アドレス)
    Set 表領域 = .Range(見出アドレス).Resize(最終行 - 表領域.Cells(1).Row() + 1&)
  End With
Exit Function
OnError:
  With Err()
    .Source = "巡庫.Excel処理.表領域"
    Debug.Print Now, .Number, .Source, .Description
    .Raise .Number
  End With
End Function

Public Function 抽出する(表領域 As Range, フィルタ As AutoFilter) As Boolean
  On Error GoTo OnError
  If Not フィルタ Is Nothing Then
    With フィルタ.Filters
      Dim i As Long
      For i = 1 To .Count
        With .Item(i)
          If .On Then
            表領域.AutoFilter i, .Criteria1
  On Error GoTo 1
            表領域.AutoFilter i, .Criteria1, .Operator
            表領域.AutoFilter i, .Criteria1, .Operator, .Criteria2
1:        End If
  On Error GoTo OnError
        End With
      Next
    End With
  End If
  
  抽出する = (表領域.SpecialCells(xlCellTypeVisible).Rows.Count > 1&)
Exit Function
OnError:
  With Err()
    .Source = "巡庫.Excel処理.抽出する"
    Debug.Print Now, .Number, .Source, .Description
    .Raise .Number
  End With
End Function

Public Function 抽出結果AsAreas(抽出後表領域 As Range) As Range
  On Error GoTo OnError
  With 抽出後表領域
    Set 抽出結果AsAreas = 抽出後表領域.Offset(1).Resize(.Rows.Count - 1&) _
      .SpecialCells(xlCellTypeVisible).Areas
  End With
Exit Function
OnError:
  With Err()
    .Source = "巡庫.Excel処理.抽出結果AsAreas"
    Debug.Print Now, .Number, .Source, .Description
    .Raise .Number
  End With
End Function

Public Sub 別Excel_Terminate()
  On Error GoTo OnError
  If 別Excel Is Nothing Then Exit Sub
  別Excel.Quit
  
  #If MODE = デバグ Then
    Debug.Print Now(), "巡庫.Excel処理.別Excel_Terminateを実行しました。"
  #End If
Exit Sub
OnError:
  With Err()
    .Source = "巡庫.Excel処理.別Excel_Terminate"
    Debug.Print Now(), .Number, .Source, .Description
    .Raise -1
  End With
End Sub

