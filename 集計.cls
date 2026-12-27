VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "集計"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
#Const 本番 = 0
#Const デバグ = 1

Option Explicit

Private Const Excel最大行 = 1048576

Private 見出アドレス値 As String
Private 最終行判定列番 As Long
Private フィルタ As AutoFilter
Private 集計仕様の複製※転記先 As 集計
Private 集計仕様の複製AsObject As Object

Private Sub Class_Initialize()
  On Error GoTo OnError
  With 起動_集計.集計仕様
    見出アドレス値 = .見出アドレス
    最終行判定列番 = .最終行判定列
  End With
  Dim 集計仕様AsWorksheet As Worksheet
  Set 集計仕様AsWorksheet = 起動_集計.集計仕様
  With 集計仕様AsWorksheet
    If .AutoFilterMode Then Set フィルタ = .AutoFilter
  End With
Exit Sub
OnError:
  With Err()
    .Source = "巡庫.集計.Class_Initialize"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Sub

Public Property Get ルートフォルダパス() As String

End Property

Public Property Get 探索対象(フォルダ As Folder) As 対象

End Property

Public Property Get 処理対象ファイル(ファイル As File) As Boolean

End Property

Public Property Get 処理対象シート(シート As Worksheet) As Boolean

End Property

Public Property Get 見出アドレス() As String

End Property

Public Property Get 最終行判定列() As Long

End Property

Friend Sub 処理する(シート As Worksheet)
  On Error GoTo OnError
  Dim 表領域 As Range
  Set 表領域 = Excel処理.表領域(シート, 見出アドレス値, 最終行判定列番)
  If Excel処理.抽出する(表領域, フィルタ) Then
    Dim エリア As Range
    For Each エリア In Excel処理.抽出結果AsAreas(表領域)
      集計仕様の複製※転記先.転記する エリア.Value
    Next エリア
  End If
Exit Sub
OnError:
  With Err()
    If .Number = 0 Then Exit Sub
    If .Number = 91 Then
      転記先Initialize
      Resume
    End If
    Debug.Print Now, .Number, "巡庫.集計.処理する", .Description
    .Raise .Number
  End With
End Sub

Public Sub 転記先Initialize()
  On Error GoTo OnError
  
  Dim 集計仕様AsWorksheet As Worksheet
  Set 集計仕様AsWorksheet = 起動_集計.集計仕様
  With 集計仕様AsWorksheet.Parent.Worksheets
    集計仕様AsWorksheet.Copy After:=.Item(.Count)
    Set 集計仕様の複製AsObject = .Item(.Count)
    '次の1行のように集計仕様の複製AsObjectに対して何か処理をしないと型不一致のエラーを生じる
    集計仕様の複製AsObject.Name = "集計結果"
    Set 集計仕様の複製※転記先 = 集計仕様の複製AsObject
  End With
  
  集計仕様の複製※転記先.転記先Initialize
Exit Sub
OnError:
  With Err()
    .Source = "巡庫.集計.転記先Initialize"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Sub

Public Sub 転記する(データ As Variant)
  On Error GoTo OnError
  集計仕様の複製※転記先.転記する データ
Exit Sub
OnError:
  With Err()
    .Source = "巡庫.集計.転記する"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Sub

Public Sub 転記先Terminate()
  On Error GoTo OnError
  集計仕様の複製※転記先.転記先Terminate
  
  Dim 集計仕様の複製AsWorksheet As Worksheet
  Set 集計仕様の複製AsWorksheet = 集計仕様の複製※転記先
  集計仕様の複製AsWorksheet.Move
  
  Set 集計仕様の複製※転記先 = Nothing
  Set 集計仕様の複製AsObject = Nothing
  
  #If MODE = デバグ Then
    Debug.Print Now(), "巡庫.集計.転記先Terminateを実行しました。"
  #End If
Exit Sub
OnError:
  With Err()
    .Source = "巡庫.集計.転記先Terminate"
    Debug.Print Now, .Number, .Source, .Description
  End With
  Resume Next
End Sub

Private Sub Class_Terminate()
  On Error GoTo OnError
  転記先Terminate
  Set フィルタ = Nothing
  
  #If MODE = デバグ Then
    Debug.Print Now(), "巡庫.集計.Class_Terminateを実行しました。"
  #End If
Exit Sub
OnError:
  With Err()
    Debug.Print Now, .Number, "巡庫.集計.Class_Terminate", .Description
  End With
  Resume Next
End Sub
