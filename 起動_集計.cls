VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "起動_集計"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
#Const 本番 = 0
#Const デバグ = 1

Option Explicit

Implements 訪

Public 集計仕様 As 集計
Private 集計処理 As New 集計

Public Sub ルートフォルダ内のフックを集計する(集計仕様 As 集計)
  On Error GoTo OnError
  Set 集計仕様 = 集計仕様
  巡.ルートフォルダ内の全ファイルを処理する Me
OnError:
  Excel処理.別Excel_Terminate
  Set 集計処理 = Nothing
  Set 集計仕様 = Nothing
  With Err()
    If .Number = 0 Then Exit Sub
    .Source = "巡庫.起動_集計.ルートフォルダ内のフックを集計する"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Sub

Private Property Get 訪_ルートフォルダパス() As String
  On Error GoTo OnError
  訪_ルートフォルダパス = 集計仕様.ルートフォルダパス
Exit Property
OnError:
  With Err()
    .Source = "巡庫.起動_集計.訪_ルートフォルダパス"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Property

Private Static Property Get 訪_探索対象(フォルダ As Folder) As 対象
  On Error GoTo OnError
  訪_探索対象 = 集計仕様.探索対象(フォルダ)
Exit Property
OnError:
  With Err()
    .Source = "巡庫.起動_集計.訪_探索対象"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Property

Private Static Sub 訪_処理する(ファイル As File)
  On Error GoTo OnError
  If Not Excel処理.Excelで処理可能(ファイル) Then Exit Sub
  If Not 集計仕様.処理対象ファイル(ファイル) Then Exit Sub
  Dim シート As Worksheet
  For Each シート In Excel処理.シート集(ファイル.Path)
    If 集計仕様.処理対象シート(シート) Then 集計処理.処理する シート
  Next シート
OnError:
  With Err()
    .Source = "巡庫.起動_集計.訪_処理する"
    Debug.Print Now, .Number, .Source, .Description
    .Raise -1
  End With
End Sub

