' 無料版/有料版の出し分け(無料版ビルド)。
' 無料版: 1フォルダの点検と一覧・CSV書き出しまで(読み取り専用)。
' 有料版(BOOTHで販売): 複数移行先の同時試算、短縮候補の一括適用
' (プレビュー・元に戻す付き)、robocopyログ取り込み、定期再点検(履歴比較)。
' 有料版の実装はこのリポジトリには含まれず、無料版では案内表示のみ行う。
' 版はビルドで固定され、実行時の切替はない。

Public Enum Edition
    Free = 0
    Pro = 1
End Enum

Public Module EditionGate

    Public ReadOnly Property Current As Edition
        Get
            Return Edition.Free
        End Get
    End Property

    Public ReadOnly Property IsPro As Boolean
        Get
            Return False
        End Get
    End Property

    Public ReadOnly Property DisplayName As String
        Get
            Return "無料版"
        End Get
    End Property

    ' --- 無料版で使えるもの ---
    Public ReadOnly Property CanScanSingle As Boolean
        Get
            Return True
        End Get
    End Property

    Public ReadOnly Property CanExportCsv As Boolean
        Get
            Return True
        End Get
    End Property

    ' 移行先の空き容量/FAT32点検と、260文字超・アクセス拒否・
    ' ジャンクションでも継続する走査は無料版でも使える。
    Public ReadOnly Property CanCheckDestinationCapacity As Boolean
        Get
            Return True
        End Get
    End Property

    Public ReadOnly Property CanResilientScan As Boolean
        Get
            Return True
        End Get
    End Property

    ' --- 有料版のみ(無料版では案内表示だけ) ---
    Public ReadOnly Property CanMultiDestination As Boolean
        Get
            Return False
        End Get
    End Property

    Public ReadOnly Property CanApplyShortening As Boolean
        Get
            Return False
        End Get
    End Property

    Public ReadOnly Property CanImportRobocopyLog As Boolean
        Get
            Return False
        End Get
    End Property

    Public ReadOnly Property CanHistoryCompare As Boolean
        Get
            Return False
        End Get
    End Property

End Module
