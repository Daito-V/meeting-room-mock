# AIP-4 PC貸出・返却 例外分岐フロー

添付の「AIP-4 PC貸出・返却 例外分岐フロー（判断16個）」を Mermaid 形式にし、実装コード（`Code.gs`）の安全な更新順序と一致させたものです。GitHub など Mermaid 表示に対応した Markdown ビューアーで図として表示できます。

```mermaid
flowchart TD
    start((開始))
    lendScreen[貸出申請画面]
    returnScreen[返却画面]
    lendConfirmed{貸出申請を<br/>確定したか}
    lockAcquired{ScriptLockを<br/>取得できたか}
    busy[処理を開始せず<br/>混雑メッセージ]
    processType[処理種別で分岐]

    start --> lendScreen
    start --> returnScreen
    lendScreen --> lendConfirmed
    lendConfirmed -- いいえ --> lendScreen
    lendConfirmed -- はい --> lockAcquired
    returnScreen --> lockAcquired
    lockAcquired -- いいえ --> busy
    lockAcquired -- はい --> processType

    subgraph lending[貸出処理]
        direction TD
        validInput{入力値が<br/>有効か}
        inputError[入力エラー]
        uniqueDevice{端末が一意に<br/>存在するか}
        deviceError[端末未登録／<br/>重複マスタエラー]
        laptop{LAPTOPか}
        outOfScope[貸出対象外]
        activeEmployee{社員が<br/>ACTIVEか}
        noEligibility[貸出資格なし]
        consistent{端末状態と台帳が<br/>一致するか}
        adminStop[処理停止・管理者確認]
        availableAndNoOpen{AVAILABLEかつ<br/>未返却0件か}
        unavailable[貸出中／利用不可]
        employeeHasNoOpen{社員に延滞・未返却<br/>貸出がないか}
        consultReturn[返却または管理者相談]
        setLent[端末状態をLENTに更新]
        addLoan[貸出台帳に新規行を追加]
        lendingWritesOk{両方の書込が<br/>成功したか}
        lendingAudit[監査ログ記録]
        lendingDone((貸出完了))
        rollbackLoan[追加した台帳行を確認削除し<br/>端末状態をAVAILABLEに復旧]
        lendingRollbackOk{ロールバックが<br/>成功したか}
        lendingRecovered[処理失敗・復旧済み]
        lendingStop[利用停止・管理者へ連絡]

        validInput -- いいえ --> inputError
        validInput -- はい --> uniqueDevice
        uniqueDevice -- いいえ --> deviceError
        uniqueDevice -- はい --> laptop
        laptop -- いいえ --> outOfScope
        laptop -- はい --> activeEmployee
        activeEmployee -- いいえ --> noEligibility
        activeEmployee -- はい --> consistent
        consistent -- いいえ --> adminStop
        consistent -- はい --> availableAndNoOpen
        availableAndNoOpen -- いいえ --> unavailable
        availableAndNoOpen -- はい --> employeeHasNoOpen
        employeeHasNoOpen -- いいえ --> consultReturn
        employeeHasNoOpen -- はい --> setLent
        setLent --> addLoan
        addLoan --> lendingWritesOk
        lendingWritesOk -- はい --> lendingAudit
        lendingAudit --> lendingDone
        lendingWritesOk -- いいえ --> rollbackLoan
        rollbackLoan --> lendingRollbackOk
        lendingRollbackOk -- はい --> lendingRecovered
        lendingRollbackOk -- いいえ --> lendingStop
    end

    subgraph returning[返却処理]
        direction TD
        oneOpenLoan{未返却貸出が<br/>1件だけあるか}
        noReturnTarget[返却対象なし／<br/>複数件エラー]
        borrowerIsActor{操作者が<br/>借用者本人か}
        rejectProxy[本人以外の返却を拒否]
        deviceIsLent{端末状態が<br/>LENTか}
        setReturnedAt[返却日時を設定]
        setAvailable[端末状態をAVAILABLEに更新]
        returnWritesOk{両方の書込が<br/>成功したか}
        returnAudit[監査ログ記録]
        returnDone((返却完了))
        rollbackReturn[端末状態をLENTに戻し<br/>返却日時を空に復旧]
        returnRollbackOk{ロールバックが<br/>成功したか}
        returnRecovered[処理失敗・復旧済み]
        returnStop[利用停止・管理者へ連絡]

        oneOpenLoan -- いいえ --> noReturnTarget
        oneOpenLoan -- はい --> borrowerIsActor
        borrowerIsActor -- いいえ --> rejectProxy
        borrowerIsActor -- はい --> deviceIsLent
        deviceIsLent -- いいえ --> adminStop
        deviceIsLent -- はい --> setReturnedAt
        setReturnedAt --> setAvailable
        setAvailable --> returnWritesOk
        returnWritesOk -- はい --> returnAudit
        returnAudit --> returnDone
        returnWritesOk -- いいえ --> rollbackReturn
        rollbackReturn --> returnRollbackOk
        returnRollbackOk -- はい --> returnRecovered
        returnRollbackOk -- いいえ --> returnStop
    end

    processType -- 貸出 --> validInput
    processType -- 返却 --> oneOpenLoan

    classDef decision fill:#fff3c4,stroke:#536071,color:#111827
    classDef action fill:#f8fafc,stroke:#536071,color:#111827
    classDef error fill:#fde2e2,stroke:#536071,color:#111827
    classDef critical fill:#fecaca,stroke:#536071,color:#111827
    classDef success fill:#dcfce7,stroke:#536071,color:#111827
    class lendConfirmed,lockAcquired,validInput,uniqueDevice,laptop,activeEmployee,consistent,availableAndNoOpen,employeeHasNoOpen,lendingWritesOk,lendingRollbackOk,oneOpenLoan,borrowerIsActor,deviceIsLent,returnWritesOk,returnRollbackOk decision
    class lendScreen,returnScreen,processType,setLent,addLoan,lendingAudit,rollbackLoan,setReturnedAt,setAvailable,returnAudit,rollbackReturn action
    class busy,inputError,deviceError,outOfScope,noEligibility,adminStop,unavailable,consultReturn,lendingRecovered,noReturnTarget,rejectProxy,returnRecovered error
    class lendingStop,returnStop critical
    class lendingDone,returnDone success
```

## 処理順序とひし形（判断）の補足

- フロー全体で **16個の判断（ひし形）** を設けています（正常系の申請確定確認1個＋例外・排他・整合性チェック15個）。
- 貸出確定と返却確定は、処理種別を判定してシートを読み取る前に `ScriptLock` を取得します。取得できなければ、書き込みを始めず混雑メッセージを返します。
- **貸出の更新順序:** 先に端末状態を `LENT` に更新してから、貸出台帳に新規行を追加します（途中停止しても `AVAILABLE` のまま放置されず、二重貸出を防ぐため）。
- **返却の更新順序:** 先に貸出台帳に返却日時を記録してから、端末状態を `AVAILABLE` に更新します。
- 書き込みに失敗した場合は補償処理（ロールバック）を行います。補償も失敗したときは処理を止め、管理者に連絡します。更新順序、ロック、ロールバックの詳細は [README.md](README.md) を参照してください。
