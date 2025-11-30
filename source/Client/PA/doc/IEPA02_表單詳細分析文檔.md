# IEPA02 表單詳細分析文檔
## 用於 C# + Blazor Server 轉換的畫面參照

---

## 目錄

1. [PA02a.frm - 考勤主表單](#1-pa02afrm---考勤主表單)
2. [PA02B.frm - 批次處理表單](#2-pa02bfrm---批次處理表單)
3. [PA02C.frm - 查詢表單](#3-pa02cfrm---查詢表單)
4. [PA02_S.frm - 確認表單](#4-pa02_sfrm---確認表單)
5. [PA02_P.frm - 列印表單](#5-pa02_pfrm---列印表單)
6. [PA02_E.frm - 編輯表單](#6-pa02_efrm---編輯表單)
7. [PA02BG.frm - 補班處理表單](#7-pa02bgfrm---補班處理表單)
8. [PA03A_PA04.frm - 統計表單](#8-pa03a_pa04frm---統計表單)
9. [PAA7A.frm - 特休處理表單](#9-paa7afrm---特休處理表單)
10. [PA_SELECT_WANO.frm - 員工選擇表單](#10-pa_select_wanofrm---員工選擇表單)

---

## 1. PA02a.frm - 考勤主表單

### 1.1 表單概述

**表單名稱**: PA02A  
**表單標題**: 考勤資料維護  
**表單類型**: 主表單 (Master-Detail)  
**啟動表單**: 是 (Startup="PA02A")

### 1.2 表單元件清單

#### 1.2.1 容器元件 (Container)

##### cntPA02H (主檔容器)
- **類型**: IEControls.IEContainer
- **位置**: Top=810, Left=0, Width=12000, Height=495
- **功能**: 顯示考勤年度主檔資料
- **資料表**: `iepa02h`
- **主要欄位**:
  - `PA_YY`: 年度
  - `PA_NO`: 員工編號
  - `R_PA_RESTA`: 剩餘特休
  - `R_PA_RESTJ`: 剩餘病假

##### cntPA02D1 (明細檔容器)
- **類型**: IEControls.IEContainer
- **位置**: Top=1320, Left=0, Width=12000, Height=5415
- **功能**: 顯示考勤明細資料
- **資料表**: `iepa02d1`
- **主要欄位**: 見下方欄位清單

#### 1.2.2 主檔欄位 (Header Fields)

| 元件名稱 | 類型 | SQL 欄位名稱 | 資料型別 | 說明 | 必填 | 屬性 |
|---------|------|-------------|---------|------|------|------|
| txhPA_YY | IETextBox | `pa_yy` | nvarchar(4) | 年度 | ✅ | DataAllowBlank=False |
| txhPA_NO | IETextBox | `pa_no` | nvarchar(8) | 員工編號 | ✅ | SelectType=2, DisplayColumnName=@R_PA_NO |
| txhR_PA_RESTA | IETextBox | `R_PA_RESTA` | decimal(24,4) | 剩餘特休 (計算欄位) | ✅ | FieldType2=1 (數值) |
| txhR_PA_RESTJ | IETextBox | `R_PA_RESTJ` | decimal(24,4) | 剩餘病假 (計算欄位) | ✅ | FieldType2=1 (數值) |

**資料表**: `iemis.iepa02h`  
**主鍵**: `uid` (IDENTITY)  
**唯一索引**: `pa_yy` + `pa_no` (Clustered)

#### 1.2.3 明細檔欄位 (Detail Fields)

| 元件名稱 | 類型 | SQL 欄位名稱 | 資料型別 | 說明 | 必填 | 屬性 |
|---------|------|-------------|---------|------|------|------|
| tx1PA_DATES | IETextBox | `pa_dates` | nvarchar(10) | 開始日期 | ✅ | FieldType2=2 (日期) |
| tx1PA_TIMES | IETextBox | `pa_times` | nvarchar(5) | 開始時間 | ✅ | FieldType2=3 (時間) |
| tx1PA_DATEE | IETextBox | `pa_datee` | nvarchar(10) | 結束日期 | ✅ | FieldType2=2 (日期) |
| tx1PA_TIMEE | IETextBox | `pa_timee` | nvarchar(5) | 結束時間 | ✅ | FieldType2=3 (時間) |
| tx1PA_TYPE | IETextBox | `pa_type` | nvarchar(1) | 假別代碼 | ✅ | SelectType=2, WinSelectSource=select pa_typ,pa_name from iepasfh |
| tx1PA_DAY | IETextBox | `pa_day` | decimal(24,4) | 天數 | ✅ | FieldType2=1 (數值) |
| tx1PA_HOUR | IETextBox | `pa_hour` | decimal(24,4) | 時數 | ✅ | FieldType2=1 (數值) |
| tx1PA_DD | IETextBox | `pa_dd` | decimal(24,4) | 每日時數 | ✅ | FieldType2=1 (數值) |
| tx1PA_NOTEYN | IETextBox | `pa_noteyn` | nvarchar(1) | 是否註記 | - | SelectType=2, WinSelectSource=Y=YES;N=NO |
| tx1PA_LDAY | IETextBox | `pa_lday` | decimal(24,4) | 可請假(天/時)數 | ✅ | FieldType2=1 (數值) |
| tx1PA_WKLIST | IETextBox | `pa_wklist` | nvarchar(12) | 工作單號 | ✅ | - |
| tx1PA_SURE | IETextBox | `pa_sure` | nvarchar(1) | 確認狀態 | - | SelectType=2, WinSelectSource=Y=Yes;N=No |
| tx1PA_YM | IETextBox | `pa_ym` | nvarchar(7) | 年月 | ✅ | FieldType2=8 (年月) |
| tx1PA_DESC | IETextBox | `pa_desc` | nvarchar(30) | 考勤說明 | - | - |
| tx1IE_CUSER | IETextBox | `ie_cuser` | nvarchar(20) | 確認人 | - | SelectType=2, DisplayColumnName=r_ie_cuser |

**資料表**: `iemis.iepa02d1`  
**主鍵**: `uid` (IDENTITY)  
**叢集索引**: `pa_no` + `pa_dates` + `pa_times`  
**外鍵**: `pa_no` → `iepa00h.pa_no`, `pa_type` → `iepasfh.pa_typ`

**其他重要欄位** (不在 UI 顯示但存在於資料表):
- `pa_user`: 申請人 (nvarchar(8))
- `dp_no`: 部門編號 (nvarchar(8))
- `pa_zhour`: 總時數 (decimal(24,4))
- `pa_allhour`: 總時數 (計算: pa_day × pa_dd + pa_hour)
- `pa_agent`: 代理人 (nvarchar(8))
- 系統欄位: `ie_ymd`, `ie_time`, `ie_user`, `ie_lymd`, `ie_ltime`, `ie_luser`, `ie_cymd`, `ie_ctime`, `ie_cuser`, `ie_cancel`

#### 1.2.4 其他元件

| 元件名稱 | 類型 | 說明 |
|---------|------|------|
| IEFuncBar1 | IEFuncBar | 功能工具列 |
| tabPA02 | IETabs | 分頁標籤 (最多 7 個分頁) |
| lstPA02D1 | ListBox | 年度統計顯示清單 |
| lblremk | Label | 備註標籤 |

### 1.3 功能說明

#### 1.3.1 主要功能

1. **考勤資料維護**
   - 新增考勤年度主檔
   - 新增考勤明細
   - 修改考勤資料
   - 刪除考勤資料

2. **資料查詢**
   - 依年度查詢
   - 依員工編號查詢
   - 權限控制查詢

3. **資料確認**
   - 單筆確認
   - 批次確認 (透過分頁)

4. **工作流程**
   - 建立工作流程
   - 查詢工作流程狀態

5. **報表列印**
   - 列印考勤資料

#### 1.3.2 分頁功能

| 分頁索引 | 分頁名稱 | 功能說明 |
|---------|---------|---------|
| 0 | 考勤資料 | 主表單 |
| 1 | 員工+年度 新增 | 批次新增 |
| 2 | 補給一季 | 補給處理 |
| 3 | 補給確認 | 補給確認 |
| 4 | 未確認考勤資料 | 查詢未確認資料 |
| 5 | 補班補休一季 | 補班補休處理 |
| 6 | 未確認考勤資料 | 查詢未確認資料 (備用) |

### 1.4 事件處理

#### 1.4.1 表單事件

##### Form_Initialize
```vb
Private Sub Form_Initialize()
    ' 建立 Application Server 物件
    Set mAPPA02 = IEC.CreateServerObject("APPA02.PA02A")
    Set mPA_CHKs = IEC.CreateServerObject("APPA02.PA_CHKs")
End Sub
```

**功能**: 初始化表單，建立 Server 物件

##### Form_Load
```vb
Private Sub Form_Load()
    ' 1. 取得系統參數
    wIE_CUSTNAME = Chk.GOneValue("pa_value", "iepaseh", "pa_var", "IE_CUSTNAME")
    xIEPA_PAST = IEC.GetUserValue("IEPA_PAST")
    
    ' 2. 權限檢查
    If Mid(xIEPA_PAST, 1, 1) = "" Then
        ' 無權限處理
    End If
    
    ' 3. 載入系統參數
    mSYS_STR = PBCursor.Value("pa_str")
    mSYS_END = PBCursor.Value("pa_end")
    m_06DATEE = PBCursor.Value("iepase_06datee")
    
    ' 4. 設定分頁
    Select Case wIE_CUSTNAME
        Case "TF001"
            tabPA02.TabCount = 6
        Case Else
            tabPA02.TabCount = 5
    End Select
End Sub
```

**功能**: 
- 載入系統參數
- 權限檢查
- 設定分頁數量
- 初始化顯示

#### 1.4.2 容器事件

##### cntPA02H_SaveRow
```vb
Private Sub cntPA02H_SaveRow()
    IEC.ClientInitilize
    IEC.SendParam("Cursor") = cntPA02H.Pack
    IEC.GetParams = mAPPA02.Update(IEC.SendParams)
    
    If IEC.IsSuccess Then
        cntPA02H.Value("UID") = IEC.GetParam("UID")
        cntPA02H.Update
        If Mode = EM_Insert Then
            cntPA02D1.DiscardCursor
            cntPA02D1.PreInsert
        End If
    End If
End Sub
```

**功能**: 儲存主檔資料
- 傳送資料到 Application Server
- 取得返回的 UID
- 更新本地資料
- 如果是新增模式，準備明細檔新增

##### cntPA02D1_SaveRow
```vb
Private Sub cntPA02D1_SaveRow()
    IEC.ClientInitilize
    cntPA02D1.Value("PA_NO") = cntPA02H.Value("PA_NO")
    IEC.SendParam("Cursor") = cntPA02D1.Pack
    IEC.SendParam("xIEPA_PAST") = xIEPA_PAST
    IEC.GetParams = mAPPA02.UpdateD1(IEC.SendParams)
    
    If IEC.IsSuccess Then
        cntPA02D1.Value("UID") = IEC.GetParam("UID")
        cntPA02D1.Value("PA_USER") = IEC.GetParam("PA_USER")
        cntPA02D1.Value("PA_WKLIST") = IEC.GetParam("wPA_WKLIST")
        cntPA02D1.Update
        
        ' 重新計算年度統計
        IEC.GetParams = mAPPA02.pa02_YearHours(IEC.SendParams)
        ' 更新 lstPA02D1 顯示
    End If
End Sub
```

**功能**: 儲存明細檔資料
- 設定員工編號
- 傳送資料到 Application Server
- 取得返回的 UID、確認人、工作單號
- 更新年度統計顯示

##### cntPA02H_LoadBlock
```vb
Private Sub cntPA02H_LoadBlock(ByVal LoadMethod As IECONST.tagDBMoveMethod, ICursor As Variant)
    IEC.ClientInitilize
    IEC.SendParam("LoadMethod") = LoadMethod
    IEC.SendParam("xIEPA_PAST") = xIEPA_PAST
    IEC.SendParam("LoginUserID") = LoginUserID
    IEC.GetParams = mAPPA02.GetData(IEC.SendParams)
    
    If IEC.IsSuccess Then
        cntPA02H = IEC.GetParam("PA02H")
        cntPA02D1 = IEC.GetParam("PA02D1")
    End If
End Sub
```

**功能**: 載入主檔資料區塊
- 根據 LoadMethod 載入資料
- 套用權限條件

##### cntPA02D1_LoadBlock
```vb
Private Sub cntPA02D1_LoadBlock(ByVal LoadMethod As IECONST.tagDBMoveMethod, ICursor As Variant)
    ' 載入明細檔資料
End Sub
```

**功能**: 載入明細檔資料區塊

#### 1.4.3 功能列事件

##### IEFuncBar1_Click
**主要功能按鈕處理**:

| 按鈕 | 功能 | 處理邏輯 |
|-----|------|---------|
| HeadInsert | 新增主檔 | cntPA02H.PreInsert |
| HeadUpdate | 修改主檔 | cntPA02H.PreUpdate |
| HeadDelete | 刪除主檔 | 呼叫 mAPPA02.Delete |
| BodyInsert | 新增明細 | cntPA02D1.PreInsert |
| BodyUpdate | 修改明細 | cntPA02D1.PreUpdate (需鎖定資料表) |
| BodyDelete | 刪除明細 | 呼叫 mAPPA02.DeleteD1 |
| Sure | 確認 | 呼叫 mAPPA02.DoSure |
| Print | 列印 | 開啟 PA02_P 表單 |
| Query | 查詢 | 開啟查詢視窗 |
| WorkFlow | 工作流程 | 建立工作流程 |
| MoveFirst | 第一筆 | cntPA02H.DBMove DM_MoveFirst |
| MovePrevious | 上一筆 | cntPA02H.DBMove DM_MovePrevious |
| MoveNext | 下一筆 | cntPA02H.DBMove DM_MoveNext |
| MoveLast | 最後一筆 | cntPA02H.DBMove DM_MoveLast |

**關鍵邏輯**:
```vb
Case UCase("Sure")
    ' 1. 檢查工作流程狀態
    gblWFEditCode = Chk.WFGetEditMode("PA02", cntPA02D1.Value("pa_wklist"), IEFuncBar1)
    
    ' 2. 詢問確認
    If MsgBox(MsgString, vbYesNo) = vbYes Then
        ' 3. 呼叫確認服務
        IEC.GetParams = mAPPA02.DoSure(IEC.SendParams)
        
        ' 4. 更新確認狀態
        cntPA02D1.Value("PA_SURE") = IEC.GetParam("PA_SURE")
        cntPA02D1.Update
        
        ' 5. 重新計算年度統計
        IEC.GetParams = mAPPA02.pa02_YearHours(IEC.SendParams)
    End If
```

##### IEFuncBar1_QueryMenuClick
**查詢功能**:
```vb
Case 0   ' 基本查詢
    ' 1. 建立權限 SQL 條件
    ' 2. 開啟年度選擇視窗
    Chk.OpenWin "年度", "12", "A.PA_YY", "", QM_QueryLast, 
                "select a.pa_yy from iepa02h a left join iepa00h b with (nolock) on a.pa_no=b.pa_no where " & xPAST_SQL & TPLEVEL_SQL & " group by a.pa_yy", 
                0, LocalCursor
    
    ' 3. 開啟員工選擇視窗
    Chk.OpenWin "員工,姓名", "10,20", "A.PA_NO,B.PA_NAME", "", QM_QueryFirst,
                "select a.pa_no,b.pa_name from iepa02h a left join iepa00h b with (nolock) on a.pa_no=b.pa_no where " & xPAST_SQL & TPLEVEL_SQL & " and a.pa_yy='" & wpa_yy & "'",
                0, LocalCursor
    
    ' 4. 載入資料
    IEC.GetParams = mAPPA02.GetData(IEC.SendParams)
```

##### IEFuncBar1_OtherMenuClick
**其他功能**:
```vb
Case "0"    ' 送工作流程
    ' 1. 選擇工作流程
    Chk.OpenWin xUSER, "10,12,24", "wf_no,wf_runo", "", QM_QueryFirst,
                "select wf_no,wf_runo,wf_na from iewf00h where wf_no='PA02'",
                0, LocalCursor
    
    ' 2. 發送郵件
    MailMessage = ChkcWF1.SendMail("PA02", LocalCursor.Value("wf_runo"), cntPA02D1.Value("pa_wklist"))
```

#### 1.4.4 欄位驗證事件

##### tx1PA_DATES_CheckOut
```vb
Private Sub tx1PA_DATES_CheckOut(NewValue As Variant, ValidateOK As Boolean, ByVal IsLast As Boolean)
    ' 1. 檢查日期範圍
    If Not Chk.CompareYMD(ECT_INBT, NewValue, mSYS_STR, mSYS_END) Then
        Chk.IEMsg2 "&M2077", 2, 0
        ValidateOK = False
        Exit Sub
    End If
    
    ' 2. 檢查是否在員工到職/離職日期範圍內
    If NewValue > wpa_Date.Value("pa_oudat") Then
        Chk.IEMsg2 "&M6543", 0, 1
        ValidateOK = False
    End If
    
    If NewValue < wpa_Date.Value("pa_indat") Then
        Chk.IEMsg2 "&M6542", 0, 1
        ValidateOK = False
    End If
    
    ' 3. 檢查年度一致性
    If Mid(NewValue, 1, 4) <> cntPA02H.Value("PA_YY") Then
        Chk.IEMsg2 "&M6505", 1, 0
        ValidateOK = False
    End If
    
    ' 4. 取得預設時間
    IEC.GetParams = mAPPA02.Gettime(IEC.SendParams)
    If IEC.IsSuccess Then
        tx1PA_TIMES.DataText = IEC.GetParam("x_times")
        tx1PA_TIMEE.DataText = IEC.GetParam("x_timee")
        tx1PA_DATEE.DataText = NewValue
    End If
End Sub
```

**驗證邏輯**:
- 日期範圍檢查
- 員工到職/離職日期檢查
- 年度一致性檢查
- 自動設定預設時間

##### tx1PA_DATEE_CheckOut
```vb
Private Sub tx1PA_DATEE_CheckOut(NewValue As Variant, ValidateOK As Boolean, ByVal IsLast As Boolean)
    ' 1. 檢查結束日期必須 >= 開始日期
    If tx1PA_DATES.DataText > CStr(NewValue) Then
        Chk.IEMsg2 "&M2022", 0, 1
        ValidateOK = False
    End If
    
    ' 2. 檢查是否跨月結算
    w06_date = Format(tx1PA_DATES.DataText, "yyyy/mm") & "/" & m_06DATEE
    If tx1PA_DATES.DataText <= w06_date And w06_date < CStr(NewValue) Then
        Chk.IEMsg2 "&M6537", 2, 1
    End If
End Sub
```

##### tx1PA_HOUR_CheckOut
```vb
Private Sub tx1PA_HOUR_CheckOut(NewValue As Variant, ValidateOK As Boolean, ByVal IsLast As Boolean)
    ' 1. 檢查修改時數是否小於原始計算時數
    If cntPA02D1.Value("pa_day") * cntPA02D1.Value("pa_dd") + NewValue < mPA_TYPE_day * cntPA02D1.Value("pa_dd") + mPA_TYPE_hour Then
        Chk.IEMsg2 "修改時數" & ... & "<原始計算時數" & ... & "!!", 0, 1
        ValidateOK = False
        Exit Sub
    End If
    
    ' 2. 計算可請假天數
    IEC.GetParams = mAPPA02.getdays(IEC.SendParams)
    
    ' 3. 根據假別類型計算剩餘天數
    Select Case CStr(tx1PA_TYPE)
        Case "A" ' 特休
            ' 特休計算邏輯
        Case "J" ' 病假
            ' 病假計算邏輯
        Case "E", "H", "I" ' 事假、補班、補休
            ' 其他假別計算邏輯
    End Select
    
    ' 4. 顯示計算結果
    tx1PA_LDAY.DataText = xPA_LDAY
End Sub
```

**計算邏輯**:
- 呼叫 Application Server 計算可請假天數
- 根據假別類型 (A/J/E/H/I) 執行不同計算邏輯
- 顯示剩餘天數

##### tx1PA_TYPE_CheckOut
```vb
Private Sub tx1PA_TYPE_CheckOut(NewValue As Variant, ValidateOK As Boolean, ByVal IsLast As Boolean)
    ' 1. 檢查假別順序
    PA_SEQ = Chk.GOneValue("pa_value", "iepaszh", "pa_var", "IEPA02_PA_SEQ")
    seq = InStr(1, PA_SEQ, NewValue)
    
    If PA_SEQ <> "" And seq > 1 Then
        ' 檢查前面的假別是否已使用完
        For i = 1 To seq - 1
            IEC.GetParams = mAPPA02.getdays(IEC.SendParams)
            If hrs > 0 Then
                Chk.IEMsg2 ntyp & "可請假數剩" & hrs & "天", 0, 1
                ValidateOK = False
                Exit Sub
            End If
        Next i
    End If
    
    ' 2. 重新計算可請假天數
    IEC.GetParams = mAPPA02.getdays(IEC.SendParams)
    tx1PA_LDAY.DataText = IEC.GetParam("xpa_lday")
End Sub
```

**驗證邏輯**:
- 檢查假別申請順序
- 檢查前面的假別是否已使用完
- 重新計算可請假天數

##### txhPA_NO_CheckOut
```vb
Private Sub txhPA_NO_CheckOut(NewValue As Variant, ValidateOK As Boolean, ByVal IsLast As Boolean)
    ' 檢查員工是否存在
    If Not Chk.IsRecordExist("iepa00h", "pa_no", NewValue) Then
        ValidateOK = False
    End If
End Sub
```

##### txhPA_NO_WinBeforeSelect
```vb
Private Sub txhPA_NO_WinBeforeSelect()
    ' 動態建立員工選擇 SQL
    ' 根據權限條件過濾員工清單
    If UCase(Mid(xIEPA_PAST, 2, 5)) = "IEMIS" Then
        ' 最高權限
        txhPA_NO.WinSelectSource = "select pa_no,pa_name from iepa00h with (nolock) where " & TPLEVEL_SQL
    Else
        ' 一般權限，加入權限條件
        txhPA_NO.WinSelectSource = "select pa_no,pa_name from iepa00h with (nolock) where " & fpa_inoudat & " and " & str_dp
    End If
End Sub
```

**功能**: 動態建立員工選擇 SQL，根據權限條件過濾

#### 1.4.5 分頁事件

##### tabPA02_TabClick
```vb
Private Sub tabPA02_TabClick(Index As Long, CancelAction As Boolean)
    Select Case Index
        Case 1: ' 批次新增
            Dim mPA02b As PA02B
            Set mPA02b = New PA02B
            mPA02b.SendValue (xIEPA_PAST)
            mPA02b.Show vbModal
            Unload mPA02b
            cntPA02H.ReLoad
            
        Case 2: ' 補給一季
            Call PA02_E.SendValue(xIEPA_PAST, mSYS_STR, mSYS_END, m_06DATEE)
            PA02_E.Show vbModal
            Unload PA02_E
            cntPA02H.ReLoad
            
        Case 3: ' 補給確認
            Call PA02_S.SendValue(xIEPA_PAST, mSYS_STR, mSYS_END, m_06DATEE)
            PA02_S.Show vbModal
            Unload PA02_S
            cntPA02H.ReLoad
            
        Case 4: ' 未確認考勤資料
            If wIE_CUSTNAME = "TF001" Then
                ' 補班補休處理
                PA02BG.Show vbModal
            Else
                ' 查詢未確認資料
                Dim mPA02c As PA02C
                Set mPA02c = New PA02C
                mPA02c.SendValue (xIEPA_PAST)
                mPA02c.Show vbModal
                Unload mPA02c
            End If
            cntPA02H.ReLoad
            
        Case 5: ' 補班補休一季
            If tx1PA_TYPE.DataText = "I" Then
                PAA7A.SendValue xIEPA_PAST
                PAA7A.Show vbModal
                Unload PAA7A
            End If
    End Select
End Sub
```

### 1.5 資料表關聯

#### 1.5.1 主要資料表

##### iepa02h (考勤年度主檔)
- **主鍵**: `PA_YY`, `PA_NO`
- **主要欄位**:
  - `PA_YY`: 年度
  - `PA_NO`: 員工編號
  - `R_PA_RESTA`: 剩餘特休
  - `R_PA_RESTJ`: 剩餘病假
  - `UID`: 唯一識別碼

##### iepa02d1 (考勤明細檔)
- **主鍵**: `UID`
- **外鍵**: `PA_NO` → `iepa02h.PA_NO`
- **主要欄位**:
  - `PA_NO`: 員工編號
  - `PA_YM`: 年月
  - `PA_WKLIST`: 工作單號
  - `PA_DATES`: 開始日期
  - `PA_TIMES`: 開始時間
  - `PA_DATEE`: 結束日期
  - `PA_TIMEE`: 結束時間
  - `PA_TYPE`: 假別代碼
  - `PA_DAY`: 天數
  - `PA_HOUR`: 時數
  - `PA_SURE`: 確認狀態 (Y/N)
  - `PA_DESC`: 說明
  - `PA_LDAY`: 可請假天數

#### 1.5.2 關聯資料表

##### iepa00h (員工基本資料)
- **關聯**: `iepa02h.PA_NO` = `iepa00h.PA_NO`
- **用途**: 取得員工姓名、部門、到職日期、離職日期

##### iepasfh (假別設定檔)
- **關聯**: `iepa02d1.PA_TYPE` = `iepasfh.PA_TYP`
- **用途**: 取得假別名稱、每日時數

##### iepameh (權限設定檔)
- **關聯**: 透過 `IEPA_PAST` 參數
- **用途**: 權限控制

##### iewf00h (工作流程主檔)
- **關聯**: `wf_no='PA02'`
- **用途**: 工作流程處理

### 1.6 SQL 語法

#### 1.6.1 查詢 SQL

##### 年度查詢
```sql
SELECT a.pa_yy 
FROM iepa02h a 
LEFT JOIN iepa00h b WITH (nolock) ON a.pa_no = b.pa_no 
WHERE [權限條件]
GROUP BY a.pa_yy
```

##### 員工查詢
```sql
SELECT a.pa_no, b.pa_name 
FROM iepa02h a 
LEFT JOIN iepa00h b WITH (nolock) ON a.pa_no = b.pa_no 
WHERE [權限條件] 
  AND a.pa_yy = '[年度]'
```

##### 假別查詢
```sql
SELECT pa_typ, pa_name 
FROM iepasfh
```

##### 工作流程查詢
```sql
SELECT wf_no, wf_runo, wf_na 
FROM iewf00h 
WHERE wf_no = 'PA02'
```

##### 工作流程明細查詢
```sql
SELECT a.pa_wklist, a.pa_dates, a.pa_times, a.pa_datee, a.pa_timee, 
       a.pa_type + b.pa_name, a.pa_day, a.pa_hour 
FROM iepa02d1 a 
LEFT JOIN iepasfh b ON a.pa_type = b.pa_typ 
WHERE a.pa_no = '[員工編號]' 
  AND a.pa_sure <> 'Y'
```

#### 1.6.2 權限 SQL 條件產生

```vb
' 員工編號範圍
wa_nostring = Chk.RANGE("b.wa_no", fwa_nol, fwa_noh, ">=", "<=")

' 部門編號範圍
dp_nostring = Chk.RANGE("b.dp_no", fdp_nol, fdp_noh, ">=", "<=")

' 職等範圍
pa_wlevstring = Chk.RANGE("b.pa_wlev", fpa_wlevl, fpa_wlevh, ">=", "<=")

' 成本中心條件
Select Case fpa_kind
    Case "1" ' 直接
        pa_kindstring = " and b.pa_cost='D'"
    Case "2" ' 間接
        pa_kindstring = " and b.pa_cost<>'D'"
    Case "3" ' 全部
        pa_kindstring = ""
End Select

' 組合條件
TPLEVEL_SQL = wa_nostring & " and " & dp_nostring & " and " & pa_wlevstring & pa_kindstring
```

### 1.7 轉換建議

#### 1.7.1 Blazor Server 元件對應

| VB6 元件 | Blazor Server 元件 | 說明 |
|---------|-------------------|------|
| IEContainer | `<EditForm>` + `<DataGrid>` | 資料容器 |
| IETextBox | `<InputText>`, `<InputDate>`, `<InputNumber>` | 輸入欄位 |
| IEFuncBar | `<NavMenu>` + 按鈕群組 | 功能工具列 |
| IETabs | `<Tabs>` (Blazorise/Bootstrap) | 分頁標籤 |
| ListBox | `<List>` | 清單顯示 |

#### 1.7.2 頁面結構建議

```razor
@page "/pa02"
@inject IAttendanceService AttendanceService
@inject IPermissionService PermissionService

<PageTitle>考勤資料維護</PageTitle>

<EditForm Model="@headerModel" OnValidSubmit="HandleHeaderSave">
    <DataAnnotationsValidator />
    
    <!-- 主檔區域 -->
    <div class="row mb-3">
        <div class="col-md-3">
            <InputText @bind-Value="headerModel.PA_YY" placeholder="年度" />
        </div>
        <div class="col-md-3">
            <EmployeeSelector @bind-Value="headerModel.PA_NO" />
        </div>
        <div class="col-md-3">
            <InputNumber @bind-Value="headerModel.R_PA_RESTA" placeholder="剩餘特休" />
        </div>
        <div class="col-md-3">
            <InputNumber @bind-Value="headerModel.R_PA_RESTJ" placeholder="剩餘病假" />
        </div>
    </div>
    
    <!-- 明細檔區域 -->
    <DataGrid Items="@detailList" TItem="AttendanceDetail">
        <Columns>
            <PropertyColumn Property="@(x => x.PA_DATES)" Title="開始日期" />
            <PropertyColumn Property="@(x => x.PA_TIMES)" Title="開始時間" />
            <PropertyColumn Property="@(x => x.PA_DATEE)" Title="結束日期" />
            <PropertyColumn Property="@(x => x.PA_TYPE)" Title="假別" />
            <PropertyColumn Property="@(x => x.PA_DAY)" Title="天數" />
            <PropertyColumn Property="@(x => x.PA_HOUR)" Title="時數" />
            <PropertyColumn Property="@(x => x.PA_SURE)" Title="確認" />
        </Columns>
    </DataGrid>
    
    <!-- 功能按鈕 -->
    <div class="mt-3">
        <button type="button" @onclick="HandleInsert" class="btn btn-primary">新增</button>
        <button type="button" @onclick="HandleUpdate" class="btn btn-secondary">修改</button>
        <button type="button" @onclick="HandleDelete" class="btn btn-danger">刪除</button>
        <button type="button" @onclick="HandleConfirm" class="btn btn-success">確認</button>
        <button type="button" @onclick="HandleQuery" class="btn btn-info">查詢</button>
    </div>
</EditForm>

<!-- 分頁標籤 -->
<Tabs>
    <Tab Text="考勤資料" IsActive="true">
        <!-- 主表單內容 -->
    </Tab>
    <Tab Text="批次新增">
        <PA02BComponent />
    </Tab>
    <Tab Text="補給一季">
        <PA02EComponent />
    </Tab>
    <Tab Text="補給確認">
        <PA02SComponent />
    </Tab>
    <Tab Text="未確認考勤資料">
        <PA02CComponent />
    </Tab>
</Tabs>
```

#### 1.7.3 服務層設計

```csharp
public interface IAttendanceService
{
    Task<AttendanceHeader> GetHeaderAsync(string paNo, string paYy);
    Task<List<AttendanceDetail>> GetDetailsAsync(string paNo, string paYy);
    Task<AttendanceHeader> SaveHeaderAsync(AttendanceHeader header);
    Task<AttendanceDetail> SaveDetailAsync(AttendanceDetail detail);
    Task DeleteHeaderAsync(string uid);
    Task DeleteDetailAsync(string uid);
    Task<bool> ConfirmAsync(string uid, bool confirm);
    Task<YearHoursSummary> GetYearHoursAsync(string paNo, string paYy);
}
```

---

## 2. PA02B.frm - 批次處理表單

### 2.1 表單概述

**表單名稱**: PA02B  
**表單標題**: 考勤資料維護 (批次新增)  
**表單類型**: 批次處理表單

### 2.2 表單元件清單

#### 2.2.1 容器元件

##### cntPA02D2
- **類型**: IEControls.IEContainer
- **功能**: 批次新增考勤明細
- **資料表**: `iepa02d1`

#### 2.2.2 主要欄位

| 元件名稱 | 欄位名稱 | 說明 | 必填 |
|---------|---------|------|------|
| tx2PA_NO | PA_NO | 員工編號 | ✅ |
| tx2PA_DATES | PA_DATES | 開始日期 | ✅ |
| tx2PA_TIMES | PA_TIMES | 開始時間 | ✅ |
| tx2PA_DATEE | PA_DATEE | 結束日期 | ✅ |
| tx2PA_TIMEE | PA_TIMEE | 結束時間 | ✅ |
| tx2PA_TYPE | PA_TYPE | 假別代碼 | ✅ |
| tx2PA_DAY | PA_DAY | 天數 | ✅ |
| tx2PA_HOUR | PA_HOUR | 時數 | ✅ |
| tx2PA_DD | pa_dd | 每日時數 | ✅ |
| tx2PA_DESC | PA_DESC | 考勤說明 | - |
| tx2PA_SURE | PA_SURE | 確認 | - (預設 Y) |

### 2.3 功能說明

1. **批次新增考勤資料**
   - 可一次新增多筆考勤明細
   - 預設確認狀態為 Y

2. **資料驗證**
   - 日期範圍檢查
   - 假別驗證
   - 天數時數計算

### 2.4 事件處理

#### cntPA02D2_SaveRow
```vb
Private Sub cntPA02D2_SaveRow()
    ' 批次儲存邏輯
    IEC.GetParams = mAPPA02.BatchInsert(IEC.SendParams)
End Sub
```

### 2.5 資料表

- **主要資料表**: `iepa02d1`
- **關聯資料表**: `iepa00h`, `iepasfh`

### 2.6 SQL 語法

```sql
-- 批次新增
INSERT INTO iepa02d1 (pa_no, pa_dates, pa_times, pa_datee, pa_timee, pa_type, pa_day, pa_hour, pa_sure, ...)
VALUES (...)
```

### 2.7 轉換建議

```razor
@page "/pa02b"
<PageTitle>批次新增考勤資料</PageTitle>

<EditForm Model="@batchModel" OnValidSubmit="HandleBatchSave">
    <DataGrid Items="@batchList" TItem="AttendanceDetail" AllowAdd="true" AllowDelete="true">
        <!-- 批次輸入欄位 -->
    </DataGrid>
    
    <button type="submit" class="btn btn-primary">批次儲存</button>
</EditForm>
```

---

## 3. PA02C.frm - 查詢表單

### 3.1 表單概述

**表單名稱**: PA02C  
**表單標題**: 未確認考勤資料  
**表單類型**: 查詢表單

### 3.2 表單元件清單

#### 3.2.1 容器元件

##### cntPA02D2
- **類型**: IEControls.IEContainer
- **功能**: 顯示未確認的考勤明細
- **資料表**: `iepa02d1`
- **查詢條件**: `pa_sure <> 'Y'`

#### 3.2.2 主要欄位

與 PA02B 相同，但為唯讀模式

### 3.3 功能說明

1. **查詢未確認資料**
   - 顯示所有未確認的考勤明細
   - 可進行批次確認

2. **資料篩選**
   - 根據權限條件篩選
   - 可依日期範圍、員工編號篩選

### 3.4 事件處理

#### cntPA02D2_LoadBlock
```vb
Private Sub cntPA02D2_LoadBlock(ByVal LoadMethod As IECONST.tagDBMoveMethod, ICursor As Variant)
    ' 載入未確認資料
    SQL = "SELECT * FROM iepa02d1 WHERE pa_sure <> 'Y' AND [權限條件]"
End Sub
```

### 3.5 SQL 語法

```sql
-- 查詢未確認資料
SELECT * 
FROM iepa02d1 a
LEFT JOIN iepa00h b WITH (nolock) ON a.pa_no = b.pa_no
WHERE a.pa_sure <> 'Y'
  AND [權限條件]
ORDER BY a.pa_dates, a.pa_no
```

### 3.6 轉換建議

```razor
@page "/pa02c"
<PageTitle>未確認考勤資料</PageTitle>

<DataGrid Items="@unconfirmedList" TItem="AttendanceDetail" ReadOnly="true">
    <!-- 顯示欄位 -->
</DataGrid>

<button type="button" @onclick="HandleBatchConfirm" class="btn btn-success">批次確認</button>
```

---

## 4. PA02_S.frm - 確認表單

### 4.1 表單概述

**表單名稱**: PA02_S  
**表單標題**: 補給確認  
**表單類型**: 確認表單

### 4.2 表單元件清單

#### 4.2.1 容器元件

##### cntPA02_S
- **類型**: IEControls.IEContainer
- **功能**: 批次確認考勤資料

#### 4.2.2 主要欄位

| 元件名稱 | 欄位名稱 | 說明 |
|---------|---------|------|
| txhW_DATEL | W_DATEL | 考勤開始日期 |
| txhW_DATEH | W_DATEH | 考勤結束日期 |
| txhPA_NOL | PA_NOL | 員工編號下限 |
| txhPA_NOH | PA_NOH | 員工編號上限 |
| txhPA_TYPEL | PA_TYPEL | 假別下限 |
| txhPA_TYPEH | PA_TYPEH | 假別上限 |

### 4.3 功能說明

1. **批次確認**
   - 根據日期範圍、員工編號範圍、假別範圍批次確認

2. **資料驗證**
   - 日期範圍檢查
   - 員工編號範圍檢查
   - 假別範圍檢查

### 4.4 事件處理

#### cntPA02_S_SaveRow
```vb
Private Sub cntPA02_S_SaveRow()
    ' 批次確認
    IEC.GetParams = mAPPA02.PA02_S(IEC.SendParams)
    
    ' 參數:
    ' W_DATEL: 開始日期
    ' W_DATEH: 結束日期
    ' PA_NOL: 員工編號下限
    ' PA_NOH: 員工編號上限
    ' PA_TYPEL: 假別下限
    ' PA_TYPEH: 假別上限
End Sub
```

### 4.5 SQL 語法

```sql
-- 批次確認
UPDATE iepa02d1
SET pa_sure = 'Y',
    ie_cuser = @CurrentUser,
    ie_cdate = GETDATE()
WHERE pa_dates >= @W_DATEL
  AND pa_dates <= @W_DATEH
  AND pa_no >= @PA_NOL
  AND pa_no <= @PA_NOH
  AND pa_type >= @PA_TYPEL
  AND pa_type <= @PA_TYPEH
  AND pa_sure <> 'Y'
  AND [權限條件]
```

### 4.6 轉換建議

```razor
@page "/pa02s"
<PageTitle>補給確認</PageTitle>

<EditForm Model="@confirmModel" OnValidSubmit="HandleBatchConfirm">
    <div class="row">
        <div class="col-md-6">
            <InputDate @bind-Value="confirmModel.W_DATEL" label="考勤開始日期" />
        </div>
        <div class="col-md-6">
            <InputDate @bind-Value="confirmModel.W_DATEH" label="考勤結束日期" />
        </div>
    </div>
    
    <div class="row">
        <div class="col-md-6">
            <InputText @bind-Value="confirmModel.PA_NOL" label="員工編號下限" />
        </div>
        <div class="col-md-6">
            <InputText @bind-Value="confirmModel.PA_NOH" label="員工編號上限" />
        </div>
    </div>
    
    <button type="submit" class="btn btn-primary">批次確認</button>
</EditForm>
```

---

## 5. PA02_P.frm - 列印表單

### 5.1 表單概述

**表單名稱**: PA02_P  
**表單標題**: 考勤資料列印  
**表單類型**: 報表表單

### 5.2 功能說明

1. **報表列印**
   - 使用 Crystal Reports 列印考勤資料
   - 報表檔案: `IEPA02_P.rpt`

2. **報表參數**
   - 年度
   - 員工編號
   - 日期範圍
   - 工作單號

### 5.3 轉換建議

```razor
@page "/pa02p"
<PageTitle>考勤資料列印</PageTitle>

<ReportViewer ReportName="IEPA02_P" Parameters="@reportParams" />
```

---

## 6. PA02_E.frm - 編輯表單

### 6.1 表單概述

**表單名稱**: PA02_E  
**表單標題**: 補給一季  
**表單類型**: 編輯表單

### 6.2 功能說明

1. **補給處理**
   - 補給特定季度的考勤資料

### 6.3 轉換建議

類似 PA02_S，但用於補給處理

---

## 7. PA02BG.frm - 補班處理表單

### 7.1 表單概述

**表單名稱**: PA02BG  
**表單標題**: 補班處理  
**表單類型**: 補班處理表單

### 7.2 功能說明

1. **補班處理**
   - 處理補班相關的考勤資料
   - 假別代碼: H (補班)

### 7.3 轉換建議

```razor
@page "/pa02bg"
<PageTitle>補班處理</PageTitle>

<!-- 補班處理表單 -->
```

---

## 8. PA03A_PA04.frm - 統計表單

### 8.1 表單概述

**表單名稱**: PA03A_PA04  
**表單標題**: 考勤統計  
**表單類型**: 統計表單

### 8.2 功能說明

1. **考勤統計**
   - 統計各假別的使用情況
   - 顯示年度統計

### 8.3 轉換建議

```razor
@page "/pa03a"
<PageTitle>考勤統計</PageTitle>

<ChartComponent Data="@statisticsData" />
```

---

## 9. PAA7A.frm - 特休處理表單

### 9.1 表單概述

**表單名稱**: PAA7A  
**表單標題**: 特休處理  
**表單類型**: 特休處理表單

### 9.2 功能說明

1. **特休處理**
   - 處理特休相關的考勤資料
   - 假別代碼: A (特休), I (補休)

### 9.3 轉換建議

```razor
@page "/paa7a"
<PageTitle>特休處理</PageTitle>

<!-- 特休處理表單 -->
```

---

## 10. PA_SELECT_WANO.frm - 員工選擇表單

### 10.1 表單概述

**表單名稱**: PA_SELECT_WANO  
**表單標題**: 員工選擇  
**表單類型**: 選擇視窗

### 10.2 功能說明

1. **員工選擇**
   - 提供員工選擇介面
   - 支援多選
   - 權限控制

### 10.3 轉換建議

```razor
@page "/pa-select-wano"
<PageTitle>員工選擇</PageTitle>

<Modal IsOpen="@showModal">
    <DataGrid Items="@employeeList" TItem="Employee" SelectionMode="Multiple">
        <!-- 員工清單 -->
    </DataGrid>
    
    <button type="button" @onclick="HandleSelect" class="btn btn-primary">選擇</button>
</Modal>
```

---

## 11. 轉換檢查清單

### 11.1 元件對應檢查

- [ ] IEContainer → EditForm + DataGrid
- [ ] IETextBox → InputText/InputDate/InputNumber
- [ ] IEFuncBar → NavMenu + 按鈕群組
- [ ] IETabs → Tabs 元件
- [ ] ListBox → List 元件

### 11.2 事件處理檢查

- [ ] CheckIn/CheckOut → OnInput/OnChange
- [ ] SaveRow → OnValidSubmit
- [ ] LoadBlock → OnInitialized/OnParametersSet
- [ ] BeforeAction → OnBeforeRender

### 11.3 資料驗證檢查

- [ ] 日期範圍驗證
- [ ] 時間格式驗證
- [ ] 假別順序驗證
- [ ] 權限驗證

### 11.4 SQL 語法檢查

- [ ] 參數化查詢
- [ ] 權限條件加入
- [ ] NOLOCK 提示處理
- [ ] JOIN 語法轉換

---

**文件版本**: 1.0  
**建立日期**: 2025年  
**最後更新**: 2025年

