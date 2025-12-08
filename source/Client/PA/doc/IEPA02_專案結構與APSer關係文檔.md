# IEPA02 專案結構與 APSer 關係文檔

## 一、專案結構概述

### 1.1 專案群組（IEPA02.vbg）

IEPA02.vbg 是考勤主檔管理系統的專案群組，包含以下子專案：

```
IEPA02.vbg
├── IEPA02.vbp (Client 端主專案)
├── APPA02.vbp (App Server 主專案)
├── APPA02_P.vbp (App Server 列印專案)
├── APPAA7.vbp (App Server 相關專案)
├── APPABG.vbp (App Server 相關專案)
├── APPAA5.vbp (App Server 年度設定專案)
└── APSELECT_WANO_PA.vbp (App Server 員工選擇專案)
```

### 1.2 專案路徑

- **Client 端**：`old_system\Client\PA\`
- **App Server 端**：`old_system\APSer\PA\`

---

## 二、Client 端檔案結構

### 2.1 主要畫面檔案

#### 2.1.1 PA02a.frm（考勤主檔主畫面）
- **路徑**：`Client\PA\PA02a.frm`
- **功能**：考勤主檔的輸入、查詢、確認、列印
- **主要元件**：
  - `cntPA02H`：主檔容器（年度、員工編號、剩餘特休、剩餘補休）
  - `cntPA02D1`：明細容器（請假記錄）
  - `IEFuncBar1`：工具列
  - `tabPA02`：標籤頁（明細、統計、確認等）
  - `lstPA02D1`：年度統計清單

#### 2.1.2 PA02B.frm（批次處理畫面）
- **路徑**：`Client\PA\PA02B.frm`
- **功能**：批次處理考勤資料

#### 2.1.3 PA02C.frm（查詢畫面）
- **路徑**：`Client\PA\PA02C.frm`
- **功能**：考勤資料查詢

#### 2.1.4 PA02_E.frm（錯誤處理畫面）
- **路徑**：`Client\PA\PA02_E.frm`
- **功能**：錯誤訊息顯示

#### 2.1.5 PA02_P.frm（列印畫面）
- **路徑**：`Client\PA\PA02_P.frm`
- **功能**：報表列印

### 2.2 主要類別檔案

#### 2.2.1 PA02A.cls（Client 端業務邏輯類別）
- **路徑**：`Client\PA\LD001\PA02A.cls`
- **功能**：處理假別、請假、補休、特休相關的計算邏輯
- **主要方法**：
  - `getdays`：計算可請假時數和已使用時數
  - 處理特休（A）、補休（J）、病假（E）、事假（H）、產假（I）等假別

#### 2.2.2 PA_CHKC.cls（Client 端假別檢查類別）
- **路徑**：`Client\PA\PAPUB\PA_CHKC.cls`
- **功能**：Client 端的假別相關檢查邏輯

#### 2.2.3 PA_CHKs.cls（Server 端假別檢查類別）
- **路徑**：`Client\PA\PAPUB\PA_CHKs.cls`
- **功能**：Server 端的假別相關檢查邏輯
- **主要方法**：
  - `PAA5_E1`：取得年度特休可請假時數和已使用時數
  - `PAA5_E2`：取得年度特休可請假時數和已使用時數（僅已確認）
  - `GET_AMT`：取得假別相關金額
  - `GET_AMT1`：取得假別相關金額（另一版本）
  - `PA04_L`：計算請假時數
  - `GET_PEC4`：取得請假記錄

---

## 三、App Server 端檔案結構

### 3.1 主要類別檔案

#### 3.1.1 PA02a.cls（App Server 主類別）
- **路徑**：`APSer\PA\PA02a.cls`
- **功能**：提供 Client 端呼叫的服務方法
- **主要方法**：
  - `GetData`：取得主檔和明細資料
  - `GetDatad1`：取得明細資料
  - `Update`：更新主檔
  - `UpdateD1`：更新明細
  - `Delete`：刪除主檔
  - `DeleteD1`：刪除明細
  - `Sure`：確認明細
  - `getdays`：計算可請假時數和已使用時數
  - `pa02_YearHours`：取得年度統計時數

### 3.2 相關專案

#### 3.2.1 APPAA5.vbp（年度設定專案）
- **功能**：處理年度設定相關邏輯
- **相關資料表**：`iepaa5d1`（年度設定檔）

#### 3.2.2 APPAA7.vbp（相關專案）
- **功能**：處理其他考勤相關邏輯

#### 3.2.3 APPABG.vbp（相關專案）
- **功能**：處理其他考勤相關邏輯

---

## 四、假別、請假、補休、特休相關邏輯

### 4.1 假別代碼說明

| 假別代碼 | 假別名稱 | 說明 |
|---------|---------|------|
| A | 特休 | 特別休假 |
| J | 補休 | 補假（補班後的補休） |
| E | 病假 | 病假 |
| H | 事假 | 事假 |
| I | 產假 | 產假 |
| 其他 | 其他假別 | 依系統設定 |

### 4.2 特休（A）計算邏輯

#### 4.2.1 計算流程

**位置**：`Client\PA\LD001\PA02A.cls` 的 `getdays` 方法

**步驟 1：取得年度特休資料**
```vb
' 呼叫 PAA5_E1 取得年度特休可請假時數和已使用時數
x_str = mpa_chks.PAA5_E1(IEs, xPA_DATES, xpa_no)
' 格式：AB{可請假時數}CD{已使用時數}N{其他}
XPA_LDAY = Val(Mid(x_str, x_dot1, x_dot2))  ' 可請假時數
XPA_DAY = Val(Mid(x_str, x_dot1, x_dot2))   ' 已使用時數
```

**步驟 2：檢查是否有年度設定（iepaa5d1）**
```vb
' 如果有年度設定，需要考慮跨年度邏輯
Sprn_f = "select * from iepaa5d1 where pa_dates<='" & xPA_DATES & "' and pa_datee>='" & xPA_DATES & "' and pa_no='" & xpa_no & "'"
```

**步驟 3：計算跨年度特休**
```vb
' 如果有跨年度設定（PASE_RSJ > 0）
If Val(PASE_RSJ) > 0 And PAA5D1.Value("pa_yme") <> "" Then
    npe_ym = PAA5D1.Value("pa_yme")  ' 特休到期日
    
    ' 當年度已使用時數
    Sprn_f = "Select sum(pa_dd*pa_day+pa_hour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_sure='Y' and pa_dates>='" & npe_ym & "' and pa_dates<='" & wpe_ym & "' and pa_type='A'"
    XPA_DAY = prn_f.Value(0)
    
    ' 去年剩餘特休時數
    XPA_LDAY1 = PAA5D1.Value("pa_lhour")
    
    ' 跨年度已使用時數
    Sprn_f = "select sum(pa_day*pa_dd+pa_hour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_sure='Y' and pa_dates>='" & PAA5D1.Value("pa_dates") & "' and pa_datee<='" & npe_ym & "' and pa_type='A'"
    XPA_DAY1 = prn_f.Value(0)
End If
```

**步驟 4：計算剩餘特休**
```vb
' 扣除去年剩餘特休（如果有的話）
XPA_LDAY = XPA_LDAY - XPA_LDAY1
```

**SQL 查詢邏輯（App Server）**：
```sql
-- 總特休時數
select sum(pa_lday) from iepa02d1 
where pa_no='...' and pa_type='A' and substring(pa_dates,1,4)='...'

-- 已使用特休時數
select sum(pa_day+pa_hour/pa_dd) from iepa02d1 
where pa_no='...' and pa_type='A' and substring(pa_dates,1,4)='...'
```

#### 4.2.2 相關資料表

- **iepa02d1**：考勤明細檔
  - `pa_lday`：可請假(天/時)數
  - `pa_day`：請假天數
  - `pa_hour`：請假時數
  - `pa_dd`：每日時數
  - `pa_allhour`：總時數（= pa_day * pa_dd + pa_hour）

- **iepaa5d1**：年度設定檔
  - `pa_dates`：年度開始日期
  - `pa_datee`：年度結束日期
  - `pa_yme`：特休到期日
  - `pa_lhour`：去年剩餘特休時數

- **iepasfh**：假別設定檔
  - `pa_typ`：假別代碼
  - `pa_name`：假別名稱
  - `pa_limit`：假別限制時數
  - `pa_dd`：每日時數

### 4.3 補休（J）計算邏輯

#### 4.3.1 計算流程

**位置**：`Client\PA\LD001\PA02A.cls` 的 `getdays` 方法

**步驟 1：檢查客戶設定**
```vb
' 檢查是否為特殊客戶（如 MK002）
If wIE_CUSTNAME = "MK002" Then
    ' 特殊邏輯
Else
    ' 一般邏輯
End If
```

**步驟 2：取得補休累積時數（iepa03d1）**
```vb
' 從考勤統計檔取得補休累積時數
Sprn_f = "select sum(pa_hour) from iepa03d1 where pa_no='" & xpa_no & "' and pa_ym>='" & Mid(xPA_DATES, 1, 4) & "/01" & "' and pa_rest='Y' and pa_sure='Y'"
XPA_LDAY = prn_f.Value(0)  ' 總補休時數
```

**步驟 3：取得去年剩餘補休（iepabhh）**
```vb
' 從人事異動年度檔取得去年12月剩餘補休
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")
SPABHH = "select pa_restj from iepabhh where pa_no='" & xpa_no & "' and pa_ym='" & x_ym & "/" & 12 & "'"
XPA_LDAY1 = PABHHRset.Value(0)  ' 去年剩餘補休時數
```

**步驟 4：計算已使用補休時數**
```vb
' 計算當年度已使用補休時數
Sprn_f = "select sum(pa_day*pa_dd+pa_hour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_ym<='" & npe_ym & "' and pa_ym>='" & Mid(xPA_DATES, 1, 4) & "/01' and pa_type='J' and pa_sure='Y'"
XPA_DAY = prn_f.Value(0)  ' 已使用補休時數

' 計算跨年度已使用補休時數
Sprn_f = "select sum(pa_day*pa_dd+pa_hour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_ym>'" & npe_ym & "' and pa_ym<='" & Mid(xPA_DATES, 1, 7) & "' and pa_type='J' and pa_sure='Y'"
XPA_DAY1 = prn_f.Value(0)  ' 跨年度已使用補休時數
```

**步驟 5：計算剩餘補休**
```vb
' 剩餘補休 = 總補休時數 + 去年剩餘補休 - 已使用補休時數
剩餘補休 = XPA_LDAY + XPA_LDAY1 - XPA_DAY - XPA_DAY1
```

#### 4.3.2 相關資料表

- **iepa03d1**：考勤統計檔
  - `pa_hour`：補休累積時數
  - `pa_rest`：補休標記（Y：補休, S：補班）
  - `pa_sure`：確認狀態

- **iepabhh**：人事異動年度檔
  - `pa_restj`：去年12月剩餘補休時數

- **iepa02d1**：考勤明細檔
  - `pa_type = 'J'`：補休假別
  - `pa_sure = 'Y'`：已確認

### 4.4 病假（E）、事假（H）、產假（I）計算邏輯

#### 4.4.1 計算流程

**位置**：`Client\PA\LD001\PA02A.cls` 的 `getdays` 方法

**SQL 查詢**：
```sql
-- 可請假時數和已使用時數
select sum(pa_lday),sum(pa_day+pa_hour/pa_dd) from iepa02d1 
where pa_no='...' and pa_type='E' (或 'H' 或 'I') 
and substring(pa_dates,1,4)='...'
```

**邏輯**：
```vb
If Not prn_f.EOF Then
    XPA_LDAY = prn_f.Value(0)  ' 可請假時數
    XPA_DAY = prn_f.Value(1)    ' 已使用時數（天數）
Else
    ' 如果沒有記錄，從假別設定檔取得限制時數
    Sprn_f = "select sum(pa_limit) from iepasfh where pa_typ='" & xPA_TYPE & "'"
    XPA_LDAY = prn_f.Value(0)
    XPA_DAY = 0
End If
```

---

## 五、App Server 與 Client 端的互動

### 5.1 資料取得流程

```
Client 端 (PA02a.frm)
    ↓
呼叫 App Server (PA02a.cls)
    ↓
GetData / GetDatad1 方法
    ↓
查詢資料庫
    ↓
回傳 Cursor 給 Client
    ↓
Client 端顯示資料
```

### 5.2 資料更新流程

```
Client 端 (PA02a.frm)
    ↓
使用者輸入資料
    ↓
呼叫 App Server (PA02a.cls)
    ↓
Update / UpdateD1 方法
    ↓
更新資料庫
    ↓
回傳結果給 Client
    ↓
Client 端更新顯示
```

### 5.3 計算邏輯流程

```
Client 端 (PA02a.frm)
    ↓
使用者選擇假別
    ↓
呼叫 App Server (PA02a.cls)
    ↓
getdays 方法
    ↓
呼叫 PA_CHKs.PAA5_E1 (特休)
或
直接查詢資料庫 (其他假別)
    ↓
計算可請假時數和已使用時數
    ↓
回傳結果給 Client
    ↓
Client 端顯示剩餘時數
```

---

## 六、主要方法說明

### 6.1 App Server 方法（PA02a.cls）

#### 6.1.1 GetData
**功能**：取得主檔和明細資料
**參數**：
- `LoadMethod`：載入方法（首筆、上一筆、下一筆、末筆）
- `ValueList`：關鍵值清單
- `xIEPA_PAST`：權限設定

**回傳**：
- `PA02H`：主檔 Cursor
- `PA02D1`：明細 Cursor
- `pa02d11`：年度統計 Cursor

#### 6.1.2 GetDatad1
**功能**：取得明細資料
**參數**：
- `LoadMethod`：載入方法
- `ValueList`：關鍵值清單
- `LinkKey`：員工編號
- `LinkKey1`：年度

**回傳**：
- `PA02D1`：明細 Cursor

#### 6.1.3 Update
**功能**：更新主檔
**參數**：
- `Cursor`：主檔資料

**回傳**：
- `UID`：更新後的 UID

#### 6.1.4 UpdateD1
**功能**：更新明細
**參數**：
- `Cursor`：明細資料
- `xIEPA_PAST`：權限設定

**回傳**：
- `UID`：更新後的 UID
- `PA_USER`：申請人員
- `wPA_WKLIST`：工作日清單

#### 6.1.5 Delete
**功能**：刪除主檔
**參數**：
- `UID`：主檔 UID
- `LinkKey`：員工編號
- `LinkKey1`：年度

**回傳**：
- `SureYN`：是否有已確認的明細（Y/N）

#### 6.1.6 DeleteD1
**功能**：刪除明細
**參數**：
- `UID`：明細 UID
- `LinkKey`：員工編號
- `LinkKey1`：年度

#### 6.1.7 Sure
**功能**：確認明細
**參數**：
- `UIDList`：明細 UID 清單
- `LinkKey`：員工編號
- `LinkKey1`：年度

#### 6.1.8 getdays
**功能**：計算可請假時數和已使用時數
**參數**：
- `xPA_TYPE`：假別代碼
- `xPA_DATES`：日期
- `xpa_no`：員工編號

**回傳**：
- `xpa_lday`：可請假時數
- `xpa_day`：已使用時數（天數）
- `xpa_lday1`：去年剩餘時數（特休/補休）
- `xpa_day1`：跨年度已使用時數

#### 6.1.9 pa02_YearHours
**功能**：取得年度統計時數
**參數**：
- `wpa_no`：員工編號
- `wpa_yy`：年度

**回傳**：
- `pa02d11`：年度統計 Cursor（假別、名稱、時數）

### 6.2 Client 端方法（PA02A.cls）

#### 6.2.1 getdays
**功能**：計算可請假時數和已使用時數（Client 端版本）
**說明**：與 App Server 的 `getdays` 方法邏輯相同，但直接在 Client 端執行

### 6.3 PA_CHKs 方法

#### 6.3.1 PAA5_E1
**功能**：取得年度特休可請假時數和已使用時數
**參數**：
- `IEs`：ServerData 物件
- `xPA_DATES`：日期
- `xpa_no`：員工編號

**回傳**：
- 字串格式：`AB{可請假時數}CD{已使用時數}N{其他}`

**SQL 查詢**：
```sql
-- 從 iepa02d1 取得特休資料
select sum(pa_lday),sum(pa_day+pa_hour/pa_dd) from iepa02d1 
where pa_no='...' and pa_type='A' and substring(pa_dates,1,4)='...'
```

#### 6.3.2 PAA5_E2
**功能**：取得年度特休可請假時數和已使用時數（僅已確認）
**說明**：與 `PAA5_E1` 相同，但只計算已確認的記錄（`pa_sure='Y'`）

#### 6.3.3 PA04_L
**功能**：計算請假時數
**參數**：
- `IEs`：ServerData 物件
- `wpa_no`：員工編號
- `wpa_shift`：班別
- `wpe_code`：上下班代碼
- `wpa_dates`：開始日期
- `wpa_times`：開始時間
- `wpa_datee`：結束日期
- `wpa_timee`：結束時間
- `wpa_type`：假別

**回傳**：
- `wpa_day`：請假天數
- `wpa_hour`：請假時數

---

## 七、資料表關聯

### 7.1 主要資料表

```
iepa02h (考勤主檔)
    ├── PA_YY (年度)
    ├── PA_NO (員工編號)
    └── UID (主鍵)

iepa02d1 (考勤明細檔)
    ├── UID (主鍵)
    ├── PA_NO (員工編號) -> iepa00h.PA_NO
    ├── PA_DATES (開始日期)
    ├── PA_TIMES (開始時間)
    ├── PA_TYPE (假別) -> iepasfh.PA_TYP
    ├── PA_DAY (天數)
    ├── PA_HOUR (時數)
    ├── PA_DD (每日時數)
    ├── PA_LDAY (可請假時數)
    ├── PA_ALLHOUR (總時數)
    └── PA_SURE (確認狀態)

iepa03d1 (考勤統計檔)
    ├── UID (主鍵)
    ├── PA_NO (員工編號) -> iepa00h.PA_NO
    ├── PA_YM (年月)
    ├── PA_HOUR (時數)
    ├── PA_REST (補休標記)
    └── PA_SURE (確認狀態)

iepabhh (人事異動年度檔)
    ├── UID (主鍵)
    ├── PA_NO (員工編號) -> iepa00h.PA_NO
    ├── PA_YM (年月)
    └── PA_RESTJ (剩餘補休時數)

iepaa5d1 (年度設定檔)
    ├── UID (主鍵)
    ├── PA_NO (員工編號) -> iepa00h.PA_NO
    ├── PA_DATES (年度開始日期)
    ├── PA_DATEE (年度結束日期)
    ├── PA_YME (特休到期日)
    └── PA_LHOUR (去年剩餘特休時數)

iepasfh (假別設定檔)
    ├── PA_TYP (假別代碼) - 主鍵
    ├── PA_NAME (假別名稱)
    ├── PA_LIMIT (限制時數)
    └── PA_DD (每日時數)

iepa00h (員工主檔)
    ├── PA_NO (員工編號) - 主鍵
    └── PA_NAME (員工姓名)
```

### 7.2 資料表關聯圖

```
iepa00h (員工)
    │
    ├── iepa02h (考勤主檔)
    │       │
    │       └── iepa02d1 (考勤明細檔)
    │               │
    │               └── iepasfh (假別設定檔)
    │
    ├── iepa03d1 (考勤統計檔)
    │
    ├── iepabhh (人事異動年度檔)
    │
    └── iepaa5d1 (年度設定檔)
```

---

## 八、遷移到 .NET 的對應關係

### 8.1 專案對應

| VB6 專案 | .NET 對應 |
|---------|----------|
| IEPA02.vbp (Client) | BlazorApp1 (Blazor Server) |
| APPA02.vbp (App Server) | BlazorApp1.Application (Services) |
| PA02a.cls (App Server) | AttendanceService.cs |
| PA02A.cls (Client) | AttendanceManagement.razor |
| PA_CHKs.cls | AttendanceRepository.cs (部分邏輯) |

### 8.2 方法對應

| VB6 方法 | .NET 對應 |
|---------|----------|
| GetData | GetAllAttendanceHeadersAsync |
| GetDatad1 | GetAttendanceDetailsAsync |
| Update | SaveAttendanceHeaderAsync |
| UpdateD1 | SaveAttendanceDetailAsync |
| Delete | DeleteAttendanceHeaderAsync |
| DeleteD1 | DeleteAttendanceDetailAsync |
| Sure | ConfirmAttendanceDetailsAsync |
| getdays | CalculateRemainingSpecialLeaveAsync / CalculateRemainingSickLeaveAsync |
| pa02_YearHours | GetYearlyStatisticsAsync |

### 8.3 資料表對應

| VB6 資料表 | .NET Entity | 說明 |
|-----------|------------|------|
| iepa02h | AttendanceHeader | 考勤年度主檔 |
| iepa02d1 | AttendanceDetail | 考勤明細檔 |
| iepa03d1 | AttendanceStatistics | 考勤統計檔 |
| iepabhh | EmployeeYearlyRecord | 人事異動年度檔（包含 pa_resta、pa_restj） |
| iepaa5d1 | YearSetting | 年度設定檔（特休年度設定） |
| iepasfh | LeaveType | 假別設定檔 |
| iepa00h | Employee | 員工基本資料 |
| iepameh | PermissionSetting | 權限設定檔 |

---

## 九、重要邏輯說明

### 9.1 剩餘特休計算邏輯

**VB6 邏輯**：
1. 呼叫 `PAA5_E1` 取得年度特休資料
2. 檢查是否有年度設定（`iepaa5d1`）
3. 如果有跨年度設定，計算跨年度特休
4. 扣除去年剩餘特休

**SQL 查詢**：
```sql
-- 總特休時數
select sum(pa_lday) from iepa02d1 
where pa_no='...' and pa_type='A' and substring(pa_dates,1,4)='...'

-- 已使用特休時數
select sum(pa_day+pa_hour/pa_dd) from iepa02d1 
where pa_no='...' and pa_type='A' and substring(pa_dates,1,4)='...'
```

**注意事項**：
- `sum(pa_day+pa_hour/pa_dd)` 的結果是天數，需要轉換為時數
- 轉換方式：`sum((pa_day + pa_hour/pa_dd) * pa_dd) = sum(pa_allhour)`
- 不過濾 `pa_sure` 條件（計算所有記錄）

### 9.2 剩餘補休計算邏輯

**VB6 邏輯**：
1. 從 `iepa03d1` 取得補休累積時數
2. 從 `iepabhh` 取得去年剩餘補休
3. 從 `iepa02d1` 取得已使用補休時數
4. 計算：剩餘補休 = 總補休 + 去年剩餘 - 已使用

**SQL 查詢**：
```sql
-- 總補休時數
select sum(pa_hour) from iepa03d1 
where pa_no='...' and pa_rest IN ('Y','S') and pa_sure='Y' 
and substring(pa_ym,1,4)='...'

-- 去年剩餘補休
select pa_restj from iepabhh 
where pa_no='...' and pa_ym='.../12'

-- 已使用補休時數
select sum(pa_allhour) from iepa02d1 
where pa_no='...' and pa_type='J' and pa_sure='Y' 
and substring(pa_dates,1,4)='...'
```

**注意事項**：
- 只計算已確認的記錄（`pa_sure='Y'`）
- 需要考慮跨年度邏輯（`PASE_RSJ`）

### 9.3 假別計算方式

**假別單位（pa_unit1）**：
- A：15分鐘為單位
- B：半小時為單位
- C：1小時為單位
- D：半日為單位
- E：1日為單位
- F：四捨五入到小數點後2位

**時數調整邏輯**：
根據 `pa_unit1` 的值，系統會自動調整輸入的時數，確保符合假別的計算規則。

---

## 十、參考資料

### 10.1 相關檔案清單

**Client 端**：
- `Client\PA\PA02a.frm`：主畫面
- `Client\PA\LD001\PA02A.cls`：Client 端業務邏輯
- `Client\PA\PAPUB\PA_CHKC.cls`：Client 端假別檢查
- `Client\PA\PAPUB\PA_CHKs.cls`：Server 端假別檢查

**App Server 端**：
- `APSer\PA\PA02a.cls`：App Server 主類別
- `APSer\PA\APPA02.vbp`：App Server 專案

**資料表**：
- `iepa02h`：考勤主檔
- `iepa02d1`：考勤明細檔
- `iepa03d1`：考勤統計檔
- `iepabhh`：人事異動年度檔
- `iepaa5d1`：年度設定檔
- `iepasfh`：假別設定檔
- `iepa00h`：員工主檔

### 10.2 相關文檔

- `PA02a_frm_文檔說明.md`：PA02a.frm 畫面文檔
- `IEPA02_UI_SQL欄位對應文檔.md`：UI 與 SQL 欄位對應說明
- `IECHKS_BAS_分析文檔.md`：IECHKS.BAS 代碼邏輯分析文檔
- `IEServer_核心架構與功能調用文檔.md`：IEServer 核心架構與功能調用文檔

---

**文檔版本**：1.3  
**建立日期**：2024/12/29  
**最後更新**：2024年

**更新記錄**：
- v1.3 (2024): 更新 Entity 對應表，確認 YearSetting 已建立
- v1.2 (2024/12/29): 初始版本

