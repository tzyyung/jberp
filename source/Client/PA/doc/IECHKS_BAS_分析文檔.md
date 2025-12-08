# IECHKS.BAS 代碼邏輯分析文檔

## 一、檔案概述

### 1.1 檔案位置

- **App Server 端**：`old_system\APSer\BAS\IECHKS.BAS`
- **Client 端**：`old_system\Client\BAS\Iechkc.bas`
- **舊版本**：`old_system\APSer\BAS\OLDBAS\IECHKS.bas`
- **備份版本**：`old_system\APSer\BAS\IECHKS.bas168`

### 1.2 檔案性質

`IECHKS.BAS` 是一個 **包裝模組（Wrapper Module）**，提供統一的介面來呼叫底層的 COM 物件服務。

- **App Server 端**：包裝 `ChkSProc.Chks_1` COM 物件（`IESInterface.CheckS`）
- **Client 端**：包裝 `iechkc.Chkc_1` COM 物件（`IECInterface.CheckC`）

### 1.3 設計模式

採用 **Facade Pattern（外觀模式）**：
- 提供簡化的介面來存取複雜的子系統
- 隱藏底層 COM 物件的實作細節
- 統一錯誤處理機制

---

## 二、App Server 端（IECHKS.BAS）

### 2.1 模組結構

```vb
Attribute VB_Name = "Chks"
Option Explicit

Private Function CObject() As IESInterface.CheckS
    Set CObject = CreateObject("ChkSProc.Chks_1")
End Function
```

### 2.2 主要方法分類

#### 2.2.1 資料查詢方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `GOneValue` | 取得單一欄位值 | `IEs, Field, TableName, KeyList, ValueList` |
| `GFldValue` | 取得多個欄位值（回傳 Recordset） | `IEs, Field, TableName, KeyList, ValueList` |
| `PBValue` | 取得參數值（回傳 Cursor） | `IEs, KeyList` |

**使用範例**（PA02A.cls）：
```vb
' 取得系統參數
PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_RSJ")

' 取得去年剩餘補休
SPABHH = "select pa_restj from iepabhh where pa_no='" & xpa_no & "' and pa_ym='" & x_ym & "/" & 12 & "'"
Set PABHHRset = IEs.OpenRecordSet(SPABHH)
```

#### 2.2.2 日期處理方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `DateAddtion` | 日期加減運算 | `IEs, YMD, mNumber, mDate, ReturnYMD` |
| `DateC` | 日期轉字串 | `IEs, mDate` |
| `DateGet` | 取得日期部分（年/月/日） | `IEs, YMD, mDate` |
| `DateTrns` | 日期格式轉換（西元年轉民國年） | `IEs, DateYMD` |
| `Week` | 取得星期幾 | `IEs, mDate` |
| `MonDays` | 取得月份天數 | `IEs, m_YM` |

**使用範例**（PA02A.cls）：
```vb
' 計算去年12月
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")

' 計算跨年度月份
npe_ym = Chks.DateAddtion(IEs, YM_Month, PASE_RSJ - 1, Mid(xPA_DATES, 1, 4) + "/01/01", "Y,M")
```

#### 2.2.3 字串處理方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `Substr` | 取得子字串（支援中文字元） | `IEs, wStr, wStrStart, wStrLen` |
| `SplitString` | 分割字串 | `Str, Num, SplitChar` |
| `SplitStringNum` | 計算分割後的字串數量 | `Str, SplitChar` |
| `RANGE` | 產生 SQL WHERE 條件（範圍查詢） | `IEs, TEXT1, TEXT2, TEXT3, TEXT4, TEXT7` |

**使用範例**（PA02A.frm）：
```vb
' 取得權限字串的第一個字元
If Chk.Substr(xIEPA_PAST, 1, 1) = " " Then
    ' 處理邏輯
End If

' 產生範圍查詢條件
fwa_nostr = Chk.RANGE("b.wa_no", fwa_nol, fwa_noh, ">=", "<=")
```

#### 2.2.4 數值處理方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `RND` | 四捨五入 | `IEs, Number, Position, wOD_ID` |
| `RND1` | 四捨五入（另一版本） | `IEs, Number, Position, wOD_ID` |
| `QRND` | 四捨五入（含模式） | `IEs, Number, Position, IE_RNDMD` |
| `Round` | 四捨五入（基本版） | `IEs, Number, Position` |
| `CompareNum` | 比較數值（最大/最小） | `IEs, Num_Str, Key` |
| `NumTrns` | 數字轉中文大寫 | `IEs, Code, Number` |

#### 2.2.5 資料確認方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `DoSure` | 確認資料 | `IEs, TableName, KeyList, ValueList, UID, Options, SameTran` |

#### 2.2.6 訊息處理方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `IEMsgText` | 取得訊息文字（多語系） | `IEs, MsgCode, Options, ParaList` |

**使用範例**（PA02A.frm）：
```vb
' 取得訊息文字
lblremk.Caption = Chk.IEMsgText("&M6023", 0)  ' 年度已使用時數

' 顯示錯誤訊息
Chk.IEMsg2 "&M2001", 1, 0, "IEPA02H"  ' 資料被其他使用者鎖定!!
```

#### 2.2.7 其他工具方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `Acda` | 會計日期檢查 | `IEs, mCode, mDate` |
| `ACYM` | 會計年月檢查 | `IEs, W_YY, W_MM` |
| `Clsd` | 結帳日期 | `IEs, mCode, xDate, mPay, ieIE_CHCLOSE, Ta_Chdate` |
| `Dued` | 到期日計算 | `IEs, mCode, xDate, DueDate, mPay, YNValue` |
| `CalcQTY1` | 數量計算 | `IEs, mEL_NO, mUNIT, mQTY` |
| `MtQty` | 單位轉換 | `IEs, mEL_NO, mQTY, mQTY1, mUNIT, mUNIT1` |
| `NoSEQ` | 取得序號 | `IEs, SeqField, TableName, KeyList, ValueList` |
| `AutoNOA` | 自動編號（新增） | `IEs, mSys_Date, mSys_Id, mSys_Code, mTableName, mKeyCode, mKeyValue` |
| `AutoNOD` | 自動編號（刪除） | `IEs, mSys_Date, mSys_Id, mSys_Code, mSys_List` |
| `AutoNOD1` | 自動編號（刪除，陣列版） | `IEs, mSys_Id, mSys_Code, mSys_ListArr` |
| `ReMarks` | 備註處理 | `IEs, FuncKey, Code, OldKey, TableName, NewKey` |
| `RTValue` | 匯率取得 | `IEs, mSys_Odid, mSys_Date, mSys_Id, mSys_Code, mSys_Reid` |
| `TakeUnit` | 取得單位 | `IEs, mEL_NO, UserNeed` |
| `PackRecordset` | 封裝 Recordset | `IEs, RecSet` |
| `Convert` | 資料轉換 | `IEs, Transmit, Receive` |
| `WFGetEditMode` | 取得工作流程編輯模式 | `IEs, pDocNO, pDocLIST` |
| `SQLRND` | SQL 四捨五入 | `IEs, pPBCursor, pAmountFormula, ...` |
| `SQLRND1` | SQL 四捨五入（另一版本） | `IEs, pPBCursor, pAmountFormula, ...` |
| `SetComValue` | 設定 COM 值 | `IEs, ...` |

---

## 三、Client 端（Iechkc.bas）

### 3.1 模組結構

```vb
Attribute VB_Name = "Chk"
Option Explicit

Private Function CObject() As IECInterface.CheckC
    Set CObject = CreateObject("iechkc.Chkc_1")
End Function
```

### 3.2 主要方法分類

Client 端的方法與 App Server 端類似，但有以下差異：

1. **不需要 `IEs` 參數**：Client 端直接操作本地資源
2. **部分方法有額外功能**：
   - `IEMsg2`：自動偵測系統語言
   - `LockTable` / `UnlockTable`：資料表鎖定/解鎖
   - `CompareYMD`：日期比較
   - `OpenWin`：開啟查詢視窗
   - `GetRight`：權限檢查

#### 3.2.1 資料表鎖定方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `LockTable` | 鎖定資料表 | `TableUIDList, ConnectionID` |
| `UnlockTable` | 解鎖資料表 | `TableList, ConnectionID` |

**使用範例**（PA02A.frm）：
```vb
' 鎖定主檔
If Not Chk.LockTable("IEPA02H," & cntPA02H.Value("UID")) Then
    Chk.IEMsg2 "&M2001", 1, 0, "IEPA02H"  ' 資料被其他使用者鎖定!!
End If

' 解鎖主檔
Chk.UnlockTable ("IEPA02H")
```

#### 3.2.2 日期比較方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `CompareYMD` | 比較日期是否在範圍內 | `CompareType, DateA, DateB, DateC` |

**使用範例**（PA02A.frm）：
```vb
' 檢查年度是否在允許範圍內
If Not Chk.CompareYMD(ECT_INAF, cntPA02H.Value("PA_YY"), mSYS_STR, mSYS_END) Then
    Chk.IEMsg2 "&M2077", 2, 0  ' 日期不在允許範圍內!!
End If
```

#### 3.2.3 查詢視窗方法

| 方法名稱 | 功能說明 | 參數 |
|---------|---------|------|
| `OpenWin` | 開啟查詢視窗 | `TitleList, ColumnList, KeyList, ValueList, QueryMethod, SQL, Options, ResultCursor` |

**使用範例**（PA02A.frm）：
```vb
' 開啟年度查詢視窗
Chk.OpenWin "年度", "12", "A.PA_YY ", "", QM_QueryLast, 
    "select a.pa_yy from iepa02h a left join iepa00h b with (nolock) on a.pa_no=b.pa_no where " & xPAST_SQL & TPLEVEL_SQL & "  group by a.pa_yy", 
    0, LocalCursor
```

---

## 四、在 IEPA02 專案中的使用

### 4.1 PA02A.cls（App Server 端）

#### 4.1.1 日期計算

```vb
' 計算去年12月
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")

' 計算跨年度月份
npe_ym = Chks.DateAddtion(IEs, YM_Month, PASE_RSJ - 1, Mid(xPA_DATES, 1, 4) + "/01/01", "Y,M")
```

#### 4.1.2 參數取得

```vb
' 取得補休到期月份設定
PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_RSJ")
```

### 4.2 PA02A.frm（Client 端）

#### 4.2.1 資料表鎖定

```vb
' 鎖定主檔和明細
If Not Chk.LockTable("IEPA02H," & cntPA02H.Value("UID") & ";IEPA02D1," & cntPA02D1.Value("UID")) Then
    Chk.IEMsg2 "&M2001", 1, 0, "IEPA02H,IEPA02D1"
End If
```

#### 4.2.2 日期檢查

```vb
' 檢查日期是否在允許範圍內
If Not Chk.CompareYMD(ECT_INBT, cntPA02D1.Value("PA_DATES"), mSYS_STR, mSYS_END) Then
    Chk.IEMsg2 "&M2077", 2, 0
End If
```

#### 4.2.3 字串處理

```vb
' 取得權限字串的第一個字元
If Chk.Substr(xIEPA_PAST, 1, 1) = " " Then
    ' 處理邏輯
End If

' 取得員工編號（從權限字串）
Chk.Substr(xIEPA_PAST, 2, 5)
```

#### 4.2.4 參數取得

```vb
' 取得系統參數
xiepase_web = Chk.GOneValue("pa_value", "iepaseh", "pa_var", "IEPASE_WEB")
xIEPASF_LIMIT = Chk.GOneValue("pa_value", "iepaszh", "pa_var", "IEPASF_LIMIT")
xIEPA02_BSURE = Chk.GOneValue("pa_value", "iepaszh", "pa_var", "IEPA02_BSURE")
```

#### 4.2.5 日期計算

```vb
' 日期加一天
tx1PA_DATEE.DataText = Chk.DateAddtion(YM_Day, 1, NewValue)

' 取得系統時間
tx1PA_DATES.DataText = txhPA_YY.DataText & Format(Chk.APTime(1), "/mm/dd")
```

#### 4.2.6 範圍查詢

```vb
' 產生範圍查詢條件
fwa_nostr = Chk.RANGE("b.wa_no", fwa_nol, fwa_noh, ">=", "<=")
fdp_nostr = Chk.RANGE("b.dp_no", fdp_nol, fdp_noh, ">=", "<=")
fpa_wlevstr = Chk.RANGE("b.pa_wlev", fpa_wlevl, fpa_wlevh, ">=", "<=")
```

---

## 五、重要方法詳細說明

### 5.1 Substr（字串截取）

**功能**：取得子字串，支援中文字元（DBCS）的正確處理

**參數**：
- `IEs`：ServerData 物件（App Server 端）或省略（Client 端）
- `wStr`：原始字串
- `wStrStart`：起始位置（從 1 開始）
- `wStrLen`：長度（以 Bytes 計算，中文字元佔 2 Bytes）

**實作邏輯**：
1. 將 Unicode 轉換為 DBCS（Double Byte Character Set）
2. 識別中文字元（Byte > 127）
3. 處理中文字元的 HighByte 和 LowByte
4. 避免截斷中文字元
5. 轉回 Unicode

**使用範例**：
```vb
' 取得權限字串的第一個字元
If Chk.Substr(xIEPA_PAST, 1, 1) = " " Then
    ' 空白表示有權限
End If

' 取得員工編號（從權限字串的第 2 個字元開始，長度 5）
pa_no = Chk.Substr(xIEPA_PAST, 2, 5)
```

### 5.2 DateAddtion（日期加減）

**功能**：日期加減運算，支援年、月、日的加減

**參數**：
- `IEs`：ServerData 物件（App Server 端）或省略（Client 端）
- `YMD`：日期單位（`YM_Year`, `YM_Month`, `YM_Day`）
- `mNumber`：加減的數量（正數為加，負數為減）
- `mDate`：基準日期（字串格式：YYYY/MM/DD）
- `ReturnYMD`：回傳格式（"Y"：年, "M"：月, "D"：日, "Y,M"：年月）

**使用範例**：
```vb
' 計算去年12月
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")
' 結果：如果 xPA_DATES = "2024/03/15"，則 x_ym = "2023"

' 計算跨年度月份
npe_ym = Chks.DateAddtion(IEs, YM_Month, PASE_RSJ - 1, Mid(xPA_DATES, 1, 4) + "/01/01", "Y,M")
' 結果：如果 PASE_RSJ = 6，xPA_DATES = "2024/03/15"，則 npe_ym = "2024/06"
```

### 5.3 RANGE（範圍查詢條件產生）

**功能**：產生 SQL WHERE 條件的範圍查詢

**參數**：
- `IEs`：ServerData 物件（App Server 端）或省略（Client 端）
- `TEXT1`：欄位名稱
- `TEXT2`：起始值
- `TEXT3`：結束值
- `TEXT4`：起始比較運算子（預設：">="）
- `TEXT7`：結束比較運算子（預設："<="）

**回傳**：SQL WHERE 條件字串

**使用範例**：
```vb
' 產生範圍查詢條件
fwa_nostr = Chk.RANGE("b.wa_no", fwa_nol, fwa_noh, ">=", "<=")
' 結果：如果 fwa_nol = "001", fwa_noh = "100"，則
' fwa_nostr = " b.wa_no>='001' and b.wa_no<='100' "
```

### 5.4 GOneValue（取得單一欄位值）

**功能**：從資料表取得單一欄位的值

**參數**：
- `IEs`：ServerData 物件（App Server 端）或省略（Client 端）
- `Field`：欄位名稱
- `TableName`：資料表名稱
- `KeyList`：關鍵欄位清單（以逗號分隔）
- `ValueList`：關鍵值清單（以逗號分隔）

**回傳**：欄位值（Variant）

**使用範例**：
```vb
' 取得系統參數
PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_RSJ")
' SQL 等價於：SELECT pa_value FROM iepaseh WHERE pa_var = 'IEPASE_RSJ'

' 取得假別限制時數
mPA_LIMIT = Chk.GOneValue("pa_limit", "iepasfh", "pa_typ", tx1PA_TYPE)
' SQL 等價於：SELECT pa_limit FROM iepasfh WHERE pa_typ = tx1PA_TYPE
```

### 5.5 LockTable / UnlockTable（資料表鎖定）

**功能**：鎖定/解鎖資料表，防止並發修改

**參數**：
- `TableUIDList`：資料表和 UID 清單（格式：`"TableName1,UID1;TableName2,UID2"`）
- `ConnectionID`：連線 ID（預設："Default"）

**回傳**：`Boolean`（成功：True，失敗：False）

**使用範例**：
```vb
' 鎖定主檔
If Not Chk.LockTable("IEPA02H," & cntPA02H.Value("UID")) Then
    Chk.IEMsg2 "&M2001", 1, 0, "IEPA02H"  ' 資料被其他使用者鎖定!!
    Exit Sub
End If

' 鎖定主檔和明細
If Not Chk.LockTable("IEPA02H," & cntPA02H.Value("UID") & ";IEPA02D1," & cntPA02D1.Value("UID")) Then
    Chk.IEMsg2 "&M2001", 1, 0, "IEPA02H,IEPA02D1"
    Exit Sub
End If

' 解鎖
Chk.UnlockTable ("IEPA02H")
Chk.UnlockTable ("IEPA02H,IEPA02D1")
```

---

## 六、與 .NET 遷移的對應關係

### 6.1 方法對應

| VB6 方法 | .NET 對應 | 說明 |
|---------|----------|------|
| `Chks.GOneValue` | `DbContext` 的 LINQ 查詢 | 使用 `FirstOrDefault()` 或 `SingleOrDefault()` |
| `Chks.DateAddtion` | `DateTime.AddYears/Months/Days()` | 使用 `DateTime` 的加減方法 |
| `Chks.DateC` | `DateTime.ToString("yyyy/MM/dd")` | 使用 `ToString()` 格式化 |
| `Chks.Substr` | `string.Substring()` | 注意中文字元處理 |
| `Chks.RANGE` | LINQ `Where` 條件 | 使用 `Where(x => x.Field >= start && x.Field <= end)` |
| `Chk.LockTable` | Entity Framework 的並發控制 | 使用 `ConcurrencyToken` 或 `RowVersion` |
| `Chk.CompareYMD` | `DateTime` 比較 | 使用 `>=` 和 `<=` 運算子 |
| `Chk.IEMsgText` | 資源檔（Resources） | 使用 `.resx` 檔案或多語系資源 |
| `Chk.PBValue` | `IConfiguration` | 使用 `appsettings.json` 或 `IConfiguration` |

### 6.2 實作範例

#### 6.2.1 GOneValue 的 .NET 實作

```csharp
// VB6
PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_RSJ")

// .NET
var paseRsj = await _context.SystemParameters
    .Where(p => p.Var == "IEPASE_RSJ")
    .Select(p => p.Value)
    .FirstOrDefaultAsync();
```

#### 6.2.2 DateAddtion 的 .NET 實作

```csharp
// VB6
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")

// .NET
var baseDate = DateTime.Parse(xPADates);
var lastYear = baseDate.AddYears(-1);
var xYm = lastYear.ToString("yyyy");
```

#### 6.2.3 RANGE 的 .NET 實作

```csharp
// VB6
fwa_nostr = Chk.RANGE("b.wa_no", fwa_nol, fwa_noh, ">=", "<=")

// .NET
var query = _context.Employees
    .Where(e => e.WaNo >= fwaNol && e.WaNo <= fwaNoh);
```

#### 6.2.4 LockTable 的 .NET 實作

```csharp
// VB6
If Not Chk.LockTable("IEPA02H," & cntPA02H.Value("UID")) Then
    ' 處理鎖定失敗
End If

// .NET
// 使用 Entity Framework 的並發控制
// 在 Entity 中定義 ConcurrencyToken
public class AttendanceHeader
{
    [Timestamp]
    public byte[] RowVersion { get; set; }
}

// 更新時會自動檢查 RowVersion
try
{
    await _context.SaveChangesAsync();
}
catch (DbUpdateConcurrencyException)
{
    // 處理並發衝突
}
```

---

## 七、相關檔案

### 7.1 核心檔案

- `old_system\APSer\BAS\IECHKS.BAS`：App Server 端包裝模組
- `old_system\Client\BAS\Iechkc.bas`：Client 端包裝模組
- `old_system\APSer\ChkProc\CHKS.cls`：App Server 端實作類別（部分邏輯）

### 7.2 COM 物件

- `ChkSProc.Chks_1`：App Server 端 COM 物件（`IESInterface.CheckS`）
- `iechkc.Chkc_1`：Client 端 COM 物件（`IECInterface.CheckC`）

### 7.3 使用 IECHKS 的檔案

- `old_system\Client\PA\LD001\PA02A.cls`：考勤主檔業務邏輯
- `old_system\Client\PA\PA02a.frm`：考勤主檔畫面
- `old_system\ASPer\PA\PA02a.cls`：App Server 端考勤主檔服務

---

## 八、注意事項

### 8.1 中文字元處理

`Substr` 方法需要特別注意中文字元的處理：
- 中文字元在 DBCS 中佔 2 Bytes
- 避免截斷中文字元（會造成亂碼）
- 在 .NET 遷移時，使用 `string.Substring()` 即可（.NET 內部使用 Unicode）

### 8.2 日期格式

系統使用 `YYYY/MM/DD` 格式：
- VB6：字串格式
- .NET：使用 `DateTime` 型別，格式化時使用 `ToString("yyyy/MM/dd")`

### 8.3 錯誤處理

所有方法都包含錯誤處理機制：
- App Server 端：使用 `IEs.ErrorHandle`
- Client 端：使用 `IEc.ErrorHandle`

### 8.4 並發控制

資料表鎖定機制：
- VB6：使用 `LockTable` / `UnlockTable`
- .NET：使用 Entity Framework 的 `ConcurrencyToken` 或 `RowVersion`

---

**文檔版本**：1.0  
**建立日期**：2024/12/29  
**最後更新**：2024/12/29

