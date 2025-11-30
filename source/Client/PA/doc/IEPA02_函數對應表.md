# IEPA02 函數對應表
## VB6 到 C# 轉換參考

---

## 1. 通用工具函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `GOneValue` | BAS/Iechkc.bas:231 | `DataService.GetOneValueAsync` | 取得單一欄位值 |
| `GFldValue` | BAS/Iechkc.bas:217 | `DataService.GetFieldValuesAsync<T>` | 取得多個欄位值 |
| `IsRecordExist` | BAS/Iechkc.bas:311 | `DataService.IsRecordExistAsync` | 檢查記錄是否存在 |
| `NoSEQ` | BAS/Iechkc.bas:442 | `SequenceService.GetNextSequenceAsync` | 產生序號 |
| `DoSure` | BAS/Iechkc.bas:175 | `DataService.ConfirmRecordAsync` | 資料確認 |
| `LockTable` | BAS/Iechkc.bas:386 | `LockService.LockTableAsync` | 鎖定資料表 |
| `UnlockTable` | BAS/Iechkc.bas:596 | `LockService.UnlockTableAsync` | 解除鎖定 |
| `OpenWin` | BAS/Iechkc.bas:456 | `QueryWindowService.OpenAsync` | 開啟查詢視窗 |
| `PBValue` | BAS/Iechkc.bas:470 | `ParameterService.GetParameterValueAsync` | 取得參數值 |

---

## 2. 日期時間處理函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `DateC` | BAS/Iechkc.bas:147 | `DateTimeHelper.ToString` | 日期轉字串 |
| `DateGet` | BAS/Iechkc.bas:161 | `DateTimeHelper.GetPart` | 取得日期部分 |
| `DateAddtion` | BAS/Iechkc.bas:133 | `DateTimeHelper.Add` | 日期加減 |
| `DateTrns` | BAS/Iechkc.bas:358 | `DateTimeHelper.ConvertFormat` | 日期格式轉換 |
| `CompareYMD` | BAS/Iechkc.bas:119 | `DateTimeHelper.Compare` | 日期比較 |
| `MonDays` | BAS/Iechkc.bas:400 | `DateTimeHelper.GetMonthDays` | 取得月份天數 |
| `Week` | BAS/Iechkc.bas:668 | `DateTimeHelper.GetWeek` | 取得週數 |
| `APTime` | BAS/Iechkc.bas:685 | `DateTimeHelper.GetServerTime` | 取得伺服器時間 |

---

## 3. 字串處理函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `SplitString` | BAS/Iechkc.bas:782 | `StringHelper.Split` | 分割字串 |
| `SplitStringNum` | BAS/Iechkc.bas:809 | `StringHelper.GetSplitCount` | 計算分割數量 |
| `Substr` | BAS/Iechkc.bas:915 | `StringHelper.Substring` | 字串截取 (支援中文) |
| `FixStr` | BAS/Iechkc.bas:203 | `StringHelper.FixLength` | 固定長度字串 |
| `RANGE` | BAS/Iechkc.bas:867 | `SqlHelper.BuildRangeCondition` | 產生 SQL 範圍條件 |
| `CompareNum` | BAS/Iechkc.bas:830 | `NumberHelper.Compare` | 數值比較 |

---

## 4. 數值計算函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `RND` | BAS/Iechkc.bas:526 | `NumberHelper.Round` | 四捨五入 |
| `RND1` | BAS/Iechkc.bas:638 | `NumberHelper.Round1` | 四捨五入 (另一種方式) |
| `Round` | BAS/Iechkc.bas:540 | `NumberHelper.Round` | 四捨五入 |
| `QRND` | BAS/Iechkc.bas:484 | `NumberHelper.QuantizeRound` | 量化四捨五入 |
| `NumTrns` | BAS/Iechkc.bas:342 | `NumberHelper.ConvertFormat` | 數值格式轉換 |
| `CalcQTY1` | BAS/Iechkc.bas:60 | `QuantityHelper.Calculate` | 數量計算 |
| `MtQty` | BAS/Iechkc.bas:428 | `QuantityHelper.Convert` | 數量轉換 |

---

## 5. 資料驗證函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `CHK_ID` | PA_CHKC.CLS:133 | `ValidationHelper.ValidateIdNumber` | 身份證字號驗證 |
| `IsTime` | PA_CHKC.CLS:99 | `ValidationHelper.IsValidTime` | 時間格式驗證 |
| `Betw` | PA_CHKC.CLS:85 | `ValidationHelper.IsBetween` | 範圍檢查 |
| `ID` | BAS/Iechkc.bas:624 | `ValidationHelper.ValidateId` | ID 驗證 |

---

## 6. 權限控制函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `Chk_PARight` | PA_CHKC.CLS:17 | `PermissionService.CheckPersonnelPermissionAsync` | 檢查人事權限 |
| `GetRight` | BAS/Iechkc.bas:1049 | `PermissionService.GetRightAsync` | 取得權限 |

---

## 7. 工作流程函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `WorkFlow` | ChkcWF1.bas:11 | `WorkflowService.ProcessAsync` | 處理工作流程 |
| `CreateWF` | ChkcWF1.bas:28 | `WorkflowService.CreateAsync` | 建立工作流程 |
| `WFQuery` | ChkcWF1.bas:45 | `WorkflowService.QueryAsync` | 查詢工作流程 |
| `SendMail` | ChkcWF1.bas:79 | `WorkflowService.SendMailAsync` | 發送郵件 |
| `SendVerify` | ChkcWF1.bas:62 | `WorkflowService.SendVerifyAsync` | 發送驗證 |
| `WFQueryRun` | BAS/Iechkc.bas:1147 | `WorkflowService.QueryRunAsync` | 執行工作流程查詢 |
| `WFGetEditMode` | BAS/Iechkc.bas:1182 | `WorkflowService.GetEditModeAsync` | 取得編輯模式 |
| `WorkFlow` (PA) | mdlChkcPA1.bas:15 | `AttendanceWorkflowService.ProcessAsync` | PA 工作流程處理 |
| `cwk_getdays` | mdlChkcPA1.bas:130 | `AttendanceService.CalculateDaysAsync` | 計算考勤天數 |
| `cwk_gethour` | mdlChkcPA1.bas:148 | `AttendanceService.GetHoursAsync` | 取得考勤時數 |

---

## 8. 訊息處理函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `IEMsg2` | BAS/Iechkc.bas:260 | `MessageService.ShowAsync` | 顯示訊息 |
| `IEMsgText` | BAS/Iechkc.bas:285 | `MessageService.GetTextAsync` | 取得訊息文字 |
| `Msg` | BAS/Iechkc.bas:414 | `MessageService.ShowMessageAsync` | 顯示訊息 |
| `IEAskBox` | BAS/Iechkc.bas:245 | `MessageService.AskAsync` | 詢問對話框 |
| `CapID2Caption` | BAS/Iechkc.bas:74 | `LocalizationService.GetCaption` | 取得標題 |
| `QueryCaption` | BAS/Iechkc.bas:498 | `LocalizationService.QueryCaption` | 查詢標題 |

---

## 9. UI 控制函數對應表

| VB6 函數 | 檔案位置 | C# 建議實作方式 | 說明 |
|---------|---------|---------------|------|
| `VisibleUnit` | BAS/Iechkc.bas:699 | Blazor 條件渲染 | 控制單位欄位顯示 |
| `Visible2Unit` | BAS/Iechkc.bas:749 | Blazor 條件渲染 | 控制單位欄位顯示 (另一種) |
| `LanguageSwitch` | BAS/Iechkc.bas:372 | `LocalizationService.ChangeLanguage` | 語言切換 |
| `TakeUnit` | BAS/Iechkc.bas:582 | `UnitService.GetUnitAsync` | 取得單位 |

---

## 10. 其他工具函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `Acda` | BAS/Iechkc.bas:18 | `DateService.GetAccountingDate` | 取得會計日期 |
| `ACYM` | BAS/Iechkc.bas:32 | `DateService.GetAccountingYearMonth` | 取得會計年月 |
| `Addr` | BAS/Iechkc.bas:46 | `AddressService.GetAddressAsync` | 取得地址 |
| `Charge` | BAS/Iechkc.bas:88 | `ChargeService.CalculateAsync` | 計算費用 |
| `Clsd` | BAS/Iechkc.bas:105 | `DateService.GetCloseDate` | 取得結帳日期 |
| `Dued` | BAS/Iechkc.bas:189 | `DateService.GetDueDate` | 取得到期日 |
| `IVNO` | BAS/Iechkc.bas:325 | `InvoiceService.GetInvoiceNoAsync` | 取得發票號碼 |
| `ReMarks` | BAS/Iechkc.bas:512 | `RemarkService.GetRemarksAsync` | 取得備註 |
| `RTValue` | BAS/Iechkc.bas:568 | `RuntimeService.GetValueAsync` | 取得執行時值 |
| `RptChk` | BAS/Iechkc.bas:554 | `ReportService.CheckAsync` | 報表檢查 |
| `UpdateAddrNo` | BAS/Iechkc.bas:610 | `AddressService.UpdateAddressNoAsync` | 更新地址編號 |
| `ELSort` | BAS/Iechkc.bas:652 | `SortService.SortAsync` | 排序 |
| `DyELSort` | BAS/Iechkc.bas:1132 | `SortService.DynamicSortAsync` | 動態排序 |
| `Genda` | BAS/Iechkc.bas:1065 | `GendaService.ProcessAsync` | 處理 Genda |
| `MTWF` | BAS/Iechkc.bas:1083 | `WorkflowService.MultiTableAsync` | 多表工作流程 |
| `SendHyperLink` | BAS/Iechkc.bas:1098 | `HyperLinkService.SendAsync` | 發送超連結 |
| `ReceiveHyperLink` | BAS/Iechkc.bas:1115 | `HyperLinkService.ReceiveAsync` | 接收超連結 |
| `SRQuery` | BAS/Iechkc.bas:1163 | `QueryService.SRQueryAsync` | SR 查詢 |

---

## 11. PA 專用函數對應表

| VB6 函數 | 檔案位置 | C# 建議類別/方法 | 說明 |
|---------|---------|----------------|------|
| `Chk_PARight` | PA_CHKC.CLS:17 | `AttendancePermissionService.CheckAsync` | 檢查 PA 權限 |
| `Betw` | PA_CHKC.CLS:85 | `ValidationHelper.IsBetween` | 範圍檢查 |
| `IsTime` | PA_CHKC.CLS:99 | `ValidationHelper.IsValidTime` | 時間驗證 |
| `CHK_ID` | PA_CHKC.CLS:133 | `ValidationHelper.ValidateIdNumber` | 身份證驗證 |
| `WorkFlow` (PA) | mdlChkcPA1.bas:15 | `AttendanceWorkflowService.ProcessAsync` | PA 工作流程 |
| `cwk_getdays` | mdlChkcPA1.bas:130 | `AttendanceCalculationService.CalculateDaysAsync` | 計算天數 |
| `cwk_gethour` | mdlChkcPA1.bas:148 | `AttendanceCalculationService.GetHoursAsync` | 取得時數 |

---

## 12. 資料表操作對應

| VB6 操作 | C# 建議方式 | 說明 |
|---------|-----------|------|
| `IEs.OpenRecordSet` | `DbContext.Set<T>().Where(...)` | 開啟資料集 |
| `Recordset.Value` | `Entity.Property` | 取得欄位值 |
| `Recordset.EOF` | `!query.Any()` | 檢查是否為空 |
| `Recordset.DBMove` | `Skip/Take` 或分頁 | 移動記錄 |
| `IEs.Execute` | `DbContext.Database.ExecuteSqlRawAsync` | 執行 SQL |
| `Cursor` 物件 | `IQueryable<T>` 或 `List<T>` | 資料游標 |

---

## 13. 錯誤處理對應

| VB6 方式 | C# 建議方式 | 說明 |
|---------|-----------|------|
| `On Error GoTo` | `try-catch-finally` | 錯誤處理 |
| `IEc.ErrorHandle` | `ILogger.LogError` + 統一異常處理 | 錯誤記錄 |
| `Err.Number` | `Exception.HResult` 或自訂錯誤碼 | 錯誤代碼 |
| `Err.Description` | `Exception.Message` | 錯誤訊息 |

---

## 14. 非同步處理對應

| VB6 方式 | C# 建議方式 | 說明 |
|---------|-----------|------|
| 同步呼叫 | `async/await` | 非同步處理 |
| `CreateObject` | `new` 或 DI 注入 | 物件建立 |
| `Set` 語句 | 直接賦值 | 物件設定 |

---

## 15. 資料型別對應

| VB6 型別 | C# 型別 | 說明 |
|---------|--------|------|
| `String` | `string` | 字串 |
| `Integer` | `int` | 整數 |
| `Long` | `long` | 長整數 |
| `Currency` | `decimal` | 貨幣/小數 |
| `Double` | `double` | 雙精度浮點數 |
| `Boolean` | `bool` | 布林值 |
| `Date` | `DateTime` | 日期時間 |
| `Variant` | `object` 或泛型 | 變體型別 |
| `Array` | `T[]` 或 `List<T>` | 陣列 |

---

## 16. 常用模式對應

### 16.1 資料查詢模式

**VB6**:
```vb
Set cursor = CreateObject("IEc.Cursor")
cursor = Chk.GFldValue("field1,field2", "table", "key", "value")
If Not cursor.EOF Then
    value = cursor.Value("field1")
End If
```

**C#**:
```csharp
var result = await _dataService.GetFieldValuesAsync<MyEntity>(
    new[] { "field1", "field2" }, 
    "table", 
    new Dictionary<string, object> { { "key", "value" } });
    
if (result != null)
{
    var value = result.Field1;
}
```

### 16.2 錯誤處理模式

**VB6**:
```vb
On Error GoTo ErrHandle
' 程式碼
Exit Function
ErrHandle:
    IEc.ErrorHandle "FunctionName", Err
```

**C#**:
```csharp
try
{
    // 程式碼
}
catch (Exception ex)
{
    _logger.LogError(ex, "FunctionName");
    throw;
}
```

### 16.3 條件判斷模式

**VB6**:
```vb
If condition Then
    ' 程式碼
Else
    ' 程式碼
End If
```

**C#**:
```csharp
if (condition)
{
    // 程式碼
}
else
{
    // 程式碼
}
```

---

## 17. 轉換優先順序建議

### 第一階段: 基礎設施
1. ✅ 資料存取層 (Repository Pattern)
2. ✅ 錯誤處理機制
3. ✅ 日誌記錄
4. ✅ 多語言支援

### 第二階段: 核心業務邏輯
1. ✅ 資料驗證函數
2. ✅ 權限控制邏輯
3. ✅ 日期時間處理
4. ✅ 字串處理工具

### 第三階段: 業務功能
1. ✅ 考勤計算邏輯
2. ✅ 工作流程處理
3. ✅ 資料確認邏輯
4. ✅ 查詢功能

### 第四階段: UI 層
1. ✅ Blazor 頁面實作
2. ✅ 元件開發
3. ✅ 表單驗證
4. ✅ 訊息顯示

---

**文件版本**: 1.0  
**建立日期**: 2025年  
**最後更新**: 2025年

