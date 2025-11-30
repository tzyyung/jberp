# IEPA02 商業邏輯文檔
## 用於 C# + Blazor Server 轉換準備

---

## 目錄

1. [通用工具函數](#1-通用工具函數)
2. [資料驗證邏輯](#2-資料驗證邏輯)
3. [權限控制邏輯](#3-權限控制邏輯)
4. [考勤計算邏輯](#4-考勤計算邏輯)
5. [工作流程邏輯](#5-工作流程邏輯)
6. [日期時間處理邏輯](#6-日期時間處理邏輯)
7. [字串處理邏輯](#7-字串處理邏輯)
8. [資料庫操作邏輯](#8-資料庫操作邏輯)
9. [UI 控制邏輯](#9-ui-控制邏輯)
10. [C# 轉換建議](#10-c-轉換建議)

---

## 1. 通用工具函數

### 1.1 資料查詢函數

#### GOneValue - 取得單一欄位值
**VB6 原始碼位置**: `BAS/Iechkc.bas` (231-243行)

**功能說明**: 從資料表取得單一欄位的值

**參數**:
- `Field`: 欄位名稱
- `TableName`: 資料表名稱
- `KeyList`: 查詢條件欄位清單 (逗號分隔)
- `ValueList`: 查詢條件值清單 (逗號分隔)
- `paramters`: 可選參數

**返回值**: Variant (欄位值)

**C# 轉換建議**:
```csharp
public async Task<object> GetOneValueAsync(
    string field, 
    string tableName, 
    string keyList, 
    string valueList, 
    CancellationToken cancellationToken = default)
{
    // 使用 Entity Framework 或 Dapper 實作
    // 動態建立 WHERE 條件
    // 回傳單一欄位值
}
```

#### GFldValue - 取得多個欄位值
**VB6 原始碼位置**: `BAS/Iechkc.bas` (217-229行)

**功能說明**: 從資料表取得多個欄位的值，返回 Cursor 物件

**參數**:
- `Field`: 欄位名稱清單 (逗號分隔)
- `TableName`: 資料表名稱
- `KeyList`: 查詢條件欄位清單
- `ValueList`: 查詢條件值清單
- `Parameters`: 可選參數

**返回值**: Variant (Cursor 物件)

**C# 轉換建議**:
```csharp
public async Task<T> GetFieldValuesAsync<T>(
    string fields, 
    string tableName, 
    Dictionary<string, object> keyValues,
    CancellationToken cancellationToken = default) where T : class
{
    // 使用 Entity Framework 或 Dapper
    // 動態建立 SELECT 和 WHERE 條件
    // 回傳實體物件或匿名物件
}
```

### 1.2 資料存在性檢查

#### IsRecordExist - 檢查記錄是否存在
**VB6 原始碼位置**: `BAS/Iechkc.bas` (311-323行)

**功能說明**: 檢查資料表中是否存在符合條件的記錄

**參數**:
- `TableName`: 資料表名稱
- `KeyList`: 查詢條件欄位清單
- `ValueList`: 查詢條件值清單
- `UID`: 唯一識別碼
- `Options`: 選項 (預設 0)

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public async Task<bool> IsRecordExistAsync(
    string tableName, 
    Dictionary<string, object> keyValues,
    string uid = null,
    CancellationToken cancellationToken = default)
{
    // 使用 Entity Framework 或 Dapper
    // 執行 COUNT 查詢或 EXISTS 查詢
    // 回傳 bool
}
```

### 1.3 序號產生

#### NoSEQ - 產生序號
**VB6 原始碼位置**: `BAS/Iechkc.bas` (442-454行)

**功能說明**: 根據條件產生下一個序號

**參數**:
- `SeqField`: 序號欄位名稱
- `TableName`: 資料表名稱
- `KeyList`: 查詢條件欄位清單
- `ValueList`: 查詢條件值清單
- `Parameters`: 可選參數

**返回值**: Variant (序號)

**C# 轉換建議**:
```csharp
public async Task<string> GetNextSequenceAsync(
    string seqField, 
    string tableName, 
    Dictionary<string, object> keyValues,
    CancellationToken cancellationToken = default)
{
    // 查詢最大序號
    // 加 1 後回傳
    // 需考慮交易處理
}
```

---

## 2. 資料驗證邏輯

### 2.1 身份證字號驗證

#### CHK_ID - 驗證身份證字號
**VB6 原始碼位置**: `PA/PAPUB/PA_CHKC.CLS` (133-232行)

**功能說明**: 驗證台灣身份證字號的合法性

**驗證規則**:
1. 台灣身份證 (TW) 必須為 10 碼
2. 第一碼為英文字母，對應數字 (A=10, B=11, ...)
3. 第二到九碼為數字
4. 第十碼為檢查碼

**檢查碼計算**:
```
TT_1 = 第一碼對應數字的十位數 * 1
TT_2 = 第一碼對應數字的個位數 * 9
TT_3 = 第二碼 * 8
TT_4 = 第三碼 * 7
TT_5 = 第四碼 * 6
TT_6 = 第五碼 * 5
TT_7 = 第六碼 * 4
TT_8 = 第七碼 * 3
TT_9 = 第八碼 * 2
TT_10 = 第九碼 * 1
T_SUM = TT_1 + TT_2 + ... + TT_10
CH_T = (10 - T_SUM Mod 10) Mod 10
第十碼必須等於 CH_T
```

**參數**:
- `W_NATI`: 國籍代碼 (如 "TW")
- `WPA_ID`: 身份證字號

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public bool ValidateIdNumber(string nationality, string idNumber)
{
    if (nationality != "TW") return true; // 其他國籍暫不驗證
    
    if (string.IsNullOrEmpty(idNumber) || idNumber.Length != 10)
        return false;
    
    // 第一碼字母對應表
    var letterMap = new Dictionary<char, int>
    {
        {'A', 10}, {'B', 11}, {'C', 12}, {'D', 13}, {'E', 14},
        {'F', 15}, {'G', 16}, {'H', 17}, {'J', 18}, {'K', 19},
        {'L', 20}, {'M', 21}, {'N', 22}, {'P', 23}, {'Q', 24},
        {'R', 25}, {'S', 26}, {'T', 27}, {'U', 28}, {'V', 29},
        {'X', 30}, {'Y', 31}, {'W', 32}, {'Z', 33}, {'I', 34}, {'O', 35}
    };
    
    if (!letterMap.ContainsKey(idNumber[0]))
        return false;
    
    var firstLetterValue = letterMap[idNumber[0]];
    var weights = new[] { 1, 9, 8, 7, 6, 5, 4, 3, 2, 1 };
    var sum = (firstLetterValue / 10) * weights[0] + 
              (firstLetterValue % 10) * weights[1];
    
    for (int i = 1; i < 9; i++)
    {
        if (!char.IsDigit(idNumber[i]))
            return false;
        sum += int.Parse(idNumber[i].ToString()) * weights[i + 1];
    }
    
    var checkDigit = (10 - (sum % 10)) % 10;
    return int.Parse(idNumber[9].ToString()) == checkDigit;
}
```

### 2.2 時間格式驗證

#### IsTime - 驗證時間格式
**VB6 原始碼位置**: `PA/PAPUB/PA_CHKC.CLS` (99-131行)

**功能說明**: 驗證時間字串格式是否正確 (HH:MM)

**驗證規則**:
1. 小時 (HH) 必須在 00-23 之間
2. 分鐘 (MM) 必須在 00-59 之間
3. 格式必須為 "HH:MM"

**參數**:
- `xpa_time`: 時間字串

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public bool IsValidTime(string timeString)
{
    if (string.IsNullOrEmpty(timeString))
        return true; // 空值視為有效
    
    if (timeString.Length != 5 || timeString[2] != ':')
        return false;
    
    if (!int.TryParse(timeString.Substring(0, 2), out int hour) ||
        !int.TryParse(timeString.Substring(3, 2), out int minute))
        return false;
    
    return hour >= 0 && hour <= 23 && minute >= 0 && minute <= 59;
}
```

### 2.3 範圍檢查

#### Betw - 檢查數值是否在範圍內
**VB6 原始碼位置**: `PA/PAPUB/PA_CHKC.CLS` (85-97行)

**功能說明**: 檢查數值是否在指定範圍內 (包含邊界)

**參數**:
- `x_val`: 要檢查的數值
- `x_val1`: 範圍下限
- `x_val2`: 範圍上限

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public bool IsBetween<T>(T value, T min, T max) where T : IComparable<T>
{
    return value.CompareTo(min) >= 0 && value.CompareTo(max) <= 0;
}
```

---

## 3. 權限控制邏輯

### 3.1 權限檢查

#### Chk_PARight - 檢查人事權限
**VB6 原始碼位置**: `PA/PAPUB/PA_CHKC.CLS` (17-83行)

**功能說明**: 檢查使用者是否有權限操作人事資料

**權限參數結構**:
- `IEPA_PAST`: 權限字串，格式為 "權限等級+員工編號"
  - 第一位: 權限等級 (0=最高權限, 空格=一般權限)
  - 第二位開始: 員工編號或 "IEMIS" (最高權限)

**權限設定檔 (iepameh)**:
- `wa_nol`, `wa_noh`: 員工編號範圍
- `dp_nol`, `dp_noh`: 部門編號範圍
- `pa_wlevl`, `pa_wlevh`: 職等範圍
- `pa_kind`: 成本中心類別 (1=直接, 2=間接, 3=全部)

**返回值**: Array
- `Arr(0)`: 權限字串
- `Arr(1-4)`: 員工編號、部門編號範圍
- `Arr(5)`: 是否有權限 (Boolean)
- `Arr(6-7)`: 職等範圍
- `Arr(8)`: 成本中心類別
- `Arr(9)`: 動態 SQL WHERE 條件 (員工編號、部門、職等)
- `Arr(10)`: 動態 SQL WHERE 條件 (成本中心)

**C# 轉換建議**:
```csharp
public class PermissionResult
{
    public string PermissionString { get; set; }
    public string EmployeeNoFrom { get; set; }
    public string EmployeeNoTo { get; set; }
    public string DepartmentNoFrom { get; set; }
    public string DepartmentNoTo { get; set; }
    public bool HasPermission { get; set; }
    public string LevelFrom { get; set; }
    public string LevelTo { get; set; }
    public string CostCenterType { get; set; }
    public string WhereCondition { get; set; }
    public string CostCenterCondition { get; set; }
}

public async Task<PermissionResult> CheckPersonnelPermissionAsync(
    string userId, 
    CancellationToken cancellationToken = default)
{
    var result = new PermissionResult();
    
    // 取得使用者權限參數
    var permissionString = await GetUserValueAsync("IEPA_PAST", cancellationToken);
    
    if (string.IsNullOrEmpty(permissionString) || permissionString[0] == ' ')
    {
        result.HasPermission = false;
        return result;
    }
    
    result.PermissionString = permissionString;
    
    // 最高權限檢查
    if (permissionString.Substring(1).ToUpper() == "IEMIS")
    {
        result.HasPermission = true;
        return result;
    }
    
    // 查詢權限設定檔
    var permissionConfig = await GetPermissionConfigAsync(
        permissionString.Substring(1), 
        cancellationToken);
    
    if (permissionConfig != null)
    {
        result.EmployeeNoFrom = permissionConfig.WaNoFrom;
        result.EmployeeNoTo = permissionConfig.WaNoTo;
        result.DepartmentNoFrom = permissionConfig.DpNoFrom;
        result.DepartmentNoTo = permissionConfig.DpNoTo;
        result.LevelFrom = permissionConfig.LevelFrom;
        result.LevelTo = permissionConfig.LevelTo;
        result.CostCenterType = permissionConfig.CostCenterType;
        
        // 建立 WHERE 條件
        result.WhereCondition = BuildRangeCondition("wa_no", 
            permissionConfig.WaNoFrom, permissionConfig.WaNoTo) +
            " AND " + BuildRangeCondition("dp_no", 
            permissionConfig.DpNoFrom, permissionConfig.DpNoTo) +
            " AND " + BuildRangeCondition("pa_wlev", 
            permissionConfig.LevelFrom, permissionConfig.LevelTo);
        
        result.CostCenterCondition = permissionConfig.CostCenterType switch
        {
            "1" => " AND pa_cost='D'",
            "2" => " AND pa_cost<>'D'",
            "3" => " AND 1=1",
            _ => ""
        };
        
        result.HasPermission = true;
    }
    
    return result;
}

private string BuildRangeCondition(string field, string from, string to)
{
    if (string.IsNullOrEmpty(from) && string.IsNullOrEmpty(to))
        return "1=1";
    
    var conditions = new List<string>();
    if (!string.IsNullOrEmpty(from))
        conditions.Add($"{field} >= '{from}'");
    if (!string.IsNullOrEmpty(to))
        conditions.Add($"{field} <= '{to}'");
    
    return string.Join(" AND ", conditions);
}
```

---

## 4. 考勤計算邏輯

### 4.1 考勤天數計算

#### getdays - 計算考勤天數
**VB6 原始碼位置**: `PA/PAPUB/MDLCHKCPA1.bas` (130-146行)

**功能說明**: 計算考勤期間的天數

**計算邏輯**:
1. 呼叫 Application Server 的 `wk_getdays` 方法
2. 傳入參數: 員工編號、開始日期、結束日期
3. 計算公式: `天數 * 每日時數 + 時數`

**參數**:
- `cursor1`: 包含考勤資料的 Cursor 物件
  - `pa_no`: 員工編號
  - `pa_dates`: 開始日期
  - `pa_datee`: 結束日期
  - `pa_day`: 天數
  - `pa_hour`: 時數

**返回值**: Currency (總時數)

**C# 轉換建議**:
```csharp
public async Task<decimal> CalculateAttendanceDaysAsync(
    string employeeNo, 
    DateTime startDate, 
    DateTime endDate,
    decimal days, 
    decimal hours,
    CancellationToken cancellationToken = default)
{
    // 呼叫 Application Service 計算實際工作天數
    var actualDays = await _attendanceService.CalculateWorkDaysAsync(
        employeeNo, startDate, endDate, cancellationToken);
    
    // 計算總時數: 天數 * 每日時數 + 時數
    var dailyHours = await GetDailyHoursAsync(employeeNo, cancellationToken);
    return days * dailyHours + hours;
}
```

### 4.2 考勤時數計算

#### cwk_gethour - 取得考勤時數
**VB6 原始碼位置**: `PA/PAPUB/MDLCHKCPA1.bas` (148-162行)

**功能說明**: 取得部門在指定日期的考勤時數

**參數**:
- `cursor`: 包含部門和日期的 Cursor 物件
  - `dp_no`: 部門編號
  - `pa_date`: 日期

**返回值**: Currency (時數)

**C# 轉換建議**:
```csharp
public async Task<decimal> GetAttendanceHoursAsync(
    string departmentNo, 
    DateTime date,
    CancellationToken cancellationToken = default)
{
    // 查詢部門在指定日期的考勤時數設定
    return await _attendanceService.GetDepartmentHoursAsync(
        departmentNo, date, cancellationToken);
}
```

### 4.3 假別計算邏輯

#### 假別類型處理
**VB6 原始碼位置**: `PA/PA02a.frm` (多處)

**假別代碼**:
- `A`: 特休
- `J`: 病假
- `E`: 事假
- `H`: 補班
- `I`: 補休

**計算邏輯** (以特休 A 為例):
```vb
Case "A" '特休
    ' 計算已使用天數
    If 開始日期 <= 年度結算日期 Then
        xPA_DAY1 = xPA_DAY1 + (天數 * 每日時數) + 時數
    Else
        xPA_DAY = xPA_DAY + (天數 * 每日時數) + 時數
    End If
    
    ' 計算可請假天數
    xpe_a = Int(可請假總時數 / 每日時數)
    xpe_ah = 可請假總時數 - (xpe_a * 每日時數)
    
    ' 計算剩餘天數
    If 已使用天數 >= 可請假總時數 Then
        xpe_resta = Int(可請假總時數 / 每日時數)
        xpe_restah = 可請假總時數 - (xpe_resta * 每日時數)
        xPA_DAY = xPA_DAY + (已使用天數 - 可請假總時數)
    Else
        xpe_resta = Int(已使用天數 / 每日時數)
        xpe_restah = 已使用天數 - (xpe_resta * 每日時數)
    End If
```

**C# 轉換建議**:
```csharp
public class LeaveCalculationResult
{
    public decimal TotalLeaveDays { get; set; }
    public decimal TotalLeaveHours { get; set; }
    public decimal UsedDays { get; set; }
    public decimal UsedHours { get; set; }
    public decimal RemainingDays { get; set; }
    public decimal RemainingHours { get; set; }
    public decimal OverUsedDays { get; set; }
    public decimal OverUsedHours { get; set; }
}

public async Task<LeaveCalculationResult> CalculateLeaveAsync(
    string leaveType, 
    string employeeNo, 
    DateTime startDate, 
    DateTime endDate,
    decimal days, 
    decimal hours,
    DateTime fiscalYearEnd,
    CancellationToken cancellationToken = default)
{
    var result = new LeaveCalculationResult();
    var dailyHours = await GetDailyHoursAsync(employeeNo, cancellationToken);
    
    // 取得可請假總額
    var totalLeaveHours = await GetTotalLeaveHoursAsync(
        employeeNo, leaveType, cancellationToken);
    
    result.TotalLeaveDays = Math.Floor(totalLeaveHours / dailyHours);
    result.TotalLeaveHours = totalLeaveHours - (result.TotalLeaveDays * dailyHours);
    
    // 計算已使用時數
    var usedHours = (days * dailyHours) + hours;
    
    // 判斷是否在年度結算前
    if (startDate <= fiscalYearEnd)
    {
        // 上年度已使用
        result.UsedDays = Math.Floor(usedHours / dailyHours);
        result.UsedHours = usedHours - (result.UsedDays * dailyHours);
    }
    else
    {
        // 本年度使用
        result.UsedDays = Math.Floor(usedHours / dailyHours);
        result.UsedHours = usedHours - (result.UsedDays * dailyHours);
    }
    
    // 計算剩餘
    if (usedHours >= totalLeaveHours)
    {
        result.RemainingDays = 0;
        result.RemainingHours = 0;
        result.OverUsedDays = Math.Floor((usedHours - totalLeaveHours) / dailyHours);
        result.OverUsedHours = (usedHours - totalLeaveHours) - 
            (result.OverUsedDays * dailyHours);
    }
    else
    {
        var remainingHours = totalLeaveHours - usedHours;
        result.RemainingDays = Math.Floor(remainingHours / dailyHours);
        result.RemainingHours = remainingHours - (result.RemainingDays * dailyHours);
    }
    
    return result;
}
```

---

## 5. 工作流程邏輯

### 5.1 建立工作流程

#### CreateWF - 建立工作流程
**VB6 原始碼位置**: `BAS/ChkcWF1.bas` (28-42行)

**功能說明**: 建立新的工作流程單據

**參數**:
- `ColumnDefault`: 欄位預設值陣列
- `OpenWindow`: 開啟視窗設定
- `KeyInType`: 輸入類型陣列
- `SQL`: SQL 查詢字串 (可選)
- `Parameters`: 可選參數

**返回值**: Variant (錯誤訊息字串，空字串表示成功)

**C# 轉換建議**:
```csharp
public class WorkflowColumn
{
    public string FieldName { get; set; }
    public object DefaultValue { get; set; }
    public bool IsReadOnly { get; set; }
}

public async Task<string> CreateWorkflowAsync(
    string documentType,
    List<WorkflowColumn> columns,
    string openWindowConfig = null,
    string sqlQuery = null,
    CancellationToken cancellationToken = default)
{
    try
    {
        var workflow = new WorkflowDocument
        {
            DocumentType = documentType,
            Columns = columns,
            CreatedDate = DateTime.Now,
            Status = WorkflowStatus.Draft
        };
        
        await _workflowService.CreateAsync(workflow, cancellationToken);
        return string.Empty; // 成功
    }
    catch (Exception ex)
    {
        return ex.Message; // 返回錯誤訊息
    }
}
```

### 5.2 查詢工作流程

#### WFQuery - 查詢工作流程狀態
**VB6 原始碼位置**: `BAS/ChkcWF1.bas` (45-59行)

**功能說明**: 查詢工作流程的狀態資訊

**參數**:
- `mWF_NO`: 工作流程代碼
- `mWF_LIST`: 工作流程單號
- `Parameters`: 可選參數

**返回值**: Variant (工作流程資訊)

**C# 轉換建議**:
```csharp
public async Task<WorkflowInfo> QueryWorkflowAsync(
    string workflowCode, 
    string workflowNo,
    CancellationToken cancellationToken = default)
{
    return await _workflowService.GetWorkflowInfoAsync(
        workflowCode, workflowNo, cancellationToken);
}
```

### 5.3 工作流程處理

#### WorkFlow - 處理工作流程
**VB6 原始碼位置**: `PA/PAPUB/MDLCHKCPA1.bas` (15-128行)

**功能說明**: 根據表單類型處理工作流程

**支援的表單類型**:
- `PA02A`: 考勤單
- `PA03A`: 考勤統計
- `PA07A`: 其他表單
- `PA08A`: 其他表單

**處理邏輯**:
1. 檢查是否已確認 (pa_sure = 'Y')
2. 建立工作流程欄位定義
3. 設定申請人、部門等資訊
4. 呼叫 CreateWF 建立工作流程

**C# 轉換建議**:
```csharp
public async Task<string> ProcessWorkflowAsync(
    string formName,
    AttendanceHeader header,
    AttendanceDetail detail,
    CancellationToken cancellationToken = default)
{
    // 檢查是否已確認
    if (detail.IsConfirmed)
    {
        return "資料已確認，無法建立工作流程";
    }
    
    // 根據表單類型設定欄位
    var columns = new List<WorkflowColumn>();
    string applicant = null;
    string division = null;
    
    switch (formName)
    {
        case "PA02A":
            applicant = header.EmployeeNo;
            columns.Add(new WorkflowColumn 
            { 
                FieldName = "DocLIST_F", 
                DefaultValue = detail.WorkListNo 
            });
            break;
        case "PA03A":
            division = header.DepartmentNo;
            columns.Add(new WorkflowColumn 
            { 
                FieldName = "DocLIST_F", 
                DefaultValue = detail.WorkListNo 
            });
            break;
    }
    
    // 建立工作流程
    return await CreateWorkflowAsync(
        formName.Substring(0, 4),
        columns,
        cancellationToken: cancellationToken);
}
```

---

## 6. 日期時間處理邏輯

### 6.1 日期轉換

#### DateC - 日期轉字串
**VB6 原始碼位置**: `BAS/Iechkc.bas` (147-159行)

**功能說明**: 將 Date 型別轉換為字串格式

**C# 轉換建議**:
```csharp
public string DateToString(DateTime date, string format = "yyyy/MM/dd")
{
    return date.ToString(format);
}
```

#### DateGet - 取得日期部分
**VB6 原始碼位置**: `BAS/Iechkc.bas` (161-173行)

**功能說明**: 從日期字串中取得年、月、日的部分

**C# 轉換建議**:
```csharp
public string GetDatePart(DateTime date, string part)
{
    return part.ToUpper() switch
    {
        "Y" or "YEAR" => date.Year.ToString(),
        "M" or "MONTH" => date.Month.ToString("00"),
        "D" or "DAY" => date.Day.ToString("00"),
        _ => date.ToString("yyyy/MM/dd")
    };
}
```

### 6.2 日期計算

#### DateAddtion - 日期加減
**VB6 原始碼位置**: `BAS/Iechkc.bas` (133-145行)

**功能說明**: 對日期進行加減運算

**參數**:
- `YMD`: 要加減的部分 (Y=年, M=月, D=日)
- `mNumber`: 加減的數量
- `mDate`: 基準日期
- `ReturnYMD`: 回傳格式

**C# 轉換建議**:
```csharp
public DateTime AddDate(DateTime date, string part, int amount)
{
    return part.ToUpper() switch
    {
        "Y" or "YEAR" => date.AddYears(amount),
        "M" or "MONTH" => date.AddMonths(amount),
        "D" or "DAY" => date.AddDays(amount),
        _ => date
    };
}
```

#### CompareYMD - 日期比較
**VB6 原始碼位置**: `BAS/Iechkc.bas` (119-131行)

**功能說明**: 比較兩個日期是否符合指定條件

**比較類型**:
- `ECT_INAF`: 不在範圍內
- `ECT_INBT`: 在範圍內

**C# 轉換建議**:
```csharp
public enum DateCompareType
{
    NotInRange,
    InRange
}

public bool CompareDate(DateCompareType type, DateTime date, 
    DateTime startDate, DateTime endDate)
{
    bool inRange = date >= startDate && date <= endDate;
    return type == DateCompareType.InRange ? inRange : !inRange;
}
```

### 6.3 月份天數

#### MonDays - 取得月份天數
**VB6 原始碼位置**: `BAS/Iechkc.bas` (400-412行)

**功能說明**: 取得指定年月的天數

**參數**:
- `m_YM`: 年月字串 (格式: "YYYY/MM" 或 "YYYYMM")

**返回值**: Long (天數)

**C# 轉換建議**:
```csharp
public int GetMonthDays(string yearMonth)
{
    // 解析年月字串
    var parts = yearMonth.Replace("/", "").Replace("-", "");
    if (parts.Length < 6) return 0;
    
    var year = int.Parse(parts.Substring(0, 4));
    var month = int.Parse(parts.Substring(4, 2));
    
    return DateTime.DaysInMonth(year, month);
}
```

---

## 7. 字串處理邏輯

### 7.1 字串分割

#### SplitString - 分割字串
**VB6 原始碼位置**: `BAS/Iechkc.bas` (782-807行)

**功能說明**: 從分隔字串中取得第 N 個元素

**參數**:
- `Str`: 要分割的字串
- `Num`: 要取得的元素序號 (從 1 開始)
- `SplitChar`: 分隔字元 (預設 ",")

**返回值**: String

**C# 轉換建議**:
```csharp
public string SplitString(string str, int index, char separator = ',')
{
    if (string.IsNullOrEmpty(str) || index < 1)
        return string.Empty;
    
    var parts = str.Split(separator);
    return index <= parts.Length ? parts[index - 1] : string.Empty;
}
```

#### SplitStringNum - 計算分割數量
**VB6 原始碼位置**: `BAS/Iechkc.bas` (809-828行)

**功能說明**: 計算字串分割後的元素數量

**C# 轉換建議**:
```csharp
public int GetSplitCount(string str, char separator = ',')
{
    if (string.IsNullOrEmpty(str))
        return 0;
    
    return str.Split(separator).Length;
}
```

### 7.2 字串截取

#### Substr - 字串截取 (支援雙位元組)
**VB6 原始碼位置**: `BAS/Iechkc.bas` (915-1046行)

**功能說明**: 從字串中截取指定長度的子字串，支援中文字元 (雙位元組)

**特殊處理**:
- 處理中文字元 (雙位元組)
- 避免截斷中文字元
- 支援位元組長度計算

**C# 轉換建議**:
```csharp
public string Substring(string str, int start, int length = 0)
{
    if (string.IsNullOrEmpty(str) || start < 1)
        return string.Empty;
    
    start = start - 1; // VB6 從 1 開始，C# 從 0 開始
    
    if (length == 0)
    {
        // 取得從 start 到結尾的所有字元
        return start < str.Length ? str.Substring(start) : string.Empty;
    }
    
    // 計算實際可截取的長度
    if (start >= str.Length)
        return string.Empty;
    
    var maxLength = str.Length - start;
    var actualLength = length > maxLength ? maxLength : length;
    
    return str.Substring(start, actualLength);
}
```

### 7.3 範圍條件產生

#### RANGE - 產生 SQL 範圍條件
**VB6 原始碼位置**: `BAS/Iechkc.bas` (867-908行)

**功能說明**: 產生 SQL WHERE 子句的範圍條件

**參數**:
- `Text1`: 欄位名稱
- `TEXT2`: 下限值
- `TEXT3`: 上限值
- `TEXT4`: 下限運算子 (預設 ">=")
- `TEXT7`: 上限運算子 (預設 "<=")

**返回值**: String (SQL 條件字串)

**C# 轉換建議**:
```csharp
public string BuildRangeCondition(string fieldName, 
    string minValue, string maxValue, 
    string minOperator = ">=", string maxOperator = "<=")
{
    if (string.IsNullOrEmpty(fieldName))
        return string.Empty;
    
    var conditions = new List<string>();
    
    if (!string.IsNullOrEmpty(minValue))
    {
        conditions.Add($"{fieldName.ToLower()} {minOperator} '{minValue}'");
    }
    
    if (!string.IsNullOrEmpty(maxValue))
    {
        conditions.Add($"{fieldName.ToLower()} {maxOperator} '{maxValue}'");
    }
    
    if (conditions.Count == 0)
        return "1=1";
    
    return string.Join(" AND ", conditions);
}
```

---

## 8. 資料庫操作邏輯

### 8.1 資料鎖定

#### LockTable - 鎖定資料表
**VB6 原始碼位置**: `BAS/Iechkc.bas` (386-398行)

**功能說明**: 鎖定資料表記錄，防止其他使用者同時修改

**參數**:
- `TableUIDList`: 資料表和 UID 清單 (格式: "Table1,UID1;Table2,UID2")
- `ConnectionID`: 連線 ID (預設 "Default")

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public async Task<bool> LockTableAsync(
    Dictionary<string, string> tableUids,
    string connectionId = "Default",
    CancellationToken cancellationToken = default)
{
    try
    {
        foreach (var kvp in tableUids)
        {
            await _lockService.LockRecordAsync(
                kvp.Key, kvp.Value, connectionId, cancellationToken);
        }
        return true;
    }
    catch
    {
        return false;
    }
}
```

#### UnlockTable - 解除鎖定
**VB6 原始碼位置**: `BAS/Iechkc.bas` (596-608行)

**功能說明**: 解除資料表記錄的鎖定

**C# 轉換建議**:
```csharp
public async Task<bool> UnlockTableAsync(
    List<string> tableNames,
    string connectionId = "Default",
    CancellationToken cancellationToken = default)
{
    try
    {
        foreach (var tableName in tableNames)
        {
            await _lockService.UnlockTableAsync(
                tableName, connectionId, cancellationToken);
        }
        return true;
    }
    catch
    {
        return false;
    }
}
```

### 8.2 資料確認

#### DoSure - 資料確認
**VB6 原始碼位置**: `BAS/Iechkc.bas` (175-187行)

**功能說明**: 確認或取消確認資料記錄

**參數**:
- `TableName`: 資料表名稱
- `KeyList`: 主鍵欄位清單
- `ValueList`: 主鍵值清單
- `UID`: 唯一識別碼
- `Options`: 選項 (預設 1)
- `SameTran`: 是否在同一交易中 (預設 True)

**返回值**: Boolean

**C# 轉換建議**:
```csharp
public async Task<bool> ConfirmRecordAsync(
    string tableName,
    Dictionary<string, object> keyValues,
    string uid,
    bool isConfirmed = true,
    CancellationToken cancellationToken = default)
{
    try
    {
        await _dataService.ConfirmRecordAsync(
            tableName, keyValues, uid, isConfirmed, cancellationToken);
        return true;
    }
    catch
    {
        return false;
    }
}
```

---

## 9. UI 控制邏輯

### 9.1 訊息顯示

#### IEMsg2 - 顯示訊息
**VB6 原始碼位置**: `BAS/Iechkc.bas` (260-283行)

**功能說明**: 顯示多語言訊息

**參數**:
- `TemplateCode`: 訊息範本代碼
- `xTimerSEC`: 顯示秒數
- `Options`: 語言選項 (0=繁體, 1=英文, 2=簡體, 3=日文)
- `ValueList`: 參數值陣列

**C# 轉換建議** (Blazor):
```csharp
// 在 Razor 元件中使用
@inject IMessageService MessageService

private async Task ShowMessageAsync(string templateCode, 
    int displaySeconds, params object[] values)
{
    var message = await MessageService.GetMessageAsync(
        templateCode, values);
    await MessageService.ShowAsync(message, displaySeconds);
}
```

#### IEMsgText - 取得訊息文字
**VB6 原始碼位置**: `BAS/Iechkc.bas` (285-309行)

**功能說明**: 取得多語言訊息文字

**C# 轉換建議**:
```csharp
public async Task<string> GetMessageTextAsync(
    string templateCode, 
    int languageOption = 0,
    params object[] values)
{
    var language = languageOption switch
    {
        0 => "zh-TW",
        1 => "en",
        2 => "zh-CN",
        3 => "ja",
        _ => "zh-TW"
    };
    
    return await _localizationService.GetStringAsync(
        templateCode, language, values);
}
```

### 9.2 查詢視窗

#### OpenWin - 開啟查詢視窗
**VB6 原始碼位置**: `BAS/Iechkc.bas` (456-468行)

**功能說明**: 開啟資料查詢選擇視窗

**參數**:
- `TitleList`: 標題清單
- `ColumnList`: 欄位寬度清單
- `KeyList`: 主鍵欄位清單
- `ValueList`: 預設值清單
- `QueryMethod`: 查詢方式
- `SQL`: SQL 查詢字串
- `Options`: 選項
- `ResultCursor`: 結果 Cursor (輸出參數)

**C# 轉換建議** (Blazor):
```csharp
// 使用 Modal 元件
<Modal @ref="queryModal" Title="@title">
    <DataGrid Items="@queryResults" 
              OnRowSelected="OnRowSelected">
        <!-- 欄位定義 -->
    </DataGrid>
</Modal>

private async Task OpenQueryWindowAsync(QueryRequest request)
{
    queryResults = await _dataService.QueryAsync(request);
    await queryModal.ShowAsync();
}
```

---

## 10. C# 轉換建議

### 10.1 架構設計

#### 專案結構建議
```
IEPA02.Blazor/
├── IEPA02.Blazor.Server/          # Blazor Server 專案
│   ├── Pages/                      # Razor 頁面
│   │   ├── Attendance/            # 考勤相關頁面
│   │   └── Shared/                # 共用頁面
│   ├── Components/                 # 元件
│   │   ├── AttendanceForm/        # 考勤表單元件
│   │   └── QueryWindow/           # 查詢視窗元件
│   └── Services/                   # 服務層
│       ├── AttendanceService.cs
│       └── WorkflowService.cs
├── IEPA02.Application/             # 應用層
│   ├── Services/                   # 應用服務
│   ├── DTOs/                       # 資料傳輸物件
│   └── Validators/                 # 驗證器
├── IEPA02.Domain/                   # 領域層
│   ├── Entities/                   # 實體
│   ├── ValueObjects/               # 值物件
│   └── Interfaces/                 # 介面
└── IEPA02.Infrastructure/           # 基礎設施層
    ├── Data/                        # 資料存取
    ├── Repositories/                # 儲存庫
    └── External/                    # 外部服務
```

### 10.2 技術選型建議

#### 後端技術
- **.NET 8**: 最新版本，效能優異
- **Entity Framework Core**: ORM 框架
- **Dapper**: 高效能資料存取 (複雜查詢)
- **MediatR**: CQRS 模式實作
- **FluentValidation**: 資料驗證
- **AutoMapper**: 物件對應

#### 前端技術
- **Blazor Server**: 伺服器端渲染
- **Blazorise** 或 **MudBlazor**: UI 元件庫
- **SignalR**: 即時通訊 (已內建於 Blazor Server)

### 10.3 資料存取模式

#### Repository 模式
```csharp
public interface IAttendanceRepository
{
    Task<AttendanceHeader> GetHeaderAsync(string employeeNo, 
        string year, CancellationToken cancellationToken);
    Task<List<AttendanceDetail>> GetDetailsAsync(string headerId, 
        CancellationToken cancellationToken);
    Task<bool> SaveAsync(AttendanceHeader header, 
        CancellationToken cancellationToken);
}

public class AttendanceRepository : IAttendanceRepository
{
    private readonly ApplicationDbContext _context;
    
    public async Task<AttendanceHeader> GetHeaderAsync(
        string employeeNo, string year, 
        CancellationToken cancellationToken)
    {
        return await _context.AttendanceHeaders
            .Include(h => h.Details)
            .FirstOrDefaultAsync(h => 
                h.EmployeeNo == employeeNo && 
                h.Year == year, 
                cancellationToken);
    }
}
```

### 10.4 服務層設計

#### Application Service
```csharp
public class AttendanceService : IAttendanceService
{
    private readonly IAttendanceRepository _repository;
    private readonly IPermissionService _permissionService;
    private readonly IWorkflowService _workflowService;
    
    public async Task<AttendanceCalculationResult> CalculateLeaveAsync(
        CalculateLeaveRequest request,
        CancellationToken cancellationToken = default)
    {
        // 1. 權限檢查
        var permission = await _permissionService
            .CheckPermissionAsync(request.UserId, cancellationToken);
        if (!permission.HasPermission)
            throw new UnauthorizedException();
        
        // 2. 取得資料
        var attendance = await _repository
            .GetHeaderAsync(request.EmployeeNo, request.Year, cancellationToken);
        
        // 3. 執行計算
        var result = CalculateLeave(attendance, request);
        
        // 4. 儲存結果
        await _repository.SaveAsync(attendance, cancellationToken);
        
        return result;
    }
}
```

### 10.5 驗證邏輯實作

#### 使用 FluentValidation
```csharp
public class AttendanceDetailValidator : AbstractValidator<AttendanceDetailDto>
{
    public AttendanceDetailValidator()
    {
        RuleFor(x => x.StartDate)
            .NotEmpty()
            .WithMessage("開始日期不能為空");
        
        RuleFor(x => x.EndDate)
            .NotEmpty()
            .GreaterThanOrEqualTo(x => x.StartDate)
            .WithMessage("結束日期必須大於等於開始日期");
        
        RuleFor(x => x.LeaveType)
            .NotEmpty()
            .Must(BeValidLeaveType)
            .WithMessage("假別代碼無效");
        
        RuleFor(x => x.StartTime)
            .Must(BeValidTime)
            .When(x => !string.IsNullOrEmpty(x.StartTime))
            .WithMessage("開始時間格式錯誤");
    }
    
    private bool BeValidLeaveType(string leaveType)
    {
        return new[] { "A", "J", "E", "H", "I" }.Contains(leaveType);
    }
    
    private bool BeValidTime(string time)
    {
        return TimeSpan.TryParse(time, out _);
    }
}
```

### 10.6 錯誤處理

#### 統一異常處理
```csharp
public class GlobalExceptionHandler : IExceptionHandler
{
    public async ValueTask<bool> TryHandleAsync(
        HttpContext httpContext,
        Exception exception,
        CancellationToken cancellationToken)
    {
        var response = exception switch
        {
            ValidationException ex => new ErrorResponse
            {
                StatusCode = 400,
                Message = "資料驗證失敗",
                Errors = ex.Errors
            },
            UnauthorizedException => new ErrorResponse
            {
                StatusCode = 403,
                Message = "無權限執行此操作"
            },
            _ => new ErrorResponse
            {
                StatusCode = 500,
                Message = "系統錯誤"
            }
        };
        
        httpContext.Response.StatusCode = response.StatusCode;
        await httpContext.Response.WriteAsJsonAsync(response, cancellationToken);
        return true;
    }
}
```

### 10.7 多語言支援

#### 使用 IStringLocalizer
```csharp
// 在 Razor 元件中
@inject IStringLocalizer<SharedResource> Localizer

<h3>@Localizer["Attendance Management"]</h3>

// 在 C# 程式碼中
public class MessageService
{
    private readonly IStringLocalizer<SharedResource> _localizer;
    
    public string GetMessage(string key, params object[] args)
    {
        return _localizer[key, args];
    }
}
```

### 10.8 工作流程實作

#### 使用狀態機模式
```csharp
public enum WorkflowStatus
{
    Draft,
    Pending,
    Approved,
    Rejected,
    Cancelled
}

public class WorkflowStateMachine
{
    private readonly Dictionary<WorkflowStatus, List<WorkflowStatus>> 
        _transitions = new()
    {
        { WorkflowStatus.Draft, new() { WorkflowStatus.Pending, WorkflowStatus.Cancelled } },
        { WorkflowStatus.Pending, new() { WorkflowStatus.Approved, WorkflowStatus.Rejected } }
    };
    
    public bool CanTransition(WorkflowStatus from, WorkflowStatus to)
    {
        return _transitions.ContainsKey(from) && 
               _transitions[from].Contains(to);
    }
}
```

---

## 11. 轉換檢查清單

### 11.1 功能對應表

| VB6 功能 | C# 對應 | 狀態 |
|---------|---------|------|
| Iechkc.bas | CommonService | ⬜ 待轉換 |
| ChkcWF1.bas | WorkflowService | ⬜ 待轉換 |
| PA_CHKC.cls | AttendanceValidator | ⬜ 待轉換 |
| mdlChkcPA1.bas | AttendanceCalculationService | ⬜ 待轉換 |
| PA02a.frm | AttendancePage.razor | ⬜ 待轉換 |
| 資料庫查詢 | Repository Pattern | ⬜ 待轉換 |
| Cursor 物件 | Entity Framework | ⬜ 待轉換 |
| 訊息顯示 | IStringLocalizer | ⬜ 待轉換 |

### 11.2 注意事項

1. **字串處理**: VB6 使用 1-based 索引，C# 使用 0-based
2. **日期格式**: VB6 使用字串，C# 使用 DateTime
3. **錯誤處理**: VB6 使用 On Error，C# 使用 try-catch
4. **非同步處理**: VB6 為同步，C# 建議使用 async/await
5. **資料型別**: VB6 Variant 對應 C# object 或泛型
6. **UI 事件**: VB6 事件處理對應 Blazor 事件綁定

---

**文件版本**: 1.0  
**建立日期**: 2025年  
**最後更新**: 2025年

