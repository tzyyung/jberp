# PAA5_E1 特休計算邏輯文檔

## 一、PAA5_E1 函數概述

### 1.1 函數位置
- **Client 端**：`old_system\Client\PA\PAPUB\PA_CHKs.cls`
- **函數名稱**：`PAA5_E1`
- **函數簽名**：`Public Function PAA5_E1(IEs As IEServer.ServerData, w_ymd As String, wPA_NO As String, Optional x_ym As String, Optional aPA00H_pa_oudat) As Variant`

### 1.2 函數功能
計算員工在指定日期的特休可請假時數、已使用時數和剩餘時數。

### 1.3 回傳格式
```
PAA5_E1 = Trim(CStr(w_pecA + w_pecB + w_pecB1)) + "," + Trim(CStr(w_pecC + w_pecD)) + "," + Trim(CStr(w_pecN))
```
格式：`{可請假時數},{已使用時數},{剩餘時數}`

---

## 二、變數定義

### 2.1 主要變數

| 變數名稱 | 說明 | 資料來源 | 備註 |
|---------|------|---------|------|
| `w_pecA` | 去年剩餘時數 | `iepaa5d1.pa_lhour` | 從年度設定檔取得 |
| `w_pecB` | 年度時數 | `iepaa5d1.pa_yhour` | 從年度設定檔取得 |
| `w_pecB1` | 調整時數 | `iepaa5d1.pa_adjhour` | 從年度設定檔取得 |
| `w_pecC` | 已使用時數-跨年度期間 | `iepa02d1` 計算 | 在跨年度期間內使用的時數 |
| `w_pecD` | 已使用時數-當年度期間 | `iepa02d1` 計算 | 在當年度期間內使用的時數 |
| `w_pecN` | 剩餘時數 | 計算得出 | 最終剩餘特休時數 |

### 2.2 系統參數

| 參數名稱 | 說明 | 預設值 |
|---------|------|--------|
| `IEPASE_PEC2` | 特休跨年度月數 | 0 |
| `IEPASF_DAYHOURS` | 每日時數 | 8 |

---

## 三、計算流程

### 3.1 步驟 1：取得年度設定（iepaa5d1）

```vb
SPAA5D1 = "select * from iePAA5D1 (nolock) where pa_no='" & wPA_NO & "' and pa_datee>='" & w_ymd & "' order by pa_datee"
Set PAA5D1rset = IEs.OpenRecordSet(SPAA5D1)
If Not PAA5D1rset.EOF Then
    If Not Betw(IEs, w_ymd, PAA5D1rset.Value("pa_dates"), PAA5D1rset.Value("pa_datee")) Then
        flg_pec1err = True
        PAA5_E1 = ""
        Exit Function
    Else
        w_pecA = PAA5D1rset.Value("pa_lhour")  ' 去年剩餘時數
        w_pecB = PAA5D1rset.Value("pa_yhour")  ' 年度時數
        w_pecB1 = PAA5D1rset.Value("pa_adjhour") ' 調整時數
        w_range = PAA5D1rset.Value("pa_dates") + "-" + PAA5D1rset.Value("pa_datee") ' 可請假日期
        w_spec = PAA5D1rset.Value("pa_yms")    ' 跨年度開始日期
        w_epec = PAA5D1rset.Value("pa_yme")    ' 跨年度結束日期
    End If
Else
    flg_pec1err = True
    PAA5_E1 = ""
    Exit Function
End If
```

**關鍵點**：
- 必須有年度設定（iepaa5d1），否則回傳空字串
- 查詢條件：`pa_no` 和 `pa_datee >= w_ymd`
- 必須在可請假日期範圍內（`pa_dates <= w_ymd <= pa_datee`）

### 3.2 步驟 2：計算已使用時數（從 iepa02d1）

```vb
If x_ym <> "" Then
    SPA02D1 = "select * from iePA02D1 (nolock) where pa_no='" & wPA_NO & "' and pa_dates>='" & Mid(w_range, 1, 10) & "' and pa_ym<>'' and pa_ym<='" & x_ym & "' and pa_type='A'"
Else
    SPA02D1 = "select * from iePA02D1 (nolock) where pa_no='" & wPA_NO & "' and pa_dates>='" & Mid(w_range, 1, 10) & "' and pa_type='A'"
End If
Set PA02D1Rset = IEs.OpenRecordSet(SPA02D1)
If Not PA02D1Rset.EOF Then
    Do While Not PA02D1Rset.EOF
        If PA02D1Rset.Value("pa_dates") >= Mid(w_range, 1, 10) And PA02D1Rset.Value("pa_datee") <= Mid(w_range, 12, 10) Then
            If PA02D1Rset.Value("pa_type") = "A" Then
                x_val = PA02D1Rset.Value("pa_day") * PA02D1Rset.Value("pa_dd") + PA02D1Rset.Value("pa_hour")
            Else
                If IEPASF_DAYHOURS <> 0 Then
                   x_val = PA02D1Rset.Value("pa_day") * IEPASF_DAYHOURS + PA02D1Rset.Value("pa_hour")
                Else
                   x_val = PA02D1Rset.Value("pa_day") * PA02D1Rset.Value("pa_dd") + PA02D1Rset.Value("pa_hour")
                End If
            End If
            If IEPASE_PEC2 <> 0 And Betw(IEs, Mid(PA02D1Rset.Value("pa_dates"), 1, 10), w_spec, w_epec) And w_pecA >= w_pecC Then
               ' 跨年度期間
               If w_pecA <= w_pecC + x_val Then
                  w_pecD = w_pecD + (w_pecC + x_val) - w_pecA
                  w_pecC = w_pecA
               Else
                  w_pecC = w_pecC + x_val
               End If
               ' 當年度已使用
               If Left(PA02D1Rset.Value("pa_dates"), 7) = x_ym Then
                  w_pecM = w_pecM + x_val
               End If
            Else
               w_pecD = w_pecD + x_val
            End If
        End If
        PA02D1Rset.DBMove DM_MoveNext
    Loop
End If
```

**關鍵點**：
- 查詢條件：`pa_dates >= pa_dates`（年度開始日期）且 `pa_type='A'`
- 如果提供 `x_ym`，則額外條件：`pa_ym <= x_ym`
- **注意**：2019/06/12 Gina 已移除 `pa_sure='Y'` 條件
- 計算公式：`x_val = pa_day * pa_dd + pa_hour`（特休）或 `pa_day * IEPASF_DAYHOURS + pa_hour`（其他假別）
- 如果 `IEPASE_PEC2 > 0`（有跨年度設定），需要區分跨年度期間和當年度期間的使用

### 3.3 步驟 3：計算剩餘時數（w_pecN）

```vb
If IEPASE_PEC2 = 0 Then
    ' 剩餘時數 = 年度時數 + 調整時數 - 已使用時數
    w_pecN = w_pecB + w_pecB1 - w_pecD
Else
    ' 剩餘時數 = 去年剩餘時數 + 年度時數 + 調整時數 - 已使用時數
    w_pecN = w_pecA + w_pecB + w_pecB1 - (w_pecC + w_pecD)
    ' SJHUNG 2013-07-05 判斷現在日期，是否在跨年度日期範圍內
    If Not (Betw(IEs, w_ymd, w_spec, w_epec)) Then
        ' 不在跨年度日期範圍內，扣除跨年度剩餘時數
        w_pecN = w_pecN - (w_pecA - w_pecC)
    End If
End If
```

**計算公式**：

#### 情況 1：無跨年度設定（IEPASE_PEC2 = 0）
```
剩餘時數 = 年度時數 + 調整時數 - 已使用時數（當年度）
w_pecN = w_pecB + w_pecB1 - w_pecD
```

#### 情況 2：有跨年度設定（IEPASE_PEC2 > 0）
```
剩餘時數 = 去年剩餘時數 + 年度時數 + 調整時數 - 已使用時數（跨年度 + 當年度）
w_pecN = w_pecA + w_pecB + w_pecB1 - (w_pecC + w_pecD)

如果不在跨年度日期範圍內：
w_pecN = w_pecN - (w_pecA - w_pecC)
```

### 3.4 步驟 4：回傳結果

```vb
PAA5_E1 = Trim(CStr(w_pecA + w_pecB + w_pecB1)) + "," + Trim(CStr(w_pecC + w_pecD)) + "," + Trim(CStr(w_pecN))
```

回傳格式：`{可請假時數},{已使用時數},{剩餘時數}`

---

## 四、在 PA02A.cls 中的使用

### 4.1 呼叫 PAA5_E1

```vb
x_str = mpa_chks.PAA5_E1(IEs, xPA_DATES, xpa_no)
```

### 4.2 解析回傳值（舊格式，已廢棄）

```vb
' 舊格式：AB{可請假時數}CD{已使用時數}N{剩餘時數}
x_dot1 = InStr(x_str, "AB") + 2
x_dot2 = InStr(x_str, "CD") - 1 - x_dot1 + 1
XPA_LDAY = Val(Mid(x_str, x_dot1, x_dot2))  ' 可請假時數
x_dot1 = InStr(x_str, "CD") + 2
x_dot2 = InStr(x_str, "N") - 1 - x_dot1 + 1
XPA_DAY = Val(Mid(x_str, x_dot1, x_dot2))   ' 已使用時數
```

### 4.3 解析回傳值（新格式，2019/02/18 Gina 修改）

```vb
' 新格式：{可請假時數},{已使用時數},{剩餘時數}
XPA_LDAY = Val(SplitString(x_str, 1, ","))  ' 可請假時數
XPA_DAY = Val(SplitString(x_str, 2, ","))   ' 已使用時數
```

### 4.4 處理跨年度邏輯

```vb
Sprn_f = "select * from iepaa5d1 where pa_dates<='" & xPA_DATES & "' and pa_datee>='" & xPA_DATES & "' and pa_no='" & xpa_no & "'"
Set PAA5D1 = IEs.OpenRecordSet(Sprn_f)
If Not PAA5D1.EOF Then
    PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_PEC2")
    
    If Val(PASE_RSJ) > 0 And (PAA5D1.Value("pa_lhour") > 0 And PAA5D1.Value("pa_yme") <> "") Then
        npe_ym = PAA5D1.Value("pa_yme")  ' 特休到期日
        
        ' 當年度已使用時數
        Sprn_f = "Select sum(pa_allhour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_dates>'" & npe_ym & "' and pa_dates<='" & wpe_ym & "' and pa_type='A'"
        Set prn_f = IEs.OpenRecordSet(Sprn_f)
        XPA_DAY = prn_f.Value(0)
        
        ' 去年剩餘特休時數
        XPA_LDAY1 = PAA5D1.Value("pa_lhour")
        
        ' 跨年度已使用時數
        Sprn_f = "select sum(pa_allhour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_dates>='" & PAA5D1.Value("pa_dates") & "' and pa_datee<='" & npe_ym & "' and pa_type='A'"
        Set prn_f = IEs.OpenRecordSet(Sprn_f)
        XPA_DAY1 = prn_f.Value(0)
    Else
        npe_ym = mpa_dates
        Sprn_f = "Select sum(pa_allhour) from iepa02d1 where pa_no='" & xpa_no & "' and pa_dates>='" & npe_ym & "' and pa_dates<='" & wpe_ym & "' and pa_type='A'"
        Set prn_f = IEs.OpenRecordSet(Sprn_f)
        XPA_DAY = prn_f.Value(0)
    End If
Else
    XPA_DAY = Val(Mid(x_str, x_dot1, x_dot2))   ' 從 PAA5_E1 取得
End If

' 關鍵邏輯：扣除去年剩餘特休
XPA_LDAY = XPA_LDAY - XPA_LDAY1
```

**關鍵點**：
- `XPA_LDAY` 是從 `PAA5_E1` 取得的第一個值（可請假時數 = `w_pecA + w_pecB + w_pecB1`）
- `XPA_LDAY1` 是去年剩餘特休時數（從 `iepaa5d1.pa_lhour` 取得）
- **關鍵邏輯**：`XPA_LDAY = XPA_LDAY - XPA_LDAY1`（扣除去年剩餘特休）

---

## 五、計算公式總結

### 5.1 PAA5_E1 回傳值

```
可請假時數 = w_pecA + w_pecB + w_pecB1
           = 去年剩餘時數 + 年度時數 + 調整時數

已使用時數 = w_pecC + w_pecD
           = 跨年度期間已使用 + 當年度期間已使用

剩餘時數 = w_pecN
         = 可請假時數 - 已使用時數
```

### 5.2 PA02A.cls 中的處理

```
XPA_LDAY = PAA5_E1 的第一個值（可請假時數）
XPA_LDAY1 = iepaa5d1.pa_lhour（去年剩餘特休）

扣除後可請假時數 = XPA_LDAY - XPA_LDAY1
                 = (w_pecA + w_pecB + w_pecB1) - w_pecA
                 = w_pecB + w_pecB1

最終剩餘特休 = 扣除後可請假時數 - 已使用時數
            = (XPA_LDAY - XPA_LDAY1) - XPA_DAY
            = (w_pecB + w_pecB1) - (w_pecC + w_pecD)
```

**注意**：如果 `XPA_LDAY1 = 0`（沒有去年剩餘特休），則：
```
最終剩餘特休 = XPA_LDAY - XPA_DAY
            = (w_pecA + w_pecB + w_pecB1) - (w_pecC + w_pecD)
            = w_pecN（直接使用 PAA5_E1 的剩餘時數）
```

---

## 六、資料表結構

### 6.1 iepaa5d1（年度設定檔）

| 欄位名稱 | 說明 | 類型 |
|---------|------|------|
| `pa_no` | 員工編號 | String(8) |
| `pa_dates` | 年度開始日期 | String(10) |
| `pa_datee` | 年度結束日期 | String(10) |
| `pa_yhour` | 年度時數 | Decimal |
| `pa_lhour` | 去年剩餘時數 | Decimal |
| `pa_adjhour` | 調整時數 | Decimal |
| `pa_yms` | 跨年度開始日期 | String(7) |
| `pa_yme` | 跨年度結束日期（特休到期日） | String(7) |

### 6.2 iepa02d1（考勤明細檔）

| 欄位名稱 | 說明 | 類型 |
|---------|------|------|
| `pa_no` | 員工編號 | String(8) |
| `pa_dates` | 開始日期 | String(10) |
| `pa_datee` | 結束日期 | String(10) |
| `pa_type` | 假別代碼 | String(1) |
| `pa_day` | 請假天數 | Decimal |
| `pa_hour` | 請假時數 | Decimal |
| `pa_dd` | 每日時數 | Decimal |
| `pa_allhour` | 總時數 | Decimal |
| `pa_ym` | 年月 | String(7) |

### 6.3 iepabhh（人事異動年度檔）

| 欄位名稱 | 說明 | 類型 |
|---------|------|------|
| `pa_no` | 員工編號 | String(8) |
| `pa_ym` | 年月 | String(7) |
| `pa_resta` | 剩餘特休時數 | Decimal |
| `pa_restj` | 剩餘補休時數 | Decimal |

---

## 七、.NET 實作建議

### 7.1 實作 PAA5_E1 邏輯

```csharp
public async Task<(decimal AvailableHours, decimal UsedHours, decimal RemainingHours)> CalculatePAA5_E1Async(
    string employeeNo, 
    string date, 
    string? yearMonth = null,
    CancellationToken cancellationToken = default)
{
    // 1. 取得年度設定（iepaa5d1）
    var yearSetting = await GetYearSettingAsync(employeeNo, date, cancellationToken);
    if (yearSetting == null)
    {
        return (0, 0, 0); // 沒有年度設定，回傳空值
    }
    
    decimal w_pecA = yearSetting.Pa_lhour;      // 去年剩餘時數
    decimal w_pecB = yearSetting.Pa_yhour;      // 年度時數
    decimal w_pecB1 = yearSetting.Pa_adjhour;    // 調整時數
    string w_spec = yearSetting.Pa_yms;         // 跨年度開始日期
    string w_epec = yearSetting.Pa_yme;         // 跨年度結束日期
    
    // 2. 計算已使用時數
    var usedHours = await CalculateUsedHoursAsync(
        employeeNo, 
        yearSetting.Pa_dates, 
        yearSetting.Pa_datee,
        w_spec,
        w_epec,
        yearMonth,
        cancellationToken);
    
    decimal w_pecC = usedHours.CrossYearUsed;   // 跨年度期間已使用
    decimal w_pecD = usedHours.CurrentYearUsed; // 當年度期間已使用
    
    // 3. 計算剩餘時數
    decimal w_pecN;
    var iepasePec2 = await GetSystemParameterAsync("IEPASE_PEC2", cancellationToken);
    
    if (iepasePec2 == 0)
    {
        w_pecN = w_pecB + w_pecB1 - w_pecD;
    }
    else
    {
        w_pecN = w_pecA + w_pecB + w_pecB1 - (w_pecC + w_pecD);
        
        // 如果不在跨年度日期範圍內
        if (!IsBetween(date, w_spec, w_epec))
        {
            w_pecN = w_pecN - (w_pecA - w_pecC);
        }
    }
    
    decimal availableHours = w_pecA + w_pecB + w_pecB1;
    decimal totalUsedHours = w_pecC + w_pecD;
    
    return (availableHours, totalUsedHours, w_pecN);
}
```

### 7.2 實作 PA02A.cls 的 getdays 邏輯

```csharp
public async Task<decimal> CalculateRemainingSpecialLeaveAsync(
    string employeeNo, 
    string year, 
    CancellationToken cancellationToken = default)
{
    // 1. 呼叫 PAA5_E1 取得特休資料
    var date = $"{year}/12/31"; // 使用年度最後一天
    var (availableHours, usedHours, remainingHours) = await CalculatePAA5_E1Async(
        employeeNo, 
        date, 
        null, 
        cancellationToken);
    
    // 2. 取得年度設定（iepaa5d1）
    var yearSetting = await GetYearSettingAsync(employeeNo, date, cancellationToken);
    decimal xpa_lday1 = 0;
    
    if (yearSetting != null)
    {
        var paseRsj = await GetSystemParameterAsync("IEPASE_PEC2", cancellationToken);
        
        if (paseRsj > 0 && yearSetting.Pa_lhour > 0 && !string.IsNullOrEmpty(yearSetting.Pa_yme))
        {
            // 有跨年度設定，從 iepaa5d1 取得去年剩餘特休
            xpa_lday1 = yearSetting.Pa_lhour;
        }
    }
    
    // 3. 如果沒有年度設定，從 iepabhh 取得去年12月剩餘特休
    if (xpa_lday1 == 0)
    {
        var previousYear = (int.Parse(year) - 1).ToString();
        var previousYearMonth = $"{previousYear}/12";
        xpa_lday1 = await GetRemainingSpecialLeaveFromIepabhhAsync(
            employeeNo, 
            previousYearMonth, 
            cancellationToken);
    }
    
    // 4. 關鍵邏輯：扣除去年剩餘特休
    decimal xpa_lday = availableHours - xpa_lday1;
    
    // 5. 計算最終剩餘特休
    return xpa_lday - usedHours;
}
```

---

## 八、常見問題

### 8.1 為什麼要扣除 XPA_LDAY1？

因為 `PAA5_E1` 回傳的 `可請假時數` 已經包含了去年剩餘特休（`w_pecA`），但在計算當年度剩餘特休時，需要扣除去年剩餘特休，只計算當年度新增的特休時數。

### 8.2 如果沒有年度設定（iepaa5d1）怎麼辦？

如果沒有年度設定，`PAA5_E1` 會回傳空字串，此時應該：
1. 從 `iepabhh` 取得去年12月剩餘特休（`pa_resta`）
2. 從 `iepa02d1` 計算年度總特休時數（`sum(pa_lday)`）
3. 從 `iepa02d1` 計算已使用特休時數（`sum(pa_allhour)`）
4. 計算：`剩餘特休 = (年度總特休時數 - 去年剩餘特休) - 已使用特休時數`

### 8.3 為什麼已使用時數的計算沒有 pa_sure='Y' 條件？

根據 2019/06/12 Gina 的修改，已移除 `pa_sure='Y'` 條件，表示計算已使用時數時，不論是否已確認，都要計算在內。

---

## 九、相關檔案

- `old_system\Client\PA\PAPUB\PA_CHKs.cls`：PAA5_E1 函數實作
- `old_system\Client\PA\LD001\PA02A.cls`：getdays 方法（Client 端）
- `old_system\APSer\PA\PA02a.cls`：getdays 方法（App Server 端）
- `old_system\APSer\PA\PAA5_E.cls`：年度設定處理

---

**文檔版本**：1.0  
**建立日期**：2024/12/29  
**最後更新**：2024/12/29

