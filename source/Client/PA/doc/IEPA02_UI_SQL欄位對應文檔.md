# IEPA02 UI-SQL 欄位對應文檔
## 用於 C# + Blazor Server 轉換的資料對應參照

---

## 目錄

1. [資料表結構總覽](#1-資料表結構總覽)
2. [主檔 (iepa02h) UI-SQL 對應](#2-主檔-iepa02h-ui-sql-對應)
3. [明細檔 (iepa02d1) UI-SQL 對應](#3-明細檔-iepa02d1-ui-sql-對應)
4. [關聯資料表 UI-SQL 對應](#4-關聯資料表-ui-sql-對應)
5. [預存程序參數對應](#5-預存程序參數對應)
6. [C# Entity 設計建議](#6-c-entity-設計建議)
7. [資料驗證規則對應](#7-資料驗證規則對應)
8. [索引與效能考量](#8-索引與效能考量)

---

## 1. 資料表結構總覽

### 1.1 主要資料表

| 資料表名稱 | 說明 | 主鍵 | 索引數量 |
|-----------|------|------|---------|
| `iepa02h` | 考勤年度主檔 | `uid` | 2 (Clustered: pa_yy+pa_no, NonClustered: pa_no) |
| `iepa02d1` | 考勤明細檔 | `uid` | 11 (Clustered: pa_no+pa_dates+pa_times) |
| `iepa02d4` | 考勤日明細檔 | `uid` | 1 (Unique: pa_no+pa_date+pa_times+pa_timee+pa_type) |
| `iepa02d5` | 考勤異常檔 | `uid` | 1 (NonClustered: pa_no+pa_date+pa_times) |
| `iepa00h` | 員工基本資料 | `uid` | - |
| `iepasfh` | 假別設定檔 | `uid` | 1 (Clustered: pa_typ) |
| `iepameh` | 權限設定檔 | `uid` | 1 (Clustered: pa_no+pa_type) |
| `iepaa5d1` | 年度設定檔 | `uid` | 3 (索引: pa_no+pa_datee, pa_dates, pa_datee) |
| `iepabhh` | 人事異動年度檔 | `uid` | 1 (索引: pa_no+pa_ym) |
| `iepa03d1` | 考勤統計檔 | `uid` | 4 (索引: pa_no+pa_ym, pa_date, pa_rest, pa_sure) |

### 1.2 資料表關聯圖

```mermaid
erDiagram
    IEPA02H ||--o{ IEPA02D1 : "pa_no"
    IEPA00H ||--o{ IEPA02H : "pa_no"
    IEPA00H ||--o{ IEPA02D1 : "pa_no"
    IEPASFH ||--o{ IEPA02D1 : "pa_type"
    IEPAMEH ||--|| IEPA00H : "權限控制"
    IEPA00H ||--o{ IEPAA5D1 : "員工編號"
    IEPA00H ||--o{ IEPABHH : "員工編號"
    IEPA02D1 ||--o{ IEPA03D1 : "員工編號+年月"
    
    IEPA02H {
        numeric uid PK
        nvarchar pa_no FK
        nvarchar pa_yy
    }
    
    IEPA02D1 {
        numeric uid PK
        nvarchar pa_no FK
        nvarchar pa_dates
        nvarchar pa_times
        nvarchar pa_type FK
    }
    
    IEPA00H {
        numeric uid PK
        nvarchar pa_no UK
        nvarchar pa_name
        nvarchar dp_no
    }
    
    IEPASFH {
        numeric uid PK
        nvarchar pa_typ UK
        nvarchar pa_name
    }
    
    IEPAMEH {
        numeric uid PK
        nvarchar pa_no UK
        nvarchar wa_nol
        nvarchar wa_noh
    }
    
    IEPAA5D1 {
        numeric uid PK
        nvarchar pa_no FK
        nvarchar pa_dates
        nvarchar pa_datee
        decimal pa_yhour
        decimal pa_lhour
        decimal pa_adjhour
        nvarchar pa_yme
    }
    
    IEPABHH {
        numeric uid PK
        nvarchar pa_no FK
        nvarchar pa_ym
        decimal pa_resta
        decimal pa_restj
    }
    
    IEPA03D1 {
        numeric uid PK
        nvarchar pa_no FK
        nvarchar pa_ym
        nvarchar pa_date
        nvarchar pa_type
        nvarchar pa_rest
        decimal pa_hour
        nvarchar pa_sure
    }
```

---

## 2. 主檔 (iepa02h) UI-SQL 對應

### 2.1 資料表結構

**資料表名稱**: `iemis.iepa02h`  
**主鍵**: `uid` (IDENTITY)  
**唯一索引**: `pa_yy` + `pa_no` (Clustered)

### 2.2 UI 元件與 SQL 欄位對應表

| UI 元件名稱 | 元件類型 | SQL 欄位名稱 | 資料型別 | 長度 | 必填 | 預設值 | 說明 | 顯示欄位 |
|-----------|---------|-------------|---------|------|------|--------|------|---------|
| txhPA_YY | IETextBox | `pa_yy` | nvarchar | 4 | ✅ | '' | 年度 | - |
| txhPA_NO | IETextBox | `pa_no` | nvarchar | 8 | ✅ | '' | 員工編號 | @R_PA_NO (顯示員工姓名) |
| txhR_PA_RESTA | IETextBox | `R_PA_RESTA` | decimal(24,4) | - | ✅ | 0 | 剩餘特休 | - |
| txhR_PA_RESTJ | IETextBox | `R_PA_RESTJ` | decimal(24,4) | - | ✅ | 0 | 剩餘病假 | - |
| - | - | `uid` | numeric(28,0) | - | ✅ | IDENTITY | 唯一識別碼 | - |
| - | - | `ie_ymd` | nvarchar | 10 | ✅ | '' | 建立日期 | - |
| - | - | `ie_time` | nvarchar | 11 | ✅ | '' | 建立時間 | - |
| - | - | `ie_user` | nvarchar | 20 | ✅ | '' | 建立人員 | - |
| - | - | `ie_lymd` | nvarchar | 10 | ✅ | '' | 修改日期 | - |
| - | - | `ie_ltime` | nvarchar | 11 | ✅ | '' | 修改時間 | - |
| - | - | `ie_luser` | nvarchar | 20 | ✅ | '' | 修改人員 | - |
| - | - | `ie_cymd` | nvarchar | 10 | ✅ | '' | 確認日期 | - |
| - | - | `ie_ctime` | nvarchar | 11 | ✅ | '' | 確認時間 | - |
| - | - | `ie_cuser` | nvarchar | 20 | ✅ | '' | 確認人員 | - |
| - | - | `ie_cancel` | nvarchar | 1 | ✅ | '' | 取消標記 | - |

### 2.3 計算欄位說明

**注意**: `R_PA_RESTA` 和 `R_PA_RESTJ` 是計算欄位，不在 `iepa02h` 資料表中，而是透過 JOIN 或計算取得。

**計算來源**:
- `R_PA_RESTA`: 從 `iepa03d1` 或其他統計表計算
  ```sql
  SELECT SUM(pa_hour) 
  FROM iepa03d1 
  WHERE pa_no = @pa_no 
    AND pa_ym LIKE @pa_yy + '%'
    AND pa_type = 'A'  -- 特休
  ```
- `R_PA_RESTJ`: 從 `iepa03d1` 或其他統計表計算
  ```sql
  SELECT SUM(pa_hour) 
  FROM iepa03d1 
  WHERE pa_no = @pa_no 
    AND pa_ym LIKE @pa_yy + '%'
    AND pa_type = 'J'  -- 病假
  ```

**資料表**: `iepa03d1` (考勤統計檔)
- 用於統計各假別的使用情況
- 主要欄位: `pa_no`, `pa_ym`, `pa_type`, `pa_hour`

### 2.4 C# Entity 設計

```csharp
[Table("iepa02h", Schema = "iemis")]
public class AttendanceHeader
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_no")]
    public string EmployeeNo { get; set; }
    
    [Required]
    [StringLength(4)]
    [Column("pa_yy")]
    public string Year { get; set; }
    
    // 計算欄位 (不儲存在資料庫)
    [NotMapped]
    public decimal RemainingSpecialLeave { get; set; }  // R_PA_RESTA
    
    [NotMapped]
    public decimal RemainingSickLeave { get; set; }    // R_PA_RESTJ
    
    // 系統欄位
    [Required]
    [StringLength(10)]
    [Column("ie_ymd")]
    public string CreateDate { get; set; }
    
    [Required]
    [StringLength(11)]
    [Column("ie_time")]
    public string CreateTime { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_user")]
    public string CreateUser { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("ie_lymd")]
    public string LastModifyDate { get; set; }
    
    [Required]
    [StringLength(11)]
    [Column("ie_ltime")]
    public string LastModifyTime { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_luser")]
    public string LastModifyUser { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("ie_cymd")]
    public string ConfirmDate { get; set; }
    
    [Required]
    [StringLength(11)]
    [Column("ie_ctime")]
    public string ConfirmTime { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_cuser")]
    public string ConfirmUser { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("ie_cancel")]
    public string CancelFlag { get; set; }
    
    // 導覽屬性
    [ForeignKey("EmployeeNo")]
    public virtual Employee Employee { get; set; }
    
    public virtual ICollection<AttendanceDetail> Details { get; set; }
}
```

---

## 3. 明細檔 (iepa02d1) UI-SQL 對應

### 3.1 資料表結構

**資料表名稱**: `iemis.iepa02d1`  
**主鍵**: `uid` (IDENTITY)  
**叢集索引**: `pa_no` + `pa_dates` + `pa_times`

### 3.2 UI 元件與 SQL 欄位對應表

| UI 元件名稱 | 元件類型 | SQL 欄位名稱 | 資料型別 | 長度/精度 | 必填 | 預設值 | 說明 | 驗證規則 |
|-----------|---------|-------------|---------|----------|------|--------|------|---------|
| tx1PA_DATES | IETextBox | `pa_dates` | nvarchar | 10 | ✅ | '' | 開始日期 | 日期格式、範圍檢查 |
| tx1PA_TIMES | IETextBox | `pa_times` | nvarchar | 5 | ✅ | '' | 開始時間 | 時間格式 (HH:mm) |
| tx1PA_DATEE | IETextBox | `pa_datee` | nvarchar | 10 | ✅ | '' | 結束日期 | 必須 >= 開始日期 |
| tx1PA_TIMEE | IETextBox | `pa_timee` | nvarchar | 5 | ✅ | '' | 結束時間 | 時間格式 (HH:mm) |
| tx1PA_TYPE | IETextBox | `pa_type` | nvarchar | 1 | ✅ | '' | 假別代碼 | 必須存在於 iepasfh |
| tx1PA_DAY | IETextBox | `pa_day` | decimal | 24,4 | ✅ | 0 | 天數 | 數值 >= 0 |
| tx1PA_HOUR | IETextBox | `pa_hour` | decimal | 24,4 | ✅ | 0 | 時數 | 數值 >= 0 |
| tx1PA_DD | IETextBox | `pa_dd` | decimal | 24,4 | ✅ | 0 | 每日時數 | 數值 > 0 |
| tx1PA_YM | IETextBox | `pa_ym` | nvarchar | 7 | ✅ | '' | 年月 | 格式: YYYY/MM |
| tx1PA_NOTEYN | IETextBox | `pa_noteyn` | nvarchar | 1 | - | '' | 是否註記 | Y/N |
| tx1PA_LDAY | IETextBox | `pa_lday` | decimal | 24,4 | ✅ | 0 | 可請假(天/時)數 | 計算欄位 |
| tx1PA_WKLIST | IETextBox | `pa_wklist` | nvarchar | 12 | ✅ | '' | 工作單號 | - |
| tx1PA_SURE | IETextBox | `pa_sure` | nvarchar | 1 | - | '' | 確認狀態 | Y/N |
| tx1PA_DESC | IETextBox | `pa_desc` | nvarchar | 30 | - | '' | 考勤說明 | - |
| tx1IE_CUSER | IETextBox | `ie_cuser` | nvarchar | 20 | - | '' | 確認人 | 顯示欄位: r_ie_cuser |
| - | - | `uid` | numeric | 28,0 | ✅ | IDENTITY | 唯一識別碼 | - |
| - | - | `pa_no` | nvarchar | 8 | ✅ | '' | 員工編號 | FK → iepa00h |
| - | - | `pa_user` | nvarchar | 8 | ✅ | '' | 申請人 | - |
| - | - | `dp_no` | nvarchar | 8 | ✅ | '' | 部門編號 | - |
| - | - | `pa_zhour` | decimal | 24,4 | ✅ | 0 | 總時數 | 計算欄位 |
| - | - | `pa_agent` | nvarchar | 8 | ✅ | '' | 代理人 | - |
| - | - | `pa_allhour` | decimal | 24,4 | ✅ | 0 | 總時數 (天×時+時) | 計算欄位 |
| - | - | `pa_ldatee` | nvarchar | 10 | ✅ | '' | 可請假結束日期 | - |
| - | - | `pa_ldates` | nvarchar | 10 | ✅ | '' | 可請假開始日期 | - |
| - | - | `pa_status` | nvarchar | 2 | ✅ | '' | 狀態 | - |
| - | - | `plan_no` | nvarchar | 10 | ✅ | '' | 計畫編號 | - |
| - | - | `project_code` | nvarchar | 12 | ✅ | '' | 專案代碼 | - |
| - | - | `remk` | nvarchar | 20 | ✅ | '' | 備註 | - |
| - | - | `urgent_level` | nvarchar | 1 | ✅ | '' | 緊急程度 | - |
| - | - | `yn_allm` | nvarchar | 1 | ✅ | '' | 是否全月 | - |
| - | - | `ie_ymd` | nvarchar | 10 | ✅ | '' | 建立日期 | - |
| - | - | `ie_time` | nvarchar | 11 | ✅ | '' | 建立時間 | - |
| - | - | `ie_user` | nvarchar | 20 | ✅ | '' | 建立人員 | - |
| - | - | `ie_lymd` | nvarchar | 10 | ✅ | '' | 修改日期 | - |
| - | - | `ie_ltime` | nvarchar | 11 | ✅ | '' | 修改時間 | - |
| - | - | `ie_luser` | nvarchar | 20 | ✅ | '' | 修改人員 | - |
| - | - | `ie_cymd` | nvarchar | 10 | ✅ | '' | 確認日期 | - |
| - | - | `ie_ctime` | nvarchar | 11 | ✅ | '' | 確認時間 | - |
| - | - | `ie_cancel` | nvarchar | 1 | ✅ | '' | 取消標記 | - |
| - | - | `pa_date` | nvarchar | 10 | ✅ | '' | 日期 (備用) | - |
| - | - | `pa_time` | nvarchar | 5 | ✅ | '' | 時間 (備用) | - |

### 3.3 欄位計算邏輯

#### pa_allhour (總時數)
```sql
pa_allhour = (pa_day * pa_dd) + pa_hour
```

#### pa_zhour (總時數 - 備用)
```sql
-- 從 iepa02d4 彙總總時數
pa_zhour = SUM(pa_hour) 
FROM iepa02d4 
WHERE pa_wklist = @pa_wklist
```

**注意**: `iepa02d4` 是預存程序 `ie_sp_iepa02a` 和 `ie_sp_iepa02b` 產生的臨時明細檔，用於計算每日考勤明細，最終會彙總回 `iepa02d1`。

#### pa_ym (年月)
```sql
pa_ym = LEFT(pa_dates, 7)  -- 從開始日期取得 YYYY/MM
```

### 3.4 C# Entity 設計

```csharp
[Table("iepa02d1", Schema = "iemis")]
public class AttendanceDetail
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_no")]
    public string EmployeeNo { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_dates")]
    public string StartDate { get; set; }
    
    [Required]
    [StringLength(5)]
    [Column("pa_times")]
    public string StartTime { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_datee")]
    public string EndDate { get; set; }
    
    [Required]
    [StringLength(5)]
    [Column("pa_timee")]
    public string EndTime { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_type")]
    public string LeaveType { get; set; }
    
    [Required]
    [Column("pa_day", TypeName = "decimal(24,4)")]
    public decimal Days { get; set; }
    
    [Required]
    [Column("pa_hour", TypeName = "decimal(24,4)")]
    public decimal Hours { get; set; }
    
    [Required]
    [StringLength(7)]
    [Column("pa_ym")]
    public string YearMonth { get; set; }
    
    [Required]
    [Column("pa_dd", TypeName = "decimal(24,4)")]
    public decimal DailyHours { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_user")]
    public string Applicant { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_sure")]
    public string ConfirmStatus { get; set; }
    
    [Required]
    [StringLength(12)]
    [Column("pa_wklist")]
    public string WorkListNo { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("dp_no")]
    public string DepartmentNo { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_noteyn")]
    public string NoteFlag { get; set; }
    
    [Required]
    [Column("pa_lday", TypeName = "decimal(24,4)")]
    public decimal AvailableLeaveDays { get; set; }
    
    [Required]
    [StringLength(30)]
    [Column("pa_desc")]
    public string Description { get; set; }
    
    // 計算欄位
    [NotMapped]
    public decimal TotalHours => (Days * DailyHours) + Hours;
    
    [Required]
    [Column("pa_allhour", TypeName = "decimal(24,4)")]
    public decimal AllHours { get; set; }
    
    [Required]
    [Column("pa_zhour", TypeName = "decimal(24,4)")]
    public decimal TotalHours2 { get; set; }
    
    // 系統欄位
    [Required]
    [StringLength(10)]
    [Column("ie_ymd")]
    public string CreateDate { get; set; }
    
    [Required]
    [StringLength(11)]
    [Column("ie_time")]
    public string CreateTime { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_user")]
    public string CreateUser { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_cuser")]
    public string ConfirmUser { get; set; }
    
    // 導覽屬性
    [ForeignKey("EmployeeNo")]
    public virtual Employee Employee { get; set; }
    
    [ForeignKey("LeaveType")]
    public virtual LeaveType LeaveTypeInfo { get; set; }
    
    [ForeignKey("EmployeeNo")]
    public virtual AttendanceHeader Header { get; set; }
}
```

---

## 4. 關聯資料表 UI-SQL 對應

### 4.1 iepaa5d1 (年度設定檔) - YearSetting Entity

**資料表名稱**: `iemis.iepaa5d1`  
**主鍵**: `uid` (IDENTITY)  
**用途**: 儲存員工年度特休設定資料，用於計算特休可請假時數

**C# Entity 設計**:
```csharp
[Table("iepaa5d1", Schema = "iemis")]
public class YearSetting
{
    [Key]
    [Column("uid", TypeName = "numeric(28,0)")]
    public decimal Uid { get; set; }

    [Required]
    [Column("pa_no")]
    [StringLength(8)]
    public string EmployeeNo { get; set; } = string.Empty;

    [Required]
    [Column("pa_dates")]
    [StringLength(10)]
    public string StartDate { get; set; } = string.Empty; // 年度開始日期

    [Required]
    [Column("pa_datee")]
    [StringLength(10)]
    public string EndDate { get; set; } = string.Empty; // 年度結束日期

    [Column("pa_yhour", TypeName = "decimal(24,4)")]
    public decimal? YearHours { get; set; } // 年度時數

    [Column("pa_lhour", TypeName = "decimal(24,4)")]
    public decimal? LastYearRemainingHours { get; set; } // 去年剩餘時數

    [Column("pa_adjhour", TypeName = "decimal(24,4)")]
    public decimal? AdjustedHours { get; set; } // 調整時數

    [Column("pa_yms")]
    [StringLength(7)]
    public string? CrossYearStartMonth { get; set; } // 跨年度開始日期 (YYYY/MM)

    [Column("pa_yme")]
    [StringLength(7)]
    public string? CrossYearEndMonth { get; set; } // 跨年度結束日期/特休到期日 (YYYY/MM)

    [ForeignKey("EmployeeNo")]
    public virtual Employee? Employee { get; set; }
}
```

**主要用途**:
- 用於 `PAA5_E1` 函數計算特休可請假時數
- 提供跨年度特休設定（`pa_yms`、`pa_yme`）
- 儲存去年剩餘特休時數（`pa_lhour`）

---

### 4.2 iepabhh (人事異動年度檔) - EmployeeYearlyRecord Entity

**資料表名稱**: `iemis.iepabhh`  
**主鍵**: `uid` (IDENTITY)  
**用途**: 儲存員工年度相關資料，包括剩餘補休時數和剩餘特休時數

**C# Entity 設計**:
```csharp
[Table("iepabhh", Schema = "iemis")]
public class EmployeeYearlyRecord
{
    [Key]
    [Column("uid", TypeName = "numeric(28,0)")]
    public decimal Uid { get; set; }

    [Required]
    [Column("pa_no")]
    [StringLength(8)]
    public string EmployeeNo { get; set; } = string.Empty;

    [Required]
    [Column("pa_ym")]
    [StringLength(7)]
    public string YearMonth { get; set; } = string.Empty; // 年月 (YYYY/MM)

    [Column("pa_restj", TypeName = "decimal(24,4)")]
    public decimal? RemainingRestHours { get; set; } // 剩餘補休時數

    [Column("pa_resta", TypeName = "decimal(24,4)")]
    public decimal? RemainingSpecialLeaveHours { get; set; } // 剩餘特休時數

    [ForeignKey("EmployeeNo")]
    public virtual Employee? Employee { get; set; }
}
```

**主要用途**:
- 儲存去年12月剩餘補休時數（`pa_restj`）
- 儲存去年12月剩餘特休時數（`pa_resta`）
- 用於計算當年度可請假時數

---

### 4.3 iepa03d1 (考勤統計檔) - AttendanceStatistics Entity

**資料表名稱**: `iemis.iepa03d1`  
**主鍵**: `uid` (IDENTITY)  
**用途**: 統計各假別的使用情況，特別是補休的累積時數

**C# Entity 設計**:
```csharp
[Table("iepa03d1", Schema = "iemis")]
public class AttendanceStatistics
{
    [Key]
    [Column("uid", TypeName = "numeric(28,0)")]
    public decimal Uid { get; set; }

    [Required]
    [Column("pa_no")]
    [StringLength(8)]
    public string EmployeeNo { get; set; } = string.Empty;

    [Required]
    [Column("pa_ym")]
    [StringLength(7)]
    public string YearMonth { get; set; } = string.Empty; // 年月 (YYYY/MM)

    [Required]
    [Column("pa_date")]
    [StringLength(10)]
    public string Date { get; set; } = string.Empty; // 日期

    [Column("pa_type")]
    [StringLength(1)]
    public string? LeaveType { get; set; } // 假別代碼

    [Column("pa_rest")]
    [StringLength(1)]
    public string? RestFlag { get; set; } // 是否補休 (Y=是, S=特殊補休)

    [Column("pa_hour", TypeName = "decimal(24,4)")]
    public decimal? Hours { get; set; } // 時數

    [Column("pa_amt2", TypeName = "decimal(24,4)")]
    public decimal? Hours2 { get; set; } // 時數2 (備用)

    [Column("pa_eat", TypeName = "decimal(24,4)")]
    public decimal? EatHours { get; set; } // 用餐時間

    [Column("pa_amt", TypeName = "decimal(24,4)")]
    public decimal? Amount { get; set; } // 金額

    [Required]
    [Column("pa_sure")]
    [StringLength(1)]
    public string ConfirmStatus { get; set; } = string.Empty; // 確認狀態 (Y/N)

    [ForeignKey("EmployeeNo")]
    public virtual Employee? Employee { get; set; }
}
```

**主要用途**:
- 統計補休累積時數（`pa_rest='Y'` 或 `'S'` 且 `pa_sure='Y'`）
- 用於計算剩餘補休時數

---

## 5. 輔助資料表說明

### 5.1 iepa02d4 (考勤日明細檔)

**用途**: 預存程序 `ie_sp_iepa02a` 和 `ie_sp_iepa02b` 使用，用於計算每日考勤明細

**主要欄位**:
- `pa_no`: 員工編號
- `pa_date`: 日期
- `pa_dates`: 開始日期 (原始請假開始日期)
- `pa_time1`: 開始時間 (原始請假開始時間)
- `pa_times`: 開始時間 (實際上班開始時間)
- `pa_timee`: 結束時間 (實際上班結束時間)
- `pa_type`: 假別代碼
- `pa_day`: 天數 (0 或 1)
- `pa_hour`: 時數
- `pa_peno1`: 班別代碼
- `pa_pehour`: 班別時數
- `pa_wklist`: 工作單號
- `pa_sure`: 確認狀態

**用途說明**:
- 預存程序會將請假資料拆解成每日明細
- 用於計算實際請假天數和時數
- 最終會彙總回 `iepa02d1`

### 4.2 iepa02d5 (考勤異常檔)

**用途**: 記錄考勤計算異常情況

**主要欄位**:
- `pa_no`: 員工編號
- `pa_date`: 日期
- `pa_times`: 時間
- `pa_openo1`: 原始班別代碼
- `pa_npeno1`: 新班別代碼
- `pa_ohour`: 原始時數
- `pa_nhour`: 新時數
- `pa_desc`: 異常說明
- `pa_wklist`: 工作單號

**用途說明**:
- 當上班時段或每日工時不相同時記錄
- 用於提醒需要手工調整

---

## 5. 輔助資料表說明

### 5.1 iepa02d4 (考勤日明細檔)

**用途**: 預存程序 `ie_sp_iepa02a` 和 `ie_sp_iepa02b` 使用，用於計算每日考勤明細

**主要欄位**:
- `pa_no`: 員工編號
- `pa_date`: 日期
- `pa_dates`: 開始日期 (原始請假開始日期)
- `pa_time1`: 開始時間 (原始請假開始時間)
- `pa_times`: 開始時間 (實際上班開始時間)
- `pa_timee`: 結束時間 (實際上班結束時間)
- `pa_type`: 假別代碼
- `pa_day`: 天數 (0 或 1)
- `pa_hour`: 時數
- `pa_peno1`: 班別代碼
- `pa_pehour`: 班別時數
- `pa_wklist`: 工作單號
- `pa_sure`: 確認狀態

**用途說明**:
- 預存程序會將請假資料拆解成每日明細
- 用於計算實際請假天數和時數
- 最終會彙總回 `iepa02d1`

### 5.2 iepa02d5 (考勤異常檔)

**用途**: 記錄考勤計算異常情況

**主要欄位**:
- `pa_no`: 員工編號
- `pa_date`: 日期
- `pa_times`: 時間
- `pa_openo1`: 原始班別代碼
- `pa_npeno1`: 新班別代碼
- `pa_ohour`: 原始時數
- `pa_nhour`: 新時數
- `pa_desc`: 異常說明
- `pa_wklist`: 工作單號

**用途說明**:
- 當上班時段或每日工時不相同時記錄
- 用於提醒需要手工調整

---

## 6. 預存程序參數對應

### 6.1 ie_sp_iepa02a (批次新增考勤)

#### 主要欄位對應

| UI 用途 | SQL 欄位名稱 | 資料型別 | 說明 | 查詢用途 |
|---------|-------------|---------|------|---------|
| 員工選擇 | `pa_no` | nvarchar(8) | 員工編號 | 主鍵 |
| 員工顯示 | `pa_name` | nvarchar(30) | 員工姓名 | 顯示欄位 |
| 部門過濾 | `dp_no` | nvarchar(8) | 部門編號 | 權限控制 |
| 到職日期 | `pa_indat` | nvarchar(10) | 到職日期 | 日期範圍驗證 |
| 離職日期 | `pa_oudat` | nvarchar(10) | 離職日期 | 日期範圍驗證 |
| 職等 | `pa_wlev` | nvarchar(3) | 職等 | 權限控制 |
| 成本中心 | `pa_cost` | nvarchar(1) | 成本中心 | 權限控制 (D=直接) |
| 班別 | `pa_peno` | nvarchar(5) | 班別代碼 | 班別查詢 |

#### 查詢 SQL 範例

```sql
-- 員工選擇視窗
SELECT pa_no, pa_name 
FROM iepa00h WITH (nolock) 
WHERE pa_no >= @PA_NOL 
  AND pa_no <= @PA_NOH
  AND (pa_oudat = '' OR SUBSTRING(pa_oudat, 1, 4) >= @PA_YY)
  AND SUBSTRING(pa_indat, 1, 4) <= @PA_YY
  AND [權限條件]
ORDER BY pa_no
```

### 4.2 iepasfh (假別設定檔)

#### 主要欄位對應

| UI 用途 | SQL 欄位名稱 | 資料型別 | 說明 | 查詢用途 |
|---------|-------------|---------|------|---------|
| 假別選擇 | `pa_typ` | nvarchar(1) | 假別代碼 | 主鍵 |
| 假別顯示 | `pa_name` | nvarchar(8) | 假別名稱 | 顯示欄位 |
| 每日時數 | `pa_day` | decimal(24,4) | 每日時數 | 計算用 |
| 請假單位 | `pa_unit1` | nvarchar(1) | 請假單位 | 計算規則 (A=15分, B=30分, C=1小時, D=半天, E=1天) |
| 班別時段 | `pa_shif` | decimal(24,4) | 班別時段 | - |
| 時數 | `pa_hours` | decimal(24,4) | 時數 | - |

#### 查詢 SQL 範例

```sql
-- 假別選擇視窗
SELECT pa_typ, pa_name 
FROM iepasfh WITH (nolock)
ORDER BY pa_typ
```

### 4.3 iepameh (權限設定檔)

#### 主要欄位對應

| UI 用途 | SQL 欄位名稱 | 資料型別 | 說明 | 查詢用途 |
|---------|-------------|---------|------|---------|
| 權限編號 | `pa_no` | nvarchar(8) | 權限編號 | 主鍵 (與 pa_type 組合) |
| 員工編號下限 | `wa_nol` | nvarchar(8) | 員工編號下限 | 權限範圍 |
| 員工編號上限 | `wa_noh` | nvarchar(8) | 員工編號上限 | 權限範圍 |
| 部門編號下限 | `dp_nol` | nvarchar(8) | 部門編號下限 | 權限範圍 |
| 部門編號上限 | `dp_noh` | nvarchar(8) | 部門編號上限 | 權限範圍 |
| 職等下限 | `pa_wlevl` | nvarchar(3) | 職等下限 | 權限範圍 |
| 職等上限 | `pa_wlevh` | nvarchar(3) | 職等上限 | 權限範圍 |
| 成本中心類別 | `pa_kind` | nvarchar(1) | 成本中心類別 | 1=直接, 2=間接, 3=全部 |

#### 查詢 SQL 範例

```sql
-- 取得權限設定
SELECT wa_nol, wa_noh, dp_nol, dp_noh, pa_wlevl, pa_wlevh, pa_kind
FROM iepameh WITH (nolock)
WHERE pa_no = @PA_NO
```

---

## 6. 預存程序參數對應

### 5.1 ie_sp_iepa02a (批次新增考勤)

#### 參數對應表

| 預存程序參數 | 資料型別 | UI 來源 | 說明 | 預設值處理 |
|------------|---------|---------|------|-----------|
| `@wPA_NOL` | varchar(10) | 批次處理表單 | 員工編號下限 | 空值 = MIN(pa_no) |
| `@wPA_NOH` | varchar(10) | 批次處理表單 | 員工編號上限 | 空值 = MAX(pa_no) |
| `@wPA_DATES` | varchar(10) | tx2PA_DATES | 開始日期 | 空值 = GETDATE() |
| `@wPA_DATEE` | varchar(10) | tx2PA_DATEE | 結束日期 | 空值 = GETDATE() |
| `@wPA_TYPE` | varchar(2) | tx2PA_TYPE | 假別代碼 | - |
| `@wPA_WKLIST` | varchar(20) | tx2PA_WKLIST | 工作單號 | - |
| `@wPA_TIMES` | varchar(6) | tx2PA_TIMES | 開始時間 | - |
| `@wPA_TIMEE` | varchar(6) | tx2PA_TIMEE | 結束時間 | - |
| `@wPA_LIST` | varchar(20) | - | 工作單號清單 | - |
| `@UserID` | varchar(20) | IEC.UserName | 使用者ID | - |

#### 功能說明

1. **批次處理邏輯**
   - 根據員工編號範圍、日期範圍批次新增考勤資料
   - 處理個人行事曆和班別行事曆
   - 計算請假天數和時數
   - 考慮休息時間

2. **計算規則**
   - 整天請假: `pa_day = 1`, `pa_hour = pa_hour` (班別時數)
   - 不滿一天: 計算實際請假時數，扣除休息時間
   - 請假單位計算 (根據 `pa_unit1`):
     - A: 15分鐘計
     - B: 半小時計
     - C: 1小時計
     - D: 半天計
     - E: 一天計

#### C# 對應方法

```csharp
public async Task BatchInsertAttendanceAsync(
    string employeeNoFrom,
    string employeeNoTo,
    string startDate,
    string endDate,
    string leaveType,
    string workListNo,
    string startTime,
    string endTime,
    string userId)
{
    var parameters = new[]
    {
        new SqlParameter("@wPA_NOL", employeeNoFrom ?? (object)DBNull.Value),
        new SqlParameter("@wPA_NOH", employeeNoTo ?? (object)DBNull.Value),
        new SqlParameter("@wPA_DATES", startDate ?? (object)DBNull.Value),
        new SqlParameter("@wPA_DATEE", endDate ?? (object)DBNull.Value),
        new SqlParameter("@wPA_TYPE", leaveType),
        new SqlParameter("@wPA_WKLIST", workListNo ?? (object)DBNull.Value),
        new SqlParameter("@wPA_TIMES", startTime ?? (object)DBNull.Value),
        new SqlParameter("@wPA_TIMEE", endTime ?? (object)DBNull.Value),
        new SqlParameter("@wPA_LIST", (object)DBNull.Value),
        new SqlParameter("@UserID", userId)
    };
    
    await _context.Database.ExecuteSqlRawAsync(
        "EXEC iemis.ie_sp_iepa02a @wPA_NOL, @wPA_NOH, @wPA_DATES, @wPA_DATEE, @wPA_TYPE, @wPA_WKLIST, @wPA_TIMES, @wPA_TIMEE, @wPA_LIST, @UserID",
        parameters);
}
```

### 6.2 ie_sp_iepa02b (批次更新考勤)

#### 參數對應表

| 預存程序參數 | 資料型別 | UI 來源 | 說明 |
|------------|---------|---------|------|
| `@wPA_NOL` | varchar(10) | 查詢條件 | 員工編號下限 |
| `@wPA_NOH` | varchar(10) | 查詢條件 | 員工編號上限 |
| `@xPA_DATES` | varchar(10) | 查詢條件 | 開始日期 |
| `@xPA_DATEE` | varchar(10) | 查詢條件 | 結束日期 |
| `@UserID` | varchar(20) | IEC.UserName | 使用者ID |

#### 功能說明

1. **批次更新邏輯**
   - 根據條件查詢現有考勤資料
   - 重新計算請假天數和時數
   - 更新 `iepa02d1` 的 `pa_day`, `pa_hour`, `pa_zhour`
   - 檢查上班時段是否變更

2. **更新欄位**
   ```sql
   -- 更新天數 (整天請假)
   UPDATE iepa02d1 
   SET pa_day = b.pa_day 
   FROM (
       SELECT pa_wklist, SUM(pa_day) pa_day 
       FROM iepa02d4 
       WHERE pa_day = 1 AND pa_wklist = @wPA_WKLIST 
       GROUP BY pa_wklist
   ) b 
   WHERE iepa02d1.pa_wklist = b.pa_wklist
   
   -- 更新時數 (不滿一天)
   UPDATE iepa02d1 
   SET pa_hour = b.pa_hour 
   FROM (
       SELECT pa_wklist, SUM(pa_hour) pa_hour 
       FROM iepa02d4 
       WHERE pa_day = 0 AND pa_wklist = @wPA_WKLIST 
       GROUP BY pa_wklist
   ) b 
   WHERE iepa02d1.pa_wklist = b.pa_wklist
   
   -- 更新總時數
   UPDATE iepa02d1 
   SET pa_zhour = b.pa_hour 
   FROM (
       SELECT pa_wklist, SUM(pa_hour) pa_hour 
       FROM iepa02d4 
       WHERE pa_wklist = @wPA_WKLIST 
       GROUP BY pa_wklist
   ) b 
   WHERE iepa02d1.pa_wklist = b.pa_wklist
   ```

---

## 7. C# Entity 設計建議

### 7.1 完整 Entity 設計

```csharp
// AttendanceHeader.cs
[Table("iepa02h", Schema = "iemis")]
public class AttendanceHeader
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    [Column("uid")]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_no")]
    public string EmployeeNo { get; set; }
    
    [Required]
    [StringLength(4)]
    [Column("pa_yy")]
    public string Year { get; set; }
    
    // 系統欄位
    [Required]
    [StringLength(10)]
    [Column("ie_ymd")]
    public string CreateDate { get; set; }
    
    [Required]
    [StringLength(11)]
    [Column("ie_time")]
    public string CreateTime { get; set; }
    
    [Required]
    [StringLength(20)]
    [Column("ie_user")]
    public string CreateUser { get; set; }
    
    // 導覽屬性
    [ForeignKey("EmployeeNo")]
    public virtual Employee Employee { get; set; }
    
    public virtual ICollection<AttendanceDetail> Details { get; set; }
}

// AttendanceDetail.cs
[Table("iepa02d1", Schema = "iemis")]
public class AttendanceDetail
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    [Column("uid")]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_no")]
    public string EmployeeNo { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_dates")]
    public string StartDate { get; set; }
    
    [Required]
    [StringLength(5)]
    [Column("pa_times")]
    public string StartTime { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_datee")]
    public string EndDate { get; set; }
    
    [Required]
    [StringLength(5)]
    [Column("pa_timee")]
    public string EndTime { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_type")]
    public string LeaveType { get; set; }
    
    [Required]
    [Column("pa_day", TypeName = "decimal(24,4)")]
    public decimal Days { get; set; }
    
    [Required]
    [Column("pa_hour", TypeName = "decimal(24,4)")]
    public decimal Hours { get; set; }
    
    [Required]
    [StringLength(7)]
    [Column("pa_ym")]
    public string YearMonth { get; set; }
    
    [Required]
    [Column("pa_dd", TypeName = "decimal(24,4)")]
    public decimal DailyHours { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_user")]
    public string Applicant { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_sure")]
    public string ConfirmStatus { get; set; }
    
    [Required]
    [StringLength(12)]
    [Column("pa_wklist")]
    public string WorkListNo { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("dp_no")]
    public string DepartmentNo { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_noteyn")]
    public string NoteFlag { get; set; }
    
    [Required]
    [Column("pa_lday", TypeName = "decimal(24,4)")]
    public decimal AvailableLeaveDays { get; set; }
    
    [Required]
    [StringLength(30)]
    [Column("pa_desc")]
    public string Description { get; set; }
    
    [Required]
    [Column("pa_allhour", TypeName = "decimal(24,4)")]
    public decimal AllHours { get; set; }
    
    // 導覽屬性
    [ForeignKey("EmployeeNo")]
    public virtual Employee Employee { get; set; }
    
    [ForeignKey("LeaveType")]
    public virtual LeaveType LeaveTypeInfo { get; set; }
}

// Employee.cs (部分欄位)
[Table("iepa00h", Schema = "iemis")]
public class Employee
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    [Column("uid")]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_no")]
    public string EmployeeNo { get; set; }
    
    [Required]
    [StringLength(30)]
    [Column("pa_name")]
    public string EmployeeName { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("dp_no")]
    public string DepartmentNo { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_indat")]
    public string HireDate { get; set; }
    
    [Required]
    [StringLength(10)]
    [Column("pa_oudat")]
    public string LeaveDate { get; set; }
    
    [Required]
    [StringLength(3)]
    [Column("pa_wlev")]
    public string JobLevel { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_cost")]
    public string CostCenter { get; set; }
    
    [Required]
    [StringLength(5)]
    [Column("pa_peno")]
    public string ShiftCode { get; set; }
}

// LeaveType.cs
[Table("iepasfh", Schema = "iemis")]
public class LeaveType
{
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    [Column("uid")]
    public long Uid { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_typ")]
    public string LeaveTypeCode { get; set; }
    
    [Required]
    [StringLength(8)]
    [Column("pa_name")]
    public string LeaveTypeName { get; set; }
    
    [Required]
    [Column("pa_day", TypeName = "decimal(24,4)")]
    public decimal DailyHours { get; set; }
    
    [Required]
    [StringLength(1)]
    [Column("pa_unit1")]
    public string UnitType { get; set; }  // A=15分, B=30分, C=1小時, D=半天, E=1天
}
```

### 7.2 DTO 設計 (用於 API)

```csharp
// AttendanceHeaderDto.cs
public class AttendanceHeaderDto
{
    public long Uid { get; set; }
    public string EmployeeNo { get; set; }
    public string EmployeeName { get; set; }  // 從 Employee 取得
    public string Year { get; set; }
    public decimal RemainingSpecialLeave { get; set; }  // 計算欄位
    public decimal RemainingSickLeave { get; set; }     // 計算欄位
    public List<AttendanceDetailDto> Details { get; set; }
}

// AttendanceDetailDto.cs
public class AttendanceDetailDto
{
    public long Uid { get; set; }
    public string EmployeeNo { get; set; }
    public string StartDate { get; set; }
    public string StartTime { get; set; }
    public string EndDate { get; set; }
    public string EndTime { get; set; }
    public string LeaveType { get; set; }
    public string LeaveTypeName { get; set; }  // 從 LeaveType 取得
    public decimal Days { get; set; }
    public decimal Hours { get; set; }
    public decimal DailyHours { get; set; }
    public string YearMonth { get; set; }
    public string WorkListNo { get; set; }
    public string ConfirmStatus { get; set; }
    public string Description { get; set; }
    public decimal AvailableLeaveDays { get; set; }
    public decimal TotalHours { get; set; }  // 計算欄位
}
```

---

## 8. 資料驗證規則對應

### 8.1 UI 驗證規則與 SQL 約束對應

| UI 驗證規則 | SQL 約束 | 驗證時機 | 錯誤訊息 |
|-----------|---------|---------|---------|
| `DataAllowBlank = False` | `NOT NULL` | CheckOut | 欄位必填 |
| `DataRange = "0"` | - | CheckOut | 數值範圍檢查 |
| `FieldType2 = 2` (日期) | `nvarchar(10)` | CheckOut | 日期格式檢查 |
| `FieldType2 = 3` (時間) | `nvarchar(5)` | CheckOut | 時間格式檢查 (HH:mm) |
| `FieldType2 = 1` (數值) | `decimal(24,4)` | CheckOut | 數值格式檢查 |
| `SelectType = 2` | `FOREIGN KEY` | CheckOut | 外鍵存在性檢查 |
| 日期範圍檢查 | - | CheckOut | 日期必須在系統日期範圍內 |
| 年度一致性 | - | CheckOut | 日期年度必須等於主檔年度 |
| 假別順序檢查 | - | CheckOut | 假別申請順序檢查 |

### 8.2 驗證規則實作建議

```csharp
// AttendanceDetailValidator.cs
public class AttendanceDetailValidator : AbstractValidator<AttendanceDetailDto>
{
    public AttendanceDetailValidator()
    {
        RuleFor(x => x.EmployeeNo)
            .NotEmpty().WithMessage("員工編號為必填")
            .MaximumLength(8).WithMessage("員工編號長度不能超過8");
        
        RuleFor(x => x.StartDate)
            .NotEmpty().WithMessage("開始日期為必填")
            .Matches(@"^\d{4}/\d{2}/\d{2}$").WithMessage("開始日期格式錯誤 (YYYY/MM/DD)");
        
        RuleFor(x => x.StartTime)
            .NotEmpty().WithMessage("開始時間為必填")
            .Matches(@"^\d{2}:\d{2}$").WithMessage("開始時間格式錯誤 (HH:mm)");
        
        RuleFor(x => x.EndDate)
            .NotEmpty().WithMessage("結束日期為必填")
            .GreaterThanOrEqualTo(x => x.StartDate).WithMessage("結束日期必須大於等於開始日期");
        
        RuleFor(x => x.LeaveType)
            .NotEmpty().WithMessage("假別為必填")
            .MaximumLength(1).WithMessage("假別長度不能超過1");
        
        RuleFor(x => x.Days)
            .GreaterThanOrEqualTo(0).WithMessage("天數必須大於等於0");
        
        RuleFor(x => x.Hours)
            .GreaterThanOrEqualTo(0).WithMessage("時數必須大於等於0");
        
        RuleFor(x => x.DailyHours)
            .GreaterThan(0).WithMessage("每日時數必須大於0");
    }
}
```

---

## 9. 索引與效能考量

### 9.1 現有索引分析

#### iepa02h 索引

| 索引名稱 | 類型 | 欄位 | 用途 |
|---------|------|------|------|
| `iepa02h_1` | Clustered Unique | `pa_yy`, `pa_no` | 主查詢索引 |
| `iepa02h_2` | NonClustered | `pa_no` | 員工查詢 |

#### iepa02d1 索引

| 索引名稱 | 類型 | 欄位 | 用途 |
|---------|------|------|------|
| `iepa02d1_1` | Clustered | `pa_no`, `pa_dates`, `pa_times` | 主查詢索引 |
| `iepa02d1_2` | NonClustered | `pa_no`, `pa_dates`, `pa_times` | 重複索引 (可考慮移除) |
| `iepa02d1_3` | NonClustered | `pa_no`, `pa_ym` | 年月查詢 |
| `iepa02d1_4` | NonClustered | `pa_dates` | 日期查詢 |
| `iepa02d1_6` | NonClustered | `pa_sure` | 確認狀態查詢 |
| `iepa02d1_8` | NonClustered | `pa_type` | 假別查詢 |
| `iepa02d1_9` | NonClustered | `pa_wklist` | 工作單號查詢 |
| `iepa02d1_10` | NonClustered | `pa_datee` | 結束日期查詢 |

### 9.2 建議新增索引

```sql
-- 複合索引: 員工 + 確認狀態 (常用查詢)
CREATE NONCLUSTERED INDEX [ix_iepa02d1_pa_no_sure] 
ON [iemis].[iepa02d1] ([pa_no], [pa_sure])
INCLUDE ([pa_dates], [pa_type], [pa_day], [pa_hour])

-- 複合索引: 日期範圍查詢
CREATE NONCLUSTERED INDEX [ix_iepa02d1_date_range] 
ON [iemis].[iepa02d1] ([pa_dates], [pa_datee])
INCLUDE ([pa_no], [pa_type], [pa_sure])
```

### 9.3 查詢優化建議

1. **使用 NOLOCK 提示**
   ```sql
   SELECT * FROM iepa02d1 WITH (nolock) WHERE ...
   ```

2. **避免 SELECT ***
   ```sql
   -- 不好
   SELECT * FROM iepa02d1
   
   -- 好
   SELECT pa_no, pa_dates, pa_times, pa_type, pa_day, pa_hour 
   FROM iepa02d1
   ```

3. **使用參數化查詢**
   ```csharp
   // 避免 SQL Injection
   var sql = "SELECT * FROM iepa02d1 WHERE pa_no = @pa_no";
   var parameters = new[] { new SqlParameter("@pa_no", employeeNo) };
   ```

---

## 10. Blazor Server 元件對應表

### 10.1 輸入元件對應

| VB6 元件 | SQL 欄位 | Blazor Server 元件 | 資料型別 | 驗證規則 |
|---------|---------|-------------------|---------|---------|
| txhPA_YY | `pa_yy` | `<InputText>` | string | Required, Length(4), Pattern(^\d{4}$) |
| txhPA_NO | `pa_no` | `<EmployeeSelector>` | string | Required, Length(8) |
| tx1PA_DATES | `pa_dates` | `<InputDate>` | DateTime | Required, DateRange |
| tx1PA_TIMES | `pa_times` | `<InputTime>` | TimeSpan | Required, Format(HH:mm) |
| tx1PA_DATEE | `pa_datee` | `<InputDate>` | DateTime | Required, >= StartDate |
| tx1PA_TIMEE | `pa_timee` | `<InputTime>` | TimeSpan | Required, Format(HH:mm) |
| tx1PA_TYPE | `pa_type` | `<Select>` | string | Required, ForeignKey(iepasfh) |
| tx1PA_DAY | `pa_day` | `<InputNumber>` | decimal | Required, Min(0), Precision(24,4) |
| tx1PA_HOUR | `pa_hour` | `<InputNumber>` | decimal | Required, Min(0), Precision(24,4) |
| tx1PA_DD | `pa_dd` | `<InputNumber>` | decimal | Required, Min(0), Precision(24,4) |
| tx1PA_YM | `pa_ym` | `<InputText>` | string | Required, Length(7), Pattern(^\d{4}/\d{2}$) |
| tx1PA_NOTEYN | `pa_noteyn` | `<InputCheckbox>` | bool | - |
| tx1PA_LDAY | `pa_lday` | `<InputNumber>` | decimal | ReadOnly, Calculated |
| tx1PA_WKLIST | `pa_wklist` | `<InputText>` | string | Required, Length(12) |
| tx1PA_SURE | `pa_sure` | `<InputCheckbox>` | bool | - |
| tx1PA_DESC | `pa_desc` | `<InputTextArea>` | string | MaxLength(30) |

### 10.2 顯示元件對應

| VB6 元件 | SQL 欄位 | Blazor Server 元件 | 說明 |
|---------|---------|-------------------|------|
| txhR_PA_RESTA | `R_PA_RESTA` | `<Display>` | 計算欄位，從統計表取得 |
| txhR_PA_RESTJ | `R_PA_RESTJ` | `<Display>` | 計算欄位，從統計表取得 |
| tx1IE_CUSER | `ie_cuser` | `<UserSelector>` | 顯示確認人姓名 |

---

## 11. API 端點設計建議

### 11.1 RESTful API 設計

```csharp
// AttendanceController.cs
[ApiController]
[Route("api/[controller]")]
public class AttendanceController : ControllerBase
{
    // GET: api/attendance?year=2024&employeeNo=00001
    [HttpGet]
    public async Task<ActionResult<AttendanceHeaderDto>> GetAttendance(
        [FromQuery] string year,
        [FromQuery] string employeeNo)
    {
        // 查詢邏輯
    }
    
    // GET: api/attendance/{uid}
    [HttpGet("{uid}")]
    public async Task<ActionResult<AttendanceHeaderDto>> GetAttendance(long uid)
    {
        // 查詢邏輯
    }
    
    // POST: api/attendance
    [HttpPost]
    public async Task<ActionResult<AttendanceHeaderDto>> CreateAttendance(
        [FromBody] AttendanceHeaderDto dto)
    {
        // 新增邏輯
    }
    
    // PUT: api/attendance/{uid}
    [HttpPut("{uid}")]
    public async Task<IActionResult> UpdateAttendance(
        long uid,
        [FromBody] AttendanceHeaderDto dto)
    {
        // 更新邏輯
    }
    
    // DELETE: api/attendance/{uid}
    [HttpDelete("{uid}")]
    public async Task<IActionResult> DeleteAttendance(long uid)
    {
        // 刪除邏輯
    }
    
    // POST: api/attendance/{uid}/confirm
    [HttpPost("{uid}/confirm")]
    public async Task<IActionResult> ConfirmAttendance(
        long uid,
        [FromBody] ConfirmRequest request)
    {
        // 確認邏輯
    }
    
    // POST: api/attendance/batch
    [HttpPost("batch")]
    public async Task<IActionResult> BatchInsertAttendance(
        [FromBody] BatchInsertRequest request)
    {
        // 批次新增邏輯
    }
}
```

---

## 12. 資料對應檢查清單

### 12.1 UI 元件對應檢查

- [ ] 所有 UI 元件都有對應的 SQL 欄位
- [ ] 所有必填欄位都有 `DataAllowBlank = False` 或 `Required` 屬性
- [ ] 所有計算欄位都標記為 `NotMapped` 或 `[NotMapped]`
- [ ] 所有外鍵欄位都有對應的導覽屬性

### 12.2 資料型別對應檢查

- [ ] nvarchar → string
- [ ] numeric/decimal → decimal
- [ ] IDENTITY → DatabaseGeneratedOption.Identity
- [ ] 日期時間欄位使用正確的格式

### 12.3 驗證規則檢查

- [ ] UI 驗證規則與 SQL 約束一致
- [ ] 日期格式驗證
- [ ] 時間格式驗證
- [ ] 數值範圍驗證
- [ ] 外鍵存在性驗證

### 12.4 索引檢查

- [ ] 常用查詢欄位都有索引
- [ ] 複合索引設計合理
- [ ] 避免過多索引影響寫入效能

---

**文件版本**: 1.0  
**建立日期**: 2025年  
**最後更新**: 2025年

