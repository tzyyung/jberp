# IEPA02 請假流程圖文檔

## 目錄

1. [系統架構概述](#系統架構概述)
2. [類別圖 (Class Diagram)](#類別圖-class-diagram)
3. [時序圖 (Sequence Diagram)](#時序圖-sequence-diagram)
4. [呼叫追蹤 (Call Tracing)](#呼叫追蹤-call-tracing)
5. [資料流程圖 (Data Flow Diagram)](#資料流程圖-data-flow-diagram)
6. [狀態圖 (State Diagram)](#狀態圖-state-diagram)

---

## 系統架構概述

### 架構分層

```
┌─────────────────────────────────────────────────────────┐
│                    Presentation Layer                    │
│              (Blazor Server Pages/Components)            │
│                  AttendanceManagement.razor              │
└────────────────────┬────────────────────────────────────┘
                     │
┌────────────────────▼────────────────────────────────────┐
│                   Application Layer                       │
│                    AttendanceService                      │
│              (對應 VB6 PA02a.frm Client 端)                │
└────────────────────┬────────────────────────────────────┘
                     │
┌────────────────────▼────────────────────────────────────┐
│                    Domain Layer                           │
│              Pa02BusinessLogicService                    │
│          (對應 VB6 Client\PA\LD001\PA02A.cls)            │
└────────────────────┬────────────────────────────────────┘
                     │
┌────────────────────▼────────────────────────────────────┐
│                 Application Layer                        │
│                 Pa02AppServerService                    │
│            (對應 VB6 APSer\PA\PA02a.cls)                │
└────────────────────┬────────────────────────────────────┘
                     │
┌────────────────────▼────────────────────────────────────┐
│                Infrastructure Layer                      │
│              AttendanceRepository                        │
│              (Entity Framework Core)                    │
└────────────────────┬────────────────────────────────────┘
                     │
┌────────────────────▼────────────────────────────────────┐
│                    Database Layer                         │
│              SQL Server (IEMIS Database)                │
│    iepa02h, iepa02d1, iepaa5d1, iepabhh, iepa03d1      │
└─────────────────────────────────────────────────────────┘
```

### 對應 VB6 架構

| C# 層級 | VB6 對應 | 說明 |
|---------|---------|------|
| Presentation Layer | `PA02a.frm` | UI 表單 |
| Application Layer (AttendanceService) | `PA02a.frm` 業務邏輯 | Client 端業務邏輯 |
| Domain Layer | `Client\PA\LD001\PA02A.cls` | Client 端業務邏輯類別 |
| Application Layer (Pa02AppServerService) | `APSer\PA\PA02a.cls` | App Server 端服務 |
| Infrastructure Layer | `IEServer.OpenRecordSet` | 資料存取層 |
| Database Layer | SQL Server | 資料庫 |

---

## 類別圖 (Class Diagram)

### 1. 主要類別圖

```mermaid
classDiagram
    class AttendanceManagement {
        -AttendanceService attendanceService
        -List~AttendanceHeaderDto~ allHeaders
        -AttendanceHeaderDto headerData
        -List~AttendanceDetailDto~ details
        +OnInitializedAsync()
        +LoadAllHeadersAsync()
        +SelectHeader()
        +LoadDetailsForCurrentHeader()
        +SaveAttendanceHeaderAsync()
        +SaveAttendanceDetailAsync()
        +DeleteAttendanceDetailAsync()
        +ConfirmAttendanceDetailsAsync()
    }
    
    class AttendanceService {
        -IAttendanceRepository _attendanceRepository
        -IEmployeeRepository _employeeRepository
        -IPermissionService _permissionService
        -IPa02AppServer _pa02AppServer
        -IMapper _mapper
        -ValidationService _validationService
        +GetAttendanceHeaderAsync()
        +GetAllAttendanceHeadersAsync()
        +SaveAttendanceHeaderAsync()
        +DeleteAttendanceHeaderAsync()
        +SaveAttendanceDetailAsync()
        +DeleteAttendanceDetailAsync()
        +ConfirmAttendanceDetailsAsync()
    }
    
    class Pa02BusinessLogicService {
        -IPa02AppServer _pa02AppServer
        -IAttendanceRepository _attendanceRepository
        +GetDaysAsync()
        +CalculateRemainingSpecialLeaveAsync()
        +CalculateRemainingSickLeaveAsync()
    }
    
    class Pa02AppServerService {
        -IAttendanceRepository _attendanceRepository
        -CursorPack _cursorPack
        -IConfiguration _configuration
        +GetDataAsync()
        +GetDatad1Async()
        +UpdateAsync()
        +UpdateD1Async()
        +DeleteAsync()
        +DeleteD1Async()
        +SureAsync()
        +GetDaysAsync()
    }
    
    class AttendanceRepository {
        -AttendanceDbContext _context
        -CursorPack _cursorPack
        +GetHeaderAsync()
        +GetAllHeadersAsync()
        +GetDetailsByEmployeeAndYearAsync()
        +CalculateRemainingSpecialLeaveAsync()
        +CalculateRemainingSickLeaveAsync()
        +CalculatePAA5_E1Async()
        +GetYearSettingAsync()
        +GetSystemParameterAsync()
        +IsBetween()
    }
    
    class AttendanceDbContext {
        +DbSet~AttendanceHeader~ AttendanceHeaders
        +DbSet~AttendanceDetail~ AttendanceDetails
        +DbSet~YearSetting~ YearSettings
        +DbSet~EmployeeYearlyRecord~ EmployeeYearlyRecords
    }
    
    class AttendanceHeader {
        +decimal Uid
        +string EmployeeNo
        +string Year
    }
    
    class AttendanceDetail {
        +decimal Uid
        +string EmployeeNo
        +string StartDate
        +string LeaveType
        +decimal Days
        +decimal Hours
        +decimal AllHours
    }
    
    class YearSetting {
        +decimal Uid
        +string EmployeeNo
        +string StartDate
        +string EndDate
        +decimal YearHours
        +decimal LastYearRemainingHours
        +decimal AdjustedHours
    }
    
    AttendanceManagement --> AttendanceService : uses
    AttendanceService --> IAttendanceRepository : uses
    AttendanceService --> IPa02AppServer : uses
    AttendanceService --> Pa02BusinessLogicService : uses
    Pa02BusinessLogicService --> IPa02AppServer : uses
    Pa02BusinessLogicService --> IAttendanceRepository : uses
    Pa02AppServerService ..|> IPa02AppServer : implements
    Pa02AppServerService --> IAttendanceRepository : uses
    AttendanceRepository ..|> IAttendanceRepository : implements
    AttendanceRepository --> AttendanceDbContext : uses
    AttendanceDbContext --> AttendanceHeader : contains
    AttendanceDbContext --> AttendanceDetail : contains
    AttendanceDbContext --> YearSetting : contains
```

### 2. 介面關係圖

```mermaid
classDiagram
    class IPa02AppServer {
        <<interface>>
        +GetDataAsync()
        +GetDatad1Async()
        +UpdateAsync()
        +UpdateD1Async()
        +DeleteAsync()
        +DeleteD1Async()
        +SureAsync()
        +GetDaysAsync()
    }
    
    class IAttendanceRepository {
        <<interface>>
        +GetHeaderAsync()
        +GetAllHeadersAsync()
        +GetDetailsByEmployeeAndYearAsync()
        +CalculateRemainingSpecialLeaveAsync()
        +CalculateRemainingSickLeaveAsync()
        +GetAttendanceHeadersAsCursorAsync()
        +GetAttendanceDetailsAsCursorAsync()
    }
    
    class IEmployeeRepository {
        <<interface>>
        +GetByEmployeeNoAsync()
        +SearchEmployeesAsync()
    }
    
    class IPermissionService {
        <<interface>>
        +CheckPermissionAsync()
        +BuildWhereConditionAsync()
    }
    
    Pa02AppServerService ..|> IPa02AppServer
    AttendanceRepository ..|> IAttendanceRepository
    EmployeeRepository ..|> IEmployeeRepository
    PermissionService ..|> IPermissionService
```

---

## 時序圖 (Sequence Diagram)

### 1. 查詢考勤主檔流程

```mermaid
sequenceDiagram
    participant UI as AttendanceManagement.razor
    participant AS as AttendanceService
    participant BL as Pa02BusinessLogicService
    participant APP as Pa02AppServerService
    participant REPO as AttendanceRepository
    participant DB as SQL Server
    
    UI->>AS: GetAttendanceHeaderAsync(employeeNo, year)
    AS->>REPO: GetHeaderAsync(employeeNo, year)
    REPO->>DB: SELECT * FROM iepa02h WHERE pa_no=... AND pa_yy=...
    DB-->>REPO: AttendanceHeader
    REPO-->>AS: AttendanceHeader
    
    AS->>BL: CalculateRemainingSpecialLeaveAsync(employeeNo, year)
    BL->>REPO: CalculateRemainingSpecialLeaveAsync(employeeNo, year)
    REPO->>REPO: CalculatePAA5_E1Async(employeeNo, date)
    REPO->>DB: SELECT * FROM iepaa5d1 WHERE pa_no=... AND pa_datee>=...
    DB-->>REPO: YearSetting
    REPO->>DB: SELECT * FROM iepa02d1 WHERE pa_no=... AND pa_type='A'...
    DB-->>REPO: AttendanceDetails
    REPO->>REPO: 計算 w_pecA, w_pecB, w_pecB1, w_pecC, w_pecD, w_pecN
    REPO->>DB: SELECT pa_resta FROM iepabhh WHERE pa_no=... AND pa_ym=...
    DB-->>REPO: RemainingSpecialLeaveHours
    REPO->>REPO: XPA_LDAY = XPA_LDAY - XPA_LDAY1
    REPO-->>BL: remainingHours
    BL-->>AS: remainingHours
    AS-->>UI: AttendanceHeaderDto
```

### 2. 儲存請假明細流程

```mermaid
sequenceDiagram
    participant UI as AttendanceManagement.razor
    participant AS as AttendanceService
    participant APP as Pa02AppServerService
    participant REPO as AttendanceRepository
    participant DB as SQL Server
    
    UI->>AS: SaveAttendanceDetailAsync(detailDto)
    AS->>AS: ValidateDetail(detailDto)
    AS->>APP: UpdateD1Async(cursorData, loginUserID)
    APP->>REPO: GetDetailsByEmployeeAndYearAsync(employeeNo, year)
    REPO->>DB: SELECT * FROM iepa02d1 WHERE pa_no=... AND pa_dates LIKE '...%'
    DB-->>REPO: AttendanceDetails
    REPO-->>APP: AttendanceDetails
    APP->>APP: CursorUnpack(cursorData)
    APP->>REPO: SaveDetailAsync(attendanceDetail)
    REPO->>DB: BEGIN TRANSACTION
    REPO->>DB: INSERT/UPDATE iepa02d1 SET ...
    REPO->>DB: COMMIT TRANSACTION
    DB-->>REPO: success
    REPO-->>APP: success
    APP-->>AS: success
    AS-->>UI: success
```

### 3. 確認請假明細流程

```mermaid
sequenceDiagram
    participant UI as AttendanceManagement.razor
    participant AS as AttendanceService
    participant APP as Pa02AppServerService
    participant REPO as AttendanceRepository
    participant DB as SQL Server
    
    UI->>AS: ConfirmAttendanceDetailsAsync(uids, confirmUser)
    AS->>APP: SureAsync(uids, confirmUser)
    APP->>REPO: GetDetailsByUidsAsync(uids)
    REPO->>DB: SELECT * FROM iepa02d1 WHERE uid IN (...)
    DB-->>REPO: AttendanceDetails
    REPO-->>APP: AttendanceDetails
    APP->>REPO: UpdateDetailsConfirmStatusAsync(uids, confirmUser)
    REPO->>DB: BEGIN TRANSACTION
    REPO->>DB: UPDATE iepa02d1 SET pa_sure='Y', pa_suser=..., pa_sdate=... WHERE uid IN (...)
    REPO->>DB: COMMIT TRANSACTION
    DB-->>REPO: success
    REPO-->>APP: success
    APP-->>AS: success
    AS-->>UI: success
```

### 4. 特休計算流程（PAA5_E1）

```mermaid
sequenceDiagram
    participant REPO as AttendanceRepository
    participant DB as SQL Server
    
    Note over REPO,DB: CalculatePAA5_E1Async(employeeNo, date, yearMonth)
    
    REPO->>DB: SELECT * FROM iepaa5d1 WHERE pa_no=... AND pa_datee>=... ORDER BY pa_datee
    DB-->>REPO: YearSetting
    
    alt 有年度設定
        REPO->>REPO: 取得 w_pecA, w_pecB, w_pecB1, w_spec, w_epec
        REPO->>DB: SELECT * FROM iepa02d1 WHERE pa_no=... AND pa_dates>=... AND pa_type='A'
        DB-->>REPO: AttendanceDetails
        
        loop 每筆明細
            REPO->>REPO: x_val = pa_day * pa_dd + pa_hour
            alt 有跨年度設定且日期在跨年度範圍內
                REPO->>REPO: w_pecC += x_val (跨年度期間)
            else
                REPO->>REPO: w_pecD += x_val (當年度期間)
            end
        end
        
        alt IEPASE_PEC2 = 0
            REPO->>REPO: w_pecN = w_pecB + w_pecB1 - w_pecD
        else
            REPO->>REPO: w_pecN = w_pecA + w_pecB + w_pecB1 - (w_pecC + w_pecD)
            alt 不在跨年度日期範圍內
                REPO->>REPO: w_pecN = w_pecN - (w_pecA - w_pecC)
            end
        end
        
        REPO-->>REPO: return (w_pecA+w_pecB+w_pecB1, w_pecC+w_pecD, w_pecN)
    else
        REPO-->>REPO: return null
    end
```

### 5. 計算剩餘特休完整流程

```mermaid
sequenceDiagram
    participant REPO as AttendanceRepository
    participant DB as SQL Server
    
    Note over REPO,DB: CalculateRemainingSpecialLeaveAsync(employeeNo, year)
    
    REPO->>REPO: CalculatePAA5_E1Async(employeeNo, "YYYY/12/31", null)
    REPO-->>REPO: (AvailableHours, UsedHours, RemainingHours)
    
    REPO->>DB: SELECT * FROM iepaa5d1 WHERE pa_dates<=... AND pa_datee>=... AND pa_no=...
    DB-->>REPO: YearSetting
    
    alt 有年度設定且有跨年度設定
        REPO->>REPO: XPA_LDAY1 = YearSetting.LastYearRemainingHours
        REPO->>DB: SELECT SUM(pa_allhour) FROM iepa02d1 WHERE pa_no=... AND pa_dates>npe_ym AND pa_dates<=wpe_ym AND pa_type='A'
        DB-->>REPO: XPA_DAY
    else 沒有跨年度設定
        REPO->>DB: SELECT SUM(pa_allhour) FROM iepa02d1 WHERE pa_no=... AND pa_dates>=npe_ym AND pa_dates<=wpe_ym AND pa_type='A'
        DB-->>REPO: XPA_DAY
    end
    
    alt 沒有從年度設定取得 XPA_LDAY1
        REPO->>DB: SELECT pa_resta FROM iepabhh WHERE pa_no=... AND pa_ym='YYYY-1/12'
        DB-->>REPO: XPA_LDAY1
    end
    
    REPO->>REPO: XPA_LDAY = XPA_LDAY - XPA_LDAY1
    REPO->>REPO: remainingHours = XPA_LDAY - XPA_DAY
    REPO-->>REPO: return remainingHours
```

---

## 呼叫追蹤 (Call Tracing)

### 1. 查詢考勤主檔呼叫鏈

```
AttendanceManagement.razor
  └─> AttendanceService.GetAttendanceHeaderAsync(employeeNo, year)
      ├─> AttendanceRepository.GetHeaderAsync(employeeNo, year)
      │   └─> AttendanceDbContext.AttendanceHeaders
      │       └─> SQL: SELECT * FROM iepa02h WHERE pa_no=... AND pa_yy=...
      │
      ├─> EmployeeRepository.GetByEmployeeNoAsync(employeeNo)
      │   └─> SQL: SELECT * FROM iepa00h WHERE pa_no=...
      │
      └─> AttendanceRepository.CalculateRemainingSpecialLeaveAsync(employeeNo, year)
          ├─> CalculatePAA5_E1Async(employeeNo, date, null)
          │   ├─> YearSettings query: SELECT * FROM iepaa5d1 WHERE pa_no=... AND pa_datee>=...
          │   ├─> AttendanceDetails query: SELECT * FROM iepa02d1 WHERE pa_no=... AND pa_dates>=...
          │   └─> 計算 w_pecA, w_pecB, w_pecB1, w_pecC, w_pecD, w_pecN
          │
          ├─> GetYearSettingAsync(employeeNo, date)
          │   └─> SQL: SELECT * FROM iepaa5d1 WHERE pa_dates<=... AND pa_datee>=... AND pa_no=...
          │
          ├─> GetSystemParameterAsync("IEPASE_PEC2")
          │   └─> (目前使用預設值，未來應從 iepaseh 表取得)
          │
          ├─> GetPreviousYearRemainingSpecialLeaveHoursFromIepabhhAsync(employeeNo, year)
          │   └─> SQL: SELECT pa_resta FROM iepabhh WHERE pa_no=... AND pa_ym='YYYY-1/12'
          │
          └─> 計算已使用時數 (XPA_DAY)
              └─> SQL: SELECT SUM(pa_allhour) FROM iepa02d1 WHERE pa_no=... AND pa_dates>... AND pa_dates<=... AND pa_type='A'
```

### 2. 儲存請假明細呼叫鏈

```
AttendanceManagement.razor
  └─> AttendanceService.SaveAttendanceDetailAsync(detailDto, currentUser)
      ├─> ValidationService.ValidateDetail(detailDto)
      │   ├─> ValidateIdNumber(employeeNo)
      │   ├─> ValidateTime(startTime, endTime)
      │   └─> ValidateDateRange(startDate, endDate)
      │
      ├─> AutoMapper.Map<AttendanceDetail>(detailDto)
      │
      └─> AttendanceRepository.SaveDetailAsync(attendanceDetail, currentUser)
          ├─> BEGIN TRANSACTION
          ├─> IF EXISTS (SELECT * FROM iepa02d1 WHERE uid=...)
          │   └─> UPDATE iepa02d1 SET ... WHERE uid=...
          │   ELSE
          │   └─> INSERT INTO iepa02d1 (...) VALUES (...)
          └─> COMMIT TRANSACTION
```

### 3. 確認請假明細呼叫鏈

```
AttendanceManagement.razor
  └─> AttendanceService.ConfirmAttendanceDetailsAsync(uids, confirmUser)
      └─> Pa02AppServerService.SureAsync(uids, confirmUser)
          └─> AttendanceRepository.UpdateDetailsConfirmStatusAsync(uids, confirmUser)
              ├─> BEGIN TRANSACTION
              ├─> UPDATE iepa02d1 
              │   SET pa_sure='Y', 
              │       pa_suser=confirmUser, 
              │       pa_sdate=GETDATE(), 
              │       pa_stime=CONVERT(VARCHAR(8), GETDATE(), 108)
              │   WHERE uid IN (...)
              └─> COMMIT TRANSACTION
```

### 4. 特休計算呼叫鏈（PAA5_E1）

```
AttendanceRepository.CalculateRemainingSpecialLeaveAsync(employeeNo, year)
  └─> CalculatePAA5_E1Async(employeeNo, "YYYY/12/31", null)
      ├─> YearSettings query
      │   └─> SQL: SELECT * FROM iepaa5d1 
      │            WHERE pa_no=... AND pa_datee>='YYYY/12/31' 
      │            ORDER BY pa_datee
      │
      ├─> 檢查日期範圍 (Betw 邏輯)
      │   └─> IsBetween(date, yearSetting.StartDate, yearSetting.EndDate)
      │
      ├─> 取得系統參數
      │   ├─> GetSystemParameterAsync("IEPASE_PEC2")
      │   └─> GetSystemParameterAsync("IEPASF_DAYHOURS")
      │
      ├─> 查詢已使用時數
      │   └─> SQL: SELECT * FROM iepa02d1 
      │            WHERE pa_no=... AND pa_dates>=... AND pa_type='A'
      │            [AND pa_ym<=yearMonth] (如果提供 yearMonth)
      │
      ├─> 計算已使用時數 (逐筆處理)
      │   ├─> x_val = pa_day * pa_dd + pa_hour
      │   ├─> IF 有跨年度設定 AND IsBetween(detailDate, w_spec, w_epec) AND w_pecA >= w_pecC
      │   │   └─> 累加到 w_pecC (跨年度期間)
      │   └─> ELSE
      │       └─> 累加到 w_pecD (當年度期間)
      │
      └─> 計算剩餘時數
          ├─> IF IEPASE_PEC2 = 0
          │   └─> w_pecN = w_pecB + w_pecB1 - w_pecD
          └─> ELSE
              ├─> w_pecN = w_pecA + w_pecB + w_pecB1 - (w_pecC + w_pecD)
              └─> IF NOT IsBetween(date, w_spec, w_epec)
                  └─> w_pecN = w_pecN - (w_pecA - w_pecC)
```

---

## 資料流程圖 (Data Flow Diagram)

### 1. 請假申請資料流程

```
┌─────────────┐
│   使用者     │
│  (UI 輸入)   │
└──────┬──────┘
       │
       │ 1. 輸入請假資料
       ▼
┌─────────────────────┐
│ AttendanceManagement│
│      .razor         │
└──────┬──────────────┘
       │
       │ 2. SaveAttendanceDetailAsync(detailDto)
       ▼
┌─────────────────────┐
│  AttendanceService  │
└──────┬──────────────┘
       │
       │ 3. ValidateDetail(detailDto)
       ▼
┌─────────────────────┐
│ ValidationService   │
└──────┬──────────────┘
       │
       │ 4. SaveDetailAsync(attendanceDetail)
       ▼
┌─────────────────────┐
│ AttendanceRepository│
└──────┬──────────────┘
       │
       │ 5. INSERT/UPDATE iepa02d1
       ▼
┌─────────────────────┐
│    SQL Server       │
│     (iepa02d1)      │
└─────────────────────┘
```

### 2. 特休計算資料流程

```
┌─────────────────────┐
│ AttendanceService   │
│ GetAttendanceHeader │
└──────┬──────────────┘
       │
       │ 1. CalculateRemainingSpecialLeaveAsync
       ▼
┌─────────────────────┐
│ AttendanceRepository│
└──────┬──────────────┘
       │
       │ 2. CalculatePAA5_E1Async
       ├─────────────────────────────────┐
       │                                  │
       ▼                                  ▼
┌──────────────┐                ┌──────────────┐
│  iepaa5d1    │                │  iepa02d1    │
│ (年度設定)    │                │ (請假明細)    │
└──────┬───────┘                └──────┬───────┘
       │                                  │
       │ w_pecA, w_pecB, w_pecB1        │ x_val (已使用時數)
       │                                  │
       └──────────┬───────────────────────┘
                  │
                  │ 3. 計算 w_pecC, w_pecD
                  ▼
         ┌─────────────────┐
         │  計算 w_pecN    │
         │  (剩餘時數)      │
         └────────┬─────────┘
                  │
                  │ 4. 取得去年剩餘特休
                  ▼
         ┌─────────────────┐
         │    iepabhh      │
         │  (pa_resta)     │
         └────────┬─────────┘
                  │
                  │ 5. XPA_LDAY = XPA_LDAY - XPA_LDAY1
                  │    remainingHours = XPA_LDAY - XPA_DAY
                  ▼
         ┌─────────────────┐
         │  回傳剩餘特休    │
         └─────────────────┘
```

---

## 狀態圖 (State Diagram)

### 1. 請假明細狀態轉換

```mermaid
stateDiagram-v2
    [*] --> 新增中: 點擊「新增」按鈕
    新增中 --> 已儲存: 點擊「儲存」按鈕
    新增中 --> [*]: 點擊「ESC」取消
    
    已儲存 --> 待確認: pa_sure='N'
    已儲存 --> 已確認: pa_sure='Y'
    
    待確認 --> 已確認: 點擊「確認」按鈕
    待確認 --> 已取消: ie_cancel='Y'
    
    已確認 --> [*]: 完成
    已取消 --> [*]: 完成
    
    note right of 新增中
        可編輯所有欄位
        Year/EmployeeNo 可修改
    end note
    
    note right of 待確認
        顯示在「待確認清單」
        可進行確認或取消操作
    end note
    
    note right of 已確認
        pa_sure='Y'
        不可再修改
    end note
```

### 2. 主檔操作狀態轉換

```mermaid
stateDiagram-v2
    [*] --> 瀏覽模式: 載入資料
    
    瀏覽模式 --> 新增模式: 點擊「新增」按鈕
    瀏覽模式 --> 刪除模式: 點擊「刪除」按鈕
    瀏覽模式 --> 查詢模式: 點擊「查詢」按鈕
    
    新增模式 --> 瀏覽模式: 點擊「儲存」按鈕
    新增模式 --> 瀏覽模式: 點擊「ESC」取消
    
    刪除模式 --> 瀏覽模式: 確認刪除
    刪除模式 --> 瀏覽模式: 點擊「ESC」取消
    
    查詢模式 --> 瀏覽模式: 執行查詢
    查詢模式 --> 瀏覽模式: 取消查詢
    
    note right of 新增模式
        按鈕群組被停用
        Year/EmployeeNo 可編輯
    end note
    
    note right of 刪除模式
        顯示確認對話框
        按鈕群組被停用
    end note
```

---

## 關鍵方法對應表

### VB6 與 C# 方法對應

| VB6 位置 | VB6 方法 | C# 位置 | C# 方法 | 說明 |
|---------|---------|---------|---------|------|
| `PA02a.frm` | `LoadData` | `AttendanceManagement.razor` | `LoadAllHeadersAsync` | 載入主檔資料 |
| `PA02a.frm` | `SaveHeader` | `AttendanceService` | `SaveAttendanceHeaderAsync` | 儲存主檔 |
| `PA02a.frm` | `SaveDetail` | `AttendanceService` | `SaveAttendanceDetailAsync` | 儲存明細 |
| `PA02a.frm` | `DeleteDetail` | `AttendanceService` | `DeleteAttendanceDetailAsync` | 刪除明細 |
| `PA02a.frm` | `ConfirmDetails` | `AttendanceService` | `ConfirmAttendanceDetailsAsync` | 確認明細 |
| `PA02A.cls` | `getdays` | `Pa02BusinessLogicService` | `GetDaysAsync` | 計算假別時數 |
| `PA02a.cls` | `GetData` | `Pa02AppServerService` | `GetDataAsync` | 取得主檔和明細 |
| `PA02a.cls` | `Update` | `Pa02AppServerService` | `UpdateAsync` | 更新主檔 |
| `PA02a.cls` | `UpdateD1` | `Pa02AppServerService` | `UpdateD1Async` | 更新明細 |
| `PA02a.cls` | `Sure` | `Pa02AppServerService` | `SureAsync` | 確認明細 |
| `PA_CHKs.cls` | `PAA5_E1` | `AttendanceRepository` | `CalculatePAA5_E1Async` | 計算特休資料 |
| `PA_CHKs.cls` | `Betw` | `AttendanceRepository` | `IsBetween` | 檢查日期範圍 |

---

## 資料表關聯圖

```mermaid
erDiagram
    iepa00h ||--o{ iepa02h : "員工編號"
    iepa00h ||--o{ iepa02d1 : "員工編號"
    iepa00h ||--o{ iepaa5d1 : "員工編號"
    iepa00h ||--o{ iepabhh : "員工編號"
    iepa02h ||--o{ iepa02d1 : "年度+員工編號"
    iepasfh ||--o{ iepa02d1 : "假別代碼"
    iepa02d1 ||--o{ iepa03d1 : "員工編號+年月"
    
    iepa00h {
        string pa_no PK
        string pa_name
        string pa_dept
    }
    
    iepa02h {
        decimal uid PK
        string pa_no FK
        string pa_yy
    }
    
    iepa02d1 {
        decimal uid PK
        string pa_no FK
        string pa_dates
        string pa_type FK
        decimal pa_day
        decimal pa_hour
        decimal pa_allhour
        string pa_sure
    }
    
    iepaa5d1 {
        decimal uid PK
        string pa_no FK
        string pa_dates
        string pa_datee
        decimal pa_yhour
        decimal pa_lhour
        decimal pa_adjhour
        string pa_yme
    }
    
    iepabhh {
        decimal uid PK
        string pa_no FK
        string pa_ym
        decimal pa_resta
        decimal pa_restj
    }
    
    iepa03d1 {
        decimal uid PK
        string pa_no FK
        string pa_ym
        decimal pa_hour
        string pa_rest
    }
```

---

## 總結

本文檔整理了 IEPA02 請假系統的完整流程，包括：

1. **類別圖**：展示系統的主要類別和它們之間的關係
2. **時序圖**：描述關鍵操作的執行順序和互動
3. **呼叫追蹤**：詳細列出方法呼叫鏈
4. **資料流程圖**：展示資料在系統中的流動
5. **狀態圖**：描述請假明細和主檔操作的狀態轉換

這些圖表有助於：
- 理解系統架構和設計
- 追蹤問題和除錯
- 進行系統維護和擴充
- 新成員快速了解系統

---

**文檔版本**：1.0  
**建立日期**：2024年  
**最後更新**：2024年  
**維護者**：開發團隊

