# IEPA02 系統分析圖表
## 商業邏輯視覺化分析

---

## 目錄

1. [系統架構圖](#1-系統架構圖)
2. [元件圖](#2-元件圖)
3. [時序圖](#3-時序圖)
4. [類別圖](#4-類別圖)
5. [活動圖](#5-活動圖)
6. [資料流程圖](#6-資料流程圖)
7. [狀態圖](#7-狀態圖)

---

## 1. 系統架構圖

### 1.1 整體系統架構

```mermaid
graph TB
    subgraph "Client Layer (VB6)"
        PA02A[PA02A Form<br/>考勤主表單]
        PA02B[PA02B Form<br/>批次處理]
        PA02C[PA02C Form<br/>查詢表單]
        PA02_S[PA02_S Form<br/>確認表單]
    end
    
    subgraph "Business Logic Layer"
        Iechkc[Iechkc.bas<br/>通用工具函數]
        ChkcWF1[ChkcWF1.bas<br/>工作流程]
        mdlChkcPA1[mdlChkcPA1.bas<br/>PA專用邏輯]
        PA_CHKC[PA_CHKC.cls<br/>PA驗證類別]
    end
    
    subgraph "Application Server Layer"
        APPA02[APPA02.PA02A<br/>考勤業務邏輯]
        APPA02_CHK[APPA02.PA_CHKs<br/>PA檢查服務]
    end
    
    subgraph "Data Access Layer"
        IEServer[IEServer.ServerData<br/>資料存取]
        SQLSplit[SQLSplit<br/>SQL處理]
    end
    
    subgraph "Database Layer"
        SQLServer[(SQL Server<br/>MSSQL)]
        Tables[資料表群組<br/>iepa02h, iepa02d1<br/>iepa00h, iepasfh等]
    end
    
    PA02A --> Iechkc
    PA02A --> ChkcWF1
    PA02A --> mdlChkcPA1
    PA02A --> PA_CHKC
    PA02B --> Iechkc
    PA02C --> Iechkc
    PA02_S --> Iechkc
    
    Iechkc --> APPA02
    ChkcWF1 --> APPA02
    mdlChkcPA1 --> APPA02
    PA_CHKC --> APPA02_CHK
    
    APPA02 --> IEServer
    APPA02_CHK --> IEServer
    IEServer --> SQLSplit
    SQLSplit --> SQLServer
    SQLServer --> Tables
```

### 1.2 三層架構詳細圖

```mermaid
graph LR
    subgraph "Presentation Layer"
        UI[使用者介面<br/>VB6 Forms]
        Controls[控制項<br/>IEContainer<br/>IETextBox]
    end
    
    subgraph "Business Logic Layer"
        Validation[驗證服務<br/>ValidationService]
        Calculation[計算服務<br/>CalculationService]
        Workflow[工作流程服務<br/>WorkflowService]
        Permission[權限服務<br/>PermissionService]
    end
    
    subgraph "Data Access Layer"
        Repository[儲存庫<br/>Repository]
        UnitOfWork[工作單元<br/>UnitOfWork]
        Context[資料庫上下文<br/>DbContext]
    end
    
    subgraph "Database"
        DB[(SQL Server)]
    end
    
    UI --> Controls
    Controls --> Validation
    Controls --> Calculation
    Controls --> Workflow
    Controls --> Permission
    
    Validation --> Repository
    Calculation --> Repository
    Workflow --> Repository
    Permission --> Repository
    
    Repository --> UnitOfWork
    UnitOfWork --> Context
    Context --> DB
```

---

## 2. 元件圖

### 2.1 主要元件關係圖

```mermaid
graph TB
    subgraph "Client Components"
        FormPA02A[PA02A Form]
        FormPA02B[PA02B Form]
        FormPA02C[PA02C Form]
    end
    
    subgraph "Common Components"
        ChkModule[Chk Module<br/>Iechkc.bas]
        WFModule[WF Module<br/>ChkcWF1.bas]
        PAModule[PA Module<br/>mdlChkcPA1.bas]
    end
    
    subgraph "Business Components"
        ValidationComp[Validation Component<br/>PA_CHKC.cls]
        CalcComp[Calculation Component]
        PermissionComp[Permission Component]
    end
    
    subgraph "Service Components"
        DataService[Data Service<br/>IEServer]
        WorkflowService[Workflow Service]
        MessageService[Message Service]
    end
    
    FormPA02A --> ChkModule
    FormPA02A --> WFModule
    FormPA02A --> PAModule
    FormPA02B --> ChkModule
    FormPA02C --> ChkModule
    
    ChkModule --> ValidationComp
    ChkModule --> DataService
    ChkModule --> MessageService
    
    WFModule --> WorkflowService
    PAModule --> CalcComp
    PAModule --> ValidationComp
    
    ValidationComp --> PermissionComp
    CalcComp --> DataService
    PermissionComp --> DataService
    WorkflowService --> DataService
```

### 2.2 資料存取元件圖

```mermaid
graph TB
    subgraph "Repository Pattern"
        IAttendanceRepo[IAttendanceRepository]
        IEmployeeRepo[IEmployeeRepository]
        IPermissionRepo[IPermissionRepository]
        IWorkflowRepo[IWorkflowRepository]
    end
    
    subgraph "Repository Implementation"
        AttendanceRepo[AttendanceRepository]
        EmployeeRepo[EmployeeRepository]
        PermissionRepo[PermissionRepository]
        WorkflowRepo[WorkflowRepository]
    end
    
    subgraph "Data Context"
        DbContext[ApplicationDbContext<br/>Entity Framework]
    end
    
    subgraph "Database"
        SQLServer[(SQL Server)]
        Tables[資料表]
    end
    
    IAttendanceRepo --> AttendanceRepo
    IEmployeeRepo --> EmployeeRepo
    IPermissionRepo --> PermissionRepo
    IWorkflowRepo --> WorkflowRepo
    
    AttendanceRepo --> DbContext
    EmployeeRepo --> DbContext
    PermissionRepo --> DbContext
    WorkflowRepo --> DbContext
    
    DbContext --> SQLServer
    SQLServer --> Tables
```

---

## 3. 時序圖

### 3.1 考勤資料新增流程

```mermaid
sequenceDiagram
    participant User as 使用者
    participant UI as PA02A Form
    participant Validation as 驗證服務
    participant Permission as 權限服務
    participant AppServer as APPA02 Server
    participant DataService as 資料服務
    participant DB as SQL Server
    
    User->>UI: 點擊新增按鈕
    UI->>Permission: 檢查權限 (Chk_PARight)
    Permission->>DB: 查詢權限設定 (iepameh)
    DB-->>Permission: 返回權限資料
    Permission-->>UI: 返回權限結果
    
    alt 無權限
        UI-->>User: 顯示錯誤訊息
    else 有權限
        UI->>UI: 鎖定資料表 (LockTable)
        UI->>UI: 進入新增模式 (PreInsert)
        User->>UI: 輸入考勤資料
        UI->>Validation: 驗證資料格式
        Validation-->>UI: 驗證結果
        
        alt 驗證失敗
            UI-->>User: 顯示驗證錯誤
        else 驗證成功
            User->>UI: 點擊儲存
            UI->>AppServer: 傳送資料 (Update)
            AppServer->>DataService: 儲存資料
            DataService->>DB: INSERT INTO iepa02h
            DB-->>DataService: 返回 UID
            DataService-->>AppServer: 返回結果
            AppServer-->>UI: 返回 UID
            UI->>UI: 更新本地資料
            UI->>UI: 解除鎖定 (UnlockTable)
            UI-->>User: 顯示成功訊息
        end
    end
```

### 3.2 考勤資料確認流程

```mermaid
sequenceDiagram
    participant User as 使用者
    participant UI as PA02A Form
    participant Validation as 驗證服務
    participant Workflow as 工作流程服務
    participant AppServer as APPA02 Server
    participant CalcService as 計算服務
    participant DataService as 資料服務
    participant DB as SQL Server
    
    User->>UI: 點擊確認按鈕
    UI->>UI: 檢查是否已確認
    
    alt 已確認
        UI->>UI: 詢問是否取消確認
    else 未確認
        UI->>UI: 詢問是否確認
    end
    
    User->>UI: 確認操作
    UI->>Workflow: 檢查工作流程狀態 (WFGetEditMode)
    Workflow->>DB: 查詢工作流程狀態
    DB-->>Workflow: 返回狀態
    Workflow-->>UI: 返回編輯模式
    
    alt 工作流程限制
        UI-->>User: 顯示限制訊息
    else 允許操作
        UI->>AppServer: 執行確認 (DoSure)
        AppServer->>Validation: 驗證確認條件
        Validation->>DB: 查詢相關資料
        DB-->>Validation: 返回資料
        Validation-->>AppServer: 驗證結果
        
        alt 驗證失敗
            AppServer-->>UI: 返回錯誤訊息
            UI-->>User: 顯示錯誤
        else 驗證成功
            AppServer->>CalcService: 計算考勤統計
            CalcService->>DB: 查詢考勤資料
            DB-->>CalcService: 返回資料
            CalcService->>CalcService: 執行計算
            CalcService-->>AppServer: 返回計算結果
            
            AppServer->>DataService: 更新確認狀態
            DataService->>DB: UPDATE pa_sure='Y'
            DB-->>DataService: 更新成功
            DataService-->>AppServer: 返回結果
            AppServer-->>UI: 返回成功
            UI->>UI: 重新載入資料
            UI-->>User: 顯示成功訊息
        end
    end
```

### 3.3 權限檢查流程

```mermaid
sequenceDiagram
    participant UI as PA02A Form
    participant Permission as 權限服務
    participant DataService as 資料服務
    participant DB as SQL Server
    
    UI->>Permission: 檢查權限 (Chk_PARight)
    Permission->>DataService: 取得使用者權限參數 (IEPA_PAST)
    DataService->>DB: SELECT pa_value FROM iepaseh WHERE pa_var='IEPA_PAST'
    DB-->>DataService: 返回權限字串
    DataService-->>Permission: 返回權限字串
    
    alt 最高權限 (IEMIS)
        Permission-->>UI: 返回最高權限
    else 一般權限
        Permission->>DataService: 查詢權限設定檔
        DataService->>DB: SELECT * FROM iepameh WHERE pa_no=權限編號
        DB-->>DataService: 返回權限設定
        DataService-->>Permission: 返回權限設定
        
        Permission->>Permission: 建立 SQL WHERE 條件
        Note over Permission: wa_no >= 下限 AND wa_no <= 上限<br/>AND dp_no >= 下限 AND dp_no <= 上限<br/>AND pa_wlev >= 下限 AND pa_wlev <= 上限
        
        alt 成本中心類別 = 1 (直接)
            Permission->>Permission: 加入 pa_cost='D' 條件
        else 成本中心類別 = 2 (間接)
            Permission->>Permission: 加入 pa_cost<>'D' 條件
        else 成本中心類別 = 3 (全部)
            Permission->>Permission: 不加入成本中心條件
        end
        
        Permission-->>UI: 返回權限結果 (含 WHERE 條件)
    end
```

### 3.4 考勤計算流程

```mermaid
sequenceDiagram
    participant UI as PA02A Form
    participant AppServer as APPA02 Server
    participant CalcService as 計算服務
    participant DataService as 資料服務
    participant DB as SQL Server
    
    UI->>AppServer: 計算考勤 (getdays)
    Note over UI,AppServer: 參數: 員工編號、開始日期、結束日期、假別
    
    AppServer->>DataService: 查詢員工基本資料
    DataService->>DB: SELECT * FROM iepa00h WHERE pa_no=員工編號
    DB-->>DataService: 返回員工資料
    DataService-->>AppServer: 返回員工資料
    
    AppServer->>DataService: 查詢假別設定
    DataService->>DB: SELECT * FROM iepasfh WHERE pa_typ=假別代碼
    DB-->>DataService: 返回假別設定
    DataService-->>AppServer: 返回假別設定
    
    AppServer->>CalcService: 計算可請假天數
    CalcService->>DataService: 查詢已使用天數
    DataService->>DB: SELECT SUM(pa_day), SUM(pa_hour) FROM iepa02d1<br/>WHERE pa_no=員工編號 AND pa_type=假別
    DB-->>DataService: 返回已使用統計
    DataService-->>CalcService: 返回已使用統計
    
    CalcService->>CalcService: 計算剩餘天數
    Note over CalcService: 剩餘 = 可請假總額 - 已使用
    
    alt 假別 = A (特休)
        CalcService->>CalcService: 特休計算邏輯
        Note over CalcService: 判斷年度結算日期<br/>分別計算上年度和本年度使用
    else 假別 = J (病假)
        CalcService->>CalcService: 病假計算邏輯
    else 假別 = E/H/I (事假/補班/補休)
        CalcService->>CalcService: 其他假別計算邏輯
    end
    
    CalcService-->>AppServer: 返回計算結果
    AppServer-->>UI: 返回可請假天數和剩餘天數
    UI->>UI: 顯示計算結果
```

### 3.5 工作流程建立流程

```mermaid
sequenceDiagram
    participant User as 使用者
    participant UI as PA02A Form
    participant WFModule as 工作流程模組
    participant WFService as 工作流程服務
    participant DataService as 資料服務
    participant MailService as 郵件服務
    participant DB as SQL Server
    
    User->>UI: 點擊工作流程按鈕
    UI->>UI: 檢查是否已確認
    
    alt 已確認
        UI-->>User: 顯示錯誤 (已確認無法建立工作流程)
    else 未確認
        UI->>WFModule: 處理工作流程 (WorkFlow)
        WFModule->>WFModule: 根據表單類型設定欄位
        
        alt 表單類型 = PA02A
            WFModule->>WFModule: 設定申請人 = 員工編號
            WFModule->>WFModule: 設定工作單號 = pa_wklist
        else 表單類型 = PA03A
            WFModule->>WFModule: 設定部門 = dp_no
            WFModule->>WFModule: 設定工作單號 = pa_wklist
        end
        
        WFModule->>WFService: 建立工作流程 (CreateWF)
        WFService->>DataService: 查詢工作流程設定
        DataService->>DB: SELECT * FROM iewf00h WHERE wf_no='PA02'
        DB-->>DataService: 返回工作流程設定
        DataService-->>WFService: 返回設定
        
        WFService->>DataService: 建立工作流程記錄
        DataService->>DB: INSERT INTO 工作流程表
        DB-->>DataService: 返回工作流程編號
        DataService-->>WFService: 返回結果
        
        alt 建立成功
            WFService->>MailService: 發送通知郵件 (SendMail)
            MailService-->>WFService: 發送結果
            WFService-->>WFModule: 返回成功
            WFModule-->>UI: 返回成功
            UI-->>User: 顯示成功訊息
        else 建立失敗
            WFService-->>WFModule: 返回錯誤訊息
            WFModule-->>UI: 返回錯誤
            UI-->>User: 顯示錯誤訊息
        end
    end
```

### 3.6 資料查詢流程

```mermaid
sequenceDiagram
    participant User as 使用者
    participant UI as PA02A Form
    participant QueryWindow as 查詢視窗
    participant DataService as 資料服務
    participant Permission as 權限服務
    participant DB as SQL Server
    
    User->>UI: 點擊查詢按鈕
    UI->>Permission: 取得權限條件
    Permission-->>UI: 返回 WHERE 條件
    
    UI->>QueryWindow: 開啟查詢視窗 (OpenWin)
    QueryWindow->>QueryWindow: 建立 SQL 查詢
    Note over QueryWindow: SELECT pa_yy FROM iepa02h<br/>WHERE [權限條件] GROUP BY pa_yy
    
    User->>QueryWindow: 選擇年度
    QueryWindow->>DataService: 查詢員工清單
    DataService->>DB: SELECT pa_no, pa_name FROM iepa02h<br/>WHERE pa_yy=年度 AND [權限條件]
    DB-->>DataService: 返回員工清單
    DataService-->>QueryWindow: 返回結果
    QueryWindow-->>User: 顯示員工清單
    
    User->>QueryWindow: 選擇員工
    QueryWindow->>UI: 返回選擇結果
    UI->>DataService: 載入考勤資料
    DataService->>DB: SELECT * FROM iepa02h WHERE pa_yy=年度 AND pa_no=員工編號
    DB-->>DataService: 返回主檔資料
    DataService->>DB: SELECT * FROM iepa02d1 WHERE pa_no=員工編號
    DB-->>DataService: 返回明細資料
    DataService-->>UI: 返回完整資料
    UI->>UI: 顯示考勤資料
    UI-->>User: 顯示查詢結果
```

---

## 4. 類別圖

### 4.1 核心類別圖

```mermaid
classDiagram
    class AttendanceHeader {
        +string UID
        +string PA_YY
        +string PA_NO
        +decimal R_PA_RESTA
        +decimal R_PA_RESTJ
        +DateTime CreateDate
        +string CreateUser
        +Load()
        +Save()
        +Delete()
    }
    
    class AttendanceDetail {
        +string UID
        +string PA_NO
        +string PA_YM
        +string PA_WKLIST
        +DateTime PA_DATES
        +TimeSpan PA_TIMES
        +DateTime PA_DATEE
        +TimeSpan PA_TIMEE
        +string PA_TYPE
        +decimal PA_DAY
        +decimal PA_HOUR
        +string PA_SURE
        +string PA_DESC
        +decimal PA_LDAY
        +Validate()
        +Calculate()
    }
    
    class Employee {
        +string PA_NO
        +string PA_NAME
        +string DP_NO
        +DateTime PA_INDAT
        +DateTime PA_OUDAT
        +string PA_WLEV
        +string PA_COST
        +GetBasicInfo()
    }
    
    class LeaveType {
        +string PA_TYP
        +string PA_NAME
        +string PA_SHIF
        +GetLeaveTypeInfo()
    }
    
    class PermissionConfig {
        +string PA_NO
        +string WA_NOL
        +string WA_NOH
        +string DP_NOL
        +string DP_NOH
        +string PA_WLEVL
        +string PA_WLEVH
        +string PA_KIND
        +BuildWhereCondition()
    }
    
    class AttendanceCalculation {
        +decimal TotalLeaveDays
        +decimal TotalLeaveHours
        +decimal UsedDays
        +decimal UsedHours
        +decimal RemainingDays
        +decimal RemainingHours
        +CalculateLeave()
        +CalculateWorkDays()
    }
    
    class WorkflowDocument {
        +string DocNO
        +string DocRUNO
        +string DocLIST_F
        +string DocLIST_T
        +string Applicant
        +string Division
        +WorkflowStatus Status
        +Create()
        +Query()
        +Approve()
        +Reject()
    }
    
    AttendanceHeader "1" --> "*" AttendanceDetail
    AttendanceDetail --> Employee
    AttendanceDetail --> LeaveType
    AttendanceHeader --> PermissionConfig
    AttendanceDetail --> AttendanceCalculation
    AttendanceDetail --> WorkflowDocument
```

### 4.2 服務類別圖

```mermaid
classDiagram
    class IAttendanceService {
        <<interface>>
        +GetHeaderAsync()
        +GetDetailsAsync()
        +SaveAsync()
        +DeleteAsync()
        +ConfirmAsync()
    }
    
    class AttendanceService {
        -IRepository repository
        -IPermissionService permissionService
        -ICalculationService calculationService
        +GetHeaderAsync()
        +GetDetailsAsync()
        +SaveAsync()
        +DeleteAsync()
        +ConfirmAsync()
    }
    
    class IPermissionService {
        <<interface>>
        +CheckPermissionAsync()
        +GetPermissionConfigAsync()
        +BuildWhereCondition()
    }
    
    class PermissionService {
        -IRepository repository
        +CheckPermissionAsync()
        +GetPermissionConfigAsync()
        +BuildWhereCondition()
    }
    
    class ICalculationService {
        <<interface>>
        +CalculateLeaveAsync()
        +CalculateWorkDaysAsync()
        +GetHoursAsync()
    }
    
    class CalculationService {
        -IRepository repository
        +CalculateLeaveAsync()
        +CalculateWorkDaysAsync()
        +GetHoursAsync()
    }
    
    class IWorkflowService {
        <<interface>>
        +CreateAsync()
        +QueryAsync()
        +ProcessAsync()
        +SendMailAsync()
    }
    
    class WorkflowService {
        -IRepository repository
        -IMailService mailService
        +CreateAsync()
        +QueryAsync()
        +ProcessAsync()
        +SendMailAsync()
    }
    
    class IValidationService {
        <<interface>>
        +ValidateIdNumber()
        +ValidateTime()
        +ValidateDateRange()
    }
    
    class ValidationService {
        +ValidateIdNumber()
        +ValidateTime()
        +ValidateDateRange()
    }
    
    IAttendanceService <|.. AttendanceService
    IPermissionService <|.. PermissionService
    ICalculationService <|.. CalculationService
    IWorkflowService <|.. WorkflowService
    IValidationService <|.. ValidationService
    
    AttendanceService --> IPermissionService
    AttendanceService --> ICalculationService
    WorkflowService --> IValidationService
```

---

## 5. 活動圖

### 5.1 考勤資料新增活動圖

```mermaid
flowchart TD
    Start([開始]) --> CheckPermission{檢查權限}
    CheckPermission -->|無權限| ShowError[顯示錯誤訊息]
    ShowError --> End([結束])
    
    CheckPermission -->|有權限| LockTable[鎖定資料表]
    LockTable --> EnterInsertMode[進入新增模式]
    EnterInsertMode --> InputData[使用者輸入資料]
    InputData --> ValidateData{驗證資料}
    
    ValidateData -->|驗證失敗| ShowValidationError[顯示驗證錯誤]
    ShowValidationError --> InputData
    
    ValidateData -->|驗證成功| CheckSave{使用者點擊儲存?}
    CheckSave -->|否| InputData
    CheckSave -->|是| SendToServer[傳送資料到 Server]
    SendToServer --> SaveToDB[儲存到資料庫]
    SaveToDB --> GetUID[取得 UID]
    GetUID --> UpdateLocal[更新本地資料]
    UpdateLocal --> UnlockTable2[解除鎖定]
    UnlockTable2 --> ShowSuccess[顯示成功訊息]
    ShowSuccess --> End
```

### 5.2 考勤資料確認活動圖

```mermaid
flowchart TD
    Start([開始]) --> CheckStatus{檢查確認狀態}
    CheckStatus -->|已確認| AskCancel{詢問是否取消確認}
    CheckStatus -->|未確認| AskConfirm{詢問是否確認}
    
    AskCancel -->|否| End([結束])
    AskCancel -->|是| CheckWorkflow[檢查工作流程狀態]
    
    AskConfirm -->|否| End
    AskConfirm -->|是| CheckWorkflow
    
    CheckWorkflow --> WorkflowCheck{工作流程允許?}
    WorkflowCheck -->|否| ShowWorkflowError[顯示工作流程錯誤]
    ShowWorkflowError --> End
    
    WorkflowCheck -->|是| ValidateConfirm[驗證確認條件]
    ValidateConfirm --> ValidationCheck{驗證通過?}
    ValidationCheck -->|否| ShowValidationError[顯示驗證錯誤]
    ShowValidationError --> End
    
    ValidationCheck -->|是| CalculateStats[計算考勤統計]
    CalculateStats --> UpdateConfirm[更新確認狀態]
    UpdateConfirm --> ReloadData[重新載入資料]
    ReloadData --> ShowSuccess[顯示成功訊息]
    ShowSuccess --> End
```

### 5.3 權限檢查活動圖

```mermaid
flowchart TD
    Start([開始]) --> GetPermissionString[取得權限字串 IEPA_PAST]
    GetPermissionString --> CheckFirstChar{檢查第一位字元}
    
    CheckFirstChar -->|空字串| NoPermission[無權限]
    NoPermission --> ShowError[顯示錯誤]
    ShowError --> End([結束])
    
    CheckFirstChar -->|空格| WebUser[一般使用者]
    WebUser --> LimitedPermission[限制權限]
    LimitedPermission --> End
    
    CheckFirstChar -->|0| CheckIEMIS{是否為 IEMIS?}
    CheckIEMIS -->|是| FullPermission[最高權限]
    FullPermission --> End
    
    CheckIEMIS -->|否| QueryConfig[查詢權限設定檔]
    QueryConfig --> BuildCondition[建立 SQL WHERE 條件]
    BuildCondition --> CheckCostType{檢查成本中心類別}
    
    CheckCostType -->|1=直接| AddDirectCost[加入 pa_cost='D']
    CheckCostType -->|2=間接| AddIndirectCost[加入 pa_cost<>'D']
    CheckCostType -->|3=全部| NoCostCondition[不加入成本條件]
    
    AddDirectCost --> ReturnPermission[返回權限結果]
    AddIndirectCost --> ReturnPermission
    NoCostCondition --> ReturnPermission
    ReturnPermission --> End
```

### 5.4 考勤計算活動圖

```mermaid
flowchart TD
    Start([開始]) --> GetEmployeeInfo[取得員工基本資料]
    GetEmployeeInfo --> GetLeaveTypeInfo[取得假別設定]
    GetLeaveTypeInfo --> GetUsedLeave[查詢已使用假別]
    GetUsedLeave --> CheckLeaveType{檢查假別類型}
    
    CheckLeaveType -->|A=特休| CalcSpecialLeave[特休計算邏輯]
    CheckLeaveType -->|J=病假| CalcSickLeave[病假計算邏輯]
    CheckLeaveType -->|E=事假| CalcPersonalLeave[事假計算邏輯]
    CheckLeaveType -->|H=補班| CalcMakeupWork[補班計算邏輯]
    CheckLeaveType -->|I=補休| CalcMakeupLeave[補休計算邏輯]
    
    CalcSpecialLeave --> CheckFiscalYear{判斷年度結算}
    CheckFiscalYear -->|上年度| CalcLastYear[計算上年度使用]
    CheckFiscalYear -->|本年度| CalcThisYear[計算本年度使用]
    
    CalcLastYear --> CalcRemaining[計算剩餘天數]
    CalcThisYear --> CalcRemaining
    CalcSickLeave --> CalcRemaining
    CalcPersonalLeave --> CalcRemaining
    CalcMakeupWork --> CalcRemaining
    CalcMakeupLeave --> CalcRemaining
    
    CalcRemaining --> CheckOverUsed{是否超用?}
    CheckOverUsed -->|是| ShowOverUsedWarning[顯示超用警告]
    CheckOverUsed -->|否| ReturnResult[返回計算結果]
    
    ShowOverUsedWarning --> ReturnResult
    ReturnResult --> End([結束])
```

---

## 6. 資料流程圖

### 6.1 考勤資料流程圖

```mermaid
flowchart LR
    subgraph "輸入"
        UserInput[使用者輸入]
        EmployeeSelect[員工選擇]
    end
    
    subgraph "處理"
        Validation[資料驗證]
        Calculation[計算邏輯]
        Permission[權限檢查]
    end
    
    subgraph "儲存"
        HeaderTable[(iepa02h<br/>考勤主檔)]
        DetailTable[(iepa02d1<br/>考勤明細)]
        EmployeeTable[(iepa00h<br/>員工基本資料)]
        LeaveTypeTable[(iepasfh<br/>假別設定)]
    end
    
    subgraph "輸出"
        Display[畫面顯示]
        Report[報表輸出]
        Workflow[工作流程]
    end
    
    UserInput --> Validation
    EmployeeSelect --> Permission
    Permission --> Validation
    Validation --> Calculation
    Calculation --> HeaderTable
    Calculation --> DetailTable
    HeaderTable --> Display
    DetailTable --> Display
    EmployeeTable --> Display
    LeaveTypeTable --> Display
    HeaderTable --> Report
    DetailTable --> Report
    DetailTable --> Workflow
```

### 6.2 權限控制資料流程圖

```mermaid
flowchart TD
    Start([使用者登入]) --> GetUserParam[取得使用者參數 IEPA_PAST]
    GetUserParam --> ParsePermission[解析權限字串]
    ParsePermission --> CheckLevel{權限等級}
    
    CheckLevel -->|最高權限| FullAccess[完整存取]
    CheckLevel -->|一般權限| QueryConfig[查詢權限設定檔]
    
    QueryConfig --> ReadConfig[(iepameh<br/>權限設定檔)]
    ReadConfig --> BuildCondition[建立 WHERE 條件]
    BuildCondition --> ApplyFilter[套用資料過濾]
    
    ApplyFilter --> FilterEmployee[(iepa00h<br/>員工資料過濾)]
    ApplyFilter --> FilterAttendance[(iepa02h<br/>考勤資料過濾)]
    
    FullAccess --> AllData[所有資料]
    FilterEmployee --> LimitedData[限制範圍資料]
    FilterAttendance --> LimitedData
    
    AllData --> Display[顯示資料]
    LimitedData --> Display
```

---

## 7. 狀態圖

### 7.1 考勤資料狀態圖

```mermaid
stateDiagram-v2
    [*] --> Draft: 新增
    
    Draft: 草稿狀態<br/>pa_sure = 'N'
    Draft --> Editing: 編輯
    Draft --> Validating: 驗證中
    Draft --> Confirmed: 確認
    Draft --> Deleted: 刪除
    
    Editing: 編輯中
    Editing --> Draft: 取消
    Editing --> Validating: 儲存
    
    Validating: 驗證中
    Validating --> Draft: 驗證失敗
    Validating --> Confirmed: 驗證成功
    
    Confirmed: 已確認<br/>pa_sure = 'Y'
    Confirmed --> Draft: 取消確認
    Confirmed --> Workflow: 送工作流程
    
    Workflow: 工作流程中
    Workflow --> Confirmed: 工作流程完成
    Workflow --> Draft: 工作流程退回
    
    Deleted: 已刪除
    Deleted --> [*]
    
    Confirmed --> [*]: 完成
```

### 7.2 工作流程狀態圖

```mermaid
stateDiagram-v2
    [*] --> Draft: 建立工作流程
    
    Draft: 草稿
    Draft --> Pending: 送出
    
    Pending: 待審核
    Pending --> Approved: 核准
    Pending --> Rejected: 駁回
    Pending --> Cancelled: 取消
    
    Approved: 已核准
    Approved --> Completed: 完成
    
    Rejected: 已駁回
    Rejected --> Draft: 重新編輯
    
    Cancelled: 已取消
    Cancelled --> [*]
    
    Completed --> [*]
```

### 7.3 權限狀態圖

```mermaid
stateDiagram-v2
    [*] --> CheckPermission: 檢查權限
    
    CheckPermission: 檢查中
    CheckPermission --> NoPermission: 無權限字串
    CheckPermission --> WebUser: 一般使用者
    CheckPermission --> FullPermission: 最高權限
    CheckPermission --> LimitedPermission: 限制權限
    
    NoPermission: 無權限
    NoPermission --> [*]: 結束
    
    WebUser: 一般使用者<br/>限制功能
    WebUser --> [*]: 結束
    
    FullPermission: 最高權限<br/>IEMIS
    FullPermission --> AllAccess: 完整存取
    
    LimitedPermission: 限制權限<br/>有權限設定
    LimitedPermission --> BuildCondition: 建立條件
    BuildCondition --> FilteredAccess: 過濾存取
    
    AllAccess: 完整存取
    FilteredAccess: 過濾存取
    
    AllAccess --> [*]
    FilteredAccess --> [*]
```

---

## 8. 系統互動圖

### 8.1 完整系統互動圖

```mermaid
graph TB
    subgraph "使用者層"
        User[使用者]
    end
    
    subgraph "表現層 (Blazor Server)"
        Pages[頁面元件<br/>AttendancePage.razor]
        Components[共用元件<br/>DataGrid, Form, Modal]
    end
    
    subgraph "應用層"
        Services[應用服務<br/>AttendanceService<br/>PermissionService<br/>WorkflowService]
        Validators[驗證器<br/>AttendanceValidator]
    end
    
    subgraph "領域層"
        Entities[實體<br/>AttendanceHeader<br/>AttendanceDetail]
        ValueObjects[值物件<br/>LeaveCalculation]
        DomainServices[領域服務<br/>CalculationService]
    end
    
    subgraph "基礎設施層"
        Repositories[儲存庫<br/>AttendanceRepository]
        UnitOfWork[工作單元]
        DbContext[資料庫上下文]
    end
    
    subgraph "外部服務"
        WorkflowEngine[工作流程引擎]
        MailService[郵件服務]
        LogService[日誌服務]
    end
    
    subgraph "資料庫"
        SQLServer[(SQL Server)]
    end
    
    User --> Pages
    Pages --> Components
    Components --> Services
    Services --> Validators
    Services --> Entities
    Services --> DomainServices
    Services --> Repositories
    DomainServices --> Entities
    Repositories --> UnitOfWork
    UnitOfWork --> DbContext
    DbContext --> SQLServer
    Services --> WorkflowEngine
    Services --> MailService
    Services --> LogService
```

---

## 9. 部署架構圖

### 9.1 部署架構

```mermaid
graph TB
    subgraph "Client Tier"
        Browser[Web Browser<br/>使用者瀏覽器]
    end
    
    subgraph "Web Server"
        BlazorServer[Blazor Server<br/>ASP.NET Core]
        SignalR[SignalR Hub<br/>即時通訊]
    end
    
    subgraph "Application Tier"
        APIServices[API Services<br/>RESTful API]
        BusinessLogic[Business Logic<br/>應用服務層]
    end
    
    subgraph "Data Tier"
        SQLServer[(SQL Server<br/>資料庫)]
        Cache[Redis Cache<br/>快取]
    end
    
    subgraph "External Services"
        WorkflowService[Workflow Service<br/>工作流程服務]
        MailService[Mail Service<br/>郵件服務]
        FileStorage[File Storage<br/>檔案儲存]
    end
    
    Browser -->|HTTP/HTTPS| BlazorServer
    BlazorServer -->|WebSocket| SignalR
    BlazorServer --> APIServices
    APIServices --> BusinessLogic
    BusinessLogic --> SQLServer
    BusinessLogic --> Cache
    BusinessLogic --> WorkflowService
    BusinessLogic --> MailService
    BusinessLogic --> FileStorage
```

---

## 10. 資料模型關係圖

### 10.1 ER 圖 (Entity Relationship)

```mermaid
erDiagram
    IEPA00H ||--o{ IEPA02H : "員工編號"
    IEPA00H ||--o{ IEPA02D1 : "員工編號"
    IEPA02H ||--o{ IEPA02D1 : "年度+員工編號"
    IEPA02D1 }o--|| IEPASFH : "假別代碼"
    IEPA00H }o--|| IEPAMEH : "權限設定"
    IEPA02D1 }o--|| IEWF00H : "工作流程"
    IEPA00H ||--o{ IEPABGH : "異動歷史"
    IEPA02D1 ||--o{ IEPA03D1 : "統計資料"
    
    IEPA00H {
        string pa_no PK
        string pa_name
        string dp_no
        datetime pa_indat
        datetime pa_oudat
        string pa_wlev
        string pa_cost
    }
    
    IEPA02H {
        string pa_yy PK
        string pa_no PK
        decimal r_pa_resta
        decimal r_pa_restj
    }
    
    IEPA02D1 {
        string uid PK
        string pa_no FK
        string pa_ym
        string pa_wklist
        datetime pa_dates
        string pa_type FK
        decimal pa_day
        decimal pa_hour
        string pa_sure
    }
    
    IEPASFH {
        string pa_typ PK
        string pa_name
        string pa_shif
    }
    
    IEPAMEH {
        string pa_no PK
        string wa_nol
        string wa_noh
        string dp_nol
        string dp_noh
        string pa_wlevl
        string pa_wlevh
        string pa_kind
    }
    
    IEWF00H {
        string wf_no PK
        string wf_runo PK
        string wf_na
        string status
    }
```

---

## 11. 使用案例圖

### 11.1 主要使用案例

```mermaid
graph TB
    User[使用者]
    Admin[系統管理員]
    HR[人事人員]
    
    User --> UC1[新增考勤資料]
    User --> UC2[查詢考勤資料]
    User --> UC3[修改考勤資料]
    User --> UC4[確認考勤資料]
    User --> UC5[建立工作流程]
    
    HR --> UC6[批次處理考勤]
    HR --> UC7[查詢統計報表]
    HR --> UC8[匯出考勤資料]
    
    Admin --> UC9[權限設定]
    Admin --> UC10[系統參數設定]
    Admin --> UC11[假別設定]
    
    UC1 --> UC12[權限檢查]
    UC2 --> UC12
    UC3 --> UC12
    UC4 --> UC12
    UC5 --> UC12
    
    UC1 --> UC13[資料驗證]
    UC3 --> UC13
    UC4 --> UC13
    
    UC4 --> UC14[考勤計算]
    UC6 --> UC14
    
    UC5 --> UC15[工作流程處理]
```

---

## 12. 整合架構圖

### 12.1 系統整合架構

```mermaid
graph TB
    subgraph "IEPA02 系統"
        PA02Module[PA02 模組<br/>考勤管理]
        PA03Module[PA03 模組<br/>考勤統計]
        PA07Module[PA07 模組<br/>特休管理]
    end
    
    subgraph "共用服務"
        CommonService[通用服務<br/>Iechkc.bas]
        WorkflowService[工作流程服務<br/>ChkcWF1.bas]
        ValidationService[驗證服務<br/>PA_CHKC.cls]
    end
    
    subgraph "其他系統模組"
        PA00Module[PA00 模組<br/>人事基本資料]
        WF00Module[WF00 模組<br/>工作流程]
        SE00Module[SE00 模組<br/>系統設定]
    end
    
    subgraph "資料庫"
        Database[(SQL Server)]
    end
    
    PA02Module --> CommonService
    PA02Module --> WorkflowService
    PA02Module --> ValidationService
    PA03Module --> CommonService
    PA07Module --> CommonService
    
    PA02Module --> PA00Module
    PA02Module --> WF00Module
    PA02Module --> SE00Module
    
    CommonService --> Database
    WorkflowService --> Database
    ValidationService --> Database
    PA00Module --> Database
    WF00Module --> Database
    SE00Module --> Database
```

---

## 13. 錯誤處理流程圖

### 13.1 錯誤處理流程

```mermaid
flowchart TD
    Start([操作開始]) --> TryOperation[執行操作]
    TryOperation --> CheckError{發生錯誤?}
    
    CheckError -->|否| Success[操作成功]
    Success --> End([結束])
    
    CheckError -->|是| LogError[記錄錯誤]
    LogError --> ErrorType{錯誤類型}
    
    ErrorType -->|資料驗證錯誤| ShowValidationError[顯示驗證錯誤]
    ErrorType -->|權限錯誤| ShowPermissionError[顯示權限錯誤]
    ErrorType -->|資料庫錯誤| ShowDatabaseError[顯示資料庫錯誤]
    ErrorType -->|系統錯誤| ShowSystemError[顯示系統錯誤]
    
    ShowValidationError --> Rollback[回滾交易]
    ShowPermissionError --> Rollback
    ShowDatabaseError --> Rollback
    ShowSystemError --> Rollback
    
    Rollback --> UnlockResources[解除資源鎖定]
    UnlockResources --> ShowUserMessage[顯示使用者訊息]
    ShowUserMessage --> End
```

---

## 14. 效能優化建議圖

### 14.1 快取策略圖

```mermaid
graph LR
    Request[使用者請求] --> CheckCache{檢查快取}
    
    CheckCache -->|快取命中| ReturnCache[返回快取資料]
    CheckCache -->|快取未命中| QueryDB[查詢資料庫]
    
    QueryDB --> ProcessData[處理資料]
    ProcessData --> SaveCache[儲存到快取]
    SaveCache --> ReturnData[返回資料]
    
    ReturnCache --> Response[回應使用者]
    ReturnData --> Response
    
    subgraph "快取資料類型"
        EmployeeCache[員工基本資料快取]
        LeaveTypeCache[假別設定快取]
        PermissionCache[權限設定快取]
        SystemParamCache[系統參數快取]
    end
    
    SaveCache --> EmployeeCache
    SaveCache --> LeaveTypeCache
    SaveCache --> PermissionCache
    SaveCache --> SystemParamCache
```

---

## 15. 安全架構圖

### 15.1 安全控制流程

```mermaid
flowchart TD
    User[使用者] --> Authenticate[身份驗證]
    Authenticate --> CheckAuth{驗證成功?}
    
    CheckAuth -->|否| Reject[拒絕存取]
    Reject --> End([結束])
    
    CheckAuth -->|是| GetPermission[取得權限]
    GetPermission --> CheckPermission{權限檢查}
    
    CheckPermission -->|無權限| ShowPermissionError[顯示權限錯誤]
    ShowPermissionError --> End
    
    CheckPermission -->|有權限| ValidateInput[輸入驗證]
    ValidateInput --> CheckInput{驗證通過?}
    
    CheckInput -->|否| ShowValidationError[顯示驗證錯誤]
    ShowValidationError --> End
    
    CheckInput -->|是| SanitizeInput[清理輸入]
    SanitizeInput --> ExecuteOperation[執行操作]
    ExecuteOperation --> AuditLog[記錄操作日誌]
    AuditLog --> End
```

---

## 16. 圖表說明

### 16.1 圖表用途說明

| 圖表類型 | 用途 | 適用場景 |
|---------|------|---------|
| **系統架構圖** | 展示整體系統結構和層級關係 | 系統設計、技術選型 |
| **元件圖** | 展示系統元件及其依賴關係 | 模組設計、重構規劃 |
| **時序圖** | 展示物件間互動的時間順序 | 流程分析、除錯 |
| **類別圖** | 展示類別結構和關係 | 物件導向設計 |
| **活動圖** | 展示業務流程的執行步驟 | 業務邏輯分析 |
| **資料流程圖** | 展示資料在系統中的流動 | 資料處理分析 |
| **狀態圖** | 展示物件的狀態轉換 | 狀態管理設計 |
| **ER 圖** | 展示資料庫實體關係 | 資料庫設計 |

### 16.2 使用建議

1. **系統設計階段**: 使用系統架構圖、元件圖、類別圖
2. **業務分析階段**: 使用活動圖、資料流程圖、使用案例圖
3. **開發階段**: 使用時序圖、狀態圖進行除錯
4. **文件階段**: 使用 ER 圖、部署架構圖進行文件化

---

**文件版本**: 1.0  
**建立日期**: 2025年  
**最後更新**: 2025年

