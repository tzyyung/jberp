# IEServer 核心架構與功能調用文檔

## 一、IEServer 概述

### 1.1 專案位置

- **專案路徑**：`old_system\Core.Vb6\Server\IEServer\`
- **專案檔案**：`IEServer.vbp`
- **輸出檔案**：`IEServerRT.dll`（Runtime DLL）
- **專案類型**：OLE DLL（ActiveX DLL）

### 1.2 專案群組

IEServer 是 `Server.vbg` 專案群組的核心專案：

```
Server.vbg
├── IEServer\IEServer.vbp (核心應用伺服器)
├── ADODriver\ADODriver.vbp (ADO 資料庫驅動)
├── LoginServer\IELoginServer.vbp (登入伺服器)
├── Rpt_RT\RPT_RT.vbp (報表執行時)
├── RptServer\RptServer.vbp (報表伺服器)
├── Optimizer\Optimizer.vbp (優化器)
└── IEMTS2\IEMTS2.vbp (MTS 服務)
```

### 1.3 核心功能

IEServer 是 JBERP 系統的**應用伺服器核心**，提供：
- Client-Server 通訊機制
- 資料庫連線管理
- 參數封裝與傳遞（Pack/Unpack）
- 資料集封裝與傳遞（CursorPack/CursorUnpack）
- 交易管理（Transaction）
- 錯誤處理與日誌記錄

---

## 二、核心類別架構

### 2.1 ServerData.cls（伺服器資料核心類別）

#### 2.1.1 類別概述

**功能**：提供 Client 端呼叫 App Server 的統一介面

**實作介面**：
- `IIEVersion`：版本檢查介面
- `COMSVCSLib.ObjectControl`：MTS 物件控制介面

**主要屬性**：
```vb
Dim mPack As Pack                                    ' 參數封裝物件
Dim mConnectionID As String                         ' 目前連線 ID
Dim mConnectionIDList() As String                   ' 連線 ID 清單
Dim mConnectionIDObject() As DBConnection           ' 連線物件清單
Dim ConnectionObject As IESInterface.DBConnection  ' 目前連線物件
Dim GUIDString As String                            ' 客戶端 GUID
Dim ERPNameString As String                         ' ERP 名稱
```

#### 2.1.2 核心方法

##### ServerInitilize（伺服器初始化）

**功能**：初始化伺服器連線，驗證客戶端身份

**參數**：
- `InParrameters`：輸入參數（封裝的 Variant Array）

**流程**：
1. 建立 `Pack` 物件並解析輸入參數
2. 取得 GUID（客戶端唯一識別碼）
3. 驗證客戶端身份（透過 IEMTS2）
4. 設定連線物件（ConnectionObject）
5. 記錄登入資訊（使用者名稱、電腦名稱、IP 等）

**關鍵程式碼**：
```vb
Public Function ServerInitilize(ByVal InParrameters) As Integer
    Dim mMTS As IEMTS
    Set mMTS = CreateObject("IEMTS2.IEMTS")
    If mPack Is Nothing Then Set mPack = CreateObject("IEServer.Pack")
    
    If Not IsEmpty(InParrameters) Then
        mPack.InParam = InParrameters
        hCode = mPack.hCode
        GUIDString = hCode
    End If
    
    ' 驗證客戶端身份
    If mMTS.PropertyType(GUIDString, "UserID") = VTT_BSTR Then
        If mPack.GetInParam("__UserID__", , "") <> mMTS.GetPropertyValue(GUIDString, "UserID") Then
            Err.Raise vbObjectError + 1024, "", "客戶端已登入其他使用者..."
        End If
    End If
    
    ' 設定連線物件
    Set ConnectionObject = Nothing
    mConnectionID = mPack.GetInParam("(IEServer.ConnectionID)", "String", "Default")
    
    ServerInitOK = True
End Function
```

##### OpenRecordSet（開啟資料集）

**功能**：執行 SQL 查詢並回傳 Recordset

**參數**：
- `SQLString`：SQL 查詢字串
- `OptionType`：選項類型（RT_ReadOnly, RT_Insert, RT_Lock4Update, RT_Update）
- `OptionString`：選項字串（如索引提示）

**流程**：
1. 呼叫 `InitRecordSet` 建立 Recordset
2. 透過 `GetDBCObject()` 取得資料庫連線物件
3. 執行 SQL 查詢
4. 回傳 `IESInterface.Recordset`

**關鍵程式碼**：
```vb
Public Function OpenRecordSet(ByVal SQLString As String, _
                              Optional ByVal OptionType As Long = RT_ReadOnly, _
                              Optional ByVal OptionString As String = "") As IESInterface.Recordset
    Set OpenRecordSet = InitRecordSet(GUIDString & mConnectionID, "", SQLString, Empty, GetDBCObject(), OptionType, OptionString)
End Function
```

##### GetParam / SendParam（參數取得/傳送）

**功能**：從 Pack 物件取得/設定參數

**GetParam**：
```vb
Public Function GetParam(ByVal ParamName, Optional DefaultValue As Variant) As Variant
    If mPack Is Nothing Then Set mPack = CreateObject("IEServer.Pack")
    GetParam = mPack.GetInParam(ParamName, "Auto", DefaultValue)
End Function
```

**SendParam**：
```vb
Public Property Let SendParam(ByVal ParamName, ByVal Value As Variant)
    If mPack Is Nothing Then Set mPack = CreateObject("IEServer.Pack")
    mPack.SendOutParam(ParamName) = Value
End Property
```

##### SetConnectionID / ReleaseConnectionID（連線管理）

**功能**：管理多個資料庫連線

**SetConnectionID**：
- 建立新的連線 ID 或切換到現有連線
- 支援巢狀連線（Stack 結構）

**ReleaseConnectionID**：
- 釋放連線 ID
- 自動切換回上一個連線

##### BeginTrans / CommitTrans / RollbackTrans（交易管理）

**功能**：管理資料庫交易

**流程**：
1. `BeginTrans`：開始交易（支援巢狀交易）
2. `CommitTrans`：提交交易
3. `RollbackTrans`：回滾交易

**關鍵程式碼**：
```vb
Public Sub BeginTrans()
    GetDBCObject.BeginTrans
End Sub

Public Sub CommitTrans()
    GetDBCObject.Commit
End Sub

Public Sub RollbackTrans()
    GetDBCObject.Rollback
End Sub
```

##### GetDBCObject（取得資料庫連線物件）

**功能**：取得或建立資料庫連線物件

**流程**：
1. 檢查 `ConnectionObject` 是否為 Nothing
2. 如果是，從 IEMTS2 取得或建立新的連線物件
3. 回傳 `IESInterface.DBConnection`

**關鍵程式碼**：
```vb
Private Function GetDBCObject() As IESInterface.DBConnection
    If ConnectionObject Is Nothing Then
        ' 從 IEMTS2 取得連線物件
        Set ConnectionObject = mMTS.GetObject(GUIDString, DBConnectionID)
        If ConnectionObject Is Nothing Then
            ' 建立新的連線物件
            Set ConnectionObject = CreateObject("ADODriver.ADOConnection")
            ConnectionObject.GUIDString = GUIDString
            Call mMTS.SaveObject(GUIDString, DBConnectionID, ConnectionObject)
        End If
    End If
    Set GetDBCObject = ConnectionObject
End Function
```

##### ServerTerminate2（伺服器終止）

**功能**：清理資源並回傳結果

**參數**：
- `OutParrameters`：輸出參數（回傳給 Client）
- `xErrObject`：錯誤物件
- `ErrLine`：錯誤行號

**流程**：
1. 檢查是否有錯誤
2. 記錄錯誤日誌
3. 設定 Pack 的錯誤資訊
4. 回傳封裝的輸出參數

---

### 2.2 Pack.cls（參數封裝類別）

#### 2.2.1 類別概述

**功能**：封裝 Client 與 Server 之間的參數傳遞

**設計模式**：
- Client 端：`ConstClientIDCode = &H55AA0101`
- Server 端：`ConstServerIDCode = &HAA550101`

**資料結構**：
```vb
' In Parameters
mInListName As Variant      ' 參數名稱清單
mInParameters As Variant     ' 參數值清單

' Out Parameters
mOutParameters() As Variant  ' 輸出參數值清單
mOutListName() As Variant    ' 輸出參數名稱清單
```

#### 2.2.2 核心方法

##### InParam（輸入參數）

**Property Let**：設定輸入參數
```vb
Public Property Let InParam(ByRef InList As Variant)
    mInParameters = InList
    If StdIsVariantArray(CVar(mInParameters(2))) Then 
        mInListName = mInParameters(2)
    End If
    
    ' 驗證 ID Code
    If mInParameters(0) = ConstClientIDCode Then
        ' Server 端處理
        mOutParameters(0) = ConstServerIDCode
        mOutParameters(1) = mInParameters(1)  ' GUID
        mOutParameters(3) = Array(Success, "Success")
    End If
End Property
```

##### GetInParam（取得輸入參數）

**功能**：從輸入參數清單取得指定參數值

**參數**：
- `Name`：參數名稱
- `DataType`：資料類型（預設："Auto"）
- `DefaultValue`：預設值

**關鍵程式碼**：
```vb
Public Function GetInParam(ByVal Name As String, Optional ByRef DataType As String = "Auto", Optional DefaultValue As Variant) As Variant
    For i = LBound(mInListName) To UBound(mInListName)
        If StrComp(mInListName(i), Name, vbTextCompare) = 0 Then
            GetInParam = mInParameters(i + 4)
            Exit Function
        End If
    Next
    ' 找不到參數，回傳預設值或拋出錯誤
    If IsMissing(DefaultValue) Then
        Err.Raise vbObjectError + ErrBaseServer, "", "找不到指定的參數名稱(" & Name & ")"
    Else
        GetInParam = DefaultValue
    End If
End Function
```

##### SendOutParam（傳送輸出參數）

**功能**：設定輸出參數

**關鍵程式碼**：
```vb
Public Property Let SendOutParam(ByVal Name As String, ByVal Data As Variant)
    ' 檢查是否已存在
    For i = 0 To mOutListCount - 1
        If StrComp(mOutListName(i), Name, vbTextCompare) = 0 Then
            mOutParameters(i + 4) = Data
            Exit Property
        End If
    Next
    
    ' 新增參數
    mOutParamCount = mOutParamCount + 1
    mOutListCount = mOutListCount + 1
    ReDim Preserve mOutParameters(mOutParamCount - 1)
    ReDim Preserve mOutListName(mOutListCount - 1)
    mOutListName(mOutListCount - 1) = UCase(Name)
    mOutParameters(mOutParamCount - 1) = Data
End Property
```

##### SetErr / ErrMsg / ErrCode（錯誤處理）

**SetErr**：設定錯誤資訊
```vb
Public Function SetErr(ByVal ErrorCode As Long, ByVal ErrorMsg As String) As Boolean
    If ErrorCode = Success Then SetErr = False: Exit Function
    mOutParameters(3) = Array(ErrorCode, ErrorMsg)
    SetErr = True
End Function
```

**ErrMsg**：取得錯誤訊息（Client 端使用）
```vb
Public Function ErrMsg() As String
    If VarType(mInParameters(3)) > vbArray Then
        ErrMsg = mInParameters(3)(1)
    Else
        ErrMsg = "Undefined Error Message !!"
    End If
End Function
```

---

### 2.3 CursorPack.cls（資料集封裝類別）

#### 2.3.1 類別概述

**功能**：將 Recordset 封裝為 ICursor（Variant Array）以便傳遞給 Client

**資料結構**：
```vb
ICursor = Array(
    ColumnInfo,    ' 欄位資訊陣列
    DataBuffer,    ' 資料緩衝區（二維陣列）
    InfoArray      ' 資訊陣列（IsBeginLoadOk, IsEndLoadOk, MoveMethod 等）
)
```

#### 2.3.2 核心方法

##### Pack（封裝 Recordset）

**功能**：將 Recordset 封裝為 ICursor

**參數**：
- `RecSet`：`IESInterface.Recordset`
- `MoveMethod`：移動方法（DM_MoveFirst, DM_MoveNext 等）

**流程**：
1. 取得欄位資訊（ColumnInfo）
2. 讀取資料到緩衝區（DataBuffer）
3. 處理使用者定義欄位（UserColumn）
4. 建立資訊陣列（InfoArray）
5. 回傳封裝後的 Variant Array

**關鍵程式碼**：
```vb
Public Property Get Pack(ByRef RecSet As IESInterface.Recordset, ByVal MoveMethod As tagDBMoveMethod) As Variant
    ' 1. 建立欄位資訊陣列
    ReDim mColumn(0 To k)
    For i = 0 To k
        mColumn(i) = Array(RecSet.ColumnName(i), RecSet.ColumnType(i), RecSet.ColumnSize(i))
    Next
    
    ' 2. 讀取資料到緩衝區
    BlockSize = IIf(IsBlock, 100, 1)
    ReDim sValues(k, BlockSize - 1)
    j = 0
    Do While Not RecSet.EOF And j < BlockSize
        For i = 0 To k
            sValues(i, j) = RecSet.Value(i)
        Next
        RecSet.DBMove DM_MoveNext
        j = j + 1
    Loop
    
    ' 3. 建立資訊陣列
    mInfor(0) = True   ' IsBeginLoadOk
    mInfor(1) = RecSet.EOF  ' IsEndLoadOk
    mInfor(2) = MoveMethod   ' MoveMethod
    
    ' 4. 回傳封裝後的陣列
    Pack = Array(mColumn, sValues, mInfor)
End Property
```

##### Pack2（封裝指定筆數）

**功能**：封裝指定筆數的資料

**參數**：
- `RecSet`：Recordset
- `RowCount`：要封裝的筆數

**關鍵程式碼**：
```vb
Public Property Get Pack2(ByRef RecSet As IESInterface.Recordset, ByVal RowCount As Long) As Variant
    If RowCount = 0 Then
        mRowCount = 99999
    Else
        mRowCount = RowCount
    End If
    Pack2 = Pack(RecSet, DM_MoveFirst)
    mRowCount = 0
End Property
```

##### AddUserColumn（新增使用者定義欄位）

**功能**：新增自訂欄位到封裝的資料集中

**參數**：
- `ColumnName`：欄位名稱
- `ColumnType`：欄位類型
- `ColumnSize`：欄位大小

---

### 2.4 CursorUnpack.cls（資料集解封類別）

#### 2.4.1 類別概述

**功能**：將 ICursor（Variant Array）解封為可操作的資料集物件

**資料結構**：
```vb
Dim mBuffer() As Variant     ' 資料緩衝區
Dim mColumnInfo As Variant   ' 欄位資訊
Dim mCurrentRow As Long      ' 目前資料列
```

#### 2.4.2 核心方法

##### ICursor（設定 ICursor）

**Property Let**：設定 ICursor 並解封資料

**關鍵程式碼**：
```vb
Public Property Let ICursor(ByRef pCursor As Variant)
    mColumnInfo = pCursor(0)  ' 欄位資訊
    Data = pCursor(1)         ' 資料緩衝區
    mLoadNumber = UBound(Data, 2)   ' 載入筆數
    mColumnCount = UBound(mColumnInfo)  ' 欄位數
    
    ' 複製資料到緩衝區
    ReDim mBuffer(UBound(Data, 1), mLoadNumber)
    For i = 0 To mLoadNumber - 1
        For j = 0 To mColumnCount - 1
            mBuffer(j, i) = Data(j, i)
        Next
    Next
    mCurrentRow = 0
End Property
```

##### Value（取得/設定欄位值）

**Property Get**：取得欄位值
```vb
Public Property Get Value(ByVal Key As Variant) As Variant
    ' 支援欄位名稱或索引
    If VarType(Key) = vbString Then
        ' 依欄位名稱查找
        For i = 0 To mColumnCount - 1
            If StrComp(ColumnName(i), Key, vbTextCompare) = 0 Then
                Value = mBuffer(i, mCurrentRow)
                Exit For
            End If
        Next
    Else
        ' 依索引取得
        Value = mBuffer(Key, mCurrentRow)
    End If
End Property
```

**Property Let**：設定欄位值
```vb
Public Property Let Value(ByVal Key As Variant, ByVal iValue As Variant)
    ' 類似 Property Get 的邏輯，但設定值
    mBuffer(i, mCurrentRow) = iValue
End Property
```

##### DBMove（移動資料列）

**功能**：移動目前資料列位置

**參數**：
- `MoveMethod`：移動方法（DM_MoveFirst, DM_MoveNext, DM_MovePrevious, DM_MoveLast）
- `Num`：移動筆數（預設：1）

**關鍵程式碼**：
```vb
Public Function DBMove(ByVal MoveMethod As tagDBMoveMethod, Optional ByVal Num As Long = 1) As Long
    Select Case MoveMethod
    Case DM_MoveFirst
        mCurrentRow = 0
    Case DM_MoveNext
        mCurrentRow = mCurrentRow + Num
        If mCurrentRow >= mLoadNumber Then mCurrentRow = mLoadNumber
    Case DM_MovePrevious
        mCurrentRow = mCurrentRow - Num
        If mCurrentRow < 0 Then mCurrentRow = -1
    Case DM_MoveLast
        mCurrentRow = mLoadNumber - 1
    End Select
    DBMove = mCurrentRow
End Function
```

##### EOF / BOF（資料列位置檢查）

**功能**：檢查是否到達資料集開頭或結尾

```vb
Public Function EOF() As Boolean
    EOF = (mCurrentRow >= mLoadNumber)
End Function

Public Function BOF() As Boolean
    BOF = (mCurrentRow < 0)
End Function
```

---

### 2.5 SQLSplit.cls（SQL 分割類別）

#### 2.5.1 類別概述

**功能**：解析和重組 SQL 語句，支援動態修改 SQL 的 SELECT、FROM、WHERE、ORDER BY 等子句

#### 2.5.2 核心方法

##### SQL（取得/設定 SQL）

**Property Get**：重組並回傳 SQL
```vb
Public Property Get SQL() As String
    SQL = RebuildSQL()
End Property
```

**Property Let**：設定 SQL 並解析
```vb
Public Property Let SQL(NewSQL As String)
    Create NewSQL
End Property
```

##### Create（解析 SQL）

**功能**：解析 SQL 語句的各個子句

**解析的子句**：
- `SELECT`：選取欄位
- `FROM`：資料表
- `WHERE`：條件
- `ORDER BY`：排序
- `GROUP BY`：群組
- `HAVING`：群組條件

**關鍵程式碼**：
```vb
Private Sub Create(SQL As String)
    sSQLSource = SQL
    LocSQL = UCase(sSQLSource)
    
    ' 解析各個子句的位置
    Loc(SQL_SubSelect) = InStr(1, LocSQL, "SELECT ")
    Loc(SQL_SubFrom) = InStr(1, LocSQL, " FROM ")
    Loc(SQL_SubWhere) = InStrRev(LocSQL, " WHERE ")
    Loc(SQL_SubOrderBy) = InStrRev(LocSQL, " ORDER BY ")
    ' ... 其他子句
    
    ' 自動加入 TOP 限制（如果沒有）
    If InStr(1, LocSQL, " TOP ", vbTextCompare) = 0 Then
        BlockSize = RegGetValueLong(HKEY_LOCAL_MACHINE, "Software\IEMIS\Server", "BlockSize", 100) + 1
        sSQLSource = Left(sSQLSource, Loc(SQL_SubSelect) + 5) + " TOP " + CStr(BlockSize) + Right(sSQLSource, Len(sSQLSource) - Loc(SQL_SubSelect) - 5)
    End If
End Sub
```

---

### 2.6 PrivateServer.cls（私有伺服器類別）

#### 2.6.1 類別概述

**功能**：提供私有伺服器功能，如權限檢查、專案列表等

#### 2.6.2 核心方法

##### InitGetPrjListPermission（取得專案列表權限）

**功能**：檢查使用者對指定專案列表的權限

**參數**：
- `Parameters`：封裝的參數（包含 PList, Userid）

**流程**：
1. 取得專案列表（PList）和使用者 ID
2. 查詢使用者的群組（iess01d1）
3. 查詢使用者和群組的專案權限（iess01d2）
4. 回傳權限陣列（Boolean Array）

**關鍵程式碼**：
```vb
Public Function InitGetPrjListPermission(ByVal Parameters As Variant) As Variant
    Dim IEs As IEServer.ServerData
    Set IEs = CreateObject("IEServer.ServerData")
    IEs.ServerInitilize Parameters
    
    PList = IEs.GetParam("PList")
    UserID = IEs.GetParam("Userid")
    
    ' 查詢使用者群組
    Set nRS = IEs.OpenRecordSet("select pr_inname from iess01d1 where pr_name='" & UserID & "'")
    Do While Not nRS.EOF
        strGroupID = strGroupID + ",'" + nRS.Value("pr_inname") + "'"
        nRS.DBMove DM_MoveNext
    Loop
    
    ' 查詢專案權限
    Set nRS = IEs.OpenRecordSet("select pb_prg from iess01d2 where pr_code='P' and pb_prg in (" & strPrjList & ") and pr_name in (" & strGroupID & ")")
    Do While Not nRS.EOF
        strTemp = strTemp + nRS.Value("pb_prg")
        nRS.DBMove DM_MoveNext
    Loop
    
    ' 檢查權限
    For i = 0 To UBound(iArr)
        If InStr(1, strTemp, iArr(i), vbTextCompare) Then
            iBrr(i) = True
        End If
    Next
    
    InitGetPrjListPermission = iBrr
End Function
```

---

## 三、功能調用流程

### 3.1 Client 端呼叫 App Server 的流程

```
Client 端 (PA02A.cls)
    ↓
1. 建立 ServerData 物件
   Set IEs = CreateObject("IEServer.ServerData")
    ↓
2. 封裝參數
   Set mPack = CreateObject("IEServer.Pack")
   mPack.ClearOutParam(GUID)
   mPack.SendOutParam("參數名稱") = 參數值
    ↓
3. 初始化伺服器
   IEs.ServerInitilize(mPack.OutParam)
    ↓
4. 呼叫 App Server 方法
   Result = mAPPA02.GetData(IEs.SendParams)
    ↓
5. 取得結果
   ResultCursor = IEs.GetParam("ResultCursor")
    ↓
6. 解封資料集
   Set LocalCursor = CreateObject("IEServer.CursorUnpack")
   LocalCursor.ICursor = ResultCursor
    ↓
7. 使用資料
   Do While Not LocalCursor.EOF
       Value = LocalCursor.Value("欄位名稱")
       LocalCursor.DBMove DM_MoveNext
   Loop
    ↓
8. 終止伺服器
   IEs.ServerTerminate2(OutParams, Err)
```

### 3.2 App Server 端處理流程

```
App Server 端 (PA02a.cls)
    ↓
1. 接收參數
   Public Function GetData(ByVal Parameters As Variant) As Variant
    ↓
2. 初始化 ServerData
   If IEs Is Nothing Then Set IEs = CreateObject("IEServer.ServerData")
   IEs.ServerInitilize Parameters
    ↓
3. 取得輸入參數
   LoadMethod = IEs.GetParam("LoadMethod")
   ValueList = IEs.GetParam("ValueList")
    ↓
4. 執行 SQL 查詢
   Set PA02HRset = IEs.OpenRecordSet("select * from iePA02h ...")
    ↓
5. 封裝資料集
   Set SPA02H = CreateObject("IEServer.CursorPack")
   ICursor = SPA02H.Pack(PA02HRset, LoadMethod)
    ↓
6. 設定輸出參數
   IEs.SendParam("PA02H") = ICursor
   IEs.SendParam("PA02D1") = ICursorD1
    ↓
7. 回傳結果
   GetData = IEs.SendParams
   (實際上回傳 mPack.OutParam)
```

### 3.3 資料庫操作流程

```
ServerData.OpenRecordSet
    ↓
InitRecordSet (PublicModule.bas)
    ↓
GetDBCObject (ServerData.cls)
    ↓
Connection2Database (PublicModule.bas)
    ↓
ADODriver.ADOConnection.OpenRecordSet
    ↓
SQL Server / Oracle Database
```

### 3.4 交易管理流程

```
開始交易
IEs.BeginTrans
    ↓
執行多個 SQL 操作
IEs.OpenRecordSet("UPDATE ...")
IEs.OpenRecordSet("INSERT ...")
    ↓
提交或回滾
IEs.CommitTrans 或 IEs.RollbackTrans
```

---

## 四、關鍵技術細節

### 4.1 GUID 機制

**用途**：識別每個 Client 連線的唯一識別碼

**格式**：`{GUID-String}`

**使用場景**：
- 連線管理（ConnectionID）
- 權限驗證
- 資源追蹤（Recordset、Connection）

**取得方式**：
```vb
' Client 端產生 GUID
Dim GUID As String
GUID = CreateGUID()  ' 使用 CoCreateGuid API

' Server 端取得 GUID
GUIDString = mPack.hCode  ' 從 Pack 物件取得
```

### 4.2 ConnectionID 機制

**用途**：支援多個資料庫連線（如跨資料庫查詢）

**預設值**：`"Default"`

**使用方式**：
```vb
' 設定新的連線 ID
IEs.SetConnectionID("Connection1")

' 執行 SQL（使用 Connection1）
Set RS = IEs.OpenRecordSet("SELECT * FROM Table1")

' 釋放連線 ID（切換回上一個）
IEs.ReleaseConnectionID("Connection1")
```

**實作**：使用 Stack 結構管理連線

### 4.3 Pack/Unpack 機制

**Pack（封裝）**：
- Client → Server：封裝輸入參數
- Server → Client：封裝輸出參數和錯誤資訊

**Unpack（解封）**：
- Client 端：解封 Server 回傳的參數和資料集
- Server 端：解封 Client 傳送的參數

**資料格式**：
```vb
' 輸入參數格式
Array(
    ConstClientIDCode,    ' Long: 識別碼
    GUID,                 ' String: GUID
    ParameterNameList,    ' Variant Array: 參數名稱清單
    ErrorInfo,            ' Variant: 錯誤資訊
    Parameter1,           ' Variant: 參數值 1
    Parameter2,           ' Variant: 參數值 2
    ...
)

' 輸出參數格式（類似）
Array(
    ConstServerIDCode,    ' Long: 識別碼
    GUID,                 ' String: GUID
    ParameterNameList,    ' Variant Array: 參數名稱清單
    ErrorInfo,            ' Variant: 錯誤資訊
    Parameter1,           ' Variant: 參數值 1
    Parameter2,           ' Variant: 參數值 2
    ...
)
```

### 4.4 CursorPack/CursorUnpack 機制

**CursorPack（封裝資料集）**：
- 將 Recordset 轉換為 Variant Array
- 支援分批載入（Block Loading）
- 支援使用者定義欄位

**CursorUnpack（解封資料集）**：
- 將 Variant Array 轉換為可操作的資料集物件
- 提供類似 Recordset 的介面（Value, DBMove, EOF, BOF）

**資料格式**：
```vb
ICursor = Array(
    ColumnInfo,    ' Array of Array(ColumnName, ColumnType, ColumnSize)
    DataBuffer,    ' 2D Array: DataBuffer(ColumnIndex, RowIndex)
    InfoArray      ' Array(IsBeginLoadOk, IsEndLoadOk, MoveMethod, ...)
)
```

### 4.5 錯誤處理機制

**錯誤傳遞流程**：
```
App Server 發生錯誤
    ↓
ServerData.ErrorHandle
    ↓
記錄錯誤日誌 (StdErrorLog)
    ↓
Pack.SetErr(ErrorCode, ErrorMsg)
    ↓
ServerTerminate2 回傳錯誤資訊
    ↓
Client 端接收錯誤
    ↓
Pack.ErrCode / Pack.ErrMsg
    ↓
顯示錯誤訊息
```

**錯誤代碼**：
- `Success = 0`：成功
- `Fail = -1`：失敗
- `vbObjectError + ErrBaseServer + XXX`：伺服器錯誤
- `vbObjectError + ErrInherit`：繼承錯誤

---

## 五、與其他模組的整合

### 5.1 與 ADODriver 的整合

**ADODriver**：提供資料庫連線和 Recordset 實作

**整合方式**：
```vb
' ServerData 透過 IESInterface.DBConnection 介面使用 ADODriver
Set ConnectionObject = CreateObject("ADODriver.ADOConnection")
ConnectionObject.GUIDString = GUIDString
Set RecordSet = ConnectionObject.OpenRecordSet(SQL, OptionType, OptionString)
```

### 5.2 與 IEMTS2 的整合

**IEMTS2**：提供 MTS（Microsoft Transaction Server）服務

**整合方式**：
```vb
' 取得/儲存物件
Set mMTS = CreateObject("IEMTS2.IEMTS")
Set ConnectionObject = mMTS.GetObject(GUIDString, DBConnectionID)
Call mMTS.SaveObject(GUIDString, DBConnectionID, ConnectionObject)

' 取得/儲存屬性值
PropertyValue = mMTS.GetPropertyValue(GUIDString, "PropertyName")
Call mMTS.SavePropertyValue(GUIDString, "PropertyName", PropertyValue)
```

### 5.3 與 LoginServer 的整合

**LoginServer**：提供登入驗證服務

**整合方式**：
```vb
Set LoginServer = CreateObject("IELoginServer.LoginServer")
Result = LoginServer.ServerChecking2(UserID, Password, GUID, MachineName)
```

### 5.4 與 ChkProc 的整合

**ChkProc**：提供檢查處理服務（如 Chks.cls）

**整合方式**：
```vb
' Chks 方法需要 IEs 參數
PASE_RSJ = Chks.GOneValue(IEs, "pa_value", "iepaseh", "pa_var", "IEPASE_RSJ")
x_ym = Chks.DateAddtion(IEs, YM_Year, -1, xPA_DATES, "Y")
```

---

## 六、在 IEPA02 專案中的使用

### 6.1 PA02a.cls（App Server 端）

#### 6.1.1 初始化

```vb
Public Function GetData(ByVal Parameters As Variant) As Variant
    Dim IEs As IEServer.ServerData
    If IEs Is Nothing Then Set IEs = CreateObject("IEServer.ServerData")
    IEs.ServerInitilize Parameters
```

#### 6.1.2 取得參數

```vb
LoadMethod = IEs.GetParam("LoadMethod")
ValueList = IEs.GetParam("ValueList")
xIEPA_PAST = IEs.GetParam("xIEPA_PAST")
```

#### 6.1.3 執行 SQL

```vb
Set PA02HRset = IEs.OpenRecordSet("select * from iePA02h a with (nolock) where ...")
Set PA02D1Rset = IEs.OpenRecordSet("select * from iePA02D1 a with (nolock) where ...")
```

#### 6.1.4 封裝資料集

```vb
Set SPA02H = CreateObject("IEServer.CursorPack")
Set SPA02D1 = CreateObject("IEServer.CursorPack")

ICursor = SPA02H.Pack(PA02HRset, LoadMethod)
ICursorD1 = SPA02D1.Pack(PA02D1Rset, DM_MoveFirst)
```

#### 6.1.5 回傳結果

```vb
IEs.SendParam("PA02H") = ICursor
IEs.SendParam("PA02D1") = ICursorD1
GetData = IEs.SendParams
```

### 6.2 PA02A.frm（Client 端）

#### 6.2.1 呼叫 App Server

```vb
' 透過 cntPA02H 容器自動處理
' cntPA02H 內部會：
' 1. 建立 ServerData 物件
' 2. 封裝參數
' 3. 呼叫 App Server
' 4. 解封資料集
' 5. 顯示資料
```

---

## 七、與 .NET 遷移的對應關係

### 7.1 架構對應

| VB6 元件 | .NET 對應 | 說明 |
|---------|----------|------|
| `IEServer.ServerData` | `HttpContext` / `IServiceProvider` | 請求上下文 |
| `IEServer.Pack` | `HttpRequest` / `HttpResponse` | 請求/回應封裝 |
| `IEServer.CursorPack` | `IEnumerable<T>` / `List<T>` | 資料集合 |
| `IEServer.CursorUnpack` | `IEnumerable<T>` / `List<T>` | 資料集合 |
| `IEServer.SQLSplit` | LINQ / EF Core Query | SQL 查詢 |
| `ADODriver.ADOConnection` | `DbContext` | 資料庫連線 |
| `IESInterface.Recordset` | `IQueryable<T>` / `DbSet<T>` | 資料集 |

### 7.2 方法對應

| VB6 方法 | .NET 對應 | 說明 |
|---------|----------|------|
| `ServerInitilize` | `OnActionExecuting` / `Constructor` | 初始化 |
| `GetParam` | `[FromQuery]` / `[FromBody]` | 取得參數 |
| `SendParam` | `return` / `Ok(result)` | 回傳結果 |
| `OpenRecordSet` | `DbContext.Set<T>().Where(...)` | 查詢資料 |
| `BeginTrans` | `DbContext.Database.BeginTransaction()` | 開始交易 |
| `CommitTrans` | `transaction.Commit()` | 提交交易 |
| `RollbackTrans` | `transaction.Rollback()` | 回滾交易 |
| `CursorPack.Pack` | `ToList()` / `ToArray()` | 封裝資料 |
| `CursorUnpack.ICursor` | `foreach` / LINQ | 解封資料 |

### 7.3 實作範例

#### 7.3.1 ServerInitilize 的 .NET 實作

```csharp
// VB6
IEs.ServerInitilize Parameters

// .NET (ASP.NET Core)
public class AttendanceController : ControllerBase
{
    private readonly AttendanceDbContext _context;
    private readonly ILogger<AttendanceController> _logger;
    
    public AttendanceController(AttendanceDbContext context, ILogger<AttendanceController> logger)
    {
        _context = context;
        _logger = logger;
    }
}
```

#### 7.3.2 GetParam 的 .NET 實作

```csharp
// VB6
LoadMethod = IEs.GetParam("LoadMethod")
ValueList = IEs.GetParam("ValueList")

// .NET
[HttpGet]
public async Task<IActionResult> GetData(
    [FromQuery] string loadMethod,
    [FromQuery] string valueList)
{
    // 處理邏輯
}
```

#### 7.3.3 OpenRecordSet 的 .NET 實作

```csharp
// VB6
Set PA02HRset = IEs.OpenRecordSet("select * from iePA02h where ...")

// .NET
var headers = await _context.AttendanceHeaders
    .Include(h => h.Employee)
    .Where(h => h.Year == year && h.EmployeeNo == employeeNo)
    .ToListAsync();
```

#### 7.3.4 CursorPack.Pack 的 .NET 實作

```csharp
// VB6
ICursor = SPA02H.Pack(PA02HRset, LoadMethod)

// .NET
var result = headers.Select(h => new AttendanceHeaderDto
{
    Uid = h.Uid,
    Year = h.Year,
    EmployeeNo = h.EmployeeNo,
    // ...
}).ToList();
```

#### 7.3.5 交易管理的 .NET 實作

```csharp
// VB6
IEs.BeginTrans
' ... 執行操作
IEs.CommitTrans

// .NET
using var transaction = await _context.Database.BeginTransactionAsync();
try
{
    // ... 執行操作
    await _context.SaveChangesAsync();
    await transaction.CommitAsync();
}
catch
{
    await transaction.RollbackAsync();
    throw;
}
```

---

## 八、相關檔案清單

### 8.1 IEServer 核心檔案

- `IEServer\ServerData.cls`：伺服器資料核心類別
- `IEServer\Pack.cls`：參數封裝類別
- `IEServer\CursorPack.cls`：資料集封裝類別
- `IEServer\CursorUnpack.cls`：資料集解封類別
- `IEServer\SQLSplit.cls`：SQL 分割類別
- `IEServer\PrivateServer.cls`：私有伺服器類別
- `IEServer\PublicModule.bas`：公用模組
- `IEServer\CommonModule.bas`：通用模組
- `IEServer\RegisterAPI.bas`：註冊 API

### 8.2 相關專案

- `ADODriver\ADODriver.vbp`：ADO 資料庫驅動
- `LoginServer\IELoginServer.vbp`：登入伺服器
- `IEMTS2\IEMTS2.vbp`：MTS 服務

### 8.3 使用 IEServer 的檔案

- `old_system\ASPer\PA\PA02a.cls`：考勤主檔 App Server
- `old_system\Client\PA\LD001\PA02A.cls`：考勤主檔 Client 端業務邏輯
- `old_system\Client\PA\PA02a.frm`：考勤主檔畫面

---

## 九、重要設計模式

### 9.1 Facade Pattern（外觀模式）

**ServerData** 作為 Facade，提供統一的介面來存取：
- 資料庫連線（ADODriver）
- 參數封裝（Pack）
- 資料集封裝（CursorPack）
- MTS 服務（IEMTS2）

### 9.2 Factory Pattern（工廠模式）

**Connection2Database** 函數作為 Factory，根據 GUID 和 ERP 名稱建立或取得資料庫連線物件。

### 9.3 Adapter Pattern（適配器模式）

**CursorUnpack** 作為 Adapter，將 Variant Array 適配為類似 Recordset 的介面。

### 9.4 Singleton Pattern（單例模式）

**ConnectionObject** 在每個 GUID + ConnectionID 組合中為單例，透過 IEMTS2 管理。

---

## 十、功能調用關係圖

### 10.1 Client 端調用流程

```
Client 端 (PA02A.frm / PA02A.cls)
    │
    ├─► 建立 ServerData
    │   Set IEs = CreateObject("IEServer.ServerData")
    │
    ├─► 建立 Pack
    │   Set mPack = CreateObject("IEServer.Pack")
    │   mPack.ClearOutParam(GUID)
    │   mPack.SendOutParam("參數名稱") = 參數值
    │
    ├─► 初始化伺服器
    │   IEs.ServerInitilize(mPack.OutParam)
    │   │
    │   ├─► Pack.InParam = Parameters
    │   ├─► 驗證 GUID (透過 IEMTS2)
    │   ├─► 取得連線物件 (GetDBCObject)
    │   └─► 記錄登入資訊
    │
    ├─► 呼叫 App Server 方法
    │   Result = mAPPA02.GetData(IEs.SendParams)
    │   │
    │   └─► App Server (PA02a.cls)
    │       ├─► IEs.ServerInitilize(Parameters)
    │       ├─► LoadMethod = IEs.GetParam("LoadMethod")
    │       ├─► Set RS = IEs.OpenRecordSet(SQL)
    │       ├─► Set CursorPack = CreateObject("IEServer.CursorPack")
    │       ├─► ICursor = CursorPack.Pack(RS, MoveMethod)
    │       ├─► IEs.SendParam("PA02H") = ICursor
    │       └─► GetData = IEs.SendParams
    │
    ├─► 解封資料集
    │   Set LocalCursor = CreateObject("IEServer.CursorUnpack")
    │   LocalCursor.ICursor = ResultCursor
    │   Do While Not LocalCursor.EOF
    │       Value = LocalCursor.Value("欄位名稱")
    │       LocalCursor.DBMove DM_MoveNext
    │   Loop
    │
    └─► 終止伺服器
        IEs.ServerTerminate2(OutParams, Err)
```

### 10.2 Server 端內部調用流程

```
ServerData.OpenRecordSet
    │
    ├─► InitRecordSet (PublicModule.bas)
    │   │
    │   ├─► 判斷是 SQL 還是 TableName
    │   ├─► 取得資料庫連線物件
    │   │   GetDBCObject()
    │   │   │
    │   │   ├─► Connection2Database (PublicModule.bas)
    │   │   │   │
    │   │   │   ├─► 從 Registry 取得資料庫類型
    │   │   │   ├─► 建立 ADOConnection
    │   │   │   │   CreateObject("ADODrvRT.ADOConnection")
    │   │   │   └─► Connection(GUIDString, LoginInfo)
    │   │   │
    │   │   └─► 回傳 DBConnection 物件
    │   │
    │   ├─► 執行 SQL 或開啟資料表
    │   │   DBC.OpenRecordSet(SQL, OptionType, IndexString)
    │   │   或
    │   │   DBC.OpenTable(TableName, UID)
    │   │
    │   └─► 回傳 Recordset
    │
    └─► 回傳 IESInterface.Recordset
```

### 10.3 資料封裝流程

```
Recordset (IESInterface.Recordset)
    │
    ├─► CursorPack.Pack
    │   │
    │   ├─► 取得欄位資訊
    │   │   ColumnInfo = Array(ColumnName, ColumnType, ColumnSize)
    │   │
    │   ├─► 讀取資料到緩衝區
    │   │   For Each Row In Recordset
    │   │       For Each Column In Recordset
    │   │           DataBuffer(ColumnIndex, RowIndex) = Value
    │   │       Next
    │   │   Next
    │   │
    │   ├─► 建立資訊陣列
    │   │   InfoArray = Array(IsBeginLoadOk, IsEndLoadOk, MoveMethod)
    │   │
    │   └─► 回傳 ICursor
    │       ICursor = Array(ColumnInfo, DataBuffer, InfoArray)
    │
    └─► Variant Array (可序列化傳遞)
```

### 10.4 資料解封流程

```
ICursor (Variant Array)
    │
    ├─► CursorUnpack.ICursor = ICursor
    │   │
    │   ├─► 解析欄位資訊
    │   │   mColumnInfo = ICursor(0)
    │   │
    │   ├─► 複製資料到緩衝區
    │   │   mBuffer = ICursor(1)
    │   │
    │   └─► 初始化目前資料列
    │       mCurrentRow = 0
    │
    └─► 可操作的資料集物件
        ├─► Value("欄位名稱") 取得值
        ├─► DBMove(MoveMethod) 移動資料列
        ├─► EOF() 檢查是否結束
        └─► BOF() 檢查是否開頭
```

---

## 十一、注意事項

### 11.1 GUID 管理

- GUID 必須在 Client 端產生並在整個連線期間保持不變
- Server 端會驗證 GUID 與 UserID 的對應關係
- GUID 用於追蹤連線和資源
- GUID 格式：`{GUID-String}`

### 11.2 ConnectionID 管理

- 預設 ConnectionID 為 "Default"
- 可以建立多個 ConnectionID 以支援多資料庫連線
- 必須正確釋放 ConnectionID，否則會造成資源洩漏
- ConnectionID 使用 Stack 結構管理（支援巢狀連線）

### 11.3 錯誤處理

- 所有錯誤都應該透過 `SendErrorMsg2` 或 `Pack.SetErr` 設定
- 錯誤資訊會自動記錄到日誌檔案
- Client 端應該檢查 `Pack.ErrCode` 來判斷是否成功
- 錯誤代碼：
  - `Success = 0`：成功
  - `Fail = -1`：失敗
  - `vbObjectError + ErrBaseServer + XXX`：伺服器錯誤

### 11.4 資源清理

- Recordset 使用完畢後應該關閉（`DBClose`）
- ConnectionID 使用完畢後應該釋放（`ReleaseConnectionID`）
- ServerTerminate2 會自動清理資源
- 建議使用 `On Error GoTo` 確保資源正確清理

### 11.5 效能考量

- CursorPack 支援分批載入（Block Loading），預設 BlockSize = 100
- SQLSplit 會自動加入 TOP 限制以提升效能
- 連線物件會快取在 IEMTS2 中，避免重複建立

### 11.6 安全性

- ServerInitilize 會驗證客戶端身份
- GUID 與 UserID 必須匹配
- 所有 SQL 查詢都應該使用參數化查詢（避免 SQL Injection）
- 敏感資訊不應該透過參數傳遞

---

## 十二、相關文檔

### 12.1 核心文檔

- `IEPA02_專案結構與APSer關係文檔.md`：IEPA02 專案結構說明
- `IECHKS_BAS_分析文檔.md`：IECHKS.BAS 代碼邏輯分析
- `PA02a_frm_文檔說明.md`：PA02a.frm 畫面文檔

### 12.2 相關檔案

- `old_system\Core.Vb6\Server\IEServer\`：IEServer 核心檔案
- `old_system\Core.Vb6\Server\ADODriver\`：ADO 資料庫驅動
- `old_system\Core.Vb6\Server\IEMTS2\`：MTS 服務
- `old_system\ASPer\PA\PA02a.cls`：考勤主檔 App Server
- `old_system\Client\PA\LD001\PA02A.cls`：考勤主檔 Client 端業務邏輯

---

**文檔版本**：1.0  
**建立日期**：2024/12/29  
**最後更新**：2024/12/29

