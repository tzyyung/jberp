# PA02a.frm VB6 考勤主檔畫面文檔說明

## 一、概述

### 1.1 功能說明
PA02a.frm 是考勤主檔管理系統的主要畫面，用於管理員工的請假記錄。系統採用主檔（Header）和明細檔（Detail）的架構，支援多種假別的管理、統計和確認功能。

### 1.2 版本歷史
- 初始版本：2000/04/29
- 最後更新：2023/12/29
- 主要開發者：LSG, WCT, Fang, Maria, HMD, Gina 等

### 1.3 資料表結構
- **主檔（Header）**：`iepa02h` - 考勤主檔表頭
  - `PA_YY`：年度
  - `PA_NO`：員工編號
  - `R_PA_RESTA`：剩餘特休時數（計算欄位）
  - `R_PA_RESTJ`：剩餘補休時數（計算欄位）

- **明細檔（Detail）**：`iepa02d1` - 考勤明細檔
  - `PA_DATES`：開始日期
  - `PA_TIMES`：開始時間
  - `PA_TYPE`：假別代碼
  - `PA_DAY`：請假天數
  - `PA_HOUR`：請假時數
  - `PA_DD`：每日時數（通常為 8）
  - `PA_ALLHOUR`：總時數（= PA_DAY * PA_DD + PA_HOUR）
  - `PA_LDAY`：可請假(天/時)數
  - `PA_SURE`：確認狀態（Y/N）
  - `IE_CANCEL`：取消標記（Y/N）

---

## 二、畫面元件結構

### 2.1 表單屬性
```
Form Name: PA02A
Caption: "考勤主檔"
ClientHeight: 8355
ClientWidth: 11985
```

### 2.2 主要控制項

#### 2.2.1 工具列（IEFuncBar1）
- **位置**：表單頂部（Align = Top）
- **高度**：810
- **功能按鈕**：
  - `HeadInsert`：主檔新增
  - `HeadUpdate`：主檔修改
  - `HeadDelete`：主檔刪除
  - `BodyInsert`：明細新增
  - `BodyUpdate`：明細修改
  - `BodyDelete`：明細刪除
  - `Query`：查詢
  - `Sure`：確認
  - `Print`：列印
  - `Language`：語系切換
  - 導覽按鈕：首筆、上一筆、下一筆、末筆

#### 2.2.2 主檔容器（cntPA02H）
- **位置**：工具列下方（Top = 810）
- **高度**：495
- **資料來源**：`iepa02h`
- **主要欄位**：
  - `txhPA_YY`：年度（必填）
  - `txhPA_NO`：員工編號（必填，可選擇）
  - `txhR_PA_RESTA`：剩餘特休（計算欄位，顯示）
  - `txhR_PA_RESTJ`：剩餘補休（計算欄位，顯示）

#### 2.2.3 明細容器（cntPA02D1）
- **位置**：主檔容器下方（Top = 1320）
- **高度**：5415
- **資料來源**：`iepa02d1`
- **主要欄位**：
  - `tx1PA_DATES`：開始日期（必填）
  - `tx1PA_TIMES`：開始時間（必填）
  - `tx1PA_TYPE`：假別代碼（必填，可選擇）
  - `tx1PA_DAY`：請假天數
  - `tx1PA_HOUR`：請假時數
  - `tx1PA_DD`：每日時數
  - `tx1PA_LDAY`：可請假(天/時)數
  - `tx1PA_NOTEYN`：備註（Y/N）
  - `tx1PA_DESC`：請假事由
  - `tx1PA_WKLIST`：工作日清單
  - `tx1IE_CUSER`：確認人員

#### 2.2.4 標籤頁（tabPA02）
- **位置**：表單底部（Top = 7950）
- **高度**：345
- **標籤數量**：根據客戶設定（4-7 個）
- **標籤內容**：
  - Tab 0：考勤明細
  - Tab 1：員工+年度 新增
  - Tab 2：年度統計
  - Tab 3：年度確認
  - Tab 4：未確認考勤明細（可選）
  - Tab 5：假別年度統計（可選）
  - Tab 6：未確認考勤明細（可選）

#### 2.2.5 年度已用時數清單（lstPA02D1）
- **位置**：標籤頁上方（Top = 6750）
- **高度**：1215
- **功能**：顯示年度各假別的使用時數統計

#### 2.2.6 備註標籤（lblremk）
- **位置**：清單左側（Left = 0, Top = 6760）
- **高度**：1155
- **寬度**：195
- **文字**："年度已用時數"

---

## 三、主要功能邏輯

### 3.1 表單初始化（Form_Initialize）
```vb
' 建立與 App Server 的連線
Set mAPPA02 = IEC.CreateServerObject("APPA02.PA02A")
Set mPA_CHKs = IEC.CreateServerObject("APPA02.PA_CHKs")
```

### 3.2 表單載入（Form_Load）
**主要邏輯**：
1. 取得系統參數：
   - `IE_CUSTNAME`：客戶名稱
   - `IEPA_PAST`：權限設定（決定是否為員工自助）
   - `IEPASE_06DATES`、`IEPASE_06DATEE`：系統日期範圍
   - `PA02_LDAY`：是否允許跨年度累積可請假時數

2. 權限控制：
   - 如果 `xIEPA_PAST` 首字元為空白，表示為員工自助模式
   - 員工自助模式下，隱藏主檔刪除、確認按鈕
   - 員工自助模式下，限制只能查詢自己的資料

3. 標籤頁設定：
   - 根據客戶名稱（`wIE_CUSTNAME`）設定不同的標籤頁數量
   - `TF001`：6 個標籤頁
   - 其他客戶：5 個標籤頁

4. 初始資料載入：
   - 移動到最後一筆主檔記錄（`cntPA02H.DBMove DM_MoveLast`）

### 3.3 主檔容器事件

#### 3.3.1 cntPA02H_BeforeAction
**功能**：在執行主檔操作前進行檢查
- **新增模式**：無需檢查
- **修改模式**：檢查資料表是否被鎖定

#### 3.3.2 cntPA02H_LoadBlock
**功能**：載入主檔資料
**邏輯流程**：
1. 取得載入方法（LoadMethod）：首筆、上一筆、下一筆、末筆
2. 呼叫 App Server 的 `GetData` 方法取得主檔資料
3. 同時載入對應的明細資料（`PA02D1`）
4. 載入年度統計資料（`pa02d11`）並顯示在 `lstPA02D1` 中

**年度統計顯示格式**：
```
假別代碼.假別名稱  時數
例如：A.特休  128.00  J.補休  240.00
```

#### 3.3.3 cntPA02H_SaveRow
**功能**：儲存主檔資料
**邏輯流程**：
1. 將緩衝區資料打包成 Cursor
2. 呼叫 App Server 的 `Update` 方法
3. 取得回傳的 UID 並更新到主檔
4. 如果是新增模式，準備明細檔的新增狀態

#### 3.3.4 cntPA02H_CancelEdit
**功能**：取消主檔編輯
**邏輯流程**：
- **新增模式**：重新載入主檔，啟用明細容器
- **修改模式**：解除資料表鎖定

### 3.4 明細容器事件

#### 3.4.1 cntPA02D1_BeforeAction
**功能**：在執行明細操作前進行檢查
- **新增模式**：檢查主檔是否被鎖定
- **修改模式**：檢查主檔和明細檔是否被鎖定

#### 3.4.2 cntPA02D1_LoadBlock
**功能**：載入明細資料
**邏輯流程**：
1. 取得載入方法和關鍵值（PA_DATES, PA_TIMES）
2. 取得主檔的關聯鍵值（PA_NO, PA_YY）
3. 呼叫 App Server 的 `GetDatad1` 方法取得明細資料

#### 3.4.3 cntPA02D1_SaveRow
**功能**：儲存明細資料
**邏輯流程**：
1. 設定明細的員工編號（從主檔取得）
2. 將緩衝區資料打包成 Cursor
3. 呼叫 App Server 的 `UpdateD1` 方法
4. 取得回傳的 UID、PA_USER、PA_WKLIST 並更新
5. 如果是新增模式，重新載入主檔（更新剩餘時數）
6. 重新載入年度統計資料並顯示

#### 3.4.4 cntPA02D1_CancelEdit
**功能**：取消明細編輯
**邏輯流程**：
- **新增模式**：解除主檔鎖定
- **修改模式**：解除主檔和明細檔鎖定

### 3.5 工具列按鈕事件（IEFuncBar1_Click）

#### 3.5.1 HeadInsert（主檔新增）
**功能**：新增一筆主檔記錄
**邏輯**：
1. 停用明細容器（`cntPA02D1.CursorEnabled = False`）
2. 清空年度統計清單
3. 準備主檔新增狀態（`cntPA02H.PreInsert`）

**注意事項**：
- 新增模式下，年度和員工編號可以編輯
- 按下 ESC 鍵可取消新增

#### 3.5.2 HeadUpdate（主檔修改）
**功能**：修改主檔記錄
**邏輯**：
1. 檢查是否有 UID（是否有記錄）
2. 準備主檔修改狀態（`cntPA02H.PreUpdate`）

#### 3.5.3 HeadDelete（主檔刪除）
**功能**：刪除主檔記錄
**邏輯**：
1. 檢查權限（員工自助模式不允許刪除）
2. 檢查是否有 UID
3. 檢查是否在系統日期範圍內
4. 顯示確認訊息
5. 呼叫 App Server 的 `Delete` 方法
6. 檢查是否有已確認的明細（`SureYN`）
7. 移動到下一筆記錄

**注意事項**：
- 如果有已確認的明細，不允許刪除
- 按下 ESC 鍵可取消刪除

#### 3.5.4 BodyInsert（明細新增）
**功能**：新增一筆明細記錄
**邏輯**：
1. 檢查主檔是否有 UID
2. 準備明細新增狀態（`cntPA02D1.PreInsert`）

#### 3.5.5 BodyUpdate（明細修改）
**功能**：修改明細記錄
**邏輯**：
1. 檢查明細是否已確認（`pa_sure = "Y"`）
2. 檢查是否有 UID
3. 檢查是否在系統日期範圍內
4. 準備明細修改狀態（`cntPA02D1.PreUpdate`）

**注意事項**：
- 已確認的明細不允許修改
- 按下 ESC 鍵可取消修改

#### 3.5.6 BodyDelete（明細刪除）
**功能**：刪除明細記錄
**邏輯**：
1. 檢查明細是否已確認
2. 檢查是否有 UID
3. 檢查是否在系統日期範圍內
4. 顯示確認訊息
5. 呼叫 App Server 的 `DeleteD1` 方法
6. 重新載入主檔（更新剩餘時數）

#### 3.5.7 Sure（確認）
**功能**：確認明細記錄
**邏輯**：
1. 檢查是否在系統日期範圍內
2. 呼叫 App Server 的 `Sure` 方法
3. 重新載入主檔和明細

#### 3.5.8 Query（查詢）
**功能**：開啟查詢視窗
**邏輯**：
- 呼叫 `IEFuncBar1_QueryMenuClick` 事件

### 3.6 欄位驗證事件

#### 3.6.1 txhPA_YY_CheckOut（年度欄位驗證）
**功能**：驗證年度欄位
**邏輯**：
1. 如果是員工自助模式，設定員工編號為登入使用者，並設為唯讀
2. 檢查年度是否在系統日期範圍內
3. 檢查是否已有相同年度+員工編號的記錄（新增模式）

#### 3.6.2 txhPA_NO_CheckOut（員工編號欄位驗證）
**功能**：驗證員工編號欄位
**邏輯**：
1. 如果是員工自助模式，檢查是否為登入使用者
2. 檢查員工是否存在且符合年度範圍
3. 如果是新增模式，檢查是否已有相同年度+員工編號的記錄

#### 3.6.3 txhPA_NO_WinBeforeSelect（員工選擇視窗前置處理）
**功能**：設定員工選擇視窗的資料來源
**邏輯**：
1. 根據權限設定（`xIEPA_PAST`）決定查詢範圍
2. 如果是最大權限（`IEMIS`），查詢所有員工
3. 如果是限制權限，根據 `iepameh` 表的設定過濾員工
4. 如果是員工自助模式，只顯示登入使用者的資料

#### 3.6.4 tx1PA_TYPE_CheckOut（假別欄位驗證）
**功能**：驗證假別欄位
**邏輯**：
1. 取得假別的預設值（`pa_dd`、`pa_limit` 等）
2. 設定 `PA_DD`（每日時數）
3. 如果是特休（A），計算可請假時數
4. 如果是補休（J），計算可請假時數

#### 3.6.5 tx1PA_DATES_CheckOut（開始日期欄位驗證）
**功能**：驗證開始日期欄位
**邏輯**：
1. 檢查日期格式
2. 檢查日期是否在系統日期範圍內
3. 如果是新增模式，設定預設的開始時間

#### 3.6.6 tx1PA_TIMES_CheckOut（開始時間欄位驗證）
**功能**：驗證開始時間欄位
**邏輯**：
1. 檢查時間格式
2. 如果是新增模式，設定預設的結束時間

#### 3.6.7 tx1PA_DAY_CheckOut（請假天數欄位驗證）
**功能**：驗證請假天數欄位
**邏輯**：
1. 計算總時數（`PA_ALLHOUR = PA_DAY * PA_DD + PA_HOUR`）
2. 檢查是否超過可請假時數
3. 更新剩餘時數顯示

#### 3.6.8 tx1PA_HOUR_CheckOut（請假時數欄位驗證）
**功能**：驗證請假時數欄位
**邏輯**：
1. 根據假別的計算方式（`pa_unit1`）進行時數調整
2. 計算總時數
3. 檢查是否超過可請假時數
4. 更新剩餘時數顯示

#### 3.6.9 tx1PA_LDAY_CheckOut（可請假時數欄位驗證）
**功能**：驗證可請假時數欄位
**邏輯**：
1. 檢查是否超過假別的限制時數（`pa_limit`）
2. 如果是特休（A），需要考慮跨年度邏輯

---

## 四、剩餘時數計算邏輯

### 4.1 剩餘特休（R_PA_RESTA）計算

**計算方式**：
```
剩餘特休 = 總特休時數 - 已使用特休時數
```

**總特休時數（XPA_LDAY）**：
- 來源：`sum(pa_lday)` from `iepa02d1`
- 條件：`pa_no = ?` AND `pa_type = 'A'` AND `substring(pa_dates,1,4) = ?`
- 單位：時數

**已使用特休時數（XPA_DAY）**：
- 來源：`sum(pa_day + pa_hour/pa_dd)` from `iepa02d1`
- 條件：同上
- 單位：天數（需要轉換為時數）
- 轉換方式：`sum((pa_day + pa_hour/pa_dd) * pa_dd) = sum(pa_allhour)`

**特殊情況**：
- 如果有跨年度設定（`iepaa5d1`），需要考慮去年剩餘特休（`XPA_LDAY1`）
- 計算公式：`剩餘特休 = XPA_LDAY + XPA_LDAY1 - 已使用特休時數`

### 4.2 剩餘補休（R_PA_RESTJ）計算

**計算方式**：
```
剩餘補休 = 總補休時數 + 去年剩餘補休 - 已使用補休時數
```

**總補休時數**：
- 來源：`sum(pa_hour)` from `iepa03d1`
- 條件：`pa_no = ?` AND `pa_rest IN ('Y','S')` AND `pa_sure = 'Y'` AND `substring(pa_ym,1,4) = ?`
- 單位：時數

**去年剩餘補休**：
- 來源：`pa_restj` from `iepabhh`
- 條件：`pa_no = ?` AND `pa_ym = ?/12`（去年12月）
- 單位：時數

**已使用補休時數**：
- 來源：`sum(pa_allhour)` from `iepa02d1`
- 條件：`pa_no = ?` AND `pa_type = 'J'` AND `pa_sure = 'Y'` AND `substring(pa_dates,1,4) = ?`
- 單位：時數

---

## 五、假別計算方式

### 5.1 假別單位（pa_unit1）說明

- **A**：15分鐘為單位計算
- **B**：半小時為單位計算
- **C**：1小時為單位計算
- **D**：半日為單位計算
- **E**：1日為單位計算
- **F**：四捨五入到小數點後2位

### 5.2 時數調整邏輯

根據 `pa_unit1` 的值，系統會自動調整輸入的時數：

```vb
Select Case Mid(wpa_unit1, 1, 1)
    Case "A", ""  ' 15分鐘為單位
        ' 0-0.25小時 -> 0.25小時
        ' 0.25-0.5小時 -> 0.5小時
        ' 0.5-0.75小時 -> 0.75小時
        ' 0.75-1小時 -> 1小時
        
    Case "B"   ' 半小時為單位
        ' <= 0.5小時 -> 0.5小時
        ' > 0.5小時 -> 1小時
        
    Case "C"   ' 1小時為單位
        ' 有小數 -> 進位到1小時
        
    Case "D"   ' 半日為單位
        ' 超過半日時數 -> 進位到1日
        
    Case "E"   ' 1日為單位
        ' 有小數 -> 進位到1日
        
    Case "F"   ' 四捨五入
        ' 四捨五入到小數點後2位
End Select
```

---

## 六、權限控制

### 6.1 權限參數（xIEPA_PAST）

- **首字元為空白**：員工自助模式
  - 隱藏主檔刪除按鈕
  - 隱藏確認按鈕
  - 限制只能查詢自己的資料
  - 年度和員工編號自動設定為登入使用者

- **首字元為 "0"**：最大權限（IEMIS）
  - 可以查詢所有員工
  - 可以使用所有功能

- **其他**：限制權限
  - 根據 `iepameh` 表的設定過濾員工
  - 可以設定部門、職等、員工類別等限制

### 6.2 系統日期範圍檢查

系統會檢查操作是否在允許的日期範圍內：

- **主檔刪除**：檢查年度是否在系統日期範圍內（`ECT_INAF`）
- **明細修改/刪除/確認**：檢查開始日期是否在系統日期範圍內（`ECT_INBT`）

---

## 七、資料鎖定機制

### 7.1 鎖定時機

- **主檔修改**：鎖定 `IEPA02H` 表
- **明細新增**：鎖定 `IEPA02H` 表
- **明細修改**：鎖定 `IEPA02H` 和 `IEPA02D1` 表

### 7.2 解鎖時機

- **取消編輯**：自動解鎖
- **儲存成功**：自動解鎖
- **儲存失敗**：自動解鎖

---

## 八、錯誤處理

### 8.1 錯誤處理機制

所有事件處理函數都包含錯誤處理：

```vb
On Error GoTo ErrHandle
' ... 主要邏輯 ...
Exit Sub

ErrHandle:
   IEC.ErrorHandle "PA02A.函數名稱", Err
End Sub
```

### 8.2 常見錯誤訊息

- `&M2001`：資料被其他使用者鎖定
- `&M2040`：無資料
- `&M2042`：確認刪除
- `&M2077`：不在系統日期範圍內
- `&M2118`：已確認，無法操作
- `&M6501`：資料重複
- `&M6507`：無權限

---

## 九、重要變數說明

### 9.1 全域變數

```vb
Dim mAPPA02 As Object          ' App Server 物件
Dim mPA_CHKs As Object         ' 假別檢查物件
Dim xIEPA_PAST As String       ' 權限設定
Dim mSYS_STR As String         ' 系統開始日期
Dim mSYS_END As String         ' 系統結束日期
Dim xPA_LDAY As Currency       ' 總特休時數
Dim xPA_LDAY1 As Currency      ' 去年剩餘特休時數
Dim xPA_DAY As Currency        ' 已使用特休時數
Dim xPA_DAY1 As Currency       ' 跨年度已使用特休時數
Dim LoginUserID As String      ' 登入使用者ID
Dim wIE_CUSTNAME As String     ' 客戶名稱
```

### 9.2 常數定義

```vb
IEPASF_DAYHOURS = 8            ' 每日時數（預設8小時）
```

---

## 十、遷移注意事項

### 10.1 資料表對應

| VB6 欄位 | .NET Entity 欄位 | 說明 |
|---------|-----------------|------|
| PA_YY | Year | 年度 |
| PA_NO | EmployeeNo | 員工編號 |
| PA_DATES | StartDate | 開始日期 |
| PA_TIMES | StartTime | 開始時間 |
| PA_TYPE | LeaveType | 假別代碼 |
| PA_DAY | Days | 請假天數 |
| PA_HOUR | Hours | 請假時數 |
| PA_DD | DailyHours | 每日時數 |
| PA_ALLHOUR | AllHours | 總時數 |
| PA_LDAY | AvailableLeaveDays | 可請假時數 |
| PA_SURE | ConfirmStatus | 確認狀態 |
| IE_CANCEL | CancelFlag | 取消標記 |

### 10.2 功能對應

| VB6 功能 | .NET 對應 |
|---------|----------|
| cntPA02H | AttendanceHeaderDto |
| cntPA02D1 | AttendanceDetailDto |
| IEFuncBar1 | Toolbar 按鈕群組 |
| tabPA02 | MudTabs 標籤頁 |
| lstPA02D1 | 年度統計顯示區域 |

### 10.3 邏輯對應

1. **剩餘時數計算**：需要在 Repository 層實作，參考 `PA02A.cls` 的 `getdays` 方法
2. **權限控制**：需要在 Service 層實作，參考 `xIEPA_PAST` 的邏輯
3. **資料鎖定**：可以使用 Entity Framework 的並發控制機制
4. **欄位驗證**：使用 FluentValidation 實作，參考各欄位的 `CheckOut` 事件

---

## 十一、參考資料

### 11.1 相關檔案

- `PA02A.cls`：後端業務邏輯類別
- `PA_CHKs.cls`：假別檢查類別
- `iepa02h`：考勤主檔資料表
- `iepa02d1`：考勤明細檔資料表
- `iepa03d1`：考勤統計檔資料表
- `iepabhh`：人事異動年度檔資料表
- `iepaa5d1`：年度設定檔資料表

### 11.2 相關文檔

- `IEPA02_UI_SQL欄位對應文檔.md`：UI 與 SQL 欄位對應說明

---

## 十二、附錄

### 12.1 程式碼結構圖

```
PA02A (Form)
├── IEFuncBar1 (工具列)
├── cntPA02H (主檔容器)
│   ├── txhPA_YY (年度)
│   ├── txhPA_NO (員工編號)
│   ├── txhR_PA_RESTA (剩餘特休)
│   └── txhR_PA_RESTJ (剩餘補休)
├── cntPA02D1 (明細容器)
│   ├── tx1PA_DATES (開始日期)
│   ├── tx1PA_TIMES (開始時間)
│   ├── tx1PA_TYPE (假別)
│   ├── tx1PA_DAY (天數)
│   ├── tx1PA_HOUR (時數)
│   ├── tx1PA_DD (每日時數)
│   ├── tx1PA_LDAY (可請假時數)
│   ├── tx1PA_DESC (事由)
│   └── tx1IE_CUSER (確認人員)
├── tabPA02 (標籤頁)
├── lstPA02D1 (年度統計清單)
└── lblremk (備註標籤)
```

### 12.2 事件流程圖

```
Form_Load
  └──> 載入系統參數
  └──> 設定權限控制
  └──> 載入最後一筆主檔

cntPA02H_LoadBlock
  └──> 呼叫 App Server GetData
  └──> 載入主檔資料
  └──> 載入明細資料
  └──> 載入年度統計

IEFuncBar1_Click
  ├──> HeadInsert -> cntPA02H.PreInsert
  ├──> HeadUpdate -> cntPA02H.PreUpdate
  ├──> HeadDelete -> App Server Delete
  ├──> BodyInsert -> cntPA02D1.PreInsert
  ├──> BodyUpdate -> cntPA02D1.PreUpdate
  ├──> BodyDelete -> App Server DeleteD1
  └──> Sure -> App Server Sure

cntPA02D1_SaveRow
  └──> 呼叫 App Server UpdateD1
  └──> 更新 UID、PA_USER、PA_WKLIST
  └──> 重新載入主檔（更新剩餘時數）
  └──> 重新載入年度統計
```

---

**文檔版本**：1.0  
**建立日期**：2024/12/29  
**最後更新**：2024/12/29

