# IEPA02 專案技術分析報告

## 1. 專案概述

- **專案名稱**: IEPA02
- **開發語言**: Visual Basic 6.0 (VB6)
- **專案類型**: Executable (可執行檔)
- **主要功能**: 人事考勤管理系統 (PA - Personnel Attendance)

## 2. 使用的技術

### 2.1 開發環境與框架
- **VB6**: Visual Basic 6.0
- **IEMIS 框架**: 企業管理資訊系統框架
  - IEMIS Client Services V1.61
  - IEMIS Const Type Library v1.61
  - IEMIS Interface for Client V1.61
  - IEMIS Standard Library V1.70
  - IEMIS Report Client Service V1.65

### 2.2 資料庫技術
- **資料庫**: Microsoft SQL Server (MSSQL)
- **連接方式**: 
  - 使用 IEServer.ServerData 進行資料庫連接
  - 使用 Cursor 物件進行資料操作
  - 支援 Transaction 交易處理

### 2.3 第三方元件
- **Crystal Reports**: Crystal Report Engine 7 Object Library (報表引擎)
- **Microsoft Internet Controls**: 網頁控制項
- **MS Transaction Server**: 交易伺服器支援
- **自訂 OCX 控制項**:
  - jbcontrols.ocx (IECnts2)
  - JBContainer.ocx (IECnts)
  - ReportControls.ocx
  - mscomctl.OCX (Microsoft Common Controls)

### 2.4 架構模式
- **三層架構**: Client-Server 架構
  - **Client 層**: VB6 表單應用程式 (IEPA02)
  - **Application Server 層**: APPA02 (處理業務邏輯)
  - **Database 層**: SQL Server

### 2.5 主要功能模組
- **Workflow 工作流程**: 使用 ChkcWF1 模組處理工作流程
- **權限管理**: 透過 IEPA_PAST 參數控制使用者權限
- **多語言支援**: 支援繁體中文、英文、簡體中文、日文

## 3. MSSQL 資料表清單

### 3.1 主要資料表

#### 人事基本資料表
- **iepa00h**: 人事基本資料主檔
- **iepa00d2**: 人事附加資料
- **iepa00d7**: 人事期間設定檔

#### 考勤資料表
- **iepa02h**: 考勤年度主檔
- **iepa02d1**: 考勤明細檔
- **iepa03d1**: 考勤統計檔
- **iepa04d1**: 考勤時間記錄檔
- **iepa04d3**: 考勤期間設定檔

#### 班別設定表
- **iepasfh**: 班別設定檔
- **iepasah**: 班別時段設定檔
- **iepasbh**: 班別薪資設定檔
- **iepasch**: 班別特殊設定檔
- **iepasdh**: 班別日期設定檔

#### 人事異動表
- **iepabgh**: 人事異動歷史檔
- **iepabhh**: 人事異動年度檔

#### 系統設定表
- **iepameh**: 權限設定檔
- **iepaseh**: 系統參數檔
- **iepaszh**: 系統設定檔
- **iepacu06d1**: 自訂報表資料檔

#### 其他相關表
- **iepa06d7**: 考勤計算暫存檔
- **iepa06dc**: 考勤計算日誌檔
- **iepabcd1**: 年度結轉資料檔
- **iepamkh**: 備註資料檔
- **iewf00h**: 工作流程主檔

## 4. SQL 語法範例

### 4.1 SELECT 查詢語法

#### 基本查詢
```sql
-- 查詢人事基本資料
select * from iepa00h (nolock) where pa_no='員工編號'

-- 查詢考勤明細
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_sure='Y'

-- 查詢班別設定
select pa_typ,pa_name from iepasfh (nolock)
```

#### JOIN 查詢
```sql
-- 考勤明細與班別設定 JOIN
select a.pa_wklist,a.pa_dates,a.pa_times,a.pa_datee,a.pa_timee,
       a.pa_type + b.pa_name,a.pa_day,a.pa_hour 
from iepa02d1 a 
left join iepasfh b on a.pa_type=b.pa_typ 
where a.pa_no='員工編號' 
  and a.pa_sure<>'Y'

-- 考勤主檔與人事基本資料 JOIN
select a.* 
from iePA02h a 
left join iepa00h b with (nolock) on a.pa_no=b.pa_no 
where [條件]
```

#### 條件查詢
```sql
-- 日期範圍查詢
select * from iepa00h (nolock) 
where [權限條件] 
  and ((pa_oudat = '' or pa_oudat >= '開始日期') 
    and pa_indat <='結束日期')

-- 時間範圍查詢
select * from iepa04d1 (nolock) 
where pa_no='員工編號' 
  and pa_date+pa_time>='開始時間' 
  and pa_date+pa_time<='結束時間' 
order by pa_date,pa_time

-- 年度查詢
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and substr(pa_ym,1,4)='年度' 
  and pa_dates<='結束日期' 
  and pa_datee>='開始日期' 
  and pa_sure='Y' 
order by pa_dates,pa_times
```

#### 聚合查詢
```sql
-- 統計查詢
select count(*) from iepasfh (nolock)

-- 年度統計
select sum(pa_snack) 
from iepacu06d1 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_damno=''
```

### 4.2 INSERT 語法

```sql
-- 插入日誌記錄
insert into iepa06dc (pa_remk) 
values('記錄內容')

-- 插入異動記錄
insert into iepabhh (欄位列表) 
values (值列表)
```

### 4.3 UPDATE 語法

```sql
-- 更新考勤確認狀態
update iepa02d1 
set pa_sure='Y' 
where uid='記錄ID'
```

### 4.4 DELETE 語法

```sql
-- 刪除年度異動檔
delete from iepabhh 
where pa_no='員工編號' 
  and pa_ym='年月'

-- 刪除計算暫存檔
delete from iepa06d7 
where pa_ym='年月' 
  and pa_no='員工編號'

-- 刪除明細檔
delete iepa06d2 
where pa_ym='年月' 
  and pa_no='員工編號'
```

### 4.5 特殊 SQL 語法

#### 使用 NOLOCK 提示
```sql
-- 所有查詢都使用 (nolock) 提示以避免鎖定
select * from iepa00h (nolock) where [條件]
```

#### 字串函數
```sql
-- 使用 substr 函數 (SQL Server 使用 SUBSTRING)
select * from iepa02d1 (nolock) 
where substr(pa_ym,1,4)='年度'

-- 日期字串連接
where pa_date+pa_time>='開始時間'
```

## 5. 主要資料表結構說明

### 5.1 iepa00h (人事基本資料主檔)
- **pa_no**: 員工編號 (主鍵)
- **pa_name**: 員工姓名
- **dp_no**: 部門編號
- **pa_indat**: 到職日期
- **pa_oudat**: 離職日期
- **pa_wlev**: 職等
- **pa_cost**: 成本中心
- **pa_nati**: 國籍

### 5.2 iepa02h (考勤年度主檔)
- **pa_yy**: 年度 (主鍵)
- **pa_no**: 員工編號 (主鍵)
- **r_pa_resta**: 剩餘特休天數
- **r_pa_restj**: 剩餘特休時數

### 5.3 iepa02d1 (考勤明細檔)
- **uid**: 唯一識別碼 (主鍵)
- **pa_no**: 員工編號
- **pa_ym**: 年月
- **pa_wklist**: 工作單號
- **pa_dates**: 開始日期
- **pa_times**: 開始時間
- **pa_datee**: 結束日期
- **pa_timee**: 結束時間
- **pa_type**: 假別代碼
- **pa_day**: 天數
- **pa_hour**: 時數
- **pa_sure**: 確認狀態 (Y/N)
- **pa_desc**: 說明
- **pa_lday**: 可請假天數

### 5.4 iepasfh (班別設定檔)
- **pa_typ**: 班別代碼 (主鍵)
- **pa_name**: 班別名稱
- **pa_shif**: 班別時段

### 5.5 iepameh (權限設定檔)
- **pa_no**: 權限編號 (主鍵)
- **wa_nol**: 員工編號下限
- **wa_noh**: 員工編號上限
- **dp_nol**: 部門編號下限
- **dp_noh**: 部門編號上限
- **pa_wlevl**: 職等下限
- **pa_wlevh**: 職等上限
- **pa_kind**: 成本中心類別 (1=直接, 2=間接, 3=全部)

## 6. 主要功能流程

### 6.1 考勤資料維護流程
1. 查詢員工基本資料 (iepa00h)
2. 建立考勤年度主檔 (iepa02h)
3. 新增考勤明細 (iepa02d1)
4. 確認考勤資料 (pa_sure='Y')
5. 計算考勤統計 (iepa03d1)

### 6.2 權限控制流程
1. 讀取使用者權限參數 (IEPA_PAST)
2. 查詢權限設定檔 (iepameh)
3. 動態產生 SQL WHERE 條件
4. 限制資料查詢範圍

### 6.3 工作流程處理
1. 建立工作流程 (CreateWF)
2. 查詢工作流程狀態 (WFQuery)
3. 發送工作流程通知 (SendMail)
4. 確認工作流程 (WFQueryRun)

## 7. 相關檔案清單

### 7.1 表單檔案 (.frm)
- PA02a.frm - 主表單
- PA02B.frm - 批次處理表單
- PA02C.frm - 查詢表單
- PA02_S.frm - 確認表單
- PA02_E.frm - 編輯表單
- PA02_P.frm - 列印表單
- PA02BG.frm - 補班處理表單
- PA03A_PA04.frm - 統計表單
- PAA7A.frm - 特休處理表單
- PA_SELECT_WANO.frm - 員工選擇表單

### 7.2 模組檔案 (.bas)
- Iechkc.bas - 通用檢查函數模組
- ChkcWF1.bas - 工作流程模組
- mdlChkcPA1.bas - PA 專用檢查模組

### 7.3 類別檔案 (.cls)
- PA_CHKC.cls - PA 檢查類別

## 8. 重要技術特點

### 8.1 資料庫連接
- 使用 IEServer.ServerData 物件進行資料庫操作
- 支援 Cursor 資料集操作
- 使用 SQLSplit 物件處理複雜 SQL

### 8.2 錯誤處理
- 統一的錯誤處理機制 (IEc.ErrorHandle)
- 所有函數都有錯誤處理區塊

### 8.3 資料驗證
- 使用 Chk 模組進行各種資料驗證
- 支援身份證字號驗證 (CHK_ID)
- 支援日期時間驗證

### 8.4 多語言支援
- 使用 IEMsgText 函數進行多語言訊息處理
- 支援動態語言切換

## 9. 注意事項

1. **SQL 語法**: 程式碼中使用了一些非標準 SQL 函數 (如 substr)，在實際執行時可能需要轉換為 SQL Server 標準語法
2. **NOLOCK 提示**: 所有查詢都使用 (nolock) 提示，需注意資料一致性
3. **日期格式**: 使用字串格式處理日期，需注意格式轉換
4. **權限控制**: 透過動態 SQL 條件進行權限控制，需注意 SQL Injection 風險
5. **交易處理**: 部分操作需要交易處理，需確保資料完整性

## 10. 後續維護建議

1. **SQL 語法標準化**: 將非標準 SQL 函數轉換為 SQL Server 標準語法
2. **參數化查詢**: 使用參數化查詢避免 SQL Injection
3. **錯誤處理**: 加強錯誤處理和日誌記錄
4. **效能優化**: 對常用查詢建立索引
5. **文件化**: 補充資料表結構文件

---

**報告產生日期**: 2025年
**分析範圍**: IEPA02.vbp 及其相關檔案

