# IEPA02 SQL 語法清單

## 資料表索引

### A. 人事基本資料相關
- iepa00h - 人事基本資料主檔
- iepa00d2 - 人事附加資料
- iepa00d7 - 人事期間設定檔

### B. 考勤資料相關
- iepa02h - 考勤年度主檔
  - **主鍵**: `uid` (IDENTITY)
  - **唯一索引**: `pa_yy` + `pa_no` (Clustered)
  - **主要欄位**: `pa_yy` (年度), `pa_no` (員工編號)
  - **參考**: [UI-SQL 欄位對應文檔](./IEPA02_UI_SQL欄位對應文檔.md#2-主檔-iepa02h-ui-sql-對應)
- iepa02d1 - 考勤明細檔
  - **主鍵**: `uid` (IDENTITY)
  - **叢集索引**: `pa_no` + `pa_dates` + `pa_times`
  - **主要欄位**: `pa_dates` (開始日期), `pa_times` (開始時間), `pa_type` (假別), `pa_day` (天數), `pa_hour` (時數)
  - **外鍵**: `pa_no` → `iepa00h.pa_no`, `pa_type` → `iepasfh.pa_typ`
  - **參考**: [UI-SQL 欄位對應文檔](./IEPA02_UI_SQL欄位對應文檔.md#3-明細檔-iepa02d1-ui-sql-對應)
- iepa03d1 - 考勤統計檔
- iepa04d1 - 考勤時間記錄檔
- iepa04d3 - 考勤期間設定檔

### C. 班別設定相關
- iepasfh - 假別設定檔
  - **主鍵**: `uid` (IDENTITY)
  - **唯一索引**: `pa_typ` (Clustered)
  - **主要欄位**: `pa_typ` (假別代碼), `pa_name` (假別名稱), `pa_day` (每日時數), `pa_unit1` (請假單位)
  - **參考**: [UI-SQL 欄位對應文檔](./IEPA02_UI_SQL欄位對應文檔.md#42-iepasfh-假別設定檔)
- iepasah - 班別時段設定檔
- iepasbh - 班別薪資設定檔
- iepasch - 班別特殊設定檔
- iepasdh - 班別日期設定檔

### D. 人事異動相關
- iepabgh - 人事異動歷史檔
- iepabhh - 人事異動年度檔

### E. 系統設定相關
- iepameh - 權限設定檔
  - **主鍵**: `uid` (IDENTITY)
  - **唯一索引**: `pa_no` + `pa_type` (Clustered)
  - **主要欄位**: `wa_nol` (員工編號下限), `wa_noh` (員工編號上限), `dp_nol` (部門下限), `dp_noh` (部門上限), `pa_kind` (成本中心類別)
  - **參考**: [UI-SQL 欄位對應文檔](./IEPA02_UI_SQL欄位對應文檔.md#43-iepameh-權限設定檔)
- iepaseh - 系統參數檔
- iepaszh - 系統設定檔

---

## SQL 語法清單

### 1. 人事基本資料查詢

#### 1.1 查詢單一員工基本資料
```sql
select * from iepa00h (nolock) where pa_no='員工編號'
```

#### 1.2 查詢員工基本資料 (含權限控制)
```sql
select * from iepa00h (nolock) 
where [權限條件] 
  and ((pa_oudat = '' or pa_oudat >= '開始日期') 
    and pa_indat <='結束日期')
```

#### 1.3 查詢員工附加資料
```sql
select * from iepa00d2 (nolock) where pa_no='員工編號'
```

#### 1.4 查詢員工期間設定
```sql
select * from iepa00d7 (nolock) 
where pa_no='員工編號' 
  and pa_dates<='日期'
```

#### 1.5 查詢員工期間設定 (含日期範圍)
```sql
select * from iepa00d7 (nolock) 
where pa_no='員工編號' 
  and pa_dates<='日期' 
  and (pa_datee='' and pa_datee1 >= '日期' or pa_datee>='日期')
```

---

### 2. 考勤資料查詢

#### 2.1 查詢考勤年度主檔
```sql
select * from iepa02h (nolock) where pa_yy='年度' and pa_no='員工編號'
```

#### 2.2 查詢考勤年度主檔 (含 JOIN)
```sql
select a.* 
from iePA02h a 
left join iepa00h b with (nolock) on a.pa_no=b.pa_no 
where [條件]
```

#### 2.3 查詢考勤明細 (基本)
```sql
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月'
```

#### 2.4 查詢考勤明細 (含確認狀態)
```sql
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_sure='Y'
```

#### 2.5 查詢考勤明細 (未確認)
```sql
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and pa_sure<>'Y'
```

#### 2.6 查詢考勤明細 (年度範圍)
```sql
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and substr(pa_ym,1,4)='年度' 
  and pa_dates<='結束日期' 
  and pa_datee>='開始日期' 
  and pa_sure='Y' 
order by pa_dates,pa_times
```

#### 2.7 查詢考勤明細 (日期範圍)
```sql
select * from iepa02d1 (nolock) 
where pa_no='員工編號' 
  and pa_dates<='日期' 
  and pa_datee>='日期' 
  and pa_sure='Y'
```

#### 2.8 查詢考勤明細 (含班別名稱 JOIN)
```sql
select a.pa_wklist,a.pa_dates,a.pa_times,a.pa_datee,a.pa_timee,
       a.pa_type + b.pa_name,a.pa_day,a.pa_hour 
from iepa02d1 a 
left join iepasfh b on a.pa_type=b.pa_typ 
where a.pa_no='員工編號' 
  and a.pa_sure<>'Y'
```

#### 2.9 查詢考勤統計
```sql
select * from iepa03d1 (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_sure='Y'
```

#### 2.10 查詢考勤時間記錄
```sql
select * from iepa04d1 (nolock) 
where pa_no='員工編號' 
  and pa_date+pa_time>='開始時間' 
  and pa_date+pa_time<='結束時間' 
order by pa_date,pa_time
```

#### 2.11 查詢考勤期間設定
```sql
select * from iepa04d3 (nolock) 
where pa_no='員工編號' 
  and (pa_dates<='日期' and pa_datee>='日期') 
  or ('日期' >=pa_dates and pa_datee=space(10))
```

---

### 3. 班別設定查詢

#### 3.1 查詢班別設定 (全部)
```sql
select * from iepasfh (nolock) order by pa_typ
```

#### 3.2 查詢班別設定 (單一)
```sql
select pa_typ,pa_name from iepasfh (nolock) 
where pa_typ='班別代碼'
```

#### 3.3 查詢班別時段設定
```sql
select * from iepasah (nolock) 
where pa_sana = '時段代碼'
```

#### 3.4 查詢班別時段設定 (排除特定時段)
```sql
select * from iepasah (nolock) 
where pa_sana <> '時段代碼' 
order by pa_order
```

#### 3.5 查詢班別時段設定 (計數)
```sql
select count(*) from iepasah (nolock) 
where pa_sana <> '時段代碼'
```

#### 3.6 查詢班別薪資設定
```sql
select * from iepasbh (nolock) 
where pa_peno='薪資代碼'
```

#### 3.7 查詢班別特殊設定
```sql
select * from iePASCH (nolock) 
where pa_peno1='特殊代碼'
```

#### 3.8 查詢班別日期設定 (依年月)
```sql
select * from iepasdh (nolock) 
where pa_ym='年月' 
  and pa_no='員工編號'
```

#### 3.9 查詢班別日期設定 (依薪資代碼)
```sql
select * from iepasdh (nolock) 
where pa_peno='薪資代碼' 
  and pa_ym='年月' 
  and pa_no=''
```

---

### 4. 人事異動查詢

#### 4.1 查詢人事異動歷史
```sql
select * from iepabgh (nolock) 
where pa_no='員工編號' 
  and pa_chdat>'日期'
```

#### 4.2 查詢人事異動歷史 (日期範圍)
```sql
select * from iepabgh (nolock) 
where pa_no='員工編號' 
  and pa_chdat>='開始日期' 
  and pa_chdat<='結束日期' 
order by pa_chdat
```

#### 4.3 查詢人事異動年度檔
```sql
select * from iepabhh (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月'
```

---

### 5. 系統設定查詢

#### 5.1 查詢權限設定
```sql
select wa_nol,wa_noh,dp_nol,dp_noh,pa_wlevl,pa_wlevh,pa_kind 
from iepameh (nolock) 
where pa_no='權限編號'
```

#### 5.2 查詢系統參數
```sql
select pa_value from iepaseh (nolock) 
where pa_var='參數名稱'
```

#### 5.3 查詢系統設定
```sql
select pa_value from iepaszh (nolock) 
where pa_var='設定名稱'
```

---

### 6. 其他查詢

#### 6.1 查詢年度結轉資料
```sql
select * from iepabcd1 (nolock) 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_year<>'Y'
```

#### 6.2 查詢自訂報表資料
```sql
select sum(pa_snack) 
from iepacu06d1 
where pa_no='員工編號' 
  and pa_ym='年月' 
  and pa_damno=''
```

#### 6.3 查詢工作流程
```sql
select wf_no,wf_runo,wf_na 
from iewf00h 
where wf_no='流程代碼'
```

---

### 7. INSERT 語法

#### 7.1 插入日誌記錄
```sql
insert into iepa06dc (pa_remk) 
values('記錄內容')
```

#### 7.2 插入異動記錄
```sql
insert into iepabhh (欄位列表) 
values (值列表)
```

---

### 8. UPDATE 語法

#### 8.1 更新考勤確認狀態
```sql
update iepa02d1 
set pa_sure='Y' 
where uid='記錄ID'
```

---

### 9. DELETE 語法

#### 9.1 刪除年度異動檔
```sql
delete from iepabhh 
where pa_no='員工編號' 
  and pa_ym='年月'
```

#### 9.2 刪除計算暫存檔
```sql
delete from iepa06d7 
where pa_ym='年月' 
  and pa_no='員工編號'
```

#### 9.3 刪除明細檔
```sql
delete iepa06d2 
where pa_ym='年月' 
  and pa_no='員工編號'
```

#### 9.4 清空暫存檔
```sql
delete iepa06dc
```

---

## 常用 SQL 模式

### 模式 1: 權限控制查詢
```sql
select * from iepa00h (nolock) 
where wa_no >= '下限' 
  and wa_no <= '上限' 
  and dp_no >= '下限' 
  and dp_no <= '上限' 
  and pa_wlev >= '下限' 
  and pa_wlev <= '上限'
  and [成本中心條件]
```

### 模式 2: 日期範圍查詢
```sql
select * from [表名] (nolock) 
where pa_dates<='結束日期' 
  and pa_datee>='開始日期'
```

### 模式 3: 年度查詢
```sql
select * from [表名] (nolock) 
where substr(pa_ym,1,4)='年度'
```

### 模式 4: JOIN 查詢
```sql
select a.*, b.* 
from [主表] a 
left join [關聯表] b with (nolock) on a.關聯欄位=b.關聯欄位 
where [條件]
```

---

## 注意事項

1. **所有查詢都使用 (nolock) 提示**，需注意資料一致性
2. **日期格式**: 使用字串格式 'YYYY/MM/DD' 或 'YYYYMMDD'
3. **時間格式**: 使用字串格式 'HH:MM' 或 'HHMM'
4. **字串函數**: 程式碼中使用 substr，SQL Server 應使用 SUBSTRING
5. **字串連接**: 使用 + 運算子連接字串
6. **空值處理**: 使用 space(10) 或 '' 表示空值

---

**最後更新**: 2025年

