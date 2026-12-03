# 2026-11-17 登入安全修補：改用 Supabase Auth＋RLS

一句話：密碼不再放在 `users` 表、也不再整表送到瀏覽器；登入改由 Supabase Auth 驗證，所有資料表依登入者角色由資料庫（RLS）把關。

## 原本的問題

- 前端用公開的 anon key `select * from users`，整張表（含明碼 `password`）都進了瀏覽器，帳密比對在前端做。
- 任何人拿 anon key 直接打 REST 就能讀、改、刪所有資料表（帳號、發票、廠商銀行帳號、對帳）。
- 沒設密碼的帳號可以直接登入。

## 改了什麼

| 項目 | 改動 |
|---|---|
| 登入 | Email＋密碼，用 Supabase Auth（`signInWithPassword`）。登入頁有「忘記密碼？寄重設信」。 |
| users 表 | 新增 `auth_id uuid`（關聯 `auth.users`），`password` 欄位任何登入者都讀不到，搬完帳號後整欄刪掉。 |
| 未登入 | 對 users / projects / vendors / reconcile_* 直接打 REST → **401**。 |
| RLS | 見下表，對齊前端原本各角色看得到的範圍。停用帳號一律什麼都讀不到。 |
| 帳號管理 | 新增／改 Email／改角色／停用／設定臨時密碼／寄重設信 都走 Edge Function `admin-users`，只有 admin 能呼叫；service role key 只在 Supabase 端。停用會同時封鎖 Auth 帳號。 |
| 變更自己的密碼 | 右上角「🔑 密碼」改用 `supabase.auth.updateUser`。 |

### 各角色資料權限（RLS）

| 表 | admin | finance | manager | clerk | applicant |
|---|---|---|---|---|---|
| users 讀 | 全部 | 全部 | 自己 | 自己 | 自己 |
| users 寫 | 只能透過 Edge Function | ✗ | ✗ | ✗ | ✗ |
| projects 讀／改 | 全部 | 全部 | 同公司＋自己的 | 申請中／已開立＋自己的 | 自己的 |
| projects 新增 | 可代填 | 可代填 | 只能用自己名字 | 只能用自己名字 | 只能用自己名字 |
| projects 刪 | 全部 | 全部 | 同公司 | ✗ | ✗ |
| vendors | 讀寫刪 | 讀寫刪 | 讀寫 | 讀寫 | 讀寫 |
| 銀行對帳 | 全部 | 全部 | ✗ | ✗ | ✗ |

> 「改」沿用原本前端的行為：看得到的申請都能按「標記已開立／已付款」。如果要收緊（例如申請者不能自己標已付款），再跟我說要怎麼分。
>
> ⬇️ 2026-11-27 已收緊，見下一節。

### 2026-11-27 收緊：欄位分級＋異動紀錄（`supabase/migrations/20261127000000_tighten_project_permissions.sql`）

上表的「讀」範圍不變，「改」改成由資料庫 trigger 依欄位把關：

| 動作 | admin | finance | manager | clerk | applicant |
|---|---|---|---|---|---|
| 改申請內容（買方、統編、金額、品項、日期、委刊單、付款方式、廠商） | 任何狀態 | 任何狀態 | 同公司、限申請中 | 自己的、限申請中 | 自己的、限申請中 |
| 標記已開立＋填發票號碼 | ✓ | ✓ | ✗ | ✓（看得到的） | ✗ |
| 標記已付款、填收款／手續費／佣金／費用單號／傳票 | ✓ | ✓ | ✗ | ✗ | ✗ |
| 改申請人、公司 | ✓ | ✓ | ✗ | ✗ | ✗ |
| 新增時直接帶已開立／已付款 | ✓ | ✓ | ✗ | ✗ | ✗ |
| 廠商銀行資料：補填空白 | ✓ | ✓ | ✓ | ✓ | ✓ |
| 廠商銀行資料：改已有的值 | ✓ | ✓ | ✗ | ✗ | ✗ |
| 讀 audit_log | ✓ | ✓ | ✗ | ✗ | ✗ |

- 「自己的」改用 `projects.applicant_id`（對到 `users.id`）判斷；舊資料依姓名回填，同名或找不到的保持空白，那幾筆照舊用姓名判斷。
- `audit_log`：projects、vendors、users 每次新增／修改／刪除都記錄（UPDATE 只記有變的欄位）。actor 空白＝SQL Editor 或 Edge Function。
- SQL Editor（postgres 身分）不受 trigger 限制，方便手動修資料。
- 本機測試：`scripts/test-rls-local.mjs` 69 項（新增 24 項）。

### 2026-11-30 合約用印第 1 期：只新增表（`supabase/migrations/20261130000000_contract_phase1.sql`）

| 表 | 讀 | 寫 |
|---|---|---|
| companies、departments、seals | 登入者 | admin 改指定欄位（全名、統編／名稱、分頁、啟用／尺寸、啟用），不能新增刪除 |
| user_departments、user_duties、duty_delegates | admin 全部；其他人只看跟自己有關的 | admin |

- `has_duty(職務, 部門, 印章)`：含當天有效代理，一定回 true／false；本人或代理人停用就失效。
- 六張表的異動都寫 `audit_log`。印章原圖不在資料庫。
- 執行前先在正式 SQL Editor 查（只讀），結果要是 `bigint`、`boolean`、3、f：
  ```sql
  select (select data_type from information_schema.columns where table_schema='public' and table_name='users' and column_name='id') as id_type,
         (select data_type from information_schema.columns where table_schema='public' and table_name='users' and column_name='active') as active_type,
         (select count(*) from pg_proc where pronamespace='public'::regnamespace and proname in ('app_role','app_user_id','audit_trigger')) as funcs,
         exists(select 1 from pg_tables where schemaname='public' and tablename in ('companies','departments','seals','user_departments','user_duties','duty_delegates')) as name_clash;
  ```
- 本機測試：`scripts/test-contract-local.mjs` 77 項，跑之前先 `supabase db reset --local`。

### 合約用印第 2A 期：申請與簽核（`supabase/migrations/20261201000000_contract_phase2a.sql`，2026-11-30 已執行）

- 只新增 `contracts`、`contract_steps`；登入者只能讀，所有異動走 `contract_*` 函式，且要帶版號 `rev`。
- 讀：草稿只有申請人；送出後＝申請人、輪到的簽核人、簽過的人、管理部、admin；保管人從待用印開始看得到。
- admin 沒有被指定職務就不能簽。編號只有 service_role 能寫，沒有編號不能用印。
- 合約檔本體不進資料庫，只記檔名與 SHA-256。
- 本機測試：`scripts/test-contract2-local.mjs` 151 項。

### 合約用印第 2B 期：合約檔與框位（`supabase/migrations/20261202000000_contract_phase2b.sql`，正式環境還沒執行）

- 檔案本體放 mini 的檔案服務，資料庫只登記雜湊、上傳者、每頁尺寸（`contract_files`）。
- mini 用機器人帳號（`contract_bots`），只能登記檔案與取號（取號內容見下一節），不能直接查任何資料表；不放 service_role 金鑰。
- 看檔：`contract_file_sha` 由登入者自己的憑證判斷，而且檔案要是申請人本人上傳的。
- 送出時檢查：檔案已上傳、框位格式與範圍、每顆章至少一個位置。**執行後到檔案服務接上之前，合約不能送出。**
- 前端網址由 `VITE_CONTRACT_FILES_URL` 設定，沒設就不能上傳。
- 本機測試：`scripts/test-contract3-local.mjs` 59 項。

### 合約用印第 2B 期：登記表取號與回填（`supabase/migrations/20261203000000_contract_phase2b_register.sql`，正式環境還沒執行）

- 機器人不能自己編號：號碼由 `contract_bot_reserve` 在資料庫產生並保留，登記表寫入確認後 `contract_bot_synced` 才正式給號。
- `contract_bot_jobs` 會把待登記合約的名稱、對象、期間、摘要、申請人、進度給機器人（登記表要寫的內容），看不到合約檔與簽核意見。
- 保留表登入者讀不到；同步失敗原因（`contract_register_errors`）看得到那份合約的人才讀得到。
- 本機測試：`scripts/test-contract4-local.mjs` 69 項。

## 正式環境上線步驟（每一步都要你確認後再做）

**事前**
1. Supabase Dashboard → Authentication → URL Configuration
   - Site URL：`https://mamibuy.github.io/mamibuy/`
   - Redirect URLs 加上：`https://mamibuy.github.io/mamibuy/`
2. 決定帳號搬移方式（見下節），若選「寄邀請信」且人數超過 3、4 人，先到 Authentication → SMTP Settings 設定自訂寄信（內建寄信每小時只有個位數額度）。
3. 在 SQL Editor 先跑檢查（只看 email 是否重複／缺漏，不會讀到密碼）：
   ```sql
   select lower(email), count(*) from users where coalesce(email,'') <> '' group by 1 having count(*) > 1;
   select id, name from users where coalesce(email,'') = '';
   select tablename, rowsecurity from pg_tables where schemaname = 'public';
   ```
   重複的 email 要先處理掉；最後一個查詢若有本文件沒提到的表，也要一起決定權限。

**上線（約 10 分鐘，期間系統無法使用，建議下班後做）**
1. 部署 Edge Function：
   ```bash
   supabase login
   supabase link --project-ref kyzyozfdjqlhpcxtzzfp
   supabase functions deploy admin-users
   ```
2. SQL Editor 貼上執行 `supabase/migrations/20261117000000_auth_and_rls.sql`
   （**不要**跑 `20260101000000_baseline_local_only.sql`，那是本機測試用的推測結構）
3. 在自己電腦跑帳號搬移（service role key 到 Project Settings → API 複製，只放在指令的環境變數，不要存檔、不要貼給任何人）：
   ```bash
   SUPABASE_URL=https://kyzyozfdjqlhpcxtzzfp.supabase.co SUPABASE_SERVICE_ROLE_KEY=<貼上> node scripts/migrate-users.mjs --dry-run
   ```
   看過清單沒問題，再改成 `--keep-password` 或 `--invite` 正式執行。
4. 合併到 main → GitHub Actions 自動部署到 GitHub Pages。
5. 用 admin 登入，到帳號管理處理「尚未建立」的帳號（補 Email → 🔑 密碼 → 寄邀請信或設定臨時密碼）。
6. 確認大家都能登入後，SQL Editor 執行 `supabase/manual/20261117000001_drop_password.sql` 把明碼欄位刪掉。
   > ✅ 2026-11-18 已在正式環境執行完成：帳號改用 SQL 搬移（`supabase/manual/20261117000002_migrate_users_sql.sql`，取代需要 service role key 的 `scripts/migrate-users.mjs`），10 個帳號全數連結 Supabase Auth，`users.password` 欄位已刪除。
7. 驗證：瀏覽器無痕視窗打 `https://kyzyozfdjqlhpcxtzzfp.supabase.co/rest/v1/users?select=*&apikey=<anon key>` 應回 401。

## 帳號搬移方式（擇一）

> ✅ 2026-11-17 決定：採用 `--keep-password` 沿用舊密碼。上線後請大家登入、右上角「🔑 密碼」自己改一次。

| 方式 | 使用者感受 | 注意 |
|---|---|---|
| `--keep-password` 沿用舊密碼（建議） | 改成用 Email 登入，密碼不變，不用收信 | 舊密碼由腳本在伺服器端直接交給 Supabase Auth 雜湊保存，不會印出；沒密碼或密碼少於 6 字元的人會列在「需要寄邀請信」清單 |
| `--invite` 全部寄邀請信 | 每人收到信、點連結自己設新密碼 | 需要自訂 SMTP；舊密碼直接作廢（建議：舊密碼曾外洩給所有能開 DevTools 的人，這樣最乾淨） |

> 考量：舊密碼過去對所有登入者（甚至未登入者）都是可讀的，嚴格來說應視為已外洩。沿用舊密碼比較順，但安全上建議至少請大家登入後自己改一次密碼，或直接用 `--invite`。

## 本機測試

```bash
colima start                     # 或 Docker Desktop
supabase start -x studio,imgproxy,logflare,vector,supavisor,realtime,storage-api,postgres-meta
supabase db reset                # 套用 migrations＋seed.sql（假帳號、假資料）
SUPABASE_URL=http://127.0.0.1:54321 SUPABASE_SERVICE_ROLE_KEY=<supabase status 的 SERVICE_ROLE_KEY> node scripts/migrate-users.mjs --keep-password
LOCAL_ANON_KEY=<supabase status 的 ANON_KEY> node scripts/test-rls-local.mjs   # 45 項權限測試
npm run dev                      # 需要 .env.local 指到本機（VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY）
```
本機寄出的信在 Mailpit：http://127.0.0.1:54324

## 給勞報系統（mamibuy-sign）串接用

前端登入後拿到的 `session.access_token` 是 Supabase 簽發的 JWT。後端要信任它：
1. 驗簽：用 Supabase 專案的 JWT secret（HS256）或 JWKS `https://kyzyozfdjqlhpcxtzzfp.supabase.co/auth/v1/.well-known/jwks.json`（若專案已啟用非對稱金鑰），或最簡單直接呼叫 `GET /auth/v1/user`（帶該 token＋anon key）由 Supabase 驗證。
2. 取 `sub`（= `auth.users.id`），查 `public.users where auth_id = sub and active` 拿到 name / role / company。
3. 不要信任前端自己傳的角色。
