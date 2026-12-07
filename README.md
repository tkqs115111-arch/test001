# 辦公室一起訂

飲料訂餐頁面使用 Supabase Auth 和 Postgres。一般用戶輸入姓名後以匿名帳戶登入；管理者使用 Email／密碼登入。一般用戶可查看團體杯數與總金額；只有管理者可查看每位訂購人的飲料明細及清除訂單。

## 設定 Supabase

1. 在 [Supabase](https://supabase.com/) 建立專案。
2. 開啟 **SQL Editor**，執行 [`supabase_setup.sql`](supabase_setup.sql)。這會建立 `profiles`、`orders`、RLS 權限與只回傳杯數／金額的統計函式。
3. 到 **Authentication → Sign In / Providers** 啟用 **Anonymous sign-ins**。
4. 到 **Authentication → Users** 建立管理者 Email／密碼帳戶，接著在 SQL Editor 指派管理者角色。將 Email 和顯示名稱換成實際資料：

   ```sql
   insert into public.profiles (id, display_name, role)
   select id, '管理者姓名', 'manager'
   from auth.users
   where email = 'manager@example.com'
   on conflict (id) do update
   set display_name = excluded.display_name, role = 'manager';
   ```

5. 到 **Project Settings → API Keys** 複製 Project URL 和 publishable key（舊專案可用 anon key），填入 `index.html` 的 `SUPABASE_URL`、`SUPABASE_ANON_KEY`。前端只放公開 key，**不要放 service_role 或 secret key**。

## 發佈網站

將檔案推送到 GitHub 後，在 repository **Settings → Pages** 選擇 `main` branch 和 `/ (root)` 作為發佈來源。程式推送到 GitHub Pages 後，其他人可從網站網址開啟訂餐頁。

## 權限與登入說明

- 一般用戶只輸入姓名。Supabase 會建立匿名使用者；姓名只是顯示名稱，不能驗證真實身分。若登出或清除瀏覽器資料，匿名帳戶就無法找回。
- 管理者帳戶使用 Email／密碼，並由 `profiles.role = 'manager'` 授權。只在登入 UI 顯示管理者按鈕不會授予權限，資料庫 RLS 才是權限判斷依據。
- 一般用戶只能讀取團體統計與自己的資料列，管理者才能讀取所有訂單姓名和明細。統計函式不回傳個人資料。
- 若網站網址公開，任何取得網址的人都能以任意姓名建立一般用戶帳戶並下單。要限制公司內部人員，需改用公司帳號登入或另加網站存取閘門。
