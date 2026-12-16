# POSM Acceptance v1.4 – Admin filters + Vercel hosting

## What's included
- Admin report is compact by default: KPI for all system, then cascading filters **OM → DM → Store**.
- The store list is hidden inside a collapsible section and only appears after a DM is selected. Selecting one store shows its detail only.
- Existing campaign controls, Excel export, HTML dashboard export, DM dashboard and photo gallery are retained.
- Vercel serves the static mobile-first HTML interface. Google Apps Script remains the API/backend; Google Sheets remains the database and Google Drive remains the photo store.
- `api/posm.js` is a same-origin Vercel serverless proxy. The browser does not call Apps Script directly, avoiding browser CORS problems.

## Part A – Update the existing Google Apps Script backend
1. Back up the current spreadsheet and Apps Script project.
2. Open the existing Apps Script project attached to the POSM spreadsheet.
3. Replace the full contents of `Code.gs` with `apps-script/Code.gs` from this package.
4. Keep the existing spreadsheet and its `Mapping` sheet. Do not run `initializeSystem()` again if the system is already initialized.
5. Click **Deploy → Manage deployments → Edit**.
6. Choose **New version** and deploy as a Web App:
   - Execute as: **Me**
   - Who has access: **Anyone**
7. Copy the Web App URL ending in `/exec`. This URL is the API endpoint used by Vercel.

The API bridge only exposes an explicit allowlist of application methods. Login/session checks remain in the existing backend methods. The Web App must be reachable by the Vercel serverless proxy, so the deployment access is set to Anyone; the app itself still requires the Admin/DM login for management functions.

## Part B – Deploy the frontend to Vercel
1. Upload this entire project folder to a new GitHub repository, or import the folder using Vercel CLI.
2. In Vercel, create a new project and import that repository.
3. Keep the project root at the folder containing `index.html`, `api/`, and `vercel.json`.
4. In **Project → Settings → Environment Variables**, add:
   - Name: `APPS_SCRIPT_URL`
   - Value: the Apps Script Web App URL ending in `/exec`
   - Environment: Production (also add Preview if you use preview deployments)
5. Deploy (or redeploy after adding the variable).
6. Open the Vercel URL. Test Admin login, DM login, photo upload/view, Excel export and HTML export.

## Important notes
- Do not put the Apps Script URL into the HTML source. It is stored as a Vercel server-side environment variable.
- Do not delete the existing Google Sheets, Drive folders, or Mapping data.
- This package does not deploy to your Vercel account automatically; you must connect your own GitHub/Vercel account and set the environment variable.
- If the API returns an HTML page instead of JSON, re-check the Apps Script deployment URL and access settings. Use the `/exec` URL, not `/dev`.
- The Apps Script backend continues to execute as the Google account that owns the deployment, so its existing Sheet/Drive permissions remain in place.

## Files
- `index.html`: Vercel static frontend.
- `api/posm.js`: Vercel serverless proxy to Apps Script.
- `vercel.json`: Vercel function configuration.
- `apps-script/Code.gs`: Apps Script backend, including the JSON API bridge.
- `apps-script/Index.html`: same interface for optional Apps Script Web App hosting/fallback.
- `Mapping.csv`: reference copy only; existing live Mapping sheet remains authoritative.


## v1.4.1 – Nhãn kết quả và ảnh bắt buộc theo trạng thái
- Hiển thị Pass thành Đạt và Fail thành Không áp dụng trong giao diện.
- Chọn Không áp dụng không cần tải ảnh; chọn Đạt vẫn bắt buộc có ảnh.
- Backend kiểm tra điều kiện tương ứng để không thể bỏ qua yêu cầu ảnh bằng cách gọi API trực tiếp.
- Hạng mục Không áp dụng không bị tính là ảnh còn thiếu; lịch sử hiển thị rõ khi không yêu cầu ảnh.
- Giá trị lưu trong Sheets vẫn giữ Pass/Fail để tương thích dữ liệu và báo cáo cũ; giao diện và file xuất hiển thị nhãn tiếng Việt.
