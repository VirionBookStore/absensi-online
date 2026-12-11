# Absensi Online — Feature branch rollout notes

Branch: `feature/absensi-enhancements`

## Included in this branch

- Server-side login session token (6-hour cache) required for authenticated API actions.
- Owner-only per-employee `Foto_Wajib` setting.
- Camera/photo input in attendance flow; image is resized to max 1200 px and JPEG-compressed in the browser.
- Photo upload to a private Google Drive folder hierarchy: `Absensi Online / year / month / employee / Foto Masuk|Foto Pulang`.
- Attendance rows store Drive file IDs, not public sharing URLs.
- Owner-only photo retrieval through the authenticated backend.
- Owner-managed checkout message, shown only after a valid `PULANG` attendance.
- Attendance notes for Owner/Admin; Admin note edits are restricted to their branch.
- Owner status override to `ALFA` with mandatory reason, original status preservation, actor/time fields, and `Audit_Absensi` append-only history.
- Employees can see the reason displayed as a system-style explanation, while the internal audit records the actual Owner account.
- Employee passwords are no longer returned by `getKaryawanAll`; blank password on edit means keep the current password.

## GAS project files

Both files must be added to the same Google Apps Script project:

1. `gas/Code.gs`
2. `gas/AttendanceEnhancements.gs`

The app frontend in `index.html` calls the GAS Web App URL already configured in that file.

## Spreadsheet columns created on demand

- `Karyawan`: column `Foto_Wajib`.
- `Absensi`: `Catatan`, `Drive_File_ID`, `Alasan_Status`, `Status_Asli`, `Diubah_Oleh`, `Waktu_Diubah`.
- `Pengaturan`: key `CHECKOUT_MESSAGE`.
- `Audit_Absensi`: created when an Owner changes a status.

Existing attendance rows are not deleted or rewritten during schema setup.

## Before production deployment

1. Back up the production spreadsheet and Apps Script project.
2. Add both GAS files to a test/staging Apps Script project first.
3. Deploy the GAS Web App as the account that owns the private Drive photo folders; authorize Drive and Spreadsheet scopes.
4. Confirm the Web App URL in `index.html` points to the staging deployment for testing.
5. Test login/session expiry, each role, GPS rejection, required/optional photos, Drive upload/view permissions, checkout message, notes, and ALFA audit history.
6. Confirm employee accounts cannot retrieve photos or call Owner-only actions.
7. Only after staging passes, merge the branch and update the production GAS deployment.

## Important limitations to verify in staging

- This repository stores the GAS source as a mirror. GitHub commits do not automatically update the deployed Apps Script project.
- Google Apps Script cache sessions may expire earlier than the nominal 6-hour TTL; users must log in again if that happens.
- Photo upload requires Drive authorization and sufficient Apps Script execution quota.
- Existing password values remain in the spreadsheet as-is; this branch stops exposing them in the employee-list API but does not migrate the stored password format.
- Do not enable public Drive sharing for the photo folder. The Owner photo viewer streams the image only after backend role validation.
