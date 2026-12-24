# OneDrive to Google Drive

Copy current files from your signed-in OneDrive to Google Drive on Windows. The script reads Microsoft Graph, stages one file locally, and uploads with rclone. It compares Google Drive's MD5 to the staged file and checks byte count and both timestamps (5 ms tolerance) before recording success. It never deletes source files.

> Experimental. Test on a small sample and keep your originals. This is a snapshot copy. It does not mirror subsequent changes, permissions, sharing links, versions, recycle-bin items or OneNote packages. Remote items are skipped. Empty folders are optional.

## Why I built it

I started this project to keep my coursework, presentations and class videos before I lost access to my university OneDrive. I wanted to open a document years later and still see when I had worked on it. A copy that gave everything the same migration date would erase part of that history.

My first inventory found **1,813 files across 398 folders, totaling 29.10 GiB**. I had 26.22 GiB free. Some files lived only in the cloud. The largest was 2.99 GiB, so I could fit any one file comfortably. That observation shaped the design.

## What happened on the original migration

The five-file pilot passed size and timestamp checks for four documents and a video. A later checkpoint showed **824 files verified, totaling 23.59 GiB**. These are intermediate observations from my personal version. I have no final audit result to report. The generalized version adds an explicit destination MD5 comparison and has been tested offline.

One 2.36 GiB video reached 100% repeatedly. The transfer counter climbed to 4.73 GiB and then 7.09 GiB while the filename stayed the same. I initially suspected a timeout. Limiting retries exposed a Google Drive HTTP 403 with `rateLimitExceeded` on the shared API project. The progress counter measured bytes sent. It could not tell me whether Drive had accepted the file.

I also removed a startup loop that made hundreds of folder requests before the first upload. Creating parent folders as needed let me start a five-file pilot without paying that cost. Small files still incur several network calls each. In one sample, 100 files took about 31 minutes. File count matters when estimating a run.

## When to use it

Use this for a supervised, one-time copy of ordinary files you are authorized to move. It suits a Windows laptop with limited storage, an intermittent connection and a source you can leave unchanged while copying.

Choose another approach for an unattended service, ongoing two-way sync, a server-to-server transfer, or an archival export that must preserve every version, permission and audit record. Do not use it to move restricted university or employer data into a personal account. If your organization blocks Graph Explorer or external copies, ask its administrator for an approved export.

## Why Graph Explorer?

I used [Graph Explorer](https://learn.microsoft.com/en-us/graph/graph-explorer/graph-explorer-features) to inspect the drive as the signed-in user and test requests before automating them. It let me obtain a short-lived access token without registering my own Microsoft application. The PowerShell script calls Microsoft Graph directly. It can therefore see accessible cloud-only files even when the Windows sync folder has no local copy.

This choice trades setup time for manual sign-in. The script has no refresh token. For a scheduled job, use a registered application and a supported authentication library with an appropriate token cache. Google Drive authorization is separate and managed by rclone.

## How the copy works

1. **Inventory.** Follow [Graph delta pages](https://learn.microsoft.com/en-us/graph/api/driveitem-delta?view=graph-rest-1.0) to the final delta link. Resolve parent IDs after collecting the pages so a child can arrive before its parent. Save a snapshot locally. The script does not poll for subsequent changes.
2. **Stage.** Fetch a temporary download URL, falling back to the Graph content redirect. Apply [HTTP Range](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0) to the download URL. If the server sends the whole file, start at byte zero.
3. **Preserve dates.** Apply Graph's item creation and modification times in UTC to the local file. [rclone metadata](https://rclone.org/drive/#metadata) carries those dates to a new Drive file. These are cloud item timestamps, which may differ from camera capture dates or the dates on an earlier computer.
4. **Verify and checkpoint.** Check for an existing matching file before upload. After copying, compare size, MD5 and both times. Append a verified record before removing the staged file. A restart after upload can recognize a matching destination even if the checkpoint was interrupted.

## Setup

1. Use **Windows PowerShell 5.1** with a local NTFS profile. Allow room for your largest file plus 1 GiB. Data passes through your PC in both directions.
2. Install [rclone](https://rclone.org/downloads/) and [configure Google Drive](https://rclone.org/drive/#making-your-own-client-id) with your own desktop OAuth client. Name the remote `gdrive`. Check the consent screen and the account. Full Drive scope can also modify and delete unrelated files. Use a dedicated account if possible.
3. Run `rclone lsd gdrive:` to check access. Pick a fresh destination without duplicate names or shortcuts.
4. Sign in to [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) with the source account. Use delegated Files.Read permission and copy the access token from the Access token tab. Paste only into the script's hidden local prompt. Never share tokens, rclone config, logs or screenshots with secrets.

## First run

Open Windows PowerShell in this folder. Review the script before running it. Run each command separately.

```powershell
# Read OneDrive and save a local inventory. No Google writes.
.\Migrate.ps1 -Mode Inventory

# Copy the next five pending files. Inspect them in Google Drive.
.\Migrate.ps1 -Mode Pilot -PilotCount 5

# Continue with all pending files.
.\Migrate.ps1 -Mode Full
```

For custom settings, reuse the same options on each run.

```powershell
$job = @{
    RclonePath = 'C:\Tools\rclone.exe'
    GoogleRemote = 'personal:'
    DestinationRoot = 'Backups/School'
    ProfileName = 'school'
}
.\Migrate.ps1 @job -Mode Pilot
```

Use a simple named Drive remote ending in a colon. Add `-CreateEmptyFolders` in Full mode to attempt every folder first. Check folder warnings separately. The default skips this slow step.

## Interruptions and limits

- Press Ctrl+C and rerun with the same settings. Partial downloads can resume. Uploads may restart. A 100% progress line alone does not establish success. Look for VERIFIED.
- State lives under `%LOCALAPPDATA%\OneDriveToGoogleDrive\job-<ProfileName>`. It contains private paths, IDs and possibly a complete file. Keep it private. A profile checks source drive ID, remote name and destination path. Never repoint a remote to another account mid-job.
- Keep source files unchanged during the job. Resume trusts the saved snapshot, staged bytes and prior verified records. There is no independent source hash check or final re-audit. For a new snapshot use a fresh profile and destination.
- If a destination file conflicts, inspect both copies before retrying. For a Google rate limit, wait before resuming. If a token expires, obtain a fresh one. Run one job per destination.
- Review skipped items and verify the destination independently before retiring your source.

## Troubleshooting and final review

| Symptom | What to check |
| --- | --- |
| Graph returns 401 | Sign in again with the same source account and get a fresh token. |
| Google returns 403 | Read the reason. For a project rate limit, pause and check your OAuth client. For insufficient storage, check Drive capacity. |
| File reaches 100% then stops | Wait for the verification result. Avoid launching a second copy. |
| Existing file fails verification | Compare both files and timestamps manually. Use a fresh destination if you cannot resolve the conflict. |
| Inventory seems smaller than storage usage | The inventory sums supported current files. Compare folder contents, skipped items, versions and recycle-bin usage separately. A quota difference alone cannot identify missing files. |

Before giving up access to the source, compare paths and sizes against the source inventory, review the latest status per file ID, inspect warnings, and open samples from different folders. A saved verification record cannot detect changes made to Google Drive later.

## Disclaimer and security

This is an independent personal project, provided [under MIT without warranty](LICENSE). Keep an independent backup. A matching MD5 detects accidental differences between the staged copy and Drive. It cannot prove the staged bytes match an unchanged OneDrive version. If the source changes during an interrupted transfer, start a fresh snapshot and destination.

Treat Graph tokens like passwords. Graph Explorer may have additional permissions you previously approved. Review them before use. Keep the staging directory outside synced folders and protect it from other users. Never publish real manifests, progress files, download URLs or rclone configuration. Redact identifying information before filing an issue.

## Offline test

Run `.\Test-Offline.ps1` in Windows PowerShell 5.1. It substitutes synthetic data for Graph and rclone, checks a nested path, rejects a bad checksum, resumes and checks destination isolation. It leaves a small synthetic fixture under the temporary directory. Live provider behavior needs a pilot.
