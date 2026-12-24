# OneDrive to Google Drive

I wrote this to move my coursework and class videos off my university OneDrive before I lost access. I had 29 GiB of files and 26 GiB free on my laptop. I also wanted to sort my assignments by the dates I worked on them after moving them to Google Drive.

## How it works

Some files were only in the cloud, so I used Microsoft Graph to inventory OneDrive directly. The script follows each page of results and reconstructs folder paths from parent IDs. It saves that inventory locally so an interrupted run can pick up where it left off.

PowerShell downloads one file at a time and sets its Windows creation and last-write timestamps to the UTC values OneDrive reports. Then `rclone copyto --metadata` carries those dates over to Google Drive. Both transfers use your internet connection. You'll need enough local space for the largest file plus 1 GiB.

## Running it

Use Windows PowerShell 5.1 with [rclone](https://rclone.org/drive/#making-your-own-client-id) on your PATH. Configure a Google Drive remote named `gdrive` with your own OAuth client. I hit Google's project-wide rate limit on the shared client while uploading a video.

I used [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) to get a temporary access token without registering a Microsoft app. Sign in with the source account, check that you have delegated `Files.Read` access and copy the token from the **Access token** tab. Paste it only into the script's hidden prompt. If it expires, get a fresh one from the same account.

Run each command separately. Check the five pilot files in `gdrive:OneDrive Migration` before starting the full copy.

```powershell
.\Migrate.ps1 -Mode Inventory  # Save the file list without uploading
.\Migrate.ps1 -Mode Pilot      # Copy the next five pending files
.\Migrate.ps1 -Mode Full       # Copy the rest
```

## If a transfer stops

Rerun the same command. For partial downloads, the script requests the remaining bytes with HTTP Range. If the server ignores the range, the download starts over. An interrupted upload may also restart, but the script can reuse the completed local file.

Before recording a checkpoint and deleting the temporary copy, the script compares Google Drive's size and MD5 with the local file and checks both timestamps against OneDrive. It skips previously verified files on subsequent runs.

Keep the source unchanged during migration. The inventory is a snapshot. Version history, permissions, sharing links and OneNote notebooks are excluded. Keep your originals until you've checked the destination.

## Testing

I tested the original script on four documents and a video. The public version adds an explicit MD5 check. Run `.\Test-Offline.ps1` to check nested paths, checksum mismatches, resume behavior and destination changes with simulated services. Use the pilot to test your actual accounts.
