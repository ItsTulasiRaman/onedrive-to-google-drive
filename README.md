# OneDrive to Google Drive

I had 29 GiB of university files, 26 GiB free on my laptop, and wanted to keep the original creation and modification dates.

This Windows PowerShell script downloads one file at a time through Microsoft Graph, including cloud-only files. It uploads with rclone and checks the size, dates and MD5 against the local copy before marking the file complete.

## Usage

1. In Windows PowerShell 5.1, [configure rclone](https://rclone.org/drive/#making-your-own-client-id) with a Google Drive remote named `gdrive`. You'll need free space for the largest file plus 1 GiB.
2. Sign in to [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) with your OneDrive account. It provides a temporary token without registering a Microsoft app. Use `Files.Read` and paste the token only into the script's private prompt.
3. Run these separately. Check the five pilot files in `gdrive:OneDrive Migration` before starting the full copy.

```powershell
.\Migrate.ps1 -Mode Inventory  # Save an inventory without uploading
.\Migrate.ps1 -Mode Pilot      # Copy five pending files
.\Migrate.ps1 -Mode Full       # Copy the rest
```

If interrupted, rerun the same command. Verified files are skipped. Keep the source unchanged and use the same accounts throughout.

This is a one-time copy. It skips version history, permissions and OneNote notebooks. Keep your originals until you've checked the destination.
