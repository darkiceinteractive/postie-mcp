import { FILE_SCOPES, fileTools } from "../files-tools";
import { googleDrive } from "../google-drive";
import { oneDrive } from "../onedrive";
import { zohoWorkdrive } from "../zoho-workdrive";
import type { Area } from "../areas";

export const files: Area = {
  id: "files",
  label: "Files",
  description: "Find, read and organise files in Google Drive or OneDrive. Needed for the Files, File changes and Share switches.",
  scopes: { google: [FILE_SCOPES.google.write], microsoft: [FILE_SCOPES.microsoft.write], zoho: [FILE_SCOPES.zoho.read, FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team] },
  groups: [
    { id: "files", label: "Files", description: "Search, list and read files", defaultOn: true },
    { id: "files_edit", label: "File changes", description: "Create folders, upload, rename, move, trash", defaultOn: true },
    { id: "share", label: "Share", description: "Share files and folders with other people", defaultOn: false },
  ],
  tools: fileTools({ google: googleDrive, microsoft: oneDrive, zoho: zohoWorkdrive }),
};
