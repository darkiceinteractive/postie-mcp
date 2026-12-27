import { FILE_SCOPES, fileTools } from "../files-tools";
import { googleDrive } from "../google-drive";
import { oneDrive } from "../onedrive";
import { zohoWorkdrive } from "../zoho-workdrive";
import type { Area } from "../areas";

export const files: Area = {
  id: "files",
  label: "Files",
  description: "Find, read and organise files in Google Drive, OneDrive or WorkDrive. Needed for the Files, File changes and Share switches.",
  scopes: { google: [FILE_SCOPES.google.write], microsoft: [FILE_SCOPES.microsoft.write], zoho: [FILE_SCOPES.zoho.read, FILE_SCOPES.zoho.users, FILE_SCOPES.zoho.team] },
  services: {
    files_download: { label: "Zoho file content", description: "Download WorkDrive file contents", scopes: { google: [], microsoft: [], zoho: [FILE_SCOPES.zoho.download] } },
    files_changes: { label: "Zoho file changes", description: "Create folders and organise WorkDrive files", scopes: { google: [], microsoft: [], zoho: [FILE_SCOPES.zoho.create, FILE_SCOPES.zoho.update] } },
    files_search: { label: "Zoho file search", description: "Search WorkDrive files", scopes: { google: [], microsoft: [], zoho: [FILE_SCOPES.zoho.search] } },
    files_sharing: { label: "Zoho file sharing", description: "Share WorkDrive files with individual team members", scopes: { google: [], microsoft: [], zoho: [FILE_SCOPES.zoho.sharing] } },
  },
  groups: [
    { id: "files", label: "Files", description: "Search, list and read files", defaultOn: true },
    { id: "files_edit", label: "File changes", description: "Create folders, upload, rename, move, trash", defaultOn: true },
    { id: "share", label: "Share", description: "Share files and folders with other people, or file into folders other people can see", defaultOn: false },
  ],
  tools: fileTools({ google: googleDrive, microsoft: oneDrive, zoho: zohoWorkdrive }),
};
