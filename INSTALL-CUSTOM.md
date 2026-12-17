# Custom CalDav Synchronizer 4.7.3 development installer

This is an unofficial fork. The MSI uses the upstream upgrade family and a new product code/version to upgrade 4.7.1 or 4.7.2 in the same installation context. It does not intentionally modify synchronization configuration, cache or stored credentials. CI validates package metadata, extracts the main assembly and signed manifests for hash comparison, verifies the DLL version and current UI labels, and writes BUILD-INFO.txt with the source commit and DLL SHA-256. This is not an Outlook end-to-end upgrade test.

1. Disable automatic synchronization if possible, close classic Outlook and make sure OUTLOOK.EXE is not running.
2. Save the original installer for rollback. Run Install-Custom.ps1 from a normal PowerShell session if scripts are permitted, or back up both %LOCALAPPDATA%\CalDavSynchronizer and %APPDATA%\CalDavSynchronizer and export HKCU\Software\CalDavSynchronizer manually before running setup.exe.
3. Install with the same scope as your existing installation (Just me or Everyone). Do not change installation scope during upgrade.
4. The included development-publisher.cer contains only the public certificate. The VSTO manifests are signed with a temporary CI certificate; MSI and setup.exe are not commercially signed. Trust the publisher only if independently verified and permitted by your IT policy. No automatic trust changes are performed. A different certificate is generated on each CI run.
5. Open Outlook, verify profiles and Event Mapping Settings (Attachment mapping, Calendar size and diagnostics), then enable synchronization. New limits default to disabled. Existing unchanged events may not be remapped immediately. Do not reset caches or merge two replicate profiles without backup.
6. Rollback: close Outlook, uninstall custom 4.7.3, reinstall original 4.7.1 with its original scope, restore the backed-up configuration folders and registry if necessary. Keep backups private.

Official auto-updates may overwrite the fork when a higher version is released. Review updates before installing. The current custom version does not implement all planned stability features.


For troubleshooting a stale UI, close Outlook, back up the settings, uninstall all old CalDav Synchronizer installations with their original scope, then install this package. Do not delete configuration or cache directories. Compare the installed DLL version/hash (4.7.3.0 and the SHA-256 in BUILD-INFO.txt) with the file referenced by Outlook's add-in Manifest registry value. If the old interface remains, do not clear the entire shared VSTO/ClickOnce cache; inspect the add-in registration first.
