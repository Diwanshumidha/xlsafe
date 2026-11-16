; On uninstall (not on update), offer to delete XLSafe's own data folder.
; The user's Excel files live elsewhere and are never touched.
!macro customUnInstall
  ${ifNot} ${isUpdated}
    MessageBox MB_YESNO|MB_ICONQUESTION "Also delete XLSafe's settings, pending working copies, backups and activity log?$\r$\n$\r$\nYour own Excel files are not affected." /SD IDNO IDNO xlsafeKeepData
      RMDir /r "$LOCALAPPDATA\XLSafe"
    xlsafeKeepData:
  ${endIf}
!macroend
