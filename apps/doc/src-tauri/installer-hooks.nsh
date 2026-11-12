; Μετά την εγκατάσταση/ενημέρωση: ανανέωση της προσωρινής μνήμης εικονιδίων των Windows,
; ώστε το νέο λογότυπο να φαίνεται αμέσως (επιφάνεια εργασίας, γραμμή εργασιών, αρχεία).
!macro NSIS_HOOK_POSTINSTALL
  nsExec::Exec '"$SYSDIR\ie4uinit.exe" -show'
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
