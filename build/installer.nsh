; Dosya ilişkilendirmesi: yalnızca "Birlikte aç" listesine eklenir; kullanıcının varsayılan uygulamasına dokunulmaz.
; (electron-builder'ın fileAssociations ayarı .docx/.xlsx sınıf varsayılanını HKCU'da ezdiği için kullanılmıyor.)
!define YZ_BELGE "Yazgac.Kurulum.Belge"
!define YZ_TABLO "Yazgac.Kurulum.Tablo"

!macro YzSinif SINIF ACIKLAMA
  WriteRegStr HKCU "Software\Classes\${SINIF}" "" "${ACIKLAMA}"
  WriteRegStr HKCU "Software\Classes\${SINIF}\DefaultIcon" "" "$INSTDIR\${APP_EXECUTABLE_FILENAME},0"
  WriteRegStr HKCU "Software\Classes\${SINIF}\shell\open" "" "Yazgaç ile Aç"
  WriteRegStr HKCU "Software\Classes\${SINIF}\shell\open\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
!macroend

!macro YzUzanti UZANTI SINIF
  WriteRegStr HKCU "Software\Classes\${UZANTI}\OpenWithProgids" "${SINIF}" ""
!macroend

!macro YzUzantiSil UZANTI SINIF
  DeleteRegValue HKCU "Software\Classes\${UZANTI}\OpenWithProgids" "${SINIF}"
!macroend

!macro customInstall
  !insertmacro YzSinif "${YZ_BELGE}" "Yazgaç Word Belgesi"
  !insertmacro YzSinif "${YZ_TABLO}" "Yazgaç Excel Tablosu"
  !insertmacro YzUzanti ".docx" "${YZ_BELGE}"
  !insertmacro YzUzanti ".xlsx" "${YZ_TABLO}"
  !insertmacro YzUzanti ".xlsm" "${YZ_TABLO}"
  !insertmacro YzUzanti ".xls" "${YZ_TABLO}"
  !insertmacro YzUzanti ".csv" "${YZ_TABLO}"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend

!macro customUnInstall
  !insertmacro YzUzantiSil ".docx" "${YZ_BELGE}"
  !insertmacro YzUzantiSil ".xlsx" "${YZ_TABLO}"
  !insertmacro YzUzantiSil ".xlsm" "${YZ_TABLO}"
  !insertmacro YzUzantiSil ".xls" "${YZ_TABLO}"
  !insertmacro YzUzantiSil ".csv" "${YZ_TABLO}"
  DeleteRegKey HKCU "Software\Classes\${YZ_BELGE}"
  DeleteRegKey HKCU "Software\Classes\${YZ_TABLO}"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
