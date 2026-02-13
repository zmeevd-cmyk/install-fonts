' ============================================================================
' Скрипт: Install_Fonts.vbs
' Версия: 18.0 (2026)
' ============================================================================
'
' ██╗███╗   ██╗███████╗████████╗ █████╗ ██╗     ██╗     
' ██║████╗  ██║██╔════╝╚══██╔══╝██╔══██╗██║     ██║     
' ██║██╔██╗ ██║███████╗   ██║   ███████║██║     ██║     
' ██║██║╚██╗██║╚════██║   ██║   ██╔══██║██║     ██║     
' ██║██║ ╚████║███████║   ██║   ██║  ██║███████╗███████╗
' ╚═╝╚═╝  ╚═══╝╚══════╝   ╚═╝   ╚═╝  ╚═╝╚══════╝╚══════╝
'                                                         
' ============================================================================
' НАЗНАЧЕНИЕ: Автоматическая пакетная установка шрифтов в Windows
' ============================================================================
'
' ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓
'
' [ ОПИСАНИЕ ]
' ----------------------------------------------------------------------------
' Данный скрипт предназначен для БЫСТРОЙ и УДОБНОЙ установки ВСЕХ шрифтов,
' находящихся в одной папке с ним, в операционную систему Windows.
'
' [ КЛЮЧЕВАЯ ОСОБЕННОСТЬ ]
' ----------------------------------------------------------------------------
' - ТОЛЬКО ОДИН ЗАПРОС ПРАВ АДМИНИСТРАТОРА за весь сеанс работы
' - ПРИ ОТМЕНЕ - ПОЛНАЯ ОСТАНОВКА, НИ ОДИН ШРИФТ НЕ УСТАНАВЛИВАЕТСЯ
' - НЕ ТРЕБУЕТ ПЕРЕЗАГРУЗКИ - шрифты работают сразу после установки
'
' [ ДЛЯ КОГО ПРЕДНАЗНАЧЕН ]
' ----------------------------------------------------------------------------
' - Дизайнеры и верстальщики     - установка 50+ шрифтов за 1 клик
' - Системные администраторы     - развертывание корпоративных наборов шрифтов
' - Обычные пользователи        - быстрая установка новых шрифтов
'
' [ ЧТО ДЕЛАЕТ СКРИПТ ]
' ----------------------------------------------------------------------------
' 1. ЗАПРАШИВАЕТ ПРАВА АДМИНИСТРАТОРА (ТОЛЬКО 1 РАЗ)
' 2. СКАНИРУЕТ СВОЮ ПАПКУ в поисках файлов шрифтов
' 3. ПРОВЕРЯЕТ какие шрифты УЖЕ УСТАНОВЛЕНЫ (3 уровня проверки)
' 4. УСТАНАВЛИВАЕТ только НОВЫЕ шрифты
' 5. СОЗДАЕТ ПОДРОБНЫЙ ЛОГ-ФАЙЛ с результатами
' 6. ОБНОВЛЯЕТ КЭШ шрифтов БЕЗ ПЕРЕЗАГРУЗКИ
'
' ============================================================================
' ПОЛНЫЙ КОД СКРИПТА
' ============================================================================

Option Explicit

Dim sh, fso, shellApp, net
Dim scriptFolder, logPath, logFile
Dim fontExtensions, fontCount, skippedCount, errorCount
Dim startTime, endTime, msg
Dim folder, file, ext
Dim fileList, testFolder, winDir
Dim isAdmin, user
Dim fontFileList, fontFile
Dim markerFile, response
Dim fontsSystemPath, regPath, fontName, fontType

' ----------------------------------------------------------------------------
' 1. ИНИЦИАЛИЗАЦИЯ
' ----------------------------------------------------------------------------
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
Set shellApp = CreateObject("Shell.Application")
Set net = CreateObject("WScript.Network")
user = net.UserName

winDir = sh.ExpandEnvironmentStrings("%WinDir%")
scriptFolder = fso.GetParentFolderName(WScript.ScriptFullName)
fontsSystemPath = sh.ExpandEnvironmentStrings("%WINDIR%\Fonts\")
regPath = "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts\"

' Поддерживаемые форматы шрифтов
fontExtensions = Array(".ttf", ".otf", ".ttc", ".fon")

' ----------------------------------------------------------------------------
' 2. ПРОВЕРКА ПРАВ АДМИНИСТРАТОРА
' ----------------------------------------------------------------------------
isAdmin = False
On Error Resume Next
testFolder = sh.ExpandEnvironmentStrings("%TEMP%") & "\FontsInstall_Admin_Check"
fso.CreateFolder testFolder
If Err.Number = 0 Then
    fso.DeleteFolder testFolder
    isAdmin = True
End If
On Error GoTo 0

' ----------------------------------------------------------------------------
' 3. ЕСЛИ НЕТ ПРАВ - ТОЛЬКО ЗАПРОС И ВЫХОД
' ----------------------------------------------------------------------------
If Not isAdmin Then
    
    response = MsgBox("ТРЕБУЮТСЯ ПРАВА АДМИНИСТРАТОРА!" & vbCrLf & vbCrLf & _
                     "Для установки шрифтов в систему необходимо разрешение администратора." & vbCrLf & vbCrLf & _
                     "Нажмите ДА - перезапустить с правами администратора" & vbCrLf & _
                     "Нажмите НЕТ - завершить работу", _
                     vbYesNo + vbInformation, "Подтверждение администратора")
    
    ' --- НАЖАЛИ НЕТ - НЕМЕДЛЕННЫЙ ВЫХОД ---
    If response = vbNo Then
        MsgBox "ОПЕРАЦИЯ ОТМЕНЕНА." & vbCrLf & vbCrLf & _
               "Установка шрифтов не выполнялась.", _
               vbOKOnly + vbExclamation, "Отмена"
        WScript.Quit 0
    End If
    
    ' --- НАЖАЛИ ДА - ЗАПУСКАЕМ С ПРАВАМИ АДМИНА ---
    If response = vbYes Then
        shellApp.ShellExecute "wscript.exe", _
            """" & WScript.ScriptFullName & """", "", "runas", 1
        WScript.Quit 0
    End If
    
    WScript.Quit 0
End If

' ----------------------------------------------------------------------------
' 4. КОД НИЖЕ ВЫПОЛНЯЕТСЯ ТОЛЬКО С ПРАВАМИ АДМИНИСТРАТОРА
' ----------------------------------------------------------------------------

' ----------------------------------------------------------------------------
' 5. ПРОВЕРКА МАРКЕРНОГО ФАЙЛА (ЗАЩИТА ОТ ПОВТОРНОГО ЗАПУСКА)
' ----------------------------------------------------------------------------
markerFile = sh.ExpandEnvironmentStrings("%TEMP%") & "\FontsInstall_Running.txt"
If fso.FileExists(markerFile) Then
    WScript.Quit 0
Else
    fso.CreateTextFile(markerFile, True).Close
End If

' ----------------------------------------------------------------------------
' 6. СБОР ФАЙЛОВ ШРИФТОВ
' ----------------------------------------------------------------------------
Set folder = fso.GetFolder(scriptFolder)
Set fileList = folder.Files
Set fontFileList = CreateObject("System.Collections.ArrayList")

For Each file In fileList
    ext = LCase(fso.GetExtensionName(file.Name))
    If ext <> "" Then ext = "." & ext
    
    Dim fontExt
    For Each fontExt In fontExtensions
        If ext = fontExt Then
            fontFileList.Add file
            Exit For
        End If
    Next
Next

If fontFileList.Count = 0 Then
    MsgBox "В папке со скриптом НЕТ файлов шрифтов!" & vbCrLf & _
           "Папка: " & scriptFolder & vbCrLf & vbCrLf & _
           "Поддерживаются: .ttf, .otf, .ttc, .fon", _
           vbOKOnly + vbCritical, "Ошибка"
    fso.DeleteFile markerFile
    WScript.Quit 1
End If

' ----------------------------------------------------------------------------
' 7. ПОДТВЕРЖДЕНИЕ УСТАНОВКИ (ВТОРОЙ ЗАПРОС)
' ----------------------------------------------------------------------------
response = MsgBox("Найдено шрифтов: " & fontFileList.Count & vbCrLf & vbCrLf & _
                  "Начать установку всех шрифтов в систему?" & vbCrLf & vbCrLf & _
                  "Эта операция требует прав администратора.", _
                  vbYesNo + vbInformation, "Подтверждение установки")

If response = vbNo Then
    MsgBox "Установка шрифтов отменена.", vbOKOnly + vbInformation, "Отмена"
    fso.DeleteFile markerFile
    WScript.Quit 0
End If

' ----------------------------------------------------------------------------
' 8. СБРОС СЧЕТЧИКОВ
' ----------------------------------------------------------------------------
fontCount = 0
skippedCount = 0
errorCount = 0
startTime = Timer

' ----------------------------------------------------------------------------
' 9. СОЗДАНИЕ ЛОГ-ФАЙЛА
' ----------------------------------------------------------------------------
logPath = fso.GetSpecialFolder(2) & "\Fonts_Install_" & _
          Year(Now) & "_" & Right("0" & Month(Now), 2) & "_" & Right("0" & Day(Now), 2) & "_" & _
          Right("0" & Hour(Now), 2) & "_" & Right("0" & Minute(Now), 2) & "_" & Right("0" & Second(Now), 2) & ".txt"
Set logFile = fso.CreateTextFile(logPath, True)

logFile.WriteLine "============================================="
logFile.WriteLine "      УСТАНОВКА ШРИФТОВ - ЛОГ ОПЕРАЦИЙ"
logFile.WriteLine "============================================="
logFile.WriteLine "Дата и время: " & Now
logFile.WriteLine "Пользователь: " & user
logFile.WriteLine "Права администратора: ДА"
logFile.WriteLine "Папка с шрифтами: " & scriptFolder
logFile.WriteLine "Найдено шрифтов: " & fontFileList.Count
logFile.WriteLine "============================================="
logFile.WriteLine ""

' ----------------------------------------------------------------------------
' 10. УСТАНОВКА ШРИФТОВ - БЕЗ ДОПОЛНИТЕЛЬНЫХ ЗАПРОСОВ
' ----------------------------------------------------------------------------
MsgBox "Начинаю установку " & fontFileList.Count & " шрифтов..." & vbCrLf & _
       "Это может занять некоторое время.", _
       vbOKOnly + vbInformation, "Установка шрифтов"

For Each fontFile In fontFileList
    
    If IsFontInstalled(fontFile) Then
        logFile.WriteLine "ПРОПУЩЕН (уже есть): " & fontFile.Name
        skippedCount = skippedCount + 1
    Else
        On Error Resume Next
        fso.CopyFile fontFile.Path, fontsSystemPath & fontFile.Name, True
        
        If Err.Number = 0 Then
            fontName = fso.GetBaseName(fontFile.Name)
            
            ext = LCase(fso.GetExtensionName(fontFile.Name))
            If ext = ".ttf" Then
                fontType = " (TrueType)"
            ElseIf ext = ".otf" Then
                fontType = " (OpenType)"
            ElseIf ext = ".ttc" Then
                fontType = " (TrueType)"
            ElseIf ext = ".fon" Then
                fontType = " (Fon)"
            Else
                fontType = ""
            End If
            
            sh.RegWrite regPath & fontName & fontType, fontFile.Name
            
            If Err.Number = 0 Then
                logFile.WriteLine "УСТАНОВЛЕН: " & fontFile.Name
                fontCount = fontCount + 1
            Else
                logFile.WriteLine "ОШИБКА РЕЕСТРА: " & fontFile.Name
                errorCount = errorCount + 1
                Err.Clear
            End If
        Else
            logFile.WriteLine "ОШИБКА КОПИРОВАНИЯ: " & fontFile.Name & " - " & Err.Description
            errorCount = errorCount + 1
            Err.Clear
        End If
        On Error GoTo 0
        
        WScript.Sleep 100
    End If
Next

' ----------------------------------------------------------------------------
' 11. ОБНОВЛЕНИЕ КЭША ШРИФТОВ
' ----------------------------------------------------------------------------
sh.Run "cmd /c rundll32.exe gdi32.dll,AddFontResourceA C:\Windows\Fonts\*.*", 0, True
sh.Run "cmd /c rundll32.exe user32.dll,UpdatePerUserSystemParameters 1", 0, True

' ----------------------------------------------------------------------------
' 12. ЗАВЕРШЕНИЕ ЛО