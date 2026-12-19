@echo off
rem Compila CorbolCalc.exe usando il compilatore C# incluso in Windows (.NET Framework 4.x)
setlocal
set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
rem Riconoscimento vocale di Windows (HandsFree.cs)
set NET=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319
set WM=%WINDIR%\System32\WinMetadata
if not exist "%CSC%" (
  echo Compilatore csc.exe a 64 bit non trovato.
  exit /b 1
)
cd /d "%~dp0"
if not exist corbolcalc.ico powershell -NoProfile -ExecutionPolicy Bypass -File make-icon.ps1
rem Traduzioni: ogni lang\*.txt (tranne _template.txt) viene incorporato nell'exe
set LANGRES=
if exist lang for %%F in (lang\*.txt) do if /i not "%%~nF"=="_template" call set LANGRES=%%LANGRES%% /resource:"%%F",CorbolCalc.lang.%%~nF.txt
"%CSC%" /nologo /codepage:65001 /target:winexe /platform:x64 /optimize+ /out:CorbolCalc.exe ^
  /win32icon:corbolcalc.ico /resource:corbolcalc.ico,CorbolCalc.corbolcalc.ico ^
  /r:"%WM%\Windows.Foundation.winmd" /r:"%WM%\Windows.Globalization.winmd" /r:"%WM%\Windows.Media.winmd" /r:"%WM%\Windows.Storage.winmd" /r:"%NET%\System.Runtime.dll" /r:"%NET%\System.Threading.Tasks.dll" /r:"%NET%\System.Runtime.InteropServices.WindowsRuntime.dll" ^
  /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Web.Extensions.dll /r:System.Security.dll ^
  CorbolCalc.cs Version.cs Sheet.cs Formula.cs Functions.cs Units.cs FileIO.cs Ods.cs MainForm.cs MainForm.Ai.cs MainForm.Page.cs MainForm.Templates.cs MainForm.Hands.cs HandsFree.cs Page.cs PageView.cs PageVoice.cs PageExport.cs Docx.cs Rich.cs SizeDialog.cs TabStrip.cs Lang.cs AiDownloader.cs AiProviders.cs LocalAi.cs CorbolAiForm.cs AiHost.cs CorbolLink.cs CorbolAi.cs Updater.cs %LANGRES%
if errorlevel 1 (
  echo Compilazione fallita.
  exit /b 1
)
echo Creato CorbolCalc.exe
