@echo off
rem Genera ExcelAPdf.exe con el compilador de C# incluido en Windows.
cd /d "%~dp0"
"%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /codepage:65001 /target:winexe /optimize+ /warn:4 ^
  /win32manifest:src\app.manifest /win32icon:src\app.ico /resource:src\app.ico,app.ico /out:ExcelAPdf.exe ^
  /r:System.dll /r:System.Core.dll /r:Microsoft.CSharp.dll /r:System.Drawing.dll /r:System.IO.Compression.dll /r:System.Windows.Forms.dll ^
  src\*.cs
exit /b %ERRORLEVEL%
