@echo off
rem Rebuild YuuriChanEditor.exe with the C# compiler that ships with Windows
cd /d "%~dp0"
"%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /codepage:65001 /target:winexe /optimize+ /out:YuuriChanEditor.exe /win32icon:yuuri.ico /resource:yuuri-small.ico,yuuri.ico /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.IO.Compression.dll YuuriEditor.cs
if errorlevel 1 pause
