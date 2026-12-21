@echo off
rem Starts MailMule, the Outlook -> MailCraft migration assistant, with Windows PowerShell 5.1.
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0MailMule.ps1" %*
