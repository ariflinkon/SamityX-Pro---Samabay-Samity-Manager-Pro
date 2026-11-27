@echo off
rem Double-click: CUSTOMER RELEASE of SamityX Pro (release file + demo copy), default server and keys.
rem Output: SamityXPro\Release\v<version> (release file, release notes, log) and SamityXPro\Demo.
rem For a new server address or key rotation run ..\..\build\Build_Customer_Release.bat SamityXPro (it asks).
call "%~dp0..\..\build\Build_Customer_Release.bat" SamityXPro defaults
