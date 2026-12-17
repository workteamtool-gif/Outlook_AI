OutlookAI - Offline Build & Install Bundle
==========================================

Contents of OfflineInstall\
---------------------------
- nuget-packages\           All 25 .nupkg files from VSTO2\OutlookAI\packages.config
- packages\                 Pre-extracted package folders ready for VSTO2\packages\
- NuGet.Config              Local NuGet feed pointing to .\nuget-packages
- Prepare-OfflineBuild.ps1  Copies packages\ into ..\VSTO2\packages\ for offline MSBuild
- Install-OutlookAI.ps1     Installs the compiled VSTO add-in into Outlook for all users
- Uninstall-OutlookAI.ps1   Uninstalls the VSTO add-in
- Make-ReleaseZip.ps1       Builds, signs, and packages a release zip (needs MSBuild)
- MicrosoftEdgeWebView2Setup.exe  WebView2 Evergreen Bootstrapper (needed only if Edge/WebView2 is not already installed; for air-gapped machines without WebView2 preinstalled, obtain MicrosoftEdgeWebView2RuntimeInstallerX64.exe from Microsoft)
- Deploy-README.txt         Full deployment & RDS administrator guide

1. Offline Compile (on a machine with Visual Studio + Office/SharePoint VSTO workload)
--------------------------------------------------------------------------------------
Open "Developer PowerShell for Visual Studio" in the repo root and run:

  .\OfflineInstall\Prepare-OfflineBuild.ps1

Then either:
  A) Build & package an installable release (creates a temporary self-signed cert):
     $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject "CN=OutlookAI" -CertStoreLocation Cert:\CurrentUser\My
     msbuild VSTO2\OutlookAI\OutlookAI.csproj /t:Publish /p:Configuration=Release /p:Platform="Any CPU" /p:ManifestCertificateThumbprint=$($cert.Thumbprint) /p:PublishDir=bin\Release\app.publish\

  B) Or compile only (no publish manifest):
     msbuild VSTO2\OutlookAI\OutlookAI.csproj /p:Configuration=Release /p:Platform="Any CPU" /p:SignManifests=false

2. Offline Install (on the target Outlook machine, as Administrator)
-------------------------------------------------------------------
Copy the published output (OutlookAI.vsto + Application Files\ folder) together with
Install-OutlookAI.ps1 (and MicrosoftEdgeWebView2Setup.exe if needed) to C:\OutlookAI,
then run in an elevated PowerShell prompt:

  .\Install-OutlookAI.ps1 -SourcePath C:\OutlookAI

3. Prerequisites on Target Machine
----------------------------------
- Microsoft Outlook desktop (Office 2016 / 2019 / 2021 / LTSC / Microsoft 365)
- .NET Framework 4.7.2 (included in Windows 10 1803+, Windows 11, Server 2019+)
- Visual Studio Tools for Office (VSTO) Runtime (normally installed with Office)
- Microsoft Edge WebView2 Runtime (already present on Windows 11 / modern Windows 10/Server with Edge)
