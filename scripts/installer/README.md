# ExportSlidesWithDPI @VERSION@

Per-user PowerPoint and WPS Presentation add-in. `setup.exe` is a single-file installer: it copies this payload into `%LOCALAPPDATA%\ResearchFlow Lab\ExportSlidesWithDPI\@VERSION@` and registers:

- `HKCU\Software\Microsoft\Office\PowerPoint\Addins\ExportSlidesWithDPI` (same name as the signed manifest `keyName`)
- `HKCU\Software\Kingsoft\Office\WPP\Addins\ExportSlidesWithDPI`
- `HKCU\Software\Kingsoft\Office\WPP\AddinsWL` value `ResearchFlow Lab.ExportSlidesWithDPI`

Close PowerPoint and WPS Presentation before installing. No administrator rights are required. The VSTO 2010 Runtime and .NET Framework 4.7.2 must already be installed.
