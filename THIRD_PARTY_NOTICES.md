# Dependency and asset review

The publishing macros, complete form resources and bundled M.M. Publishing logo
are published under MIT with the publisher authorization conveyed on 30 November
2026. The license does not grant trademark rights or imply publisher endorsement.

Build tools are not shipped to end users: Python (PSF license), pywin32 (PSF
license), oletools/olefile (BSD licenses), the .NET SDK and Microsoft's .NET
Framework reference assemblies under their respective licenses. Review the
licenses supplied by those packages when redistributing build tooling.

Word, Office, MSForms, Windows and .NET Framework are system/build prerequisites;
their proprietary binaries are not included in this repository. Microsoft Office
Ribbon `imageMso` names reference Office's installed images; no copies are bundled.

The three FRX files contain the client form designer data, not an Office runtime
or compiled VBA project. Their corresponding text code is in the adjacent FRM files.
