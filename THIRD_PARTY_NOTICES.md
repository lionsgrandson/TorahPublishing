# Dependency and asset review

The publishing macros originated with the client. Public licensing of every
contribution and the M.M. Publishing logo remains subject to owner confirmation.
Do not treat availability in an older source ZIP as proof of licensing rights.

Build tools are not shipped to end users: Python (PSF license), pywin32 (PSF
license), oletools/olefile (BSD licenses), the .NET SDK and Microsoft's .NET
Framework reference assemblies under their respective licenses. Review the
licenses supplied by those packages when redistributing build tooling.

Word, Office, MSForms, Windows and .NET Framework are system/build prerequisites;
their proprietary binaries are not included in this repository. Microsoft Office
Ribbon `imageMso` names reference Office's installed images; no copies are bundled.

The three FRX files contain the client form designer data, not an Office runtime
or compiled VBA project. Their corresponding text code is in the adjacent FRM files.
