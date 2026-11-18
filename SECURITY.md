# Security and supported use

This add-in executes VBA inside desktop Word on Windows. EXE signing, VBA signing,
Office trust and antivirus verdicts are separate concerns. Never disable antivirus,
enable all macros or install an unverified root certificate to run it.

Report security concerns privately to the project maintainer through GitHub's
private vulnerability reporting once the public repository has enabled it. Until
that channel is enabled, use an established private maintainer contact. Do not
post private documents, support logs, passwords or credentials in public issues.

Release approval requires testing the exact final bytes on a separate recipient
profile, reviewing macro analyzer findings, and handling substantiated antivirus
reports. A clean scan by one engine does not certify the program safe.
