# Vendor review materials — draft, not submitted

Purpose: request investigation of a specific reported detection, without claiming
that it is a confirmed false positive or that a later clean scan clears it.
Do not upload an unpublished artifact or disclose customer files/correspondence.
Verify the vendor's current official submission route before sending anything.

## Historical samples

The existing investigation identified this r5 executable SHA-256:
`4c7f44032f8d43ebcd5101f3d9566fe3174912d698c1277efdcc073e83ac1b95`.
The archived VirusTotal analysis was dated 13 November 2026, 23:32:03 UTC.
Reported labels: Bkav Pro W32.Malware.66FDC2BB; CrowdStrike Falcon
Win/malicious_confidence_70% (D); Elastic Malicious (high Confidence); Kingsoft
Malware.kb.c.941; Palo Alto Networks Generic.ml; SecureAge Malicious; Trapmine
Malicious.moderate.ml.score. These are historical records, not new scans; their
individual engine definition dates were unavailable. Review status: UNRESOLVED.
[Existing hash report](https://www.virustotal.com/gui/file/4c7f44032f8d43ebcd5101f3d9566fe3174912d698c1277efdcc073e83ac1b95).

Defender locally records Trojan:Win32/Yomal!rfn (ThreatID 2147927549) on
30 November 2026 against an obsolete generated out/TorahPublishing-Setup.exe.
The event does not supply a hash or definition version. The old build provenance
records EXE hash 5ad98000436cc1195a651172bc7cbbb1ba1813fbc46b718232f0409ef7343100,
but that is not forensically bound to the detection event. The protected old file
was not run, unblocked or restored. Review status: UNRESOLVED; do not identify it
as the final r11 artifact.

## Draft message for the detecting vendor

Subject: Request to review TorahPublishing detection — exact sample hash attached

Please investigate the attached/identified exact sample and confirm the relevant
engine, detection label, definition version and result. This is a native .NET
Framework Windows installer for a Word publishing template, with user-initiated
formatting/footnote/document tools. Public source and MIT license:
https://github.com/lionsgrandson/TorahPublishing .

The executable embeds a DOTM and publisher logo as ordinary named resources.
There is no executable packer, obfuscator, security exclusion or automatic
unblocking. Registry access reads Word configuration. Per-user file transactions
retain verified backups and never overwrite Normal.dotm. The explicit website
links open only on user command. EXE trust and Word VBA trust are separate; no
signature is claimed for unsigned candidates.

Please state whether this exact sample still triggers your current engine and,
if corrected, the definition/version/date that confirms the change. We do not
claim that your result is a false positive merely because another engine is clean.
The new candidate is a different sample; its exact hashes, public source commit,
provenance and local Defender results are in the release evidence. We will provide
additional binaries only with appropriate sample-disclosure authorization.

No vendor message, sample upload, acceptance or corrected verdict was submitted
or received during this remediation.
