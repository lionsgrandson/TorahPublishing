# Verified signing options — 4 December 2026

No free, publicly trusted signing route for this standalone EXE is currently
confirmed available to this project. No purchase, account creation, application,
vendor submission or credential provisioning was performed for this revision.

| Route | Verified cost / requirements | Israel and remaining blockers | VBA |
| --- | --- | --- | --- |
| SignPath Foundation | Free, discretionary OSS program; public OSI-licensed source, maintained releases, verifiable reputation, MFA, named reviewers/approvers and manual signing approval. All contributing GitHub jobs must be hosted. | User reports rejection for insufficient reputation. No Israel-specific exclusion identified in the reviewed conditions; that does not establish acceptance. Locally compiled VBA remains unaccepted provenance. | Foundation EXE coverage and Advanced-only VBA coverage were confirmed in prior provider correspondence, as reported by the owner. Never request VBA under the Foundation profile. |
| Certum Open Source Code Signing | Storefront lists **€69** for certificate/card/reader set. Not free. Individual identity verification, a public project visibly linked to the applicant and free OSS distribution required. Certificate identifies an Open Source Developer; commercial distribution can cause revocation. | No Israel-specific issuance/shipping approval verified. Ask Certum to confirm identity documents, delivery, validity/renewal, taxes and total cost before ordering. Publisher-name expectations must match the actual certificate. | EXE supported. Word VBA signing with this token/provider has not been independently established; obtain confirmation and test before claiming support. |
| Commercial OV | Paid CA certificate with validated legal identity and protected hardware/cloud key. Price, country coverage and token/cloud requirements depend on the selected CA. | No CA selected and no Israeli applicant approved. Obtain an exact quotation and legal-identity requirements. | Depends on CA/key provider and supported Office integration; verify separately. |
| Azure Artifact Signing | **Basic $9.99/month**, 5,000 signatures; Premium $99.99/month, 100,000; published overage $0.005/signature. Entra tenant, Azure subscription, identity validation, account/profile and signer role required. | Microsoft explicitly lists **Israeli organizations** for Public Trust. Individuals are limited to US/Canada. An Israeli sole proprietor's classification/acceptance is unconfirmed; do not assume organization eligibility. | No verified Word VBA route in this investigation. EXE SignTool integration is documented. |
| Microsoft Store MSIX | Store signs MSIX packages after certification; free individual registration is documented through the new onboarding flow. | Optional secondary route. Word must read the global template outside package-private AppData; MSIX redirection and external in-process integration need a prototype and certification review. Israeli account enrollment not tested. Store signing does not sign the downloadable standalone EXE. | Store package signing does not sign VBA. Store MSI/EXE submissions require the publisher's own Authenticode signature. |
| Other / self-signed | No additional established free CA program was verified for this project. Self-signed certificates are development tools and do not supply public trust. | External signing is allowed only after provider, identity, provenance and approval review. Never invent an adapter or eligibility. | Separate validation required. |

Official sources checked:

- [SignPath conditions](https://signpath.org/terms) and [GitHub origin requirements](https://docs.signpath.io/trusted-build-systems/github).
- [Certum OSS set and price](https://shop.certum.eu/open-source-code-signing.html) and [issuance requirements](https://support.certum.eu/en/code-signing-required-documents/).
- [Azure eligibility and setup](https://learn.microsoft.com/en-us/azure/artifact-signing/quickstart), [pricing](https://azure.microsoft.com/en-us/pricing/details/artifact-signing/), and [SignTool integration](https://learn.microsoft.com/en-us/azure/artifact-signing/how-to-signing-integrations).
- [Microsoft Store signing choices](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/code-signing-options), [free individual enrollment](https://learn.microsoft.com/en-us/windows/apps/publish/whats-new-individual-developer), and [MSIX desktop constraints](https://learn.microsoft.com/en-us/windows/msix/desktop/desktop-to-uwp-prepare).

## Source-to-DOTM build feasibility

This revision was imported from published text/FRX source into a new local Word
template and compiled by licensed installed desktop Word. OOXML assembly and
fixed-input EXE compilation are deterministic; Word VBA compiler bytes are not
claimed reproducible across machines or Office versions.

No supported, licensed GitHub-hosted Word compilation route has been demonstrated.
Microsoft documents both [unattended RPA licensing](https://learn.microsoft.com/en-us/microsoft-365-apps/licensing-activation/overview-unattended)
and [Office automation limitations](https://learn.microsoft.com/en-us/office/client-developer/integration/considerations-unattended-automation-office-microsoft-365-for-unattended-rpa).
A license alone does not establish support for noninteractive COM automation or
SignPath acceptance. Do not copy Office binaries to CI, substitute an old compiled
DOTM, or describe a local compiler as hosted. A properly licensed interactive build
environment may serve other providers after explicit build-route approval; no
such provider approval is claimed here.

Improve eligibility through real documentation, reproducible evidence, reviewed
releases, issue handling and authentic adoption. Keep the existing publisher's
MIT authorization and honest provenance. Do not manufacture popularity.
