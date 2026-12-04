"""Provider-independent, fail-closed production prerequisites; never grants trust."""
import argparse
import json
import os
from project import ROOT

COMMON = ('clientSourcePublicationApproved', 'allRightsConfirmed', 'licenseApproved', 'githubMfaVerified')


def blockers(state, policy, provider, diagnostic=False, environment=None):
    environment = os.environ if environment is None else environment
    missing = [key for key in COMMON if state.get(key) is not True]
    if diagnostic:
        return missing
    profile = policy.get('providers', {}).get(provider)
    if profile is None:
        return missing + ['explicit supported signing provider']
    for key in ('productionReleaseApproved', 'signingEnvironmentProtectionVerified', 'vbaSigningRouteApproved'):
        if state.get(key) is not True:
            missing.append(key)
    for key in ('identityVerified', 'mfaVerified', 'buildRouteApproved', 'enabled'):
        if profile.get(key) is not True:
            missing.append(provider + '.' + key)
    if not profile.get('expectedSubject') or not profile.get('expectedCertificateSha256'):
        missing.append('approved publisher subject and certificate SHA-256 pin')
    if provider == 'signpath-foundation':
        for key in ('signpathAccepted', 'signpathMfaVerified', 'githubHostedVbaBuildApproved'):
            if state.get(key) is not True:
                missing.append(key)
        if environment.get('GITHUB_ACTIONS') != 'true' or environment.get('RUNNER_ENVIRONMENT') != 'github-hosted':
            missing.append('SignPath-approved GitHub-hosted origin for every contributing job')
    return missing


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--provider', choices=('signpath-foundation', 'commercial-ov', 'certum-oss', 'azure-artifact-signing', 'other'))
    parser.add_argument('--diagnostic', action='store_true')
    args = parser.parse_args()
    state = json.loads((ROOT / 'PUBLICATION_APPROVAL.json').read_text(encoding='utf-8'))
    policy = json.loads((ROOT / 'signing/providers.json').read_text(encoding='utf-8'))
    missing = blockers(state, policy, args.provider, args.diagnostic)
    if not (ROOT / 'LICENSE').is_file():
        missing.append('active LICENSE file')
    if missing:
        raise SystemExit('RELEASE BLOCKED: ' + ', '.join(missing))
    print('UNSIGNED DIAGNOSTIC ONLY; no production trust claimed.' if args.diagnostic else
          'Prerequisites recorded; exact-artifact Authenticode, independent VBA verification and acceptance evidence still required.')


if __name__ == '__main__':
    main()
