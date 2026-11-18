"""Fail closed until owners approve publication and a qualifying hosted build exists."""
import json
import os
from project import ROOT

state = json.loads((ROOT / 'PUBLICATION_APPROVAL.json').read_text(encoding='utf-8'))
required = ('clientSourcePublicationApproved', 'allRightsConfirmed', 'licenseApproved',
            'githubMfaVerified', 'signpathMfaVerified', 'signpathAccepted',
            'githubHostedVbaBuildApproved')
missing = [name for name in required if state.get(name) is not True]
if not (ROOT / 'LICENSE').exists():
    missing.append('active LICENSE file')
if os.environ.get('GITHUB_ACTIONS') == 'true' and os.environ.get('RUNNER_ENVIRONMENT') != 'github-hosted':
    missing.append('GitHub-hosted runner')
if missing:
    raise SystemExit('RELEASE BLOCKED: ' + ', '.join(missing))
print('Owner/onboarding gates recorded. Exact artifact tests and signature verification are still required.')
