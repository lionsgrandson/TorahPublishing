import copy
import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from release_gate import blockers, COMMON


class ReleaseGateTests(unittest.TestCase):
    def setUp(self):
        self.state = {key: True for key in COMMON + ('productionReleaseApproved', 'signingEnvironmentProtectionVerified', 'vbaSigningRouteApproved')}
        self.profile = dict(enabled=True, identityVerified=True, mfaVerified=True, buildRouteApproved=True,
                            expectedSubject='CN=Fixture only', expectedCertificateSha256='a' * 64)
        self.policy = {'providers': {p: copy.deepcopy(self.profile) for p in
            ('commercial-ov', 'certum-oss', 'azure-artifact-signing', 'signpath-foundation', 'other')}}

    def test_commercial_routes_do_not_require_signpath_acceptance(self):
        for provider in ('commercial-ov', 'certum-oss', 'azure-artifact-signing', 'other'):
            self.assertEqual(blockers(self.state, self.policy, provider, environment={}), [])

    def test_foundation_requires_its_own_acceptance_and_hosted_origin(self):
        missing = blockers(self.state, self.policy, 'signpath-foundation', environment={})
        self.assertIn('signpathAccepted', missing)
        self.assertIn('githubHostedVbaBuildApproved', missing)
        self.assertGreater(len(missing), 3)

    def test_every_common_gate_remains_required_even_for_diagnostics(self):
        for key in COMMON:
            state = self.state | {key: False}
            self.assertIn(key, blockers(state, self.policy, None, diagnostic=True))

    def test_diagnostics_do_not_require_or_claim_signing(self):
        self.assertEqual(blockers(self.state, {}, None, diagnostic=True), [])

    def test_production_requires_explicit_provider(self):
        self.assertTrue(blockers(self.state, self.policy, None))

    def test_provider_flags_and_publisher_cannot_be_omitted(self):
        for key in self.profile:
            policy = copy.deepcopy(self.policy)
            policy['providers']['commercial-ov'][key] = None
            self.assertTrue(blockers(self.state, policy, 'commercial-ov'))

    def test_production_approval_and_vba_route_are_independent_requirements(self):
        for key in ('productionReleaseApproved', 'signingEnvironmentProtectionVerified', 'vbaSigningRouteApproved'):
            self.assertIn(key, blockers(self.state | {key: False}, self.policy, 'commercial-ov'))


if __name__ == '__main__':
    unittest.main()
