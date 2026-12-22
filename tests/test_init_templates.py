import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.parse import unquote, urlsplit

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import init_templates as init


class InitTemplates(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.base = Path(folder.name)
        self.target = self.base / 'templates'
        patcher = patch.object(init, 'TEMPLATES', self.target)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.files = {p.name: p.read_bytes() for p in (ROOT / 'templates').glob('*.potx')}
        self.assertEqual(len(self.files), 2)

    def respond(self, request, timeout):
        url = urlsplit(request.full_url)
        self.assertEqual(url.scheme, 'https')
        self.assertIn(url.hostname, ('raw.githubusercontent.com', 'api.github.com'))
        self.assertIn('v3.2.0', request.full_url)
        self.assertGreater(timeout, 0)
        return io.BytesIO(self.files[unquote(url.path.rsplit('/', 1)[1])])

    def test_install_and_reuse_offline(self):
        with patch.object(init, 'urlopen', side_effect=self.respond) as get:
            init.ensure_templates()
            self.assertEqual(get.call_count, 2)
        self.assertEqual({p.name: p.read_bytes() for p in self.target.iterdir()}, self.files)
        with patch.object(init, 'urlopen', side_effect=AssertionError('unexpected network')):
            init.ensure_templates()

    def test_only_fetch_missing_file_and_retry_via_github_api(self):
        self.target.mkdir()
        name, data = next(iter(self.files.items()))
        (self.target / name).write_bytes(data)

        def blocked(request, timeout):
            if urlsplit(request.full_url).hostname == 'raw.githubusercontent.com':
                raise OSError('offline')
            self.assertEqual(request.get_header('Accept'), 'application/vnd.github.raw+json')
            return self.respond(request, timeout)

        with patch.object(init, 'urlopen', side_effect=blocked) as get:
            init.ensure_templates()
            self.assertEqual(get.call_count, 2)
        self.assertEqual({p.name: p.read_bytes() for p in self.target.iterdir()}, self.files)

    def test_invalid_response_never_becomes_a_template(self):
        with patch.object(init, 'urlopen', side_effect=lambda *a, **kw: io.BytesIO(b'<html>')):
            with self.assertRaisesRegex(ValueError, 'SHA-256'):
                init.ensure_templates()
        self.assertFalse(list(self.target.glob('*')))

    def test_no_overwrite_of_local_changes(self):
        self.target.mkdir()
        for name in self.files:
            (self.target / name).write_bytes(b'user file')
        with patch.object(init, 'urlopen', side_effect=AssertionError('unexpected network')):
            with self.assertRaisesRegex(ValueError, 'SHA-256'):
                init.ensure_templates()
        self.assertTrue(all(p.read_bytes() == b'user file' for p in self.target.iterdir()))

    def test_network_failure_does_not_consume_a_delivery_attempt(self):
        import deliver
        outline = self.base / 'outline.json'
        outline.write_text('{"slides":[]}', encoding='utf-8')
        with patch.object(init, 'urlopen', side_effect=OSError('offline')):
            with self.assertRaisesRegex(ValueError, 'GitHub'):
                deliver.run('A', outline, self.base / 'job')
        self.assertFalse((self.base / 'job').exists())
        self.assertFalse(list(self.base.glob('.ctut-*')))
