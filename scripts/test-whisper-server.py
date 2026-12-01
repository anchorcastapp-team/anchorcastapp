#!/usr/bin/env python3
"""Exercise the real HTTP server with a stub speech engine; no models/network download."""
import json
import pathlib
import queue
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request

ROOT = pathlib.Path(__file__).resolve().parent.parent
BOOTSTRAP = r'''
import sys, types, json, runpy, http.server
server_path, output_file, secret = sys.argv[1:]
faster = types.ModuleType('faster_whisper')
class FakeModel:
    def __init__(self, model, **kwargs):
        with open(output_file, 'w') as stream:
            json.dump({'model': model, **kwargs}, stream)
faster.WhisperModel = FakeModel
sys.modules['faster_whisper'] = faster
ct = types.ModuleType('ctranslate2')
ct.get_supported_compute_types = lambda device: {'float32'}
sys.modules['ctranslate2'] = ct
activate = http.server.HTTPServer.server_activate
def announce(self):
    activate(self)
    print('TEST_PORT:' + str(self.server_address[1]), flush=True)
http.server.HTTPServer.server_activate = announce
sys.argv = [server_path, '--port', '0', '--model', 'tiny.en', '--device', 'cpu', '--local-files-only']
if secret:
    sys.argv += ['--secret', secret]
runpy.run_path(server_path, run_name='__main__')
'''


class WhisperServerTests(unittest.TestCase):
    def start_server(self, secret):
        temp = tempfile.TemporaryDirectory(prefix='anchorcast-whisper-http-')
        self.addCleanup(temp.cleanup)
        output_file = pathlib.Path(temp.name) / 'model-options.json'
        process = subprocess.Popen(
            [sys.executable, '-I', '-B', '-u', '-c', BOOTSTRAP,
             str(ROOT / 'whisper_server.py'), str(output_file), secret],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
        )

        def cleanup():
            process.terminate()
            try:
                process.communicate(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.communicate(timeout=5)
        self.addCleanup(cleanup)
        lines = queue.Queue()
        def read_lines():
            for line in process.stdout:
                lines.put(line)
            lines.put(None)
        threading.Thread(target=read_lines, daemon=True).start()
        for _ in range(20):
            try:
                line = lines.get(timeout=5)
            except queue.Empty:
                self.fail('Fixture server startup timed out')
            if line is None:
                self.fail('Fixture server exited before announcing a port')
            if line.startswith('TEST_PORT:'):
                port = int(line.split(':')[1])
                return f'http://127.0.0.1:{port}/health', json.loads(output_file.read_text())
        self.fail('Server did not announce its port')

    def fetch(self, url, secret=None):
        headers = {} if secret is None else {'X-Whisper-Secret': secret}
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        try:
            with opener.open(urllib.request.Request(url, headers=headers), timeout=3) as response:
                return response.status, json.load(response)
        except urllib.error.HTTPError as error:
            return error.code, json.load(error)

    def test_health_requires_the_configured_instance_secret(self):
        url, options = self.start_server('this-instance-only')
        self.assertEqual(self.fetch(url)[0], 401)
        self.assertEqual(self.fetch(url, 'wrong-instance-key')[0], 401)
        status, body = self.fetch(url, 'this-instance-only')
        self.assertEqual(status, 200)
        self.assertEqual(body['status'], 'ok')
        self.assertEqual(body['model'], 'tiny.en')
        self.assertTrue(body['authenticated'])
        self.assertNotIn('this-instance-only', json.dumps(body))
        self.assertTrue(options['local_files_only'])
        self.assertEqual(options['compute_type'], 'float32')

    def test_manual_server_without_secret_keeps_legacy_health_behavior(self):
        url, _ = self.start_server('')
        status, body = self.fetch(url)
        self.assertEqual(status, 200)
        self.assertFalse(body['authenticated'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
