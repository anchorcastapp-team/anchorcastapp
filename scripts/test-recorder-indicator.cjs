'use strict';
// Offline tests; all credentials are synthetic. No cloud or microphone access.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { EventEmitter } = require('node:events');
const { requestSpeech } = require('../src/recording-branding');

for (const key of ['sk-ant-api03-TEST-ONLY', '  sk-ant-api03-TEST-ONLY  ', 'SK-ANT-TEST-ONLY']) {
  test('Anthropic key is rejected locally: ' + JSON.stringify(key.slice(0, 10)), async () => {
    let networkCalls = 0;
    await assert.rejects(requestSpeech({key, payload: {}, request() { networkCalls++; throw Error('unexpected network'); }}), e => {
      assert.match(e.message, /Claude \(Anthropic\)/);
      assert.match(e.message, /OpenAI API key/);
      assert.ok(!e.message.includes(key.trim()));
      return true;
    });
    assert.equal(networkCalls, 0);
  });
}

test('Valid OpenAI request keeps the established speech endpoint and payload', async () => {
  const payload = { model: 'gpt-4o-mini-tts', input: 'Synthetic test', voice: 'onyx', response_format: 'mp3' };
  let options, body;
  const bytes = Buffer.alloc(256, 1);
  const result = await requestSpeech({key: 'sk-TEST-ONLY', payload, request(o, callback) {
    options = o;
    const req = new EventEmitter(); req.setTimeout = () => {}; req.destroy = () => {};
    req.end = b => {
      body = b;
      queueMicrotask(() => {
        const res = new EventEmitter(); res.statusCode = 200;
        res.headers = {'content-type': 'audio/mpeg'}; res.destroy = () => {};
        callback(res); res.emit('data', bytes); res.emit('end');
      });
    };
    return req;
  }});
  assert.equal(options.hostname, 'api.openai.com');
  assert.equal(options.path, '/v1/audio/speech');
  assert.deepEqual(JSON.parse(body.toString()), payload);
  assert.deepEqual(result, bytes);
});

for (const key of ['', undefined, 'key\r\nHeader: injection']) {
  test('Invalid key never opens a speech connection: ' + JSON.stringify(key), async () => {
    let networkCalls = 0;
    await assert.rejects(requestSpeech({key, payload: {}, request() { networkCalls++; }}), /OpenAI API key/);
    assert.equal(networkCalls, 0);
  });
}

test('Recording settings explain Claude key limitation without enabling a fake provider', () => {
  const script = fs.readFileSync(path.join(__dirname, '../src/renderer/js/recording-branding-settings.js'), 'utf8');
  assert.match(script, /id="rbSpeechProviderNote"/);
  assert.match(script, /Voice audio provider: OpenAI/);
  assert.match(script, /Claude \(Anthropic\) API key cannot generate MP3/);
  assert.match(script, /Import audio for narration/);
  assert.doesNotMatch(script, /value="(?:claude|anthropic)"/);
});

test('Updated UI has a persistent recorder dot and explicit non-colour status', () => {
  const script = fs.readFileSync(path.join(__dirname, '../src/renderer/js/sermon-audio-ui.js'), 'utf8');
  assert.match(script, /recorder-indicator-v1/);
  assert.match(script, /launch\.replaceChildren\(recordDot, buttonText\)/);
  assert.match(script, /REC \$\{time\(s.seconds\)\}/);
  assert.match(script, /lastState !== s.state/);
  assert.doesNotMatch(script, /launch\.textContent\s*=/);
});

test('Theme-specific recording styles and motion preferences are included', () => {
  const css = fs.readFileSync(path.join(__dirname, '../src/renderer/css/sermon-audio.css'), 'utf8');
  assert.match(css, /#sermonAudioBtn\.sermon-audio-launch\.is-recording/);
  assert.match(css, /background:#521b29 !important/);
  assert.match(css, /sermon-record-pulse 1\.6s/);
  assert.match(css, /prefers-reduced-motion:reduce/);
  assert.match(css, /forced-colors:active/);
});
