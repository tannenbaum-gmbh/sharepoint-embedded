import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const html = readFileSync(new URL('../docs/sharepoint-embedded-slides.html', import.meta.url), 'utf8');
const script = html.match(/<script>([\s\S]*?)<\/script>/i)[1];
new vm.Script(script);
const dataSource = script.slice(0, script.indexOf('    const slides ='));
const voiceSource = script.slice(script.indexOf('    const narrate ='), script.indexOf('    slides.forEach((slide, index) =>'));

function fixture({ supported = true } = {}) {
  const controls = new Map();
  function control(selector) {
    if (!controls.has(selector)) controls.set(selector, Object.assign(new EventTarget(), {
      value: selector === '#rate' ? '1' : '',
      disabled: false,
      checked: false,
      options: [],
      replaceChildren(...options) { this.options = options; },
      append(option) { this.options.push(option); }
    }));
    return controls.get(selector);
  }
  const calls = [];
  const timers = new Map();
  let timerId = 0;
  const speech = Object.assign(new EventTarget(), {
    getVoices: () => [{ voiceURI: 'local-en', name: 'Local English', lang: 'en-GB', localService: true }],
    speak: utterance => { calls.push(utterance); },
    cancel() {},
    pause() {},
    resume() {}
  });
  const window = Object.assign(new EventTarget(), { speechSynthesis: supported ? speech : undefined });
  const context = vm.createContext({
    window, Event, Option: function (text, value) { this.text = text; this.value = value; },
    document: { querySelector: control, querySelectorAll: () => [] },
    SpeechSynthesisUtterance: function (text) { this.text = text; },
    setTimeout(callback) { timers.set(++timerId, callback); return timerId; },
    clearTimeout(id) { timers.delete(id); },
    current: 0, readingView: false, sceneSteps: Array(21).fill(0),
    slides: Array(21).fill({}), selections: [],
    goTo(index) { context.current = index; },
    selectStep(index, step) { context.sceneSteps[index] = step; context.selections.push([index, step]); }
  });
  window.SpeechSynthesisUtterance = context.SpeechSynthesisUtterance;
  vm.runInContext(dataSource + voiceSource, context);
  return {
    context, control, calls, speech, timers,
    click(selector) { control(selector).dispatchEvent(new Event('click')); },
    run(source) { return vm.runInContext(source, context); }
  };
}

test('every slide diagram connects all explained objects without invalid or overlapping endpoints', () => {
  const { run } = fixture();
  const definitions = run('sceneDefinitions');
  assert.equal(definitions.length, (html.match(/<section class="slide"/g) || []).length);
  definitions.forEach((scene, index) => {
    const reached = new Set([0]);
    scene.edges.forEach(([from, to]) => {
      assert.ok(scene.nodes[from] && scene.nodes[to], `slide ${index + 1}: valid endpoints`);
      assert.notEqual(from, to);
      assert.notDeepEqual(Array.from(scene.nodes[from].slice(3, 5)), Array.from(scene.nodes[to].slice(3, 5)));
    });
    for (let pass = 0; pass < scene.nodes.length; pass++) {
      scene.edges.forEach(([from, to]) => {
        if (reached.has(from)) reached.add(to);
        if (reached.has(to)) reached.add(from);
      });
    }
    assert.equal(reached.size, scene.nodes.length, `slide ${index + 1}: no disconnected explanation`);
    scene.nodes.forEach(node => {
      assert.ok(run(`Boolean(iconPaths[${JSON.stringify(node[2])}])`), `slide ${index + 1}: drawable icon`);
      assert.ok(node[3] >= 13 && node[3] <= 87 && node[4] >= 20 && node[4] <= 80);
      assert.ok(node[5].trim(), `slide ${index + 1}: narration`);
    });
  });
});

test('voiceover requires a click, synchronizes steps, and does not advance slides by default', () => {
  const f = fixture();
  assert.equal(f.calls.length, 0);
  f.click('#narrate');
  assert.equal(f.calls.length, 1);
  assert.equal(f.control('#pause-voice').disabled, true);
  f.calls[0].onstart();
  assert.equal(f.control('#pause-voice').disabled, false);
  f.calls[0].onend();
  assert.equal(f.calls.length, 2);
  assert.equal(f.context.sceneSteps[0], 1);
  for (let index = 1; index < 4; index++) f.calls[index].onend();
  assert.equal(f.calls.length, 4);
  assert.equal(f.context.current, 0);
  assert.equal(f.run('voiceState'), 'idle');
});

test('pause resumes the active narration; stopping discards stale callbacks', () => {
  const f = fixture();
  f.click('#narrate');
  const old = f.calls[0];
  old.onstart();
  f.click('#pause-voice');
  assert.equal(f.run('voiceState'), 'paused');
  f.click('#pause-voice');
  assert.equal(f.run('voiceState'), 'playing');
  f.click('#stop-voice');
  old.onend();
  old.onerror({ error: 'interrupted' });
  assert.equal(f.calls.length, 1);
  assert.equal(f.run('voiceState'), 'idle');
  f.click('#narrate');
  old.onstart();
  assert.equal(f.run('voiceState'), 'starting');
});

test('pausing at a sentence boundary defers the next diagram step until resume', () => {
  const f = fixture();
  f.click('#narrate');
  f.calls[0].onstart();
  f.click('#pause-voice');
  f.calls[0].onend();
  assert.equal(f.calls.length, 1);
  assert.equal(f.context.sceneSteps[0], 0);
  f.click('#pause-voice');
  assert.equal(f.calls.length, 2);
  assert.equal(f.context.sceneSteps[0], 1);
});

test('optional continuation starts the next slide and stops at the last slide', () => {
  const f = fixture();
  f.control('#auto-next').checked = true;
  f.click('#narrate');
  for (let index = 0; index < 4; index++) f.calls[index].onend();
  assert.equal(f.context.current, 1);
  assert.equal(f.context.sceneSteps[1], 0);
  assert.equal(f.calls.length, 5);
  f.run('stopVoice(); current = 20; sceneSteps[20] = sceneDefinitions[20].nodes.length - 1; speakStep();');
  f.calls.at(-1).onend();
  assert.equal(f.context.current, 20);
  assert.equal(f.run('voiceState'), 'idle');
});

test('speech errors and missing engines surface the transcript fallback', () => {
  const f = fixture();
  f.click('#narrate');
  f.calls[0].onerror({ error: 'voice-unavailable' });
  assert.match(f.control('#voice-status').textContent, /voice-unavailable.*transcript/);
  assert.equal(f.run('voiceState'), 'idle');
  const unsupported = fixture({ supported: false });
  assert.equal(unsupported.control('#narrate').disabled, true);
  assert.equal(unsupported.control('#auto-next').disabled, true);
  assert.match(unsupported.control('#voice-status').textContent, /no speech synthesis/);
});

test('a speech engine that never starts times out without advancing the diagram', () => {
  const f = fixture();
  f.click('#narrate');
  [...f.timers.values()][0]();
  assert.equal(f.run('voiceState'), 'idle');
  assert.equal(f.context.sceneSteps[0], 0);
  assert.match(f.control('#voice-status').textContent, /did not start.*transcript/);
  f.calls[0].onend();
  assert.equal(f.calls.length, 1);
});

test('voice and speed changes stop the old utterance before applying settings on replay', () => {
  const f = fixture();
  f.click('#narrate');
  f.control('#voice').value = 'local-en';
  f.control('#voice').dispatchEvent(new Event('change'));
  f.control('#rate').value = '1.2';
  f.control('#rate').dispatchEvent(new Event('change'));
  assert.equal(f.run('voiceState'), 'idle');
  f.click('#narrate');
  assert.equal(f.calls.at(-1).voice.voiceURI, 'local-en');
  assert.equal(f.calls.at(-1).lang, 'en-GB');
  assert.equal(f.calls.at(-1).rate, 1.2);
});
