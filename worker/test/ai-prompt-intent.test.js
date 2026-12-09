import assert from 'node:assert/strict';
import test from 'node:test';
import { isConversationalPrompt } from '../../ai-prompt-intent.js';

test('routes greetings and general questions to conversation', () => {
  assert.equal(isConversationalPrompt('Hi'), true);
  assert.equal(isConversationalPrompt('What can you do?'), true);
  assert.equal(isConversationalPrompt('How do I make a presentation?'), true);
});

test('keeps explicit presentation requests on the generation path', () => {
  assert.equal(isConversationalPrompt('Create a 6-slide presentation about space'), false);
  assert.equal(isConversationalPrompt('Generate slides about renewable energy'), false);
});
