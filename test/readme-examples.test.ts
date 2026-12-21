import { test } from 'node:test';
import assert from 'node:assert/strict';
import { verifyReadmeExamples } from '../scripts/verify-readme-examples.ts';

test(
  'every README example runs',
  () => {
    const result = verifyReadmeExamples();
    assert.equal(result.fail, 0, result.failures.join('\n'));
    assert.equal(result.cliFail, 0, result.failures.join('\n'));
    assert.ok(result.blocks > 0, 'no TypeScript blocks were checked');
    assert.ok(result.cli > 0, 'no CLI commands were checked');
  },
  { timeout: 10 * 60 * 1000 },
);
