import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';

const rulesSource = fs.readFileSync('firestore.rules', 'utf8');

test('Firestore rules enforce Eight Pillars invariants', () => {
  assert.match(rulesSource, /rules_version\s*=\s*'2'/);
  assert.match(rulesSource, /match \/{document=\*\*}\s*\{\s*allow read, write: if false;\s*\}/);
  assert.match(rulesSource, /request\.auth\.token\.email_verified == true/);
  assert.match(rulesSource, /function isValidId\(id\)/);
  assert.match(rulesSource, /allow list: if false;/);
  assert.match(rulesSource, /resource\.data\.ownerId == request\.auth\.uid/);
  assert.match(rulesSource, /isValidMasterMeta\(incoming\(\), userId\)/);
  assert.match(rulesSource, /isValidMasterChunk\(incoming\(\), userId\)/);
  assert.match(rulesSource, /isValidMasterFileChunk\(incoming\(\), userId\)/);
  assert.match(rulesSource, /isValidQcSettings\(incoming\(\), userId\)/);
  assert.match(rulesSource, /tvcDurationToleranceSec/);
  assert.match(rulesSource, /isValidTeamPasscode\(incoming\(\), userId\)/);
  assert.match(rulesSource, /isOwnerAdmin\(\)/);
  assert.match(rulesSource, /affectedKeys\(\)\.hasOnly\(/);
  assert.match(rulesSource, /incoming\(\)\.createdAt == request\.time/);
  assert.match(rulesSource, /incoming\(\)\.updatedAt == request\.time/);
});
