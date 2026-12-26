import { expect, it } from 'vitest';
import { all } from './measure';

/** Every formula of 39 invented sheets typed over once, then two and three at a time. The typed number is far from it. */
it('sheets the way people lay them out: numbers far from it', () => {
  const s = all(false); console.log(s);
  expect({ falseAlarms: s.falseAlarms, wrong: s.wrong, extra: s.extra }).toEqual({ falseAlarms: [], wrong: [], extra: [] });
  // These two may only go down.
  expect(s.missed).toBeLessThanOrEqual(255); expect(s.missedTogether).toBeLessThanOrEqual(1570);
}, 120_000);
