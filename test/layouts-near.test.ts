import { expect, it } from 'vitest';
import { all } from './measure';

/** Every formula of 39 invented sheets typed over once, then two and three at a time. The typed number is close to the true result, as after a correction by hand. */
it('sheets the way people lay them out: numbers close to the true result, as after a correction by hand', () => {
  const s = all(true); console.log(s);
  expect({ falseAlarms: s.falseAlarms, wrong: s.wrong, extra: s.extra }).toEqual({ falseAlarms: [], wrong: [], extra: [] });
  // These two may only go down.
  expect(s.missed).toBeLessThanOrEqual(14); expect(s.missedTogether).toBeLessThanOrEqual(830);
}, 120_000);
