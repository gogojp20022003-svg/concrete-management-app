import test from 'node:test';
import assert from 'node:assert/strict';
import { calculateTruckPlan, validateTruckCalculatorInputs } from './truckCalculator.js';

test('validateTruckCalculatorInputs catches invalid values', () => {
  const errors = validateTruckCalculatorInputs({
    requiredVolume: 0,
    truckCapacity: -1,
    wasteFactor: 120,
    trucksAvailable: 0,
    cycleTimeMin: -10,
  });

  assert.ok(errors.requiredVolume);
  assert.ok(errors.truckCapacity);
  assert.ok(errors.wasteFactor);
  assert.ok(errors.trucksAvailable);
  assert.ok(errors.cycleTimeMin);
});

test('calculateTruckPlan returns expected derived values', () => {
  const result = calculateTruckPlan({
    requiredVolume: 100,
    truckCapacity: 5,
    wasteFactor: 10,
    trucksAvailable: 4,
    cycleTimeMin: 60,
  });

  assert.deepEqual(result.errors, {});
  assert.equal(result.adjustedVolume, 110);
  assert.equal(result.plannedLoads, 22);
  assert.equal(result.requiredTrucks, 22);
  assert.equal(result.buffer, -18);
  assert.equal(result.estimatedCycles, 6);
  assert.equal(result.estimatedDurationMin, 360);
  assert.equal(result.schedule.length, 6);
  assert.deepEqual(result.schedule[0], { cycle: 1, loads: 4, cumulativeLoads: 4, etaMin: 60 });
  assert.deepEqual(result.schedule.at(-1), { cycle: 6, loads: 2, cumulativeLoads: 22, etaMin: 360 });
});

test('calculateTruckPlan returns errors when input is invalid', () => {
  const result = calculateTruckPlan({
    requiredVolume: '',
    truckCapacity: 4,
    wasteFactor: 5,
    trucksAvailable: 3,
    cycleTimeMin: 45,
  });

  assert.ok(result.errors.requiredVolume);
});
