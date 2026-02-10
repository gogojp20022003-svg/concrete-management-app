export function validateTruckCalculatorInputs(inputs) {
  const errors = {};

  const requiredVolume = Number(inputs.requiredVolume);
  if (!Number.isFinite(requiredVolume) || requiredVolume <= 0) {
    errors.requiredVolume = '必要数量は0より大きい値を入力してください。';
  }

  const truckCapacity = Number(inputs.truckCapacity);
  if (!Number.isFinite(truckCapacity) || truckCapacity <= 0) {
    errors.truckCapacity = '車両容量は0より大きい値を入力してください。';
  }

  const wasteFactor = Number(inputs.wasteFactor);
  if (!Number.isFinite(wasteFactor) || wasteFactor < 0 || wasteFactor > 100) {
    errors.wasteFactor = 'ロス率は0〜100%で入力してください。';
  }

  const trucksAvailable = Number(inputs.trucksAvailable);
  if (!Number.isInteger(trucksAvailable) || trucksAvailable <= 0) {
    errors.trucksAvailable = '利用可能台数は1以上の整数で入力してください。';
  }

  const cycleTimeMin = Number(inputs.cycleTimeMin);
  if (!Number.isFinite(cycleTimeMin) || cycleTimeMin <= 0) {
    errors.cycleTimeMin = 'サイクル時間は0より大きい値を入力してください。';
  }

  return errors;
}

function round2(value) {
  return Math.round(value * 100) / 100;
}

export function calculateTruckPlan(inputs) {
  const errors = validateTruckCalculatorInputs(inputs);
  if (Object.keys(errors).length > 0) {
    return { errors };
  }

  const requiredVolume = Number(inputs.requiredVolume);
  const truckCapacity = Number(inputs.truckCapacity);
  const wasteFactor = Number(inputs.wasteFactor);
  const trucksAvailable = Number(inputs.trucksAvailable);
  const cycleTimeMin = Number(inputs.cycleTimeMin);

  const adjustedVolume = requiredVolume * (1 + wasteFactor / 100);
  const normalizedAdjustedVolume = Number(adjustedVolume.toFixed(6));
  const plannedLoads = Math.ceil((normalizedAdjustedVolume - Number.EPSILON) / truckCapacity);

  // 保守的に「1回の搬入で完了させるために必要な台数」を requiredTrucks とする
  const requiredTrucks = plannedLoads;
  const buffer = trucksAvailable - requiredTrucks;

  const estimatedCycles = Math.ceil(plannedLoads / trucksAvailable);
  const estimatedDurationMin = estimatedCycles * cycleTimeMin;

  const schedule = [];
  let remainingLoads = plannedLoads;
  for (let cycle = 1; cycle <= estimatedCycles; cycle += 1) {
    const loadsThisCycle = Math.min(trucksAvailable, remainingLoads);
    remainingLoads -= loadsThisCycle;
    schedule.push({
      cycle,
      loads: loadsThisCycle,
      cumulativeLoads: plannedLoads - remainingLoads,
      etaMin: cycle * cycleTimeMin,
    });
  }

  return {
    inputs: {
      requiredVolume,
      truckCapacity,
      wasteFactor,
      trucksAvailable,
      cycleTimeMin,
    },
    adjustedVolume: round2(normalizedAdjustedVolume),
    plannedLoads,
    requiredTrucks,
    buffer,
    estimatedCycles,
    estimatedDurationMin,
    schedule,
    errors: {},
  };
}
