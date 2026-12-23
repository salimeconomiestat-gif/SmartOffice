import type { PolicySimulationInput, PolicySimulationResult, RegionalDevIndicator } from '../types/office';

/**
 * Pure transparent structural economic policy simulator.
 * Computes composite regional development score, gap-to-leading disparities,
 * and 3 scenario curves (Optimistic / Baseline / Pessimistic) with full equation disclosure.
 */
export function computeCompositeDevScore(r: RegionalDevIndicator): number {
  const growthScore = Math.max(0, Math.min(100, r.gdpGrowthPct * 12));
  const empScore = Math.max(0, Math.min(100, 100 - r.unemploymentPct * 3.2));
  const inflStability = Math.max(0, Math.min(100, 100 - Math.abs(r.inflationPct - 3.0) * 8));
  const digitalScore = Math.max(0, Math.min(100, r.digitalIndex));
  const invPerCapita = r.publicInvestmentM / Math.max(r.populationM, 0.25);
  const invScore = Math.max(0, Math.min(100, (invPerCapita / 550) * 100));

  return Number(
    (0.25 * growthScore + 0.25 * empScore + 0.25 * digitalScore + 0.15 * invScore + 0.1 * inflStability).toFixed(2)
  );
}

export function simulateNationalPolicy(
  regions: RegionalDevIndicator[],
  input: PolicySimulationInput
): PolicySimulationResult {
  const safeHorizon = Math.max(2, Math.min(8, Math.round(input.horizonYears || 5)));
  const invShock = Math.max(-30, Math.min(50, input.investmentDeltaPct));
  const taxShock = Math.max(-15, Math.min(15, input.taxRateDeltaPct));
  const digitalShock = Math.max(-20, Math.min(50, input.digitalSpendDeltaPct));

  // Transparent calibrated multipliers (reported explicitly to the user)
  const kInvestment = 0.045; // +10% public investment => +0.45 pp annual growth impulse (crowding-in assumption)
  const kTax = -0.06; // +5% tax burden => -0.30 pp growth drag
  const kDigital = 0.028; // +10% digital capex => +0.28 pp TFP / digitization dividend
  const okunCoeff = -0.38; // Okun's Law approximation: +1 pp GDP growth => -0.38 pp unemployment
  const phillipsPress = 0.14; // Demand-side inflation pass-through per 10% fiscal/investment expansion

  const baseScores = regions.map((r) => ({ region: r, score: computeCompositeDevScore(r) }));
  const maxScore = Math.max(...baseScores.map((s) => s.score), 1);

  const regionalSummary = baseScores.map(({ region, score }) => {
    const gapToLeading = Number((maxScore - score).toFixed(2));
    const catchupBonus = gapToLeading > 10 && invShock > 0 ? 0.15 * (invShock / 10) : 0;
    const growthDelta =
      invShock * kInvestment + taxShock * kTax + digitalShock * kDigital + catchupBonus;
    const simulatedGrowthPct = Number((region.gdpGrowthPct + growthDelta).toFixed(2));
    const projectedUnemploymentPct = Number(
      Math.max(2.5, region.unemploymentPct + growthDelta * okunCoeff).toFixed(2)
    );
    return {
      id: region.id,
      regionName: region.regionName,
      corridor: region.corridor,
      baseScore: score,
      gapToLeading,
      simulatedGrowthPct,
      projectedUnemploymentPct,
    };
  });

  const meanBaseGrowth =
    regions.reduce((acc, r) => acc + r.gdpGrowthPct, 0) / Math.max(regions.length, 1);
  const meanSimGrowth =
    regionalSummary.reduce((acc, r) => acc + r.simulatedGrowthPct, 0) /
    Math.max(regionalSummary.length, 1);
  const meanBaseUnemp =
    regions.reduce((acc, r) => acc + r.unemploymentPct, 0) / Math.max(regions.length, 1);
  const meanBaseInfl =
    regions.reduce((acc, r) => acc + r.inflationPct, 0) / Math.max(regions.length, 1);

  const meanGap =
    regionalSummary.reduce((acc, r) => acc + r.gapToLeading, 0) / Math.max(regionalSummary.length, 1);
  const gapVar =
    regionalSummary.reduce((acc, r) => acc + (r.gapToLeading - meanGap) ** 2, 0) /
    Math.max(regionalSummary.length, 1);

  const baseYear = new Date().getFullYear();
  const trajectory = [];
  for (let step = 0; step <= safeHorizon; step++) {
    const tWeight = step === 0 ? 0 : Math.min(1, 0.35 + step * 0.22);
    const baseline = Number((meanBaseGrowth + (step > 0 ? 0.08 * Math.min(step, 3) : 0)).toFixed(2));
    const policyCenter = meanBaseGrowth + (meanSimGrowth - meanBaseGrowth) * tWeight;
    const optimistic = Number((policyCenter + (step === 0 ? 0 : 0.75 + step * 0.12)).toFixed(2));
    const pessimistic = Number((policyCenter - (step === 0 ? 0 : 0.85 + step * 0.14)).toFixed(2));

    const growthSpread = policyCenter - meanBaseGrowth;
    const projectedUnemployment = Number(
      Math.max(2.5, meanBaseUnemp + growthSpread * okunCoeff * (step === 0 ? 0 : 1)).toFixed(2)
    );
    const projectedInflation = Number(
      Math.max(0.8, meanBaseInfl + (invShock / 10) * phillipsPress * tWeight).toFixed(2)
    );

    trajectory.push({
      year: baseYear + step,
      optimisticGdp: step === 0 ? Number(meanBaseGrowth.toFixed(2)) : optimistic,
      baselineGdp: step === 0 ? Number(meanBaseGrowth.toFixed(2)) : baseline,
      pessimisticGdp: step === 0 ? Number(meanBaseGrowth.toFixed(2)) : pessimistic,
      projectedUnemployment,
      projectedInflation,
    });
  }

  return {
    inputs: { ...input, horizonYears: safeHorizon },
    equations: [
      `Δg_r = ${kInvestment}·ΔInv(%) + (${kTax})·ΔTax(%) + ${kDigital}·ΔDigital(%) + CatchUp(Gap_r)`,
      `ΔUnemp_r = ${okunCoeff} · Δg_r   (Okun's Law regional sensitivity)`,
      `ΔInflation = ${phillipsPress} · (ΔInv(%) / 10)   (Demand-side pass-through)`,
      `CompositeScore_r = 0.25·Growth + 0.25·Emp + 0.25·Digital + 0.15·InvPerCapita + 0.10·PriceStability`,
    ],
    assumptions: [
      'Linearized fiscal & digital capital multipliers assume no sudden external commodity price shock.',
      'Lagging regions (Gap > 10 pts) receive a +0.15 pp convergence bonus per +10% targeted public investment.',
      'Scenario band assumes ±0.75–1.4 pp symmetric global macro demand variance over the forecast horizon.',
    ],
    limitations: [
      'Educational & decision-support policy simulation only — NOT a guaranteed macroeconomic forecast.',
      'Does not model exchange-rate pass-through, sovereign bond crowding-out, or informal labor elasticity.',
      'Regional scores depend directly on user-maintained SQLite indicators in national_dev_regions.',
    ],
    regionalSummary,
    trajectory,
    nationalAvgGrowth: Number(meanSimGrowth.toFixed(2)),
    nationalGapStdDev: Number(Math.sqrt(gapVar).toFixed(2)),
  };
}
