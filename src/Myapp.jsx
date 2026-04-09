import React, { useState, useRef, useMemo } from "react";
import * as XLSX from "xlsx";

/* ============================================================
   MCDM PRO + MOO v3 — Combined Application
   Phase 1: MOO (10 algorithms)
   Phase 2: MCDM (8 methods)
   ============================================================ */

/* ===== Color Palette ===== */
const P = {
  bg: "#05080f",
  sf: "#0c1322",
  cd: "#111b2e",
  cy: "#22d3ee",
  vi: "#a78bfa",
  gn: "#34d399",
  rd: "#f87171",
  tx: "#e2e8f0",
  dm: "#94a3b8",
  mt: "#475569",
  bd: "#1e293b",
  or: "#fbbf24",
  pk: "#f472b6",
  bl: "#3b82f6",
  tl: "#2dd4bf",
};
const RC = [
  "#34d399",
  "#22d3ee",
  "#fbbf24",
  "#f87171",
  "#a78bfa",
  "#f472b6",
  "#fb923c",
  "#38bdf8",
  "#4ade80",
  "#e879f9",
  "#818cf8",
  "#2dd4bf",
  "#facc15",
  "#fb7185",
  "#c084fc",
];

/* Algorithm color map */
const ALGO_COLORS = {
  "NSGA-II": "#22d3ee",
  MOPSO: "#a78bfa",
  "MOEA/D": "#fbbf24",
  MOGWO: "#f87171",
  MOACO: "#34d399",
  MOEHO: "#f472b6",
  MODE: "#fb923c",
  MOSA: "#38bdf8",
  MOWOA: "#4ade80",
  MOABC: "#e879f9",
  merged: "#94a3b8",
};

/* ===== MCDM Engine ===== */
function norm(X, t) {
  return X.map((row) =>
    row.map((v, j) => {
      const col = X.map((r) => r[j]);
      return t[j] === "b" ? v / Math.max(...col) : Math.min(...col) / v;
    })
  );
}
function runSAW(X, w, t) {
  const R = norm(X, t);
  return {
    sc: R.map((r) => r.reduce((s, v, j) => s + v * w[j], 0)),
    id: "SAW",
    name: "Simple Additive Weighting",
  };
}
function runWPM(X, w, t) {
  const R = norm(X, t);
  return {
    sc: R.map((r) => r.reduce((s, v, j) => s * Math.pow(v, w[j]), 1)),
    id: "WPM",
    name: "Weighted Product Method",
  };
}
function runTOPSIS(X, w, t) {
  const n = X[0].length;
  const nf = Array(n)
    .fill(0)
    .map((_, j) => Math.sqrt(X.reduce((s, r) => s + r[j] ** 2, 0)));
  const V = X.map((r) => r.map((v, j) => (v / nf[j]) * w[j]));
  const ip = Array(n)
    .fill(0)
    .map((_, j) => {
      const c = V.map((r) => r[j]);
      return t[j] === "b" ? Math.max(...c) : Math.min(...c);
    });
  const an = Array(n)
    .fill(0)
    .map((_, j) => {
      const c = V.map((r) => r[j]);
      return t[j] === "b" ? Math.min(...c) : Math.max(...c);
    });
  const dp = V.map((r) =>
    Math.sqrt(r.reduce((s, v, j) => s + (v - ip[j]) ** 2, 0))
  );
  const dn = V.map((r) =>
    Math.sqrt(r.reduce((s, v, j) => s + (v - an[j]) ** 2, 0))
  );
  return {
    sc: dp.map((d, i) => dn[i] / (d + dn[i] + 1e-15)),
    id: "TOPSIS",
    name: "TOPSIS",
  };
}
function runVIKOR(X, w, t) {
  const n = X[0].length;
  const fb = Array(n)
    .fill(0)
    .map((_, j) => {
      const c = X.map((r) => r[j]);
      return t[j] === "b" ? Math.max(...c) : Math.min(...c);
    });
  const fw = Array(n)
    .fill(0)
    .map((_, j) => {
      const c = X.map((r) => r[j]);
      return t[j] === "b" ? Math.min(...c) : Math.max(...c);
    });
  const S = X.map((r) =>
    r.reduce(
      (s, v, j) =>
        s + (w[j] * Math.abs(fb[j] - v)) / (Math.abs(fb[j] - fw[j]) + 1e-10),
      0
    )
  );
  const R = X.map((r) =>
    Math.max(
      ...r.map(
        (v, j) =>
          (w[j] * Math.abs(fb[j] - v)) / (Math.abs(fb[j] - fw[j]) + 1e-10)
      )
    )
  );
  const Q = S.map(
    (s, i) =>
      (0.5 * (s - Math.min(...S))) / (Math.max(...S) - Math.min(...S) + 1e-10) +
      (0.5 * (R[i] - Math.min(...R))) /
        (Math.max(...R) - Math.min(...R) + 1e-10)
  );
  return { sc: Q.map((q) => 1 - q), id: "VIKOR", name: "VIKOR" };
}
function runCOPRAS(X, w, t) {
  const cs = X[0].map((_, j) => X.reduce((s, r) => s + r[j], 0));
  const D = X.map((r) => r.map((v, j) => (v / cs[j]) * w[j]));
  const Sp = D.map((r) => r.reduce((s, v, j) => (t[j] === "b" ? s + v : s), 0));
  const Sm = D.map((r) => r.reduce((s, v, j) => (t[j] === "c" ? s + v : s), 0));
  const sS = Sm.reduce((a, b) => a + b, 0);
  const sI = Sm.reduce((a, b) => a + 1 / (b + 1e-10), 0);
  const Q = Sp.map((sp, i) => sp + sS / (Sm[i] * sI + 1e-10));
  return {
    sc: Q.map((q) => (q / Math.max(...Q)) * 100),
    id: "COPRAS",
    name: "COPRAS",
  };
}
function runMOORA(X, w, t) {
  const nf = X[0].map((_, j) =>
    Math.sqrt(X.reduce((s, r) => s + r[j] ** 2, 0))
  );
  const R = X.map((r) => r.map((v, j) => v / nf[j]));
  return {
    sc: R.map((r) =>
      r.reduce((s, v, j) => (t[j] === "b" ? s + w[j] * v : s - w[j] * v), 0)
    ),
    id: "MOORA",
    name: "MOORA",
  };
}
function runWASPAS(X, w, t) {
  const R = norm(X, t);
  const wsm = R.map((r) => r.reduce((s, v, j) => s + v * w[j], 0));
  const wpm = R.map((r) => r.reduce((s, v, j) => s * Math.pow(v, w[j]), 1));
  return {
    sc: wsm.map((q, i) => 0.5 * q + 0.5 * wpm[i]),
    id: "WASPAS",
    name: "WASPAS",
  };
}
function runCODAS(X, w, t) {
  const m = X.length;
  const R = norm(X, t);
  const V = R.map((r) => r.map((v, j) => v * w[j]));
  const ns = V[0].map((_, j) => Math.min(...V.map((r) => r[j])));
  const E = V.map((r) =>
    Math.sqrt(r.reduce((s, v, j) => s + (v - ns[j]) ** 2, 0))
  );
  const T = V.map((r) => r.reduce((s, v, j) => s + Math.abs(v - ns[j]), 0));
  const H = Array(m)
    .fill(null)
    .map((_, i) =>
      Array(m)
        .fill(0)
        .map((_, k) => {
          const psi = Math.abs(E[i] - E[k]) < 0.02 ? 1 : 0;
          return E[i] - E[k] + psi * (T[i] - T[k]);
        })
    );
  return {
    sc: H.map((r) => r.reduce((a, b) => a + b, 0)),
    id: "CODAS",
    name: "CODAS",
  };
}

function runAllMCDM(X, w, t) {
  return [
    runSAW,
    runWPM,
    runTOPSIS,
    runVIKOR,
    runCOPRAS,
    runMOORA,
    runWASPAS,
    runCODAS,
  ].map((fn) => {
    const r = fn(X, w, t);
    const sorted = r.sc.map((s, i) => ({ s, i })).sort((a, b) => b.s - a.s);
    const ranks = Array(r.sc.length).fill(0);
    sorted.forEach((item, rank) => {
      ranks[item.i] = rank + 1;
    });
    return { ...r, ranks };
  });
}

/* ===== MOO Core Utilities ===== */
function dominates(a, b, dirs) {
  let dominated = false;
  for (let i = 0; i < a.length; i++) {
    const better = dirs[i] === "max" ? a[i] > b[i] : a[i] < b[i];
    const worse = dirs[i] === "max" ? a[i] < b[i] : a[i] > b[i];
    if (worse) return false;
    if (better) dominated = true;
  }
  return dominated;
}

function nonDominatedSort(pop, dirs) {
  const n = pop.length;
  if (n === 0) return [];
  const S = Array(n)
    .fill(null)
    .map(() => []);
  const nDom = Array(n).fill(0);
  const fronts = [[]];
  for (let p = 0; p < n; p++) {
    for (let q = 0; q < n; q++) {
      if (p === q) continue;
      if (dominates(pop[p].obj, pop[q].obj, dirs)) S[p].push(q);
      else if (dominates(pop[q].obj, pop[p].obj, dirs)) nDom[p]++;
    }
    if (nDom[p] === 0) {
      pop[p].rank = 0;
      fronts[0].push(p);
    }
  }
  let fi = 0;
  while (fronts[fi] && fronts[fi].length > 0) {
    const next = [];
    for (const p of fronts[fi]) {
      for (const q of S[p]) {
        nDom[q]--;
        if (nDom[q] === 0) {
          pop[q].rank = fi + 1;
          next.push(q);
        }
      }
    }
    if (next.length > 0) {
      fi++;
      fronts.push(next);
    } else break;
  }
  return fronts.filter((f) => f.length > 0);
}

function crowdingDistance(pop, front) {
  const l = front.length;
  for (const idx of front) pop[idx].cd = 0;
  if (l <= 2) {
    for (const idx of front) pop[idx].cd = Infinity;
    return;
  }
  const nObj = pop[front[0]].obj.length;
  for (let m = 0; m < nObj; m++) {
    const sorted = [...front].sort((a, b) => pop[a].obj[m] - pop[b].obj[m]);
    pop[sorted[0]].cd = Infinity;
    pop[sorted[l - 1]].cd = Infinity;
    const range = pop[sorted[l - 1]].obj[m] - pop[sorted[0]].obj[m] || 1e-10;
    for (let i = 1; i < l - 1; i++) {
      pop[sorted[i]].cd +=
        (pop[sorted[i + 1]].obj[m] - pop[sorted[i - 1]].obj[m]) / range;
    }
  }
}

function rand(lo, hi) {
  return lo + Math.random() * (hi - lo);
}
function clamp(v, lo, hi) {
  return Math.max(lo, Math.min(hi, v));
}

/* Precompute bounds and ranges for fast nearest-neighbor lookup */
function makeBounds(data, vars) {
  return vars.map((v) => {
    const vals = data.map((r) => r[v]);
    const mn = Math.min(...vals),
      mx = Math.max(...vals);
    return { min: mn, max: mx, range: mx - mn || 1 };
  });
}

function nearestNeighbor(data, vars, bounds, x) {
  let bestDist = Infinity,
    bestIdx = 0;
  for (let i = 0; i < data.length; i++) {
    let d = 0;
    for (let j = 0; j < vars.length; j++) {
      d += ((data[i][vars[j]] - x[j]) / bounds[j].range) ** 2;
    }
    if (d < bestDist) {
      bestDist = d;
      bestIdx = i;
    }
  }
  return data[bestIdx];
}

function evaluate(data, vars, objs, bounds, x) {
  const row = nearestNeighbor(data, vars, bounds, x);
  return objs.map((o) => row[o]);
}

/* Seed population from data + random fill */
function seedPop(data, vars, objs, bounds, size) {
  const pop = [];
  for (let i = 0; i < Math.min(data.length, size); i++) {
    const x = vars.map((v) => data[i][v]);
    const obj = objs.map((o) => data[i][o]);
    pop.push({ x, obj, rank: 0, cd: 0 });
  }
  while (pop.length < size) {
    const x = vars.map((_, j) => rand(bounds[j].min, bounds[j].max));
    const obj = evaluate(data, vars, objs, bounds, x);
    pop.push({ x, obj, rank: 0, cd: 0 });
  }
  return pop;
}

function extractPareto(pop, dirs) {
  pop.forEach((p) => {
    p.rank = 0;
    p.cd = 0;
  });
  nonDominatedSort(pop, dirs);
  return pop.filter((a) => a.rank === 0);
}

/* ====== 1. NSGA-II ====== */
function runNSGAII(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  let pop = seedPop(data, vars, objs, bounds, popSize);
  nonDominatedSort(pop, dirs);

  for (let gen = 0; gen < maxGen; gen++) {
    const offspring = [];
    for (let i = 0; i < popSize; i++) {
      const p1 = pop[Math.floor(Math.random() * popSize)];
      const p2 = pop[Math.floor(Math.random() * popSize)];
      const parent =
        p1.rank < p2.rank ||
        (p1.rank === p2.rank && (p1.cd || 0) > (p2.cd || 0))
          ? p1
          : p2;
      const x = parent.x.map((v, j) => {
        const mut = bounds[j].range * 0.1 * (1 - gen / maxGen);
        return clamp(
          v + (Math.random() - 0.5) * 2 * mut,
          bounds[j].min,
          bounds[j].max
        );
      });
      const obj = evaluate(data, vars, objs, bounds, x);
      offspring.push({ x, obj, rank: 0, cd: 0 });
    }
    const combined = [...pop, ...offspring];
    const fronts = nonDominatedSort(combined, dirs);
    pop = [];
    for (const front of fronts) {
      crowdingDistance(combined, front);
      if (pop.length + front.length <= popSize) {
        pop.push(...front.map((i) => combined[i]));
      } else {
        const remaining = popSize - pop.length;
        const sorted = [...front].sort(
          (a, b) => (combined[b].cd || 0) - (combined[a].cd || 0)
        );
        pop.push(...sorted.slice(0, remaining).map((i) => combined[i]));
        break;
      }
    }
  }
  return extractPareto(pop, dirs);
}

/* ====== 2. MOPSO ====== */
function runMOPSO(data, vars, objs, dirs, swarmSize, maxIter) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  let particles = seedPop(data, vars, objs, bounds, swarmSize).map((p) => ({
    ...p,
    vel: Array(nVar).fill(0),
    pBest: { x: [...p.x], obj: [...p.obj] },
  }));

  let archive = particles.map((p) => ({
    x: [...p.x],
    obj: [...p.obj],
    rank: 0,
    cd: 0,
  }));
  archive = extractPareto(archive, dirs);

  for (let iter = 0; iter < maxIter; iter++) {
    const w = 0.4 + 0.5 * (1 - iter / maxIter);
    for (let i = 0; i < swarmSize; i++) {
      const gBest = archive[Math.floor(Math.random() * archive.length)];
      const r1 = Math.random(),
        r2 = Math.random();
      for (let j = 0; j < nVar; j++) {
        particles[i].vel[j] =
          w * particles[i].vel[j] +
          1.5 * r1 * (particles[i].pBest.x[j] - particles[i].x[j]) +
          1.5 * r2 * (gBest.x[j] - particles[i].x[j]);
        particles[i].x[j] = clamp(
          particles[i].x[j] + particles[i].vel[j],
          bounds[j].min,
          bounds[j].max
        );
      }
      particles[i].obj = evaluate(data, vars, objs, bounds, particles[i].x);
      if (
        dominates(particles[i].obj, particles[i].pBest.obj, dirs) ||
        (!dominates(particles[i].pBest.obj, particles[i].obj, dirs) &&
          Math.random() < 0.5)
      ) {
        particles[i].pBest = {
          x: [...particles[i].x],
          obj: [...particles[i].obj],
        };
      }
    }
    const all = [
      ...archive,
      ...particles.map((p) => ({
        x: [...p.x],
        obj: [...p.obj],
        rank: 0,
        cd: 0,
      })),
    ];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ====== 3. MOEA/D ====== */
function runMOEAD(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nObj = objs.length,
    nVar = vars.length;
  const wts = [];
  if (nObj === 2) {
    for (let i = 0; i < popSize; i++)
      wts.push([i / (popSize - 1), 1 - i / (popSize - 1)]);
  } else {
    for (let i = 0; i < popSize; i++) {
      const w = Array(nObj)
        .fill(0)
        .map(() => Math.random());
      const s = w.reduce((a, b) => a + b, 0);
      wts.push(w.map((v) => v / s));
    }
  }
  const N = wts.length,
    T = Math.min(20, Math.floor(N / 2));
  const neighbors = wts.map((w, i) => {
    const dists = wts.map((w2, j) => ({
      j,
      d: Math.sqrt(w.reduce((s, v, k) => s + (v - w2[k]) ** 2, 0)),
    }));
    dists.sort((a, b) => a.d - b.d);
    return dists.slice(0, T).map((x) => x.j);
  });
  let pop = seedPop(data, vars, objs, bounds, N);
  const zStar = Array(nObj)
    .fill(0)
    .map((_, k) => {
      const vals = pop.map((p) => p.obj[k]);
      return dirs[k] === "max" ? Math.max(...vals) : Math.min(...vals);
    });
  function tche(ov, w) {
    return Math.max(
      ...ov.map((f, k) => {
        const diff = dirs[k] === "max" ? zStar[k] - f : f - zStar[k];
        return (w[k] || 1e-4) * Math.abs(diff);
      })
    );
  }
  for (let gen = 0; gen < maxGen; gen++) {
    for (let i = 0; i < N; i++) {
      const k = neighbors[i][Math.floor(Math.random() * T)];
      const l = neighbors[i][Math.floor(Math.random() * T)];
      const x = pop[k].x.map((v, j) => {
        const child = v + (Math.random() - 0.5) * (pop[k].x[j] - pop[l].x[j]);
        const mut = bounds[j].range * 0.05 * (Math.random() < 0.1 ? 1 : 0);
        return clamp(
          child + (Math.random() - 0.5) * mut,
          bounds[j].min,
          bounds[j].max
        );
      });
      const obj = evaluate(data, vars, objs, bounds, x);
      for (let k2 = 0; k2 < nObj; k2++) {
        if (dirs[k2] === "max") zStar[k2] = Math.max(zStar[k2], obj[k2]);
        else zStar[k2] = Math.min(zStar[k2], obj[k2]);
      }
      for (const j of neighbors[i]) {
        if (tche(obj, wts[j]) < tche(pop[j].obj, wts[j]))
          pop[j] = { x: [...x], obj: [...obj], rank: 0, cd: 0 };
      }
    }
  }
  return extractPareto(pop, dirs);
}

/* ====== 4. MOGWO (Multi-Objective Grey Wolf Optimizer) ====== */
function runMOGWO(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  let pop = seedPop(data, vars, objs, bounds, popSize);
  let archive = extractPareto([...pop.map((p) => ({ ...p }))], dirs);

  for (let gen = 0; gen < maxGen; gen++) {
    const a = 2 - 2 * (gen / maxGen); // linearly decreasing from 2 to 0
    // pick alpha, beta, delta from archive
    const alpha =
      archive[Math.floor(Math.random() * Math.min(archive.length, 3))];
    const beta = archive[Math.floor(Math.random() * archive.length)];
    const delta = archive[Math.floor(Math.random() * archive.length)];

    for (let i = 0; i < popSize; i++) {
      const x = Array(nVar).fill(0);
      for (let j = 0; j < nVar; j++) {
        const A1 = 2 * a * Math.random() - a,
          C1 = 2 * Math.random();
        const A2 = 2 * a * Math.random() - a,
          C2 = 2 * Math.random();
        const A3 = 2 * a * Math.random() - a,
          C3 = 2 * Math.random();
        const X1 = alpha.x[j] - A1 * Math.abs(C1 * alpha.x[j] - pop[i].x[j]);
        const X2 = beta.x[j] - A2 * Math.abs(C2 * beta.x[j] - pop[i].x[j]);
        const X3 = delta.x[j] - A3 * Math.abs(C3 * delta.x[j] - pop[i].x[j]);
        x[j] = clamp((X1 + X2 + X3) / 3, bounds[j].min, bounds[j].max);
      }
      const obj = evaluate(data, vars, objs, bounds, x);
      pop[i] = { x, obj, rank: 0, cd: 0 };
    }
    const all = [
      ...archive.map((p) => ({ ...p, rank: 0, cd: 0 })),
      ...pop.map((p) => ({ ...p, rank: 0, cd: 0 })),
    ];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ====== 5. MOACO (Multi-Objective Ant Colony Optimization) ====== */
function runMOACO(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  let archive = seedPop(data, vars, objs, bounds, popSize);
  archive = extractPareto(archive, dirs);
  const evapRate = 0.1;

  for (let gen = 0; gen < maxGen; gen++) {
    const ants = [];
    for (let i = 0; i < popSize; i++) {
      // pick a solution from archive probabilistically
      const guide = archive[Math.floor(Math.random() * archive.length)];
      const sigma = bounds.map(
        (b) => b.range * (0.5 * (1 - gen / maxGen) + 0.01)
      );
      const x = guide.x.map((v, j) => {
        // Gaussian perturbation around guide solution
        const gauss =
          v +
          sigma[j] *
            (Math.random() + Math.random() + Math.random() - 1.5) *
            0.8165;
        return clamp(gauss, bounds[j].min, bounds[j].max);
      });
      const obj = evaluate(data, vars, objs, bounds, x);
      ants.push({ x, obj, rank: 0, cd: 0 });
    }
    const all = [...archive.map((p) => ({ ...p, rank: 0, cd: 0 })), ...ants];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ====== 6. MOEHO (Multi-Objective Elephant Herding Optimization) ====== */
function runMOEHO(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  const nClans = Math.max(2, Math.floor(popSize / 10));
  const clanSize = Math.floor(popSize / nClans);

  let pop = seedPop(data, vars, objs, bounds, nClans * clanSize);
  let archive = extractPareto([...pop.map((p) => ({ ...p }))], dirs);

  for (let gen = 0; gen < maxGen; gen++) {
    const alpha = 0.5,
      beta = 0.1;
    // clan updating
    for (let c = 0; c < nClans; c++) {
      const start = c * clanSize,
        end = start + clanSize;
      // matriarch = best in clan (from archive or first non-dominated)
      const matriarch = archive[Math.floor(Math.random() * archive.length)];
      for (let i = start; i < end; i++) {
        const x = pop[i].x.map((v, j) => {
          const newVal = v + alpha * (matriarch.x[j] - v) * Math.random();
          return clamp(newVal, bounds[j].min, bounds[j].max);
        });
        pop[i].obj = evaluate(data, vars, objs, bounds, x);
        pop[i].x = x;
      }
      // separating operator: worst elephant gets random position
      const worst = start + Math.floor(Math.random() * clanSize);
      pop[worst].x = vars.map((_, j) => rand(bounds[j].min, bounds[j].max));
      pop[worst].obj = evaluate(data, vars, objs, bounds, pop[worst].x);
    }
    pop.forEach((p) => {
      p.rank = 0;
      p.cd = 0;
    });
    const all = [
      ...archive.map((p) => ({ ...p, rank: 0, cd: 0 })),
      ...pop.map((p) => ({ ...p })),
    ];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ====== 7. MODE (Multi-Objective Differential Evolution) ====== */
function runMODE(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length,
    F = 0.8,
    CR = 0.9;
  let pop = seedPop(data, vars, objs, bounds, popSize);

  for (let gen = 0; gen < maxGen; gen++) {
    const newPop = [];
    for (let i = 0; i < popSize; i++) {
      let r1, r2, r3;
      do {
        r1 = Math.floor(Math.random() * popSize);
      } while (r1 === i);
      do {
        r2 = Math.floor(Math.random() * popSize);
      } while (r2 === i || r2 === r1);
      do {
        r3 = Math.floor(Math.random() * popSize);
      } while (r3 === i || r3 === r1 || r3 === r2);
      const jrand = Math.floor(Math.random() * nVar);
      const trial = pop[i].x.map((v, j) => {
        if (Math.random() < CR || j === jrand) {
          return clamp(
            pop[r1].x[j] + F * (pop[r2].x[j] - pop[r3].x[j]),
            bounds[j].min,
            bounds[j].max
          );
        }
        return v;
      });
      const trialObj = evaluate(data, vars, objs, bounds, trial);
      const trialInd = { x: trial, obj: trialObj, rank: 0, cd: 0 };
      if (dominates(trialObj, pop[i].obj, dirs)) newPop.push(trialInd);
      else if (dominates(pop[i].obj, trialObj, dirs))
        newPop.push({ ...pop[i], rank: 0, cd: 0 });
      else newPop.push(trialInd, { ...pop[i], rank: 0, cd: 0 });
    }
    const fronts = nonDominatedSort(newPop, dirs);
    pop = [];
    for (const front of fronts) {
      crowdingDistance(newPop, front);
      if (pop.length + front.length <= popSize) {
        pop.push(...front.map((i) => newPop[i]));
      } else {
        const remaining = popSize - pop.length;
        const sorted = [...front].sort(
          (a, b) => (newPop[b].cd || 0) - (newPop[a].cd || 0)
        );
        pop.push(...sorted.slice(0, remaining).map((i) => newPop[i]));
        break;
      }
    }
  }
  return extractPareto(pop, dirs);
}

/* ====== 8. MOSA (Multi-Objective Simulated Annealing) ====== */
function runMOSA(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  let archive = seedPop(data, vars, objs, bounds, popSize);
  archive = extractPareto(archive, dirs);
  const T0 = 1.0,
    Tf = 0.001;

  for (let gen = 0; gen < maxGen; gen++) {
    const temp = T0 * Math.pow(Tf / T0, gen / maxGen);
    const newSols = [];
    for (let i = 0; i < popSize; i++) {
      const current = archive[Math.floor(Math.random() * archive.length)];
      const x = current.x.map((v, j) => {
        const perturb = bounds[j].range * temp * (Math.random() - 0.5);
        return clamp(v + perturb, bounds[j].min, bounds[j].max);
      });
      const obj = evaluate(data, vars, objs, bounds, x);
      // accept if dominates or by probability
      if (
        dominates(obj, current.obj, dirs) ||
        Math.random() < Math.exp(-1 / (temp + 1e-10))
      ) {
        newSols.push({ x, obj, rank: 0, cd: 0 });
      }
    }
    if (newSols.length > 0) {
      const all = [
        ...archive.map((p) => ({ ...p, rank: 0, cd: 0 })),
        ...newSols,
      ];
      archive = extractPareto(all, dirs);
      if (archive.length > 100) {
        const front = archive.map((_, i) => i);
        crowdingDistance(archive, front);
        archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
        archive = archive.slice(0, 100);
      }
    }
  }
  return archive;
}

/* ====== 9. MOWOA (Multi-Objective Whale Optimization Algorithm) ====== */
function runMOWOA(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  let pop = seedPop(data, vars, objs, bounds, popSize);
  let archive = extractPareto([...pop.map((p) => ({ ...p }))], dirs);

  for (let gen = 0; gen < maxGen; gen++) {
    const a = 2 - 2 * (gen / maxGen);
    const a2 = -1 - gen / maxGen; // for spiral
    for (let i = 0; i < popSize; i++) {
      const leader = archive[Math.floor(Math.random() * archive.length)];
      const r = Math.random(),
        p_val = Math.random();
      const A = 2 * a * r - a;
      const C = 2 * Math.random();
      const b = 1,
        l = (a2 - 1) * Math.random() + 1;

      const x = Array(nVar).fill(0);
      if (p_val < 0.5) {
        if (Math.abs(A) < 1) {
          // encircling
          for (let j = 0; j < nVar; j++) {
            const D = Math.abs(C * leader.x[j] - pop[i].x[j]);
            x[j] = clamp(leader.x[j] - A * D, bounds[j].min, bounds[j].max);
          }
        } else {
          // random search
          const rand_agent = pop[Math.floor(Math.random() * popSize)];
          for (let j = 0; j < nVar; j++) {
            const D = Math.abs(C * rand_agent.x[j] - pop[i].x[j]);
            x[j] = clamp(rand_agent.x[j] - A * D, bounds[j].min, bounds[j].max);
          }
        }
      } else {
        // spiral
        for (let j = 0; j < nVar; j++) {
          const D = Math.abs(leader.x[j] - pop[i].x[j]);
          x[j] = clamp(
            D * Math.exp(b * l) * Math.cos(2 * Math.PI * l) + leader.x[j],
            bounds[j].min,
            bounds[j].max
          );
        }
      }
      const obj = evaluate(data, vars, objs, bounds, x);
      pop[i] = { x, obj, rank: 0, cd: 0 };
    }
    const all = [
      ...archive.map((p) => ({ ...p, rank: 0, cd: 0 })),
      ...pop.map((p) => ({ ...p })),
    ];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ====== 10. MOABC (Multi-Objective Artificial Bee Colony) ====== */
function runMOABC(data, vars, objs, dirs, popSize, maxGen) {
  const bounds = makeBounds(data, vars);
  const nVar = vars.length;
  const limit = nVar * popSize; // abandonment limit
  let pop = seedPop(data, vars, objs, bounds, popSize);
  let trials = Array(popSize).fill(0);
  let archive = extractPareto([...pop.map((p) => ({ ...p }))], dirs);

  for (let gen = 0; gen < maxGen; gen++) {
    // Employed bees
    for (let i = 0; i < popSize; i++) {
      let k;
      do {
        k = Math.floor(Math.random() * popSize);
      } while (k === i);
      const j = Math.floor(Math.random() * nVar);
      const newX = [...pop[i].x];
      newX[j] = clamp(
        pop[i].x[j] + (Math.random() * 2 - 1) * (pop[i].x[j] - pop[k].x[j]),
        bounds[j].min,
        bounds[j].max
      );
      const newObj = evaluate(data, vars, objs, bounds, newX);
      if (
        dominates(newObj, pop[i].obj, dirs) ||
        (!dominates(pop[i].obj, newObj, dirs) && Math.random() < 0.5)
      ) {
        pop[i] = { x: newX, obj: newObj, rank: 0, cd: 0 };
        trials[i] = 0;
      } else {
        trials[i]++;
      }
    }
    // Onlooker bees (probability based on non-domination rank)
    pop.forEach((p) => {
      p.rank = 0;
      p.cd = 0;
    });
    nonDominatedSort(pop, dirs);
    const maxRank = Math.max(...pop.map((p) => p.rank)) + 1;
    const fitness = pop.map((p) => (maxRank - p.rank) / maxRank);
    const sumFit = fitness.reduce((a, b) => a + b, 0) || 1;
    for (let o = 0; o < popSize; o++) {
      let sel = 0,
        cumul = 0;
      const rr = Math.random() * sumFit;
      for (let s = 0; s < popSize; s++) {
        cumul += fitness[s];
        if (cumul >= rr) {
          sel = s;
          break;
        }
      }
      let k;
      do {
        k = Math.floor(Math.random() * popSize);
      } while (k === sel);
      const j = Math.floor(Math.random() * nVar);
      const newX = [...pop[sel].x];
      newX[j] = clamp(
        pop[sel].x[j] + (Math.random() * 2 - 1) * (pop[sel].x[j] - pop[k].x[j]),
        bounds[j].min,
        bounds[j].max
      );
      const newObj = evaluate(data, vars, objs, bounds, newX);
      if (
        dominates(newObj, pop[sel].obj, dirs) ||
        (!dominates(pop[sel].obj, newObj, dirs) && Math.random() < 0.5)
      ) {
        pop[sel] = { x: newX, obj: newObj, rank: 0, cd: 0 };
        trials[sel] = 0;
      } else {
        trials[sel]++;
      }
    }
    // Scout bees
    for (let i = 0; i < popSize; i++) {
      if (trials[i] > limit) {
        pop[i].x = vars.map((_, j) => rand(bounds[j].min, bounds[j].max));
        pop[i].obj = evaluate(data, vars, objs, bounds, pop[i].x);
        trials[i] = 0;
      }
    }
    const all = [
      ...archive.map((p) => ({ ...p, rank: 0, cd: 0 })),
      ...pop.map((p) => ({ ...p, rank: 0, cd: 0 })),
    ];
    archive = extractPareto(all, dirs);
    if (archive.length > 100) {
      const front = archive.map((_, i) => i);
      crowdingDistance(archive, front);
      archive.sort((a, b) => (b.cd || 0) - (a.cd || 0));
      archive = archive.slice(0, 100);
    }
  }
  return archive;
}

/* ===== Algorithm registry ===== */
const ALGO_REGISTRY = [
  {
    key: "nsga2",
    name: "NSGA-II",
    fn: runNSGAII,
    color: ALGO_COLORS["NSGA-II"],
    cat: "Evolutionary",
    tip: "Gold standard for MOO. Best all-rounder. Start here.",
  },
  {
    key: "mopso",
    name: "MOPSO",
    fn: runMOPSO,
    color: ALGO_COLORS["MOPSO"],
    cat: "Swarm",
    tip: "Fast convergence. Good for smooth landscapes.",
  },
  {
    key: "moead",
    name: "MOEA/D",
    fn: runMOEAD,
    color: ALGO_COLORS["MOEA/D"],
    cat: "Decomposition",
    tip: "Excellent Pareto spread. Best for uniform coverage.",
  },
  {
    key: "mogwo",
    name: "MOGWO",
    fn: runMOGWO,
    color: ALGO_COLORS["MOGWO"],
    cat: "Swarm",
    tip: "Grey Wolf: good exploration/exploitation balance.",
  },
  {
    key: "moaco",
    name: "MOACO",
    fn: runMOACO,
    color: ALGO_COLORS["MOACO"],
    cat: "Swarm",
    tip: "Ant Colony: good for discrete-like search spaces.",
  },
  {
    key: "moeho",
    name: "MOEHO",
    fn: runMOEHO,
    color: ALGO_COLORS["MOEHO"],
    cat: "Swarm",
    tip: "Elephant Herding: good diversity via clan structure.",
  },
  {
    key: "mode",
    name: "MODE",
    fn: runMODE,
    color: ALGO_COLORS["MODE"],
    cat: "Evolutionary",
    tip: "Differential Evolution: robust, few parameters.",
  },
  {
    key: "mosa",
    name: "MOSA",
    fn: runMOSA,
    color: ALGO_COLORS["MOSA"],
    cat: "Physics",
    tip: "Simulated Annealing: escapes local optima well.",
  },
  {
    key: "mowoa",
    name: "MOWOA",
    fn: runMOWOA,
    color: ALGO_COLORS["MOWOA"],
    cat: "Swarm",
    tip: "Whale: spiral + encircling, good exploitation.",
  },
  {
    key: "moabc",
    name: "MOABC",
    fn: runMOABC,
    color: ALGO_COLORS["MOABC"],
    cat: "Swarm",
    tip: "Artificial Bee Colony: strong local search.",
  },
];

/* Merge & deduplicate Pareto solutions */
function mergeParetoFronts(fronts, dirs) {
  const all = fronts.flat().map((p) => ({ ...p, rank: 0, cd: 0 }));
  if (all.length === 0) return [];
  nonDominatedSort(all, dirs);
  let pareto = all.filter((a) => a.rank === 0);
  const unique = [pareto[0]];
  for (let i = 1; i < pareto.length; i++) {
    const isDup = unique.some((u) => {
      const d = Math.sqrt(
        u.obj.reduce(
          (s, v, k) =>
            s + ((v - pareto[i].obj[k]) / (Math.abs(v) + 1e-10)) ** 2,
          0
        )
      );
      return d < 0.002;
    });
    if (!isDup) unique.push(pareto[i]);
  }
  return unique;
}

/* ===== Export helpers ===== */
function exportCSV(alts, crits, weights, matrix, results) {
  let csv = "MCDM Pro - Results Export\n\n";
  csv +=
    "Decision Matrix\nAlternative," + crits.map((c) => c.name).join(",") + "\n";
  alts.forEach((a, i) => {
    csv += a + "," + matrix[i].join(",") + "\n";
  });
  csv +=
    "\nWeights," +
    weights.join(",") +
    "\nType," +
    crits.map((c) => (c.type === "b" ? "Maximize" : "Minimize")).join(",") +
    "\n";
  csv +=
    "\nRanking Matrix\nAlternative," +
    results.methods.map((r) => r.id).join(",") +
    ",Avg Rank,Borda,Wins\n";
  alts.forEach((a, i) => {
    csv +=
      a +
      "," +
      results.methods.map((r) => r.ranks[i]).join(",") +
      "," +
      results.avg[i].toFixed(2) +
      "," +
      results.borda[i] +
      "," +
      results.wins[i] +
      "\n";
  });
  csv += "\nWinner: " + alts[results.wi] + "\n";
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "MCDM_Results.csv";
  link.click();
  URL.revokeObjectURL(url);
}
function exportParetoCSV(pareto, objs, vars) {
  let csv =
    "Pareto Front Solutions\n\nSolution," +
    vars.join(",") +
    "," +
    objs.join(",") +
    ",Algorithm\n";
  pareto.forEach((p, i) => {
    csv +=
      "P" +
      (i + 1) +
      "," +
      p.x.map((v) => v.toFixed(4)).join(",") +
      "," +
      p.obj.map((v) => v.toFixed(4)).join(",") +
      "," +
      (p.algo || "") +
      "\n";
  });
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "Pareto_Front.csv";
  link.click();
  URL.revokeObjectURL(url);
}

/* ===== UI Components ===== */
function Btn({
  children,
  onClick,
  primary,
  disabled,
  full,
  small,
  danger,
  icon,
  style,
  glow,
}) {
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      style={{
        background: danger
          ? P.rd + "22"
          : primary
          ? `linear-gradient(135deg,${P.cy},${P.vi})`
          : "transparent",
        color: danger ? P.rd : primary ? "#fff" : P.cy,
        border: primary ? "none" : `1.5px solid ${danger ? P.rd + "44" : P.bd}`,
        padding: small ? "6px 12px" : "13px 24px",
        borderRadius: small ? 8 : 12,
        fontWeight: 700,
        fontSize: small ? 12 : 14,
        cursor: disabled ? "not-allowed" : "pointer",
        opacity: disabled ? 0.35 : 1,
        width: full ? "100%" : undefined,
        transition: "all .2s",
        display: "inline-flex",
        alignItems: "center",
        justifyContent: "center",
        gap: 6,
        boxShadow: glow ? `0 0 24px ${P.cy}33` : undefined,
        ...style,
      }}
    >
      {icon && <span style={{ fontSize: small ? 14 : 16 }}>{icon}</span>}
      {children}
    </button>
  );
}
function Fld({ value, onChange, placeholder, type, small, center, style }) {
  return (
    <input
      type={type || "text"}
      inputMode={type === "number" ? "decimal" : undefined}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      placeholder={placeholder}
      style={{
        background: P.sf,
        border: `1.5px solid ${P.bd}`,
        borderRadius: 10,
        padding: small ? "8px 10px" : "12px 14px",
        color: P.tx,
        fontSize: small ? 13 : 15,
        width: "100%",
        boxSizing: "border-box",
        outline: "none",
        textAlign: center ? "center" : undefined,
        ...style,
      }}
    />
  );
}
function Chip({ children, color, active, onClick, style: st }) {
  const c = color || P.cy;
  return (
    <span
      onClick={onClick}
      style={{
        background: active ? c + "33" : c + "11",
        color: c,
        padding: "4px 12px",
        borderRadius: 20,
        fontSize: 11,
        fontWeight: 700,
        display: "inline-block",
        border: `1px solid ${active ? c + "66" : "transparent"}`,
        cursor: onClick ? "pointer" : undefined,
        userSelect: "none",
        ...st,
      }}
    >
      {children}
    </span>
  );
}
function IcoBtn({ icon, onClick, color, sz, disabled }) {
  const c = color || P.cy;
  const s = sz || 28;
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      style={{
        width: s,
        height: s,
        borderRadius: s / 2,
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        background: c + "15",
        border: `1.5px solid ${c}33`,
        color: c,
        fontSize: s * 0.5,
        cursor: disabled ? "not-allowed" : "pointer",
        opacity: disabled ? 0.3 : 1,
        padding: 0,
        fontWeight: 900,
        flexShrink: 0,
      }}
    >
      {icon}
    </button>
  );
}
function HBar({ data, labels, colors, title, id }) {
  const mx = Math.max(...data.map(Math.abs), 0.001);
  return (
    <div id={id} style={{ marginBottom: 14 }}>
      {title && (
        <div
          style={{
            fontSize: 11,
            fontWeight: 700,
            color: P.mt,
            letterSpacing: 1,
            textTransform: "uppercase",
            marginBottom: 8,
          }}
        >
          {title}
        </div>
      )}
      {data.map((d, i) => (
        <div
          key={i}
          style={{
            display: "flex",
            alignItems: "center",
            gap: 8,
            marginBottom: 5,
          }}
        >
          <div
            style={{
              width: 65,
              fontSize: 11,
              color: P.dm,
              textAlign: "right",
              flexShrink: 0,
              overflow: "hidden",
              textOverflow: "ellipsis",
              whiteSpace: "nowrap",
            }}
          >
            {labels[i]}
          </div>
          <div
            style={{
              flex: 1,
              height: 22,
              background: P.bd,
              borderRadius: 4,
              overflow: "hidden",
              position: "relative",
            }}
          >
            <div
              style={{
                width: `${(Math.abs(d) / mx) * 100}%`,
                height: "100%",
                background: colors[i] || P.cy,
                borderRadius: 4,
                transition: "width .6s",
                minWidth: 2,
              }}
            />
            <span
              style={{
                position: "absolute",
                right: 6,
                top: 2,
                fontSize: 10,
                fontWeight: 700,
                color: "#fff",
              }}
            >
              {typeof d === "number" ? d.toFixed(3) : d}
            </span>
          </div>
        </div>
      ))}
    </div>
  );
}
function Medal({ rank }) {
  const icons = { 1: "\u{1F947}", 2: "\u{1F948}", 3: "\u{1F949}" };
  return (
    <span style={{ fontSize: rank <= 3 ? 18 : 13, marginRight: 4 }}>
      {icons[rank] || "#" + rank}
    </span>
  );
}
function StepHead({ num, title, sub, phase }) {
  return (
    <div style={{ marginBottom: 18 }}>
      {phase && (
        <div
          style={{
            fontSize: 9,
            fontWeight: 800,
            color: P.vi,
            letterSpacing: 2,
            textTransform: "uppercase",
            marginBottom: 2,
          }}
        >
          {phase}
        </div>
      )}
      <div
        style={{
          fontSize: 10,
          fontWeight: 800,
          color: P.cy,
          letterSpacing: 2.5,
          textTransform: "uppercase",
          marginBottom: 3,
        }}
      >
        STEP {num}
      </div>
      <h2
        style={{
          margin: 0,
          fontSize: 21,
          fontWeight: 800,
          color: P.tx,
          lineHeight: 1.2,
        }}
      >
        {title}
      </h2>
      {sub && (
        <p
          style={{
            margin: "5px 0 0",
            color: P.dm,
            fontSize: 12.5,
            lineHeight: 1.4,
          }}
        >
          {sub}
        </p>
      )}
    </div>
  );
}
function EditBar({ setStep }) {
  return (
    <div
      style={{
        display: "flex",
        gap: 6,
        flexWrap: "wrap",
        marginBottom: 16,
        padding: 10,
        background: P.sf,
        borderRadius: 10,
        border: `1px solid ${P.bd}`,
      }}
    >
      <span
        style={{
          fontSize: 10,
          fontWeight: 700,
          color: P.mt,
          letterSpacing: 1,
          alignSelf: "center",
          marginRight: 4,
        }}
      >
        EDIT:
      </span>
      {[
        ["Alternatives", 1],
        ["Criteria", 2],
        ["Weights", 3],
        ["Matrix", 4],
      ].map(([label, s]) => (
        <Btn
          key={s}
          small
          onClick={() => setStep(s)}
          style={{ padding: "5px 10px", fontSize: 11 }}
        >
          {label}
        </Btn>
      ))}
    </div>
  );
}
function Spinner({ text }) {
  return (
    <div style={{ textAlign: "center", padding: 40 }}>
      <div
        style={{
          width: 48,
          height: 48,
          borderRadius: 24,
          border: `3px solid ${P.bd}`,
          borderTopColor: P.cy,
          animation: "spin 0.8s linear infinite",
          margin: "0 auto 16px",
        }}
      />
      <div style={{ color: P.dm, fontSize: 13, fontWeight: 600 }}>
        {text || "Processing..."}
      </div>
      <style>{`@keyframes spin { to { transform: rotate(360deg) } }`}</style>
    </div>
  );
}

/* ===== Pareto Plot ===== */
function ParetoPlot({ pareto, objs, dirs, selected, onToggle }) {
  if (!pareto || pareto.length === 0) return null;
  const nObj = objs.length;
  const W = 340,
    H = 280,
    pad = { t: 30, r: 20, b: 50, l: 60 };
  const pw = W - pad.l - pad.r,
    ph = H - pad.t - pad.b;

  if (nObj === 2) {
    const xVals = pareto.map((p) => p.obj[0]),
      yVals = pareto.map((p) => p.obj[1]);
    const xMin = Math.min(...xVals),
      xMax = Math.max(...xVals),
      yMin = Math.min(...yVals),
      yMax = Math.max(...yVals);
    const xr = xMax - xMin || 1,
      yr = yMax - yMin || 1;
    const sx = (v) => pad.l + ((v - xMin) / xr) * pw;
    const sy = (v) => pad.t + ph - ((v - yMin) / yr) * ph;
    return (
      <svg viewBox={`0 0 ${W} ${H}`} style={{ width: "100%", maxWidth: 420 }}>
        <rect x={pad.l} y={pad.t} width={pw} height={ph} fill={P.sf} rx="4" />
        {[0, 0.25, 0.5, 0.75, 1].map((t) => (
          <g key={t}>
            <line
              x1={pad.l}
              y1={pad.t + ph * (1 - t)}
              x2={pad.l + pw}
              y2={pad.t + ph * (1 - t)}
              stroke={P.bd}
              strokeWidth="0.5"
            />
            <text
              x={pad.l - 5}
              y={pad.t + ph * (1 - t) + 3}
              fill={P.mt}
              fontSize="7"
              textAnchor="end"
            >
              {(yMin + yr * t).toFixed(2)}
            </text>
            <line
              x1={pad.l + pw * t}
              y1={pad.t}
              x2={pad.l + pw * t}
              y2={pad.t + ph}
              stroke={P.bd}
              strokeWidth="0.5"
            />
            <text
              x={pad.l + pw * t}
              y={H - pad.b + 14}
              fill={P.mt}
              fontSize="7"
              textAnchor="middle"
            >
              {(xMin + xr * t).toFixed(2)}
            </text>
          </g>
        ))}
        {pareto.map((p, i) => {
          const sel = selected.includes(i);
          const ac = ALGO_COLORS[p.algo] || P.dm;
          return (
            <g
              key={i}
              onClick={() => onToggle(i)}
              style={{ cursor: "pointer" }}
            >
              <circle
                cx={sx(p.obj[0])}
                cy={sy(p.obj[1])}
                r={sel ? 6 : 4}
                fill={sel ? P.gn : ac}
                fillOpacity={sel ? 0.9 : 0.7}
                stroke={sel ? "#fff" : "none"}
                strokeWidth={sel ? 1.5 : 0}
              />
              {sel && (
                <text
                  x={sx(p.obj[0])}
                  y={sy(p.obj[1]) - 8}
                  fill={P.gn}
                  fontSize="7"
                  textAnchor="middle"
                  fontWeight="800"
                >
                  P{i + 1}
                </text>
              )}
            </g>
          );
        })}
        <text
          x={pad.l + pw / 2}
          y={H - 4}
          fill={P.cy}
          fontSize="9"
          fontWeight="700"
          textAnchor="middle"
        >
          {objs[0]} ({dirs[0]})
        </text>
        <text
          x={12}
          y={pad.t + ph / 2}
          fill={P.cy}
          fontSize="9"
          fontWeight="700"
          textAnchor="middle"
          transform={`rotate(-90,12,${pad.t + ph / 2})`}
        >
          {objs[1]} ({dirs[1]})
        </text>
        <text
          x={W / 2}
          y={16}
          fill={P.tx}
          fontSize="10"
          fontWeight="800"
          textAnchor="middle"
        >
          Pareto Front
        </text>
      </svg>
    );
  }
  // 3+ objectives: parallel coordinates
  const objRanges = objs.map((o, k) => {
    const vals = pareto.map((p) => p.obj[k]);
    const mn = Math.min(...vals),
      mx = Math.max(...vals);
    return { min: mn, max: mx, range: mx - mn || 1 };
  });
  const axisX = objs.map((_, k) => pad.l + (k / (nObj - 1)) * pw);
  return (
    <svg viewBox={`0 0 ${W} ${H}`} style={{ width: "100%", maxWidth: 420 }}>
      <text
        x={W / 2}
        y={16}
        fill={P.tx}
        fontSize="10"
        fontWeight="800"
        textAnchor="middle"
      >
        Pareto Front (Parallel Coordinates)
      </text>
      {objs.map((o, k) => (
        <g key={k}>
          <line
            x1={axisX[k]}
            y1={pad.t}
            x2={axisX[k]}
            y2={pad.t + ph}
            stroke={P.bd}
            strokeWidth="1"
          />
          <text
            x={axisX[k]}
            y={H - pad.b + 14}
            fill={P.cy}
            fontSize="7"
            fontWeight="700"
            textAnchor="middle"
          >
            {o}
          </text>
          <text
            x={axisX[k]}
            y={H - pad.b + 24}
            fill={P.mt}
            fontSize="6"
            textAnchor="middle"
          >
            ({dirs[k]})
          </text>
          <text
            x={axisX[k]}
            y={pad.t - 4}
            fill={P.mt}
            fontSize="6"
            textAnchor="middle"
          >
            {objRanges[k].max.toFixed(2)}
          </text>
          <text
            x={axisX[k]}
            y={pad.t + ph + 10}
            fill={P.mt}
            fontSize="6"
            textAnchor="middle"
          >
            {objRanges[k].min.toFixed(2)}
          </text>
        </g>
      ))}
      {pareto.map((p, i) => {
        const sel = selected.includes(i);
        const ac = ALGO_COLORS[p.algo] || P.dm;
        const points = objs
          .map(
            (_, k) =>
              `${axisX[k]},${
                pad.t +
                ph -
                ((p.obj[k] - objRanges[k].min) / objRanges[k].range) * ph
              }`
          )
          .join(" ");
        return (
          <polyline
            key={i}
            points={points}
            fill="none"
            stroke={sel ? P.gn : ac}
            strokeWidth={sel ? 2 : 0.8}
            strokeOpacity={sel ? 1 : 0.3}
            onClick={() => onToggle(i)}
            style={{ cursor: "pointer" }}
          />
        );
      })}
    </svg>
  );
}

/* ===== Tuning Guide Panel ===== */
function TuningGuide({ onClose }) {
  const sections = [
    {
      title: "Population Size",
      icon: "\u{1F465}",
      items: [
        ["Small dataset (<50 rows)", "Pop = 40\u201360", P.gn],
        ["Medium dataset (50\u2013500)", "Pop = 60\u2013100", P.cy],
        ["Large dataset (>500 rows)", "Pop = 100\u2013200", P.or],
        ["Rule of thumb", "Pop \u2265 2\u00D7 number of data rows", P.vi],
      ],
    },
    {
      title: "Generations / Iterations",
      icon: "\u{1F504}",
      items: [
        ["Quick exploration", "50\u201380 generations", P.gn],
        ["Standard run", "100\u2013200 generations", P.cy],
        ["Deep convergence", "300\u2013500 generations", P.or],
        [
          "Diminishing returns",
          "Beyond 500 rarely helps for data-driven MOO",
          P.rd,
        ],
      ],
    },
    {
      title: "Which Algorithms?",
      icon: "\u{1F9EA}",
      items: [
        ["Start simple", "NSGA-II + MOEA/D give excellent coverage", P.cy],
        [
          "Add diversity",
          "Include MOPSO or MOGWO for different search patterns",
          P.vi,
        ],
        [
          "Discrete-like data",
          "MOACO or MOABC explore neighborhoods well",
          P.gn,
        ],
        [
          "Escape local optima",
          "MOSA uses temperature annealing to escape traps",
          P.bl,
        ],
        [
          "Ensemble approach",
          "Run 3\u20134 algorithms, merge Pareto fronts for robustness",
          P.or,
        ],
      ],
    },
    {
      title: "How Many Objectives?",
      icon: "\u{1F3AF}",
      items: [
        [
          "2 objectives",
          "All algorithms work well. Clear 2D Pareto front.",
          P.gn,
        ],
        [
          "3 objectives",
          "MOEA/D excels at uniform spread. Use parallel coordinates.",
          P.cy,
        ],
        [
          "4+ objectives",
          "Many-objective: prefer MOEA/D or NSGA-II. Pareto front grows exponentially.",
          P.or,
        ],
      ],
    },
    {
      title: "Interpreting Results",
      icon: "\u{1F4CA}",
      items: [
        [
          "Few Pareto solutions",
          "Objectives may not conflict much \u2014 or increase pop/gens",
          P.gn,
        ],
        [
          "Too many solutions",
          "Select representative subset for MCDM (10\u201320 max)",
          P.cy,
        ],
        [
          "One algo dominates",
          "Normal \u2014 different algorithms explore differently",
          P.vi,
        ],
        [
          "Scattered front",
          "Good: strong trade-offs exist between objectives",
          P.or,
        ],
      ],
    },
  ];
  return (
    <div
      style={{
        position: "fixed",
        inset: 0,
        background: "rgba(0,0,0,0.85)",
        zIndex: 200,
        overflowY: "auto",
        padding: 16,
      }}
    >
      <div style={{ maxWidth: 520, margin: "0 auto" }}>
        <div
          style={{
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            marginBottom: 16,
          }}
        >
          <h2
            style={{
              margin: 0,
              fontSize: 20,
              fontWeight: 900,
              background: `linear-gradient(135deg,${P.cy},${P.vi})`,
              WebkitBackgroundClip: "text",
              WebkitTextFillColor: "transparent",
            }}
          >
            MOO Tuning Guide
          </h2>
          <IcoBtn icon={"\u00D7"} onClick={onClose} color={P.rd} sz={32} />
        </div>
        {sections.map((sec, si) => (
          <div
            key={si}
            style={{
              background: P.cd,
              borderRadius: 12,
              padding: 14,
              border: `1px solid ${P.bd}`,
              marginBottom: 10,
            }}
          >
            <div
              style={{
                display: "flex",
                alignItems: "center",
                gap: 8,
                marginBottom: 10,
              }}
            >
              <span style={{ fontSize: 18 }}>{sec.icon}</span>
              <span style={{ fontSize: 14, fontWeight: 800, color: P.tx }}>
                {sec.title}
              </span>
            </div>
            {sec.items.map(([label, advice, color], ii) => (
              <div
                key={ii}
                style={{
                  display: "flex",
                  gap: 8,
                  marginBottom: 6,
                  alignItems: "flex-start",
                }}
              >
                <div
                  style={{
                    width: 4,
                    height: 4,
                    borderRadius: 2,
                    background: color,
                    marginTop: 6,
                    flexShrink: 0,
                  }}
                />
                <div>
                  <span style={{ fontSize: 11, fontWeight: 700, color }}>
                    {label}:{" "}
                  </span>
                  <span style={{ fontSize: 11, color: P.dm }}>{advice}</span>
                </div>
              </div>
            ))}
          </div>
        ))}
        <Btn full onClick={onClose} style={{ marginTop: 8 }}>
          Close Guide
        </Btn>
      </div>
    </div>
  );
}

/* ===== MAIN APP ===== */
export default function App() {
  const [mode, setMode] = useState("home");
  const [showGuide, setShowGuide] = useState(false);
  const [mooError, setMooError] = useState("");

  // MOO State
  const [mooStep, setMooStep] = useState(0);
  const [excelData, setExcelData] = useState(null);
  const [columns, setColumns] = useState([]);
  const [colRoles, setColRoles] = useState({});
  const [mooResults, setMooResults] = useState(null);
  const [paretoFront, setParetoFront] = useState([]);
  const [selectedPareto, setSelectedPareto] = useState([]);
  const [mooRunning, setMooRunning] = useState(false);
  const [mooAlgos, setMooAlgos] = useState(() => {
    const init = {};
    ALGO_REGISTRY.forEach((a, i) => {
      init[a.key] = i < 3;
    }); // first 3 on by default
    return init;
  });
  const [mooPopSize, setMooPopSize] = useState(80);
  const [mooGens, setMooGens] = useState(100);
  const fileRef = useRef(null);

  // MCDM State
  const [step, setStep] = useState(0);
  const [project, setProject] = useState("");
  const [alts, setAlts] = useState(["", ""]);
  const [crits, setCrits] = useState([
    { name: "", type: "b" },
    { name: "", type: "b" },
  ]);
  const [weights, setWeights] = useState([0.5, 0.5]);
  const [matrix, setMatrix] = useState([
    [0, 0],
    [0, 0],
  ]);
  const [results, setResults] = useState(null);
  const [openM, setOpenM] = useState(null);
  const [exportMsg, setExportMsg] = useState("");
  const [fromMOO, setFromMOO] = useState(false);

  // MCDM helpers
  function addAlt() {
    setAlts((a) => [...a, ""]);
    setMatrix((m) => [...m, Array(crits.length).fill(0)]);
  }
  function rmAlt(i) {
    if (alts.length <= 2) return;
    setAlts((a) => a.filter((_, k) => k !== i));
    setMatrix((m) => m.filter((_, k) => k !== i));
  }
  function addCrit() {
    setCrits((c) => [...c, { name: "", type: "b" }]);
    setWeights((w) => {
      const nw = [...w, 0];
      const eq = +(1 / nw.length).toFixed(4);
      return nw.map(() => eq);
    });
    setMatrix((m) => m.map((r) => [...r, 0]));
  }
  function rmCrit(i) {
    if (crits.length <= 2) return;
    setCrits((c) => c.filter((_, k) => k !== i));
    setWeights((w) => {
      const nw = w.filter((_, k) => k !== i);
      const s = nw.reduce((a, b) => a + b, 0) || 1;
      return nw.map((v) => +(v / s).toFixed(4));
    });
    setMatrix((m) => m.map((r) => r.filter((_, k) => k !== i)));
  }
  function uA(i, v) {
    setAlts((a) => {
      const n = [...a];
      n[i] = v;
      return n;
    });
  }
  function uC(i, k, v) {
    setCrits((c) => {
      const n = [...c];
      n[i] = { ...n[i], [k]: v };
      return n;
    });
  }
  function uW(i, v) {
    setWeights((w) => {
      const n = [...w];
      n[i] = parseFloat(v) || 0;
      return n;
    });
  }
  function uM(i, j, v) {
    setMatrix((m) => {
      const n = m.map((r) => [...r]);
      n[i][j] = parseFloat(v) || 0;
      return n;
    });
  }
  function eqW() {
    const eq = +(1 / crits.length).toFixed(4);
    setWeights(crits.map(() => eq));
  }
  const wS = weights.reduce((a, b) => a + b, 0);
  const wOk = Math.abs(wS - 1) < 0.015;
  const mOk = matrix.every((r) => r.every((v) => v > 0));

  function runMCDM() {
    const res = runAllMCDM(
      matrix.map((r) => r.map(Number)),
      weights.map(Number),
      crits.map((c) => c.type)
    );
    const m = alts.length;
    const avg = alts.map(
      (_, i) => res.reduce((s, r) => s + r.ranks[i], 0) / res.length
    );
    const borda = alts.map((_, i) =>
      res.reduce((s, r) => s + (m - r.ranks[i]), 0)
    );
    const wins = alts.map((_, i) => res.filter((r) => r.ranks[i] === 1).length);
    setResults({
      methods: res,
      avg,
      borda,
      wins,
      wi: borda.indexOf(Math.max(...borda)),
    });
    setStep(6);
  }

  function resetMCDM() {
    setStep(0);
    setProject("");
    setAlts(["", ""]);
    setCrits([
      { name: "", type: "b" },
      { name: "", type: "b" },
    ]);
    setWeights([0.5, 0.5]);
    setMatrix([
      [0, 0],
      [0, 0],
    ]);
    setResults(null);
    setOpenM(null);
    setFromMOO(false);
  }
  function resetMOO() {
    setMooStep(0);
    setExcelData(null);
    setColumns([]);
    setColRoles({});
    setMooResults(null);
    setParetoFront([]);
    setSelectedPareto([]);
    setMooRunning(false);
    setMooError("");
  }

  function doExportCSV() {
    exportCSV(alts, crits, weights, matrix, results);
    setExportMsg("CSV exported!");
    setTimeout(() => setExportMsg(""), 2000);
  }
  function doExportSVG() {
    const el = document.getElementById("borda-chart");
    if (el) {
      const blob = new Blob(
        [
          `<svg xmlns="http://www.w3.org/2000/svg" width="600" height="400"><foreignObject width="100%" height="100%"><div xmlns="http://www.w3.org/1999/xhtml" style="background:${P.cd};padding:20px;font-family:sans-serif;color:${P.tx}">${el.innerHTML}</div></foreignObject></svg>`,
        ],
        { type: "image/svg+xml" }
      );
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = "MCDM_Chart.svg";
      link.click();
      URL.revokeObjectURL(url);
    }
    setExportMsg("SVG exported!");
    setTimeout(() => setExportMsg(""), 2000);
  }
  const sortedAlts = results
    ? [
        ...alts.map((a, i) => ({
          a,
          b: results.borda[i],
          av: results.avg[i],
          w: results.wins[i],
          i,
        })),
      ].sort((a, b) => b.b - a.b)
    : [];

  // MOO: Excel upload
  function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(ws, { defval: 0 });
        if (json.length === 0) {
          setMooError("Empty file");
          return;
        }
        setExcelData(json);
        setColumns(Object.keys(json[0]));
        const roles = {};
        Object.keys(json[0]).forEach((c) => {
          roles[c] = "ignore";
        });
        setColRoles(roles);
        setMooStep(1);
        setMooError("");
      } catch (err) {
        setMooError("Failed to parse file: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function getMooConfig() {
    const vars = columns.filter((c) => colRoles[c] === "var");
    const objs = columns.filter(
      (c) => colRoles[c] === "max" || colRoles[c] === "min"
    );
    const dirs = objs.map((c) => colRoles[c]);
    return { vars, objs, dirs };
  }

  function runMOO() {
    const { vars, objs, dirs } = getMooConfig();
    if (vars.length < 1 || objs.length < 2) return;
    setMooRunning(true);
    setMooStep(2);
    setMooError("");
    setTimeout(() => {
      try {
        const allFronts = [];
        const activeAlgos = ALGO_REGISTRY.filter((a) => mooAlgos[a.key]);
        for (const algo of activeAlgos) {
          const sz =
            algo.key === "mopso" ? Math.round(mooPopSize * 0.75) : mooPopSize;
          const f = algo.fn(excelData, vars, objs, dirs, sz, mooGens);
          f.forEach((p) => {
            p.algo = algo.name;
          });
          allFronts.push(f);
        }
        const merged = mergeParetoFronts(allFronts, dirs);
        merged.forEach((p) => {
          if (!p.algo) p.algo = "merged";
        });
        setParetoFront(merged);
        setSelectedPareto([]);
        setMooResults({
          vars,
          objs,
          dirs,
          nSolutions: merged.length,
          algosUsed: activeAlgos.map((a) => a.name),
        });
        setMooStep(3);
      } catch (err) {
        setMooError("MOO failed: " + err.message);
        setMooStep(1);
      }
      setMooRunning(false);
    }, 50);
  }

  function toggleParetoSelection(idx) {
    setSelectedPareto((prev) =>
      prev.includes(idx) ? prev.filter((i) => i !== idx) : [...prev, idx]
    );
  }

  function transferToMCDM() {
    const { objs, dirs } = getMooConfig();
    const sel =
      selectedPareto.length > 0 ? selectedPareto : paretoFront.map((_, i) => i);
    const solutions = sel.map((i) => paretoFront[i]);
    const altNames = solutions.map((_, i) => "P" + (i + 1));
    const critNames = objs.map((o, k) => ({
      name: o,
      type: dirs[k] === "max" ? "b" : "c",
    }));
    const mat = solutions.map((p) =>
      p.obj.map((v) => (Math.abs(v) < 1e-10 ? 0.001 : Math.abs(v)))
    );
    const eq = +(1 / objs.length).toFixed(4);
    setProject("MOO \u2192 MCDM Analysis");
    setAlts(altNames);
    setCrits(critNames);
    setWeights(objs.map(() => eq));
    setMatrix(mat);
    setResults(null);
    setOpenM(null);
    setFromMOO(true);
    setStep(3);
    setMode("mcdm");
  }

  const activeAlgoCount = ALGO_REGISTRY.filter((a) => mooAlgos[a.key]).length;

  // ===== RENDER =====
  return (
    <div
      style={{
        minHeight: "100vh",
        background: P.bg,
        color: P.tx,
        fontFamily:
          "'SF Pro Display',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif",
      }}
    >
      {showGuide && <TuningGuide onClose={() => setShowGuide(false)} />}

      {/* HEADER */}
      <div
        style={{
          background: P.sf + "ee",
          borderBottom: `1px solid ${P.bd}`,
          padding: "12px 16px",
          position: "sticky",
          top: 0,
          zIndex: 100,
          backdropFilter: "blur(16px)",
        }}
      >
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            maxWidth: 560,
            margin: "0 auto",
          }}
        >
          <div
            style={{
              display: "flex",
              alignItems: "center",
              gap: 10,
              cursor: "pointer",
            }}
            onClick={() => setMode("home")}
          >
            <div
              style={{
                width: 32,
                height: 32,
                borderRadius: 10,
                background: `linear-gradient(135deg,${P.cy},${P.vi})`,
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                fontSize: 16,
              }}
            >
              {"\u{1F3AF}"}
            </div>
            <div>
              <div
                style={{
                  fontSize: 15,
                  fontWeight: 900,
                  background: `linear-gradient(135deg,${P.cy},${P.vi})`,
                  WebkitBackgroundClip: "text",
                  WebkitTextFillColor: "transparent",
                }}
              >
                MCDM Pro
              </div>
              <div
                style={{
                  fontSize: 8,
                  color: P.mt,
                  letterSpacing: 1.5,
                  fontWeight: 600,
                }}
              >
                MOO (10 ALGOS) + MCDM (8 METHODS)
              </div>
            </div>
          </div>
          <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
            {mode === "moo" && (
              <Chip color={P.vi} active>
                MOO
              </Chip>
            )}
            {mode === "mcdm" && step > 0 && step < 6 && (
              <Chip color={P.cy}>Step {step}/5</Chip>
            )}
            {mode === "mcdm" && step === 6 && <Chip color={P.gn}>Results</Chip>}
          </div>
        </div>
      </div>

      <div
        style={{ maxWidth: 560, margin: "0 auto", padding: "16px 14px 120px" }}
      >
        {/* ===== HOME ===== */}
        {mode === "home" && (
          <div style={{ textAlign: "center", paddingTop: 30 }}>
            <div style={{ fontSize: 56, marginBottom: 12 }}>{"\u{1F3AF}"}</div>
            <h1
              style={{
                fontSize: 30,
                fontWeight: 900,
                margin: "0 0 6px",
                background: `linear-gradient(135deg,${P.cy},${P.vi})`,
                WebkitBackgroundClip: "text",
                WebkitTextFillColor: "transparent",
              }}
            >
              MCDM Pro
            </h1>
            <p
              style={{
                color: P.dm,
                fontSize: 14,
                margin: "0 0 36px",
                lineHeight: 1.5,
              }}
            >
              Multi-Objective Optimization & Decision Making
              <br />
              10 MOO algorithms + 8 MCDM methods
            </p>

            <div
              onClick={() => {
                resetMOO();
                setMode("moo");
              }}
              style={{
                background: `linear-gradient(135deg,${P.vi}15,${P.cy}08)`,
                borderRadius: 16,
                padding: 22,
                border: `1.5px solid ${P.vi}33`,
                marginBottom: 14,
                cursor: "pointer",
                textAlign: "left",
              }}
            >
              <div
                style={{
                  display: "flex",
                  alignItems: "center",
                  gap: 12,
                  marginBottom: 10,
                }}
              >
                <div
                  style={{
                    width: 42,
                    height: 42,
                    borderRadius: 12,
                    background: P.vi + "22",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontSize: 22,
                  }}
                >
                  {"\u{1F4CA}"}
                </div>
                <div>
                  <div
                    style={{
                      fontSize: 9,
                      fontWeight: 800,
                      color: P.vi,
                      letterSpacing: 2,
                    }}
                  >
                    PHASE 1
                  </div>
                  <div style={{ fontSize: 17, fontWeight: 800 }}>
                    Multi-Objective Optimization
                  </div>
                </div>
              </div>
              <p
                style={{
                  fontSize: 12,
                  color: P.dm,
                  margin: "0 0 8px",
                  lineHeight: 1.5,
                }}
              >
                Upload Excel data, run 10 MOO algorithms, visualize Pareto
                front, send solutions to MCDM.
              </p>
              <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                {ALGO_REGISTRY.map((a) => (
                  <Chip
                    key={a.key}
                    color={a.color}
                    style={{ fontSize: 9, padding: "2px 8px" }}
                  >
                    {a.name}
                  </Chip>
                ))}
              </div>
            </div>

            <div
              onClick={() => {
                resetMCDM();
                setMode("mcdm");
              }}
              style={{
                background: `linear-gradient(135deg,${P.cy}15,${P.gn}08)`,
                borderRadius: 16,
                padding: 22,
                border: `1.5px solid ${P.cy}33`,
                marginBottom: 14,
                cursor: "pointer",
                textAlign: "left",
              }}
            >
              <div
                style={{
                  display: "flex",
                  alignItems: "center",
                  gap: 12,
                  marginBottom: 10,
                }}
              >
                <div
                  style={{
                    width: 42,
                    height: 42,
                    borderRadius: 12,
                    background: P.cy + "22",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontSize: 22,
                  }}
                >
                  {"\u{1F3AF}"}
                </div>
                <div>
                  <div
                    style={{
                      fontSize: 9,
                      fontWeight: 800,
                      color: P.cy,
                      letterSpacing: 2,
                    }}
                  >
                    PHASE 2
                  </div>
                  <div style={{ fontSize: 17, fontWeight: 800 }}>
                    MCDM Analysis
                  </div>
                </div>
              </div>
              <p
                style={{
                  fontSize: 12,
                  color: P.dm,
                  margin: "0 0 8px",
                  lineHeight: 1.5,
                }}
              >
                Define alternatives, criteria, weights manually. Run 8 MCDM
                methods simultaneously.
              </p>
              <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                {[
                  "SAW",
                  "WPM",
                  "TOPSIS",
                  "VIKOR",
                  "COPRAS",
                  "MOORA",
                  "WASPAS",
                  "CODAS",
                ].map((m) => (
                  <Chip
                    key={m}
                    color={P.gn}
                    style={{ fontSize: 9, padding: "2px 8px" }}
                  >
                    {m}
                  </Chip>
                ))}
              </div>
            </div>

            <div
              style={{
                background: P.cd,
                borderRadius: 12,
                padding: 14,
                border: `1px solid ${P.bd}`,
                marginTop: 8,
              }}
            >
              <div
                style={{
                  fontSize: 10,
                  fontWeight: 800,
                  color: P.mt,
                  letterSpacing: 1.5,
                  marginBottom: 8,
                }}
              >
                INTEGRATED PIPELINE
              </div>
              <div
                style={{
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center",
                  gap: 6,
                  flexWrap: "wrap",
                }}
              >
                <Chip color={P.vi} active>
                  Excel
                </Chip>
                <span style={{ color: P.mt }}>{"\u2192"}</span>
                <Chip color={P.or} active>
                  MOO \u00D710
                </Chip>
                <span style={{ color: P.mt }}>{"\u2192"}</span>
                <Chip color={P.cy} active>
                  Pareto
                </Chip>
                <span style={{ color: P.mt }}>{"\u2192"}</span>
                <Chip color={P.gn} active>
                  MCDM \u00D78
                </Chip>
                <span style={{ color: P.mt }}>{"\u2192"}</span>
                <Chip color={P.or} active>
                  {"\u{1F3C6}"}
                </Chip>
              </div>
            </div>
          </div>
        )}

        {/* ===== MOO PHASE ===== */}
        {mode === "moo" && (
          <div>
            {mooStep >= 0 && (
              <div style={{ display: "flex", gap: 3, margin: "0 0 20px" }}>
                {[0, 1, 2, 3].map((i) => (
                  <div
                    key={i}
                    style={{
                      flex: 1,
                      height: 3,
                      borderRadius: 2,
                      background: i <= mooStep ? P.vi : P.bd,
                      transition: "all .3s",
                    }}
                  />
                ))}
              </div>
            )}
            {mooError && (
              <div
                style={{
                  background: P.rd + "18",
                  border: `1px solid ${P.rd}33`,
                  borderRadius: 10,
                  padding: 10,
                  marginBottom: 14,
                  fontSize: 12,
                  color: P.rd,
                  fontWeight: 600,
                }}
              >
                {mooError}
              </div>
            )}

            {/* Upload */}
            {mooStep === 0 && (
              <div>
                <StepHead
                  num={1}
                  title="Upload Excel Data"
                  sub="Upload .xlsx with experimental data (variables + objectives). Each row = one design."
                  phase="PHASE 1 \u2014 MOO"
                />
                <div
                  onClick={() => fileRef.current?.click()}
                  style={{
                    background: P.cd,
                    borderRadius: 16,
                    padding: 40,
                    border: `2px dashed ${P.vi}44`,
                    textAlign: "center",
                    cursor: "pointer",
                  }}
                >
                  <div style={{ fontSize: 40, marginBottom: 10 }}>
                    {"\u{1F4C2}"}
                  </div>
                  <div
                    style={{
                      fontSize: 15,
                      fontWeight: 700,
                      color: P.vi,
                      marginBottom: 4,
                    }}
                  >
                    Tap to upload .xlsx
                  </div>
                  <div style={{ fontSize: 11, color: P.mt }}>
                    Columns = variables + objectives
                  </div>
                </div>
                <input
                  ref={fileRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={handleFile}
                  style={{ display: "none" }}
                />
                <Btn onClick={() => setMode("home")} style={{ marginTop: 16 }}>
                  {"\u2190"} Home
                </Btn>
              </div>
            )}

            {/* Configure */}
            {mooStep === 1 && excelData && (
              <div>
                <StepHead
                  num={2}
                  title="Configure Columns"
                  sub={`${excelData.length} rows \u00D7 ${columns.length} columns. Assign roles below.`}
                  phase="PHASE 1 \u2014 MOO"
                />
                {/* Data preview */}
                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 12,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                    overflowX: "auto",
                  }}
                >
                  <div
                    style={{
                      fontSize: 10,
                      fontWeight: 800,
                      color: P.mt,
                      letterSpacing: 1,
                      marginBottom: 8,
                    }}
                  >
                    DATA PREVIEW (5 rows)
                  </div>
                  <table
                    style={{
                      width: "100%",
                      borderCollapse: "collapse",
                      fontSize: 9,
                      minWidth: columns.length * 70,
                    }}
                  >
                    <thead>
                      <tr>
                        {columns.map((c, i) => (
                          <th
                            key={i}
                            style={{
                              padding: 4,
                              textAlign: "center",
                              color: P.cy,
                              borderBottom: `1px solid ${P.bd}`,
                              whiteSpace: "nowrap",
                            }}
                          >
                            {c}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {excelData.slice(0, 5).map((row, i) => (
                        <tr key={i}>
                          {columns.map((c, j) => (
                            <td
                              key={j}
                              style={{
                                padding: 4,
                                textAlign: "center",
                                color: P.dm,
                                borderBottom: `1px solid ${P.bd}`,
                                fontSize: 9,
                              }}
                            >
                              {typeof row[c] === "number"
                                ? row[c].toFixed(3)
                                : row[c]}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div
                  style={{
                    fontSize: 11,
                    fontWeight: 800,
                    color: P.mt,
                    letterSpacing: 1,
                    marginBottom: 10,
                    textTransform: "uppercase",
                  }}
                >
                  Column Roles
                </div>
                {columns.map((col, i) => (
                  <div
                    key={i}
                    style={{
                      background: P.cd,
                      borderRadius: 10,
                      padding: 10,
                      border: `1px solid ${P.bd}`,
                      marginBottom: 6,
                    }}
                  >
                    <div
                      style={{
                        fontSize: 13,
                        fontWeight: 700,
                        color: P.tx,
                        marginBottom: 6,
                      }}
                    >
                      {col}
                    </div>
                    <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                      {[
                        ["var", "Variable", P.bl],
                        ["max", "\u25B2 Max", P.gn],
                        ["min", "\u25BC Min", P.rd],
                        ["ignore", "Ignore", P.mt],
                      ].map(([role, label, color]) => (
                        <button
                          key={role}
                          onClick={() =>
                            setColRoles((r) => ({ ...r, [col]: role }))
                          }
                          style={{
                            flex: 1,
                            minWidth: 60,
                            padding: "6px 8px",
                            borderRadius: 7,
                            border: "none",
                            background:
                              colRoles[col] === role ? color + "28" : P.bd,
                            color: colRoles[col] === role ? color : P.mt,
                            fontWeight: 700,
                            fontSize: 10,
                            cursor: "pointer",
                          }}
                        >
                          {label}
                        </button>
                      ))}
                    </div>
                  </div>
                ))}

                {/* Algorithms */}
                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 12,
                    border: `1px solid ${P.bd}`,
                    marginTop: 14,
                    marginBottom: 14,
                  }}
                >
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: 10,
                    }}
                  >
                    <div
                      style={{
                        fontSize: 11,
                        fontWeight: 800,
                        color: P.mt,
                        letterSpacing: 1,
                        textTransform: "uppercase",
                      }}
                    >
                      Algorithms ({activeAlgoCount}/10)
                    </div>
                    <Btn
                      small
                      onClick={() => setShowGuide(true)}
                      icon={"\u{1F4D6}"}
                      style={{ padding: "4px 10px", fontSize: 10 }}
                    >
                      Tuning Guide
                    </Btn>
                  </div>
                  <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                    {ALGO_REGISTRY.map((a) => (
                      <Chip
                        key={a.key}
                        color={a.color}
                        active={mooAlgos[a.key]}
                        onClick={() =>
                          setMooAlgos((prev) => ({
                            ...prev,
                            [a.key]: !prev[a.key],
                          }))
                        }
                      >
                        {mooAlgos[a.key] ? "\u2713 " : ""}
                        {a.name}
                      </Chip>
                    ))}
                  </div>
                  <div style={{ display: "flex", gap: 8, marginTop: 10 }}>
                    <div style={{ flex: 1 }}>
                      <div
                        style={{
                          fontSize: 9,
                          color: P.mt,
                          fontWeight: 700,
                          marginBottom: 3,
                        }}
                      >
                        POP SIZE
                      </div>
                      <Fld
                        type="number"
                        value={mooPopSize}
                        onChange={(v) =>
                          setMooPopSize(Math.max(20, parseInt(v) || 80))
                        }
                        small
                        center
                      />
                    </div>
                    <div style={{ flex: 1 }}>
                      <div
                        style={{
                          fontSize: 9,
                          color: P.mt,
                          fontWeight: 700,
                          marginBottom: 3,
                        }}
                      >
                        GENERATIONS
                      </div>
                      <Fld
                        type="number"
                        value={mooGens}
                        onChange={(v) =>
                          setMooGens(Math.max(10, parseInt(v) || 100))
                        }
                        small
                        center
                      />
                    </div>
                  </div>
                  {/* Quick tips inline */}
                  <div
                    style={{
                      marginTop: 8,
                      fontSize: 10,
                      color: P.dm,
                      lineHeight: 1.4,
                    }}
                  >
                    {"\u{1F4A1}"}{" "}
                    <strong style={{ color: P.cy }}>Quick tip:</strong> Start
                    with NSGA-II + MOEA/D + one swarm algo. Pop=
                    {excelData
                      ? Math.min(Math.max(excelData.length, 40), 200)
                      : 80}
                    , Gens=100\u2013200.
                  </div>
                </div>

                {(() => {
                  const { vars, objs } = getMooConfig();
                  const noAlgo = activeAlgoCount === 0;
                  return (
                    <>
                      <div
                        style={{ fontSize: 11, color: P.dm, marginBottom: 10 }}
                      >
                        {vars.length} variable(s), {objs.length} objective(s),{" "}
                        {activeAlgoCount} algorithm(s)
                        {objs.length < 2 && (
                          <span style={{ color: P.rd }}>
                            {" "}
                            \u2014 Need \u22652 objectives
                          </span>
                        )}
                        {vars.length < 1 && (
                          <span style={{ color: P.rd }}>
                            {" "}
                            \u2014 Need \u22651 variable
                          </span>
                        )}
                      </div>
                      <div style={{ display: "flex", gap: 10 }}>
                        <Btn onClick={() => setMooStep(0)}>{"\u2190"} Back</Btn>
                        <Btn
                          primary
                          onClick={runMOO}
                          disabled={
                            vars.length < 1 || objs.length < 2 || noAlgo
                          }
                          style={{ flex: 1 }}
                          icon={"\u{1F680}"}
                        >
                          Run MOO ({activeAlgoCount} algos)
                        </Btn>
                      </div>
                    </>
                  );
                })()}
              </div>
            )}

            {/* Running */}
            {mooStep === 2 && (
              <Spinner
                text={`Running ${activeAlgoCount} optimization algorithms...`}
              />
            )}

            {/* Pareto Results */}
            {mooStep === 3 && mooResults && (
              <div>
                <StepHead
                  num={3}
                  title="Pareto Front"
                  sub={`${
                    paretoFront.length
                  } non-dominated solutions from ${mooResults.algosUsed.join(
                    ", "
                  )}.`}
                  phase="PHASE 1 \u2014 MOO"
                />
                <div
                  style={{
                    display: "flex",
                    gap: 8,
                    marginBottom: 14,
                    flexWrap: "wrap",
                  }}
                >
                  {[
                    [paretoFront.length, "SOLUTIONS", P.cy],
                    [mooResults.objs.length, "OBJECTIVES", P.vi],
                    [mooResults.algosUsed.length, "ALGORITHMS", P.gn],
                  ].map(([val, label, color], i) => (
                    <div
                      key={i}
                      style={{
                        flex: 1,
                        minWidth: 90,
                        background: P.cd,
                        borderRadius: 10,
                        padding: 12,
                        border: `1px solid ${P.bd}`,
                        textAlign: "center",
                      }}
                    >
                      <div style={{ fontSize: 22, fontWeight: 900, color }}>
                        {val}
                      </div>
                      <div
                        style={{ fontSize: 9, color: P.mt, fontWeight: 700 }}
                      >
                        {label}
                      </div>
                    </div>
                  ))}
                </div>

                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 12,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                  }}
                >
                  <ParetoPlot
                    pareto={paretoFront}
                    objs={mooResults.objs}
                    dirs={mooResults.dirs}
                    selected={selectedPareto}
                    onToggle={toggleParetoSelection}
                  />
                  <div
                    style={{
                      display: "flex",
                      gap: 8,
                      justifyContent: "center",
                      marginTop: 8,
                      flexWrap: "wrap",
                    }}
                  >
                    {mooResults.algosUsed.map((a) => (
                      <div
                        key={a}
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 4,
                        }}
                      >
                        <div
                          style={{
                            width: 8,
                            height: 8,
                            borderRadius: 4,
                            background: ALGO_COLORS[a] || P.dm,
                          }}
                        />
                        <span style={{ fontSize: 8, color: P.dm }}>{a}</span>
                      </div>
                    ))}
                    <div
                      style={{ display: "flex", alignItems: "center", gap: 4 }}
                    >
                      <div
                        style={{
                          width: 8,
                          height: 8,
                          borderRadius: 4,
                          background: P.gn,
                        }}
                      />
                      <span style={{ fontSize: 8, color: P.dm }}>Selected</span>
                    </div>
                  </div>
                </div>

                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 12,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                    overflowX: "auto",
                  }}
                >
                  <div
                    style={{
                      fontSize: 11,
                      fontWeight: 800,
                      color: P.mt,
                      letterSpacing: 1,
                      marginBottom: 8,
                      textTransform: "uppercase",
                    }}
                  >
                    SOLUTIONS (tap to select)
                  </div>
                  <table
                    style={{
                      width: "100%",
                      borderCollapse: "collapse",
                      fontSize: 10,
                      minWidth:
                        (mooResults.vars.length + mooResults.objs.length) * 65 +
                        80,
                    }}
                  >
                    <thead>
                      <tr>
                        <th
                          style={{
                            padding: 5,
                            textAlign: "center",
                            color: P.mt,
                            borderBottom: `1px solid ${P.bd}`,
                            fontSize: 8,
                          }}
                        >
                          #
                        </th>
                        {mooResults.vars.map((v, i) => (
                          <th
                            key={"v" + i}
                            style={{
                              padding: 5,
                              textAlign: "center",
                              color: P.bl,
                              borderBottom: `1px solid ${P.bd}`,
                              fontSize: 8,
                            }}
                          >
                            {v}
                          </th>
                        ))}
                        {mooResults.objs.map((o, i) => (
                          <th
                            key={"o" + i}
                            style={{
                              padding: 5,
                              textAlign: "center",
                              color: mooResults.dirs[i] === "max" ? P.gn : P.rd,
                              borderBottom: `1px solid ${P.bd}`,
                              fontSize: 8,
                            }}
                          >
                            {o} ({mooResults.dirs[i]})
                          </th>
                        ))}
                        <th
                          style={{
                            padding: 5,
                            textAlign: "center",
                            color: P.mt,
                            borderBottom: `1px solid ${P.bd}`,
                            fontSize: 8,
                          }}
                        >
                          Algo
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {paretoFront.map((p, i) => {
                        const sel = selectedPareto.includes(i);
                        return (
                          <tr
                            key={i}
                            onClick={() => toggleParetoSelection(i)}
                            style={{
                              cursor: "pointer",
                              background: sel ? P.gn + "12" : "transparent",
                            }}
                          >
                            <td
                              style={{
                                padding: 4,
                                textAlign: "center",
                                fontWeight: 800,
                                fontSize: 10,
                                borderBottom: `1px solid ${P.bd}`,
                                color: sel ? P.gn : P.dm,
                              }}
                            >
                              P{i + 1}
                            </td>
                            {p.x.map((v, j) => (
                              <td
                                key={"x" + j}
                                style={{
                                  padding: 4,
                                  textAlign: "center",
                                  fontSize: 10,
                                  borderBottom: `1px solid ${P.bd}`,
                                  color: P.dm,
                                }}
                              >
                                {v.toFixed(3)}
                              </td>
                            ))}
                            {p.obj.map((v, j) => (
                              <td
                                key={"o" + j}
                                style={{
                                  padding: 4,
                                  textAlign: "center",
                                  fontSize: 10,
                                  fontWeight: 700,
                                  borderBottom: `1px solid ${P.bd}`,
                                  color: P.tx,
                                }}
                              >
                                {v.toFixed(4)}
                              </td>
                            ))}
                            <td
                              style={{
                                padding: 4,
                                textAlign: "center",
                                fontSize: 8,
                                borderBottom: `1px solid ${P.bd}`,
                                color: ALGO_COLORS[p.algo] || P.dm,
                              }}
                            >
                              {p.algo}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

                <div style={{ fontSize: 11, color: P.dm, marginBottom: 10 }}>
                  {selectedPareto.length > 0
                    ? `${selectedPareto.length} solution(s) selected`
                    : "All solutions will be transferred if none selected"}
                  {paretoFront.length > 20 && selectedPareto.length === 0 && (
                    <span style={{ color: P.or }}>
                      {" "}
                      \u2014 Consider selecting 10\u201320 for efficient MCDM
                    </span>
                  )}
                </div>

                <div style={{ display: "flex", gap: 6, marginBottom: 14 }}>
                  <Btn
                    small
                    onClick={() =>
                      setSelectedPareto(paretoFront.map((_, i) => i))
                    }
                    style={{ flex: 1 }}
                  >
                    Select All
                  </Btn>
                  <Btn
                    small
                    onClick={() => setSelectedPareto([])}
                    style={{ flex: 1 }}
                  >
                    Clear
                  </Btn>
                  <Btn
                    small
                    onClick={() =>
                      exportParetoCSV(
                        paretoFront,
                        mooResults.objs,
                        mooResults.vars
                      )
                    }
                    icon={"\u{1F4BE}"}
                    style={{ flex: 1 }}
                  >
                    Export CSV
                  </Btn>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <Btn onClick={() => setMooStep(1)}>{"\u2190"} Config</Btn>
                  <Btn
                    primary
                    onClick={transferToMCDM}
                    style={{ flex: 1 }}
                    icon={"\u{1F3AF}"}
                    glow
                  >
                    Send to MCDM {"\u2192"}
                  </Btn>
                </div>
              </div>
            )}
          </div>
        )}

        {/* ===== MCDM PHASE ===== */}
        {mode === "mcdm" && (
          <div>
            {step > 0 && step <= 6 && (
              <div style={{ display: "flex", gap: 3, margin: "0 0 20px" }}>
                {Array(6)
                  .fill(0)
                  .map((_, i) => (
                    <div
                      key={i}
                      style={{
                        flex: 1,
                        height: 3,
                        borderRadius: 2,
                        background: i < step ? P.cy : P.bd,
                        transition: "all .3s",
                      }}
                    />
                  ))}
              </div>
            )}

            {step === 0 && (
              <div style={{ textAlign: "center", paddingTop: 36 }}>
                <div style={{ fontSize: 56, marginBottom: 12 }}>
                  {"\u{1F3AF}"}
                </div>
                <h1
                  style={{
                    fontSize: 28,
                    fontWeight: 900,
                    margin: "0 0 6px",
                    background: `linear-gradient(135deg,${P.cy},${P.vi})`,
                    WebkitBackgroundClip: "text",
                    WebkitTextFillColor: "transparent",
                  }}
                >
                  MCDM Analysis
                </h1>
                <p
                  style={{
                    color: P.dm,
                    fontSize: 14,
                    margin: "0 0 36px",
                    lineHeight: 1.5,
                  }}
                >
                  8 methods. Define your problem. Get results.
                </p>
                <div style={{ textAlign: "left", marginBottom: 24 }}>
                  <label
                    style={{
                      fontSize: 11,
                      fontWeight: 700,
                      color: P.mt,
                      letterSpacing: 1,
                    }}
                  >
                    PROJECT NAME
                  </label>
                  <Fld
                    value={project}
                    onChange={setProject}
                    placeholder="e.g. Renewable Energy Selection"
                    style={{ marginTop: 6 }}
                  />
                </div>
                <Btn
                  primary
                  full
                  onClick={() => setStep(1)}
                  disabled={!project.trim()}
                >
                  Start Analysis
                </Btn>
                <Btn
                  onClick={() => setMode("home")}
                  full
                  style={{ marginTop: 10 }}
                >
                  {"\u2190"} Home
                </Btn>
              </div>
            )}

            {step === 1 && (
              <div>
                <StepHead
                  num={1}
                  title="Define Alternatives"
                  sub={alts.length + " alternatives. Min 2."}
                  phase={fromMOO ? "FROM PARETO" : "PHASE 2"}
                />
                <div
                  style={{ display: "flex", flexDirection: "column", gap: 8 }}
                >
                  {alts.map((a, i) => (
                    <div
                      key={i}
                      style={{ display: "flex", alignItems: "center", gap: 8 }}
                    >
                      <div
                        style={{
                          width: 26,
                          height: 26,
                          borderRadius: 8,
                          background: RC[i % RC.length] + "22",
                          color: RC[i % RC.length],
                          display: "flex",
                          alignItems: "center",
                          justifyContent: "center",
                          fontSize: 11,
                          fontWeight: 800,
                          flexShrink: 0,
                        }}
                      >
                        {"A" + (i + 1)}
                      </div>
                      <Fld
                        value={a}
                        onChange={(v) => uA(i, v)}
                        placeholder={"Alternative " + (i + 1)}
                      />
                      <IcoBtn
                        icon={"\u2212"}
                        onClick={() => rmAlt(i)}
                        color={P.rd}
                        disabled={alts.length <= 2}
                      />
                    </div>
                  ))}
                </div>
                <Btn
                  small
                  onClick={addAlt}
                  style={{ marginTop: 10, width: "100%" }}
                >
                  + Add Alternative
                </Btn>
                <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                  <Btn
                    onClick={() =>
                      fromMOO ? (setMode("moo"), setMooStep(3)) : setStep(0)
                    }
                  >
                    {"\u2190"} Back
                  </Btn>
                  <Btn
                    primary
                    onClick={() => setStep(2)}
                    disabled={alts.some((a) => !a.trim())}
                    style={{ flex: 1 }}
                  >
                    Next {"\u2192"}
                  </Btn>
                </div>
              </div>
            )}

            {step === 2 && (
              <div>
                <StepHead
                  num={2}
                  title="Define Criteria"
                  sub={crits.length + " criteria. Min 2."}
                />
                <div
                  style={{ display: "flex", flexDirection: "column", gap: 10 }}
                >
                  {crits.map((c, i) => (
                    <div
                      key={i}
                      style={{
                        background: P.cd,
                        borderRadius: 12,
                        padding: 12,
                        border: `1px solid ${P.bd}`,
                        position: "relative",
                      }}
                    >
                      <div style={{ position: "absolute", top: 8, right: 8 }}>
                        <IcoBtn
                          icon={"\u00D7"}
                          onClick={() => rmCrit(i)}
                          color={P.rd}
                          sz={24}
                          disabled={crits.length <= 2}
                        />
                      </div>
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 6,
                          marginBottom: 8,
                        }}
                      >
                        <Chip color={c.type === "b" ? P.gn : P.rd} active>
                          {c.type === "b" ? "\u25B2 MAX" : "\u25BC MIN"}
                        </Chip>
                        <span style={{ fontSize: 10, color: P.mt }}>
                          {"C" + (i + 1)}
                        </span>
                      </div>
                      <Fld
                        value={c.name}
                        onChange={(v) => uC(i, "name", v)}
                        placeholder={"Criterion " + (i + 1)}
                        small
                      />
                      <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                        <button
                          onClick={() => uC(i, "type", "b")}
                          style={{
                            flex: 1,
                            padding: 7,
                            borderRadius: 7,
                            border: "none",
                            background: c.type === "b" ? P.gn + "28" : P.bd,
                            color: c.type === "b" ? P.gn : P.mt,
                            fontWeight: 700,
                            fontSize: 11,
                            cursor: "pointer",
                          }}
                        >
                          {"\u25B2"} Maximize
                        </button>
                        <button
                          onClick={() => uC(i, "type", "c")}
                          style={{
                            flex: 1,
                            padding: 7,
                            borderRadius: 7,
                            border: "none",
                            background: c.type === "c" ? P.rd + "28" : P.bd,
                            color: c.type === "c" ? P.rd : P.mt,
                            fontWeight: 700,
                            fontSize: 11,
                            cursor: "pointer",
                          }}
                        >
                          {"\u25BC"} Minimize
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
                <Btn
                  small
                  onClick={addCrit}
                  style={{ marginTop: 10, width: "100%" }}
                >
                  + Add Criterion
                </Btn>
                <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                  <Btn onClick={() => setStep(1)}>{"\u2190"} Back</Btn>
                  <Btn
                    primary
                    onClick={() => setStep(3)}
                    disabled={crits.some((c) => !c.name.trim())}
                    style={{ flex: 1 }}
                  >
                    Next {"\u2192"}
                  </Btn>
                </div>
              </div>
            )}

            {step === 3 && (
              <div>
                <StepHead
                  num={3}
                  title="Assign Weights"
                  sub={"Must sum to 1.00. Current: " + wS.toFixed(4)}
                />
                <div
                  style={{ display: "flex", flexDirection: "column", gap: 8 }}
                >
                  {crits.map((c, i) => (
                    <div
                      key={i}
                      style={{ display: "flex", alignItems: "center", gap: 8 }}
                    >
                      <div
                        style={{
                          minWidth: 75,
                          fontSize: 11,
                          color: P.dm,
                          overflow: "hidden",
                          textOverflow: "ellipsis",
                          whiteSpace: "nowrap",
                        }}
                      >
                        {c.name}
                      </div>
                      <Fld
                        type="number"
                        value={weights[i]}
                        onChange={(v) => uW(i, v)}
                        small
                        center
                        style={{ flex: 1, maxWidth: 85 }}
                      />
                      <div
                        style={{
                          flex: 1,
                          height: 5,
                          borderRadius: 3,
                          background: P.bd,
                          overflow: "hidden",
                        }}
                      >
                        <div
                          style={{
                            width: `${Math.min(weights[i] * 100, 100)}%`,
                            height: "100%",
                            background: P.cy,
                            borderRadius: 3,
                          }}
                        />
                      </div>
                    </div>
                  ))}
                </div>
                <div
                  style={{
                    marginTop: 10,
                    padding: 10,
                    borderRadius: 8,
                    background: wOk ? P.gn + "12" : P.rd + "12",
                    fontSize: 13,
                    fontWeight: 700,
                    color: wOk ? P.gn : P.rd,
                    textAlign: "center",
                  }}
                >
                  {"Sum = " +
                    wS.toFixed(4) +
                    (wOk ? " \u2713" : " \u2014 must be 1.00")}
                </div>
                <Btn
                  small
                  onClick={eqW}
                  style={{ marginTop: 8, width: "100%" }}
                >
                  {"Equal Weights (" + (1 / crits.length).toFixed(3) + ")"}
                </Btn>
                <div style={{ display: "flex", gap: 10, marginTop: 16 }}>
                  <Btn
                    onClick={() =>
                      fromMOO ? (setMode("moo"), setMooStep(3)) : setStep(2)
                    }
                  >
                    {"\u2190"} Back
                  </Btn>
                  <Btn
                    primary
                    onClick={() => setStep(4)}
                    disabled={!wOk}
                    style={{ flex: 1 }}
                  >
                    Next {"\u2192"}
                  </Btn>
                </div>
              </div>
            )}

            {step === 4 && (
              <div>
                <StepHead
                  num={4}
                  title="Decision Matrix"
                  sub={
                    alts.length +
                    " \u00D7 " +
                    crits.length +
                    ". All values > 0."
                  }
                />
                <div
                  style={{
                    overflowX: "auto",
                    borderRadius: 12,
                    border: `1px solid ${P.bd}`,
                  }}
                >
                  <table
                    style={{
                      width: "100%",
                      borderCollapse: "collapse",
                      fontSize: 11,
                      minWidth: crits.length * 68 + 80,
                    }}
                  >
                    <thead>
                      <tr style={{ background: P.cd }}>
                        <th
                          style={{
                            padding: "8px 6px",
                            textAlign: "left",
                            color: P.mt,
                            borderBottom: `1px solid ${P.bd}`,
                            position: "sticky",
                            left: 0,
                            background: P.cd,
                            zIndex: 1,
                            minWidth: 60,
                          }}
                        ></th>
                        {crits.map((c, j) => (
                          <th
                            key={j}
                            style={{
                              padding: "8px 4px",
                              textAlign: "center",
                              color: P.cy,
                              borderBottom: `1px solid ${P.bd}`,
                              fontSize: 9,
                              fontWeight: 800,
                              minWidth: 58,
                            }}
                          >
                            {c.name || "C" + (j + 1)}
                            <br />
                            <span
                              style={{
                                color: c.type === "b" ? P.gn : P.rd,
                                fontSize: 8,
                              }}
                            >
                              {c.type === "b" ? "\u25B2" : "\u25BC"}
                            </span>
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {alts.map((a, i) => (
                        <tr key={i}>
                          <td
                            style={{
                              padding: 6,
                              color: RC[i % RC.length],
                              fontWeight: 700,
                              fontSize: 10,
                              whiteSpace: "nowrap",
                              borderBottom: `1px solid ${P.bd}`,
                              position: "sticky",
                              left: 0,
                              background: P.bg,
                              zIndex: 1,
                            }}
                          >
                            {a || "A" + (i + 1)}
                          </td>
                          {crits.map((_, j) => (
                            <td
                              key={j}
                              style={{
                                padding: 3,
                                borderBottom: `1px solid ${P.bd}`,
                              }}
                            >
                              <input
                                type="number"
                                inputMode="decimal"
                                value={
                                  matrix[i] && matrix[i][j] ? matrix[i][j] : ""
                                }
                                onChange={(e) => uM(i, j, e.target.value)}
                                style={{
                                  width: "100%",
                                  minWidth: 48,
                                  background: P.sf,
                                  border: `1px solid ${P.bd}`,
                                  borderRadius: 6,
                                  padding: "8px 4px",
                                  color: P.tx,
                                  fontSize: 13,
                                  textAlign: "center",
                                  boxSizing: "border-box",
                                  outline: "none",
                                }}
                              />
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {!mOk && (
                  <div
                    style={{
                      marginTop: 8,
                      fontSize: 12,
                      color: P.rd,
                      textAlign: "center",
                    }}
                  >
                    All values must be &gt; 0
                  </div>
                )}
                <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                  <Btn onClick={() => setStep(3)}>{"\u2190"} Back</Btn>
                  <Btn
                    primary
                    onClick={() => setStep(5)}
                    disabled={!mOk}
                    style={{ flex: 1 }}
                  >
                    Review {"\u2192"}
                  </Btn>
                </div>
              </div>
            )}

            {step === 5 && (
              <div>
                <StepHead
                  num={5}
                  title="Launch Analysis"
                  sub="Review and run all 8 MCDM methods"
                />
                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 14,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                  }}
                >
                  {fromMOO && (
                    <Chip color={P.vi} active style={{ marginBottom: 8 }}>
                      From Pareto Front
                    </Chip>
                  )}
                  <div
                    style={{
                      fontSize: 15,
                      fontWeight: 800,
                      color: P.cy,
                      marginBottom: 10,
                    }}
                  >
                    {project}
                  </div>
                  <div style={{ fontSize: 12, color: P.dm, marginBottom: 8 }}>
                    {alts.length + " alts \u00D7 " + crits.length + " criteria"}
                  </div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>
                    {alts.map((a, i) => (
                      <Chip key={i} color={RC[i % RC.length]}>
                        {a}
                      </Chip>
                    ))}
                  </div>
                  <div
                    style={{
                      display: "flex",
                      flexWrap: "wrap",
                      gap: 5,
                      marginTop: 8,
                    }}
                  >
                    {crits.map((c, i) => (
                      <Chip key={i} color={c.type === "b" ? P.gn : P.rd}>
                        {c.name + " (" + weights[i] + ")"}
                      </Chip>
                    ))}
                  </div>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <Btn onClick={() => setStep(4)}>{"\u2190"} Back</Btn>
                  <Btn
                    primary
                    onClick={runMCDM}
                    style={{ flex: 1 }}
                    icon={"\u{1F680}"}
                  >
                    Run All 8 Methods
                  </Btn>
                </div>
              </div>
            )}

            {step === 6 && results && (
              <div>
                <StepHead num={6} title="Results" sub={project} />
                <EditBar setStep={setStep} />
                <div style={{ display: "flex", gap: 8, marginBottom: 16 }}>
                  <Btn
                    small
                    onClick={doExportCSV}
                    icon={"\u{1F4BE}"}
                    style={{ flex: 1 }}
                  >
                    CSV
                  </Btn>
                  <Btn
                    small
                    onClick={doExportSVG}
                    icon={"\u{1F4CA}"}
                    style={{ flex: 1 }}
                  >
                    SVG
                  </Btn>
                  <Btn
                    small
                    onClick={runMCDM}
                    icon={"\u{1F504}"}
                    style={{ flex: 1 }}
                  >
                    Re-run
                  </Btn>
                </div>
                {exportMsg && (
                  <div
                    style={{
                      textAlign: "center",
                      padding: 8,
                      borderRadius: 8,
                      background: P.gn + "22",
                      color: P.gn,
                      fontSize: 12,
                      fontWeight: 700,
                      marginBottom: 12,
                    }}
                  >
                    {exportMsg}
                  </div>
                )}

                <div
                  style={{
                    background: `linear-gradient(135deg,${P.gn}18,${P.cy}08)`,
                    borderRadius: 16,
                    padding: 18,
                    border: `2px solid ${P.gn}33`,
                    marginBottom: 18,
                    textAlign: "center",
                  }}
                >
                  <div style={{ fontSize: 38, marginBottom: 2 }}>
                    {"\u{1F3C6}"}
                  </div>
                  <div
                    style={{
                      fontSize: 10,
                      fontWeight: 800,
                      color: P.gn,
                      letterSpacing: 2.5,
                      textTransform: "uppercase",
                    }}
                  >
                    Best Alternative
                  </div>
                  <div
                    style={{ fontSize: 24, fontWeight: 900, margin: "4px 0" }}
                  >
                    {alts[results.wi]}
                  </div>
                  <div style={{ fontSize: 12, color: P.dm }}>
                    {"Won " +
                      results.wins[results.wi] +
                      "/" +
                      results.methods.length +
                      " \u00B7 Avg: " +
                      results.avg[results.wi].toFixed(2) +
                      " \u00B7 Borda: " +
                      results.borda[results.wi]}
                  </div>
                </div>

                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 14,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                  }}
                >
                  <div
                    style={{
                      fontSize: 11,
                      fontWeight: 800,
                      color: P.mt,
                      letterSpacing: 1,
                      textTransform: "uppercase",
                      marginBottom: 10,
                    }}
                  >
                    CONSENSUS RANKING
                  </div>
                  {sortedAlts.map((item, rank) => (
                    <div
                      key={item.i}
                      style={{
                        display: "flex",
                        alignItems: "center",
                        gap: 8,
                        padding: "9px 0",
                        borderBottom:
                          rank < alts.length - 1 ? `1px solid ${P.bd}` : "none",
                      }}
                    >
                      <Medal rank={rank + 1} />
                      <div style={{ flex: 1 }}>
                        <div style={{ fontWeight: 700, fontSize: 13 }}>
                          {item.a}
                        </div>
                        <div style={{ fontSize: 10, color: P.mt }}>
                          {"Avg: " +
                            item.av.toFixed(2) +
                            " \u00B7 Wins: " +
                            item.w}
                        </div>
                      </div>
                      <div
                        style={{
                          fontWeight: 800,
                          fontSize: 16,
                          color: RC[rank % RC.length],
                        }}
                      >
                        {item.b}
                      </div>
                    </div>
                  ))}
                </div>

                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 14,
                    border: `1px solid ${P.bd}`,
                    marginBottom: 14,
                  }}
                >
                  <HBar
                    id="borda-chart"
                    data={results.borda}
                    labels={alts}
                    colors={alts.map((_, i) => RC[i % RC.length])}
                    title="Borda Scores"
                  />
                </div>

                <div
                  style={{
                    fontSize: 11,
                    fontWeight: 800,
                    color: P.mt,
                    letterSpacing: 1,
                    textTransform: "uppercase",
                    marginBottom: 8,
                  }}
                >
                  METHOD DETAILS (tap to expand)
                </div>
                {results.methods.map((r, mi) => (
                  <div
                    key={mi}
                    onClick={() => setOpenM(openM === mi ? null : mi)}
                    style={{
                      background: P.cd,
                      borderRadius: 12,
                      padding: 12,
                      border: `1px solid ${openM === mi ? P.cy : P.bd}`,
                      marginBottom: 6,
                      cursor: "pointer",
                    }}
                  >
                    <div
                      style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                      }}
                    >
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 8,
                        }}
                      >
                        <span style={{ fontWeight: 800, fontSize: 13 }}>
                          {r.id}
                        </span>
                        <span style={{ fontSize: 10, color: P.mt }}>
                          {r.name}
                        </span>
                      </div>
                      <Chip color={P.gn}>{alts[r.ranks.indexOf(1)]}</Chip>
                    </div>
                    {openM === mi && (
                      <div
                        style={{
                          marginTop: 10,
                          paddingTop: 10,
                          borderTop: `1px solid ${P.bd}`,
                        }}
                      >
                        <HBar
                          data={r.sc}
                          labels={alts}
                          colors={alts.map((_, i) => RC[i % RC.length])}
                          title={r.id + " Scores"}
                        />
                        {[
                          ...alts.map((a, i) => ({
                            a,
                            s: r.sc[i],
                            rk: r.ranks[i],
                          })),
                        ]
                          .sort((a, b) => a.rk - b.rk)
                          .map((item, k) => (
                            <div
                              key={k}
                              style={{
                                display: "flex",
                                alignItems: "center",
                                gap: 6,
                                fontSize: 11,
                                color: P.dm,
                                marginBottom: 3,
                              }}
                            >
                              <span
                                style={{
                                  fontWeight: 800,
                                  color: RC[k % RC.length],
                                  width: 18,
                                }}
                              >
                                {"#" + item.rk}
                              </span>
                              <span style={{ flex: 1 }}>{item.a}</span>
                              <span style={{ fontWeight: 700, color: P.tx }}>
                                {item.s.toFixed(4)}
                              </span>
                            </div>
                          ))}
                      </div>
                    )}
                  </div>
                ))}

                <div
                  style={{
                    background: P.cd,
                    borderRadius: 12,
                    padding: 12,
                    border: `1px solid ${P.bd}`,
                    marginTop: 14,
                    overflowX: "auto",
                  }}
                >
                  <div
                    style={{
                      fontSize: 11,
                      fontWeight: 800,
                      color: P.mt,
                      letterSpacing: 1,
                      textTransform: "uppercase",
                      marginBottom: 8,
                    }}
                  >
                    RANKING MATRIX
                  </div>
                  <table
                    style={{
                      width: "100%",
                      borderCollapse: "collapse",
                      fontSize: 10,
                      minWidth: results.methods.length * 42 + 70,
                    }}
                  >
                    <thead>
                      <tr>
                        <th
                          style={{
                            padding: 5,
                            textAlign: "left",
                            color: P.mt,
                            borderBottom: `1px solid ${P.bd}`,
                            position: "sticky",
                            left: 0,
                            background: P.cd,
                          }}
                        ></th>
                        {results.methods.map((r, i) => (
                          <th
                            key={i}
                            style={{
                              padding: 5,
                              textAlign: "center",
                              color: P.cy,
                              borderBottom: `1px solid ${P.bd}`,
                              fontSize: 8,
                              fontWeight: 800,
                            }}
                          >
                            {r.id}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {alts.map((a, i) => (
                        <tr
                          key={i}
                          style={{
                            background:
                              i === results.wi ? P.gn + "0a" : "transparent",
                          }}
                        >
                          <td
                            style={{
                              padding: 5,
                              fontWeight: 700,
                              color: RC[i % RC.length],
                              fontSize: 9,
                              whiteSpace: "nowrap",
                              borderBottom: `1px solid ${P.bd}`,
                              position: "sticky",
                              left: 0,
                              background: P.cd,
                            }}
                          >
                            {a}
                          </td>
                          {results.methods.map((r, j) => (
                            <td
                              key={j}
                              style={{
                                padding: 5,
                                textAlign: "center",
                                fontWeight: 800,
                                fontSize: 11,
                                borderBottom: `1px solid ${P.bd}`,
                                color:
                                  r.ranks[i] === 1
                                    ? P.gn
                                    : r.ranks[i] === alts.length
                                    ? P.rd
                                    : P.dm,
                              }}
                            >
                              {r.ranks[i]}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                  {fromMOO && (
                    <Btn
                      onClick={() => {
                        setMode("moo");
                        setMooStep(3);
                      }}
                      icon={"\u{1F4CA}"}
                    >
                      {"\u2190"} Pareto
                    </Btn>
                  )}
                  <Btn
                    onClick={() => {
                      resetMCDM();
                      setMode("home");
                    }}
                    full={!fromMOO}
                    style={{ flex: fromMOO ? 1 : undefined }}
                  >
                    New Analysis
                  </Btn>
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
