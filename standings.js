// Расстановка пар в группе по правилам клуба — общая для сайта (index.html) и админки (admin.html),
// чтобы места везде считались одинаково. roundLabel(round, k, n) — подпись игры k из n для подсказки.
function rankPairs(g, roundLabel){
  const gamesOf = m => m.games || (m.score ? [m.score] : null);
  const rows = g.pairs.map((p, i) => ({i, p, w:0, pf:0, pa:0, games:[]}));
  [...g.matches].sort((a,b) => a.round - b.round).forEach(m => {
    const gs = gamesOf(m), a = rows[m.p1], b = rows[m.p2];
    if (!gs) { a.games.push({r:m.round, todo:true}); b.games.push({r:m.round, todo:true}); return; }
    gs.forEach(([s1, s2], k) => {
      a.pf += s1; a.pa += s2; b.pf += s2; b.pa += s1;
      if (s1 > s2) a.w++; else b.w++;
      const tt = roundLabel(m.round, k, gs.length);
      a.games.push({r:m.round, won:s1 > s2, s:`${tt}: ${s1}:${s2}`});
      b.games.push({r:m.round, won:s2 > s1, s:`${tt}: ${s2}:${s1}`});
    });
  });
  rows.forEach(r => r.d = r.pf - r.pa);
  // правило клуба: победы → разница очков → личная встреча → набранные очки.
  // Личная встреча при равенстве 3+ пар — мини-турнир: игры, выигранные друг у друга.
  // Набранные очки — только когда личная встреча не решает (круг или 1:1). Если равны и они — общее место.
  const key = r => `${r.w}|${r.d}`, tied = {};
  rows.forEach(r => (tied[key(r)] ||= []).push(r.i));
  rows.forEach(r => { const ids = tied[key(r)]; r.h = 0;
    if (ids.length > 1) g.matches.forEach(m => { const gs = gamesOf(m); if (!gs || !ids.includes(m.p1) || !ids.includes(m.p2)) return;
      gs.forEach(([a, b]) => { if ((m.p1 === r.i && a > b) || (m.p2 === r.i && b > a)) r.h++; }); }); });
  const cmp = (x, y) => y.w - x.w || y.d - x.d || y.h - x.h || y.pf - x.pf;
  rows.sort(cmp);
  rows.forEach(r => r.place = 1 + rows.filter(o => cmp(o, r) < 0).length);
  return rows;
}
