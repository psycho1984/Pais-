/* CHANCE LAB V14.3 - Historical Intelligence, Hit Breakdown & Systems Engine */
window.ChanceSystems = (function(){
  const SUITS = ['♣','♦','♥','♠'];
  const SUIT_NAMES = ['תלתן (♣)','יהלום (♦)','לב (♥)','עלה (♠)'];
  const RANKS = ['7','8','9','10','J','Q','K','A'];

  function decodeRow(code){
    return [code&7, (code>>3)&7, (code>>6)&7, (code>>9)&7];
  }

  function rankStats(rows){
    const total = rows.length || 1;
    const rankCounts = Array(8).fill(0);
    const suitRankCounts = Array.from({length:4},()=>Array(8).fill(0));
    const pairCounts = new Map();
    const tripleCounts = new Map();
    const lastSeenRank = Array(8).fill(-1);

    rows.forEach((r, idx)=>{
      const cards = decodeRow(r[2]);
      const uniq = [...new Set(cards)].sort((a,b)=>a-b);
      cards.forEach((v,s)=>{
        rankCounts[v]++;
        suitRankCounts[s][v]++;
        lastSeenRank[v] = idx;
      });
      for(let i=0;i<uniq.length;i++){
        for(let j=i+1;j<uniq.length;j++){
          const k = uniq[i]+'-'+uniq[j];
          pairCounts.set(k, (pairCounts.get(k)||0)+1);
        }
      }
      if(uniq.length>=3){
        for(let i=0;i<uniq.length;i++){
          for(let j=i+1;j<uniq.length;j++){
            for(let l=j+1;l<uniq.length;l++){
              const k = uniq[i]+'-'+uniq[j]+'-'+uniq[l];
              tripleCounts.set(k, (tripleCounts.get(k)||0)+1);
            }
          }
        }
      }
    });

    const scoredRanks = RANKS.map((label, r)=>{
      const gap = lastSeenRank[r] >= 0 ? (rows.length - 1 - lastSeenRank[r]) : rows.length;
      const freq = rankCounts[r] / (total * 4);
      const hotScore = freq * 100 + Math.min(gap, 12) * 0.8;
      return { rank:r, label, count:rankCounts[r], freq, gap, hotScore };
    }).sort((a,b)=>b.hotScore-a.hotScore);

    const topPairs = [...pairCounts.entries()].sort((a,b)=>b[1]-a[1]).slice(0,8).map(([k,c])=>{
      const [a,b] = k.split('-').map(Number);
      return { ranks:[a,b], label:RANKS[a]+' + '+RANKS[b], count:c, pct:c/total };
    });

    const topTriples = [...tripleCounts.entries()].sort((a,b)=>b[1]-a[1]).slice(0,6).map(([k,c])=>{
      const [a,b,d] = k.split('-').map(Number);
      return { ranks:[a,b,d], label:RANKS[a]+' + '+RANKS[b]+' + '+RANKS[d], count:c, pct:c/total };
    });

    const suitRecommendations = SUITS.map((sym, s)=>{
      const arr = suitRankCounts[s].map((cnt,r)=>({r,cnt})).sort((a,b)=>b.cnt-a.cnt);
      return {
        suit:s, symbol:sym, name:SUIT_NAMES[s],
        topRank:arr[0].r, topLabel:RANKS[arr[0].r], topCount:arr[0].cnt,
        secondRank:arr[1].r, secondLabel:RANKS[arr[1].r]
      };
    });

    return { total:rows.length, scoredRanks, topPairs, topTriples, suitRecommendations };
  }

  function buildSystems(rows, userRanks=[]){
    const st = rankStats(rows);
    const r1 = st.scoredRanks[0]?.rank ?? 0;
    const r2 = st.scoredRanks[1]?.rank ?? 1;
    const r3 = st.scoredRanks[2]?.rank ?? 2;
    const r4 = st.scoredRanks[3]?.rank ?? 3;
    const pair1 = st.topPairs[0]?.ranks || [r1,r2];
    const trip1 = st.topTriples[0]?.ranks || [r1,r2,r3];
    const uPick = userRanks.filter(Number.isInteger);

    return [
      {
        id:'sys_card_1',
        name:'שיטת עוגן 1 (קלף מוביל)',
        tier:'שלב 1 — קלף אחד',
        description:'בחירת הקלף בעל השקלול הגבוה ביותר מההיסטוריה (שכיחות + פער).',
        picks:[RANKS[r1]],
        confidence:'בסיס'
      },
      {
        id:'sys_suit_exact',
        name:'שיטת צבע ומיקום מדויק',
        tier:'שלב 2 — קלף + צבע/מיקום',
        description:'התאמת הקלף החזק ביותר לכל סדרה לפי שכיחות היסטורית בסדרה.',
        picks:st.suitRecommendations.map(x=>x.symbol+x.topLabel),
        confidence:'ממוקד'
      },
      {
        id:'sys_pair_win',
        name:'שיטת כפול (בסגנון ווינר)',
        tier:'שלב 3 — 2 קלפים',
        description:'זוג הקלפים המוביל בהיסטוריה + גיבוי כפול לקלף השני.',
        picks:[RANKS[pair1[0]], RANKS[pair1[1]]],
        confidence:'בינוני'
      },
      {
        id:'sys_triple_combo',
        name:'שיטת משולש / שיטתי',
        tier:'שלב 4 — 3+ קלפים',
        description:'שלישיית הקלפים החזקה ביותר מהיסטוריית ההגרלות לבדיקת כיסוי.',
        picks:trip1.map(x=>RANKS[x]),
        confidence:'רחב'
      },
      {
        id:'sys_hybrid_user',
        name:'שיטת היברידית (מערכת + ניחוש שלך)',
        tier:'שילוב אישי',
        description:'משלבת את העוגן ההיסטורי של המערכת עם הבחירות הידניות שלך.',
        picks:[RANKS[r1], RANKS[r2], ...(uPick.slice(0,2).map(x=>RANKS[x]))],
        confidence:'מותאם אישית'
      }
    ];
  }

  function evaluateSystemsOnHistory(rows, limit=1000){
    const slice = rows.slice(-Math.min(limit, rows.length));
    const st = rankStats(slice);
    const r1 = st.scoredRanks[0]?.rank ?? 0;
    const pairSet = new Set(st.topPairs[0]?.ranks || []);
    const tripSet = new Set(st.topTriples[0]?.ranks || []);
    const suitTop = st.suitRecommendations.map(x=>x.topRank);

    let card1Hits=0, suitExactHits=0, pair2Hits=0, triple3Hits=0;
    slice.forEach(r=>{
      const cards = decodeRow(r[2]);
      const set = new Set(cards);
      if(set.has(r1)) card1Hits++;
      let sMatch=0;
      cards.forEach((v,i)=>{ if(v===suitTop[i]) sMatch++; });
      if(sMatch>=1) suitExactHits++;
      const pMatch = [...pairSet].filter(v=>set.has(v)).length;
      if(pMatch>=2) pair2Hits++;
      const tMatch = [...tripSet].filter(v=>set.has(v)).length;
      if(tMatch>=3) triple3Hits++;
    });

    const n = slice.length || 1;
    return {
      sampleSize:slice.length,
      card1:{hits:card1Hits, rate:card1Hits/n},
      suitExact:{hits:suitExactHits, rate:suitExactHits/n},
      pair2:{hits:pair2Hits, rate:pair2Hits/n},
      triple3:{hits:triple3Hits, rate:triple3Hits/n}
    };
  }

  return { rankStats, buildSystems, evaluateSystemsOnHistory, decodeRow };
})();
