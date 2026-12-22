
/* Chart reading layer for the 2027 outlook page. It runs before the page's own script, which calls these hooks:
   - leadReading: every view of a lead chart keeps a reading beside it. A reading is either written for the view
     (READINGS below, from the numbers the view shows) or built from the view's quarterly samples.
   - soloBoard: when a firm is picked in a quarterly path chart, the chart draws that firm alone and the board above
     the chart lists the firm's numbers against each quarter's median. */
(function () {
  'use strict';
  if (window.outlookUx && window.outlookUx.leadReading) return;

  var esc = function (text) {
    return String(text).replace(/[&<>"]/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; });
  };
  var isEn = function () { return document.documentElement.lang === 'en'; };
  var text = function (source) { return window.outlookI18n?.text(source) ?? source; };
  var currentReadings = new Map();
  var shortLabel = function (label) { return String(label).replace(/^20(\d{2})Q/, '$1Q'); };
  var periodName = function (label) {
    var match = /^(\d{4})Q([1-4])$/.exec(label);
    if (!match) return String(label);
    if (isEn()) return match[2] === '4' ? 'year-end ' + match[1] : 'Q' + match[2] + ' ' + match[1];
    return match[2] === '4' ? match[1] + ' 年底' : match[1] + ' 年第 ' + match[2] + ' 季';
  };
  var finite = function (value) { return typeof value === 'number' && isFinite(value); };

  /* Readings written for the views that are not quarterly paths. Each one restates numbers the view itself shows. */
  var READINGS = {
    'defaults|S&P 公開 SG（美歐）': {
      h: 'S&P 基準：美國違約率持平，歐洲回落',
      p: 'S&P Ratings 的投機級企業過去 12 個月違約率基準，美國由 2026 年 9 月的 3.70% 到 2027 年 9 月的 3.75%，幾乎不動；歐洲由 3.50% 降到 3.00%。兩地方向不同，比較時要分開看。',
      en: {h: 'S&P baseline: US defaults hold steady while Europe falls',
        p: 'In the S&P Ratings baseline, the trailing 12-month speculative-grade corporate default rate barely moves in the US, from 3.70% in September 2026 to 3.75% in September 2027. The European rate falls from 3.50% to 3.00% over the same period. Compare the two markets separately.'}
    },
    'defaults|美國 HY 違約率（按母體）': {
      h: '同樣叫美國 HY 違約率，各家數字差一倍以上',
      p: '2027 年的預測從 UBS CIO 的約 2.00% 到 DB 年底的 4.40%。BofA 自己就有兩個數字，按面額 2.50%、按發行人 3.30%；S&P Ratings 的 3.75% 是截至 2027 年 9 月的過去 12 個月。計算母體與加權方式不同，不宜直接排名。',
      en: {h: 'US HY default forecasts vary by more than twofold across definitions',
        p: 'The 2027 forecasts range from about 2.00% at UBS CIO to 4.40% at year-end at DB. BofA reports 2.50% by face value and 3.30% by issuer. S&P Ratings projects 3.75% for the 12 months through September 2027. Differences in coverage and weighting prevent a direct ranking.'}
    },
    'issuance|AI／Hyperscaler 與其他工具': {
      h: 'Hyperscaler IG 發債預估 2,250–4,400 億美元，差在涵蓋範圍',
      p: '2027 年 hyperscaler 的 IG 發債，JPM（Research）只算美國為 2,250 億美元，JPM（AM）算美元 IG 為 2,650 億，DB 估全球 2,800–3,200 億，GS（Research）算五家跨幣別為 4,400 億美元。JPM（Research）另估美國 AI 相關 IG 總發行 4,500 億美元，含資料中心與 GPU 融資，槓桿融資 650 億、證券化 250–350 億美元另計。',
      en: {h: 'Hyperscaler IG issuance forecasts range from USD 225bn to 440bn across different definitions',
        p: 'For 2027 hyperscaler IG issuance, JPM (Research) estimates USD 225bn for the US alone. JPM (AM) estimates USD 265bn in USD IG, DB estimates USD 280–320bn globally, and GS (Research) estimates USD 440bn across currencies for five firms. JPM (Research) also projects USD 450bn in gross US AI-related IG issuance, including data center and GPU financing, plus USD 65bn of leveraged finance and USD 25–35bn of securitization.'}
    },
    'issuance|幣別與廣義融資': {
      h: '把私募與承諾算進來，AI 融資規模到 5,400–6,850 億美元',
      p: 'ING 估 hyperscaler 直接發債，美元 1,900 億、全球 2,800 億美元。範圍放大到公開加私募後，JPM（Research）估全球 AI 信用融資 5,400–5,500 億美元；BofA 的廣義美元口徑為 6,850 億美元，其中 3,530 億是私募及雙邊融資，且含部分承諾。',
      en: {h: 'AI financing reaches USD 540–685bn with private deals and commitments included',
        p: 'ING estimates direct hyperscaler issuance at USD 190bn in USD bonds and USD 280bn globally. Across public and private markets, JPM (Research) estimates global AI credit financing at USD 540–550bn. BofA’s broader USD measure is USD 685bn, including USD 353bn in private and bilateral financing and some commitments.'}
    },
    'issuance|未明 gross/net': {
      h: 'MS 的 2.50 兆美元口徑未明，單獨列出',
      p: 'MS 估 2027 年美國 IG 發行 2.50 兆美元，但原文沒有交代是總發行還是淨發行。這個數字高於五家總發行預測的最高值 2.40 兆美元，因此不和其他機構合併統計。',
      en: {h: 'MS’s USD 2.50tn estimate is listed separately because its basis is unclear',
        p: 'MS projects USD 2.50tn of US IG issuance in 2027 without specifying gross or net issuance. The figure exceeds USD 2.40tn, the highest gross issuance forecast among five firms, and is excluded from their statistics.'}
    },
    'issuance|2026 官方監測': {
      h: '官方數字：AI 相關發債三年放大五倍以上',
      p: 'Fed 統計，先進運算相關債務發行由 2023 年全年的 1,300 億美元，增加到 2026 年前 10 個月的 6,800 億美元以上，占非金融 IG 公司發債的比重由不到 6% 升到約 31%。BoE 估 2026 全年 hyperscaler 發債 3,050 億美元，約占全球 IG 發行的 8%。',
      en: {h: 'Official figures show AI-related debt issuance more than quintupled in three years',
        p: 'Fed data show advanced computing-related debt issuance rising from USD 130bn in full-year 2023 to over USD 680bn in the first 10 months of 2026. Its share of nonfinancial IG corporate issuance climbed from under 6% to around 31%. The BoE estimates hyperscaler issuance of USD 305bn for full-year 2026, about 8% of global IG issuance.'}
    },
    'issuance|美國 IG／HY 發行（按口徑）': {
      h: '總發行約 2 兆美元上下，扣掉到期後的淨發行約一半',
      p: '美國 IG 總發行五家估 1.90–2.40 兆美元；淨發行只有兩家，GS（Research）1.15 兆、JPM（Research）1.06 兆美元。GS（Research）另估美國 HY 總發行 3,750 億、淨發行 1,150 億美元。衡量市場要承接多少新增供給時，淨發行比總發行更接近。',
      en: {h: 'Gross issuance is around USD 2tn, with net issuance about half that after maturities',
        p: 'Five firms project USD 1.90–2.40tn in gross US IG issuance. Two give net figures: USD 1.15tn at GS (Research) and USD 1.06tn at JPM (Research). GS (Research) also estimates US HY issuance at USD 375bn gross and USD 115bn net. Net issuance better measures how much new supply the market must absorb.'}
    },
    'fiscal|歐洲市場淨供給': {
      h: '歐洲只有德國淨供給增加，義大利與歐盟減三成以上',
      p: 'GS（Research）估 2027 年市場淨供給，德國由 2,320 億增至 2,530 億歐元（+9.1%），是唯一增加的市場；義大利由 1,750 億減到 1,160 億歐元（−33.7%），歐盟由 1,690 億減到 1,060 億歐元（−37.3%）。法國、西班牙小幅減少，荷蘭持平。',
      en: {h: 'Germany is the only European market with rising net supply. Italy and the EU fall by more than 30%',
        p: 'GS (Research) projects German net market supply rising from EUR 232bn to EUR 253bn (+9.1%) in 2027, the only increase in the group. Italy falls from EUR 175bn to EUR 116bn (−33.7%) and the EU from EUR 169bn to EUR 106bn (−37.3%). France and Spain fall slightly, while the Netherlands is flat.'}
    },
    'fiscal|G4 政府淨發行': {
      h: '政府淨發行：美國、日本增加，歐元區與英國減少',
      p: 'GS（Research）估 2027 年政府淨發行，美國由 2.08 兆增至 2.15 兆美元（+3.5%），日本由 18 兆增至 21 兆日圓（+16.7%）；歐元區由 6,490 億減到 5,750 億歐元（−11.4%），英國由 1,310 億減到 1,230 億英鎊（−6.1%）。這是扣除央行買賣之前的數字。',
      en: {h: 'Government net issuance rises in the US and Japan and falls in the euro area and UK',
        p: 'GS (Research) projects 2027 government net issuance rising from USD 2.08tn to USD 2.15tn (+3.5%) in the US and from JPY 18tn to JPY 21tn (+16.7%) in Japan. The euro area falls from EUR 649bn to EUR 575bn (−11.4%) and the UK from GBP 131bn to GBP 123bn (−6.1%). The figures are before central bank purchases and sales.'}
    },
    'fiscal|ECB 公共部門到期': {
      h: 'ECB 持有的公共部門債券，2027 年到期約 3,550 億歐元',
      p: 'ECB 官方逐月預估，2027 年 PSPP 到期約 2,134 億歐元，PEPP 公共部門到期約 1,417 億歐元，合計約 3,552 億歐元。到期量集中在 4 月（約 471 億）、7 月（約 446 億）與 10 月（約 443 億歐元）。',
      en: {h: 'About EUR 355bn of ECB public-sector holdings mature in 2027',
        p: 'The ECB’s monthly forecast shows about EUR 213.4bn of PSPP holdings and EUR 141.7bn of PEPP public-sector holdings maturing in 2027, for a total of about EUR 355.2bn. Maturities are concentrated in April (about EUR 47.1bn), July (EUR 44.6bn) and October (EUR 44.3bn).'}
    },
    'fiscal|EIA Brent 季度路徑': {
      h: 'EIA 預估 Brent 一路回落到每桶 77 美元',
      p: 'EIA 的 Brent 現貨季均價，由 2026 年第 4 季的 109.13 美元，逐季降到 2027 年第 4 季的 76.94 美元，一年下跌約三成。2026 年第 4 季含部分已觀測月份。這是官方預估，不是機構共識。',
      en: {h: 'EIA sees Brent falling steadily to USD 77 per barrel',
        p: 'The EIA’s quarterly average Brent spot price falls every quarter, from USD 109.13 in Q4 2026 to USD 76.94 in Q4 2027, down about 30% in a year. Q4 2026 includes some observed months. This is an official forecast, distinct from the firm consensus.'}
    },
    'fiscal|DB 財政餘額': {
      h: 'DB：美國赤字維持在 GDP 的 6% 以上，德國、日本擴大',
      p: 'DB 估 2027 年財政餘額占 GDP，美國 −6.7%、德國 −4.7%、歐元區 −3.6%、英國 −3.5%、日本 −2.0%。2026 到 2028 年，德國由 −4.2% 擴大到 −5.1%，日本由 −1.3% 擴大到 −2.5%；只有英國由 −4.1% 收斂到 −3.0%。',
      en: {h: 'DB sees the US deficit staying above 6% of GDP and deficits widening in Germany and Japan',
        p: 'DB forecasts 2027 fiscal balances of −6.7% of GDP in the US, −4.7% in Germany, −3.6% in the euro area, −3.5% in the UK and −2.0% in Japan. Between 2026 and 2028, balances move from −4.2% to −5.1% in Germany and from −1.3% to −2.5% in Japan. Only the UK narrows its deficit, from −4.1% to −3.0%.'}
    },
    'fiscal|美國財政部借款與 TGA': {
      h: '財政部估 2027 年第 1 季淨借款 8,000 億美元',
      p: '美國財政部的私人持有可交易債務淨借款，2026 年第 3 季 7,420 億、第 4 季 6,180 億美元，2027 年第 1 季預估回升到 8,000 億美元。同期 TGA 期末現金為 9,840 億、8,500 億與 1 兆美元，現金水位回補也會增加借款需求。',
      en: {h: 'US Treasury projects USD 800bn of net borrowing in Q1 2027',
        p: 'US Treasury net privately held marketable borrowing was USD 742bn in Q3 2026 and USD 618bn in Q4 2026. Treasury projects a rebound to USD 800bn in Q1 2027. Quarter-end TGA cash balances for the same periods are USD 984bn, USD 850bn and USD 1tn. Replenishing cash also raises borrowing needs.'}
    },
    'fiscal|美國財政部長券標售': {
      h: '長券單次標售：10Y 390–420 億，30Y 220–250 億美元',
      p: '依 11 月 4 日公告，10Y 單次標售額為 2026 年 11 月 420 億、12 月與 2027 年 1 月各 390 億美元；30Y 為 250 億、220 億與 220 億美元。這是單次總標售額，可用來對照各機構對長券供給的判斷。',
      en: {h: 'Long-end auction sizes: USD 39–42bn for 10Y and USD 22–25bn for 30Y',
        p: 'The November 4 announcement sets the 10Y auction at USD 42bn in November 2026 and USD 39bn each in December 2026 and January 2027. The 30Y sizes are USD 25bn, USD 22bn and USD 22bn. These gross sizes per auction can be compared with firms’ views of long-end supply.'}
    },
    'fiscal|英債回購': {
      h: '非銀行機構的英債回購借款，三年約增加一倍',
      p: 'BoE 的資料顯示，交易商透過英債回購對主要非銀行金融機構的淨現金放款，由 2023 年的約 1,000 億英鎊，增加到 2026 年 11 月報告時的約 2,000 億英鎊。這表示承接英債的買盤有一部分靠回購融資。',
      en: {h: 'Non-bank gilt repo borrowing roughly doubled in three years',
        p: 'BoE data show dealers’ net cash lending to major non-bank financial institutions through gilt repo rose from around GBP 100bn in 2023 to around GBP 200bn in the November 2026 report. Repo financing supports a share of demand for gilts.'}
    },
    'scenarios|S&P 年均': {
      h: 'S&P 三情境：成長 1.8%–2.7%，10Y 年均 4.4%–5.1%',
      p: 'S&P Ratings 的 2027 年均值，實質 GDP 成長在下行、基準、上行情境為 1.8%、2.1%、2.7%，10Y 美債為 4.4%、4.6%、5.1%，Fed funds 為 4.0%、4.2%、4.5%。上行情境成長較快，利率也較高。這些是曆年平均，不能和年底點位直接比。',
      en: {h: 'S&P’s three scenarios span 1.8%–2.7% for growth and 4.4%–5.1% for the 10Y annual average',
        p: 'In the S&P Ratings downside, baseline and upside scenarios, 2027 averages are 1.8%, 2.1% and 2.7% for real GDP growth, 4.4%, 4.6% and 5.1% for the 10Y Treasury, and 4.0%, 4.2% and 4.5% for Fed funds. The upside combines faster growth with higher rates. These calendar-year averages use a different basis from year-end levels.'}
    },
    'scenarios|各家情境機率': {
      h: '各家權重最高的情境，機率多在 40%–60%',
      p: '有列出情境機率的機構裡，權重最高的情境落在 40%–60%：Amundi、Fidelity International 與 KKR（美國）為 60%，Loomis Sayles 55%，UBS CIO 與 Barclays PB 為 50%，DBS 45%，PGIM 的美國基準為 40%。也就是各家都留了四成以上的機率給其他情境。情境定義與涵蓋地區不同，機率不能直接相比。',
      en: {h: 'Firms assign 40%–60% to their highest-weighted scenario',
        p: 'Amundi, Fidelity International and KKR (US) each assign 60% to their top scenario, followed by Loomis Sayles (55%), UBS CIO and Barclays PB (50%), DBS (45%), and PGIM’s US baseline (40%). Every firm leaves at least 40% for other scenarios. Definitions and geographic coverage differ across firms, limiting direct comparison.'}
    },
    'private|Fed 私募信用存量': {
      h: '私募信用存量 13 年間由 3,500 億增至 2.6 兆美元以上',
      p: 'Fed 的資料顯示，私募信用車輛的金融資產由 2012 年的約 3,500 億美元，增加到 2025 年第 4 季的 2.6 兆美元以上，其中對美國企業的貸款餘額約 1.5 兆美元，占非金融企業債務的比重由約 1% 升到約 6%。這是存量，和毛收益示意是兩種口徑。',
      en: {h: 'Private credit assets grew from USD 350bn to more than USD 2.6tn in 13 years',
        p: 'Fed data show financial assets held by private credit vehicles growing from about USD 350bn in 2012 to more than USD 2.6tn in Q4 2025. Outstanding loans to US businesses were about USD 1.5tn, rising from around 1% to around 6% of nonfinancial business debt. These are outstanding balances, a separate measure from illustrative gross yields.'}
    },
    'private|Fed 壽險資產與負債': {
      h: '美國壽險有近四成資產屬非流動',
      p: 'Fed 統計，美國壽險一般帳戶的非流動資產占比在 2025 年約 38%，產險約 14%；壽險的非傳統負債在 2026 年第 2 季超過 5,800 億美元（2026 年不變價）。這是看私募資產流動性風險時，保險端的對照數字。',
      en: {h: 'Nearly 40% of US life insurers’ general account assets are illiquid',
        p: 'Fed data put illiquid assets at about 38% of US life insurers’ general account assets in 2025, versus about 14% at property and casualty insurers. Life insurers’ nontraditional liabilities exceeded USD 580bn in Q2 2026 (constant 2026 dollars). These figures give insurer-side context for the liquidity risk of private assets.'}
    }
  };

  function gapAbs(trend, difference) {
    var size = Math.abs(difference);
    if (trend.unit === '%') return (Math.round(size * 1000) / 10) + ' bp';
    return trend.number(size);
  }
  function gapSigned(trend, value, index) {
    var stat = trend.stats[index];
    if (!finite(value) || !stat || !stat.count || !finite(stat.median)) return '—';
    var difference = value - stat.median;
    if (Math.abs(difference) < 1e-9) return '0';
    return (difference > 0 ? '+' : '−') + gapAbs(trend, difference);
  }
  function lastIndex(values) {
    for (var i = values.length - 1; i >= 0; i--) if (finite(values[i])) return i;
    return -1;
  }

  /* A reading for a quarterly path, from the view's own samples: the last quarter's sample and the path of the medians. */
  function trendReading(selection, trend) {
    var sampled = [];
    trend.stats.forEach(function (stat, i) { if (stat.count) sampled.push(i); });
    if (!sampled.length) return null;
    var en = isEn();
    var valueOf = function (value) { return text(trend.value(value)); };
    selection = text(selection);
    var first = sampled[0], last = sampled[sampled.length - 1], stat = trend.stats[last];
    var end = periodName(trend.labels[last]);
    var namesAt = function (value) {
      var list = trend.points[last].filter(function (point) { return point.value === value; })
        .map(function (point) { return text(point.institution); });
      if (en) return list.length > 2 ? list.slice(0, 2).join(', ') + ' and ' + (list.length - 2) + ' more' : list.join(', ');
      return list.length > 2 ? list.slice(0, 2).join('、') + ' 等 ' + list.length + ' 家' : list.join('、');
    };
    var title, parts = [];
    var median = valueOf(stat.median), min = valueOf(stat.min), max = valueOf(stat.max);
    if (stat.count === 1) {
      var firm = text(trend.points[last][0].institution);
      title = en ? `${selection}: Only ${firm} forecasts ${end}` : selection + ' 只有 ' + firm + ' 一家提供 ' + end + '預測';
      parts.push(en ? `The ${end} forecast is ${median}. One firm does not establish a consensus.`
        : end + '為 ' + median + '。只有一家，沒有共識可以比較，數字僅供參考。');
    } else if (stat.count === 2) {
      title = en ? `${selection}: Only 2 firms forecast ${end}` : selection + ' 只有 2 家提供 ' + end + '預測';
      if (en) {
        parts.push(stat.min === stat.max ? `Both firms (${namesAt(stat.min)}) forecast ${min} for ${end}.`
          : `The two ${end} forecasts are ${min} (${namesAt(stat.min)}) and ${max} (${namesAt(stat.max)}).`);
        parts.push('With only two firms, the median is the average of their forecasts.');
      } else {
        parts.push(stat.min === stat.max ? end + '兩家都是 ' + min + '（' + namesAt(stat.min) + '）。'
          : end + '兩家分別為 ' + min + '（' + namesAt(stat.min) + '）與 ' + max + '（' + namesAt(stat.max) + '）。');
        parts.push('樣本太少，中位數只是兩家的平均。');
      }
    } else {
      var range = trend.number(stat.min) + '–' + max;
      title = en ? `${selection}: ${end} median ${median}, range ${range}` : selection + ' ' + end + '中位數 ' + median + '，各家落在 ' + range;
      parts.push(en ? `The ${end} median across ${stat.count} firms is ${median}, with a low of ${min} (${namesAt(stat.min)}) and a high of ${max} (${namesAt(stat.max)}).`
        : end + '共 ' + stat.count + ' 家，中位數 ' + median + '，最低 ' + min
          + '（' + namesAt(stat.min) + '），最高 ' + max + '（' + namesAt(stat.max) + '）。');
    }
    if (first !== last && trend.stats[first].count >= 2 && stat.count >= 2) {
      var from = trend.stats[first].median, to = stat.median, difference = to - from;
      var start = periodName(trend.labels[first]);
      if (Math.abs(difference) < 1e-9) parts.push(en ? `The median was ${median} at both ${start} and ${end}.`
        : '季度中位數在 ' + start + '與 ' + end + '同為 ' + median + '。');
      else parts.push(en ? `The median ${difference > 0 ? 'rose' : 'fell'} by ${gapAbs(trend, difference)} from ${valueOf(from)} at ${start} to ${median} at ${end}.`
        : '季度中位數由 ' + start + '的 ' + valueOf(from) + (difference > 0 ? ' 走高到 ' : ' 走低到 ') + end + '的 '
          + median + '，' + (difference > 0 ? '上升 ' : '下降 ') + gapAbs(trend, difference) + '。');
      var inner = sampled.filter(function (i) { return i !== first && i !== last && trend.stats[i].count >= 2; });
      var high = inner.reduce(function (a, b) { return a == null || trend.stats[b].median > trend.stats[a].median ? b : a; }, null);
      var low = inner.reduce(function (a, b) { return a == null || trend.stats[b].median < trend.stats[a].median ? b : a; }, null);
      if (high != null && trend.stats[high].median > Math.max(from, to) + 1e-9) {
        parts.push(en ? `The median peaked at ${valueOf(trend.stats[high].median)} in ${periodName(trend.labels[high])}.`
          : '途中最高在 ' + periodName(trend.labels[high]) + '（' + valueOf(trend.stats[high].median) + '）。');
      } else if (low != null && trend.stats[low].median < Math.min(from, to) - 1e-9) {
        parts.push(en ? `The median reached its low of ${valueOf(trend.stats[low].median)} in ${periodName(trend.labels[low])}.`
          : '途中最低在 ' + periodName(trend.labels[low]) + '（' + valueOf(trend.stats[low].median) + '）。');
      }
      var counts = sampled.map(function (i) { return trend.stats[i].count; });
      var fewest = Math.min.apply(null, counts), most = Math.max.apply(null, counts);
      if (fewest !== most) parts.push(en ? `The sample varies by ${trend.curve ? 'tenor' : 'quarter'} (${fewest}–${most} firms), so the direction is indicative.`
        : '各季家數不同（' + fewest + '–' + most + ' 家），方向僅供參考。');
    }
    return {h: title, p: parts.join(en ? ' ' : '')};
  }

  /* A view the page draws without quarterly samples (one or two firms): each firm's own path, and a plain caveat. */
  function listReading(ctx) {
    var en = isEn(), selection = text(ctx.selection), all = (ctx.result && ctx.result.rows) || [];
    var rows = all.filter(function (row) {
      return row && row.institution && finite(row.value) && /^\d{4}Q[1-4]$/.test(row.period || '')
        && (!row.class || row.class === 'institution');
    });
    var byFirm = {}, order = [];
    rows.forEach(function (row) {
      if (!byFirm[row.institution]) { byFirm[row.institution] = {}; order.push(row.institution); }
      if (!(row.period in byFirm[row.institution])) byFirm[row.institution][row.period] = row;
    });
    var show = function (row) { return ctx.number ? ctx.number(row.value, row.item) : String(row.value); };
    if (order.length >= 1 && order.length <= 3) {
      var lines = order.map(function (name) {
        var periods = Object.keys(byFirm[name]).sort();
        var a = byFirm[name][periods[0]], b = byFirm[name][periods[periods.length - 1]];
        name = text(name);
        if (en) {
          if (periods.length === 1) return `${name} forecasts ${show(a)} for ${periodName(a.period)} only.`;
          if (a.value === b.value) return `${name} forecasts ${show(b)} at both ${periodName(a.period)} and ${periodName(b.period)}.`;
          return `${name} sees ${b.value > a.value ? 'a rise' : 'a fall'} from ${show(a)} at ${periodName(a.period)} to ${show(b)} at ${periodName(b.period)}.`;
        }
        if (periods.length === 1) return name + ' 只有 ' + periodName(a.period) + '的 ' + show(a);
        if (a.value === b.value) return name + ' 在 ' + periodName(a.period) + '與 ' + periodName(b.period) + '同為 ' + show(b);
        return name + ' 由 ' + periodName(a.period) + '的 ' + show(a) + (b.value > a.value ? ' 走高到 ' : ' 走低到 ')
          + periodName(b.period) + '的 ' + show(b);
      });
      if (en) {
        var names = new Intl.ListFormat('en').format(order.map(text));
        return {h: `${selection}: Only ${names} ${order.length === 1 ? 'provides' : 'provide'} quarterly forecasts`,
          p: lines.join(' ') + (order.length === 1 ? ' One firm does not establish a consensus.'
            : ` With only ${order.length} firms, the range and median do not represent a market consensus.`)};
      }
      var count = order.length === 1 ? '一' : order.length === 2 ? '兩' : '三';
      return {h: selection + ' 只有 ' + order.join('、') + ' ' + count + '家提供季度預測',
        p: lines.join('；') + '。' + (order.length === 1 ? '只有一家，沒有共識可以比較，數字僅供參考。'
          : '樣本只有' + count + '家，圖上的區間與中位數不能當成市場共識。')};
    }
    var firms = {};
    all.forEach(function (row) { if (row && row.institution) firms[row.institution] = true; });
    if (en) {
      var sources = Object.keys(firms).length;
      return {h: selection, p: all.length ? `This view shows ${all.length} ${all.length === 1 ? 'figure' : 'figures'} from ${sources} ${sources === 1 ? 'firm or official source' : 'firms or official sources'}. See “Sources and basis” below the chart for coverage.`
        : 'This view has no figures to display.'};
    }
    return {h: selection, p: all.length ? '這個檢視列出 ' + all.length + ' 筆數字，來自 ' + Object.keys(firms).length
      + ' 個機構或官方來源。各筆的統計範圍見圖下的「來源與口徑」。' : '這個檢視目前沒有可顯示的數字。'};
  }

  /* One line per chosen firm: its last value, the gap to that quarter's median and its place in the sample. */
  function firmNote(trend) {
    var en = isEn();
    var lines = trend.firms.slice(0, 3).map(function (firm) {
      var i = lastIndex(firm.values);
      if (i < 0) return '';
      var stat = trend.stats[i], value = firm.values[i];
      var line = periodName(trend.labels[i]) + ' ' + text(trend.value(value));
      if (stat && stat.count > 1 && finite(stat.median)) {
        var higher = trend.points[i].filter(function (point) { return point.value > value; }).length;
        line += en ? `, ${trend.difference(value, i, en)}, ranked ${higher + 1} of ${stat.count} firms from highest to lowest`
          : '，' + trend.difference(value, i) + '，在 ' + stat.count + ' 家中由高到低排第 ' + (higher + 1) + ' 位';
      }
      return {name: text(firm.name), text: line + (en ? '.' : '。')};
    }).filter(Boolean);
    if (!lines.length) return '';
    // One firm: its name is the tag, the line does not repeat it. Several firms: each line starts with its firm.
    if (lines.length === 1) return '<p class="ux-firm-note" data-i18n-localized><span class="ux-firm-tag">' + esc(lines[0].name)
      + '</span>' + esc(lines[0].text) + '</p>';
    return '<p class="ux-firm-note" data-i18n-localized><span class="ux-firm-tag">' + esc(text('所選機構')) + '</span>' + lines.map(function (line) {
      return '<b>' + esc(line.name) + '</b>' + (en ? ': ' : '：') + esc(line.text);
    }).join('<br>') + '</p>';
  }

  function soloBoard(trend) {
    if (!trend.firms.length) return '';
    var columns = [];
    trend.labels.forEach(function (label, i) {
      if (trend.stats[i].count || trend.firms.some(function (firm) { return finite(firm.values[i]); })) columns.push(i);
    });
    var head = '<tr><th scope="col"></th>' + columns.map(function (i) {
      return '<th scope="col">' + esc(shortLabel(trend.labels[i])) + '</th>';
    }).join('') + '</tr>';
    var firmRows = trend.firms.map(function (firm) {
      return '<tr class="ux-solo-firm"><th scope="row"><i aria-hidden="true" style="--series:' + esc(firm.color) + '" data-i18n-unit></i>'
        + esc(firm.name) + '</th>' + columns.map(function (i) {
          return '<td>' + (finite(firm.values[i]) ? esc(trend.value(firm.values[i])) : '—') + '</td>';
        }).join('') + '</tr>';
    }).join('');
    var median = '<tr class="ux-solo-median"><th scope="row">各家中位數</th>' + columns.map(function (i) {
      var stat = trend.stats[i];
      return '<td>' + (stat.count ? esc(trend.value(stat.median)) + '<small data-i18n-unit>' + stat.count + ' 家</small>' : '—') + '</td>';
    }).join('') + '</tr>';
    var gap = trend.firms.length === 1 ? '<tr class="ux-solo-gap"><th scope="row">與中位數差距</th>' + columns.map(function (i) {
      return '<td>' + esc(gapSigned(trend, trend.firms[0].values[i], i)) + '</td>';
    }).join('') + '</tr>' : '';
    // No title line: the menu in the control row already names the firm, and each row is labelled.
    return '<div class="stat-board ux-solo-board">'
      + '<div class="ux-solo-wrap"><table class="ux-solo-table" aria-label="所選機構與各家中位數"><thead>' + head + '</thead><tbody>'
      + firmRows + median + gap + '</tbody></table></div></div>';
  }

  function paintReading(ctx) {
    var reading = ctx.reading;
    var trend = ctx.result && ctx.result.trend;
    if (!ctx.original) {
      var written = READINGS[ctx.id + '|' + ctx.selection];
      var built = (written && (isEn() ? written.en : written))
        || (ctx.description ? null : (trend && trendReading(ctx.selection, trend)) || listReading(ctx));
      if (built) {
        reading.innerHTML = '<h3 data-i18n-localized>' + esc(built.h) + '</h3><p data-i18n-localized>' + esc(built.p) + '</p>'
          + (written && ctx.description ? '<p class="ux-reading-note">' + esc(ctx.description) + '</p>' : '');
        reading.setAttribute('data-ux-reading', written ? 'written' : 'built');
      } else reading.setAttribute('data-ux-reading', 'page');
    } else reading.setAttribute('data-ux-reading', 'original');
    if (typeof showMatchedPath==='function') showMatchedPath(reading,trend,trend?.focus,ctx.mode);
    var old = reading.querySelector('.ux-firm-note');
    if (old) old.remove();
    // The line on the picked firm stays whether it is drawn alone or over the consensus.
    if (trend && trend.picked && trend.picked.length && trend.firms.length) reading.insertAdjacentHTML('afterbegin', firmNote(trend));
  }

  document.addEventListener('outlook:language', function () { currentReadings.forEach(paintReading); });

  function leadReading(ctx) {
    var reading = ctx.reading, lead = ctx.lead;
    if (!reading || !lead) return;
    currentReadings.set(reading, ctx);
    paintReading(ctx);
    // Every view has a reading now, so the chart keeps its column and the link back to the first view is not needed.
    reading.hidden = false;
    lead.classList.remove('lead-full');
    if (ctx.returnToReading) ctx.returnToReading.hidden = true;
    // A view that is only a table keeps the full width, with its reading above it. A firm with too few points for a
    // plot (its small table and one line) is not such a view: it keeps its column.
    var plot = ctx.plot, trend = ctx.result && ctx.result.trend;
    var sparse = trend && trend.sparse && ctx.mode !== 'table';
    var tableOnly = !ctx.original && !sparse && plot && plot.querySelector('table') && !plot.querySelector('svg, .dot-plot');
    lead.classList.toggle('ux-lead-stack', Boolean(tableOnly));
  }

  window.outlookUx = Object.assign(window.outlookUx || {}, {
    overlay: false, readings: READINGS, leadReading: leadReading, soloBoard: soloBoard, trendReading: trendReading
  });
})();
/* Lead charts, fourth round. Runs before the page's own script (after the reading layer), which calls:
   - afterLeadUpdate at the end of every redraw of a lead chart: one control row in the same order in every chapter
     (views, firm menu, chart or table, options), a caption for a note number that would stand alone, and long tables
     in the table view cut to their first dozen rows with one button for the rest.
   - sparseNote when a firm shown alone has only one or two points: one line in place of a nearly empty plot. */
(function () {
  'use strict';
  var ux = window.outlookUx = window.outlookUx || {};
  if (ux.afterLeadUpdate) return;

  var doc = document;
  var KEEP = 12, MIN = 15;   // a table of 15 rows or more shows its first 12
  var slice = function (list) { return Array.prototype.slice.call(list); };
  var isEn = function () { return doc.documentElement.lang === 'en'; };
  var finite = function (value) { return typeof value === 'number' && isFinite(value); };
  var esc = function (text) {
    return String(text).replace(/[&<>"]/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; });
  };

  /* ---------- One control row ---------- */
  function setupBar(bar) {
    bar.classList.add('ux-bar');
    var end = bar.querySelector('.toolbar-end');
    var slot = doc.createElement('span');
    slot.className = 'ux-bar-firm';
    slot.hidden = true;
    if (end) bar.insertBefore(slot, end); else bar.appendChild(slot);
  }

  // The firm menu of a quarterly path lives in the control row, so it stays in place in the table view too.
  function fillFirmSlot(ctx, bar) {
    var slot = bar.querySelector('.ux-bar-firm');
    if (!slot) return;
    var own = ctx.plot.querySelector(':scope > .path-picker');
    if (own) own.remove();
    var active = doc.activeElement, kind = '';
    if (active && slot.contains(active) && active.closest) {
      kind = active.closest('.path-overlay') ? '.path-overlay input'
        : active.closest('.path-multi') ? '.path-multi:not(.path-overlay) input' : '';
    }
    var menu = ctx.result && ctx.result.menu;
    if (menu) { slot.innerHTML = menu; slot.hidden = false; }
    else { slot.textContent = ''; slot.hidden = true; }
    var again = kind && slot.querySelector(kind);
    if (again) again.focus({preventScroll: true});
  }

  /* ---------- A note number that would stand alone gets its sentence ---------- */
  function captionNotes(scope) {
    slice(scope.querySelectorAll('.note-line')).forEach(function (line) {
      var sup = line.querySelector('sup.note-ref');
      var text = sup && sup.getAttribute('data-note');
      if (!text || line.querySelector('.ux-note-text')) return;
      if (line.textContent.replace(sup.textContent, '').trim()) return;
      var span = doc.createElement('span');
      span.className = 'ux-note-text';
      span.textContent = text;
      line.insertBefore(span, sup);
      line.classList.add('ux-note-caption');
    });
  }

  /* ---------- Long tables: the first dozen rows, one button for the rest ---------- */
  function rowsLabel(open, total) {
    if (isEn()) return open ? 'Show the first ' + KEEP + ' rows only' : 'Show all ' + total + ' rows';
    return open ? '只顯示前 ' + KEEP + ' 列' : '顯示全部 ' + total + ' 列';
  }
  // `open` remembers, per table title, whether the reader asked for every row (kept while the chart redraws).
  function limitRows(scope, open) {
    open = open || {};
    slice(scope.querySelectorAll('table')).forEach(function (table, index) {
      if (table.classList.contains('ux-solo-table')) return;
      var body = table.tBodies[0];
      if (!body || body.rows.length < MIN) return;
      var wrap = table.closest('.table-wrap') || table;
      var next = wrap.nextElementSibling;
      if (next && next.classList.contains('ux-rows-toggle')) return;
      var total = body.rows.length;
      var key = wrap.getAttribute('aria-label') || String(index);
      slice(body.rows).slice(KEEP).forEach(function (row) { row.classList.add('ux-row-more'); });
      var button = doc.createElement('button');
      button.type = 'button';
      button.className = 'ux-rows-toggle';
      button.setAttribute('data-i18n-localized', '');
      button.setAttribute('data-total', String(total));
      var paint = function () {
        wrap.classList.toggle('ux-rows-limited', !open[key]);
        button.setAttribute('aria-expanded', open[key] ? 'true' : 'false');
        button.textContent = rowsLabel(Boolean(open[key]), total);
      };
      button.addEventListener('click', function () {
        // Keep the button where the reader's pointer is when the rows above it fold away.
        var before = button.getBoundingClientRect().top;
        open[key] = !open[key];
        paint();
        var moved = button.getBoundingClientRect().top - before;
        if (moved < -1 && typeof window.scrollBy === 'function') window.scrollBy(0, moved);
      });
      wrap.parentNode.insertBefore(button, wrap.nextSibling);
      paint();
    });
  }
  doc.addEventListener('outlook:language', function () {
    slice(doc.querySelectorAll('.ux-rows-toggle')).forEach(function (button) {
      button.textContent = rowsLabel(button.getAttribute('aria-expanded') === 'true', button.getAttribute('data-total'));
    });
  });

  /* ---------- A firm shown alone with one or two points ---------- */
  function sparseNote(trend) {
    var firms = trend.firms || [];
    if (!firms.length) return '';
    var word = trend.curve ? '期限' : '季度', plotName = trend.curve ? '曲線圖' : '走勢圖';
    var text;
    if (firms.length === 1) {
      var at = [];
      firms[0].values.forEach(function (value, i) { if (finite(value)) at.push(trend.labels[i]); });
      if (!at.length) return '';
      text = '只有 ' + at.join('、') + (at.length === 1 ? ' 一個' : ' 兩個') + word + '有預測，數字已列在上表，不另外畫' + plotName + '。';
    } else text = '這幾家各自最多只有兩個' + word + '有預測，數字已列在上表，不另外畫' + plotName + '。';
    return '<p class="ux-sparse-note">' + esc(text) + '勾選「疊上共識區間」，可以看'
      + (firms.length === 1 ? '這一家' : '這幾家') + '在各家之間的位置。</p>';
  }

  /* ---------- Called by the page at the end of every redraw of a lead chart ---------- */
  function afterLeadUpdate(ctx) {
    var root = ctx.root, plot = ctx.plot;
    if (!root || !plot) return;
    var bar = root.querySelector('.chart-toolbar');
    if (bar) {
      if (!bar.classList.contains('ux-bar')) setupBar(bar);
      fillFirmSlot(ctx, bar);
    }
    captionNotes(plot);
    var memory = root._uxRows;
    if (!memory || memory.view !== ctx.selection) memory = root._uxRows = {view: ctx.selection, open: {}};
    if (ctx.mode === 'table') limitRows(plot, memory.open);
  }

  ux.afterLeadUpdate = afterLeadUpdate;
  ux.sparseNote = sparseNote;
  ux.captionNotes = captionNotes;
  ux.limitRows = limitRows;
})();

;
'use strict';

// Shared endnotes for the whole page (chapters and the overview layer in glance.js).
// ref(text, anchorEl?) returns a numbered marker; the same text keeps one number. A text may span several
// lines ("\n"); the endnote keeps the breaks. append(node) keeps an extra item (e.g. a link back to the
// overview's sources) after the list, across re-renders; a node with the id of an earlier one replaces it.
window.outlookNotes = window.outlookNotes || (() => {
  const selector = 'sup.note-ref[data-note]';
  const numbers = new Map();
  const anchors = new WeakMap();
  const pending = new Map();
  const trailers = [];
  const footer = document.querySelector('main > footer') || document.querySelector('footer');
  let section = document.getElementById('endnotes');
  let scheduled = false;
  let deferRefresh = 0;
  let highlighted;
  let timer;
  let lastRefId = 0;

  function ref(text, anchorEl) {
    const sup = document.createElement('sup');
    sup.className = 'note-ref';
    sup.dataset.note = text;
    const number = numbers.get(text) ?? pending.get(text) ?? (numbers.size + pending.size + 1);
    if (!numbers.has(text)) pending.set(text, number);
    const link = document.createElement('a');
    link.href = '#note-' + number;
    link.textContent = number;
    link.setAttribute('aria-label', '註釋 ' + number);
    sup.append(link);
    if (anchorEl) anchors.set(sup, anchorEl);
    schedule();
    return sup;
  }

  function refresh() {
    scheduled = false;
    const entries = new Map();
    const refs = [...document.querySelectorAll(selector)].filter(sup =>
      !sup.closest('#endnotes, dialog, .static-alternative'));
    numbers.clear();
    pending.clear();
    for (const sup of refs) {
      const text = sup.dataset.note;
      const anchor = anchors.get(sup);
      const target = anchor?.isConnected ? anchor : sup;
      if (!sup.id.startsWith('note-ref-')) sup.id = 'note-ref-' + ++lastRefId;
      if (!target.id) target.id = sup.id + '-anchor';
      if (!entries.has(text)) {
        const template = sup.querySelector('template');
        entries.set(text, {number: entries.size + 1, target: target.id,
          content: template?.innerHTML || '', template});
      }
      const {number} = entries.get(text);
      numbers.set(text, number);
      let link = sup.querySelector('a');
      if (!link) {
        link = document.createElement('a');
        sup.prepend(link);
      }
      const href = '#note-' + number;
      if (link.getAttribute('href') !== href) link.setAttribute('href', href);
      if (link.textContent !== String(number)) link.textContent = number;
      const label = '註釋 ' + number;
      if ((window.outlookI18n?.sourceAttr(link,'aria-label') ?? link.getAttribute('aria-label')) !== label) {
        link.setAttribute('aria-label', label);
      }
      if (sup.hasAttribute('title')) sup.removeAttribute('title');
    }
    if (!section && !entries.size) return;
    if (!section) {
      section = document.createElement('section');
      section.id = 'endnotes';
      (footer?.parentElement || document.querySelector('main') || document.body).insertBefore(section, footer);
    }
    let list = section.querySelector('ol');
    if (!list) {
      const heading = document.createElement('h2');
      heading.textContent = '註釋';
      list = document.createElement('ol');
      section.append(heading, list);
    }
    if (section.hidden !== !entries.size) section.hidden = !entries.size;
    [...entries.entries()].forEach(([text, entry], index) => {
      let item = list.children[index];
      if (!item) {
        item = document.createElement('li');
        item.tabIndex = -1;
        const copy = document.createElement('div');
        copy.className = 'note-text';
        const back = document.createElement('a');
        back.className = 'note-back';
        back.textContent = '↩ 返回';
        item.append(copy, back);
        list.append(item);
      }
      const id = 'note-' + entry.number;
      if (item.id !== id) item.id = id;
      if (item.dataset.text !== text || item.dataset.content !== entry.content) {
        item.dataset.text = text;
        item.dataset.content = entry.content;
        const copy = item.firstElementChild;
        copy.replaceChildren(entry.template ? entry.template.content.cloneNode(true) : document.createTextNode(text));
      }
      const back = item.lastElementChild;
      const href = '#' + entry.target;
      if (back.getAttribute('href') !== href) back.setAttribute('href', href);
    });
    while (list.children.length > entries.size) list.lastElementChild.remove();
    // Extra items stay after the list, in the order they were added; move them only when out of place.
    let previous = list;
    for (const node of trailers) {
      if (previous.nextElementSibling !== node) previous.after(node);
      previous = node;
    }
  }

  function append(node) {
    const index = node.id ? trailers.findIndex(other => other.id === node.id) : trailers.indexOf(node);
    if (index >= 0) {
      if (trailers[index] !== node) trailers[index].remove();
      trailers[index] = node;
    } else trailers.push(node);
    schedule();
    return node;
  }

  function schedule() {
    if (scheduled) return;
    scheduled = true;
    const run = () => { if (scheduled) refresh(); };
    if (deferRefresh) requestChartIdle(run);
    else queueMicrotask(run);
  }

  function defer(update) {
    deferRefresh++;
    try { update(); }
    finally { deferRefresh--; }
  }

  function jump(target, focus) {
    if (!target) return;
    const inWorkbench=window.outlookWorkbench?.reveal(target);
    target.dispatchEvent(new Event('outlook:note-target',{bubbles:true}));
    for (let details = target.closest('details:not([open])'); details;
      details = details.parentElement.closest('details:not([open])')) details.open = true;
    if (focus) {
      const element = target.matches(selector) ? target.querySelector('a') : target;
      if (element.tabIndex < 0) element.tabIndex = -1;
      element.focus({preventScroll:true});
    }
    if(inWorkbench)window.outlookWorkbench.scrollToTarget(target);
    else target.scrollIntoView({block:'nearest'});
    highlighted?.classList.remove('note-highlight');
    highlighted = target;
    target.classList.add('note-highlight');
    clearTimeout(timer);
    timer = setTimeout(() => target.classList.remove('note-highlight'), 1800);
  }

  function noteByText(text) {
    if (!text||!section) return;
    return [...section.querySelectorAll('li[data-text]')].find(item=>item.dataset.text===text);
  }

  document.addEventListener('click', event => {
    const link = event.target.closest('.note-ref > a, .note-back');
    if (!link || event.defaultPrevented || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
    // Resolve the note text after refreshing so deferred mounts cannot redirect a click to another note.
    const noteText=link.closest('.note-ref')?.dataset.note||link.closest('li')?.dataset.text;
    if (scheduled) refresh();
    const note=noteByText(noteText);
    const back=link.matches('.note-back');
    const href=(back?note?.querySelector('.note-back')?.hash:note&&'#'+note.id)||link.hash;
    const target = href&&document.getElementById(href.slice(1));
    if (!target) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    if (location.hash !== href) history.pushState(back||!note?null:{outlookNote:noteText}, '', href);
    jump(target, true);
  });
  const followHash = () => {
    if (/^#note-(?:ref-)?\d+(?:-anchor)?$/.test(location.hash)) {
      if (scheduled) refresh();
      // A newly opened chapter can insert notes above an earlier history entry.
      const note=noteByText(history.state?.outlookNote);
      if (note&&'#'+note.id!==location.hash) history.replaceState(history.state,'','#'+note.id);
      jump(note||document.getElementById(location.hash.slice(1)), false);
    }
  };
  addEventListener('hashchange', followHash);
  if (location.hash) requestAnimationFrame(followHash);

  const containsRef = node => node.nodeType === 1 && (node.matches(selector) || node.querySelector(selector));
  new MutationObserver(records => {
    if (records.some(record => record.type === 'attributes' ||
      [...record.addedNodes, ...record.removedNodes].some(containsRef))) schedule();
  }).observe(document.body, {subtree:true, childList:true, attributes:true, attributeFilter:['data-note']});
  refresh();
  return {ref, refresh, append, defer};
})();

function readReportData() {
  const data=JSON.parse(document.getElementById('report-data').textContent);
  const encoding=data._reportRowEncoding;
  if (!encoding) return data;
  if (encoding.version!==1) throw new Error('Unknown report row encoding '+encoding.version);
  const {schemas, shared, records}=encoding;
  function cloneCell(value) {
    if (Array.isArray(value)) return value.map(cloneCell);
    return value&&typeof value==='object' ? JSON.parse(JSON.stringify(value)) : value;
  }
  function rows(references) {
    return references.map(reference=>{
      const cells=records[reference];
      const keys=schemas[cells[0]],row={};
      // Each view owns its record. Reuse the schema, avoiding an array of
      // key/value pairs per observation during startup.
      for(let i=0;i<keys.length;i++){
        const cell=cells[i+1],key=keys[i],value=Array.isArray(cell)?cloneCell(shared[cell[0]]):cell;
        if(key==='__proto__')Object.defineProperty(row,key,{value,enumerable:true,writable:true,configurable:true});
        else row[key]=value;
      }
      return row;
    });
  }
  for (const field of ['datasets','expansionDetails']) {
    for (const name of Object.keys(data[field]||{})) data[field][name]=rows(data[field][name]);
  }
  if (data.curveSlopes) data.curveSlopes=rows(data.curveSlopes);
  for (const chart of Object.values(data.workbenchViews||{})) for (const view of chart.views) {
    for (const field of ['points','others','references']) if (view[field]) view[field]=rows(view[field]);
    for (const group of view.groups||[]) group.points=rows(group.points);
  }
  delete data._reportRowEncoding;
  return data;
}

const report = readReportData();
const db = report.datasets;
const extraRows = report.expansionDetails || {};
const classLabels = {institution:'機構預測',survey:'調查共識',official:'官方參考',market:'市場定價'};
const referenceColors = {survey:'#5d5487',official:'#365f90',market:'#766240'};
const chartRows = key => [...(db[key]||[]),...(extraRows[key]||[])];
const isReference = row => outlookCompat.has(referenceColors,row.class);
const isSample = row => Number.isFinite(row.value) && (row.class ?? 'institution') === 'institution' &&
  !row.superseded && row.sample !== false && !['third-party', 'mismatch'].includes(row.verification);
const isQuarterAverage = row => {
  if (row.scope === 'quarter-average' || row.methods?.includes('quarter-average')) return true;
  for (const part of (row.rawBasis || row.basis || '').split(/[；;]/)) {
    if (/^(?:明示)?(?:季末|期末|年底|年末|曆年年底)/.test(part)) return false;
    if (/季均|季(?:度)?平均|quarter(?:ly)?[ -]+average/i.test(part)) {
      return !/未.{0,12}(?:季均|季(?:度)?平均)/.test(part);
    }
  }
  return false;
};
const isSPAverage = row => row.source === 'SP-US' && isQuarterAverage(row);
const forecastMethodLabels = {
  midpoint:'區間中點', 'quarter-unspecified':'未註明季末或季均', 'quarter-average':'季度平均',
  rolling:'約一年期目標', directional:'方向指引', 'fed-mid':'Fed 中點換算上限',
  'fed-low':'Fed 下限換算上限', 'fed-range':'Fed 目標區間採上限', 'fed-grid':'Fed 原表口徑換算上限'
};
const detailOnly = row => row.class==='third-party' || row.superseded || row.quality?.includes('另版對照');
const displayName = row => row.reference || row.institution;
const overlayMark = row => isReference(row)?' reference-mark '+row.class:'';
let institutionView = '';
const chartControls = new Map();
const chartOriginalReading = new WeakMap();
const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
const unique = values => [...new Set(values)];
const quarters = ['2026Q4','2027Q1','2027Q2','2027Q3','2027Q4'];
const tenor = ['2Y','5Y','10Y','30Y'];
const colors = ['#087358','#385fa4','#9d4f06','#78438a','#426d7e','#947015','#526345'];
const nonInstitutions = new Set(['Atlanta','OIS','利率期貨',...db['fed-voter-stance'].map(row=>row.institution)]);
const institutionFamily = name => outlookCompat.has(INSTITUTION_FAMILIES,name) ? INSTITUTION_FAMILIES[name] : name;
const matchesInstitution = name => institutionView==='team:'+name || institutionView===institutionFamily(name);
const institutions = {
  ABN:'#087358', TD:'#385fa4', UniCredit:'#9d4f06', DB:'#78438a',
  JPM:'#426d7e', 'JPM（Research）':'#426d7e','JPM（PB）':'#426d7e',
  GS:'#176d6b','GS（Research）':'#176d6b', ING:'#9d4f06',
  'S&P':'#81506c', 'S&P Ratings':'#81506c', 'Moody’s':'#4e6289', MS:'#7b5800', BofA:'#783e56', UOB:'#a04434', OCBC:'#25696e',
  'BNP Paribas':'#236090', Commerzbank:'#66713b', RBC:'#242b49', MUFG:'#53438b', BBVA:'#8f4870', Westpac:'#873f67'
};
const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, character =>
  ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[character]);
const note = text => text ? window.outlookNotes.ref(text).outerHTML : '';
const noteLine = text => text ? '<div class="note-line">'+note(text)+'</div>' : '';
const detailButton = (label, kind) => '<button type="button" class="chart-detail-link" aria-haspopup="dialog" data-chart-detail="'
  +kind+'">'+label+'</button>';

function openChartDetails(trigger, html) {
  const dialog = $('#chart-details');
  const content = $('.chart-details-content',dialog);
  hideChartTooltip();
  content.innerHTML = html;
  applyInstitutionMarks(content);
  if (!dialog.open) outlookCompat.openDialog(dialog);
  content.scrollTop = 0;
  dialog.addEventListener('close', () => {
    if (!dialog.open && trigger.isConnected) trigger.focus({preventScroll:true});
  }, {once:true});
}

// Keep the original source disclosures usable when JavaScript is disabled.
for (const details of $$('.chapter-research-sources')) {
  const title = $('summary',details).textContent;
  const row = document.createElement('div');
  row.className = 'chart-links';
  row.innerHTML = detailButton(title,'research');
  row.firstElementChild.addEventListener('click', event =>
    openChartDetails(event.currentTarget,$('ul',details).outerHTML));
  const exhibit=details.previousElementSibling;
  if (exhibit?.matches('figure')) {
    exhibit.append(row);
    details.remove();
  } else details.replaceWith(row);
}

const https = value => /^https:\/\//i.test(value ?? '') ? value : '';
const link = (url, label) => https(url)
  ? '<a href="' + escapeHtml(url) + '" target="_blank" rel="noopener noreferrer">' + escapeHtml(label) + ' ↗</a>'
  : escapeHtml(label);
const num = (value, digits = 2) => value == null ? '—' :
  new Intl.NumberFormat('en-US',{maximumFractionDigits:digits}).format(value).replace('-', '−');
const pct = value => (value > 0 ? '+' : '') + num(value,2) + '%';
const originalNumber = value => num(value,20);
const valueText = row => {
  const value = row.low != null && row.high != null ? originalNumber(row.low)+'–'+originalNumber(row.high)
    : row.value != null ? originalNumber(row.value)
    : row.low == null ? row.high == null ? '—' : '上限 '+originalNumber(row.high)
    : row.high == null ? '下限 '+originalNumber(row.low) : originalNumber(row.low)+'–'+originalNumber(row.high);
  return value==='—' || !row.qualifier ? value : row.qualifier+' '+value;
};
const fxPrecision=new Map();
for (const row of [...chartRows('fx'),...chartRows('fx-detail')]) {
  const digits=[row.value,row.low,row.high].filter(Number.isFinite).map(value=>
    [0,1,2,3].find(places=>Number(value.toFixed(places))===value)??3);
  fxPrecision.set(row.item,Math.max(fxPrecision.get(row.item)||0,...digits));
}
const fxFormats=[0,1,2,3].map(digits=>new Intl.NumberFormat('en-US',{
  minimumFractionDigits:digits,maximumFractionDigits:digits
}));
const chartFormatters={
  percent:new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}),
  integer:new Intl.NumberFormat('en-US',{maximumFractionDigits:0}),
  half:new Intl.NumberFormat('en-US',{maximumFractionDigits:1}),
  other:new Intl.NumberFormat('en-US',{maximumFractionDigits:3})
};
// Display digits travel as {max, min}: round half up to `digits`, then drop trailing zeros down to `min_digits`.
const digitRule = spec => Number.isInteger(spec?.digits)
  ? {max:spec.digits,min:Math.min(spec.digits,spec.min_digits ?? spec.digits)} : undefined;
const metricDigits = new Map((report.consensus || []).map(metric => [metric.key, digitRule(metric)]));
const chartNumber = (value, unit, digits) => {
  if (value == null) return '—';
  if (Number.isInteger(digits)) digits={max:digits,min:digits};
  if (Number.isInteger(digits?.max)) {
    return new Intl.NumberFormat('en-US',{minimumFractionDigits:digits.min,maximumFractionDigits:digits.max})
      .format(value).replace('-', '−');
  }
  const half=Math.abs(Math.abs(value%1)-.5)<1e-8;
  const formatter=fxFormats[fxPrecision.get(unit)]||
    chartFormatters[unit==='%'?'percent':unit==='bp'?(half?'half':'integer'):'other'];
  return formatter.format(Math.abs(value)<1e-10?0:Number(value.toPrecision(14))).replace('-', '−');
};
const rawObservation = (row,unit) => valueText({...row,
  value:row.rawValue ?? row.value,low:row.rawLow ?? row.low,high:row.rawHigh ?? row.high
})+unitSuffix(row.rawUnit || unit);
const unitSuffix = unit => !unit ? '' : unit==='%' ? '%' : ' '+unit;
const chartValue = (value,unit,label=unit,digits) => chartNumber(value,unit,digits)+unitSuffix(label);
const hasRange = row => Number.isFinite(row?.low)&&Number.isFinite(row?.high)&&row.low!==row.high;
const midpoint = row => (row.low+row.high)/2;
const comparisonValue = row => row.value??midpoint(row);
const hasMidpoint = row => row.value==null||Math.abs(row.value-midpoint(row))<1e-8;
function chartObservation(row, unit = row.unit, digits) {
  if (isReference(row)) return rawObservation(row,unit);
  const formatUnit=fxPrecision.has(row.item)?row.item:unit;
  const format=value=>chartValue(value,formatUnit,unit,digits);
  let value;
  if (hasRange(row)) {
    const range=originalNumber(row.low)+'–'+originalNumber(row.high)+unitSuffix(unit);
    value=range+'（中點 '+chartNumber(midpoint(row),formatUnit,digits)
      +(hasMidpoint(row)?'':'；比較值 '+chartNumber(row.value,formatUnit,digits))+'）';
  } else if (row.value!=null) value=format(row.value);
  else if (row.low!=null) value='下限 '+format(row.low);
  else if (row.high!=null) value='上限 '+format(row.high);
  else return '—';
  return row.qualifier ? row.qualifier+' '+value : value;
}
function basisBadge(row, endpoint) {
  const methods=(row.methods || []).map(method=>forecastMethodLabels[method]).filter(Boolean);
  if (isQuarterAverage(row) && !methods.includes('季度平均')) methods.push('季度平均');
  if (endpoint && (row.rawPeriod || row.period)!==endpoint) methods.unshift(row.rawPeriod || row.period);
  return methods.join(' · ');
}
const options = (values, label = value => value) => values.map(value =>
  '<option value="' + escapeHtml(value) + '">' + escapeHtml(label(value)) + '</option>').join('');

// R5: every comparison view carries its counted points, the hollow observations of the same metric and period
// (`others`, each with `excludedReason` and `rawPeriod`) and its same-basis references. Charts, raw tables, the
// institution drawer and the appendix read these sets instead of re-deriving the sample in the browser.
const workbenchSpecs = Object.values(report.workbenchViews || {}).flatMap(group => group.views);
const specByKey = new Map(workbenchSpecs.filter(view => view.key).map(view => [view.key, view]));
// audit-14: views the sample rule merged keep their keys as aliases of the view that remains (comparison_specs.merged_views).
for (const [retired, kept] of Object.entries(report.viewAliases || {})) if (specByKey.has(kept)) specByKey.set(retired, specByKey.get(kept));
const hyViewRoutes = new Set(['us-hy-default','us-hy-default-sep-ltm',
  '美國 HY 違約率（2027 年底，各母體與加權）','美國 HY 違約率（2027 年 9 月，各母體與加權）',
  'US HY default rate (end-2027, all populations and weightings)','US HY default rate (2027-09, all populations and weightings)']);
// A counted copy whose value the build converted (a range midpoint, a Fed rate moved to the upper bound) keeps the source
// value in `sourceValue`, so it matches its raw row (comparison_specs.observation_identity).
const sourceValue = row => outlookCompat.has(row, 'sourceValue') ? row.sourceValue : row.value;
const observationKey = row => JSON.stringify([row.institution, row.source ?? null,
  row.item === 'ECB depo' ? 'ECB 存款利率' : row.item, row.period, sourceValue(row) ?? null, row.low ?? null, row.high ?? null,
  row.scope ?? null, row.scenario ?? null, row.basis ?? null]);
const observationIndex = new Map();
for (const view of workbenchSpecs) {
  const entry = row => {
    const key = observationKey(row);
    if (!observationIndex.has(key)) observationIndex.set(key, {counted: [], excluded: []});
    return observationIndex.get(key);
  };
  view.countedKeys = new Set();
  view.excludedReasons = new Map();
  view.groupKeys = new Map();
  for (const row of view.points || []) {
    entry(row).counted.push(view);
    view.countedKeys.add(observationKey(row));
  }
  // Other concept groups of the same chart (GDP Q4/Q4 beside the calendar year) count in their own statistics.
  for (const group of view.groups || []) for (const row of group.points) {
    entry(row).counted.push(view);
    view.groupKeys.set(observationKey(row), group.label);
  }
  for (const row of view.others || []) {
    entry(row).excluded.push({view, reason: row.excludedReason});
    view.excludedReasons.set(observationKey(row), row.excludedReason);
  }
}
// A row of a view is counted or excluded with a reason; elsewhere a row is counted when any view counts it.
function observationStatus(row, view) {
  const key = observationKey(row);
  if (view?.countedKeys) {
    if (view.countedKeys.has(key)) return {counted: true};
    if (view.groupKeys?.has(key)) return {counted: true, group: view.groupKeys.get(key)};
    if (view.excludedReasons.has(key)) return {counted: false, reason: view.excludedReasons.get(key)};
    return null;
  }
  const entry = observationIndex.get(key);
  if (!entry) return null;
  if (entry.counted.length) return {counted: true};
  const own = entry.excluded.find(item => item.view.period === row.period) || entry.excluded[0];
  return {counted: false, reason: own.reason};
}
// Tags carry data-i18n-unit so the translator handles them as their own text units, not as part of a block.
const excludedTag = reason => reason ? '<span class="excluded-tag" data-i18n-unit>不計入：'+escapeHtml(reason)+'</span>' : '';
const sampleTag = label => label ? '<span class="excluded-tag sample-tag" data-i18n-unit>'+escapeHtml(label)+'</span>' : '';
const plotValue = row => Number.isFinite(row?.value) ? row.value : hasRange(row) ? midpoint(row)
  : Number.isFinite(row?.low) ? row.low : Number.isFinite(row?.high) ? row.high : NaN;
// Per-point markers let the audit match each drawn mark with its observation (R5 §6).
function pointData(row, metric, counted) {
  const data = {institution: displayName(row), metric: metric || '', counted: String(Boolean(counted)),
    value: plotValue(row), source: row.source || '', period: row.period || '', 'raw-period': row.rawPeriod || row.period || '',
    item: row.item || '', low: row.low ?? '', high: row.high ?? '', 'raw-value': row.rawValue ?? '', 'raw-low': row.rawLow ?? '', 'raw-high': row.rawHigh ?? '',
    methods: (row.methods || []).join(' '), class: row.class || 'institution', sample: String(Boolean(counted))};
  return Object.entries(data).map(([name, value]) => ' data-'+name+'="'+escapeHtml(value)+'"').join('');
}
// Tooltip of a hollow mark: 「機構 · 數值」, then 「不計入：原因 · 實際期間」, then the basis.
const hollowTip = (row, value) => [displayName(row)+' · '+value,
  '不計入：'+[row.excludedReason, row.rawPeriod || row.period].filter(Boolean).join(' · '),
  [row.rawBasis || row.basis, row.evidenceStatus, isReference(row) ? classLabels[row.class] : ''].filter(Boolean).join(' · ')]
  .filter(Boolean).join('\n');
const HOLLOW_LABEL = '不計入（同機構另一筆、參考值或非預測）';
const countLegend = '<div class="count-legend"><span><i class="count-solid" aria-hidden="true" data-i18n-unit></i>計入統計</span>'
  +'<span><i class="count-hollow" aria-hidden="true" data-i18n-unit></i>'+HOLLOW_LABEL+'</span></div>';

const institutionAttr = name => name ? ' data-institution="'+escapeHtml(name)+'"' : '';
const tipAttr = tip => {
  const {summary,details} = typeof tip==='string' ? {summary:tip} : tip;
  return ' data-tooltip="'+escapeHtml(summary)+'"'+(details?' data-tooltip-detail="'+escapeHtml(details)+'"':'');
};
const markAttrs = (label, text = label) =>
  ' tabindex="0" role="img" aria-label="'+escapeHtml(label)+'"'
    +(typeof text==='object'&&text.details?' aria-haspopup="dialog"':'')+tipAttr(text);
const observationTip = (row, unit = row.unit, format = chartObservation) =>
  [displayName(row),row.item,row.rawPeriod||row.period,format(row,unit),
    row.rawBasis || row.basis, basisBadge(row), isReference(row)?classLabels[row.class]:'',
    row.sourceDate && '發布 '+row.sourceDate,row.estimateDate && '資料 '+row.estimateDate,
    row.composition?.join('、'),row.evidenceStatus,row.leaseBasis].filter(Boolean).join(' · ');

function table(headers, rows, label, {heat = false, rowAttrs = () => '', observation = false} = {}) {
  const rowRole=observation?' role="row"':'';
  const markup = rows.map((row,index) => '<tr'+rowRole+institutionAttr(row[0]?.institution)+rowAttrs(index)+'>' + row.map((v,i) => {
    const cell = typeof v === 'object' && v !== null ? v : {text:v};
    const tag = i ? 'td' : 'th';
    const tone = heat && typeof cell.text === 'number'
      ? ' data-tone style="--cell-bg:' + ['#edf2eb','#e0eee3','#cce7d8','#b1dbca','#9aceb7'][Math.max(0,Math.min(4,Math.floor(cell.text)))] + '"' : '';
    const details=cell.tip ? ' tabindex="0"'+tipAttr(cell.tip) : '';
    const role=observation?(i?' role="cell"':' role="rowheader"'):'';
    return '<' + tag + role + (i ? institutionAttr(cell.institution) : ' scope="row"') + (cell.number || typeof cell.text==='number' ? ' class="number"' : '') + tone + details + '>'
      + (cell.html ?? escapeHtml(typeof cell.text === 'number' ? num(cell.text) : cell.text ?? '—')) + '</' + tag + '>';
  }).join('') + '</tr>').join('');
  const wrapClass=observation?'table-wrap chart-observations':'table-wrap';
  return '<div class="'+wrapClass+'" tabindex="0" role="region" aria-label="' + escapeHtml(label) + '">'
     + '<table'+(observation?' role="table"':'')+'><thead'+(observation?' role="rowgroup"':'')+'><tr'+rowRole+'>'
     +headers.map(h=>'<th scope="col"'+(observation?' role="columnheader"':'')+'>'+escapeHtml(h)+'</th>').join('')
     + '</tr></thead><tbody'+(observation?' role="rowgroup"':'')+'>' + markup + '</tbody></table></div>';
}

function getSource(id) {
  const source = report.sources[id];
  if (source) return source;
  const index = report.library.find(row => row.id === id && row.url) || report.library.find(row => row.id === id);
  return index ? {title:index.title,url:index.url,loc:index.location,date:''} : {title:id};
}

function sourceList(ids) {
  if (!ids.length) return '';
  return '<ul class="source-list">' + ids.map(id => {
    const source = getSource(id);
    return '<li><strong>' + escapeHtml(id) + '</strong> ' + link(source.url,source.title)
      + (source.date ? ' · ' + escapeHtml(source.date) : '')
      + (source.class ? ' · ' + classLabels[source.class] : '')
      + (source.loc && source.loc!=='—' ? ' · ' + escapeHtml(source.loc) : '')
      + (source.also ? ' · ' + link(source.also,'交叉來源') : '') + '</li>';
  }).join('') + '</ul>';
}

function sourceFigure(id, chartId) {
  const f = report.figures[id];
  const embedded = document.querySelector('img[data-evidence-image="'+id+'"]');
  const src = f.image || embedded?.getAttribute('src');
  if(!src)return '<p>'+link(f.url,f.title)+'</p>';
  return '<details class="deep-sub"><summary>展開' + escapeHtml(f.title) +
    '</summary><figure id="'+chartId+'-source-'+id+'"><img loading="lazy" data-evidence-image="'+id+'" width="'+f.width+'" height="'+f.height+'" src="' + src + '" alt="' + escapeHtml(f.title) +
    '"><figcaption>' + escapeHtml(f.caption) + ' · ' + link(f.url,'原件') + '</figcaption></figure></details>';
}

function ticks(low, high, minStep = 0) {
  const gap = Math.max(high - low, minStep || 0.1) / 4;
  const base = 10 ** Math.floor(Math.log10(gap));
  const multipliers = [1,2,2.5,5,10];
  const step = Math.max(minStep, (multipliers.find(v => v*base>=gap) || 10)*base);
  let min = Math.floor((low + step*1e-9) / step) * step;
  let max = Math.ceil((high - step*1e-9) / step) * step;
  if (min===max) { min-=step; max+=step; }
  const values = Array.from({length:Math.round((max-min)/step)+1},(_,i)=>Number((min+i*step).toPrecision(10)));
  return [min,max,values];
}

// `others` are hollow marks ({index, row, color}) drawn at a period's position without joining a path (R5).
let chartGradientSerial=0;
// Allocate a little less vertical range on wide, shallow laptop windows.
// Recompute the scale and hit targets in the SVG's own coordinate system.
const shallowPath = matchMedia('(min-width:1080px) and (min-aspect-ratio:19/10) and (max-height:1000px)');
function lineChart(labels, series, unit, {
  solo = false, dark = false, distribution = [], describePeriod, pathTip, positionsByTenor, sampleCounts, legend = '', digits,
  others = [], metric = ''
} = {}) {
  const values = series.flatMap(s=>s.values.concat(pathTip||s.reference
    ?(s.observations||[]).filter((row,i)=>Number.isFinite(s.values[i])&&hasRange(row)).flatMap(row=>[row.low,row.high]):[]))
    .concat(distribution.flatMap(s=>[s.min,s.max])).concat(others.map(other=>plotValue(other.row)))
    .filter(Number.isFinite);
  if (!values.length) return '<p class="empty">目前條件沒有可繪製的資料。</p>';
  const width = dark ? 344 : 540;
  const height = dark ? 174 : shallowPath.matches && metric.startsWith('path:') ? 204 : 266;
  const splitYear='2026E／YTD';
  const pad = {top:18,bottom:sampleCounts||positionsByTenor||labels.includes(splitYear)?47:32,left:dark?34:58,right:dark?21:37};
  const [min,max,marks] = ticks(Math.min(...values),Math.max(...values));
  const months = labels.map(label=>{
    const q=/^(\d{4})Q([1-4])$/.exec(label);
    const m=/^(\d{4})\/(\d{2})$/.exec(label);
    return q ? Number(q[1])*12+Number(q[2])*3 : m ? Number(m[1])*12+Number(m[2]) : NaN;
  });
  const axisValues=positionsByTenor||months;
  const proportional=axisValues.length>1&&axisValues.every(Number.isFinite)&&axisValues[axisValues.length-1]>axisValues[0];
  const x = i => pad.left+(width-pad.left-pad.right)*(proportional
    ? (axisValues[i]-axisValues[0])/(axisValues[axisValues.length-1]-axisValues[0]) : i/Math.max(labels.length-1,1));
  const y = value => pad.top + (max-value)*(height-pad.top-pad.bottom)/(max-min);
  const gridColor = dark ? '#46695e' : '#dfdbd1';
  const strokeText = dark ? '#cedfd3' : '#526874';
  const label = (text,cx,cy,anchor) => '<text x="'+cx+'" y="'+cy+'" text-anchor="'+anchor+'" fill="'+strokeText+'" class="'+(dark?'hero-axis':'axis-label')+'">'+escapeHtml(text)+'</text>';
  const grid = marks.map(v=>'<path d="M'+pad.left+' '+y(v)+'H'+(width-pad.right)+'" stroke="'+gridColor+'"/>'+label(dark?num(v):chartNumber(v,unit,digits),pad.left-7,y(v)+4,'end')).join('');
  const axes = labels.map((v,i)=>label(v===splitYear?'2026E':v.replace(/^20(\d{2})Q/,'$1Q'),x(i),dark?height-9:height-pad.bottom+21,'middle')
    +(v===splitYear?label('YTD',x(i),height-6,'middle'):'')
    +(sampleCounts&&/^\d{4}Q[1-4]$/.test(v)?'<text class="axis-label axis-sample" text-anchor="middle" x="'
      +x(i)+'" y="'+(height-6)+'" data-quarter="'+v+'">'+sampleCounts[i]+' 家</text>':'')).join('')
    +(positionsByTenor?label('年期（平方根刻度）',(pad.left+width-pad.right)/2,height-6,'middle'):'');
  const areas = [];
  let segment = [];
  function closeBand() {
    if (!segment.length) return;
    const upper = segment.map(i=>x(i)+' '+y(distribution[i].max));
    const lower = segment.reverse().map(i=>x(i)+' '+y(distribution[i].min));
    areas.push('<path d="M'+upper.concat(lower).join('L')+'Z"/>');
    segment = [];
  }
  distribution.forEach((s,i)=>{
    if (s.count) segment.push(i);
    else closeBand();
  });
  closeBand();
  const gid='fi-range-'+(++chartGradientSerial);
  const band = areas.length&&!solo ? '<defs><linearGradient id="'+gid+'" x1="0" x2="0" y1="0" y2="1">'
    +'<stop offset="0%" stop-color="#62a99d" stop-opacity=".37"/><stop offset="55%" stop-color="#8bbeb4" stop-opacity=".25"/>'
    +'<stop offset="100%" stop-color="#8abad8" stop-opacity=".08"/></linearGradient></defs>'
    +'<g class="distribution-band" style="fill:url(#'+gid+')" aria-hidden="true">'+areas.join('')+'</g>':'';
  const positions = labels.map((_,i)=>x(i));
  const guide = '<line class="plot-guide" y1="'+pad.top+'" y2="'+(height-pad.bottom)+'" hidden/>';
  const hitAreas = !describePeriod ? '' : labels.map((_,i)=>{
    const description = describePeriod(i);
    if (!description) return '';
    const left = i ? (positions[i-1]+positions[i])/2 : pad.left-10;
    const right = i+1 < labels.length ? (positions[i+1]+positions[i])/2 : width-pad.right+10;
    return '<rect class="plot-hit-area" x="'+left+'" y="'+pad.top+'" width="'+(right-left)
      +'" height="'+(height-pad.bottom-pad.top)+'" data-guide-x="'+positions[i]+'"'+tipAttr(description)+'/>';
  }).join('');
  const lineHits=[];
  const marksHtml = series.map((s,index) => {
    const color = s.color || institutions[s.name] || colors[index%colors.length];
    const commands = [];
    const dots = [];
    const last=outlookCompat.lastIndex(s.values,Number.isFinite);
    const lockable=Boolean(pathTip&&s.institution&&last>=0);
    const name=s.conditional?s.name:s.institution||s.name;
    const pathTarget=lockable?' data-path-target="'+index+'"':'';
    const pathGroup=lockable?' data-path="'+index+'" data-path-name="'+escapeHtml(name)+'" data-end-x="'
      +x(last)*100/width+'" data-end-y="'+y(s.values[last])*100/height+'" data-path-color="'+color+'"':'';
    s.values.forEach((v,i) => {
      if (!Number.isFinite(v)) return;
      const joined=Number.isFinite(s.values[i-1]);
      commands.push((joined?'L':'M')+x(i)+' '+y(v));
      if (s.showMarks===false) return;
      const row=s.observations?.[i];
      const periodTip=describePeriod?.(i);
      // A firm overlaid on a trend (renderTrend) gives its own tooltip: its value against the quarter's sample.
      const seriesTip=s.tip?.(i)||null;
      const ownTip=lockable?pathTip(s,i):seriesTip;
      const rowTip=row&&observationTip(row,row.unit,dark?rawObservation:(point,label)=>chartObservation(point,label,digits));
      const description=s.describe?.(i)||s.name+' · '+labels[i]+' · '+(dark?num(v)+' '+unit:chartValue(v,unit,unit,digits));
      const details=ownTip||(rowTip&&(row.batch||isReference(row))
        ?{summary:rowTip,details:[rowTip,periodTip?.details].filter(Boolean).join('\n')}
        :periodTip||rowTip||description);
      const guideX=j=>describePeriod?' data-guide-x="'+x(j)+'"':'';
      const attributes=(lockable
        ?' tabindex="0" role="button" aria-pressed="false" aria-label="'+escapeHtml(ownTip.replace('\n','；'))+'"'+tipAttr(ownTip)
        :markAttrs(seriesTip?seriesTip.label||seriesTip.summary:description,details))+guideX(i)+pathTarget;
      if (lockable&&joined) {
        const startX=x(i-1),startY=y(s.values[i-1]),endX=x(i),endY=y(v);
        const center=(startX+endX)/2+' '+(startY+endY)/2;
        for (const [point,from,to] of [[i-1,startX+' '+startY,center],[i,center,endX+' '+endY]]) {
          lineHits.push('<path class="path-hit" d="M'+from+'L'+to+'" aria-hidden="true"'
            +pathTarget+guideX(point)+tipAttr(pathTip(s,point))+'/>');
        }
      }
      const outline=s.reference;
      const baseClass=' class="data-mark'+(outline&&row?overlayMark(row):'')+'"';
      const marker=row&&metric?pointData(row,metric,!outline&&!s.conditional):'';
      if ((lockable||outline)&&hasRange(row)) {
        const px=x(i),py=y(midpoint(row));
        dots.push('<line class="path-range" x1="'+px+'" x2="'+px+'" y1="'+y(row.low)+'" y2="'+y(row.high)
          +'" stroke="'+color+'"/><path d="M'+px+' '+(py-5)+'l5 5 -5 5 -5 -5Z" fill="'+color+'"'
          +(hasMidpoint(row)?baseClass+attributes+marker:' class="path-midpoint" aria-hidden="true"')+'/>');
        if (hasMidpoint(row)) return;
      }
      dots.push('<circle'+baseClass+' cx="'+x(i)+'" cy="'+y(v)+'" r="'+(dark?3.3:4.4)
        +'" fill="'+(outline?'#fffefa':color)+'" stroke="'+(outline?color:dark?'#10352d':'#fffefa')
        +'" stroke-width="'+(outline?'2':'1.3')+'"'+attributes+marker+'/>');
    });
    return {pathGroup,key:lockable?index:null,line:'<path d="'+commands.join(' ')+'" fill="none" stroke="'+color+'" stroke-width="'+(dark?2.7:2.5)
      +'" '+(s.dashed?'stroke-dasharray="6 4"':'')+'/>',dots:dots.join(''),
      group:'<g class="plot-series'+(s.dimmed?' path-muted':'')+'"'
        +(s.color===medianColor?' data-center="median"':s.color===meanColor?' data-center="mean"':'')+institutionAttr(s.institution)};
  });
  const axisLabel=dark?'':label(unit,pad.left,10,'start');
  const paths=marksHtml.map(mark=>mark.group+mark.pathGroup+'>'+mark.line+(pathTip?'':mark.dots)+'</g>').join('');
  const hitLayer=pathTip?lineHits.join('')+marksHtml.map(mark=>mark.group+(mark.key==null?'':' data-path-marks="'+mark.key+'"')+'>'+mark.dots+'</g>').join(''):'';
  // Hollow marks share the period's column; repeats of one value fan out slightly so each ring stays visible.
  const repeats=new Map();
  // A hollow ring takes its firm's path colour when the firm has a path here, a reference its class colour, any other
  // ring one neutral colour (the count key explains it); a ring of a paragraph's firm keeps the accent it was given.
  const pathColors=new Map(series.map((s,index)=>[s.institution,s.color||institutions[s.name]||colors[index%colors.length]])
    .filter(([name])=>name));
  const hollow=others.map(({index,row,color,named})=>{
    const value=plotValue(row);
    if (!Number.isFinite(value)||index<0) return '';
    const slot=index+'|'+value;
    const lane=repeats.get(slot)||0;
    repeats.set(slot,lane+1);
    const shift=lane?(lane%2?1:-1)*Math.ceil(lane/2)*4:0;
    const tip=hollowTip(row,chartObservation(row,row.unit||unit,digits));
    return '<circle class="data-mark is-excluded'+overlayMark(row)+'" cx="'+(x(index)+shift)+'" cy="'+y(value)
      +'" r="3.6" fill="none" stroke="'+(isReference(row)?color||referenceColors[row.class]:pathColors.get(row.institution)
        ||(named?color:dotColors.hollow))+'" stroke-width="1.6"'
      +markAttrs(tip.split('\n')[0],tip)+pointData(row,metric,false)+'/>';
  }).join('');
  const hollowLayer=hollow?'<g class="plot-excluded">'+hollow+'</g>':'';
  const svg='<svg viewBox="0 0 '+width+' '+height+'" role="group" aria-label="'
    +escapeHtml((band?'機構分布 · ':'路徑圖 · ')+unit)+'">'+grid+axisLabel+axes+band
    // Hollow rings sit under the counted paths and dots, so a ring at the same value never covers a counted point.
    +(describePeriod?guide+hitAreas:'')+hollowLayer+paths+hitLayer+'</svg>';
  return dark?svg:'<div class="line-frame"'+(metric?' data-metric="'+escapeHtml(metric)+'"':'')+'>'
    +(hollow?countLegend:'')+legend+'<div class="line-plot">'+svg
    +(pathTip?'<span class="path-lock-label" aria-live="polite" hidden></span>':'')+'</div></div>';
}

// Dot charts (audit 13). Counted forecasts share one colour and the firms that the surrounding paragraph names take
// the accent colour; hollow rings are other bases or periods of the same metric (not counted), references keep their
// class colours, and the key lists every symbol that is drawn. The header gives N, the median and both ends with their
// firms; a strip shows the shape of the counted sample; a long list folds the runs between its anchor rows (three at
// each end, the median and the named firms) into one line each, and the not-counted and reference rows fold into one
// summary line each.
// Every row stays in the markup (folded rows are hidden, not dropped), so expanding shows the same rows as before.
const dotColors={counted:'#3d7564',mentioned:'#b0501c',hollow:'#5f7d72'};
// Paths of named firms need one colour each (the key names them); unnamed paths share a grey.
const mentionPalette=['#b0501c','#2f5f9e','#7b3f8c','#8a6a10','#a2304f','#1d7676','#5b6c1e','#6d4a2b'];
const otherPathColor='#9aaca4';
const FOLD_LIMIT=14, STRIP_MIN=8;
// A paragraph names a firm as written: 「GS」 names the family (GS（Research））, 「JPM（AM）」 one team only.
const mentionMatches=(mention,row)=>[row.institution,row.reference].filter(Boolean).some(name=>
  name===mention||institutionFamily(name)===mention||institutionFamily(mention)===name);
const isMentioned=(row,mentions=[])=>mentions.some(mention=>mentionMatches(mention,row));
// Named forecasters with no observation in this view (any period, basis or reference) are listed, not skipped.
const mentionMissing=(mentions,rows)=>mentions.filter(mention=>!rows.some(row=>mentionMatches(mention,row)));
const keyItem=(className,text,extra='')=>'<span><i class="'+className+'" aria-hidden="true" data-i18n-unit></i>'+text+extra+'</span>';
// audit-14: the statistics of a counted sample as large numbers with small labels (median, mean, low and high with
// their firms, N), as in the appendix ranking's header. editorial.stat_board draws the same board without JavaScript.
const statPeriod = (period, scope = 'endpoint') => /^\d{4}Q4$/.test(period||'') && scope==='endpoint' ? period.slice(0,4)+' 年底' : period||'';
function statBoard(stats, {period = '', scope = 'endpoint', label = '', title = '', unit, digits, ranked = [], group = '',
  ranges = false, methodology = '', showPeriod = true, suffix = unit} = {}) {
  if (!stats?.count) return '';
  const value = amount => chartValue(amount, unit, suffix, digits);
  const firms = amount => {
    const tied = unique(ranked.filter(row => Math.abs(comparisonValue(row)-amount) < 1e-9).map(row => row.label || displayName(row)));
    return !tied.length ? '' : tied.length > 2 ? tied[0]+' 等 '+tied.length+' 家' : tied.join('、');
  };
  // A method note sits by its label, so the number keeps its line.
  const cell = (key, name, text, names = '', extra = '') => '<div class="stat-cell stat-'+key+'"><span><span data-i18n-unit>'+name
    +'</span>'+extra+'</span><b>'+escapeHtml(text)+'</b>'+(names ? '<small data-i18n-unit>'+escapeHtml(names)+'</small>' : '')+'</div>';
  const head = [title || (showPeriod ? statPeriod(period, scope) : ''), label, !suffix && unit==='十億美元' && unit].filter(Boolean);
  return '<div class="stat-board"'+statAttributes(stats, period)+(group ? ' data-group="'+escapeHtml(group)+'"' : '')+'>'
    +(head.length ? '<p class="stat-board-title">'+head.map(text => '<span data-i18n-unit>'+escapeHtml(text)+'</span>').join('')+'</p>' : '')
    +'<div class="stat-cells">'+cell('median', '中位數', value(stats.median), '', note(methodology))
    +cell('mean', '平均', value(stats.mean))+cell('min', '最低', value(stats.min), firms(stats.min))
    +cell('max', '最高', value(stats.max), firms(stats.max))
    +cell('count', '機構數', stats.count+' 家', '', ranges ? note('原始區間見圖。') : '')+'</div></div>';
}
// The strip draws each counted firm once at the value that enters N and the median (a range's comparison point). It is a
// row of the list's grid: its plot sits in the track column, so a value has the same x on the strip, the axis and every
// row, and the median line runs straight down. Ties stack here; layoutDotStrip() spreads dots that would touch at the
// drawn width and places the named firms' labels (which may use the name and value columns beside the track).
function dotStrip(rows, {x, median, grid, unit, digits, mentions}) {
  const position=row=>x(comparisonValue(row));
  const levels=new Map();
  const order=rows.map((row,index)=>({row,index,named:isMentioned(row,mentions)}))
    .sort((a,b)=>a.named-b.named||position(a.row)-position(b.row));
  let labels='';
  const dots=order.map(({row,named},index)=>{
    const at=position(row);
    const level=levels.get(at.toFixed(2))||0;
    levels.set(at.toFixed(2),level+1);
    const name=row.label||displayName(row);
    if (named) labels+='<span class="strip-label" data-dot="'+index+'" style="--at:'+at+'%" data-i18n-unit>'+escapeHtml(name)+'</span>';
    return '<i class="strip-dot'+(named?' is-mentioned':'')+'" style="--at:'+at+'%;--lv:'+level+'" data-strip-value="'
      +comparisonValue(row)+'"'+tipAttr(name+' · '+chartValue(comparisonValue(row),unit,unit,digits))+'></i>';
  }).join('');
  const top=Math.max(...levels.values());
  return '<div class="dot-strip" aria-hidden="true"><span class="strip-caption"><b>分布</b> <small>'+rows.length+' 家</small></span>'
    +'<div class="strip-field" style="--levels:'+top+'"><i class="strip-ruler"></i>'+grid
    +(median==null?'':'<i class="strip-median" style="--at:'+x(median)+'%"></i>')+dots+labels+'</div><span></span></div>';
}

// `rows` are the drawn observations (counted points and same-basis references); `others` are the hollow marks of the
// same metric and period that stay out of N, the median and the range (R5). A hollow mark joins its team's row when
// the team is counted; other teams get their own rows under 「不計入統計」. Reference-class others join 參考值.
// `header` ({period, ranges, label}) puts the statistics board on top; `mentions` are the forecasters the paragraph
// names. `groups` ({label, family, rows, stats}) are the chart's other concept groups (audit-14: GDP Q4/Q4 beside the
// calendar year): each gets its own board and its own list, on the same axis, and stays out of the main statistics.
function dotChart(rows, unit, {sort = '', stats, endpoint, digits, pointGroup, others = [], metric = '', summary = '',
  header = null, mentions = [], groups = [], hollowLabel = HOLLOW_LABEL} = {}) {
  const plotted=rows.filter(row=>(stats||!detailOnly(row))&&(Number.isFinite(row.value)||hasRange(row)));
  const groupRows=groups.flatMap(group=>group.rows);
  const drawable=others.filter(row=>Number.isFinite(plotValue(row)));
  const hollow=pointGroup?drawable:drawable.filter(row=>!isReference(row));
  if (!plotted.length&&!drawable.length) return '<p class="empty">目前條件沒有可繪製的資料。</p>';
  const forecasts=pointGroup?plotted:plotted.filter(row=>!isReference(row));
  const references=pointGroup?[]:[...plotted.filter(isReference),...drawable.filter(isReference)];
  const byValue=(a,b)=>plotValue(a)-plotValue(b)||displayName(a).localeCompare(displayName(b),'zh-Hant');
  const ranked=forecasts.slice().sort(byValue);
  const ordered=sort==='high'?ranked.slice().reverse():sort==='low'?ranked:forecasts;
  const countedByTeam=outlookCompat.group([...forecasts,...groupRows],row=>row.institution);
  const attached=new Map(), loose=[];
  for (const observation of hollow) {
    const candidates=countedByTeam.get(observation.institution);
    if (!candidates) {
      loose.push(observation);
      continue;
    }
    // A team can enter more than one GDP group. Put a hollow mark on its matching row once.
    const owner=candidates.find(row=>row.scope===observation.scope)||candidates[0];
    if (!attached.has(owner)) attached.set(owner,[]);
    attached.get(owner).push(observation);
  }
  loose.sort(byValue);
  const looseOrdered=sort==='high'?loose.slice().reverse():loose;
  const domain=[...plotted,...drawable,...groupRows].flatMap(row=>[row.value,row.low,row.high]).filter(Number.isFinite);
  // A view whose points all agree (e.g. every firm's +25 bp at one meeting) gets whole-number bp ticks around them.
  const flat=Math.min(...domain)===Math.max(...domain);
  const [min,max,allTicks]=ticks(Math.min(...domain),Math.max(...domain),flat&&unit==='bp'?5:0);
  const marks=allTicks.length<=5?allTicks:Array.from({length:5},(_,index)=>allTicks[Math.round(index*(allTicks.length-1)/4)]);
  const x=v=>(v-min)*100/(max-min);
  const median=stats?.count?stats.median:null;
  const named=row=>isMentioned(row,mentions);
  const line=median==null?'':'<i class="dot-median" style="--at:'+x(median)+'%" aria-hidden="true"></i>';
  const axis='<div class="dot-axis"><span>'+escapeHtml(unit)+'</span><div class="dot-track">'+line+marks.map((v,i)=>
    '<span class="dot-tick" data-edge="'+(i===0?'start':i===marks.length-1?'end':'')+'"'
    // Narrow screens keep the ends and, with an odd number of ticks, the exact middle (two inner ticks would crowd).
    +(i===0||marks.length%2&&i===(marks.length-1)/2||i===marks.length-1?' data-compact-tick':'')
    +' style="--at:'+x(v)+'%">'+chartNumber(v,unit,digits)+'</span>'
  ).join('')+'</div>'+(line&&unit==='十億美元'?'<span class="dot-median-label" data-i18n-unit>中位數</span>':'<span></span>')+'</div>';
  const grid=marks.map(v=>'<i class="dot-gridline" style="--at:'+x(v)+'%" aria-hidden="true"></i>').join('');
  const label=row=>row.label||displayName(row);
  // The value column shows numbers as the counted rows do; the tooltip keeps the unit and the original range.
  const hollowValue=row=>isReference(row)||!Number.isFinite(row.value)&&!hasRange(row)?valueText(row)
    :hasRange(row)?originalNumber(row.low)+'–'+originalNumber(row.high)
    :(row.qualifier?row.qualifier+' '+chartNumber(row.value,unit,digits):chartNumber(row.value,unit,digits));
  const hollowTipValue=row=>isReference(row)?valueText(row):Number.isFinite(row.value)||hasRange(row)
    ?chartObservation(row,unit,digits):valueText(row)+unitSuffix(unit);
  const countedValue=row=>chartNumber(comparisonValue(row),unit,digits);
  const colorOf=row=>referenceColors[row.class]||row.color||(named(row)?dotColors.mentioned:dotColors.counted);
  const ringColor=row=>referenceColors[row.class]||(named(row)?dotColors.mentioned:dotColors.hollow);
  // A hollow mark is a ring on the shared axis; its range, when the source gives one, is a thin dashed line.
  const hollowMark=row=>{
    const tip=hollowTip(row,hollowTipValue(row));
    const range=hasRange(row)?'<i class="dot-range is-excluded" style="--start:'+x(row.low)+'%;--end:'+x(row.high)+'%;--series:'+ringColor(row)+'"></i>':'';
    return range+'<span class="data-mark dot-mark is-excluded'+overlayMark(row)+'"'+markAttrs(tip.split('\n')[0],tip)
      +pointData(row,metric,false)+' style="--at:'+x(plotValue(row))+'%;--series:'+ringColor(row)+'"></span>';
  };
  const rowHtml=(row,{excluded=false,folded=false}={})=>{
    const color=colorOf(row);
    const reference=!pointGroup&&isReference(row);
    const counted=!excluded&&!reference;
    const reason=excluded||reference&&row.excludedReason;
    const badge=reason?'':basisBadge(row,endpoint);
    const detail=reason?hollowTip(row,hollowTipValue(row)):observationTip(row,unit,(point,label)=>chartObservation(point,label,digits));
    const range=!excluded&&hasRange(row);
    const span=range?'<i class="dot-range" style="--start:'+x(row.low)+'%;--end:'+x(row.high)+'%"></i>':'';
    const extraPoint=range&&!hasMidpoint(row)?'<i class="dot-comparison" style="--at:'+x(row.value)+'%"></i>':'';
    const extra=counted?(attached.get(row)||[]).map(hollowMark).join(''):'';
    const mark=excluded?hollowMark(row):'<span class="data-mark dot-mark'+overlayMark(row)+(range?' dot-diamond':'')+'"'
      +markAttrs(detail)+pointData(row,metric,counted)+' style="--at:'+x(range?midpoint(row):plotValue(row))+'%;--series:'+color+'"></span>';
    const value=excluded?hollowValue(row):reference?valueText(row):countedValue(row);
    return '<div class="dot-row'+(excluded?' is-excluded':'')+(named(row)?' is-mentioned':'')+(folded?' is-folded':'')+'"'
      +institutionAttr(row.institution)+tipAttr(detail)+'><span class="dot-name">'+escapeHtml(label(row))
      +(reference?'<small>'+classLabels[row.class]+'</small>':'')
      +(reason?'<small class="dot-basis">'+excludedTag([row.excludedReason,/\d{4} 年 \d{1,2} 月/.test(row.excludedReason||'')?''
        :row.rawPeriod||row.period].filter(Boolean).join(' · '))+'</small>':'')
      +'</span><div class="dot-track" style="--series:'+color+'">'+grid+line+span+extraPoint+extra+mark+'</div>'
      +'<span class="dot-value">'+escapeHtml(value+(row.suffix||''))+(badge?note(badge):'')+'</span></div>';
  };
  const toggleText=(closed,open)=>'<span class="when-closed">'+closed+'</span><span class="when-open">'+open+'</span>';
  // A run of two or more rows between anchors folds into one line: count, value range, small dots and every name.
  const foldRow=run=>{
    const values=run.map(comparisonValue);
    const low=Math.min(...values), high=Math.max(...values);
    const range=chartNumber(low,unit,digits)+(low===high?'':'–'+chartNumber(high,unit,digits));
    const dots=run.map(row=>'<i class="fold-dot" style="--at:'+x(comparisonValue(row))+'%"></i>').join('');
    return '<div class="dot-fold"><button type="button" class="dot-fold-head" data-dot-toggle="rows" aria-expanded="false">'
      +'<span class="dot-name">另 '+run.length+' 家<small>'+range+'</small></span><span class="dot-track" aria-hidden="true">'
      +grid+line+dots+'</span><span class="dot-value">'+toggleText('展開','收合')+'</span></button>'
      +'<p class="dot-fold-names">'+run.map(row=>'<span><span data-i18n-unit>'+escapeHtml(label(row))+'</span> '
      +countedValue(row)+'</span>').join('')+'</p></div>';
  };
  // Anchor rows stay open: three at each end, the one or two at the median, the paragraph's firms and the firm chosen
  // in the institution view.
  let folded=false;
  const countedList=list=>{
    const foldable=list.length>FOLD_LIMIT;
    const last=list.length-1;
    const anchors=new Set(foldable?[0,1,2,last-2,last-1,last,Math.floor(last/2),Math.ceil(last/2)]:list.keys());
    if (foldable) list.forEach((row,index)=>{ if (named(row)||matchesInstitution(row.institution)) anchors.add(index); });
    let html='', run=[];
    const flush=()=>{
      if (run.length===1) html+=rowHtml(run[0]);
      else if (run.length) html+=foldRow(run)+run.map(row=>rowHtml(row,{folded:true})).join('');
      run=[];
    };
    list.forEach((row,index)=>{
      if (anchors.has(index)) { flush(); html+=rowHtml(row); } else run.push(row);
    });
    flush();
    const more=foldable&&list.length>anchors.size;
    if(!folded)folded=more;
    return html+(more?'<button type="button" class="dot-more" data-dot-toggle="rows" aria-expanded="false">'
      +toggleText('顯示全部 '+list.length+' 家','收合為重點列')+'</button>':'');
  };
  const hasOthers=references.length||loose.length||groups.length;
  const mainLabel=pointGroup||header?.label||'機構預測';
  const countedGroup=ordered.length?'<div class="dot-group" role="group" aria-label="'+escapeHtml(mainLabel)+'">'
    +(hasOthers?'<div class="dot-group-title">'+escapeHtml(mainLabel)+'</div>':'')+countedList(ordered)+'</div>':'';
  // The chart's other concept groups: their own list under their own title, counted in their own statistics only.
  const groupSections=groups.map(group=>{
    const list=group.rows.slice().sort(byValue);
    const listed=sort==='low'?list:list.reverse();
    return '<div class="dot-group is-subgroup" role="group" data-group="'+escapeHtml(group.family||'')+'" aria-label="'
      +escapeHtml(group.label)+'"><div class="dot-group-title">'+escapeHtml(group.label+' · '+list.length+' 家')
      +'<small>'+escapeHtml('另組統計，不計入上方主樣本')+'</small></div>'+countedList(listed)+'</div>';
  }).join('');
  // Not-counted rows and references fold into one summary line that still draws their marks.
  const summaryGroup=(kind,points,groupLabel,text,rowOptions)=>{
    if (!points.length) return '';
    const namedHere=unique(points.filter(named).map(label));
    const rings=points.map(row=>'<i class="fold-ring'+(isReference(row)?' '+row.class:'')+(named(row)?' is-mentioned':'')
      +'" style="--at:'+x(plotValue(row))+'%;--series:'+ringColor(row)+'"></i>').join('');
    return '<div class="dot-group is-excluded is-collapsible" data-fold-kind="'+kind+'" role="group" aria-label="'+groupLabel+'">'
      +'<button type="button" class="dot-summary-row" data-dot-toggle="'+kind+'" aria-expanded="false"><span class="dot-name">'
      +text+(namedHere.length?'<small class="summary-named">'+escapeHtml('段落提到：'+namedHere.join('、'))+'</small>':'')
      +'</span><span class="dot-track" aria-hidden="true">'+grid+line+rings+'</span>'
      +'<span class="dot-value">'+toggleText('展開','收合')+'</span></button>'
      +'<div class="dot-group-rows">'+points.map(row=>rowHtml(row,rowOptions)).join('')+'</div></div>';
  };
  const excludedGroup=summaryGroup('others',looseOrdered,'不計入統計',
    '<b>不計入統計</b><small>另有 '+looseOrdered.length+' 筆，原因見各列</small>',{excluded:true});
  const referenceGroup=summaryGroup('references',references,'參考值','<b>'+escapeHtml(referenceSummary(references))+'</b>',{});
  // The paragraph's firms: where each sits (solid when counted, a ring when not) and the ones this view lacks.
  const namedRows=[...ordered,...groupRows,...looseOrdered,...references].filter(named);
  const missing=mentionMissing(mentions,[...plotted,...drawable,...groupRows]);
  const isCounted=row=>forecasts.includes(row)||groupRows.includes(row);
  // One chip per counted row; a firm's not-counted rows share one chip (OCBC's five rolling targets: one range).
  const chip=rows=>{
    const [row]=rows;
    const counted=isCounted(row);
    const values=rows.map(plotValue);
    const low=Math.min(...values), high=Math.max(...values);
    const value=counted?countedValue(row):rows.length===1?hollowValue(row)
      :chartNumber(low,unit,digits)+(low===high?'':'–'+chartNumber(high,unit,digits));
    const kind=isReference(row)?classLabels[row.class]:'不計入';
    return '<span class="mention-chip'+(counted?'':' is-hollow')+'"><i aria-hidden="true" style="--series:'+(counted?colorOf(row):ringColor(row))
      +'"></i><span data-i18n-unit>'+escapeHtml(label(row))+'</span> <b>'+escapeHtml(value)+'</b>'
      +(counted?'':'<small>'+(rows.length>1?rows.length+' 筆 · '+kind:kind)+'</small>')+'</span>';
  };
  const chips=[...namedRows.filter(isCounted).map(row=>[row]),
    ...outlookCompat.group(namedRows.filter(row=>!isCounted(row)),row=>label(row)+'|'+(isReference(row)?row.class:'')).values()];
  const mentionLine=namedRows.length||missing.length?'<div class="dot-mentions">'
    +(namedRows.length?'<p class="mention-found"><span class="mention-label">段落提到</span>'+chips.map(chip).join('')+'</p>':'')
    // One text unit, so that the translation keeps 「：」 and 「、」 as 「: 」 and 「, 」.
    +(missing.length?'<p class="mention-missing"><span>'+escapeHtml('段落提到但本圖無此期間數字：'+missing.join('、'))+'</span></p>':'')+'</div>':'';
  // The key names each symbol drawn; method notes sit on the symbol they explain.
  const ranges=[...plotted,...hollow].some(hasRange);
  const comparison=plotted.some(row=>hasRange(row)&&!hasMidpoint(row));
  const colorLabels=unique(plotted.filter(row=>row.color&&row.colorLabel).map(row=>row.color+'|'+row.colorLabel));
  // With the stats line on top, its icons explain the counted dot and the median line; the key line lists the rest
  // and is left out when nothing else is drawn.
  const headed=Boolean(header&&stats?.count);
  const keyItems=(forecasts.length&&(!headed||hollow.length||references.length)?keyItem('key-counted',pointGroup?'數值':'計入統計'):'')
    +(namedRows.length?keyItem('key-mentioned','段落提到的機構'):'')
    +colorLabels.map(entry=>{
      const [color,text]=entry.split('|');
      return '<span><i class="key-counted" aria-hidden="true" data-i18n-unit style="--series:'+color+'"></i>'+escapeHtml(text)+'</span>';
    }).join('')
    +(hollow.length?keyItem('count-hollow',hollowLabel):'')
    +unique(references.map(row=>row.class)).map(kind=>keyItem('key-reference '+kind,classLabels[kind])).join('')
    +(median==null||headed?'':keyItem('key-median','中位數'))
    +(ranges?keyItem('key-range','原始區間與中點',note('線段為原始區間，菱形為中點。')):'')
    +(comparison?keyItem('key-comparison','採用的比較值',note('短豎線為採用的比較值。')):'');
  const key=keyItems?'<div class="dot-key">'+keyItems+'</div>':'';
  // A short list already shows its shape; the strip starts at eight counted firms.
  const strip=median!=null&&ranked.length>=STRIP_MIN?dotStrip(ranked,{x,median,grid,unit,digits,mentions}):'';
  // Concept groups name themselves only: their period differs from the chart's (a calendar year beside Q4/Q4).
  const top=(headed?statBoard(stats,{period:header.period,scope:header.scope,label:groups.length?mainLabel:'',unit,digits,ranked,
      ranges:header.ranges,methodology:header.methodology,group:header.family||'',suffix:unit==='十億美元'?'':unit}):'')
    +groups.map(group=>group.stats?.count>=3?statBoard(group.stats,{period:header?.period||'',label:group.label,unit,digits,
      ranked:group.rows,group:group.family||'',showPeriod:false}):'').join('');
  return '<div class="dot-plot'+(folded?' has-folds':'')+'"'+(sort?' data-sortable':'')+(metric?' data-metric="'+escapeHtml(metric)+'"':'')
    +(stats?' data-count="'+(stats.count||0)+'"':'')+' role="group" aria-label="點估與原始區間">'
    +summary+(top?'<div class="stat-boards">'+top+'</div>':'')+key+mentionLine+strip+axis+countedGroup+groupSections
    +excludedGroup+referenceGroup+'</div>';
}
// The fold state lives on the chart's container so that a re-render (another period, sort or option) keeps it.
function setDotOpen(plot, kind, open) {
  plot.classList.toggle('open-'+kind,open);
  for (const toggle of $$('[data-dot-toggle="'+kind+'"]',plot)) toggle.setAttribute('aria-expanded',String(open));
}
function restoreDotState(container, deferLayout=false) {
  const open=new Set((container.dataset.dotOpen||'').split(' ').filter(Boolean));
  for (const plot of $$('.dot-plot',container)) for (const kind of ['rows','others','references']) setDotOpen(plot,kind,open.has(kind));
  observeDotStrips(container,deferLayout);
}
document.addEventListener('click',event=>{
  const toggle=event.target.closest?.('[data-dot-toggle]');
  const plot=toggle?.closest('.dot-plot');
  if (!plot) return;
  const kind=toggle.dataset.dotToggle;
  const open=!plot.classList.contains('open-'+kind);
  setDotOpen(plot,kind,open);
  const holder=plot.parentElement?.closest('.comparison-mount,.chart');
  if (holder) {
    const state=new Set((holder.dataset.dotOpen||'').split(' ').filter(Boolean));
    if (open) state.add(kind); else state.delete(kind);
    holder.dataset.dotOpen=[...state].join(' ');
  }
  // A fold line disappears when its rows open; keyboard focus moves to the first of them.
  if (open&&toggle.matches('.dot-fold-head:focus-visible')) {
    toggle.closest('.dot-fold').nextElementSibling?.querySelector('.dot-mark')?.focus({preventScroll:true});
  }
  if (!open&&toggle.matches('.dot-more')) toggle.scrollIntoView({block:'nearest'});
});
// Strip layout at the drawn width: dots that would touch go up a level (the named firms on top of their column), and
// labels take the lowest lane above the dots where they do not overlap, with a leader line down to their dot.
const STRIP_DOT=8, STRIP_LANE=16;
function measureDotStrip(strip) {
  const field=strip&&$('.strip-field',strip);
  const width=field?.clientWidth;
  if (!width) return;
  const dots=$$('.strip-dot',field).map(dot=>({dot,x:parseFloat(dot.style.getPropertyValue('--at'))*width/100,
    named:dot.classList.contains('is-mentioned')}));
  const levels=[];
  for (const item of dots.slice().sort((a,b)=>a.named-b.named||a.x-b.x)) {
    let level=0;
    while ((levels[level]||[]).some(x=>Math.abs(x-item.x)<STRIP_DOT+1)) level++;
    if(!levels[level])levels[level]=[];
    levels[level].push(item.x);
    item.level=level;
  }
  const height=Math.max(levels.length,1)*(STRIP_DOT+1);
  // Labels may extend over the name and value columns (the strip's content box) but not over the caption, which sits
  // at the bottom of the name column; coordinates are from the field's left edge and its baseline.
  const own=field.getBoundingClientRect(), outer=strip.getBoundingClientRect(), style=getComputedStyle(strip);
  const low=outer.left+parseFloat(style.paddingLeft)-own.left, high=outer.right-parseFloat(style.paddingRight)-own.left;
  const caption=$('.strip-caption',strip)?.getBoundingClientRect();
  const block=caption&&{left:caption.left-own.left,right:caption.right-own.left,top:own.bottom-caption.top};
  const placed=[];
  const boxes=$$('.strip-label',field).map(label=>{
    const item=dots[Number(label.dataset.dot)];
    const size=label.offsetWidth;
    return {label,item,size,left:Math.max(low,Math.min(high-size,item.x-size/2))};
  }).sort((a,b)=>a.left-b.left);
  let lanes=0;
  for (const box of boxes) {
    const bottom=lane=>height+5+lane*STRIP_LANE;
    const clash=lane=>placed.some(other=>other.lane===lane&&other.left<box.left+box.size+6&&box.left<other.right+6)
      ||block&&bottom(lane)<block.top+2&&block.left<box.left+box.size+4&&box.left<block.right+4;
    let lane=0;
    while (clash(lane)) lane++;
    placed.push({lane,left:box.left,right:box.left+box.size});
    lanes=Math.max(lanes,lane+1);
    box.bottom=bottom(lane);
  }
  return ()=>{
    for (const {dot,level} of dots) dot.style.setProperty('--lv',level);
    for (const {label,left,bottom,item} of boxes) {
      label.style.left=left+'px';
      label.style.bottom=bottom+'px';
      label.style.setProperty('--lead-x',(item.x-left)+'px');
      label.style.setProperty('--lead',(bottom-(item.level+1)*(STRIP_DOT+1))+'px');
    }
    field.style.setProperty('--strip-height',(height+(lanes?7+lanes*STRIP_LANE:2))+'px');
    field.style.setProperty('--dots-height',height+'px');
  };
}
function layoutDotStrips(strips) {
  for (const place of [...strips].map(measureDotStrip)) place?.();
}
// WebKit can deliver resize notifications while pagination is changing the
// print viewport. Batch DOM writes outside the observer's measurement pass.
function observeNextFrame(fn){
  const pending=new Map();
  let frame=0;
  return outlookCompat.observeSize(entries=>{
    for(const entry of entries)pending.set(entry.target,entry);
    if(frame)return;
    frame=requestAnimationFrame(()=>{
      frame=0;
      const batch=[...pending.values()].filter(entry=>entry.target.isConnected);
      pending.clear();
      if(batch.length)fn(batch);
    });
  });
}
const stripObserver=typeof ResizeObserver==='function'?observeNextFrame(entries=>{
  layoutDotStrips(new Set(entries.map(entry=>entry.target.closest('.dot-strip'))));
}):null;
// The ruler has no height, so the observer sees width changes only; labels are observed for translated text.
function observeDotStrips(root, deferLayout) {
  const strips=$$('.dot-strip',root);
  // An automatic mount may let the observer measure after the new markup has been laid out.
  if (!deferLayout||!stripObserver) layoutDotStrips(strips);
  if (!stripObserver) return;
  for (const strip of strips) {
    stripObserver.observe($('.strip-ruler',strip));
    for (const label of $$('.strip-label',strip)) stripObserver.observe(label);
  }
}
function releaseDotStrips(root) {
  if (stripObserver) for (const node of $$('.strip-ruler,.strip-label',root)) stripObserver.unobserve(node);
}

function capitalChart(rows, unit, {totalLabel = '報告總額', sumLabel = '分項合計'} = {}) {
  const total=rows.find(r=>r.item==='合計' || r.item==='報告總額');
  const components=rows.filter(r=>r!==total && r.value!=null);
  const sum=components.reduce((n,r)=>n+r.value,0);
  const domain=Math.max(sum,total?.value||0);
  // Only the yield illustration partitions one total exactly. Financing
  // components may be rounded and must retain their separately quoted total.
  const yieldCase=unit==='%' && total?.value>0 && Math.abs(sum-total.value)<.0001;
  const width=530,left=10,interior=width-2*left,h=yieldCase?56:42,y=10;
  let offset=left;
  const segments=components.map((r,i)=>{
    const extent=r.value/domain*interior;
    const current=offset;
    offset+=extent;
    const color=colors[i%colors.length];
    const title=r.item+' '+chartValue(r.value,unit);
    return '<rect x="'+current+'" y="'+y+'" width="'+Math.max(0,extent)+'" height="'+h+'" rx="1" fill="'+color+'" stroke="#fffefa" stroke-width="2" class="data-mark"'+markAttrs(title,observationTip(r,unit))+institutionAttr(r.institution)+'/>'
      + '<text x="'+(current+extent/2)+'" y="'+(y+h/2)+'" text-anchor="middle" dominant-baseline="central" fill="#fff"'
      +' class="capital-value" data-segment-height="'+h+'" data-segment-width="'+Math.max(0,extent-2)+'">'+chartNumber(r.value,unit)+'</text>';
  }).join('');
  const end=left+(total?.value||0)/domain*interior;
  const swatch=i=>'<i class="swatch" aria-hidden="true" style="--series:'+colors[i%colors.length]+'"></i> ';
  const legend=components.map((r,i)=>'<span>'+swatch(i)+escapeHtml(r.item)+' '+chartNumber(r.value,unit)+'</span>').join('');
  const visual='<svg class="capital-components" viewBox="0 0 '+width+' '+(h+y+14)+'" role="group" aria-label="'+escapeHtml(yieldCase?'直接放款毛收益組成':'資金來源 · '+unit)+'">'+segments
    +'<path d="M'+end+' '+(y+h+1)+'v7" stroke="#264e3f" stroke-width="2"/></svg>';
  if(yieldCase){
    const pct=v=>(100*v/total.value).toFixed(1)+'%';
    return visual+'<div class="capital-key yield-parts"><div class="part-head"><span data-i18n-unit>收益來源（百分點）</span>'
      +'<span data-i18n-unit>占毛收益</span></div>'
      +components.map((r,i)=>'<div class="yield-part" data-contribution="'+r.value+'"><span>'+swatch(i)
        +'<span data-i18n-unit>'+escapeHtml(r.item)+'</span> <b>'+chartNumber(r.value,unit)+'</b></span><strong>'+pct(r.value)+'</strong></div>').join('')
      +'</div><p class="plot-note" data-i18n-unit>毛收益試算，未扣除費用與信用損失。</p>';
  }
  return visual+'<div class="capital-key">'+legend+'</div>'
    +'<p class="plot-note">'+totalLabel+' <strong>'+chartValue(total?.value,unit)+'</strong> · '+sumLabel+' '+chartNumber(sum,unit)+'</p>';
}

function seriesFor(rows, labels, category, xkey, selected) {
  return unique(rows.map(r=>r[category])).filter(name=>!selected || selected.has(name)).map(name=>{
    const own=rows.filter(r=>r[category]===name);
    const observations=labels.map(key=>own.find(r=>r[xkey]===key));
    const identities=unique(own.map(r=>r.institution));
    return {name, observations, values:observations.map(r=>r?.value ?? null),
      institution:identities.length===1 ? identities[0] : ''};
  });
}
const datasetLabels = {
  'expansion-other':'擴充結構化數據','rates-detail':'UST 合理值、情境與其他口徑',
  'fx-detail':'匯率區間、情境及其他期間','gdp-detail':'GDP 區間及其他期間',
  'ai-issuance-detail':'AI 發行與預估融資','scenario-prob':'情境機率','cma-expansion':'機構長期報酬假設',
  'equity-targets':'股指目標與情境','hy-default-path':'區域 HY 違約路徑','ai-roic':'GS AI 營收敏感度','ai-credit-slope':'Barings 長端信用利差',
  'cre-recovery':'私募債務歷史回收','carry-breakeven':'UBS 一年 carry 損益兩平變動',
  'g4-sovereign-supply':'GS 主權債淨發行與央行買賣','ecb-public-redemptions':'ECB 公共部門債券到期',
  'sovereign-remit':'國債發行計畫、預算及買方','energy-path':'原油價格、需求及庫存',
  'twd-insurer-fx':'台灣壽險外匯曝險與避險揭露','twd-annual-fx':'台幣其他年度預測',
  'eur-credit-supply':'歐元公司債發行與贖回','eur-credit-risk':'歐元信用集中度與風險溢酬',
  'japan-macro':'日本財年 GDP 與物價','ust-scenario-prob':'10Y 殖利率情境機率','us-gdp-composition':'美國實質 GDP 細項成長',
  'global-bank-rates':'各國政策利率與公債季度預測','credit-relative-value':'信用與市政債相對價值','market-valuation':'殖利率估值區間',
  'us-growth-policy':'美國成長／政策診斷','hy-refinancing':'全球 HY 到期與重訂成本','ai-network':'AI 循環融資案例',
  'global-rating-maturities':'全球評級債務到期排程','uk-maturity-share':'英國信用工具累計到期','ai-funding-public':'AI 發債與支出公開補驗',
  'credit-signals':'信用分化與到期結構','ai-contracts':'AI 融資契約與保證','sovereign-buyers':'主權債買方與回購融資',
  gdp:'全球 GDP', 'gdp-apac':'亞太 GDP', 'gdp-tw':'台灣 GDP', fed:'Fed 季末','fed-average':'Fed 季均','fed-events':'Fed 事件時程',
  'fed-hike-survey':'21 家機構升息調查','fed-voter-stance':'2027 FOMC 鷹鴿評分','fed-policy-evidence':'Fed 投票、貼現率及期貨',
  'macro-quarter':'美國通膨及失業率', rates:'UST 季末曲線','rates-average':'UST 季均',
  'rates-end':'UST 年底目標','rates-eur':'歐元利率','sovereign':'歐洲主權利差',
  credit:'信用利差', defaults:'Moody’s 違約率', 'sp-sg-default':'S&P 公開 SG 美歐違約率', 'credit-rating':'PIMCO 評級與再融資', capex:'AI Capex','ai-path':'GS 五家公司路徑',
  'ai-capital':'JPM 累積資金','ai-debt':'JPM 五年債務',issuance:'公開 IG 與融資供給',
  'ai-supply-bridge':'JPM 美國 IG 供給拆解','ai-tbac':'TBAC 科技融資年度原表','ai-sent-capex':'固定五大 Capex 同群組比較',
  'ai-sent-channels':'AI 發債幣別與融資範圍',
  fiscal:'財政餘額', 'treasury-supply':'美國財政部借款與標售', 'ai-official':'央行監測 AI 融資', fx:'FX 季度路徑','fx-spot':'FX 觀測',
  'sp-scenario':'S&P 年均情境','ubs-scenario':'UBS 條件情境',
  cma:'JPM 10–15 年報酬','cma-matrix':'JPM EUR／GBP 完整 PDF 矩陣',
  private:'Direct lending 毛收益','fed-private':'Fed 私募信用存量','fed-insurance':'Fed 壽險資產與負債',cre:'CRE 借款成本'
};

// R5 two-level choice: a tab lists its metrics (views of one item form one metric), and each metric lists its
// periods and bases as small buttons. A quarterly series also offers 「各家路徑」 (selection `path:<series>`).
const SCOPE_LABELS = {
  'annual-average':'曆年平均', 'annual-forecast':'年度預測（各來源權重依原文）', 'annual-unspecified':'年度統計方式未明',
  'q4-q4':'Q4/Q4', 'dec-yoy':'12 月同比', 'year-end-yoy':'年底同比（月份未明）', 'japan-fy-yoy':'日本財年',
  'india-fy':'印度財年', 'annual-total':'全年', 'global-hyper-gross':'全球跨幣別', 'usd-hyper-gross':'美元發行',
  'hyper-gross-currency-unspecified':'幣別未定義', 'quarter-average':'季均', 'quarter-unspecified':'時點未明',
  'quarter-yoy':'季度同比', 'qoq-ar':'季增年化', endpoint:'季末'
};
const FAMILY_LABELS = {
  endpoint:'季末／年底', 'quarter-unspecified':'原表季度值・時點未明', 'quarter-average':'季均',
  'quarter-yoy':'季度同比', 'qoq-ar':'季增年化'
};
const parenthetical = label => /（([^（）]*)）$/.exec(label)?.[1] || '';
const periodText = (period, scope) => {
  const quarter=/^(\d{4})Q([1-4])$/.exec(period);
  return quarter&&scope==='endpoint'&&quarter[2]==='4' ? quarter[1]+' 年底' : period;
};
function viewChoice(view, majorScope) {
  if (view.benchmark || view.issuerPopulation) return parenthetical(view.label) || view.label;
  const period=periodText(view.period,view.scope);
  if (majorScope) return view.scope===majorScope ? period : period+'（'+(SCOPE_LABELS[view.scope]||view.scope)+'）';
  if (view.scope==='endpoint') return period;
  if (FAMILY_LABELS[view.scope]) return period+' '+SCOPE_LABELS[view.scope];
  if (['month','meeting','default'].includes(view.scope)) return parenthetical(view.label) || view.period;
  return SCOPE_LABELS[view.scope] || parenthetical(view.label) || view.label;
}
const metricName = view => view.label.replace(/（[^（）]*）$/,'').replace(view.period,'').replace(/\s+/g,' ').trim();
function metricCategory(name, view) {
  if (view.dataset==='fx') return /INR|SGD|THB|IDR|PHP|MYR|HKD|KRW|TWD|CNY|JPY/.test(name)?'亞洲貨幣':'其他貨幣';
  if (/失業率/.test(name)) return '就業';
  if (/CPI|PCE|通膨|平減指數/.test(name)) return '物價';
  if (/重貼現率|政策利率|隔夜利率|存款利率|再融資|銀行利率/.test(name)) return '政策利率';
  if (/GDP|民間消費|住宅投資|設備投資|出口|進口|政府支出/.test(name)) return 'GDP 與成長';
  return '其他';
}
// Year-end first, then the calendar-year average, Q4/Q4 and other annual bases; otherwise the latest period.
const defaultScore = view => [view.scope==='endpoint'&&view.period==='2027Q4'?4:view.scope==='annual-average'?3
  :view.scope==='q4-q4'?2:/^\d{4}$/.test(view.period)?1:0, view.period, view.count||0];
function buildPicker(id) {
  const views=report.workbenchViews[id].views;
  const byItem=outlookCompat.group(views,view=>view.item);
  const groups=[...byItem.values()].map((members,index)=>{
    const best=members.slice().sort((a,b)=>{
      const [x,y]=[defaultScore(a),defaultScore(b)];
      return y[0]-x[0]||String(y[1]).localeCompare(String(x[1]))||y[2]-x[2];
    })[0];
    const names=outlookCompat.group(members,metricName);
    const frequent=[...names].sort((a,b)=>b[1].length-a[1].length)[0];
    const name=members.length>1&&frequent[1].length===1&&names.size===members.length?members[0].item
      :frequent[1].length===1?metricName(best):frequent[0];
    const series=outlookCompat.group(members.filter(view=>view.series),view=>view.series);
    const rows=[];
    for (const [key,list] of series) {
      if (list.length<2) continue;
      const ordered=list.slice().sort((a,b)=>a.period.localeCompare(b.period));
      const scopes=outlookCompat.group(ordered,view=>view.scope);
      const major=[...scopes].sort((a,b)=>b[1].length-a[1].length)[0][0];
      rows.push({label:FAMILY_LABELS[major]||SCOPE_LABELS[major]||major,series:key,
        seriesLabel:list[0].seriesLabel||name,
        choices:[...ordered.map(view=>({value:view.selection,text:viewChoice(view,major),title:view.label})),
          {value:'path:'+key,text:'季度趨勢',title:(list[0].seriesLabel||name)+'（季度趨勢）'}]});
    }
    const loose=members.filter(view=>!rows.some(row=>row.series===view.series));
    if (loose.length) rows.unshift({label:rows.length?'年度與其他口徑':'',choices:loose.map(view=>({
      value:view.selection,text:viewChoice(view),title:view.label}))});
    return {id:'m'+index,name,category:metricCategory(name,best),views:members,rows,initial:best.selection};
  });
  const categories=new Set(groups.map(group=>group.category));
  const grouped=groups.length>=8&&categories.size>1;
  const bySelection=new Map(groups.flatMap(group=>group.rows.flatMap(row=>row.choices.map(choice=>[choice.value,group]))));
  const labels=new Map(groups.flatMap(group=>group.rows.flatMap(row=>row.choices.map(choice=>[choice.value,choice.title]))));
  return {groups,grouped,bySelection,labels,summary:summaryTable(id,groups)};
}

const SUMMARY_CHARTS = new Set(['macroData','asiaMacro','developedMacro','fxForecasts']);
const REGIONS = ['馬來西亞','菲律賓','新加坡','加拿大','歐元區','全球','美國','中國','日本','英國','台灣','德國','法國',
  '澳洲','韓國','泰國','印尼','印度','香港','越南'];
const REGION_CODES = {'全球':'world','美國':'us','歐元區':'ea','中國':'cn','日本':'jp','台灣':'tw','英國':'uk','德國':'de',
  '法國':'fr','加拿大':'ca','韓國':'kr','泰國':'th','印尼':'id','馬來西亞':'my','菲律賓':'ph','印度':'in','新加坡':'sg',
  '澳洲':'au','香港':'hk','越南':'vn'};
const INDICATOR_KEYS = {GDP:'gdp',CPI:'cpi'};
const indicatorName = text => {
  const plain=text.replace(/^實質\s*/,'').trim();
  return /^(?:整體\s*)?CPI$|^整體(?:消費者)?通膨$/.test(plain) ? 'CPI' : /^GDP$/.test(plain) ? 'GDP' : plain || text;
};
// A compact table on top of a busy tab: rows are markets (or currency pairs), columns are indicators (or periods);
// a cell gives the median and the firm count and opens its view. Thin samples show the count only.
function summaryTable(id, groups) {
  if (!SUMMARY_CHARTS.has(id)&&groups.length<8) return null;
  const fx=groups.every(group=>group.views.every(view=>view.dataset==='fx'));
  const cells=[];
  for (const group of groups) {
    if (fx) {
      for (const view of group.views.filter(view=>view.scope==='endpoint'))
        cells.push({row:group.name,column:periodText(view.period,'endpoint'),order:view.period,view});
      continue;
    }
    const market=REGIONS.find(region=>group.name.startsWith(region));
    const view=group.views.find(member=>member.selection===group.initial);
    cells.push({row:market||'其他',column:market?indicatorName(group.name.slice(market.length)):group.name,order:'',view});
  }
  const rows=[...new Set(cells.map(cell=>cell.row))];
  if (!fx) {
    for (const row of rows) for (const column of new Set(cells.map(cell=>cell.column))) {
      const code=REGION_CODES[row], suffix=INDICATOR_KEYS[column];
      if (!code||!suffix||cells.some(cell=>cell.row===row&&cell.column===column)) continue;
      const view=specByKey.get(code+'-'+suffix);
      if (view) cells.push({row,column,order:'',view});
    }
  }
  const coverage=outlookCompat.group(cells,cell=>cell.column);
  const columns=[...coverage.keys()].sort((a,b)=>fx?coverage.get(a)[0].order.localeCompare(coverage.get(b)[0].order)
    :coverage.get(b).length-coverage.get(a).length);
  return {fx,rows,columns,cell:(row,column)=>cells.find(cell=>cell.row===row&&cell.column===column)?.view};
}
function summaryCell(view) {
  if (!view) return '<td class="summary-empty">—</td>';
  const stats=distributionStats(view.points.map(row=>row.value));
  const thin=view.summarize===false||stats.count<3;
  const digits=digitRule(view);
  const value=thin?'':chartNumber(stats.median,view.unit,digits)+(view.unit==='%'?'%':'');
  return '<td><button type="button" class="summary-cell'+(thin?' is-thin':'')+'" data-view="'+escapeHtml(view.selection)
    +'" data-view-chart="'+escapeHtml(view.chart)+'" data-count="'+stats.count+'"'+(thin?'':' data-median="'+stats.median+'"')+' title="'+escapeHtml(view.label)+'">'
    +(value?'<b>'+escapeHtml(value)+'</b> ':'')+'<small>'+stats.count+' 家</small></button></td>';
}
function summaryHtml(cfg) {
  const summary=cfg.picker?.summary;
  if (!summary) return '';
  return '<div class="chart-summary" tabindex="0" role="region" aria-label="'+escapeHtml(cfg.title+' · 總表')+'"><table>'
    +'<thead><tr><th scope="col">'+(summary.fx?'幣對':'市場')+'</th>'+summary.columns.map(column=>'<th scope="col">'
      +escapeHtml(column)+'</th>').join('')+'</tr></thead><tbody>'
    +summary.rows.map(row=>'<tr><th scope="row">'+escapeHtml(row)+'</th>'+summary.columns.map(column=>
      summaryCell(summary.cell(row,column))).join('')+'</tr>').join('')
    +'</tbody></table></div><p class="plot-note summary-note">格內為中位數與家數；未達 3 家只列家數。點格子切換到該檢視。</p>';
}

const pickers = new Map();
function chartConfig(id) {
  const expansion=report.workbenchViews?.[id];
  if (expansion) {
    if (!pickers.has(id)) pickers.set(id,buildPicker(id));
    const picker=pickers.get(id);
    const desc=id==='energyForecasts'
      ?'按期間和定義比較，每家每期一筆。Brent 曆年均價只計入原表採曆年均價的機構預測。空心點的原因見圖表明細。'
      :'按期間和定義比較。同一張圖上的機構預測都計入統計，每家每期一筆；空心點為參考值、同機構另一筆或非預測，不計入家數與中位數。';
    return {title:expansion.title,unit:expansion.views[0].unit,picker,
      select:[...picker.bySelection.keys()],labels:picker.labels,initial:picker.groups[0].initial,
      desc,references:true};
  }
  const config = {
    gdp:{title:'主要經濟體 GDP 熱圖',unit:'%',desc:'以口徑篩選。點位以各家定義為準；全球加權方式各異。', select:['年度與其他口徑','僅年平均','僅 Q4/Q4','僅亞太同一來源','台灣 GDP 比較']},
    // audit-14: the quarterly charts draw one merged-basis trend; a menu overlays the firms the reader picks.
    fed:{title:'聯準會政策利率的季度走勢',unit:'%',desc:'每季把各家的季末、季均、原表季度值、鄰近月份與其他目標區間端點（換算為可比的上限）合為一個樣本，每家取一筆最接近該季的預測。選單可以單獨看一家機構的路徑；選 GS 或 MS 時列出其會議時點。',trend:true, source:['AB01','TD-FC','SP-US'],fig:['abn']},
    curve:{title:'UST 曲線比較',unit:'%',desc:'用同一季橫比 2Y、5Y、10Y、30Y。各期限為該季的合併樣本，每家取一筆。',trend:true,select:quarters, initial:'2027Q4',fig:['abn']},
    rates:{title:'美國公債殖利率的季度路徑',unit:'%',desc:'按期限看各季機構分布。每季把季末、季均（含 S&P Ratings）、原表季度值與鄰近月份合為一個樣本，每家取一筆。',trend:true,select:tenor, initial:'10Y'},
    slope:{title:'UST 曲線斜率',unit:'bp',desc:'按同一來源的長短端作差。每家採同一發布來源、同一時點口徑的長短端。',trend:true,select:['2s10s','10s30s'], initial:'10s30s',fig:['abn']},
    ratesEnd:{title:'2027 年底殖利率分布',unit:'%',desc:'選擇期限，比較各機構的 2027 年底預測。',select:tenor, initial:'10Y'},
    credit:{title:'IG／HY 利差與壓力',unit:'bp',desc:'基準與壓力情境分列。',select:[...unique(db.credit.map(r=>r.item)),'PIMCO 評級與再融資']},
    defaults:{title:'公開投機級違約情境',unit:'%',desc:'Moody’s 全球 LTM 情境與 S&P 美國、歐洲公開 SG 可分別查看。點位之間的連線僅作引導。',select:['Moody’s 全球情境','S&P 公開 SG（美歐）','美國 HY 違約率（按母體）'],filter:['Global SG baseline','Moderately pessimistic','Severely pessimistic']},
    capex:{title:'2027 AI 支出按母體比較',unit:'兆美元',desc:'先選統計母體。公司集合、租賃處理和市場共識均可在證據檢視。',select:[...(db['ai-sent-capex']?.length?['固定五家 Capex']:[]),...unique(db.capex.map(row=>row.group)).filter(group=>group!=='五家業者模型'||!db['ai-sent-capex']?.length)],initial:db['ai-sent-capex']?.length?'固定五家 Capex':'大型業者與租賃',fig:['gs']},
    aiPath:{title:'GS 五家公司支出與發債路徑',unit:'十億美元',desc:'GS 自有圖表讀值。2026 Capex 是全年預測，發債為 11/4 YTD，兩者同期不可比。',select:['Capex 與發債','原報告發債／Capex'],fig:['gs']},
    issuance:{title:'公開債供給與融資監測',unit:'十億美元',desc:'切換美國整體 IG、直接債與廣義 AI 融資。圖表附原始統計範圍。',select:['US IG gross','AI／Hyperscaler 與其他工具','幣別與廣義融資','未明 gross/net','2026 官方監測','美國 IG／HY 發行（按口徑）'],fig:['fed-ai','tbac-ai']},
    capital:{title:'JPM 累積資金結構',unit:'兆美元',desc:'每次顯示一個建設期的資金口徑。LTCMA 融資分項與 BoE 引述的總額分別標示來源。',select:['LTCMA 至 2030 累積資金','五年債務估計'],source:['JP10','BOE-SEP'],fig:['jpm-funding']},
    fiscal:{title:'2027 主權債供給與承接',unit:'',desc:'比較市場須承接的淨供給，並可切換各市場的政府淨發行及 ECB 到期。金額保留本幣。',select:['G4 市場淨供給','歐洲市場淨供給','G4 政府淨發行','ECB 公共部門到期','EIA Brent 季度路徑','DB 財政餘額','美國財政部借款與 TGA','美國財政部長券標售','英債回購'],filter:unique(db.fiscal.map(r=>r.item)),fig:['gs-g4-supply']},
    sovereign:{title:'歐洲主權 10Y 相對 Bund',unit:'bp',desc:'ABN 同季末比較。2028 年只列終點。',select:[...quarters,'2028Q4'],initial:'2027Q4',fig:['abn']},
    fx:{title:'單一貨幣對的季度路徑',unit:'匯率',desc:'逐一比較各貨幣對。每季把季末、季均、原表季度值、方向指引與約一年期目標合為一個樣本，每家取一筆最接近該季的預測。',trend:true,select:unique(db.fx.map(r=>r.item)),initial:'USD/TWD',fig:['ing','westpac-fx']},
    scenarios:{title:'不同衝擊下，美債與美股怎麼走',unit:'',desc:'UBS 為條件點位，S&P 為曆年平均。兩套情境各自比較。',select:['UBS 跨資產','S&P 年均','各家情境機率']},
    cma:{title:'CMA · 長期年化假設',unit:'%',desc:'JPM 10–15 年。下方工具可查所有 EUR／GBP 資產和相關係數。',select:['跨幣別固定收益','EUR 固收矩陣','GBP 固收矩陣','各家長期報酬原表'],fig:['jpm-eur','jpm-gbp']},
    private:{title:'私募信用的收益與規模',unit:'%',desc:'BlackRock 2027 毛收益示意。可切換 Fed 私募信用存量與美國壽險資產負債結構。',select:['BlackRock 毛收益','Fed 私募信用存量','Fed 壽險資產與負債'],fig:['fed-ins']},
    cre:{title:'CRE 固定利率借款成本',unit:'%',desc:'PGIM 2026Q3、≤60% LTV，原研究圖表近似。借款成本與投資者收益的定義不同。'}
  };
  const selected=config[id];
  selected.references=['fed','rates','ratesEnd','gdp','fx','issuance'].includes(id);
  return selected;
}

const riskColors = {'Global SG baseline':'#087358','Moderately pessimistic':'#9d4f06','Severely pessimistic':'#9b3853'};
const defaultLabels = {'Global SG baseline':'全球基準','Moderately pessimistic':'中度壓力','Severely pessimistic':'重度壓力'};
const labelFor = input => defaultLabels[input] || input;
// Conditional scenarios are not forecasts: they stay off the comparison charts and are listed in the raw table and
// the institution drawer with their own label (and a link when the site has the institution's scenario chart).
// Mirrors comparison_specs.is_conditional_observation: conditional and stress scenarios (marked in rawKind, kind,
// scope or scenario, or named in the basis) stay off the comparison charts.
const SCENARIO_KINDS = ['scenario','risk scenario','ai bust','條件情境','風險情境','壓力情境'];
const SCENARIO_WORDS = /\brisk[ -]scenario\b|\bAI bust\b|條件情境|風險情境|壓力情境/i;
const isScenario = row => ['rawKind','kind','scope','scenario'].some(field=>
    SCENARIO_KINDS.includes(String(row[field] || '').trim().toLowerCase().replace(/-/g,' ')))
  || ['scenario','group','rawBasis','basis'].some(field=>SCENARIO_WORDS.test(row[field] || ''));
const scenarioHash = view => '#chart-scenarios?view='+encodeURIComponent(view).replace(/%20/g,'+');
const scenarioChart = row => row.institution==='UBS CIO' ? scenarioHash('UBS 跨資產')
  : (db['scenario-prob'] || []).some(other=>other.institution===row.institution) ? scenarioHash('各家情境機率') : '';
const scenarioTag = row => '<span class="excluded-tag scenario-tag" data-i18n-unit>條件情境，不屬預測</span>'
  +(scenarioChart(row)?' <a class="scenario-link" href="'+escapeHtml(scenarioChart(row))+'">看情境圖</a>':'');
const allRows = () => Object.keys({...db,...extraRows}).flatMap(chartRows);
let scenarioPool;
function scenarioRows(view) {
  if(!scenarioPool)scenarioPool=allRows().filter(isScenario);
  const item=view.item==='ECB 存款利率'?['ECB 存款利率','ECB depo']:[view.item];
  return scenarioPool.filter(row=>item.includes(row.item)&&(!view.unit||row.unit===view.unit)
    &&(row.period===view.period||row.period===view.period.slice(0,4)));
}
function statusHtml(row, status) {
  if (isScenario(row)) return scenarioTag(row);
  const state=status?.(row);
  return state?.group ? sampleTag(state.group+'，另組統計') : state&&!state.counted ? excludedTag(state.reason) : '';
}
// `lead`: a column after the institution, such as the quarter or tenor in which a trend chart counts the row.
function chartTable(rows,title,{modal = false, digits, status, lead} = {}) {
  const grouped=rows.some(row=>row.group);
  return table(['機構',...(lead?[lead.header]:[]),...(grouped?['類別']:[]),'指標',...(lead?.period?[]:['期間']),'數值','口徑'],
    rows.map(r=>{
      const nature=isReference(r)?classLabels[r.class]:'';
      const basis=[r.rawBasis || r.basis,basisBadge(r),r.locator,
        r.sourceDate && '發布 '+r.sourceDate,r.estimateDate && '資料 '+r.estimateDate,
        r.composition?.join('、'),r.evidenceStatus,r.leaseBasis].filter(Boolean).join(' · ');
      const tag=statusHtml(r,status);
      return [{text:displayName(r),institution:isReference(r)?'':r.institution},...(lead?[lead.value(r)]:[]),...(grouped?[r.group||'—']:[]),
        r.item,...(lead?.period?[]:[r.rawPeriod||r.period]),{text:modal?rawObservation(r,r.unit):chartObservation(r,r.unit,digits),number:true},
        {html:tag+(modal?escapeHtml([nature,basis].filter(Boolean).join(' · ')):escapeHtml(nature)+note(basis))}];
    }),
  title,{observation:true,rowAttrs:index=>{
    const state=isScenario(rows[index])?{counted:false}:status?.(rows[index]);
    return state?' data-counted="'+state.counted+'"':'';
  }});
}
const graphResult = (html, rows) => ({html, rows});
const lineResult = (rows, labels, entity, key, unit, extra = {}, showLegend = false) => {
  const series = seriesFor(rows,labels,entity,key).map((s,i)=>({...s,...(extra[s.name]||{}),color:extra[s.name]?.color||institutions[s.name]||colors[i%colors.length]}));
  const describe = i => {
    const visible=series.filter(line=>Number.isFinite(line.values[i]));
    if (!visible.length) return '';
    const values=visible.map(line=>labelFor(line.name)+' · '+chartObservation(line.observations[i],unit));
    return {summary:[labels[i],...values].join('\n'),
      details:[labels[i],...visible.map(line=>observationTip(line.observations[i]))].join('\n')};
  };
  const legend=showLegend?'<div class="plot-legend"><div class="distribution-key">'+series.map(line=>
    '<span><i class="swatch" style="--series:'+line.color+'" aria-hidden="true"></i>'+escapeHtml(labelFor(line.name))+'</span>'
  ).join('')+'</div></div>':'';
  return graphResult(lineChart(labels,series,unit,{describePeriod:describe,legend}),rows);
};
const plotDots = (rows,unit) => graphResult(dotChart(rows,unit),rows);

function scenarioProfiles(rows, annual) {
  const items=annual?['實質GDP成長','設備投資成長']:['UST 10Y','S&P 500'];
  const labels={'實質GDP成長':'實質 GDP 成長','UST 10Y':'10Y 美債殖利率'};
  const panels=items.map(item=>{
    const points=rows.filter(row=>row.item===item);
    const upper=Math.max(...points.map(row=>row.value));
    const list=points.map(row=>{
      const name={'通膨與利率衝擊':'通膨衝擊','Goldilocks':'溫和成長低通膨','AI 泡沫破裂':'AI 泡沫破裂'}[row.group]||row.group;
      return '<div class="scenario-profile-row"><span>'+escapeHtml(name)+'</span><strong>'+chartNumber(row.value,row.unit)
        +(row.unit==='%'?'%':' 點')+'</strong><i'+markAttrs(observationTip(row))+institutionAttr(row.institution)+' style="--profile:'+100*row.value/upper+'%"></i></div>';
    }).join('');
    return '<div><h4>'+escapeHtml(labels[item]||item)+'</h4>'+list+'</div>';
  });
  return '<div class="scenario-profiles">'+panels.join('')+'</div>'+noteLine('兩個指標各自使用自己的尺度。完整變數請見表格。');
}

function sovereignSupply(selection) {
  const europe=selection==='歐洲市場淨供給';
  const markets=europe?['德國','法國','義大利','西班牙','荷蘭','歐盟（EU）']:['美國','歐元區','英國','日本'];
  const item=selection.replace(/^(G4 |歐洲)/,'');
  const rows=markets.flatMap(market=>db['g4-sovereign-supply'].filter(r=>r.group===market&&r.item===item));
  const values=markets.map(market=>{
    const [before,after]=['2026','2027'].map(period=>rows.find(r=>r.group===market&&r.period===period));
    return {market,before,after,change:(after.value/before.value-1)*100};
  });
  const limit=Math.max(20,Math.ceil(Math.max(...values.map(v=>Math.abs(v.change)))/10)*10);
  const html=values.map(({market,before,after,change})=>{
    const width=Math.abs(change)/limit*50;
    const start=change<0?50-width:50;
    return '<li><div class="supply-chart-label"><strong>'+escapeHtml(market)+'</strong><span>'+num(before.value)
      +' → '+num(after.value)+' <small>'+escapeHtml(after.unit)+'</small></span></div>'
      +'<div class="supply-change"><div class="supply-change-track"><i'
      +markAttrs(observationTip(before)+'\n'+observationTip(after))+institutionAttr(after.institution)+' style="left:'
      +start.toFixed(2)+'%;width:'+width.toFixed(2)+'%" class="'+(change<0?'decrease':'increase')+'"></i></div>'
      +'<b>'+escapeHtml(pct(Math.round(change*10)/10))+'</b></div></li>';
  }).join('');
  const reading=(europe?'各國及歐盟發行人分列。':'各市場金額採各自的本幣單位。')
    +(item==='市場淨供給'?'市場淨供給為政府淨發行扣除央行淨買賣。':'政府淨發行為總發行扣到期額。');
  return {...graphResult('<ul class="supply-chart" aria-label="2026 與 2027 預測比較">'+html+'</ul>'
    +noteLine('右側以相同尺度比較 2027 年變動率。'+reading),rows),reading};
}

function distributionStats(points) {
  const values = points.filter(Number.isFinite).sort((a,b)=>a-b);
  const count = values.length;
  if (!count) return {count:0,min:null,max:null,mean:null,median:null};
  // Sum and take the center using scaled decimal integers before converting back to numbers.
  const decimals=values.map(value=>{
    const [mantissa,exponent='0']=value.toString().split('e');
    const [whole,fraction='']=mantissa.split('.');
    return {integer:BigInt(whole+fraction),places:fraction.length-Number(exponent)};
  });
  const places=Math.max(0,...decimals.map(value=>value.places));
  const scaled=decimals.map(value=>value.integer*10n**BigInt(places-value.places));
  const scale=10**places;
  return {
    count,min:values[0],max:values[values.length-1],
    mean:Number(scaled.reduce((sum,value)=>sum+value,0n))/(scale*count),
    median:Number(scaled[Math.floor((count-1)/2)]+scaled[Math.floor(count/2)])/(scale*2)
  };
}

// The order mirrors forecast_rules.selection_priority() in the build.
function selectionPriority(row) {
  const date=/^(\d{4})(?:-(\d{2})(?:-(\d{2}))?|-Q([1-4]))?$/.exec(row.published || '');
  const start=date ? Number(date[1])*10000+Number(date[2] || (date[4] ? Number(date[4])*3-2 : 1))*100+Number(date[3] || 1) : 0;
  return [start,...['rolling','quarter-average','quarter-unspecified'].map(flag=>!row.methods?.includes(flag)),
    !row.media,!row.derivedPopulation,row.benchmark!=='juli'];
}

function latestPoints(rows, subgroup = () => '') {
  const selected=new Map();
  for (const row of rows) {
    if (!isSample(row)) continue;
    const key=JSON.stringify([row.institution,subgroup(row)]);
    const previous=selected.get(key);
    const priority=selectionPriority(row);
    const other=previous && selectionPriority(previous);
    const changed=other && priority.findIndex((value,i)=>value!==other[i]);
    if (!previous || changed>=0 && priority[changed]>other[changed]) selected.set(key,row);
  }
  return [...selected.values()];
}

function institutionDistribution(rows) {
  return distributionStats(latestPoints(rows).map(row=>row.value));
}

function matchingScope(row, scope) {
  if (scope==='quarter-average') return isQuarterAverage(row);
  if (scope==='endpoint' && isQuarterAverage(row)) return false;
  if (scope==='annual-forecast' && row.scope) return ['annual-average','annual-unspecified'].includes(row.scope);
  if (row.scope) return row.scope===scope;
  const basis=row.basis || '';
  if (scope==='endpoint') return /^(季末點位|曆年年底點位)/.test(basis);
  if (scope==='annual-average'||scope==='annual-forecast') return /^(年平均|台灣曆年實質)|年度平均/.test(basis);
  return false;
}

function referencePoints(rows, eligible) {
  const selected=new Map();
  for (const row of rows) {
    if (!isReference(row) || row.superseded || row.verification==='mismatch' || isScenario(row) || !eligible(row) ||
        !(Number.isFinite(row.value) || Number.isFinite(row.low)&&Number.isFinite(row.high))) continue;
    const key=JSON.stringify([displayName(row),row.class,row.period,row.value,row.scope,row.low,row.high]);
    const old=selected.get(key);
    if (!old || (row.published || '')>(old.published || '') ||
        (row.published || '')===(old.published || '') && row.quote && !old.quote) selected.set(key,row);
  }
  return [...selected.values()];
}

const summaryLegend = [
  ['median','中位數'], ['mean','平均'], ['range','最低–最高']
];
const meanColor='#a17029', medianColor='#216b66';
const quarterlyName = (name, observations) => {
  const values=observations.filter(Boolean);
  if (values.every(isQuarterAverage)) return name+'（季均）';
  if (values.some(isQuarterAverage)) return name+'（含季均）';
  return name;
};

function describePeriod(labels, stats, unit, series = [], legacy = false, digits) {
  return i => {
    const s=stats[i];
    const observations=series.map(line=>line.observations[i]).filter(r=>Number.isFinite(r?.value));
    if (!s.count && !observations.length) return '';
    const format=value=>legacy?num(value,3)+unit:chartValue(value,unit,fxPrecision.has(unit)?'':unit,digits);
    const summary=s.count
      ? labels[i]+' · 最低 '+format(s.min)+' · 最高 '+format(s.max)
        +' · 平均 '+format(s.mean)+' · 中位數 '+format(s.median)+' · '+s.count+' 家'
      : labels[i];
    return {summary,details:observations.length?[summary,...observations.map(row=>observationTip(row,row.unit,legacy?rawObservation:(point,label)=>chartObservation(point,label,digits)))].join('\n'):''};
  };
}

const statAttributes = (stats, period) =>
  ' data-stat-period="'+escapeHtml(period)+'"'+['min','max','mean','median','count']
    .map(key=>' data-'+key+'="'+stats[key]+'"').join('');

// `notes`: method notes of the chart above (e.g. 「各家路徑」's range and lock notes) join this line instead of floating.
function statsLine(stats, period, unit, {points = false, item = '', ranges = false, label = unit, methodology = '', digits, notes = ''} = {}) {
  if (!stats?.count) return '';
  const suffix=unitSuffix(label);
  return '<p class="distribution-latest"'+statAttributes(stats,period)+'><span class="distribution-period"><strong>'+escapeHtml(period)+'</strong>'
    +'<small class="distribution-count">'+stats.count+' 家</small></span>'
    +(points ? '<span>預測樣本</span>' : '')
    +(item ? '<span>'+escapeHtml(item)+'</span>' : '')
    +'<span>'+(ranges?'比較點範圍':'區間')+' <b>'+chartNumber(stats.min,unit,digits)+'–'+chartNumber(stats.max,unit,digits)+suffix+'</b>'
    +(ranges?note('原始區間見圖。'):'')+'</span>'
    +'<span>平均 <b>'+chartValue(stats.mean,unit,label,digits)+'</b></span>'
    +'<span>中位數 <b>'+chartValue(stats.median,unit,label,digits)+'</b>'+note(methodology)+'</span>'
    +(notes?'<span class="stat-notes">'+notes+'</span>':'')+'</p>';
}

function pathDifference(value, median, unit, digits, en = false) {
  if (median==null) return en?'No median':'無中位數';
  const difference=value-median;
  const bp=unit==='%'||unit==='bp';
  const amount=bp&&unit==='%'?difference*100:difference;
  const currency=unit.endsWith('/TWD')?'元':unit.endsWith('/JPY')?'日圓':unit.endsWith('/USD')?'美元':
    unit.endsWith('/CNY')?'人民幣元':unit.endsWith('/KRW')?'韓元':unit;
  // A level difference uses the metric's display digits (e.g. 1.35 元, not 1.350 元); bp keeps its own rounding.
  const label=bp?'bp':en?window.outlookI18n.text(currency):currency;
  const result=chartValue(Math.abs(amount),bp?'bp':unit,label,bp?undefined:digits);
  if (Math.abs(amount)<1e-8) return en?'at the median':'等於中位數';
  if (en) return result+(amount>0?' above':' below')+' the median';
  return (amount>0?'高於':'低於')+'中位數 '+result;
}

// Slopes computed from same-source yields, plus slopes a source reports directly (JPM PB's 2s10s), as in the data layer.
const slopeRows = () => [...report.curveSlopes,...chartRows('curve-slope-reported')];
const curvePairs=[['2s10s','2Y','10Y'],['10s30s','10Y','30Y']];
function pairedCurves(observations) {
  return curvePairs.map(([name,short,long])=>{
    const from=observations.find(row=>row?.item===short&&isSample(row));
    const to=observations.find(row=>row?.item===long&&isSample(row));
    const comparable=from&&to&&from.source===to.source &&
      (from.rawPeriod || from.period)===(to.rawPeriod || to.period) &&
      isQuarterAverage(from)===isQuarterAverage(to) &&
      Boolean(from.methods?.includes('rolling'))===Boolean(to.methods?.includes('rolling'));
    return {name,value:comparable?Number(((to.value-from.value)*100).toPrecision(12)):null};
  });
}
function curvePairText({name,value}, count, digits) {
  return name+' '+(value==null?'—':chartValue(value,'bp','bp',digits))+(count==null?'':'（'+count+' 家）');
}
function referenceLegend(rows) {
  const kinds=unique(rows.filter(isReference).map(row=>row.class));
  return kinds.length?'<div class="reference-key">'+kinds.map(kind=>
    '<span><i class="'+kind+'" aria-hidden="true"></i>'+escapeHtml(classLabels[kind])+'</span>').join('')+'</div>':'';
}

function referenceSummary(rows) {
  const counts = outlookCompat.byKey(rows, row => row.class);
  return '參考值 '+rows.length+' 筆（'+['official','survey','market'].filter(kind=>counts[kind])
    .map(kind=>({official:'官方',survey:'調查',market:'市場定價'})[kind]+' '+counts[kind].length).join('、')+'）';
}

function referenceTable(rows,title) {
  return table(['機構','地區或項目','期間','數值','性質','口徑'],rows.map(row=>[
    displayName(row),[row.group,row.methods?.includes('fed-mid') ? row.rawItem || row.item : row.item].filter(Boolean).join(' · '),row.rawPeriod||row.period,
    {text:chartObservation(row),number:true},classLabels[row.class],
    {html:[(row.rawBasis || row.basis),row.locator].filter(Boolean).map(text=>'<small>'+escapeHtml(text)+'</small>').join('')}
  ]),title,{observation:true});
}

// R5 (章首路徑圖): the observations of each column outside the chart's counted points are hollow marks there, with
// the reason the comparison tab of the same series and period gives (views aligned with the labels). A team the
// chart filter hides stays hidden; references keep their own style; conditional scenarios stay off the chart.
function pathOthers(views, drawn, visible) {
  const skip=new Set(drawn.map(observationKey));
  const others=[];
  views.forEach((view,index)=>{
    for (const row of view?[...(view.others || []),...view.points]:[]) {
      const key=observationKey(row);
      if (skip.has(key)||isReference(row)||isScenario(row)||!visible(row)) continue;
      skip.add(key);
      const reason=view.excludedReasons?.get(key) || (view.countedKeys?.has(key) ? '本圖每家每季取一點' : '');
      others.push({index,row:{...row,rawPeriod:row.rawPeriod||row.period,excludedReason:reason||row.excludedReason||'本圖取樣口徑不同'},
        color:institutions[row.institution]});
    }
  });
  return others;
}
const seriesViews = (series, labels, period) => labels.map(label=>workbenchSpecs.find(view=>view.series===(typeof series==='function'
  ?series(label):series)&&view.period===(period||label)));

function comparisonResult(rows, labels, key, unit, showInstitutions, {
  label = name=>name, dashed = [], references = true, referenceFilter = () => true,
  conditions = [], curve = false, digits, summaryPeriod, others = [], metric = '', otherViews = null, visible = () => true,
  mentions = []
} = {}) {
  const sample=latestPoints(rows.filter(row=>labels.includes(row[key])),row=>row[key]);
  const eligibleRefs=referencePoints(rows,row=>labels.includes(row[key])&&referenceFilter(row));
  const overlays=references?eligibleRefs:[];
  if (otherViews) others=[...others,...pathOthers(otherViews,[...sample,...eligibleRefs,...conditions],visible)];
  const series=seriesFor(sample,labels,'institution',key);
  const stats=labels.map(value=>distributionStats(sample.filter(row=>row[key]===value).map(row=>row.value)));
  const last = outlookCompat.lastIndex(stats,(stat,index)=>stat.count>0&&(!summaryPeriod||labels[index]<=summaryPeriod));
  const end = sample.filter(row=>row[key]===labels[last]).sort((a,b)=>a.value-b.value);
  const emphasized = new Set([end[0]?.institution,end[end.length-1]?.institution,
    ...end.slice().sort((a,b)=>Math.abs(a.value-stats[last].median)-Math.abs(b.value-stats[last].median))
      .slice(0,3).map(row=>row.institution)]);
  const named = series.map(line=>({...line,name:label(line.name,line.observations),
    color:institutions[line.name],dashed:dashed.includes(line.name)||line.observations.some(row=>row && isQuarterAverage(row)),
    dimmed:series.length>12&&!emphasized.has(line.institution)&&!matchesInstitution(line.institution)}));
  const conditionPaths=seriesFor(conditions.map(row=>{
    const scenario=(row.scenario || row.rawBasis || row.basis).replace(/^年底[；;]\s*/,'').split(/[；;]/)[0];
    return {...row,pathKey:row.institution+'｜'+scenario};
  }),labels,'pathKey',key).map(line=>({...line,conditional:true,dashed:true,color:'#865275'}));
  const overlaySeries = overlays.map(row=>({
    name:displayName(row), institution:'',
    color:referenceColors[row.class]||'#8a5624', reference:true,
    observations:labels.map(value=>value===row[key]?row:undefined),
    values:labels.map(value=>value===row[key]?comparisonValue(row):null), dashed:true
  }));
  const offAxis=referencePoints(rows,row=>!labels.includes(row[key])||!referenceFilter(row));
  let legend=referenceLegend(overlays);
  // 「各家路徑」 under a report paragraph: the named firms' paths take their own colours (the key names them) and are
  // drawn on top; every other path is grey. Hollow rings follow their firm's colour.
  if (showInstitutions&&mentions.length) {
    const lineColor=new Map();
    for (const line of named) if (isMentioned({institution:line.institution},mentions)) {
      lineColor.set(line.institution,mentionPalette[lineColor.size%mentionPalette.length]);
    }
    for (const line of named) {
      line.color=lineColor.get(line.institution)||otherPathColor;
      line.dimmed=false;
    }
    named.sort((a,b)=>lineColor.has(a.institution)-lineColor.has(b.institution));
    // A named firm with only not-counted values here (OCBC's direction guidance) gets its own ring colour.
    const ringOnly=new Set();
    for (const {row} of others) if (!isReference(row)&&isMentioned(row,mentions)&&!lineColor.has(row.institution)) {
      lineColor.set(row.institution,mentionPalette[lineColor.size%mentionPalette.length]);
      ringOnly.add(row.institution);
    }
    others=others.map(other=>isReference(other.row)||!lineColor.has(other.row.institution)?other
      :{...other,named:true,color:lineColor.get(other.row.institution)});
    const missing=mentionMissing(mentions,[...rows,...others.map(other=>other.row)]);
    legend+='<div class="path-mentions">'+(lineColor.size?'<p class="mention-found"><span class="mention-label">段落提到</span>'
      +[...lineColor].map(([name,color])=>'<span class="mention-chip '+(ringOnly.has(name)?'is-hollow':'is-line')
        +'"><i aria-hidden="true" style="--series:'+color+'"></i><span data-i18n-unit>'+escapeHtml(name)+'</span>'
        +(ringOnly.has(name)?'<small>不計入</small>':'')+'</span>').join('')
      +'<span class="mention-chip is-line is-other"><i aria-hidden="true" style="--series:'+otherPathColor+'"></i>其他機構</span></p>':'')
      +(missing.length?'<p class="mention-missing"><span>'+escapeHtml('段落提到但本圖無此期間數字：'+missing.join('、'))+'</span></p>':'')+'</div>';
  }

  // Hollow rings of official, survey or market values take their class colour; the key names those classes.
  const ringKinds=unique(others.map(other=>other.row).filter(row=>isReference(row)&&!overlays.some(ref=>ref.class===row.class))
    .map(row=>row.class));
  if (ringKinds.length) legend+='<div class="reference-key">'+ringKinds.map(kind=>
    '<span><i class="'+kind+' is-ring" aria-hidden="true"></i>'+escapeHtml(classLabels[kind])+'</span>').join('')+'</div>';
  const positionsByTenor=curve?labels.map(value=>Math.sqrt(parseInt(value,10))):undefined;
  const suffixUnit=fxPrecision.has(unit)?'':unit;
  const describe=describePeriod(labels,stats,unit,named,false,digits);
  const paired=curve?named.map(line=>pairedCurves(line.observations)):[];
  const groupPairs=curvePairs.map(([name],i)=>{
    const summary=distributionStats(paired.map(points=>points[i].value));
    return curvePairText({name,value:summary.median},summary.count);
  });
  const pairsNote=curve?'<p class="plot-note curve-pairs">配對中位數 · '+groupPairs.join(' · ')
    +note('同機構、同來源、同觀測期間及時點配對中位數')+'</p>':'';
  const suffixUnitLabel=suffixUnit || unit;
  const methodology=curve?'各期限按可用樣本彙整。':'各季樣本不同。';
  const tail=last<0?'':statsLine(stats[last],labels[last],unit,{label:suffixUnit,methodology,digits});
  const values=table(['期間／期限','最低','最高','平均','中位數','機構數'],stats.map((stat,i)=>
    [labels[i],...[stat.min,stat.max,stat.mean,stat.median].map(v=>({text:v==null?'—':chartValue(v,unit,suffixUnit,digits),number:true})),stat.count]),
    '機構分布與樣本家數',{rowAttrs:i=>statAttributes(stats[i],labels[i])});
  const withReferences=html=>html+(overlays.length?referenceTable(overlays,'同口徑參考值'):'');
  const result={rows,otherReferences:offAxis,referenceRows:eligibleRefs};
  if (showInstitutions) {
    function pathTip(line,i) {
      const row=line.observations[i];
      const s=stats[i];
      const period=curve?row.period+' '+labels[i]:row.rawPeriod||labels[i];
      if (line.conditional) return [line.name,period,rawObservation(row,suffixUnitLabel),row.rawBasis || row.basis].join('／');
      const first=[line.institution,period,chartObservation(row,unit,digits),pathDifference(row.value,s.median,unit,digits)].join('／');
      const group=(period===labels[i]||curve?'':'圖上 '+labels[i]+' · ')+(s.count
        ?'中位數 '+chartValue(s.median,unit,suffixUnit,digits)+' · 區間 '+chartNumber(s.min,unit,digits)+'–'+chartValue(s.max,unit,suffixUnit,digits)+' · '+s.count+' 家'
        :'0 家比較樣本');
      const slopes=curve?pairedCurves(line.observations).map(point=>curvePairText(point)).join(' · '):'';
      const basis=basisBadge(row)||(/原表季度/.test(line.name)?'原表季度':'');
      return [first,group,slopes,basis].filter(Boolean).join('\n');
    }
    const pathNotes=(named.some(line=>line.observations.some(hasRange))
      ?note('線段為原始區間，菱形為中點。若採用其他比較值，圓點標示連線所用的數值。'):'')
      +note((conditionPaths.length?'淡紫色虛線標示條件情境。':'')+'點選路徑可鎖定；再點一次或按 Esc 解除。');
    const pathTail=last<0?'':statsLine(stats[last],labels[last],unit,{label:suffixUnit,methodology,digits,notes:pathNotes});
    // F-46: conditional scenario rows (UBS) share the team name; the table labels them as the chart's dashed paths do.
    const pathRows=[...sample,...conditions.map(row=>({...row,qualifier:[row.qualifier,'條件情境'].filter(Boolean).join(' ')}))];
    if (others.length) result.otherRows=others.map(other=>other.row);
    return {...result,html:lineChart(labels,[...named,...conditionPaths,...overlaySeries],unit,
      {describePeriod:describe,pathTip,positionsByTenor,legend,digits,others,metric})
      +(pathTail||'<div class="note-line">'+pathNotes+'</div>')+pairsNote,
      tableHtml:withReferences(chartTable(pathRows,'各家路徑',{digits}))};
  }
  const spotlight=named.filter(line=>matchesInstitution(line.institution));
  const composite=[
    {name:'平均',values:stats.map(s=>s.mean),color:meanColor,showMarks:false,dashed:true},
    {name:'中位數',values:stats.map(s=>s.median),color:medianColor,dashed:false,describe:i=>describe(i)?.summary}
  ];
  composite.push(...spotlight.map(line=>({...line,color:'#985722'})));
  const heading=last<0?'':'<div class="distribution-key">'+summaryLegend.map(([style,text])=>
    '<span><i class="key-'+style+'" aria-hidden="true"></i>'+text+'</span>').join('')
    +spotlight.map(line=>'<span class="spotlight-key">'+escapeHtml(line.name)+'</span>').join('')+'</div>';
  const sampleCounts=labels.some(value=>/^\d{4}Q[1-4]$/.test(value))?stats.map(s=>s.count):undefined;
  if (others.length) result.otherRows=others.map(other=>other.row);
  const frameLegend=heading||legend?'<div class="plot-legend">'+heading+legend+'</div>':'';
  return {...result,html:lineChart(labels,[...composite,...overlaySeries],unit,{distribution:stats,
    describePeriod:describe,positionsByTenor,sampleCounts,legend:frameLegend,digits,others,metric})+tail+pairsNote,
    tableHtml:withReferences(values)};
}

// Mirrors forecast_rules.comparable_endpoint: a fourth-quarter value without stated timing counts for the year end.
const isFxPoint = row => !isQuarterAverage(row) && !['directional','rolling','month','quarter-range'].some(flag=>row.methods?.includes(flag))
  && ((row.scope==='quarter-unspecified'||row.methods?.includes('quarter-unspecified')) ? /Q4$/.test(row.period)
    : matchingScope(row,'endpoint'));
const fxRows = (pair, pointsOnly) => chartRows('fx').filter(row=>row.item===pair&&(!pointsOnly||isFxPoint(row)));
const isFxDistribution = rows => new Set(rows.filter(row=>isSample(row)&&!detailOnly(row)).map(row=>row.institution)).size>1;

// The embedded view of a comparison: by key, or the view with the same item, period, basis and unit (the
// year-end UST tenors share the quarterly views' samples; see comparison_specs.workbench_views).
function embeddedView(spec) {
  if (spec.points) return spec;
  return specByKey.get(spec.key) || workbenchSpecs.find(view=>view.item===spec.item&&view.period===spec.period
    &&view.scope===spec.scope&&(!spec.unit||view.unit===spec.unit));
}

const viewStatus = view => row => observationStatus(row, view);
// The comparison view behind an overview metric (the drawer's 「看比較圖」 and the audit use it).
function viewForMetric(key) {
  const metric=(report.consensus || []).find(row=>row.key===key);
  const item=metric?.chart==='fed'?'Fed 上限':metric?.selection;
  return specByKey.get(key) || (metric && workbenchSpecs.find(view=>view.period===metric.period&&view.item===item
    &&view.scope===(metric.scope || 'endpoint')));
}
window.outlookScenarios = key => {
  const view=viewForMetric(key);
  return view ? [...new Map([...(view.others || []),...(view.references || [])].filter(isScenario).concat(scenarioRows(view))
    .map(row=>[observationKey(row),row])).values()] : [];
};
window.outlookViewHash = key => {
  const view=viewForMetric(key);
  return view ? chartHash(view.chart,new URLSearchParams({view:view.selection,mode:'stats'})) : '';
};
// One comparison drawn from the embedded sets: solid points are the sample (N, median, range); every other
// observation of the metric and period is a hollow mark with its reason; references keep their style.
function renderEmbeddedView(view, references, sort, metric = view.key || view.chart+'|'+view.selection, mentions = []) {
  const sample=view.points;
  const refs=(view.references || []).filter(row=>!isScenario(row));
  const reasons=new Map((view.others || []).map(row=>[observationKey(row),row]));
  const refRows=refs.map(row=>({...row,...(reasons.get(observationKey(row)) ? {
    excludedReason:reasons.get(observationKey(row)).excludedReason,rawPeriod:row.rawPeriod||row.period} : {})}));
  // A reference reported by two source documents with the same value is drawn once (the selected reference).
  const sameReference=row=>JSON.stringify([displayName(row),row.class,row.period,row.value??null,row.low??null,row.high??null,row.scope??null]);
  const refKeys=new Set([...refs.map(observationKey),...refs.map(sameReference)]);
  const others=(view.others || []).filter(row=>!refKeys.has(observationKey(row))
    &&!(isReference(row)&&refKeys.has(sameReference(row)))&&!isScenario(row));
  const scenarios=[...new Map([...(view.others || []),...(view.references || [])].filter(isScenario).concat(scenarioRows(view))
    .map(row=>[observationKey(row),row])).values()];
  const shownOthers=references?others:others.filter(row=>!isReference(row));
  const stats=distributionStats(sample.map(row=>row.value));
  const digits=digitRule(view);
  const summarize=view.summarize!==false&&stats.count>=3;
  // audit-14: the chart's other concept groups (GDP Q4/Q4 beside the calendar year) with their own statistics.
  const groups=(view.groups || []).map(group=>({label:group.label,family:group.family,rows:group.points,
    stats:distributionStats(group.points.map(row=>row.value))}));
  const label=view.sampleLabel || (stats.count ? '' : '沒有計入統計的機構預測');
  const summary=label?'<p class="sample-only">'+sampleTag(label)
    +'<span>'+(stats.count?stats.count+' 家，只列原值':'下列為不計入統計的原值')+'</span></p>':'';
  const direction=sort==='low'?1:-1;
  const sorted=sample.slice().sort((a,b)=>direction*(a.value-b.value || displayName(a).localeCompare(displayName(b),'zh-Hant')));
  // The statistics board heads the chart (median, mean, both ends with their firms, N; one board per group); 「單家預測」
  // and other unsummarised views keep their sample line instead.
  const chart=dotChart([...sample,...(references?refRows:[])],view.unit,{sort,stats:summarize?stats:{...stats,median:null,count:0},
    digits,endpoint:view.scope==='endpoint'?view.period:null,others:shownOthers,metric,summary,mentions,groups,
    hollowLabel:view.key==='brent-average'?'不計入（其他口徑、參考值或非預測）':undefined,
    header:stats.count&&summarize?{period:view.period,scope:view.scope,ranges:sample.some(hasRange),label:view.familyLabel,family:view.family}
      :groups.length?{period:view.period,scope:view.scope,label:view.familyLabel,family:view.family}:null});
  const excludedTable=others.length?table(['機構','期間','數值','不計入原因','口徑'],others.map(row=>[
    {text:displayName(row),institution:isReference(row)?'':row.institution},row.rawPeriod||row.period,
    {text:chartObservation(row,row.unit||view.unit,digits),number:true},row.excludedReason||'—',
    {html:escapeHtml([row.rawBasis||row.basis,isReference(row)?classLabels[row.class]:'',row.evidenceStatus].filter(Boolean).join(' · '))}
  ]),'不計入統計的原值',{observation:true}):'';
  const groupTables=groups.map(group=>chartTable(group.rows.slice().sort((a,b)=>direction*(a.value-b.value)),
    group.label+'（另組統計）',{digits})).join('');
  return {html:chart.replace('data-count="0"','data-count="'+stats.count+'"'),
    rows:[...sample,...groups.flatMap(group=>group.rows),...refs,...others],status:viewStatus(view),view,scenarios,
    tableHtml:chartTable(sorted,'目前比較樣本',{digits})+groupTables+(references&&refs.length?referenceTable(refs,'同口徑參考值'):'')+excludedTable,
    referenceRows:refs.length?refs:others.filter(isReference),otherReferences:[]};
}

function renderComparisonView(spec, references, sort) {
  const embedded=embeddedView(spec);
  if (embedded?.points) return renderEmbeddedView(embedded,references,sort,spec.key || undefined);
  const rows=[...chartRows(spec.dataset),...(spec.details || []).flatMap(chartRows)].filter(row=>row.item===spec.item);
  let candidates=(db[spec.dataset] || []).filter(row=>row.item===spec.item);
  if (spec.item==='ECB 存款利率'||spec.item==='Bund 10Y') {
    const item=spec.item==='Bund 10Y'?spec.item:'ECB depo';
    const normalize=row=>({...row,item:spec.item,scope:'endpoint'});
    candidates=candidates.concat((db['rates-eur'] || []).filter(row=>row.item===item).map(normalize));
    rows.push(...chartRows('rates-eur').filter(row=>row.item===item).map(normalize));
  }
  const matches=row=>row.period===spec.period && matchingScope(row,spec.scope);
  const sample=latestPoints(candidates.filter(row=>matches(row)&&row.institution!=='EIA'));
  const refs=referencePoints(rows,matches);
  const plotted=[...sample,...(references?refs:[])];
  const stats=distributionStats(sample.map(row=>row.value));
  const digits=digitRule(spec) ?? metricDigits.get(spec.key);
  const direction=sort==='low'?1:-1;
  const sorted=sample.slice().sort((a,b)=>direction*(a.value-b.value || displayName(a).localeCompare(displayName(b),'zh-Hant')));
  return {...graphResult(dotChart(plotted,spec.unit,{sort,stats,digits,endpoint:spec.scope==='endpoint'?spec.period:null,
    header:stats.count?{period:spec.period,ranges:plotted.some(hasRange)}:null}),rows),
    tableHtml:chartTable(sorted,'目前比較樣本',{digits})+(references&&refs.length?referenceTable(refs,'同口徑參考值'):''),
    referenceRows:refs,otherReferences:referencePoints(rows,row=>!matches(row))};
}

const markMarketAssumptions = rows => rows.map(row=>row.sample===false && /市場與商品價格假設/.test(row.basis)
  ? {...row,class:'market',reference:row.institution+' 市場假設'} : row);
const isConditionalPath = row => !detailOnly(row)&&row.verification!=='mismatch' &&
  Number.isFinite(row.value) && row.source==='B-UBSCIO-YA-2027' && (row.scenario || /基準 Resilience/.test(row.basis));
const fedUpper = row => row.item==='Fed 上限' && matchingScope(row,'endpoint');
const fedTrend = row => fedUpper(row) || isQuarterAverage(row);
const fedQuarterRefs = row => isQuarterAverage(row) || fedUpper(row) ||
  /市場與商品價格假設/.test(row.basis);
const ratesQuarterRefs = row => matchingScope(row,'endpoint') || isQuarterAverage(row);
const endQuarter = '2027Q4';

// audit-14: a quarterly path (or, for the curve, a row of tenors) is one merged-basis trend. Each column's median, mean
// and low–high band come from that period's comparison view (its counted points, one per firm), so the trend, the
// period's dot chart and the build's statistics agree. A menu overlays the paths of the firms the reader picks
// (one by default; several with 「同時比較多家」); their other observations are rings in their colour.
const trendViews = (chart, series) => (report.workbenchViews?.[chart]?.views || []).filter(view => view.series === series)
  .slice().sort((a, b) => a.period.localeCompare(b.period));
const FED_ITEMS = ['Fed 上限', 'Fed（原表口徑）', 'Fed funds'];
const conditionLabel = row => (row.scenario || row.rawBasis || row.basis || '').replace(/^年底[；;]\s*/, '').split(/[；;]/)[0];
// Conditional scenarios of a firm at a view's period (UBS CIO's upside and downside cases): drawn only with that firm's path.
function scenarioPathRows(view, name) {
  if (!view) return [];
  if(!scenarioPool)scenarioPool=allRows().filter(isScenario);
  const items = view.dataset === 'fed' ? FED_ITEMS : view.item === 'ECB 存款利率' ? ['ECB 存款利率', 'ECB depo'] : [view.item];
  return scenarioPool.filter(row => row.institution === name && items.includes(row.item) && row.period === view.period
    && Number.isFinite(row.value) && (view.dataset === 'fed' || !view.unit || row.unit === view.unit || view.dataset === 'fx'));
}
// The firm menu: the paragraph's firms first, then every firm with a counted point; for the Fed, GS and MS also have their
// meeting schedule (fed-events) although they give no quarterly rate.
function firmMenu(names, {mentions = [], chosen = [], extra = [], multi = false, picked = 0, overlay = false, single = ''} = {}) {
  const named = names.filter(name => mentions.some(mention => mentionMatches(mention, {institution: name})));
  const rest = names.filter(name => !named.includes(name)).slice().sort((a, b) => a.localeCompare(b, 'zh-Hant'));
  const option = name => '<option value="'+escapeHtml(name)+'"'+(single === name ? ' selected' : '')+'>'
    +escapeHtml(name)+'</option>';
  const group = (label, list) => list.length ? '<optgroup label="'+escapeHtml(label)+'">'+list.map(option).join('')+'</optgroup>' : '';
  const chips = (multi || chosen.length > 1 ? chosen : []).map((name, index) => '<span class="path-chip"><i aria-hidden="true" style="--series:'
    +mentionPalette[index % mentionPalette.length]+'"></i><span data-i18n-unit>'+escapeHtml(name)+'</span>'
    +'<button type="button" class="path-chip-remove" data-firm="'+escapeHtml(name)+'" aria-label="'+escapeHtml('移除 '+name)
    +'">×</button></span>').join('');
  return '<div class="path-picker"><label class="path-firm-label"><span data-i18n-unit>機構</span> '
    +'<select class="path-firm" aria-label="選擇要單獨顯示的機構"><option value="">'+(multi && chosen.length ? '再加一家機構' : '全部機構（共識區間）')+'</option>'
    +group('段落提到', named)+group('各家機構', rest)+group('只有會議時點', extra)+'</select></label>'
    +'<label class="path-multi"><input type="checkbox"'+(multi ? ' checked' : '')+'> <span data-i18n-unit>同時比較多家</span></label>'
    +(picked ? '<label class="path-multi path-overlay"><input type="checkbox"'+(overlay ? ' checked' : '')+'> <span data-i18n-unit>疊上共識區間</span></label>' : '')
    +(chips ? '<span class="path-chips">'+chips+'</span>' : '')+'</div>';
}
function fedEvents(chosen) {
  const rows = (db['fed-events'] || []).filter(row => chosen.some(name => mentionMatches(name, row)));
  if (!rows.length) return '';
  const firstLateCut = rows.find(row => row.source === 'GS-FED-2027-NOV');
  const move = row => row.value ? (row.value > 0 ? '升 ' : '降 ')+num(Math.abs(row.value))+' bp' : '持平';
  return '<div class="path-events"><p class="path-events-title" data-i18n-unit>會議時點（GS／MS 事件時程）</p>'
    +table(['機構', '會議', '決策', '說明'], rows.map(row => [{text: displayName(row), institution: row.institution},
      row.period, move(row), row === firstLateCut ? '首次降息，2027 年最後一次會議' : row.basis]), '會議時點') + '</div>';
}
function renderTrend(views, labels, {unit, digits, references = true, mentions = [], firms = [], metric = '', curve = false,
  slopeSummary = '', events = false, multi = false} = {}) {
  const stats = views.map(view => distributionStats((view?.points || []).map(row => row.value)));
  const names = unique(views.flatMap(view => (view?.points || []).map(row => row.institution)));
  const eventNames = events ? unique((db['fed-events'] || []).map(row => row.institution)).filter(name => !names.includes(name)) : [];
  // The firm chosen in the institution view joins the reader's choice.
  const chosen = unique([...firms.filter(name => names.includes(name) || eventNames.includes(name)),
    ...names.filter(matchesInstitution)]);
  const colorOf = new Map(chosen.map((name, index) => [name, mentionPalette[index % mentionPalette.length]]));
  const suffixUnit = fxPrecision.has(unit) ? '' : unit;
  // Solo display: a firm picked in this chart's menu is drawn alone (no band, mean, median or other firms' rings),
  // unless the reader asks for the consensus underneath (「疊上共識區間」).
  const picked = firms.filter(name => names.includes(name));
  const overlayConsensus = Boolean(window.outlookUx?.overlay);
  const solo = picked.length > 0 && !overlayConsensus;
  const allFirms = names.map(name => ({name, institution: name,
    observations: views.map(view => view?.points.find(row => row.institution === name))}));
  const describe = describePeriod(labels, stats, unit, allFirms, false, digits);
  const composite = [
    {name: '平均', values: stats.map(stat => stat.mean), color: meanColor, showMarks: false, dashed: true},
    {name: '中位數', values: stats.map(stat => stat.median), color: medianColor, dashed: false, describe: i => describe(i)?.summary}
  ];
  // A chosen firm's tooltip: its observation against the column's sample (and, on the curve, its own slopes).
  const firmTip = (line, i) => {
    const row = line.observations[i], stat = stats[i];
    if (!row) return null;
    const where = (row.rawPeriod || row.period)+(curve ? ' '+labels[i] : '');
    // A difference names the quote currency of an FX pair (USD/TWD: 元), as the workbench's paths did.
    const differenceUnit = views.find(Boolean)?.dataset === 'fx' ? views.find(Boolean).item : unit;
    const summary = [line.name, where, chartObservation(row, unit, digits), pathDifference(row.value, stat.median, differenceUnit, digits)].join(' · ');
    const sample = stat.count ? '中位數 '+chartValue(stat.median, unit, suffixUnit, digits)+' · 區間 '+chartNumber(stat.min, unit, digits)
      +'–'+chartValue(stat.max, unit, suffixUnit, digits)+' · '+stat.count+' 家' : '';
    const slopes = curve ? pairedCurves(line.observations).map(point => curvePairText(point)).join(' · ') : '';
    // The tooltip shows the firm and its quarter's sample; the detail adds its slopes (curve) and source basis.
    return {label: summary, summary: [summary, sample, slopes].filter(Boolean).join('\n'),
      details: [summary, sample, slopes, observationTip(row, unit, (point, label) => chartObservation(point, label, digits))]
        .filter(Boolean).join('\n')};
  };
  const firmSeries = chosen.filter(name => names.includes(name)).map(name => {
    const observations = views.map(view => view?.points.find(row => row.institution === name));
    const line = {name, institution: name, observations, values: observations.map(row => row?.value ?? null), color: colorOf.get(name),
      // A firm whose path is all quarter averages (S&P Ratings) is dashed, as before audit-14.
      dashed: observations.filter(Boolean).every(isQuarterAverage)};
    return {...line, tip: i => firmTip(line, i), describe: i => firmTip(line, i)?.label};
  });
  const conditionRows = chosen.flatMap(name => views.flatMap(view => scenarioPathRows(view, name)));
  const conditionSeries = [...outlookCompat.group(conditionRows, row => row.institution+'｜'+conditionLabel(row))].map(([name, rows]) => {
    const observations = views.map(view => rows.find(row => row.period === view?.period));
    return {name, observations, values: observations.map(row => row?.value ?? null), conditional: true, dashed: true, color: '#865275'};
  });
  // Rings: every not-counted observation of each column (references only when shown), the chosen firms' in their colour.
  const others = [], seen = new Set();
  views.forEach((view, index) => {
    for (const row of [...(view?.others || []), ...(references ? view?.references || [] : [])]) {
      const key = observationKey(row);
      if (seen.has(key) || isScenario(row) || (!references && isReference(row))) continue;
      seen.add(key);
      others.push({index, row: {...row, rawPeriod: row.rawPeriod || row.period,
        excludedReason: row.excludedReason || (isReference(row) ? classLabels[row.class] : '')},
        color: isReference(row) ? referenceColors[row.class] : colorOf.get(row.institution), named: colorOf.has(row.institution)});
    }
  });
  const positionsByTenor = curve ? labels.map(value => Math.sqrt(parseInt(value, 10))) : undefined;
  const sampleCounts = labels.some(value => /^\d{4}Q[1-4]$/.test(value)) ? stats.map(stat => stat.count) : undefined;
  const shown = solo ? others.filter(other => other.named) : others;
  const legend = '<div class="plot-legend"><div class="distribution-key">'+(solo ? [] : summaryLegend).map(([style, text]) =>
      '<span><i class="key-'+style+'" aria-hidden="true"></i>'+text+'</span>').join('')
    +(solo && firmSeries.length === 1 ? [] : firmSeries).map(line => '<span><i class="swatch" style="--series:'+line.color+'" aria-hidden="true"></i><span data-i18n-unit>'
      +escapeHtml(line.name)+'</span></span>').join('')
    +(conditionSeries.length ? '<span><i class="key-condition" aria-hidden="true"></i>條件情境（不計入）</span>' : '')+'</div>'
    +referenceLegend(shown.map(other => other.row))+'</div>';
  const chart = lineChart(labels, [...(solo ? [] : composite), ...firmSeries, ...conditionSeries], unit,
    {distribution: stats, describePeriod: describe, positionsByTenor, sampleCounts, legend, digits, others: shown, metric, solo});
  // The board shows the last period with a sample (the 10-year tenor on the curve); the table lists every period.
  const focus = curve && labels.includes('10Y') && stats[labels.indexOf('10Y')].count ? labels.indexOf('10Y')
    : outlookCompat.lastIndex(stats,stat => stat.count > 0);
  const differenceUnitAll = views.find(Boolean)?.dataset === 'fx' ? views.find(Boolean).item : unit;
  // A firm shown alone with only one or two points: its small table says it all, so no plot is drawn for it.
  const sparseSolo = solo && !conditionSeries.length && firmSeries.length > 0
    && firmSeries.every(line => line.values.filter(Number.isFinite).length <= 2);
  // What the reading layer needs of this trend: each column's sample and the chosen firms' values, with the page's formats.
  const trendInfo = {metric, labels, unit, curve, solo, multi, picked, overlay: overlayConsensus, focus, sparse: sparseSolo,
    stats: stats.map(stat => ({count: stat.count, median: stat.median, mean: stat.mean, min: stat.min, max: stat.max})),
    points: views.map(view => (view?.points || []).map(row => ({institution: row.institution, value: row.value, period:row.period, source:row.source, scope:row.scope}))),
    firms: firmSeries.map(line => ({name: line.name, color: line.color, values: line.values})),
    value: value => chartValue(value, unit, suffixUnit, digits), number: value => chartNumber(value, unit, digits),
    difference: (value, i, en) => pathDifference(value, stats[i].median, differenceUnitAll, digits, en)};
  // A picked firm keeps its own small table above the chart, with or without the consensus underneath.
  const board = picked.length && window.outlookUx?.soloBoard ? window.outlookUx.soloBoard(trendInfo) : focus < 0 ? '' : statBoard(stats[focus], {period: views[focus].period, label: curve ? labels[focus] : '季度趨勢',
    unit, suffix: suffixUnit, digits, ranked: views[focus].points,
    methodology: curve ? '各期限按可用樣本彙整。' : '各季樣本不同，每季每家一筆。',
    title: curve ? views[focus].period : ''});
  // The menu shows the reader's own single pick (`single`), so the menu and the drawing always agree.
  const menu = firmMenu(names, {mentions, chosen, extra: eventNames, multi, picked: picked.length, overlay: overlayConsensus,
    single: !multi && firms.length === 1 ? firms[0] : ''});
  const sparseNote = trendInfo.sparse ? window.outlookUx?.sparseNote?.(trendInfo) || '' : '';
  const html = menu+board+(sparseNote || chart)+(events ? fedEvents(chosen) : '')+slopeSummary;
  // The table view's quarter column: the quarter a row is counted in, with the source's own period where it differs.
  const leadColumn = {header: curve ? '期限' : '季度', period: !curve, value: row => curve || !row.rawPeriod
    || row.rawPeriod === row.trendColumn ? row.trendColumn : row.trendColumn+'（原表 '+row.rawPeriod+'）'};
  const values = table(['期間／期限', '最低', '最高', '平均', '中位數', '機構數'], stats.map((stat, i) =>
    [labels[i], ...[stat.min, stat.max, stat.mean, stat.median].map(value => ({text: value == null ? '—'
      : chartValue(value, unit, suffixUnit, digits), number: true})), stat.count]),
    '機構分布與樣本家數', {rowAttrs: i => statAttributes(stats[i], labels[i])});
  const points = views.flatMap(view => view?.points || []);
  // Each counted row names the quarter (the tenor on the curve) whose sample it joins: a nearby month can serve two quarters.
  const pointRows = views.flatMap((view, i) => (view?.points || []).map(row => ({...row, rawPeriod: row.rawPeriod || row.period,
    trendColumn: labels[i]})));
  const byPeriod = new Map(views.filter(Boolean).map(view => [view.period, view]));
  // References: the same-basis ones and every official, survey or market value of a column (listed even while hidden,
  // so the 「顯示參考值」 option stays available).
  const allRefs = [...new Map([...views.flatMap(view => [...(view?.references || []), ...(view?.others || []).filter(isReference)])]
    .filter(row => !isScenario(row)).map(row => [observationKey(row), row])).values()];
  const refs = references ? allRefs : [];
  return {html, rows: [...points, ...others.map(other => other.row)],
    // The table view follows the picked firm: its small table and its own rows first. Shown alone, the other firms' tables are left out.
    tableHtml: (picked.length ? board+chartTable(pointRows.filter(row => picked.includes(row.institution)), '所選機構計入的預測', {digits, lead: leadColumn}) : '')
      +(solo ? '' : values+chartTable(pointRows, '各期計入的機構預測', {digits, lead: leadColumn})+(refs.length ? referenceTable(refs, '同口徑參考值') : '')),
    status: row => observationStatus(row, byPeriod.get(row.period)) || observationStatus(row), otherReferences: [],
    referenceRows: allRefs, scenarios: conditionRows, firms: names, trend: trendInfo, menu};
}
// 「季度趨勢」 of a quarterly series (the workbench's path choice, an @chart's path button, the lead charts).
function renderSeriesPath(id, series, references, mentions = [], firms = [], {events = false, multi = false} = {}) {
  const views = trendViews(id, series);
  if (!views.length) throw new Error('Unknown series '+series);
  // An FX trend is labelled with its pair and formatted at the pair's precision, as the lead chart always was.
  const unit = views[0].dataset === 'fx' ? views[0].item : views[0].unit;
  return renderTrend(views, views.map(view => view.period), {unit, digits: digitRule(views[views.length-1]), references,
    mentions, firms, metric: 'path:'+series, events, multi});
}
// The UST curve at one quarter: each tenor's comparison view at that quarter.
function renderCurve(quarter, references, firms = [], {multi = false} = {}) {
  const views = tenor.map(t => workbenchSpecs.find(view => view.series === 'ust-'+t.toLowerCase()+'-path' && view.period === quarter));
  const pairs = curvePairs.map(([name]) => {
    const series = trendViews('slopePaths', name+'-path');
    const view = series.find(view => view.period === quarter);
    const {median,count} = distributionStats((view?.points || []).map(row => row.value));
    return curvePairText({name,value:median},count,digitRule(series[series.length-1]));
  });
  const slopeSummary = '<p class="plot-note curve-pairs">斜率中位數 · '+pairs.join(' · ')
    +note('與 UST 曲線斜率圖採相同樣本，含同源殖利率差及機構直接公布的斜率。')+'</p>';
  return renderTrend(views, tenor, {unit: '%', digits: metricDigits.get('ust-10y'), references, firms, metric: 'curve|'+quarter,
    curve: true, slopeSummary, multi});
}
const fxSeries = pair => {
  const key = pair.toLowerCase().replace('/', '-');
  const view = workbenchSpecs.find(spec => spec.series === key+'-path' || spec.series === key);
  return view ? {chart: view.chart, series: view.series} : null;
};

// R5: one comparison mounted in any container (a report paragraph, a theme window, the appendix). `key` is a view
// key, an overview metric key or 'path:<series>'. The same renderer as the workbench draws it: counted points,
// hollow marks with their reasons, the count legend and per-point markers. Returns {update(options), result}.
// `mentions` are the forecasters the surrounding paragraph names (an @chart in the report); the chart marks
// them and lists the named forecasters this view has no number for.
function mountComparison(container, key, {compact = false, references = true, sort = 'high', title = !compact, mentions = [],
  deferLayout = false} = {}) {
  // A view object (a period choice of the inline charts, which may have no key) is drawn as given.
  const given=typeof key==='object'?key:null;
  if (given) key=given.key||given.chart+'|'+given.selection;
  const series=!given&&key.startsWith('path:')?key.slice(5):'';
  const view=given||(series?workbenchSpecs.find(spec=>spec.series===series):specByKey.get(key) || viewForMetric(key));
  if (!view) throw new Error('Unknown comparison view '+key);
  let options={references,sort};
  // A trend's firm menu (renderTrend) keeps its choice on this container; the listeners are bound once per container.
  let firms=[], multi=false, overlay=false;
  container._pathState={get:()=>({firms,multi,overlay}),set:next=>{({firms,multi,overlay}={firms,multi,overlay,...next});update();}};
  if (!container.dataset.pathWired) {
    container.dataset.pathWired='true';
    wirePathMenu(container,{get:()=>container._pathState.get(),set:next=>container._pathState.set(next)});
  }
  function update(next = {}, deferred = false) {
    options={...options,...next};
    if (!firms.length) overlay=false;
    let result;
    if (window.outlookUx) window.outlookUx.overlay=overlay;
    try {
      result=series?renderSeriesPath(view.chart,series,options.references,mentions,firms,{multi})
        :renderEmbeddedView(view,options.references,options.sort,key,mentions);
    } finally { if (window.outlookUx) window.outlookUx.overlay=false; }
    const label=series?(view.seriesLabel||view.item)+'（季度趨勢）':view.label;
    if (container.contains(activeTooltipMark)) hideChartTooltip();
    container.classList.add('comparison-mount','chart');
    container.classList.toggle('is-compact',compact);
    container.dataset.metric=key;
    releaseDotStrips(container);
    container.innerHTML=(title?'<h4 class="comparison-title">'+escapeHtml(label)+'</h4>':'')+result.html;
    applyInstitutionMarks(container);
    observePlotText(container);
    restoreDotState(container,deferred);
    return result;
  }
  return {update,result:update({},deferLayout),view};
}
window.mountComparison = mountComparison;

// `unchecked`: teams the reader cleared in the chart's filter; their hollow marks are hidden with their paths (and a
// chart with every team cleared draws no hollow marks either).
function renderChart(id, selection, active, showInstitutions, {pointsOnly = false, references = true, sort = 'high',
  unchecked = new Set(), firms = [], multi = false} = {}) {
  if (report.workbenchViews?.[id]&&selection?.startsWith('path:'))
    return renderSeriesPath(id,selection.slice(5),references,[],firms,{multi});
  const spec=report.workbenchViews?.[id]?.views.find(view=>view.selection===selection);
  if (spec) return renderComparisonView(spec,references,sort);
  switch(id) {
    case 'gdp': {
      let rows=db.gdp;
      const geos=['全球','美國','歐元區','英國','中國','日本'];
      if (selection==='台灣 GDP 比較') {
        return renderComparisonView({dataset:'gdp-tw',item:'台灣',period:'2027',scope:'annual-average',
          unit:'%',key:'tw-gdp'},references,sort);
      }
      if (selection==='僅亞太同一來源') {
        rows=db['gdp-apac'];
        return graphResult(table(['國家／地區','2026','2027','口徑'],unique(rows.map(r=>r.item)).map(geo=>{
          const values=rows.filter(r=>r.item===geo);
          const cells=['2026','2027'].map(period=>{
            const row=values.find(point=>point.period===period);
            return row ? {text:row.value,html:chartNumber(row.value,'%'),tip:observationTip(row),institution:row.institution} : null;
          });
          return [geo,...cells,{html:note(values[0]?.basis)}];
        }),'亞太 GDP', {heat:true}),rows);
      }
      // 2026-12-03: 年平均 shares the Python sample rule (曆年平均 plus 年度統計方式未明).
      const scope=selection==='僅年平均'?'annual-forecast':selection==='僅 Q4/Q4'?'q4-q4':null;
      const digits=metricDigits.get('us-gdp');
      const all=[...chartRows('gdp'),...chartRows('gdp-detail')];
      const aligned=rows.filter(row=>row.period==='2027'&&(!scope||matchingScope(row,scope)));
      // 年平均 reads the build's sample for each economy (one forecast per firm, range midpoints included), so the
      // heat map, the dashboard and the chapter statistics count the same firms.
      const annualViews=new Map();
      for (const group of Object.values(report.workbenchViews||{})) for (const view of group.views||[])
        if (view.dataset==='gdp'&&view.period==='2027'&&view.family==='annual'&&geos.includes(view.item)&&!annualViews.has(view.item))
          annualViews.set(view.item,view);
      const forecasts=scope==='annual-forecast'&&annualViews.size
        ? [...annualViews.values()].flatMap(view=>(view.points||[]).map(row=>({...row,item:view.item})))
        : latestPoints(aligned,row=>row.item);
      const items=unique(forecasts.map(r=>r.institution)).map(name=>{
        const own=forecasts.filter(r=>r.institution===name);
        return [{text:name,institution:name},...geos.map(geo=>{
          const point=own.find(row=>row.item===geo);
          if (!point) return null;
          const dot={text:point.value,html:chartNumber(point.value,'%',digits),tip:observationTip(point),institution:point.institution};
          if (!scope&&!matchingScope(point,'annual-average')) {
            dot.html+=note('原表採其他口徑或未確認年度統計方式。');
          }
          return dot;
        })];
      });
      const matches=row=>geos.includes(row.item)&&row.period==='2027'&&scope&&matchingScope(row,scope);
      const refs=referencePoints(all,matches);
      const referenceHtml=references&&refs.length?referenceTable(refs,'同口徑參考值'):'';
      const average=scope==='annual-forecast'
        ? statsLine(institutionDistribution(forecasts.filter(row=>row.item==='美國')),'2027','%',{item:'美國實質 GDP',digits})
        : '';
      const heat=table(['機構',...geos],items,'GDP 成長率 %',{heat:true});
      return {...graphResult(average+heat+referenceHtml,all),tableHtml:chartTable(forecasts,'目前比較樣本',{digits})+referenceHtml,
        referenceRows:refs,otherReferences:referencePoints(all,row=>!matches(row))};
    }
    case 'fed':
      // audit-14: one merged-basis quarterly trend (quarter ends, averages, unstated timing, nearby months and the Fed's
      // other range ends moved to the upper bound); GS and MS meeting schedules show when the menu picks them.
      return renderSeriesPath('fedPaths','fed-path',references,[],firms,{events:true,multi});
    case 'curve':
      return renderCurve(selection,references,firms,{multi});
    case 'rates':
      // S&P's quarterly averages join each quarter's sample (audit-14); the tenor picks the series.
      return renderSeriesPath('treasuryPaths','ust-'+selection.toLowerCase()+'-path',references,[],firms,{multi});
    case 'slope':
      return renderSeriesPath('slopePaths',selection+'-path',references,[],firms,{multi});
    case 'ratesEnd':
      return renderComparisonView({dataset:'rates-end',details:['rates','rates-average','rates-detail'],
        item:selection,scope:'endpoint',period:endQuarter,unit:'%',key:'ust-'+selection.toLowerCase()},references,sort);
    case 'credit': {
      if (selection==='PIMCO 評級與再融資') {
        const rows=db['credit-rating'];
        return graphResult(table(['評級','指標','數值','證據性質'],rows.map(r=>[r.group,r.item,
          {text:chartObservation(r),number:true},r.kind]),'PIMCO 評級與再融資'),rows);
      }
      const rows=chartRows('credit').filter(r=>r.item===selection);
      const points=rows.filter(r=>!isQuarterAverage(r)).map(r=>({...r,
        label:r.institution+' '+(r.rawPeriod||r.period),...(r.kind==='壓力情境'?{color:'#9b3853',colorLabel:'壓力情境'}:{})
      }));
      return graphResult(dotChart(points,'bp',{endpoint:endQuarter,digits:metricDigits.get(selection.toLowerCase().replace(/^eur /,'eu ').replace(' ','-')+'-spread')}),rows);
    }
    case 'defaults': {
      if (selection==='美國 HY 違約率（按母體）') {
        const rows=[...chartRows('hy-default-comparison'),...chartRows('hy-default-path').filter(r=>r.item==='美國 HY'),
          ...chartRows('sp-sg-default').filter(r=>r.item==='美國'&&r.period==='2027/09')];
        return graphResult(chartTable(rows,selection),rows);
      }
      if (selection==='S&P 公開 SG（美歐）') {
        const rows=chartRows('sp-sg-default');
        const periods=['2026/09','2027/09'];
        const summary=table(['市場','2026/09 實績','2027/09 基準'],['美國','歐洲'].map(name=>[
          name,...periods.map(period=>{
            const row=latestPoints(rows.filter(r=>r.item===name&&r.period===period))[0];
            return row ? {text:chartObservation(row),number:true} : '—';
          })
        ]),'S&P 公開投機級違約率');
        return {...graphResult(summary+noteLine('美國 2027/09 3.75% 有官方原址及公開轉引。美國 Credit Estimates 4.75% 屬另一樣本。'),rows),
          tableHtml:summary};
      }
      const rows=db.defaults.filter(r=>active.has(r.item));
      const extra=Object.fromEntries(Object.entries(riskColors).map(([name,color])=>[name,{color,dashed:name!=='Global SG baseline'}]));
      const result=lineResult(rows,['2026/10','2026Q4','2027/10'],'item','period','%',extra,true);
      result.rows=[...chartRows('defaults').filter(r=>active.has(r.item))];
      return result;
    }
    case 'capex': {
      if (selection==='固定五家 Capex' && db['ai-sent-capex']?.length) {
        const rows=db['ai-sent-capex'];
        const groups=Object.entries(outlookCompat.byKey(rows,row=>row.group));
        const readings=groups.map(([group,values])=>'<h4>'+escapeHtml(group)+' · '+values.length+' 筆</h4>'+
          table(['讀值來源','2027 Capex（兆美元）','發布日／資料日','公司組成','證據與租賃定義'],values.map(row=>[
            {html:link(getSource(row.source)?.url,displayName(row))},
            {text:originalNumber(row.value/1000),number:true},
            '發布 '+(row.sourceDate||'待核')+'／資料 '+(row.estimateDate||'未列'),row.composition.join('、'),
            [row.evidenceStatus,row.leaseBasis].filter(Boolean).join(' · ')
          ]),group));
        const points=groups.map(([group,values])=>'<h4>'+escapeHtml(group)+' · '+values.length+' 筆</h4>'+
          dotChart(values.map(row=>({...row,value:row.value/1000,unit:'兆美元'})),'兆美元',{pointGroup:group}));
        const details='<details><summary>各筆來源與口徑</summary>'+readings.join('')+'</details>';
        return {...graphResult(points.join('')+details,rows),tableHtml:readings.join('')};
      }
      const rows=db.capex.filter(row=>row.group===selection&&(selection!=='外部市場共識'||!db['ai-sent-capex']?.length||!/五家/.test(row.item)));
      const hasSurveyReading=rows.some(row=>row.source==='SP08');
      return graphResult(dotChart(rows,'兆美元')+(hasSurveyReading
        ?noteLine('S&P Ratings 原讀值 1.46 兆美元，與公開稿約 1.5 兆美元相容。逐公司原表待核。'):''),rows);
    }
    case 'aiPath': {
      const isRatio=selection==='原報告發債／Capex';
      const rows=db['ai-path'].filter(r=>isRatio?r.item==='發債／Capex':r.item!=='發債／Capex');
      const unit=isRatio?'%':'十億美元';
      if (isRatio) return lineResult(rows,['2025','2026','2027','2028','2029','2030'],'item','period',unit,{'發債／Capex':{dashed:true}});
      const years=['2025A','2026E／YTD','2027E','2028E','2029E','2030E'];
      const capex=rows.filter(r=>r.item==='Capex');
      const debt=rows.filter(r=>r.item!=='Capex');
      const chart=lineChart(years,[
        {name:'Capex',observations:capex,color:'#087358'},
        {name:'發債 2025A',observations:[debt[0]],color:'#385fa4'},
        {name:'發債 2026 YTD',observations:[null,debt[1]],color:'#9d4f06'},
        {name:'發債預測',observations:[null,null,...debt.slice(2)],color:'#385fa4',dashed:true}
      ].map(line=>({...line,institution:rows[0].institution,values:line.observations.map(row=>row?.value??null)})),unit);
      return graphResult(chart+'<p class="plot-note"><i class="swatch" style="--series:#087358"></i> Capex　 <i class="swatch" style="--series:#385fa4"></i> 直接 IG gross　 <i class="swatch" style="--series:#9d4f06"></i> 2026 YTD</p>',rows);
    }
    case 'issuance': {
      if (selection==='2026 官方監測') {
        const rows=db['ai-official'];
        return graphResult(chartTable(rows,'Fed 與 BoE 官方監測'),rows);
      }
      if (selection==='幣別與廣義融資') {
        const rows=db['ai-sent-channels'].filter(r=>['ING','BofA','JPM（Research）'].includes(r.institution));
        return graphResult(chartTable(rows,'幣別、發行人與融資渠道'),rows);
      }
      if (selection==='美國 IG／HY 發行（按口徑）') {
        const rows=chartRows('issuance').filter(r=>r.item.startsWith('US IG')||r.item.startsWith('US HY')||
          ['ig_issuance_us','hy_issuance_us'].includes(r.metric));
        return graphResult(chartTable(rows,selection),rows);
      }
      const rows=chartRows('issuance').filter(r=>selection==='US IG gross'?r.item==='US IG gross':
        selection==='未明 gross/net'?r.item.startsWith('US IG，'):!r.item.startsWith('US IG')&&!r.metric)
        .map(r=>({...r,label:r.institution+(selection.startsWith('AI')?' '+r.item:'')}));
      if (selection==='US IG gross') return renderComparisonView({
        dataset:'issuance',item:selection,scope:'annual-total',period:'2027',unit:'十億美元',key:'us-ig'},references,sort);
      const plot=plotDots(rows,'十億美元');
      if (selection.startsWith('AI')) {
        const evidence=chartRows('ai-issuance-detail');
        if (evidence.length) plot.html+=chartTable(evidence,'AI 發行與融資口徑');
        plot.rows.push(...evidence);
      }
      return plot;
    }
    case 'capital': {
      // F-27: the four financing items come from the LTCMA; the five-year debt total is the BoE's citation of JPM.
      const debt=db['ai-debt'];
      const quoted=debt.find(r=>r.source==='BOE-SEP');
      const financing=chartNumber(debt.filter(r=>r!==quoted&&r.value!=null).reduce((n,r)=>n+r.value,0),'兆美元');
      if (selection.startsWith('LTCMA')) {
        const rows=db['ai-capital'];
        const total=rows.find(r=>r.item==='合計');
        return graphResult(capitalChart(rows,'兆美元',{totalLabel:'LTCMA 資金合計'})
          +noteLine('JPM LTCMA 至 2030 年的資金合計 '+chartNumber(total?.value,'兆美元')+' 兆美元，其中四項融資按顯示值合計 '
            +financing+' 兆。'),rows);
      }
      return graphResult(capitalChart(debt,'兆美元',{totalLabel:'BoE 引述 JPM 總額',sumLabel:'LTCMA 四項融資合計'})
        +noteLine('JPM LTCMA 四項融資按顯示值合計 '+financing+' 兆。BoE 另引 JPM 估五年發債支應約 '
          +chartNumber(quoted?.value,'兆美元')+' 兆。'),debt);
    }
    case 'fiscal': {
      if (selection.startsWith('G4 ') || selection==='歐洲市場淨供給') return sovereignSupply(selection);
      if (selection==='ECB 公共部門到期') {
        const rows=db['ecb-public-redemptions'].map(r=>({...r,month:Number(r.period.slice(5))+'月'}));
        return lineResult(rows,unique(rows.map(r=>r.month)),
          'item','month','十億歐元',{
          'PSPP 到期':{color:'#145e53'},'PEPP 公共部門到期':{color:'#865275',dashed:true}
        });
      }
      if (selection==='EIA Brent 季度路徑') {
        const rows=db['energy-path'].filter(r=>r.institution==='EIA'&&quarters.includes(r.period));
        return lineResult(rows,quarters,'institution','period','美元／桶');
      }
      if (selection==='DB 財政餘額') return lineResult(db.fiscal.filter(r=>active.has(r.item)),['2026','2027','2028'],'item','period','%');
      const group=selection==='英債回購'?selection:selection.endsWith('TGA')?'借款與 TGA':'長券標售';
      const rows=db['treasury-supply'].filter(r=>r.group===group);
      return graphResult(chartTable(rows,group),rows);
    }
    case 'sovereign':
      return plotDots(db.sovereign.filter(r=>r.period===selection).map(r=>({...r,label:r.item})),'bp');
    case 'fx': {
      const path=fxSeries(selection);
      if (path) {
        // The raw-value list keeps every observation of the pair (a 2028Q4 point beyond the trend included).
        const result=renderSeriesPath(path.chart,path.series,references,[],firms,{multi});
        const raw=[...chartRows('fx'),...chartRows('fx-detail')].filter(row=>row.item===selection);
        return {...result,rows:[...new Map([...raw,...result.rows].map(row=>[observationKey(row),row])).values()]};
      }
      const pair=fxRows(selection,pointsOnly);
      const distribution=isFxDistribution(pair);
      // 2026-12-03: the FX chart has no firm filter any more (trend pairs use the firm menu), so a pair without a
      // trend series draws every firm unless a caller passes its own selection.
      const shown=name=>!active.size||active.has(name);
      const rows=pair.filter(row=>isReference(row)||shown(row.institution));
      const evidence=chartRows('fx-detail').filter(r=>r.item===selection&&(!pointsOnly||isFxPoint(r))&&
        (isReference(r)||shown(r.institution)));
      // A lone 2028Q4 point is shown with the institution paths, not as a one-firm distribution.
      const span=quarters.concat((showInstitutions||!distribution)&&rows.some(row=>row.period==='2028Q4')?['2028Q4']:[]);
      if (!distribution) {
        const sample=latestPoints(rows.filter(row=>span.includes(row.period)),row=>row.period);
        const result=lineResult(sample,span,'institution','period',selection,{OCBC:{dashed:true}});
        return {...result,rows:[...rows,...evidence],tableHtml:chartTable(sample,'目前比較樣本')};
      }
      const series=selection.toLowerCase().replace('/','-')+'-path';
      const result=comparisonResult([...rows,...evidence.filter(isReference)],span,'period',selection,
        showInstitutions,{dashed:['OCBC'],references,referenceFilter:row=>isFxPoint(row)||!pointsOnly&&isQuarterAverage(row),
          digits:metricDigits.get(selection.toLowerCase().replace('/','-')),summaryPeriod:endQuarter,metric:'fx|'+selection,
          otherViews:seriesViews(series,span),visible:row=>active.size>0&&!unchecked.has(row.institution)});
      result.rows=[...chartRows('fx').filter(row=>row.item===selection),...chartRows('fx-detail').filter(row=>row.item===selection),
        ...(result.otherRows || [])];
      return result;
    }
    case 'scenarios': {
      if (selection==='各家情境機率') {
        const scenarios=chartRows('scenario-prob').filter(row=>!detailOnly(row));
        const yieldRanges=chartRows('ust-scenario-prob').filter(row=>!detailOnly(row));
        const macro=scenarios.filter(row=>['AMUNDI-2027-OUTLOOK','FIDINT-2027-OUTLOOK','PGIM-2027-GMO'].includes(row.source));
        const additional=scenarios.filter(row=>!macro.includes(row));
        const bySource = rows => {
          const versions=Object.values(outlookCompat.byKey(rows,row=>row.source));
          return versions.map(group=>'<h5>'+link(getSource(group[0].source)?.url,group[0].institution)+'</h5>'+
            chartTable(group,'情境機率')).join('');
        };
        const html='<h4>宏觀情境</h4>'+bySource(macro)+'<h4>美債 10Y 殖利率區間</h4>'+bySource(yieldRanges)+
          '<details><summary>其他來源的情境與機率</summary>'+bySource(additional)+'</details>';
        return {...graphResult(html,[...scenarios,...yieldRanges]),tableHtml:html};
      }
      const annual=selection==='S&P 年均';
      const rows=db[annual?'sp-scenario':'ubs-scenario'];
      const cases=unique(rows.map(r=>r.group));
      const variables=unique(rows.map(r=>r.item)).map(item=>{
        const own=rows.filter(r=>r.item===item);
        return [item+'（'+own[0].unit+'）',...cases.map(c=>({text:chartNumber(own.find(r=>r.group===c)?.value,own[0].unit),number:true}))];
      });
      return {...graphResult(scenarioProfiles(rows,annual),rows),
        reading:annual?'S&P 為曆年平均。':undefined,
        tableHtml:table(['變數（單位）',...cases],variables,'條件情境比較')};
    }
    case 'cma': {
      if (selection==='各家長期報酬原表') {
        const rows=chartRows('cma-expansion');
        return graphResult(chartTable(rows,selection),rows);
      }
      if (selection==='跨幣別固定收益') {
        const rows=db.cma;
        const currencies=['USD','GBP','EUR','JPY'];
        return graphResult(table(['資產',...currencies],unique(rows.map(r=>r.item)).map(item=>
          [item,...currencies.map(c=>rows.find(r=>r.group===c&&r.item===item)?.value)]),'跨幣別 CMA %'),rows);
      }
      const currency=selection.slice(0,3);
      const assets=report.jpmMatrices[currency].rows.filter(r=>r.category==='固定收益與通膨');
      const examples=new Set(assets.map(r=>r.asset));
      const rows=db['cma-matrix'].filter(r=>r.group===currency&&examples.has(r.item));
      return graphResult(table(['矩陣資產','複利 %','算術 %','波動率 %'],assets.map(r=>
        [r.asset,r.compound,r.arithmetic,r.volatility]),'JPM 幣別矩陣 %')+
        '<p class="plot-note"><a href="#jpm-matrix" data-open-matrix="'+currency+'">開啟全資產與相關矩陣 ↓</a></p>',rows);
    }
    case 'private': {
      if (selection!=='BlackRock 毛收益') {
        const dataset=selection==='Fed 私募信用存量'?'fed-private':'fed-insurance';
        return {...graphResult(chartTable(db[dataset],selection),db[dataset]),reading:db[dataset][0]?.basis};
      }
      const rows=db.private.map((r,i)=>({...r,item:['SOFR','年化 OID','Spread','合計'][i]}));
      return graphResult(capitalChart(rows,'%'),rows);
    }
    case 'cre':
      return plotDots(db.cre.map(r=>({...r,label:r.item})),'%');
    default:
      throw new Error('Unknown chart '+id);
  }
}

function segments(label, choices, initial, className) {
  return '<div role="radiogroup" aria-label="'+escapeHtml(label)+'" class="segments '+className+'">'+
    choices.map(([value,text,short])=>'<button type="button" role="radio" data-value="'+escapeHtml(value)
      +'" aria-checked="'+(value===initial)+'" tabindex="'+(value===initial?0:-1)+'"'
      +(short?' aria-label="'+escapeHtml(text)+'" title="'+escapeHtml(text)+'"':'')+'>'+escapeHtml(short||text)+'</button>').join('')+'</div>';
}

function wireSegments(group, selectValue) {
  const buttons=$$('button',group);
  function set(value) {
    buttons.forEach(button=>{
      const active=button.dataset.value===value;
      button.setAttribute('aria-checked',String(active));
      button.tabIndex=active?0:-1;
    });
  }
  group.addEventListener('click',event=>{
    const button=event.target.closest('button');
    if (button) selectValue(button.dataset.value);
  });
  group.addEventListener('keydown',event=>{
    if (!['ArrowLeft','ArrowUp','ArrowRight','ArrowDown','Home','End'].includes(event.key)) return;
    event.preventDefault();
    const available=buttons.filter(button=>!button.hidden);
    const index=available.indexOf(document.activeElement);
    const direction=['ArrowLeft','ArrowUp'].includes(event.key)?-1:1;
    const next=event.key==='Home'?available[0]:event.key==='End'?available[available.length-1]:
      available[(index+direction+available.length)%available.length];
    next.click();
    next.focus();
  });
  return set;
}

function mountChartHeading(root) {
  const cfg=chartConfig(root.dataset.chart);
  const reading=$('.lead-reading',root.closest('.lead-exhibit')||root);
  if (reading) chartOriginalReading.set(root,reading.innerHTML);
  root.classList.add('panel');
  root.innerHTML='<div class="panel-head"><h3>'+escapeHtml(cfg.title)+'</h3>'+note(cfg.desc)
    +'<small>'+escapeHtml(cfg.unit)+'</small></div>';
}

function mountChart(root, params, deferLayout=false) {
  const id=root.dataset.chart;
  const cfg=chartConfig(id);
  const initial=cfg.initial||cfg.select?.[0];
  let selection=initial;
  let mode='stats', previousGraph='stats';
  let pointsOnly=false;
  let references=true;
  let sort='high';
  // audit-14: the firms overlaid on a trend chart (the menu in the chart) and whether a pick adds to them.
  let firms=[], multi=false, overlay=false;
  const lead=root.closest('.lead-exhibit');
  const reading=lead&&$('.lead-reading',lead);
  const originalReading=chartOriginalReading.get(root);
  const compactReading=reading&&matchMedia('(max-width: 800px)');
  const picker=cfg.picker;
  // Keep the short maturity switches visible; other lead views have room for their full names in a menu.
  const useSegments=!picker&&(lead?id==='rates':cfg.select?.length<=5);
  const viewName=value=>value==='US IG gross'?'美國 IG 總發行':value;
  const metricOption=group=>'<option value="'+group.id+'" data-views="'+escapeHtml(JSON.stringify(
    group.rows.flatMap(row=>row.choices.map(choice=>choice.value))))+'">'+escapeHtml(group.name)+'</option>';
  const metricOptions=!picker?'':picker.grouped?[...outlookCompat.group(picker.groups,group=>group.category)].map(([category,list])=>
    '<optgroup label="'+escapeHtml(category)+'">'+list.map(metricOption).join('')+'</optgroup>').join('')
    :picker.groups.map(metricOption).join('');
  const view=picker?'<label class="chart-metric-label">指標 <select class="chart-metric" aria-label="'+escapeHtml(cfg.title+' · 指標')+'">'
      +metricOptions+'</select></label>'
    :!cfg.select?'':useSegments?segments(cfg.title+'檢視',cfg.select.map(value=>[value,viewName(value)]),selection,'chart-views'):
    '<label>檢視 <select class="chart-select"'+(lead?'':' aria-label="'+escapeHtml(cfg.title+'檢視')+'"')+'>'
      +options(cfg.select,lead?viewName:undefined)+'</select></label>';
  // The second level: one row of period or basis buttons per family of the chosen metric.
  const periodRows=!picker?'':'<div class="chart-periods" role="group" aria-label="期間與口徑">'+picker.groups.map(group=>
    '<div class="period-set" data-group="'+group.id+'" hidden>'+group.rows.map(row=>'<div class="period-row">'
      +(row.label?'<span class="period-label">'+escapeHtml(row.label)+'</span>':'')
      +'<div role="radiogroup" aria-label="'+escapeHtml([group.name,row.label,'期間與口徑'].filter(Boolean).join(' · '))+'" class="segments period-choices">'
      +row.choices.map(choice=>'<button type="button" role="radio" data-value="'+escapeHtml(choice.value)+'" aria-checked="false" tabindex="-1"'
        +' title="'+escapeHtml(choice.title)+'"'+(choice.value.startsWith('path:')?' class="path-choice"':'')+'>'+escapeHtml(choice.text)+'</button>').join('')
      +'</div></div>').join('')+'</div>').join('')+'</div>';
  const filterLabel=id==='defaults'?'篩選情境':id==='fiscal'?'篩選市場':'篩選機構';
  const filterButton=cfg.filter?'<button type="button" class="filter-toggle" aria-expanded="false" aria-controls="'
    +root.id+'-filters">'+filterLabel+' <span class="filter-count"></span><span class="filter-chevron" aria-hidden="true"></span></button>':'';
  const averageTeams=new Set((id==='fed'?chartRows('fed-average'):id==='rates'?chartRows('rates-average'):[])
    .filter(isSPAverage).map(row=>row.institution));
  const filters=cfg.filter?'<div class="chart-filters filter-options" id="'+root.id+'-filters" hidden><div class="filter-head"><span class="filter-label">'+filterLabel
    +'</span><span class="filter-count"></span><button type="button" class="action" data-filter="all">全選</button>'
    +'<button type="button" class="action" data-filter="none">清除</button>'
    +'<label class="filter-query" hidden>搜尋機構 <input type="search" aria-label="搜尋圖表機構"></label></div>'
    +'<div class="series-filters" aria-label="圖例與篩選">'+cfg.filter.map((name,i)=>
      '<label><input type="checkbox" value="'+escapeHtml(name)+'" checked><i class="swatch" style="--series:'+
      (riskColors[name]||institutions[name]||colors[i%colors.length])+'"></i>'+escapeHtml(labelFor(name))
      +(averageTeams.has(name)?' 季均':id==='fx'&&name==='OCBC'?' 方向指引':'')+'</label>').join('')+'</div></div>':'';
  const hasSort=report.workbenchViews?.[id]||['ratesEnd','issuance','gdp'].includes(id);
  const hasOptions=cfg.filter||cfg.references||id==='fx'||hasSort;
  const modes=cfg.compare?[['stats','區間統計'],['paths','各家路徑'],['table','表格']]:[['stats','圖形檢視'],['table','表格']];
  root.insertAdjacentHTML('beforeend',summaryHtml(cfg)
    // One control row in reading order: metric, then its periods (and 「各家路徑」), then chart or table and options.
    +'<div class="controls chart-toolbar">'+view+periodRows+'<span class="toolbar-end">'+segments('呈現方式',modes,mode,'chart-modes')
    +(hasOptions?'<button type="button" class="chart-options-toggle action" aria-expanded="false" aria-controls="'
      +root.id+'-options">選項</button>':'')+'</span></div>'
    +(picker?'<p class="view-caption" aria-live="polite"></p>':'')
    +(hasOptions?'<div class="chart-options" id="'+root.id+'-options" hidden><div class="chart-option-controls">'
      +filterButton
      +(cfg.references?'<label class="chart-references"><input type="checkbox" checked>顯示參考值</label>':'')
      +(hasSort?'<label class="dot-sort" hidden>排序 <select aria-label="排序"><option value="high">由高到低</option><option value="low">由低到高</option></select></label>':'')
      +'</div>'+filters+'</div>':'')+'<div class="chart"></div>'
    +(reading&&initial!==undefined?'<p class="plot-note lead-return" hidden><a href="'+escapeHtml(chartHash(id,new URLSearchParams({view:initial})))
      +'">回到「'+escapeHtml(initial)+'」檢視看解讀</a></p>':'')
    +'<div class="chart-links"><span class="reference-summary" hidden><span></span>'
      +detailButton('查看','references')+'</span>'
      +detailButton('來源與口徑','sources')+detailButton('查看原值明細','raw')
      +detailButton('其他期間或口徑','periods')+'</div>');
  const optionToggle=$('.chart-options-toggle',root);
  const optionPanel=$('.chart-options',root);
  function showOptions(open) {
    optionPanel.hidden=!open;
    optionToggle.setAttribute('aria-expanded',String(open));
  }
  optionToggle?.addEventListener('click',()=>showOptions(optionPanel.hidden));
  if (optionPanel) root.addEventListener('keydown',event=>{
    if (event.key!=='Escape'||optionPanel.hidden||
      (event.target!==optionToggle&&!optionPanel.contains(event.target))) return;
    event.stopPropagation();
    showOptions(false);
    optionToggle.focus();
  });
  const dropdown=$('.chart-select',root);
  if (dropdown) dropdown.value=selection;
  const selectView=useSegments?wireSegments($('.chart-views',root),value=>{selection=value;update();}):null;
  const metricSelect=$('.chart-metric',root);
  const periodSets=$$('.period-set',root);
  const periodRadios=$$('.period-choices',root);
  const periodSetters=periodRadios.map(group=>wireSegments(group,value=>{selection=value;update();}));
  const caption=$('.view-caption',root);
  const summaryCells=$$('.summary-cell',root);
  metricSelect?.addEventListener('change',()=>{
    selection=picker.groups.find(group=>group.id===metricSelect.value)?.initial ?? selection;
    update();
  });
  $('.chart-summary',root)?.addEventListener('click',event=>{
    const cell=event.target.closest('.summary-cell');
    if (!cell) return;
    // A cell from another tab (e.g. 台灣 GDP in 總經預測口徑比較) opens that tab's view.
    if (cell.dataset.viewChart&&cell.dataset.viewChart!==id) {
      location.hash=chartHash(cell.dataset.viewChart,new URLSearchParams({view:cell.dataset.view,mode:'stats'}));
      return;
    }
    selection=cell.dataset.view;
    update();
  });
  function showPicker() {
    if (!picker) return;
    if (!picker.bySelection.has(selection)) selection=initial;
    const group=picker.bySelection.get(selection);
    metricSelect.value=group.id;
    periodSets.forEach(set=>{set.hidden=set.dataset.group!==group.id;});
    periodSetters.forEach(set=>set(selection));
    for (const radios of periodRadios) if (!$('[aria-checked="true"]',radios)) radios.firstElementChild.tabIndex=0;
    summaryCells.forEach(cell=>cell.setAttribute('aria-pressed',String(cell.dataset.viewChart===id&&cell.dataset.view===selection)));
    caption.textContent=picker.labels.get(selection) || selection;
  }
  const pathButton=$('.chart-modes [data-value="paths"]',root);
  const selectMode=wireSegments($('.chart-modes',root),value=>{
    if (value!=='table') previousGraph=value;
    mode=value;
    update();
  });
  const filterGroup=$('.chart-filters',root);
  const filterToggle=$('.filter-toggle',root);
  filterToggle?.addEventListener('click',()=>{
    filterGroup.hidden=!filterGroup.hidden;
    filterToggle.setAttribute('aria-expanded',String(!filterGroup.hidden));
  });
  const sortControl=$('.dot-sort select',root);
  const returnToReading=$('.lead-return',root);
  returnToReading?.addEventListener('click',event=>{
    if (!event.target.closest('a')||event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
    event.preventDefault();
    selection=initial;
    if (dropdown) dropdown.value=selection;
    update();
    (dropdown||$('.chart-views [aria-checked=true]',root))?.focus();
  });
  const inputs=$$('.series-filters input',root);
  const filterQuery=$('.filter-query input',root);
  const details=$('.chart-links',root);
  const raw=$('[data-chart-detail="raw"]',details);
  const other=$('[data-chart-detail="periods"]',details);
  const summary=$('.reference-summary',details);
  const referenceCount=$('span',summary);
  const plot=$('.chart',root);
  const basis=$('.fx-basis input',root);
  const referenceControl=$('.chart-references input',root);
  function placeLeadReading() {
    if (!document.documentElement.classList.contains('read-main')&&compactReading.matches&&!reading.hidden&&selection!==initial) plot.before(reading);
    else lead.append(reading);
  }
  compactReading?.addEventListener('change',placeLeadReading);
  if (lead) shallowPath.addEventListener('change',()=>{
    if (root.isConnected && root.querySelector('.ux-bar-firm:not([hidden])') && root.querySelector('.line-plot')) update();
  });
  let current;
  let currentReferences;
  function filterChips() {
    const terms=searchTerms(filterQuery?.value||'');
    for (const input of inputs) {
      input.closest('label').classList.toggle('chip-matches-search',
        terms.every(term=>term.test(normalized(input.value+' '+institutionFamily(input.value)))));
    }
  }
  function update(deferred = false) {
    const fxSingle=id==='fx'&&!isFxDistribution(fxRows(selection,pointsOnly));
    const forced=(id==='defaults'&&selection!=='Moody’s 全球情境')||(id==='fiscal'&&selection!=='DB 財政餘額')||fxSingle;
    if (forced) {
      if (mode==='paths') mode='stats';
      previousGraph='stats';
    }
    const showInstitutions=!forced&&(mode==='paths'||mode==='table'&&previousGraph==='paths');
    selectView?.(selection);
    showPicker();
    selectMode(mode);
    if (pathButton) pathButton.hidden=forced;
    if (cfg.compare) $('.chart-modes [data-value="stats"]',root).textContent=forced?'圖形檢視':'區間統計';
    if (filterToggle) {
      filterToggle.hidden=forced&&!fxSingle;
      if (filterToggle.hidden) {
        filterGroup.hidden=true;
        filterToggle.setAttribute('aria-expanded','false');
      }
    }
    if (basis) basis.checked=pointsOnly;
    if (referenceControl) referenceControl.checked=references;
    for (const input of inputs) {
      const name=input.value;
      const label=input.closest('label');
      if (id==='rates') label.hidden=![...chartRows('rates'),...chartRows('rates-average'),...chartRows('rates-detail')].some(row=>
        row.institution===name&&row.item===selection&&(isSample(row)||isConditionalPath(row)));
      if (id==='slope') label.hidden=!slopeRows().some(row=>row.item===selection&&row.institution===name);
      if (id==='fed') label.hidden=![...chartRows('fed'),...chartRows('fed-average')].some(row=>
        row.institution===name&&(isSample(row)&&(selection==='季度趨勢'?fedTrend(row):fedUpper(row))||
          selection==='季度趨勢'&&isConditionalPath(row)));
      if (id==='fx') label.hidden=!fxRows(selection,pointsOnly).some(row=>
        row.institution===name&&isSample(row)&&(quarters.includes(row.period)||row.period==='2028Q4'));
      if (id==='curve') label.hidden=!db.rates.some(row=>row.institution===name&&row.period===selection);
      label.classList.toggle('average-legend',averageTeams.has(name)||name==='OCBC'&&id==='fx');
    }
    const available=inputs.filter(input=>!input.closest('label').hidden);
    const active=new Set(available.filter(input=>input.checked).map(input=>input.value));
    if (filterGroup) {
      filterQuery.closest('label').hidden=available.length<=12;
      if (available.length<=12) filterQuery.value='';
      filterChips();
      $$('.filter-count',root).forEach(count=>{count.textContent='已選 '+active.size+' / '+available.length;});
    }
    const unchecked=new Set(available.filter(input=>!input.checked).map(input=>input.value));
    // 「疊上共識區間」 is this chart's own choice: the flag is raised for this redraw only.
    if (!firms.length) overlay=false;
    let result;
    if (window.outlookUx) window.outlookUx.overlay=overlay;
    try { result=renderChart(id,selection,active,showInstitutions,{pointsOnly,references,sort,unchecked,firms,multi}); }
    finally { if (window.outlookUx) window.outlookUx.overlay=false; }
    if (referenceControl) referenceControl.closest('label').hidden=!(result.referenceRows ?? result.rows.filter(isReference)).length;
    if (report.workbenchViews?.[id]||['issuance','credit','fiscal','private','aiPath'].includes(id)) {
      const units=unique(result.rows.map(row=>row.unit));
      $('.panel-head small',root).textContent=units.length===1?units[0]:units.length?'口徑見表':cfg.unit;
    }
    if (plot.contains(activeTooltipMark)) hideChartTooltip();
    if (lockedPlot&&plot.contains(lockedPlot)) clearChartPath();
    $$('svg',plot).forEach(svg=>chartTextObserver.unobserve(svg));
    releaseDotStrips(plot);
    plot.innerHTML=mode==='table'?(result.tableHtml ?? (result.rows.length
      ?chartTable(result.rows,cfg.title+'數值表'):'<p class="empty">目前條件沒有資料。</p>')):result.html;
    if (sortControl) sortControl.closest('label').hidden=!$('[data-sortable]',plot);
    if (reading) {
      const spec=report.workbenchViews?.[id]?.views.find(view=>view.selection===selection);
      const description=spec?.description||spec?.note||spec?.subtitle||result.reading;
      const original=selection===initial;
      reading.hidden=!original&&!description;
      lead.classList.toggle('lead-full',reading.hidden);
      if (returnToReading) returnToReading.hidden=!reading.hidden;
      if (original) {
        if (reading.dataset.view!==undefined&&reading.dataset.view!==selection) reading.innerHTML=originalReading;
      } else if (description&&reading.dataset.view!==selection) {
        reading.innerHTML='<h3>'+escapeHtml(selection)+'</h3>'+note(description);
      }
      reading.dataset.view=selection;
      // Every view keeps a reading beside it (written for the view, or built from its numbers).
      window.outlookUx?.leadReading?.({id,selection,initial,original,description,reading,lead,root,plot,result,mode,returnToReading,
        number:(value,unit)=>chartNumber(value,unit)});
      placeLeadReading();
    }
    if (result.trend && mode!=='table') attachTrendReading(plot, result.trend);
    current=result;
    currentReferences=result.referenceRows ?? result.rows.filter(isReference);
    summary.hidden=!currentReferences.length;
    if (!summary.hidden) referenceCount.textContent=referenceSummary(currentReferences);
    raw.hidden=!result.rows.length;
    other.hidden=!result.otherReferences?.length;
    if (optionToggle) {
      const hasVisibleOption=$$('.chart-option-controls > *',optionPanel).some(control=>!control.hidden);
      optionToggle.hidden=!hasVisibleOption;
      if (!hasVisibleOption) showOptions(false);
    }
    applyInstitutionMarks(plot);
    observePlotText(plot);
    restoreDotState(plot,deferred===true);
    // Lead charts: one control row (the firm menu sits in it), a caption for a lone note number, long tables cut to a dozen rows.
    if (lead) window.outlookUx?.afterLeadUpdate?.({id,root,lead,plot,result,mode,selection,cfg});
  }
  details.addEventListener('click',event=>{
    const trigger=event.target.closest('[data-chart-detail]');
    if (!trigger) return;
    const kind=trigger.dataset.chartDetail;
    let html;
    switch (kind) {
      case 'sources': {
        const ids=unique([...(cfg.source||[]),...current.rows.map(row=>row.source)]);
        html=sourceList(ids)+(cfg.fig||[]).map(key=>sourceFigure(key,root.id)).join('');
        break;
      }
      case 'raw':
        html=chartTable([...current.rows,...(current.scenarios || [])],cfg.title+'原值明細',
          {modal:true,status:current.status || (row=>observationStatus(row))});
        break;
      case 'references':
      case 'periods':
        html=referenceTable(kind==='references'?currentReferences:current.otherReferences,
          kind==='references'?'參考值清單':'其他期間或口徑');
        break;
      default:
        return;
    }
    const heading=kind==='references'?'參考值清單':window.outlookI18n?.sourceContent(trigger) || trigger.textContent;
    openChartDetails(trigger,'<h3>'+escapeHtml(heading)+'</h3>'+html);
  });
  sortControl?.addEventListener('change',()=>{sort=sortControl.value;update();});
  dropdown?.addEventListener('change',()=>{selection=dropdown.value;update();});
  basis?.addEventListener('change',()=>{pointsOnly=basis.checked;update();});
  referenceControl?.addEventListener('change',()=>{
    references=referenceControl.checked;
    if(references)plot.dataset.showOther='true';
    update();
  });
  filterQuery?.addEventListener('input',filterChips);
  inputs.forEach(input=>input.addEventListener('change',update));
  $$('[data-filter]',root).forEach(button=>button.addEventListener('click',()=>{
    inputs.filter(input=>!input.closest('label').hidden).forEach(input=>{input.checked=button.dataset.filter==='all';});
    update();
  }));
  chartControls.set(id,{
    update,
    restore(params) {
      const view=params.get('view');
      const choice=id==='creditForecasts'&&hyViewRoutes.has(view)?specByKey.get('us-hy-default')?.selection:view;
      selection=cfg.select?.includes(choice)?choice:initial;
      if (dropdown) dropdown.value=selection;
      mode=modes.some(([value])=>value===params.get('mode'))?params.get('mode'):'stats';
      previousGraph=mode==='paths'||mode==='table'&&cfg.compare&&params.get('graph')==='paths'?'paths':'stats';
      pointsOnly=id==='fx'&&params.get('points')==='1';
      references=params.get('refs')!=='0';
      sort=params.get('sort')==='low'?'low':'high';
      if (sortControl) sortControl.value=sort;
      const excluded=new Set(params.getAll('exclude'));
      inputs.forEach(input=>{input.checked=!excluded.has(input.value);});
      firms=params.getAll('firm');
      multi=params.get('multi')==='1'||firms.length>1;
      overlay=params.get('overlay')==='1';
      update();
    },
    shareParams() {
      const params=new URLSearchParams();
      if (selection!==undefined) params.set('view',selection);
      params.set('mode',mode);
      if (mode==='table'&&previousGraph==='paths') params.set('graph','paths');
      if (pointsOnly) params.set('points','1');
      if (!references) params.set('refs','0');
      if (sort==='low'&&sortControl&&!sortControl.closest('label').hidden) params.set('sort','low');
      inputs.filter(input=>!input.checked).forEach(input=>params.append('exclude',input.value));
      firms.forEach(name=>params.append('firm',name));
      if (multi) params.set('multi','1');
      if (overlay&&firms.length) params.set('overlay','1');
      return params;
    }
  });
  // The trend charts' firm menu (renderTrend): a pick replaces the overlay, or joins it with 「同時比較多家」.
  wirePathMenu(lead?root:plot,{get:()=>({firms,multi,overlay}),set:next=>{({firms,multi,overlay}={firms,multi,overlay,...next});update();}});
  if (params) chartControls.get(id).restore(params);
  else update(deferLayout);
}
function wirePathMenu(host, state) {
  host.addEventListener('change',event=>{
    // 「疊上共識區間」 belongs to this chart alone (its state lives with the chart's firms).
    const overlayBox=event.target.closest?.('.path-overlay input');
    if (overlayBox) { state.set({overlay:overlayBox.checked}); return; }
    // Leaving 「同時比較多家」 keeps the last firm picked, so the menu names what the chart draws.
    const box=event.target.closest?.('.path-multi input');
    if (box) { state.set(box.checked?{multi:true}:{multi:false,firms:state.get().firms.slice(-1)}); return; }
    const select=event.target.closest?.('.path-firm');
    if (!select) return;
    // 「全部機構（共識區間）」 clears a single choice and returns to the consensus view.
    if (!select.value) { if (!state.get().multi) state.set({firms:[]}); return; }
    const {firms,multi}=state.get();
    state.set({firms:multi?unique([...firms,select.value]):[select.value]});
    $('.path-firm',host)?.focus({preventScroll:true});
  });
  host.addEventListener('click',event=>{
    const remove=event.target.closest?.('.path-chip-remove');
    if (!remove) return;
    state.set({firms:state.get().firms.filter(name=>name!==remove.dataset.firm)});
    $('.path-firm',host)?.focus({preventScroll:true});
  });
}

function mountHero() {
  const rows=[...db.rates,...db['rates-average']].filter(row=>row.item==='10Y'&&isSample(row));
  const series=seriesFor(rows,quarters,'institution','period');
  const distribution=quarters.map(period=>institutionDistribution(rows.filter(row=>row.period===period)));
  const center=[{name:'中位數',color:'#95e0c3',values:distribution.map(s=>s.median)}];
  center.push(...series.filter(line=>matchesInstitution(line.institution)).map(line=>({...line,color:'#f2ca78'})));
  const hero=$('#hero-chart');
  $$('svg',hero).forEach(svg=>chartTextObserver.unobserve(svg));
  hero.innerHTML=lineChart(quarters,center,'%',{dark:true,distribution,
    describePeriod:describePeriod(quarters,distribution,'%',series,true)});
  applyInstitutionMarks(hero);
  observePlotText(hero);
}

const sensitivityFields = [
  ['carry','美元起始 carry (%)',0,30,0.1],['duration','利率修正久期 (年)',0,40,0.1],
  ['rates','基準曲線平行變動 (bp)',-600,600,1],['key30','30Y 關鍵久期 (年)',0,40,0.1],
  ['twist','30Y 額外變動 (bp)',-300,300,1],['spreadDuration','信用利差久期 (年)',0,40,0.1],
  ['spreads','OAS 變動 (bp)',-500,1000,1],['loss','預期信用損失 (%)',0,25,0.1],
  ['fx','USD/TWD 變動 (%)',-50,50,0.1],['hedge','避險比率 (%)',0,100,1],
  ['cost','避險年成本 (%)',-20,20,0.1]
];
const presets={
  '韌性擴張':[5.2,7,0,2,10,6,10,0.15,-2,70,1.7],
  'AI 投資下行':[5.2,7,-75,2,10,6,80,0.5,-4,70,1.7],
  '能源停滯性通膨':[5.2,7,80,2,10,6,45,0.4,5,70,1.7],
  '主權供給衝擊':[5.2,7,35,2,60,6,35,0.25,1,70,1.7]
};
function twdReturn(usd,fx,hedge,cost) {
  const fxEffect=(1+usd/100)*fx*(1-hedge/100);
  const hedgeCost=-cost*hedge/100;
  return {total:usd+fxEffect+hedgeCost,fxEffect,hedgeCost};
}

function mountSensitivity() {
  const root=$('#sensitivity');
  const labels=Object.keys(presets);
  const numberFields=fields=>fields.map(([key,label,min,max,step])=>
    '<label>'+escapeHtml(label)+'<input id="sens-'+key+'" type="number" min="'+min+'" max="'+max+'" step="'+step+'" inputmode="decimal" required></label>').join('');
  root.innerHTML='<header><h3 id="sensitivity-title">固定收益一年期情境試算</h3>'
    +'<p>下列假設均可調整。利率與利差採一階久期估算，換算台幣時另計未避險匯損益與避險成本。</p></header>'
    +'<div class="controls sensitivity-controls"><label>示意情境 <select aria-label="試算情境">'+options([...labels,'自訂'])+'</select></label>'
    +'<button type="button" class="reset">重設</button>'
    +'<label class="sens-fx-toggle"><input id="sens-convert" type="checkbox" aria-controls="sens-fx-fields">'
    +'<span>換算台幣（納入匯率與避險成本）</span></label></div>'
    +'<div class="sensitivity-layout"><div><div class="input-grid">'+numberFields(sensitivityFields.slice(0,-3))+'</div>'
    +'<fieldset id="sens-fx-fields" class="sens-fx-fields" hidden disabled><legend>匯率與避險假設</legend>'
    +'<div class="input-grid">'+numberFields(sensitivityFields.slice(-3))+'</div></fieldset></div>'
    +'<div class="sens-result"><div id="sens-return-label">估計美元報酬 · 一年</div>'
    +'<output class="sens-total" aria-live="polite" aria-labelledby="sens-return-label"></output>'
    +'<div class="sens-breakdown"></div></div></div>'
    +'<details><summary>計算式及限制</summary>'
    +'<p>美元報酬 ≈ carry − 修正久期 × 平行變動／100 − 30Y 關鍵久期 × 額外變動／100 − 利差久期 × OAS 變動／100 − 信用損失。輸出為百分比，變動輸入為 bp。</p>'
    +'<p>台幣報酬 ≈ 美元報酬 + (1 + 美元報酬／100) × USD/TWD 變動 × 未避險比率 − 避險年成本 × 避險比率。美元走強時 USD/TWD 輸入正值。本試算採期初避險比例與線性久期，凸性、再平衡、遠期基差、路徑依賴、稅費及資本要求均未估入。</p></details>';
  const selector=$('select',root);
  const convert=$('#sens-convert',root), fxFields=$('#sens-fx-fields',root);
  const returnLabel=$('#sens-return-label',root), inputs=$$('input[type="number"]',root);
  const total=$('.sens-total',root);
  const breakdown=$('.sens-breakdown',root);
  function showCurrency() {
    fxFields.hidden=fxFields.disabled=!convert.checked;
    returnLabel.textContent=convert.checked?'估計台幣報酬 · 一年':'估計美元報酬 · 一年';
  }
  function recalc() {
    const invalid=inputs.some(el=>!el.matches(':disabled')
      && (el.value===''||el.validity.rangeOverflow||el.validity.rangeUnderflow||el.validity.badInput));
    const [carry,duration,rates,key30,twist,spreadDuration,spreads,loss,fx,hedge,cost]=inputs.map(el=>Number(el.value));
    if (invalid || key30>duration) {
      total.textContent='—';
      delete total.dataset.value;
      breakdown.textContent=invalid?'請完成各欄位並使用允許範圍。':'30Y 關鍵久期須小於或等於總利率久期。';
      return;
    }
    const parallel=-duration*rates/100;
    const tilt=-key30*twist/100;
    const credit=-spreadDuration*spreads/100;
    const usd=carry+parallel+tilt+credit-loss;
    const effects=[['美元 carry',carry],['平行利率',parallel],['30Y 額外斜率',tilt],['OAS',credit],['信用損失',-loss]];
    let result=usd;
    if (convert.checked) {
      const conversion=twdReturn(usd,fx,hedge,cost);
      result=conversion.total;
      effects.push(['美元小計',usd],['未避險匯率',conversion.fxEffect],['避險成本',conversion.hedgeCost]);
    }
    total.textContent=pct(result);
    total.dataset.value=result.toFixed(6);
    total.style.color=result>=0?'#14644f':'#9b3853';
    breakdown.innerHTML=table(['報酬來源','貢獻'],effects.map(([item,value])=>[item,{text:pct(value),number:true}]),'報酬拆解');
  }
  const carried=document.createElement('div');
  carried.className='carried-shocks';carried.hidden=true;carried.setAttribute('data-i18n-skip','');
  $('header',root).append(carried);
  let loaded=null,previous=null;
  const carriedText=()=>{
    if(!loaded)return;
    const zh=document.documentElement.lang!=='en';
    const unit=v=>(v>0?'+':v<0?'−':'')+Math.abs(v)+' bp';
    const moves=unit(loaded.rate)+' / '+unit(loaded.oas);
    carried.replaceChildren();
    const label=document.createElement('span');
    label.textContent=zh?'已帶入利率與利差變動 '+moves+'。利率久期 '+loaded.duration+' 年、利差久期 '+loaded.sd+' 年，30Y 額外變動設為零。':
       'Applied rate and spread moves of '+moves+'. Rate and spread durations are '+loaded.duration+' and '+loaded.sd+' years, with no extra 30Y move.';
    const undo=document.createElement('button');undo.type='button';
    undo.textContent=zh?'還原先前假設':'Restore previous inputs';
    undo.addEventListener('click',()=>{
      if(!previous)return;
      inputs.forEach((el,i)=>el.value=previous.values[i]);
      selector.value=previous.label;convert.checked=previous.convert;
      release();showCurrency();recalc();
      selector.focus({preventScroll:true});
    });
    carried.append(label,undo);
  };
  function release(){
    loaded=previous=null;carried.hidden=true;
    if(location.hash.startsWith('#sensitivity?'))try{
      const u=new URL(location.href);u.hash='sensitivity';history.replaceState(history.state,'',u);
    }catch(_){}
  }
  root.loadMoves=(rate,oas,duration=7,sd=6)=>{
    if(!loaded)previous={values:inputs.map(el=>el.value),label:selector.value,convert:convert.checked};
    loaded={rate,oas,duration,sd};
    for(const [key,v] of Object.entries({duration,spreadDuration:sd,rates:rate,spreads:oas,twist:0})){
      $('#sens-'+key,root).value=v;
    }
    if(+$('#sens-key30',root).value>duration)$('#sens-key30',root).value=0;
    selector.value='自訂';carried.hidden=false;carriedText();recalc();
  };
  document.addEventListener('outlook:language',carriedText);
  function loadPreset() {
    if(loaded)release();
    const values=presets[selector.value];
    if (values) inputs.forEach((el,i)=>{el.value=values[i];});
    recalc();
  }
  selector.addEventListener('change',loadPreset);
  convert.addEventListener('change',()=>{showCurrency();recalc();});
  $('.reset',root).addEventListener('click',()=>{
    selector.value=labels[0];
    convert.checked=false;
    showCurrency();
    loadPreset();
  });
  inputs.forEach(el=>el.addEventListener('input',()=>{
    if(loaded&&['duration','spreadDuration','rates','spreads','twist'].includes(el.id.slice(5)))release();
    selector.value='自訂';recalc();
  }));
  loadPreset();
}

// 2026-12-11: the explorer and the JPM matrix no longer offer CSV downloads (owner decision); both stay viewable.
function mountExplorer() {
  const root=$('#explorer');
  root.className='panel explorer-table';
  const kinds=['來源索引','結構化數據'];
  const availableDatasets=unique([...Object.keys(db),...Object.keys(extraRows)]);
  const accessLabels={public:'公開',paywall:'付費限制',secondary:'媒體轉述',restricted:'閱覽限制'};
  const sourceRows=report.library.map(r=>({...r,classLabel:classLabels[r.class],
    accessLabel:accessLabels[r.status]||r.status}));
  // R5: an appendix row outside the statistics says why; a metric with one or two firms and no chart says so.
  const dataRows=availableDatasets.flatMap(key=>chartRows(key).map(r=>({...r,dataset:datasetLabels[key]||key,
    batch:r.batch||'既有研究'})));
  const metricOf=r=>JSON.stringify([r.item,r.period,r.unit]);
  const uncharted=new Map();
  for (const r of dataRows) {
    if (observationStatus(r)||isScenario(r)||(r.class??'institution')!=='institution'||!Number.isFinite(plotValue(r))) continue;
    if (!uncharted.has(metricOf(r))) uncharted.set(metricOf(r),new Set());
    uncharted.get(metricOf(r)).add(r.institution);
  }
  function rowStatus(r) {
    if (isScenario(r)) return {text:'條件情境，不屬預測',html:scenarioTag(r)};
    const state=observationStatus(r);
    if (state) return state.counted?{text:'計入統計',html:''}:{text:'不計入：'+state.reason,html:excludedTag(state.reason)};
    const firms=uncharted.get(metricOf(r))?.size;
    // Only a forecast is a 「單家／兩家預測」; history, plans and official schedules are not.
    if (!firms||(r.class??'institution')!=='institution'||!/預測|目標/.test(r.kind||'')||/歷史|實績/.test(r.kind||''))
      return {text:'',html:''};
    const label=firms===1?'單家預測':firms===2?'兩家預測':'';
    return {text:label,html:sampleTag(label)};
  }
  const statuses=new Map(dataRows.map(r=>[r,rowStatus(r)]));
  const modes={
    '來源索引':{
      key:'library',filter1:'主題',filter2:'證據',filter3:'來源類別',
      headers:['來源 ID／研究','發布日','章節或位置','主題','類別','證據','項數'],
      rows:sourceRows,field1:'topic',field2:'accessLabel',field3:'classLabel',
      cells:r=>[{text:r.id,html:escapeHtml(r.id)+'<br>'+link(r.url,r.title)},r.published||'—',r.location,
        r.topic,r.classLabel,r.accessLabel,r.supplement?'—':r.count]
    },
    '結構化數據':{
      key:'data',filter1:'資料集',filter2:'機構',filter3:'來源批次',
      headers:['機構','指標／市場','期間','數值','單位','類別／口徑','來源'],
      rows:dataRows,
      field1:'dataset',field2:'institution',field3:'batch',
      cells:r=>[r.institution,r.item+(r.group?' · '+r.group:''),r.rawPeriod||r.period,
        {text:valueText(r),number:true,tip:r.verification?observationTip(r,r.unit,rawObservation):null},r.unit,
        {text:r.kind+' · '+r.basis,html:escapeHtml(r.kind+' · '+r.basis)+(statuses.get(r)?.html||'')},{text:r.source,html:escapeHtml([classLabels[r.class],r.batch,r.locator]
          .filter(Boolean).join(' · '))+'<br>'+link(getSource(r.source).url,r.source)}]
    }
  };
  root.innerHTML='<div class="explorer-tabs" role="tablist" aria-label="探索類型">'+kinds.map((kind,i)=>
    '<button type="button" role="tab" id="explore-tab-'+i+'" aria-controls="explore-body" aria-selected="'+(i===0)+'"'+(i===0?'':' tabindex="-1"')+' class="tabbtn">'+kind+'</button>').join('')
    +'</div><div role="tabpanel" id="explore-body" aria-labelledby="explore-tab-0">'
    +'<div class="explorer-controls"><label>搜尋 <input type="search" aria-label="搜尋研究與數據" placeholder="標題、指標、關鍵字或 ID"></label>'
    +'<label><span class="f1-name"></span><select class="f1"></select></label>'
    +'<label><span class="f2-name"></span><select class="f2"></select></label>'
    +'<label><span class="f3-name"></span><select class="f3"></select></label></div>'
    +'<div class="explorer-status" aria-live="polite"></div><div class="data-area"></div>'
    +'<div class="page-controls"><button class="action prev" type="button">上一頁</button><span class="pages"></span>'
    +'<button class="action next" type="button">下一頁</button></div></div>';
  let mode=modes[kinds[0]];
  let filtered=[];
  let selectedSource=null;
  const sourceIds=new Map(sourceRows.map((row,index)=>[row,'library-source-'+index]));
  let page=0;
  const perPage=20;
  const search=$('input',root), f1=$('.f1',root), f2=$('.f2',root), f3=$('.f3',root);
  const prev=$('.prev',root), next=$('.next',root);
  const filters=['<option value="">全部</option>'];
  function render() {
    const start=page*perPage;
    const rows=filtered.slice(start,start+perPage);
    const pages=Math.max(1,Math.ceil(filtered.length/perPage));
    $('.data-area',root).innerHTML=rows.length?table(mode.headers,rows.map(mode.cells),'資料探索結果'):'<p class="empty">找不到符合條件的資料。</p>';
    if (mode.key==='library') {
      $$('.data-area tbody tr',root).forEach((tr,i)=>{tr.id=sourceIds.get(rows[i]);});
      const newCount=filtered.filter(r=>r.supplement&&!r.batch).length;
      const expansionCount=filtered.filter(r=>r.batch).length;
      const baseCount=filtered.reduce((n,r)=>n+r.count,0);
      $('.explorer-status',root).textContent=filtered.length+' 列 · '+baseCount+' 個蒐集簿研究項目'
        +(newCount?' · '+newCount+' 個補驗來源':'')+(expansionCount?' · '+expansionCount+' 個擴充來源':'');
    } else {
      $('.explorer-status',root).textContent=filtered.length+' 列 · 含有標記的缺值';
    }
    $('.pages',root).textContent=(page+1)+' / '+pages;
    prev.disabled=page<=0;
    next.disabled=page+1>=pages;
  }
  function filter() {
    const tokens=search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const family=mode.key==='data'&&f2.value.startsWith('family:')?f2.value.slice(7):'';
    filtered=mode.rows.filter(r=>{
      if (selectedSource) return r===selectedSource;
      const haystack=Object.values(r).join(' ').toLowerCase();
      const matches=family?institutionFamily(r.institution)===family:!f2.value||r[mode.field2]===f2.value;
      return (!f1.value||r[mode.field1]===f1.value)&&(!f3.value||r[mode.field3]===f3.value)
        &&matches&&tokens.every(t=>haystack.includes(t));
    });
    page=0;
    render();
  }
  const tabs=$$('[role=tab]',root);
  function switchMode(index, focus=false) {
    selectedSource=null;
    mode=modes[kinds[index]];
    tabs.forEach((tab,i)=>{
      tab.setAttribute('aria-selected',String(i===index));
      tab.tabIndex=i===index?0:-1;
    });
    if (focus) tabs[index].focus();
    $('#explore-body',root).setAttribute('aria-labelledby',tabs[index].id);
    for (const [key,el] of [[1,f1],[2,f2],[3,f3]]) {
      $('.f'+key+'-name',root).textContent=mode['filter'+key];
      el.innerHTML=filters[0]+options(unique(mode.rows.map(r=>r[mode['field'+key]])).sort((a,b)=>a.localeCompare(b,'zh-Hant')));
    }
    search.value='';
    filter();
  }
  tabs.forEach((button,i)=>{
    button.addEventListener('click',()=>switchMode(i));
    button.addEventListener('keydown',event=>{
      if (!['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
      event.preventDefault();
      switchMode(event.key==='Home'?0:event.key==='End'?tabs.length-1:1-i,true);
    });
  });
  function changeFilter() {
    selectedSource=null;
    filter();
  }
  search.addEventListener('input',changeFilter);
  f1.addEventListener('change',changeFilter);
  f2.addEventListener('change',changeFilter);
  f3.addEventListener('change',changeFilter);
  prev.addEventListener('click',()=>{page-=1;render();});
  next.addEventListener('click',()=>{page+=1;render();});
  switchMode(0);
  return {
    showSource(index) {
      const source=sourceRows[index];
      if (!source) return;
      switchMode(0);
      search.value=source.id;
      selectedSource=source;
      filter();
    },
    showInstitution(name,family) {
      switchMode(1);
      if (family&&(institutionGroups.get(name)?.teams.size>1||!institutionGroups.get(name)?.teams.has(name))) {
        const option=new Option(name+'（所有團隊）','family:'+name);
        f2.add(option,1);
        f2.value=option.value;
      } else f2.value=name;
      filter();
    }
  };
}

function mountReading() {
  const room=$('#reading-room');
  const filters=$('.reading-filters',room);
  const count=$('.reading-count',room);
  const items=$$('.reading-item',room);
  filters.hidden=false;
  count.hidden=false;
  function filter(topic) {
    let visible=0;
    for (const item of items) {
      item.hidden=topic!=='全部'&&item.dataset.topic!==topic;
      if (!item.hidden) visible+=1;
    }
    for (const button of $$('button',filters)) {
      button.setAttribute('aria-pressed',String(button.dataset.topic===topic));
    }
    count.textContent=visible+' 篇原文';
  }
  filters.addEventListener('click',event=>{
    const button=event.target.closest('button[data-topic]');
    if (button) filter(button.dataset.topic);
  });
  filter('全部');
  return ()=>$('[data-topic="全部"]',filters).click();
}

// The former briefs' exhibits sit in their chapters (@brief-figure); their controls are bound once.
function mountThemeContent(root) {
  const fresh=selector=>$$(selector,root).filter(node=>!node.dataset.bound);
  for (const japan of fresh('.japan-forecasts')) {
    japan.dataset.bound='true';
    mountQuarters(japan);
  }
  for (const figure of fresh('.twd-hedge')) {
    figure.dataset.bound='true';
    mountHedgeComparison(figure);
  }
  applyInstitutionMarks(root);
  observePlotText(root);
}

// Report-first layout: each @chart in the text mounts its comparison view with the workbench's renderer, in compact
// form, when it nears the viewport (so the page does not draw every chart at load). Buttons switch the period or
// basis of the same metric (and 「各家路徑」); the link opens the view in the data workbench.
function inlineChoices(view) {
  if (!report.workbenchViews?.[view.chart]) return [];
  const picker=chartConfig(view.chart).picker;
  const group=picker.bySelection.get(view.selection);
  // The row of the starting view: its periods (and 「各家路徑」) on one basis; the workbench lists the other bases.
  return group?.rows.find(row=>row.choices.some(choice=>choice.value===view.selection))?.choices || [];
}
function mountInline(mount, deferLayout=false) {
  if (!mount||mount.dataset.mounted) return;
  const figure=mount.closest('.inline-chart');
  const start=specByKey.get(mount.dataset.inlineChart);
  if (!start) throw new Error('Unknown inline view '+mount.dataset.inlineChart);
  const choices=inlineChoices(start);
  const kicker=$('.inline-kicker > span:last-child',figure);
  // The firms the chart's ### subsection names (editorial.inline_chart), in reading order.
  let mentions=[];
  try { mentions=JSON.parse(figure.dataset.mentions||'[]'); } catch {}
  mount.innerHTML=(choices.length>1?'<div class="inline-controls">'+segments(start.label+' · 期間與口徑',
      choices.map(choice=>[choice.value,choice.text]),start.selection,'inline-periods')+'</div>':'')
    +'<div class="inline-plot"></div><p class="inline-links"><a class="inline-workbench" href="">在工作台開啟 →</a></p>';
  const plot=$('.inline-plot',mount), link=$('.inline-workbench',mount);
  function show(value, deferred=false) {
    const view=value.startsWith('path:')?null:report.workbenchViews[start.chart].views.find(other=>other.selection===value);
    if (plot.contains(activeTooltipMark)) hideChartTooltip();
    $$('svg',plot).forEach(svg=>chartTextObserver.unobserve(svg));
    const mounted=mountComparison(plot,view||value,{compact:true,mentions,deferLayout:deferred});
    mount.dataset.view=value;
    mount.dataset.metric=view?.key||value;
    link.href=chartHash(start.chart,new URLSearchParams({view:value,mode:'stats'}));
    if (kicker) kicker.textContent=view?view.label:(mounted.view.seriesLabel||mounted.view.item)+'（季度趨勢）';
  }
  const periods=$('.inline-periods',mount);
  if (periods) {
    const set=wireSegments(periods,value=>{set(value);show(value);});
    set(start.selection);
  }
  show(start.selection,deferLayout);
  mount.dataset.mounted='true';
}
let idleAvailable=typeof window.requestIdleCallback==='function';
function tryIdle(callback,options) {
  if(!idleAvailable)return false;
  try{window.requestIdleCallback(callback,options);return true;}
  catch(_){idleAvailable=false;return false;}
}
function requestChartIdle(callback) {
  if (!idleAvailable||outlookCompat.useStatic) return setTimeout(callback,32);
  const expires=performance.now()+160;
  let done=false;
  function finish(){
    if(done)return;
    done=true;clearTimeout(timer);callback();
  }
  // Some embedded views expose the idle API but never deliver a deadline.
  const timer=setTimeout(finish,220);
  function request() {
    if(done)return;
    const accepted=tryIdle(deadline=>{
      if(done)return;
      if (deadline.didTimeout||deadline.timeRemaining()>=9||performance.now()>=expires) finish();
      else requestAnimationFrame(request);
    },{timeout:Math.max(1,expires-performance.now())});
    if(!accepted)setTimeout(finish,32);
  }
  request();
}
function nearestChart(charts) {
  if (charts.size<2) return charts.values().next().value;
  const height=innerHeight;
  let nearest, distance=Infinity;
  for (const chart of charts) {
    const {top,bottom}=chart.getBoundingClientRect();
    const gap=Math.max(top-height,-bottom,0);
    if (gap<distance) { nearest=chart; distance=gap; }
  }
  return nearest;
}
// Arriving at a paragraph can leave the bottom of the previous placeholder
// just inside the viewport. In a full article a rank plot can add thousands
// of pixels there. Preserve the reader's position below that plot; a chart
// that the reader is approaching from above must still grow downwards.
function renderAtReadingPosition(frame,render){
  const before=frame.getBoundingClientRect();
  const above=before.top<0&&before.bottom<innerHeight*.55;
  window.outlookNotes.defer(()=>render(!above));
  if(!above&&(before.top>innerHeight*.55||!frame.matches('.inline-chart')))return;
  // Let the comparison's mutation observer fold its list before measuring.
  // Finish translation and compensate only the remaining displacement in
  // the same turn, before paint or another gesture can move the reader.
  queueMicrotask(()=>{
    if(!frame.isConnected)return;
    window.outlookI18n?.flush();
    frame.dispatchEvent(new Event('outlook:before-chart-measure'));
    if(above)layoutDotStrips($$('.dot-strip',frame));
    const edge=above?'bottom':'top';
    const shift=frame.getBoundingClientRect()[edge]-before[edge];
    if(Math.abs(shift)>1)window.scrollBy({top:shift,behavior:'instant'});
  });
}
function mountInlineCharts() {
  const mounts=$$('[data-inline-chart]');
  const nearby=new Set(), upcoming=new Set();
  const print=window.matchMedia('print');
  let paused=0, scheduled=false, observer, scout, recovered;
  let lastMotion=performance.now(), warmed=false, warmPending=false;
  const settleFor=180;
  function blocked() {
    return paused||print.matches||document.body.classList.contains('cx-printing');
  }
  function warmSoon() {
    if (!idleAvailable||warmPending||warmed||scheduled||nearby.size||!upcoming.size||blocked()) return;
    warmPending=true;
    setTimeout(()=>tryIdle(deadline=>{
      warmPending=false;
      if (warmed||scheduled||nearby.size||!upcoming.size||blocked()) return;
      if (performance.now()-lastMotion<settleFor||deadline.timeRemaining()<11) return warmSoon();
      // Warm only the next off-screen comparison after the reader stops.
      const below=innerHeight+850;
      const node=[...upcoming].map(chart=>[chart,chart.getBoundingClientRect().top])
        .filter(([,top])=>top>below).sort((a,b)=>a[1]-b[1])[0]?.[0];
      if (!node) return;
      warmed=true;
      window.outlookNotes.defer(()=>mount(node,true));
    }),Math.max(16,settleFor-(performance.now()-lastMotion)));
  }
  function mount(node,deferLayout=false) {
    if (node) {
      nearby.delete(node);
      upcoming.delete(node);
      scout?.unobserve(node);
      observer?.unobserve(node);
      mountInline(node,deferLayout);
      if(node.dataset.mounted)recovered?.(node);
    }
  }
  window.outlookInlineCharts={mount,mountAll:()=>mounts.forEach(node=>mount(node))};
  if (typeof IntersectionObserver!=='function'||outlookCompat.useStatic) return window.outlookInlineCharts.mountAll();
  function schedule() {
    if (scheduled||blocked()) return;
    if (!nearby.size) return warmSoon();
    scheduled=true;
    requestChartIdle(()=>{
      scheduled=false;
      if (blocked()) return;
      if (!nearby.size) return warmSoon();
      const node=nearestChart(nearby);
      renderAtReadingPosition(node.closest('.inline-chart')||node,defer=>mount(node,defer));
      schedule();
    });
  }
  observer=outlookCompat.watch(entries=>{
    for (const {target,isIntersecting} of entries) {
      if (isIntersecting&&!target.dataset.mounted) nearby.add(target);
      else nearby.delete(target);
    }
    schedule();
  },{rootMargin:'850px 0px'});
  if(!observer)return window.outlookInlineCharts.mountAll();
  recovered=outlookCompat.onScreen(mounts,nodes=>{
    if(blocked())return;
    for(const node of nodes)if(!node.dataset.mounted)nearby.add(node);
    schedule();
  });
  document.addEventListener('outlook:static',()=>{
    observer.disconnect();scout?.disconnect();nearby.clear();upcoming.clear();
    window.outlookInlineCharts.mountAll();
  },{once:true});
  if (idleAvailable) {
    scout=outlookCompat.watch(entries=>{
      for (const {target,isIntersecting} of entries) {
        if (isIntersecting&&!target.dataset.mounted) upcoming.add(target);
        else upcoming.delete(target);
      }
      warmSoon();
    },{rootMargin:'0px 0px 1800px'});
    window.addEventListener('scroll',()=>{
      lastMotion=performance.now();
      warmed=false;
      warmSoon();
    },{passive:true});
  }
  function observePending(){
    for(const node of mounts)if(!node.dataset.mounted){
      observer.observe(node);
      scout?.observe(node);
    }
  }
  // Card printing temporarily changes the viewport to one sheet. Observing
  // that transient viewport can insert chart footnotes during print cleanup.
  window.outlookInlineCharts.suspend=()=>{
    paused++;
    observer.disconnect();
    nearby.clear();
    scout?.disconnect();
    upcoming.clear();
    let released=false;
    return ()=>{
      if(released)return;
      released=true;
      if(--paused===0)observePending();
    };
  };
  observePending();
}

function mountQuarters(japan) {
  const select=$('select',japan);
  const quarters=$$('[data-quarter]',japan);
  select.closest('label').hidden=false;
  function showQuarter() {
    for (const quarter of quarters) quarter.hidden=quarter.dataset.quarter!==select.value;
  }
  select.addEventListener('change',showQuarter);
  showQuarter();
}

function mountHedgeComparison(figure) {
  const control=$('.twd-hedge-controls',figure);
  const field=$('input[type=range]',control);
  const output=$('output',control);
  const cells=$$('[data-fx-return]',figure);
  const bondReturn=Number(figure.dataset.bondReturn);
  control.hidden=false;
  $('.twd-fixed-cost',figure).hidden=true;
  field.addEventListener('input',()=>{
    const cost=field.valueAsNumber;
    output.value=cost.toFixed(2)+'%';
    field.setAttribute('aria-valuetext',output.value);
    for (const cell of cells) {
      const {total:result}=twdReturn(bondReturn,Number(cell.dataset.fxReturn),Number(cell.dataset.hedge),cost);
      const display=Number(result.toFixed(2));
      cell.dataset.negative=String(display<0);
      cell.textContent=(display>=0?'+':'')+display.toFixed(2)+'%';
    }
  });
}

function mountNavigation() {
  const toc=$('#toc'), toggle=$('.mobile-nav');
  // The rail lists 本期重點, the eight chapters (each with its subsections), 數據與工具 (its parts) and 研究原文. The
  // current section's link is aria-current="location"; its current subsection is aria-current="true".
  const items=$$('a',toc), sections=$$('main > section');
  const chapterLinks=items.filter(link=>!link.classList.contains('toc-sub'));
  const groups=new Map(sections.map(section=>{
    const link=chapterLinks.find(item=>item.hash==='#'+section.id);
    const group=link?.closest('.toc-chapter');
    const subs=group?$$('.toc-sub',group).map(item=>[item,document.getElementById(item.hash.slice(1))]).filter(([,target])=>target):[];
    return [section,{link,group,subs}];
  }));
  const mast=$('.mast'), rail=$('.rail'), actions=$('.mast-actions'), topLink=$('.back-to-top');
  const compact=matchMedia('(max-width: 900px)');
  const row=document.createElement('div');
  row.className='mobile-rail-row';
  rail.prepend(row);
  topLink.setAttribute('aria-label','回到頂端');
  function placeNavigation() {
    if (compact.matches) {
      row.append(toggle,actions);
      toc.append(topLink);
    } else {
      rail.insertBefore(toggle,row);
      mast.append(actions);
      document.body.append(topLink);
    }
  }
  compact.addEventListener('change',placeNavigation);
  placeNavigation();
  topLink.addEventListener('click',()=>{if (compact.matches) close();});
  const chromeHeight=()=>compact.matches?row.offsetHeight:mast.offsetHeight;
  function close() {
    toggle.setAttribute('aria-expanded','false');
    toc.classList.remove('open');
  }
  toggle.addEventListener('click',()=>{
    const open=!toc.classList.contains('open');
    if (!open) return close();
    toggle.setAttribute('aria-expanded','true');
    const headerTop=Math.max(0,row.getBoundingClientRect().top);
    toc.style.setProperty('--rail-offset',headerTop+'px');
    toc.classList.add('open');
    toc.scrollTop=0;
  });
  toggle.addEventListener('keydown',event=>{
    if (event.key==='Escape') close();
    if (event.key==='ArrowDown') {
      event.preventDefault();
      if (!toc.classList.contains('open')) toggle.click();
      items[0].focus();
    }
  });
  row.addEventListener('click',event=>{if (event.target.closest('.mast-actions')) close();});
  toc.addEventListener('keydown',event=>{if(event.key==='Escape'){close();toggle.focus();}});
  items.forEach(a=>a.addEventListener('click',close));
  const position=$('#position'), depthLinks=new Map($$('.depth a').map(item=>[item.dataset.view,item]));
  // A direct fragment can start below the static, pre-JS overview marker.
  // Initialise from the markup so only one current chapter survives.
  let previousLink=$('a[aria-current="location"]',toc), previousSub, previousGroup, previousDepth=$('.depth a[aria-current]');
  let dirty=true, chapterTops, offset, halfViewport, subSection, subTops;
  function location() {
    const y=scrollY;
    if (dirty) {
      chapterTops=sections.map(section=>section.getBoundingClientRect().top+y);
      offset=chromeHeight()+24;
      halfViewport=innerHeight/2;
      subSection=null;
      dirty=false;
    }
    const line=y+offset;
    const section=sections[Math.max(0,outlookCompat.lastIndex(chapterTops,top=>top<=line))];
    const {link,group,subs=[]}=groups.get(section)||{};
    if (section!==subSection) {
      subSection=section;
      subTops=subs.map(([,target])=>target.getBoundingClientRect().top+y);
    }
    const current=subs[outlookCompat.lastIndex(subTops,top=>top<=line+8)]?.[0];
    if (link!==previousLink) {
      previousLink?.removeAttribute('aria-current');
      link?.setAttribute('aria-current','location');
      previousLink=link;
      // Write source text only when the current chapter changes so the translated position label can stay in place.
      if (link) position.textContent=window.outlookI18n?.sourceContent(link) ?? link.textContent;
    }
    if (current!==previousSub) {
      previousSub?.removeAttribute('aria-current');
      current?.setAttribute('aria-current','true');
      previousSub=current;
    }
    if (group!==previousGroup) {
      previousGroup?.classList.remove('is-current');
      group?.classList.add('is-current');
      previousGroup=group;
    }
    const hideTop=y<=halfViewport;
    if (topLink.hidden!==hideTop) topLink.hidden=hideTop;
    const depth=depthLinks.get(section.dataset.depth);
    if (depth!==previousDepth) {
      previousDepth?.removeAttribute('aria-current');
      depth?.setAttribute('aria-current','true');
      previousDepth=depth;
    }
  }
  let navTimer=0;
  function onScroll() {
    if (navTimer) return;
    // A scroll offset read can flush layout when the nearby chart just changed.
    navTimer=setTimeout(()=>{navTimer=0;location();},80);
  }
  function invalidate() { dirty=true; onScroll(); }
  addEventListener('scroll',onScroll,{passive:true});
  addEventListener('resize',invalidate,{passive:true});
  compact.addEventListener('change',invalidate);
  document.addEventListener('outlook:language',invalidate);
  document.addEventListener('toggle',invalidate,true);
  if (typeof ResizeObserver==='function') {
    const resize=outlookCompat.observeSize(invalidate);
    for (const node of [document.body,mast,row,...sections]) resize.observe(node);
  }
  // The first resize delivery carries the post-translation geometry.
  // Do not force a document-wide layout while the appendix is assembling.
  requestAnimationFrame(()=>{if(dirty)location();});
}

function mountJpmMatrix() {
  const details=$('#jpm-matrix');
  const root=$('#jpm-matrix-controls',details);
  const views=['報酬與波動率','相關係數'];
  const categories=['全資產','固定收益與通膨','股票與多資產','另類資產'];
  const currencies=Object.keys(report.jpmMatrices);
  const fields=[
    ['compound','2027 版複利 %'],['arithmetic','2027 版算術 %'],
    ['volatility','年化波動率 %'],['priorCompound','2026 版複利 %']
  ];
  root.innerHTML='<div class="controls matrix-controls">'
    +'<label>幣別 <select aria-label="JPM 矩陣幣別" class="matrix-currency">'+options(currencies)+'</select></label>'
    +'<label>數值 <select aria-label="JPM 矩陣檢視" class="matrix-view">'+options(views)+'</select></label>'
    +'<label>分組 <select aria-label="JPM 矩陣資產類別" class="matrix-category">'+options(categories)+'</select></label>'
    +'<label class="matrix-anchor-label" hidden>基準資產 <select aria-label="JPM 相關係數基準資產" class="matrix-anchor"></select></label>'
    +'<label>搜尋資產 <input class="matrix-search" type="search" aria-label="JPM 矩陣搜尋資產" placeholder="如 Aggregate"></label>'
    +'</div><p class="plot-note matrix-status" aria-live="polite"></p><div class="matrix-results"></div>'
    +'<div class="matrix-cite"></div>';
  const currency=$('.matrix-currency',root), view=$('.matrix-view',root);
  const category=$('.matrix-category',root), anchor=$('.matrix-anchor',root), search=$('.matrix-search',root);
  const results=$('.matrix-results',root);
  const rows=()=>report.jpmMatrices[currency.value].rows;
  const anchorByCurrency={EUR:'Euro Government Bonds',GBP:'UK Gilts'};
  const correlation=(assets,i,j)=>assets[Math.max(i,j)].corr[Math.min(i,j)];

  function update() {
    const data=rows();
    const correlationView=view.value===views[1];
    $('.matrix-anchor-label',root).hidden=!correlationView;
    results.classList.toggle('matrix-correlation',correlationView);
    const terms=search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const selected=data.map((row,index)=>({row,index})).filter(({row})=>
      (category.value===categories[0]||row.category===category.value)&&terms.every(term=>row.asset.toLowerCase().includes(term)));
    $('.matrix-status',root).textContent=currency.value+' · '+selected.length+' / '+data.length+' 個資產列 · 10–15 年期假設';
    const i=data.findIndex(row=>row.asset===anchor.value);
    const headers=correlationView?['配對資產','類別','相關係數']:['資產','類別',...fields.map(field=>field[1])];
    const content=selected.map(({row,index})=>{
      if (!correlationView) return [row.asset,row.category,...fields.map(([key])=>row[key])];
      return [row.asset,row.category,{text:correlation(data,i,index).toFixed(2),number:true}];
    });
    results.innerHTML=content.length?table(headers,content,'JPM '+currency.value+' 矩陣'):
      '<p class="empty">目前沒有相符的資產。</p>';
  }

  function switchCurrency() {
    anchor.innerHTML=options(rows().map(row=>row.asset));
    anchor.value=anchorByCurrency[currency.value];
    const source=getSource('JPM-'+currency.value);
    const [first,last]=report.jpmMatrices[currency.value].pages;
    $('.matrix-cite',root).innerHTML='<p class="plot-note">'+link(source.url,'原表第 '+first+' 頁')+' · '
      +link(source.url.replace(/#page=\d+$/,'#page='+last),'續表第 '+last+' 頁')
      +' · 相關係數沿用原表兩位小數，對稱格以原三角矩陣對映。</p>';
    update();
  }

  category.value=categories[1];
  currency.addEventListener('change',switchCurrency);
  [view,category,anchor].forEach(control=>control.addEventListener('change',update));
  search.addEventListener('input',update);
  document.addEventListener('click',event=>{
    const related=event.target.closest('[data-open-matrix]');
    if (!related||event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
    if (related.dataset.openMatrix) currency.value=related.dataset.openMatrix;
    details.open=true;
    switchCurrency();
  });
  switchCurrency();
}

function mountPlates() {
  const dialog=$('#plate-viewer'), img=$('img',dialog), zoom=$('.zoom-button',dialog);
  let trigger;
  for (const button of $$('.plate-open')) {
    button.addEventListener('click',()=>{
      trigger=button;
      const data=report.figures[button.dataset.figure];
      img.dataset.evidenceImage=button.dataset.figure;
      img.src=$('img',button).getAttribute('src');
      img.alt=data.title;
      $('#viewer-title',dialog).textContent=data.title;
      $('.viewer-caption',dialog).textContent=data.caption;
      zoom.setAttribute('aria-pressed','false');
      zoom.textContent='原始尺寸';
      dialog.classList.remove('native-size');
      outlookCompat.openDialog(dialog);
      $('.viewer-scroll',dialog).scrollTo(0,0);
    });
  }
  zoom.addEventListener('click',()=>{
    const native=dialog.classList.toggle('native-size');
    zoom.setAttribute('aria-pressed',String(native));
    zoom.textContent=native?'符合視窗':'原始尺寸';
  });
  $('.close-viewer',dialog).addEventListener('click',()=>dialog.close());
  dialog.addEventListener('close',()=>trigger?.focus({preventScroll:true}));
}

/* Index one quarterly view at a time. Existing values & change formulas stay
   in renderTrend. The live lens neither rewrites the source board nor changes
   the membership or order of any data rows. */
const trendTransitions = new WeakMap();
const trendMotion = matchMedia('(prefers-reduced-motion: reduce)');
const trendEntries = outlookCompat.watch(items=>{
  for(const {target,isIntersecting} of items){
    if(!isIntersecting)continue;
    trendEntries.unobserve(target);
    if(trendMotion.matches || !target.animate)continue;
    const band=target.querySelector('.distribution-band');
    const marks=target.querySelectorAll('[data-center] path,[data-center] .data-mark');
    // Keep SVG geometry (including hit targets) intact. Animated clip paths
    // on individual marks were unstable on rapid return to a previous chart.
    const reveal=(node,from,duration,delay=0)=>outlookCompat.effect(node,
      [{opacity:from},{opacity:1}],
      {duration,delay,fill:'backwards',easing:'cubic-bezier(.22,.58,.25,1)'});
    reveal(band,.42,320);
    for(const node of marks){
      const x=Number(node.getAttribute('cx'));
      reveal(node,.52,245,Number.isFinite(x)?Math.min(145,x*.29):0);
    }
  }
},{rootMargin:'0px 0px -8% 0px'});
function attachTrendReading(plot, trend) {
  const frame=plot.querySelector('.line-frame'), board=plot.querySelector(':scope > .stat-board');
  const old=trendTransitions.get(plot);
  if(old?.root)trendEntries?.unobserve(old.root);
  if(!frame || !board || trend.solo || trend.picked.length || trend.firms.length){
    trendTransitions.delete(plot);return;
  }
  const path=frame.querySelector('[data-center="median"]>path');
  const strip=frame.querySelector('.distribution-band>path');
  const hits=[...frame.querySelectorAll('.plot-hit-area')];
  if(!path || !hits.length)return;
  const d = path.getAttribute('d'), band = strip?.getAttribute('d'), prior=old?.d;
  const dots=[...frame.querySelectorAll('[data-center="median"]>circle')];
  const geometry=[...frame.querySelectorAll('[data-center]>path,.distribution-band>path')];
  const coords=geometry.map(node=>node.getAttribute('d'));
  trendTransitions.set(plot,{root:frame,d,band,coords,ys:dots.map(dot=>+dot.getAttribute('cy'))});
  if(prior&&prior!==d&&!trendMotion.matches && old.coords.length===geometry.length && old.ys.length===dots.length){
    // Interpolating like-for-like paths keeps missing quarters as gaps. The
    // y-axis is remeasured for the new duration or currency on every change.
    const options={duration:395,easing:'cubic-bezier(.18,.67,.24,1)'};
    if(globalThis.CSS?.supports('d','path("M0 0L1 1")')){
      geometry.forEach((node,i)=>{
        if(coords[i].replace(/[^MLZ]/g,'')!==old.coords[i].replace(/[^MLZ]/g,''))return;
        outlookCompat.effect(node,[{d:'path("'+old.coords[i]+'")'},{d:'path("'+coords[i]+'")'}],options);
      });
      dots.forEach((dot,i)=>{
        const delta=old.ys[i]-Number(dot.getAttribute('cy'));
        outlookCompat.effect(dot,[{transform:'translateY('+delta+'px)'},{transform:'none'}],options);
      });
    }
  }else if(!prior)trendEntries?.observe(frame);
  frame.classList.add('has-lens');
  const countNode=board.querySelector('.stat-count b');
  if(countNode && board.dataset.count)countNode.dataset.short=board.dataset.count;
  const svg=frame.querySelector('.line-plot svg');
  const labels=trend.labels, items=trend.stats;
  const guide=svg.querySelector('.plot-guide');
  const notice=document.createElement('div');
  notice.className='period-lens';notice.setAttribute('data-i18n-skip','');
  notice.hidden=true;board.append(notice);
  const legend=frame.querySelector('.plot-legend');
  const menu=document.createElement('div');
  menu.className='period-menu';menu.setAttribute('data-i18n-skip','');
  const pills=[];
  const other=frame.querySelector('.plot-excluded');
  const toggle=document.createElement('button');
  const tr=(zh,en)=>document.documentElement.lang==='en'?en:zh;
  const side=plot.closest('.lead-exhibit')?.querySelector('.lead-reading');
  let focus=trend.focus, locked=false;
  const sourceLabel=i=>trend.curve?labels[i]:String(labels[i]).replace(/^(\d{4})Q/,'$1 Q');
  const moment=i=>trend.curve?labels[i]:String(labels[i]).replace(/^2027Q/,'Q').replace(/^2026Q/,'26Q');
  const translateName=s=>window.outlookI18n?.text(s)??s;
  const formatValue=v=>translateName(trend.value(v));
  const activate=(index,mirrored=false)=>{
    if(index<0||!items[index]?.count)return;
    if(index===focus&&!notice.hidden && notice.dataset.lang===document.documentElement.lang&&!mirrored)return;
    focus=index;
    showMatchedPath(side,trend,index);
    const state=items[index];
    const heading=sourceLabel(index);
    let names=['中位數','平均','最低','最高','機構數'];
    if(document.documentElement.lang==='en')names=['Median','Mean','Low','High','Teams'];
    const values=[state.median,state.mean,state.min,state.max].map(formatValue).concat([String(state.count)]);
    const details=trend.points[index];
    const firms=v=>{
      const group=details.filter(r=>r.value===v);
      return group.length?translateName(group[0].institution)+(group.length>1?' +'+(group.length-1):''):'';
    };
    notice.dataset.lang=document.documentElement.lang;
    notice.innerHTML='<div class="lens-h"><strong>'+escapeHtml(heading)+'</strong><span>'+
      tr(trend.curve?'殖利率曲線':'季度分布',trend.curve?'Yield curve':'Forecast range')+'</span></div><div class="stat-cells">'+
      names.map((name,i)=>'<div class="stat-cell"><span>'+name+'</span><b>'+escapeHtml(values[i])+'</b>'+
      ([2,3].includes(i)?'<small>'+escapeHtml(firms(i===2?state.min:state.max))+'</small>':'')+'</div>').join('')+'</div>';
    notice.hidden=false;board.classList.add('reading-period');
    pills.forEach((p,i)=>p.setAttribute('aria-pressed',String(i===index)));
    const indexInHits=items.slice(0,index).filter(s=>s.count).length;
    const x=hits[indexInHits]?.dataset.guideX;
    if(x && guide){
      guide.setAttribute('x1',x);guide.setAttribute('x2',x);guide.removeAttribute('hidden');
    }
    dots.forEach(dot=>dot.classList.toggle('point-current',dot.dataset.guideX===x));
  };
  function reset(){
    showMatchedPath(side,trend,trend.focus);
    locked=false;notice.hidden=true;focus=trend.focus;board.classList.remove('reading-period');
    pills.forEach(p=>p.setAttribute('aria-pressed','false'));
    dots.forEach(dot=>dot.classList.remove('point-current'));guide?.setAttribute('hidden','');
  }
  function pin(i){
    if(locked && focus===i){reset();return;}
    locked=true;activate(i,true);
  }
  const picker=document.createElement('div');picker.className='period-lane';
  picker.setAttribute('role','group');menu.append(picker);
  labels.forEach((label,i)=>{
    const p=document.createElement('button');p.type='button';p.disabled=!items[i]?.count;
    p.textContent=moment(i);p.setAttribute('aria-pressed','false');
    p.addEventListener('click',()=>{
      // WebKit leaves a clicked button unfocused on macOS. A subsequent
      // arrow key should move the selected period, not the entire document.
      p.focus({preventScroll:true});
      pin(i);
    });
    p.addEventListener('keydown',e=>{
      if(e.key==='Escape'){reset();return;}
      if(e.key!=='ArrowRight'&&e.key!=='ArrowLeft')return;
      e.preventDefault();
      const candidates=pills.filter(q=>!q.disabled), size=candidates.length;
      const next=candidates[(candidates.indexOf(p)+size+(e.key==='ArrowRight'?1:-1))%size];
      next.focus({preventScroll:true});locked=true;activate(pills.indexOf(next),true);
    });pills.push(p);picker.append(p);
  });
  function localize(){
    picker.setAttribute('aria-label',tr(trend.curve?'選擇比較期限':'選擇比較季度',trend.curve?'Select tenor':'Select quarter'));
    pills.forEach((b,i)=>b.setAttribute('aria-label',sourceLabel(i)+' · '+(items[i].count?formatValue(items[i].median):'—')));
    toggle.textContent=tr('其他觀測','Other points');
    toggle.setAttribute('aria-label',toggle.textContent);
    if(!notice.hidden)activate(focus,true);
  }
  if(other){
    toggle.type='button';toggle.className='more-points';
    const extra=plot.dataset.showOther==='true';
    const set=value=>{
      toggle.setAttribute('aria-pressed',String(value));plot.dataset.showOther=String(value);
      frame.classList.toggle('other-points',value);
      other.setAttribute('aria-hidden',String(!value));
      other.querySelectorAll('[tabindex]').forEach(mark=>mark.setAttribute('tabindex',value?'0':'-1'));
    };
    set(extra);toggle.addEventListener('click',()=>set(!frame.classList.contains('other-points')));
    menu.append(toggle);
  }
  frame.append(menu);
  function track(e){
    if(locked || e.pointerType==='touch')return;
    // WebKit dispatches pointermove at a stationary cursor as content scrolls
    // underneath it. Keep the last-quarter default until the pointer moves.
    if(e.type==='pointermove' && !e.movementX && !e.movementY)return;
    const x=e.target.closest('[data-guide-x]')?.dataset.guideX;
    if(x!=null){
      let n=hits.findIndex(hit=>hit.dataset.guideX===x);
      if(n<0)return;
      activate(items.findIndex(item=>item?.count&&n--===0));
    }
  }
  svg.addEventListener('pointermove',track);svg.addEventListener('focusin',track);
  svg.addEventListener('pointerleave',()=>{if(!locked)reset();else activate(focus,true);});
  svg.addEventListener('focusout',()=>{if(!locked)reset();});
  frame.addEventListener('keydown',e=>{if(e.key==='Escape')reset();});
  frame.relabelTrend=localize;localize();
}
document.addEventListener('outlook:language',()=>{
  document.querySelectorAll('.has-lens').forEach(f=>f.relabelTrend?.());
});

/* A change in a median mixes two effects: the forecasts and who is in
   the sample. Pair only adjacent, directly dated quarters from one release. */
function comparisonPairs(trend, index) {
  const a = Math.max(0,index-1), b=a+1;
  if (!trend || trend.curve || !trend.points[b]) return null;
  const quarter = period=> {
    const m=/^(\d{4})Q([1-4])$/.exec(period);
    return m?Number(m[1])*4+Number(m[2]):null;
  };
  const first=quarter(trend.labels[a]), second=quarter(trend.labels[b]);
  if (first===null || second-first!==1) return null;
  const earlier=new Map(trend.points[a].map(p=>[p.institution,p]));
  const pairs=[];
  for(const end of trend.points[b]){
    const start=earlier.get(end.institution);
    if(!start || start.source!==end.source || start.scope!==end.scope ||
        start.period!==trend.labels[a] || end.period!==trend.labels[b]) continue;
    const delta=Math.round((end.value-start.value)*1e7)/1e7;
    pairs.push({team:end.institution,start:start.value,end:end.value,delta});
  }
  if(!pairs.length) return null;
  pairs.sort((a,b)=>a.delta-b.delta||a.team.localeCompare(b.team));
  const mid=Math.floor(pairs.length/2);
  const change=(pairs[mid].delta+pairs[Math.floor((pairs.length-1)/2)].delta)/2;
  return {from:trend.labels[a],to:trend.labels[b],pairs,change,
    down:pairs.filter(p=>p.delta<0).length,flat:pairs.filter(p=>p.delta===0).length,up:pairs.filter(p=>p.delta>0).length};
}
function showMatchedPath(reading, trend, index, mode){
  if(!reading)return;
  showYieldAnchors(reading,trend,index,mode);
  const old=reading.querySelector('.matched-path');
  if(!trend||trend.solo||trend.firms.length||trend.picked.length||mode==='table'){
    old?.remove();return;
  }
  const matched=comparisonPairs(trend,index);
  if(!matched || matched.pairs.length<2){old?.remove();return;}
  const {from,to,pairs,change,down,flat,up}=matched;
  const zh=document.documentElement.lang!=='en', tr=(s,t)=>zh?s:t;
  const code=from+'|'+to+'|'+document.documentElement.lang;
  if(old?.dataset.reading===code && old.sourceTrend===trend)return;
  const node=old||document.createElement('div');
  node.className='matched-path';node.setAttribute('data-i18n-skip','');node.dataset.reading=code;
  node.dataset.pairs=pairs.length;node.dataset.change=change;node.sourceTrend=trend;
  const q=p=>p.replace(/^20(\d\d)Q/,'$1Q');
  const group=[down,flat,up], names=tr(['下行','持平','上行'],['Lower','Flat','Higher']);
  const unit=trend.unit, bps=unit==='%'||unit==='bp';
  const signed=v=>{
    const n=unit==='%' ? 100*v : v;
    return (n>0?'+':n<0?'−':'')+Math.abs(n).toLocaleString('en-US',{maximumFractionDigits:bps?2:5})+(bps?' bp':'');
  };
  const value=v=>window.outlookI18n?.text(trend.value(v))||trend.value(v);
  const compact=(str)=>escapeHtml(window.outlookI18n?.text(str)??str);
  const heading=tr('同一批機構的預測變化','Matched forecasts');
  const description=tr('只比較同一份報告內相鄰兩季的預測，逐家相減後取中位數。','Median of each team’s change between consecutive quarters in the same release.');
  const controls=tr('查看配對明細','See paired values');
  const wasOpen=old?.querySelector('details')?.open;
  // A physical cell per team avoids the partial extra marks that repeated
  // masks can paint when a group has a fractional pixel width.
  const cells=group.map((n,i)=>('<i data-move="'+['down','flat','up'][i]+'"></i>').repeat(n)).join('');
  node.innerHTML='<div class="paired-title"><strong>'+heading+'</strong><span>'+q(from)+' → '+q(to)+'</span></div>'+
    '<div class="paired-result"><b>'+signed(change)+'</b><span>'+tr('變動中位數 · '+pairs.length+' 家','Median change · '+pairs.length+' teams')+'</span></div>'+
    '<div class="paired-track" aria-hidden="true" style="--teams:'+pairs.length+'">'+cells+'</div>'+
    '<div class="paired-counts">'+group.map((n,i)=>'<span>'+names[i]+' <b>'+n+'</b></span>').join('')+'</div>'+
    '<p>'+description+'</p><details'+(wasOpen?' open':'')+'><summary>'+controls+'</summary><div class="paired-scroll"><table><thead><tr>'+
    [tr('機構','Team'),q(from),q(to),'Δ'].map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+
    '</tbody></table></div></details>';
  const detail=node.querySelector('details');
  function populate(){
    if (!detail.open || detail.querySelector('tbody tr'))return;
    detail.querySelector('tbody').innerHTML=pairs.map(p=>'<tr><td>'+compact(p.team)+'</td><td>'+escapeHtml(value(p.start))+'</td><td>'+escapeHtml(value(p.end))+'</td><td>'+signed(p.delta)+'</td></tr>').join('');
  }
  detail.addEventListener('toggle',populate);populate();
  if(!old)reading.appendChild(node);
}

/* Rates and policy share a question: is a forecast high or low relative to a
   named alternative? This compact ruler follows the selected quarter. */
function showYieldAnchors(reading, trend, index, mode){
  const fed=reading.closest('#macro'),ust=reading.closest('#rates');
  if(!fed&&!ust)return;
  const prior=reading.querySelector('.yield-anchors');
  if(!trend||trend.solo||trend.firms.length||trend.picked.length||mode==='table'||trend.curve||
      !/^2027Q[1-4]$/.test(trend.labels[index])){prior?.remove();return;}
  const n=report.narrative,ex=n.executive,ref=n.market,forward=ref.forward;
  const q=Number(trend.labels[index].slice(-1)),tr=(zh,en)=>document.documentElement.lang==='en'?en:zh;
  const key=String(trend.metric).match(/ust-(\d+y)-path/i)?.[1]?.toUpperCase()||reading.dataset.view;
  const i=['2Y','5Y','10Y','30Y'].indexOf(key);
  if(!fed&&i<0){prior?.remove();return;}
  const id=trend.labels[index]+'|'+document.documentElement.lang;
  if(prior?.dataset.label===id&&prior.info===trend)return;
  const changes=trend.points[index].filter(p=>{
    const known=ex.vintage[p.source],published=report.sources[p.source]?.date||'';
    return p.period===trend.labels[index]&&p.scope==='endpoint'&&Number.isFinite(p.value)&&
      (known?known.class==='after':/^\d{4}-\d{2}-\d{2}$/.test(published)&&published>ex.decision);
  }).sort((a,b)=>a.value-b.value);
  const node=prior||document.createElement('section');
  node.className='yield-anchors';node.dataset.label=id;node.setAttribute('data-i18n-skip','');
  node.info=trend;
  const short=s=>s.slice(5).replace('-','/');
  const fmt=v=>v.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:4})+'%';
  const shift=v=>{const bp=Math.round(v*1000)/10;
    return (bp>0?'+':bp<0?'−':'')+Math.abs(bp)+' bp';};
  const all=trend.stats[index],median=all.median,mid=Math.floor(changes.length/2);
  const recent=changes.length>=2?(changes[mid].value+changes[(changes.length-1)>>1].value)/2:null;
  const spot=fed?ex.current:ref.par[i],fwd=fed?(q===4?ex.sepCeiling:undefined):forward.levels[key]?.[q-1];
  const alt=tr('會後','Post-FOMC');
  const market=fed?tr('決議上限','Fed ceiling'):tr(short(ref.date)+' 美債',short(ref.date)+' UST');
  const priceLabel=fed?tr('點陣圖上限','SEP ceiling'):tr(short(forward.date)+' 遠期',short(forward.date)+' fwd');
  const rows=[[tr('全部','All'),median,all.count,'pool']];
  if(recent!==null)rows.push([alt,recent,changes.length,'recent']);
  rows.push([market,spot,'','spot']);
  if(Number.isFinite(fwd))rows.push([priceLabel,fwd,'','other']);
  const amounts=rows.map(r=>r[1]);
  const lo=Math.min(...amounts)-.08,hi=Math.max(...amounts)+.08;
  const place=v=>((v-lo)/(hi-lo)*100).toFixed(2)+'%';
  const diff=Number.isFinite(fwd)?median-fwd:median-spot;
  const caption=fed?(q===4?tr('全體相對點陣圖','All vs SEP'):tr('全體相對會後上限','All vs current ceiling')):
    (Number.isFinite(fwd)?tr('全體相對遠期','All vs forward'):tr('全體相對市場','All vs market'));
  const text=tr('本季預測對照','Forecast comparisons');
  const note=fed?
    tr('各組皆按上限比較。會後樣本只納入決議後公布、可確認為期末的預測。中位數可以落在兩個目標之間。',
      'All entries use the upper bound. The post-meeting cut includes explicit period-end calls only. Its median may fall between rate targets.'):
    tr('會後樣本取決議後刊出的季末預測。市場列為財政部當日公債殖利率，遠期列採報告所引市場報價。差距不等於持有報酬。',
      'Post-meeting medians use explicit quarter-end forecasts. Market rows use Treasury par yields and the published forward quotes. Gaps do not imply holding returns.');
  const link=(url,name)=>/^https?:\/\//.test(url||'')?`<a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer">${escapeHtml(name)} ↗</a>`:escapeHtml(name);
  const priorOpen=prior?.querySelector('details')?.open,scroll=prior?.querySelector('.anchor-links')?.scrollTop||0;
  const names=changes.map(p=>{
    const rec=report.sources[p.source],name=window.outlookI18n?.text(p.institution)||p.institution;
    return `<div>${link(rec?.url,name)} <span>${(rec?.date||'').slice(5).replace('-','/')}</span> <b>${fmt(p.value)}</b></div>`;
  }).join('');
  // Make the low-end FX desk assumption visible alongside the population
  // check, without dropping it from the cross-institution outlook.
  const original=fed?link(report.sources['FED-SEP-202612']?.url,'Fed · SEP, Fig. 2'):
    link(ref.source,'US Treasury')+(Number.isFinite(fwd)?' · '+link(forward.url,'UniCredit · fwd'):'');
  let assumption='';
  if(q===4){
    const metric=report.consensus.find(m=>m.key===(fed?'fed':'ust-'+String(key).toLowerCase()));
    const rows=metric?.observations||[];
    const isAnchor=r=>r.rawBasis?.includes('利率假設')||r.basis?.includes('利率假設');
    const assumptions=rows.filter(isAnchor);
    const base=rows.filter(r=>!isAnchor(r)).map(r=>r.value).sort((a,b)=>a-b);
    if(assumptions.length&&base.length){
      const rate=(base[base.length>>1]+base[(base.length-1)>>1])/2;
      const names=assumptions.map(r=>link(report.sources[r.source]?.url,(window.outlookI18n?.text(r.institution)||r.institution)+' '+fmt(r.value))).join(', ');
      assumption=`<p>${tr(`全體含外匯報告利率假設 ${names}。排除後 ${base.length} 組的中位數為 ${fmt(rate)}，最低 ${fmt(base[0])}。`,
            `The full set includes assumptions from FX research (${names}). Excluding them leaves ${base.length} calls, a median of ${fmt(rate)} and a low of ${fmt(base[0])}.`)}</p>`;
    }
  }
  node.innerHTML=`<div class="anchor-heading"><strong>${fed?'Fed':key} · Q${q}</strong>
      <span>${caption} <b>${shift(diff)}</b></span></div>
    <div class="anchor-ruler" role="group" aria-label="${text}">${rows.map(([label,v,count,mark])=>
      `<div data-anchor="${mark}"><span>${label}${count?` <small>${count}</small>`:''}</span>
        <i aria-hidden="true" style="--pos:${place(v)};--base:${place(median)}"></i><b>${fmt(v)}</b></div>`).join('')}</div>
    <details><summary>${tr('比對會後預測與市場基準','Check post-meeting calls and benchmarks')}</summary>
       <div class="anchor-links" tabindex="0"><p>${note}</p>${assumption}<p>${original}</p>${names}</div></details>`;
  if(priorOpen){node.querySelector('details').open=true;node.querySelector('.anchor-links').scrollTop=scroll;}
  if(!prior)reading.insertBefore(node,reading.querySelector('.matched-path'));
}


/* Cross-institution overview. The component also runs in the standalone prototype. */
(function (global) {
  'use strict';

  const FOCUS_KEYS = ['fed', 'ust-2y', 'ust-10y', 'ust-30y', 'eur-usd', 'usd-jpy', 'usd-twd', 'us-gdp'];
  const TYPE_LABEL = {'sell-side': '賣方研究', 'asset-manager': '資產管理', 'wealth-cio': '財富管理',
    independent: '獨立研究', official: '官方', rating: '評等', other: '其他'};
  const TYPE_FALLBACK = Object.fromEntries([
    ...['ANZ', 'BNP Paribas Global Markets', 'Barclays', 'GS', 'KBC', 'MS', 'Mizuho', 'NAB', 'RBC Capital Markets', 'SocGen'].map(n => [n, 'sell-side']),
    ...['RSM', '大和總研', '日本總研', '農林中金總研'].map(n => [n, 'independent']), ['S&P', 'rating'], ['S&P Ratings', 'rating'],
  ]);
  // Position insertion order is the reading order, from cool to warm on direction questions.
  const STANCE = {"fed": {"title": "Fed 路徑", "positions": {"cut": ["cool", "年內轉降", "年底前轉降（含先升後降）"], "hold": ["neutral", "持平"], "once": ["warm-light", "再升一次"], "multi": ["warm", "再升兩次以上"]}, "overviewTitle": "Fed 路徑", "overviewSegments": {"multi": "2+ ·"}, "overviewPositions": {"cut": "年內轉降", "hold": "持平", "once": "再升一次", "multi": "再升兩次以上"}}, "duration": {"title": "存續期間", "positions": {"long": ["cool", "偏長"], "middle": ["neutral", "中段"], "short": ["warm", "偏短"]}, "overviewTitle": "存續期間", "overviewPositions": {"long": "偏長", "short": "偏短"}}, "curve": {"title": "曲線", "positions": {"flat": ["cool", "偏平"], "relative": ["neutral", "相對價值"], "steep": ["warm", "偏陡"]}, "overviewTitle": "曲線", "overviewPositions": {"steep": "偏陡", "flat": "偏平", "relative": "相對價值"}}, "us-macro": {"title": "美國總經", "positions": {"slow": ["cool", "放緩"], "soft": ["neutral", "軟著陸"], "hot": ["warm", "通膨偏熱"]}, "overviewTitle": "美國總經", "overviewPositions": {"slow": "放緩", "soft": "軟著陸", "hot": "通膨偏熱"}}, "ai-funding": {"title": "AI 融資", "category": true, "positions": {"supply": ["cat-1", "融資擴張"], "repricing": ["cat-2", "溢酬上升"], "cashflow": ["cat-3", "回報承壓"]}, "overviewTitle": "AI 融資", "overviewPositions": {"supply": "擴張", "repricing": "溢酬", "cashflow": "回報"}}, "ig": {"title": "IG 信用", "positions": {"add": ["cool", "偏多"], "select": ["neutral", "精選"], "reduce": ["warm", "偏空"]}, "overviewTitle": "IG 信用", "overviewPositions": {"select": "精選"}}, "hy": {"title": "高收益債", "positions": {"add": ["cool", "偏多"], "select": ["neutral", "精選"], "reduce": ["warm", "偏空"]}, "overviewTitle": "高收益債", "overviewPositions": {"select": "精選"}}, "private": {"title": "私募信用", "positions": {"add": ["cool", "跨市場配置"], "structure": ["neutral", "重視擔保"], "caution": ["warm", "審慎評價"]}, "overviewTitle": "私募信用", "overviewPositions": {"add": "跨市場", "structure": "擔保", "caution": "審慎"}}, "usd-fx": {"title": "美元匯率", "positions": {"down": ["cool", "美元偏弱"], "mixed": ["neutral", "幣別分化"], "up": ["warm", "美元偏強"]}, "overviewTitle": "美元匯率", "overviewPositions": {"down": "美元弱", "mixed": "幣別分化", "up": "美元偏強"}}, "europe": {"title": "歐洲與英國", "positions": {"cut": ["cool", "轉降"], "hold": ["neutral", "持平"], "hike": ["warm", "續升"]}, "overviewTitle": "歐英", "overviewPositions": {"cut": "轉降", "hold": "持平", "hike": "續升"}}, "japan": {"title": "日本", "positions": {"slow": ["cool", "緩升"], "base": ["warm-light", "升至 2%"], "fast": ["warm", "升逾 2%"]}, "overviewTitle": "日本", "overviewPositions": {"slow": "緩升", "base": "升至 2%", "fast": "升逾 2%"}}, "em-asia": {"title": "新興與亞洲", "category": true, "positions": {"local": ["cat-1", "本幣債"], "hard": ["cat-2", "外幣債"], "broad": ["cat-3", "整體偏多"], "cautious": ["cat-4", "審慎"]}, "overviewTitle": "新興亞洲", "overviewPositions": {"local": "本幣債", "hard": "外幣債", "broad": "偏多", "cautious": "審慎"}}, "allocation": {"title": "資產配置", "category": true, "positions": {"bonds": ["cat-1", "核心債券"], "balanced": ["cat-2", "分散配置"], "equities": ["cat-3", "偏股票"], "alternatives": ["cat-4", "另類資產"]}, "overviewTitle": "資產配置", "overviewPositions": {"bonds": "核心債", "balanced": "分散", "equities": "偏股票", "alternatives": "另類"}}, "risks": {"title": "尾部風險", "category": true, "positions": {"energy": ["cat-1", "能源地緣"], "fiscal": ["cat-2", "財政供給"], "ai": ["cat-3", "AI 回報"], "policy": ["cat-4", "政策成長"]}, "overviewTitle": "尾部風險", "overviewPositions": {"energy": "地緣", "fiscal": "財政供給", "ai": "AI 回報", "policy": "政策成長"}}};
  const METRIC_THEMES = {
    fed: ['fed'], duration: ['ust-2y', 'ust-5y', 'ust-10y', 'ust-30y'], curve: ['2s10s', '10s30s'],
    ig: ['us-ig-spread', 'us-ig', 'eu-ig-spread', 'eu-ig-net', 'hyperscaler-ig'],
    hy: ['us-hy-spread', 'eu-hy-spread', 'us-hy-default'], 'ai-funding': ['hyperscaler-ig'],
    'usd-fx': ['eur-usd', 'usd-jpy', 'usd-twd', 'usd-cny', 'gbp-usd', 'usd-krw', 'dxy'],
    'us-macro': ['us-gdp', 'core-pce', 'core-pce-q4', 'us-cpi', 'us-unemployment'],
    europe: ['ecb-rate', 'boe-rate', 'bund-10y', 'gilt-10y', 'ea-gdp'],
    japan: ['boj-rate', 'jgb-10y', 'jp-gdp'], 'em-asia': ['cn-gdp', 'tw-gdp', 'usd-krw'], allocation: ['spx'],
  };
  const THEME_NUMBER = {duration: 'ust-10y', 'usd-fx': 'eur-usd'};
  const PAIR = {fed: 'ust-10y', 'ust-2y': 'ust-10y', 'ust-10y': 'ust-30y', 'eur-usd': 'usd-jpy', 'us-gdp': 'fed'};
  const STANCE_PRIORITY = ['fed', 'duration', 'curve', 'ig', 'usd-fx', 'us-macro', 'hy'];
  const SHORT_METRIC = {fed: 'Fed', 'ust-10y': '10Y', 'us-gdp': '美國 GDP'};
  const SHORT_NAME = {'Wells Fargo Economics': 'Wells Fargo Econ.', 'Wells Fargo Investment Institute': 'WFII',
    'BNP Paribas Wealth Management': 'BNP Paribas WM', 'BNP Paribas Global Markets': 'BNP Paribas GM',
    'Franklin Templeton Fixed Income': 'Franklin Templeton FI', 'BlackRock Investment Institute': 'BlackRock II',
    'Morgan Stanley Investment Management': 'Morgan Stanley IM'};
  const PINS_KEY = '2027-outlook-glance-pins';
  const METRIC_KEY = '2027-outlook-glance-metric';
  const SVG = 'http://www.w3.org/2000/svg';

  const REFERENCE_CLASSES = new Set(['official', 'survey', 'market']);
  const rowKey = row => JSON.stringify([row.institution, row.source ?? null, row.period, row.value ?? null, row.low ?? null,
    row.high ?? null, row.scope ?? null, row.basis ?? null]);
  const plotValue = row => Number.isFinite(row?.value) ? row.value
    : Number.isFinite(row?.low) && Number.isFinite(row?.high) ? (row.low + row.high) / 2
    : Number.isFinite(row?.low) ? row.low : Number.isFinite(row?.high) ? row.high : NaN;
  // audit-14: a chart's forecasts all count (one per firm); hollow marks are another observation of a counted firm,
  // another concept group (GDP Q4/Q4), a reference or a non-forecast.
  const COUNT_LEGEND = ['計入統計', '不計入（同機構另一筆、另組統計、參考值或非預測）'];
  // The same rule as comparison_specs.is_conditional_observation (and isScenario in interactive.js).
  const scenarioRow = row => ['rawKind', 'kind', 'scope', 'scenario'].some(field =>
    ['scenario', 'risk scenario', 'ai bust', '條件情境', '風險情境', '壓力情境']
      .includes(String(row[field] || '').trim().toLowerCase().replace(/-/g, ' ')))
    || ['scenario', 'group', 'rawBasis', 'basis'].some(field =>
      /\brisk[ -]scenario\b|\bAI bust\b|條件情境|風險情境|壓力情境/i.test(row[field] || ''));
  const getStored = key => { try { return sessionStorage.getItem(key); } catch { return null; } };
  const store = (key, value) => { try { sessionStorage.setItem(key, value); } catch {} };
  // Rounds half up to `digits`, then drops trailing zeros down to `minDigits` (the metric's min_digits).
  const fmtNumber = (value, digits, minDigits = digits) => new Intl.NumberFormat('en-US', {
    minimumFractionDigits: Math.min(minDigits, digits), maximumFractionDigits: digits,
  }).format(value).replace('-', '−');
  const changesAt = (value, digits) => Math.abs(value - Number(value.toFixed(digits))) > 1e-8;
  const isFX = metric => /^(usd-|eur-usd$|gbp-usd$)/.test(metric.key);
  const pointDelta = metric => /gdp|pce|cpi|unemployment|default/.test(metric.key);

  function precision(metric) {
    const twoPlaces = metric.unit === '%' || /^(eur-usd|gbp-usd|usd-twd|usd-cny)$/.test(metric.key);
    const oneIfFractional = /^(usd-jpy|usd-krw|dxy|spx|brent|wti)$/.test(metric.key);
    const values = [metric.median, ...Object.values(metric.points || {})].filter(Number.isFinite);
    let digits = Math.max(twoPlaces ? 2 : 0, metric.precision ??
      (oneIfFractional && values.some(v => changesAt(v, 0)) ? 1 : 0));
    while (digits < 2 && values.some(v => changesAt(v, digits))) digits++;
    return digits;
  }
  const unitOf = metric => isFX(metric) ? '' : metric.unit || '';
  const suffix = metric => unitOf(metric) === '%' ? '%' : unitOf(metric) ? ' ' + unitOf(metric) : '';
  function fmt(value, metric, unit = true) {
    return Number.isFinite(value) ? fmtNumber(value, metric.digits, metric.minDigits) + (unit ? suffix(metric) : '') : '—';
  }
  function delta(value, metric) {
    const difference = value - metric.median;
    if (Math.abs(difference) < 1e-8) return '與中位數相同';
    const sign = difference > 0 ? '+' : '−';
    const magnitude = Math.abs(difference);
    if (metric.unit === '%' && pointDelta(metric)) return '較中位數 ' + sign + fmtNumber(magnitude, metric.digits, metric.minDigits) + ' 個百分點';
    if (metric.unit === '%' || metric.unit === 'bp') {
      const bp = metric.unit === '%' ? magnitude * 100 : magnitude;
      const digits = changesAt(bp, 0) ? (changesAt(bp, 1) ? 2 : 1) : 0;
      return '較中位數 ' + sign + fmtNumber(bp, digits) + ' bp';
    }
    return '較中位數 ' + sign + fmt(magnitude, metric);
  }
  function shade(value, metric) {
    const span = Math.max(metric.max - metric.median, metric.median - metric.min) || 1;
    const distance = (value - metric.median) / span;
    const tone = Math.abs(distance) < 1e-8 ? 'mid' : distance > 0 ? 'warm' : 'cool';
    const weight = Math.min(1, Math.abs(distance));
    return {ink: 'rgba(var(--' + tone + '), ' + (.63 + .37 * weight) + ')',
      wash: tone === 'mid' ? 'transparent' : 'rgba(var(--' + tone + '), ' + (.065 + .34 * weight) + ')'};
  }

  const renderableChildren = children => children.flat(Infinity).filter(child =>
    child != null && typeof child !== 'boolean' && child !== 0 && !Number.isNaN(child));

  function element(tag, attrs, ...children) {
    const node = document.createElement(tag);
    for (const [key, value] of Object.entries(attrs || {})) {
      if (value == null || value === false) continue;
      if (key === 'text') node.textContent = value;
      else if (key === 'dataset') Object.assign(node.dataset, value);
      else if (key.startsWith('on')) node.addEventListener(key.slice(2), value);
      else node.setAttribute(key, value === true ? '' : value);
    }
    node.append(...renderableChildren(children));
    return node;
  }
  function svg(tag, attrs, ...children) {
    const node = document.createElementNS(SVG, tag);
    for (const [key, value] of Object.entries(attrs || {})) {
      if (value == null) continue;
      if (key === 'text') node.textContent = value;
      else node.setAttribute(key, value);
    }
    node.append(...renderableChildren(children));
    return node;
  }
  const button = (text, onclick, attrs, ...children) => element('button', {type: 'button', text, onclick, ...attrs}, children);
  const group = (label, ...children) => element('div', {class: 'g-seg', role: 'group', 'aria-label': label}, children);
  const section = (id, title, ...children) => element('section', {class: 'g-section', id},
    element('h2', {class: 'g-title', text: title}), children);
  const textOf = item => typeof item === 'string' ? item : (item.text || item.label || item.point || item.takeaway || item.title || '');
  const compareNames = (a, b) => a.localeCompare(b, 'zh-Hant');
  const quantile = (values, q) => {
    if (!values.length) return null;
    const i = (values.length - 1) * q;
    return values[Math.floor(i)] + (values[Math.ceil(i)] - values[Math.floor(i)]) * (i % 1);
  };
  const spanScale = (low, high, pad = .08) => {
    const range = high - low || Math.abs(low) * .12 || 1;
    const start = low === high ? low - range / 2 : low - range * pad;
    const end = low === high ? high + range / 2 : high + range * pad;
    return value => (value - start) / (end - start);
  };
  function position(theme, id) {
    const original = theme.positions.find(p => p.id === id)?.label || id;
    const [tone, short, full = original] = STANCE[theme.id]?.positions[id] || ['neutral', original.split('／')[0].slice(0, 5)];
    return {tone, short, full};
  }
  const themeName = theme => STANCE[theme.id]?.title || theme.title;
  const directional = theme => !!STANCE[theme.id] && !STANCE[theme.id].category;
  function pct(camps) {
    const total=camps.reduce((sum,camp)=>sum+camp.list.length,0);
    if (!total) return new Map(camps.map(camp=>[camp.id,0]));
    const shares=camps.map(camp=>{
      const scaled=camp.list.length*100;
      return {id:camp.id,whole:Math.floor(scaled/total),remainder:scaled%total};
    });
    const leftover=100-shares.reduce((sum,share)=>sum+share.whole,0);
    return new Map(shares.slice().sort((a,b)=>b.remainder-a.remainder)
      .map((share,index)=>[share.id,share.whole+Number(index<leftover)]));
  }
  function judgmentOf(text) {
    const prefixed = /^([^：\d]{1,12})：(.+)$/.exec(text);
    return prefixed ? prefixed[2] : text;
  }

  // Endnotes: the page's one module is window.outlookNotes, defined at the top of interactive.js, which numbers
  // every marker in document order. The standalone prototype loads this file alone and has no endnotes section,
  // so its markers fall back to the no-script form: 「註」 with the note as the title.
  const fallbackNotes = {
    ref(text) {
      const sup = document.createElement('sup');
      sup.className = 'note-ref';
      sup.dataset.note = sup.title = text;
      sup.textContent = '註';
      return sup;
    },
    refresh() {},
    append: node => node,
  };
  const outlookNotes = () => typeof document === 'undefined' ? null : global.outlookNotes || fallbackNotes;

  function mountGlance(root, data) {
    const reportData = typeof report === 'object' ? report : {};
    const family = typeof institutionFamily === 'function' ? institutionFamily : name => name;
    const sources = data.sources || reportData.sources || {};
    const meta = data.meta || reportData.glanceMeta || {};
    const alias = data.alias || {};
    const canon = name => alias[name] || name;
    const shortName = name => SHORT_NAME[name] || alias[name] || name.replace(/\s*（[^）]{9,}）/g, '');
    const specs = new Map(Object.values(reportData.workbenchViews || {}).flatMap(chart => chart.views)
      .filter(spec => spec.key).map(spec => [spec.key, spec]));
    const metrics = (data.consensus || []).filter(metric => Object.keys(metric.points || {}).length >= 3).map(m => {
      const points = Object.fromEntries(Object.entries(m.points || {}).filter(([, v]) => Number.isFinite(v)).map(([n, v]) => [canon(n), v]));
      const ranked = Object.entries(points).sort(([an, a], [bn, b]) => b - a || compareNames(an, bn));
      const values = ranked.map(([, v]) => v).reverse();
      const observations = new Map((m.observations || []).map(row => [canon(row.institution), row]));
      const scope = specs.get(m.key)?.scope || m.scope || m.observations?.[0]?.scope ||
        (m.period === '2027Q4' ? 'endpoint' : '');
      // R5: observations of the metric and period outside the sample are drawn hollow (institutions) or in the
      // reference style (official, survey, market); conditional scenarios stay off the charts.
      const sameReference = row => JSON.stringify([row.reference || row.institution, row.class, row.period, row.value ?? null,
        row.low ?? null, row.high ?? null, row.scope ?? null]);
      const referenceKeys = new Set([...(m.references || []).map(rowKey), ...(m.references || []).map(sameReference)]);
      const others = (m.others || []).filter(row => !scenarioRow(row) && Number.isFinite(plotValue(row)));
      const hollow = others.filter(row => !REFERENCE_CLASSES.has(row.class)).map(row => ({...row, institution: canon(row.institution)}));
      const extraRefs = others.filter(row => REFERENCE_CLASSES.has(row.class) && !referenceKeys.has(rowKey(row))
        && !referenceKeys.has(sameReference(row)));
      const metric = {...m, references: (m.references || []).filter(row => !scenarioRow(row)), scope, points, ranked, values, observations, count: ranked.length, min: values[0], max: values[values.length-1],
        median: m.median ?? quantile(values, .5), mean: m.mean ?? values.reduce((a, b) => a + b, 0) / values.length,
        relay: new Set((m.relayed || []).map(canon)), hollow, extraRefs,
        item: specs.get(m.key)?.item || m.selection || m.label};
      metric.digits = m.digits ?? precision(metric);
      metric.minDigits = m.min_digits ?? metric.digits;
      return metric;
    });
    const byKey = new Map(metrics.map(m => [m.key, m]));
    // R5: a metric's own `theme` (from the data layer) joins the hand-kept list; a metric belongs to one theme only.
    const themeMetrics = id => [...new Set([THEME_NUMBER[id], ...(METRIC_THEMES[id] || []),
      ...metrics.filter(m => m.theme === id).map(m => m.key)])].filter(key => byKey.has(key));
    const focusMetrics = FOCUS_KEYS.map(k => byKey.get(k)).filter(Boolean);
    const themes = (data.themes?.themes || []).map(t => {
      const stances = t.stances.map(s => ({...s, institution: canon(s.institution)}));
      const known = Object.keys(STANCE[t.id]?.positions || {});
      const order = id => known.includes(id) ? known.indexOf(id) : known.length;
      const positions = [...t.positions].sort((a, b) => order(a.id) - order(b.id));
      for (const id of new Set(stances.map(s => s.position))) {
        if (!positions.some(p => p.id === id)) positions.push({id, label: id});
      }
      const theme = {...t, stances, positions};
      theme.camps = positions.map(p => ({...position(theme, p.id), id: p.id, list: stances.filter(s => s.position === p.id)}));
      theme.largest = theme.camps.reduce((best, camp) => !best || camp.list.length > best.list.length ? camp : best, null);
      return theme;
    });
    const themeById = new Map(themes.map(t => [t.id, t]));
    const profiles = new Map();
    function profile(name) {
      if (!profiles.has(name)) profiles.set(name, {name, type: TYPE_FALLBACK[name] || 'other', oneLiner: '', numbers: [], stances: new Map()});
      return profiles.get(name);
    }
    for (const m of metrics) for (const [name] of m.ranked) profile(name).numbers.push(m);
    for (const t of themes) for (const s of t.stances) profile(s.institution).stances.set(t.id, s);
    for (const inst of data.themes?.institutions || []) {
      const p = profile(canon(inst.institution));
      p.type = inst.type || p.type;
      p.oneLiner = inst.one_liner || '';
    }
    const all = [...profiles.values()];
    const numericProfiles = all.filter(p => p.numbers.length);
    const stanceProfiles = all.filter(p => p.stances.size);
    const groups = [...new Set(metrics.map(m => m.group))];
    const defaultMetric = byKey.has('ust-10y') ? 'ust-10y' : metrics[0]?.key;
    const storedMetric = getStored(METRIC_KEY);
    const initialMetric = byKey.has(storedMetric) ? storedMetric : defaultMetric;
    let savedPins = [];
    try { savedPins = JSON.parse(getStored(PINS_KEY)) || []; } catch {}
    const state = {
      group: '重點', type: '', query: '', sort: null, coverage: true,
      metric: initialMetric, pair: '',
      pins: Array.isArray(savedPins) ? [...new Set(savedPins)].filter(n => profiles.has(n)).slice(0, 3) : [],
      view: '', teams: new Set(), viewCount: 0, themeSort: 'default', themeView: 'cards',
      themeType: '', themeQuery: '', allStances: false, instType: '', instQuery: '',
      modalTheme: '', modalCamp: '', modalChip: -1,
      // Rows outside the sample start folded into one summary line each; the reader's choice holds across metrics.
      folds: new Set(),
    };
    let hovered = '', drawerName = '', lastFocus, lastFocusKey, lastTip;
    const rootId = root.id || 'glance';
    const notes = outlookNotes();
    const note = text => text && notes ? notes.ref(text) : null;
    // Puts a marker at the end of a label or heading that is already built.
    const noteAt = (target, text) => { const marker = note(text); if (marker && target) target.append(marker); return marker; };
    root.classList.add('glance');
    root.replaceChildren();

    const scopeName = m => ({
      'annual-average': '曆年平均', 'annual-forecast': '年度預測', 'annual-total': '全年發行量',
      'q4-q4': '第四季同比（2027Q4／2026Q4）', 'endpoint': '年底樣本',
      'default': '年度違約率'
    })[m.scope] || '全年';
    const titleOf = (m, compact = false) => {
      if (compact && m.key === 'us-gdp') return '美國 GDP';
      return m.scope === 'q4-q4' ? m.label.replace(/（Q4\/Q4）$/, '（第四季同比）') : m.label;
    };
    const periodOf = m => m.scope === 'endpoint' ? m.period : m.period + ' · ' + scopeName(m);
    const sampleOf = m => scopeName(m);
    const selected = name => state.pins.includes(name) || state.teams.has(name);
    const pinOrder = (a, b) => (state.pins.indexOf(a) + 1 || 4) - (state.pins.indexOf(b) + 1 || 4);
    // i18n: Match English display names while preserving the raw keys for selection.
    const matchesQuery = (p, q) => !q || [p.name, shortName(p.name), family(p.name),
      window.outlookI18n?.text(p.name)].join(' ').toLowerCase().includes(q);
    const rangeText = (low, high, m) => fmt(low, m, false) + '–' + fmt(high, m);
    const extremeNames = (m, value) => {
      const names = m.ranked.filter(([, v]) => Math.abs(v - value) < 1e-8).map(([n]) => shortName(n));
      return names.length > 1 ? names[0] + ' 等 ' + names.length + ' 家' : names[0] || '';
    };
    function bounds(row) {
      const low = row?.low ?? row?.rawLow;
      const high = row?.high ?? row?.rawHigh;
      return Number.isFinite(low) && Number.isFinite(high) && low < high ? [low, high] : null;
    }
    const timing = (m, row) => row?.rawPeriod || m.period;
    const methodNote = row => (row?.methods || []).map(method=>
      typeof forecastMethodLabels === 'object' ? forecastMethodLabels[method] : method).filter(Boolean).join(' · ');
    const basisFlag = (m, row) => Boolean(methodNote(row) || timing(m,row)!==m.period || /換算|等值/.test(row?.basis || ''));
    const fmtOriginal = (value,m,unit=true) => Number.isFinite(value)
      ? new Intl.NumberFormat('en-US',{maximumFractionDigits:20}).format(value).replace('-', '−') + (unit ? suffix(m) : '')
      : '—';
    // The metric's display digits, or the original value when those digits would round it.
    const fmtExact = (value, m, unit = true) => changesAt(value, m.digits) ? fmtOriginal(value, m, unit) : fmt(value, m, unit);
    function observationText(m, name, withUnit = true) {
      const value = m.points[name];
      const interval = bounds(m.observations.get(name));
      if (!interval) return fmt(value, m, withUnit);
      const midpoint = (interval[0] + interval[1]) / 2;
      const label = Math.abs(value - midpoint) < 1e-8 ? '中點 ' : '比較值 ';
      return fmtOriginal(interval[0], m, false) + '–' + fmtOriginal(interval[1], m, withUnit) + '（' + label + fmt(value, m, withUnit) + '）';
    }
    function metricTip(m, name) {
      const row = m.observations.get(name);
      return [name, titleOf(m) + ' ' + timing(m,row) + '　' + observationText(m, name),
        delta(m.points[name], m), row?.basis || m.basis, methodNote(row),
        [m.relay.has(name) ? '轉述' : '', row?.quality || row?.verification].filter(Boolean).join(' · ')].filter(Boolean).join('｜');
    }
    // R5 §6: every drawn mark names its team, metric and whether it counts, with the observation it shows.
    function markData(m, row, name, counted) {
      return {'data-institution': name, 'data-metric': m.key, 'data-counted': String(counted),
        'data-value': counted ? m.points[name] : plotValue(row), 'data-source': row?.source || '',
        'data-period': row?.period || m.period, 'data-raw-period': row?.rawPeriod || row?.period || m.period,
        'data-item': row?.item || m.item, 'data-low': row?.low ?? '', 'data-high': row?.high ?? '',
        'data-raw-value': row?.rawValue ?? '', 'data-raw-low': row?.rawLow ?? '', 'data-raw-high': row?.rawHigh ?? '',
        'data-methods': (row?.methods || []).join(' '), 'data-class': row?.class || 'institution', 'data-sample': String(counted)};
    }
    const asDataset = attrs => Object.fromEntries(Object.entries(attrs).map(([key, value]) =>
      [key.slice(5).replace(/-([a-z])/g, (_, letter) => letter.toUpperCase()), String(value)]));
    const otherText = (m, row, unit = true) => bounds(row) ? fmtOriginal(bounds(row)[0], m, false) + '–' + fmtOriginal(bounds(row)[1], m, unit)
      : Number.isFinite(row.value) ? fmt(row.value, m, unit) : (Number.isFinite(row.low) ? '下限 ' : '上限 ') + fmt(plotValue(row), m, unit);
    const otherName = row => row.reference || row.sourceInstitution || row.institution;
    // A tag repeats the actual period only when the reason does not already name it (「2027 年 9 月」).
    const reasonText = row => '不計入：' + [row.excludedReason, /\d{4} 年 \d{1,2} 月/.test(row.excludedReason || '') ? ''
      : row.rawPeriod || row.period].filter(Boolean).join(' · ');
    const otherTip = (m, row) => [otherName(row) + ' · ' + otherText(m, row),
      '不計入：' + [row.excludedReason, row.rawPeriod || row.period].filter(Boolean).join(' · '),
      [row.rawBasis || row.basis, REFERENCE_CLASSES.has(row.class) ? {official: '官方參考', survey: '調查共識', market: '市場定價'}[row.class] : '']
        .filter(Boolean).join(' · ')].filter(Boolean).join('｜');
    const countKey = () => element('span', {class: 'g-count-key'},
      element('span', null, element('i', {class: 'is-counted', 'aria-hidden': 'true', 'data-i18n-unit': ''}), COUNT_LEGEND[0]),
      element('span', null, element('i', {class: 'is-hollow', 'aria-hidden': 'true', 'data-i18n-unit': ''}), COUNT_LEGEND[1]));
    // The colour of a dot or a matrix cell: cool below the column's (or metric's) median, warm above, deeper further away.
    const shadeKey = className => element('span', {class: 'g-shade-key' + (className ? ' ' + className : '')},
      element('span', {'data-i18n-unit': '', text: '低於中位數'}), element('i', {'aria-hidden': 'true'}),
      element('span', {'data-i18n-unit': '', text: '高於中位數'}));
    const relayKey = className => element('span', {class: className},
      element('b', {class: 'g-key-relay', text: '轉'}), element('span', {'data-i18n-unit': '', text: '轉述'}));
    const focusId = (...parts) => parts.join('|');
    const findFocus = key => key && root.querySelector('[data-g-focus="' + CSS.escape(key) + '"]');
    const focusOn = (node, key) => (node?.isConnected ? node : findFocus(key))?.focus({preventScroll: true});
    function replaceKeepingFocus(node, ...children) {
      const active = document.activeElement;
      const key = node.contains(active) ? active?.dataset.gFocus : '';
      node.replaceChildren(...renderableChildren(children));
      if (key) focusOn(active, key);
    }
    const scrollTo = target => target?.scrollIntoView({block: 'start'});
    const labeledValue = (label, value, detail) => element('div', {class: 'g-stat'},
      element('span', {text: label}), element('b', {class: 'g-value', text: value}), detail && element('small', {text: detail}));

    // The compact bar stays in the stance table header and the single-metric panel.
    function stanceBar(t, {legend = false, label = ''} = {}) {
      const total = t.stances.length;
      const shares = pct(t.camps);
      const bar = element('div', {class: 'g-stancebar is-mini', role: 'group', 'aria-label': label || t.title + ' 立場分布'});
      for (const c of t.camps.filter(c => c.list.length)) {
        const count = c.list.length;
        const full = c.full + ' ' + count + ' 個觀點（' + shares.get(c.id) + '%）';
        const mark = element('span', {class: 'g-segment', style: '--n:' + count, 'data-position': c.id,
          'data-tone': c.tone, 'aria-label': full, 'data-tip': full, tabindex: '0'});
        if (legend && count / total >= .16) mark.append(element('span', {class: 'g-mini-label', text: c.short + ' ' + count}));
        bar.append(mark);
      }
      return bar;
    }

    function distribution(m, {tips = true, endpoints = true} = {}) {
      const plot = svg('svg', {class: 'g-dist-plot', 'aria-hidden': 'true', height: 26});
      const hollowValues = m.hollow.map(plotValue);
      const x = spanScale(Math.min(m.min, ...hollowValues), Math.max(m.max, ...hollowValues), .055);
      const percent = value => (x(value) * 100) + '%';
      plot.append(svg('line', {class: 'g-dist-base', x1: '4%', x2: '96%', y1: 13, y2: 13}),
        svg('line', {class: 'g-dist-mid', x1: percent(m.median), x2: percent(m.median), y1: 2, y2: 24}));
      // Hollow rings sit under the counted dots; they widen the axis but not the median or the range.
      for (const row of m.hollow) {
        plot.append(svg('g', {class: 'g-dist-mark is-excluded', 'data-g-hover': row.institution,
          'data-tip': tips ? otherTip(m, row) : null, ...markData(m, row, row.institution, false)},
        svg('circle', {cx: percent(plotValue(row)), cy: 13, r: 2.65, fill: 'none', stroke: shade(plotValue(row), m).ink})));
      }
      const repeats = new Map();
      for (const [name, value] of m.ranked) {
        const lane = repeats.get(value) || 0;
        repeats.set(value, lane + 1);
        const y = [13, 7, 19, 3, 23][lane % 5];
        const block = Math.ceil(Math.floor(lane / 5) / 2);
        const jitter = block * (Math.floor(lane / 5) % 2 ? -1 : 1) * 3.4;
        const mark = svg('g', {class: 'g-dist-mark' + (selected(name) ? ' is-selected' : ''),
          'data-g-hover': name, 'data-tip': tips ? metricTip(m, name) : null,
          ...markData(m, m.observations.get(name), name, true)});
        const ink = shade(value, m).ink;
        mark.append(svg('circle', {cx: percent(value), cy: y, r: 2.65, fill: ink, transform: 'translate(' + jitter + ' 0)'}));
        if (selected(name)) {
          const left = x(value) > .62;
          mark.append(svg('text', {x: percent(value), y: Math.max(8, y + 2), dx: left ? -6 : 6,
            'text-anchor': left ? 'end' : 'start', text: shortName(name)}));
        }
        plot.append(mark);
      }
      for (const mark of [...plot.querySelectorAll('.is-selected')]) plot.append(mark);
      return element('div', {class: 'g-dist', 'aria-label': '分布，中位數 ' + fmt(m.median, m)}, plot,
        endpoints && element('div', {class: 'g-endpoints'}, element('span', {class: 'g-value', text: fmt(m.min, m)}),
          element('span', {class: 'g-value', text: fmt(m.max, m)})));
    }

    // Report-first layout (2026-11-30): 本期重點 and the row of consensus numbers sit on the cover (built in Python);
    // the overview tools below are the appendix 「數據與工具」: firm forecasts (ranking, matrix) and the theme map.

    function setSegment(container, options, current, onChange) {
      replaceKeepingFocus(container, ...options.map(([value, label]) =>
        button(label, () => onChange(value), {'aria-pressed': String(value === current),
          // i18n: Focus keys use the original accessible name across redraws.
          'data-g-focus': focusId(window.outlookI18n?.sourceAttr(container, 'aria-label') ?? container.getAttribute('aria-label'), value)})));
    }
    function typeControls(container, list, current, onChange) {
      const counts = new Map();
      for (const {type} of list) counts.set(type, (counts.get(type) || 0) + 1);
      setSegment(container, [['', '全部類型 ' + list.length], ...Object.entries(TYPE_LABEL)
        .filter(([type]) => counts.has(type) || type === current)
        .map(([type, label]) => [type, label + ' ' + (counts.get(type) || 0)])], current, onChange);
    }
    const searchBox = (label, oninput) => element('input', {class: 'g-search', type: 'search', placeholder: '找機構',
      'aria-label': label, oninput: e => oninput(e.target.value.trim().toLowerCase())});
    function emptyState(description, clear) {
      return element('div', {class: 'g-empty'}, element('p', {text: description}), button('清除篩選', clear));
    }
    function metricSelect(label, change, exclude) {
      return element('select', {'aria-label': label, onchange: e => change(e.target.value)},
        groups.map(g => element('optgroup', {label: g}, metrics.filter(m => m.group === g && m.key !== exclude)
          .map(m => element('option', {value: m.key, text: m.label})))));
    }
    function defaultPair(key) {
      const candidate = PAIR[key] || 'ust-10y';
      return candidate !== key && byKey.has(candidate) ? candidate : metrics.find(m => m.key !== key)?.key;
    }
    function setMetric(key, pair = key === state.metric ? state.pair : null) {
      if (!byKey.has(key)) return false;
      state.metric = key;
      state.pair = pair !== key && byKey.has(pair) ? pair : defaultPair(key);
      store(METRIC_KEY, key);
      drawMetric();
      return true;
    }
    function isMetricLocation(url) {
      return url.hash === '#g-numbers' || url.hash === '#g-metric' || (!url.hash && url.searchParams.has('metric'));
    }
    function writeMetricLocation() {
      const url = new URL(location.href);
      if (!isMetricLocation(url)) return;
      url.searchParams.set('metric', state.metric);
      if (state.pair && state.pair !== defaultPair(state.metric)) url.searchParams.set('pair', state.pair);
      else url.searchParams.delete('pair');
      if (url.href !== location.href) {
        try { history.replaceState(history.state, '', url); } catch {}
      }
    }
    function changeMetric(key) {
      if (!setMetric(key)) return false;
      writeMetricLocation();
      return true;
    }
    function focusMetric() {
      metricHeading.focus({preventScroll: true});
      scrollTo(metricHeading);
    }
    function openMetric(key) {
      if (changeMetric(key)) focusMetric();
    }

    const pins = element('div', {class: 'g-pins', 'aria-label': '已釘選機構'});
    const groupSeg = group('指標分組');
    const matrixTypes = group('機構類型');
    const matrixSearch = searchBox('搜尋預測矩陣機構', value => { state.query = value; drawMatrix(); });
    const coverage = element('input', {type: 'checkbox', checked: true, onchange: e => {
      state.coverage = e.target.checked;
      drawMatrix();
    }});
    const coverageLabel = element('span');
    const matrixWrap = element('div', {class: 'g-matrix-wrap', tabindex: '0', role: 'region', 'aria-label': '各機構 2027 預測矩陣'});
    const matrixEmpty = element('div');
    const matrixCountKey = countKey();
    const matrixRelayKey = relayKey('g-relay-key');
    // When the columns are wider than the panel, the table scrolls sideways: the first column stays, an edge shadow
    // marks the hidden side, and this line counts the hidden columns with two step buttons.
    const matrixMore = element('span', {class: 'g-matrix-more'});
    const matrixPrev = button('‹', () => stepMatrix(-1), {class: 'g-matrix-step', 'aria-label': '表格向左捲動', 'data-g-focus': 'matrix-prev'});
    const matrixNext = button('›', () => stepMatrix(1), {class: 'g-matrix-step', 'aria-label': '表格向右捲動', 'data-g-focus': 'matrix-next'});
    const matrixHint = element('div', {class: 'g-matrix-hint', hidden: true},
      element('span', {'data-i18n-unit': '', text: '表格可左右捲動'}), matrixMore,
      element('span', {class: 'g-matrix-steps'}, matrixPrev, matrixNext));
    const matrixFrame = element('div', {class: 'g-matrix-frame'}, matrixWrap);
    const matrixPanel = element('div', {class: 'g-matrix-panel'},
      element('h3', null, '各機構預測矩陣', note('中位數與分布為全部機構，不隨篩選改變')),
      element('div', {class: 'g-controls'}, groupSeg, matrixSearch,
        element('label', {class: 'g-check'}, coverage, coverageLabel)),
      element('p', {class: 'g-legend'}, element('span', {class: 'g-legend-label', 'data-i18n-unit': '', text: '儲存格底色'}),
        shadeKey(), element('span', {'data-i18n-unit': '', text: '顏色越深，離中位數越遠'}), note('顏色只在同一欄內比較'),
        matrixRelayKey, matrixCountKey),
      matrixHint, matrixFrame, matrixEmpty);
    let matrixFrameRequest = 0;
    const queueMatrixScroll = () => {
      if (!mayMeasure(matrixFrame)) return;
      if (!matrixFrameRequest) matrixFrameRequest = requestAnimationFrame(() => { matrixFrameRequest = 0; updateMatrixScroll(); });
    };
    matrixWrap.addEventListener('scroll', queueMatrixScroll, {passive: true});
    outlookCompat.observeSize(queueMatrixScroll).observe(matrixFrame);
    const metricHeading = element('h3', {id: 'g-metric', tabindex: '-1', text: '看一項指標：誰最高、誰最低'});
    const metricChips = group('重點指標');
    const moreMetric = metricSelect('更多指標', changeMetric);
    const metricSummary = element('div', {class: 'g-metric-summary'});
    const rankPanel = element('div', {class: 'g-rank'});
    observeNextFrame(() => { if (mayMeasure(rankPanel)) fitRankAxis(); }).observe(rankPanel);
    const scatterPanel = element('div', {class: 'g-scatter'});
    // The scatter is drawn at its own pixel width, so labels keep their size and placement on every screen.
    let scatterWidth = 0, drawnScatterWidth = 0, scatterLabelsDirty = false;
    observeNextFrame(([entry]) => {
      scatterWidth = Math.round(entry.contentRect.width);
      if (mayMeasure(scatterPanel)) refreshScatter();
    }).observe(scatterPanel);
    // Labels are placed on the width of the shown names, which change with the language.
    document.addEventListener('outlook:language', () => {
      scatterLabelsDirty = true;
      if (mayMeasure(scatterPanel)) refreshScatter();
    });
    const metricPanel = element('div', {class: 'g-metric-panel'}, metricHeading,
      element('div', {class: 'g-controls g-metric-controls'}, metricChips,
        element('label', {class: 'g-select'}, '更多指標', moreMetric)),
      metricSummary, element('div', {class: 'g-comparison'}, rankPanel, scatterPanel));

    const numbers = section('g-numbers', '各家數字', pins,
      element('div', {class: 'g-controls g-shared-filter'}, matrixTypes), metricPanel, matrixPanel);
    root.append(numbers);

    // Keep the data and controls mounted. Lay out the numerical views once their shared section approaches the screen.
    let numbersMeasured = false;
    let measured;
    function ensureNumbers(){
      if(numbersMeasured)return;
      approachingPanels?.disconnect();measured?.(numbers);
      numbersMeasured=true;measureNumbers();
    }
    const approachingPanels=outlookCompat.watch(entries=>{
      if(entries.some(entry=>entry.isIntersecting))ensureNumbers();
    },{rootMargin:'500px 0px'});
    if(approachingPanels){
      approachingPanels.observe(numbers);
      measured=outlookCompat.onScreen([numbers],ensureNumbers);
    }
    document.addEventListener('outlook:static',ensureNumbers,{once:true});
    function mayMeasure(panel) {
      return !approachingPanels || numbersMeasured || Boolean(panel.closest('.cx-stage,.cx-print-target'));
    }
    function measureNumbers() {
      fitRankAxis();
      updateMatrixScroll();
      refreshScatter();
    }
    addEventListener('beforeprint', () => {
      if (document.body.classList.contains('cx-printing')) return;
      scatterWidth = Math.round(scatterPanel.getBoundingClientRect().width);
      measureNumbers();
    });

    function drawPins() {
      const controls = state.pins.map(name => button(shortName(name) + ' ×', () => togglePin(name), {
        'aria-label': '取消釘選 ' + name, class: 'g-pin-chip', 'data-g-focus': focusId('unpin', name),
      }));
      if (state.view) {
        const label = state.view.replace(/^team:/, '');
        controls.push(button('機構視角：' + label + (state.viewCount > 1 ? '（' + state.viewCount + ' 個團隊）' : '') + ' ×',
          () => document.getElementById('institution-clear')?.click(),
          {class: 'g-pin-chip is-view', 'aria-label': '清除機構視角 ' + label}));
      }
      pins.hidden = !controls.length;
      replaceKeepingFocus(pins, ...controls);
    }
    function togglePin(name) {
      const index = state.pins.indexOf(name);
      if (index >= 0) state.pins.splice(index, 1);
      else if (state.pins.length < 3) state.pins.push(name);
      else return;
      store(PINS_KEY, JSON.stringify(state.pins));
      updateSelection();
    }
    function updateSelection() {
      drawPins();
      drawMetric();
      drawMatrix();
      drawThemes();
      drawInstitutions();
      if (drawerName) updateDrawerPin();
      drawHover();
    }
    function locationInstitution() {
      return typeof readInstitution === 'function' ? readInstitution() :
        new URLSearchParams(location.search).get('inst') ?? getStored('2027-outlook-institution') ?? '';
    }
    function readView(choice = locationInstitution()) {
      if (choice === state.view) return;
      const teams = typeof institutionGroups !== 'undefined' && institutionGroups.get(choice)?.teams;
      const match = name => choice === 'team:' + name || choice === family(name);
      state.view = choice;
      state.teams = new Set(choice ? all.filter(p => match(p.name)).map(p => p.name) : []);
      state.viewCount = teams?.size ?? state.teams.size;
      updateSelection();
    }

    function drawMatrixTypes() {
      typeControls(matrixTypes, numericProfiles, state.type, changeType);
    }
    function changeType(type) {
      state.type = type;
      drawMatrixTypes();
      drawMetric();
      drawMatrix(true);
    }
    function drawMatrix(resetScroll = false) {
      const cols = state.group === '全部' ? metrics : state.group === '重點' ? focusMetrics : metrics.filter(m => m.group === state.group);
      const minimum = cols.length <= 4 ? 2 : 3;
      matrixCountKey.hidden = !cols.some(m => m.hollow.length);
      matrixRelayKey.hidden = !cols.some(m => m.relay.size);
      coverageLabel.textContent = '只看本組至少 ' + minimum + ' 項的機構';
      setSegment(groupSeg, ['重點', '全部', ...groups].map(g => [g, g]), state.group, value => {
        state.group = value;
        state.sort = null;
        drawMatrix(true);
      });
      const counts = new Map(numericProfiles.map(p => [p.name, cols.filter(m => outlookCompat.has(m.points, p.name)).length]));
      const rows = numericProfiles.filter(p => counts.get(p.name) >= (state.coverage && !selected(p.name) ? minimum : 1) &&
        (!state.type || p.type === state.type) && matchesQuery(p, state.query));
      const sorted = state.sort && byKey.get(state.sort.key);
      rows.sort((a, b) => {
        const pinned = pinOrder(a.name, b.name);
        if (pinned) return pinned;
        if (sorted) {
          const av = sorted.points[a.name], bv = sorted.points[b.name];
          if ((av === undefined) !== (bv === undefined)) return av === undefined ? 1 : -1;
          if (av !== undefined && av !== bv) return state.sort.dir === 'descending' ? bv - av : av - bv;
        }
        return counts.get(b.name) - counts.get(a.name) || b.numbers.length - a.numbers.length || compareNames(a.name, b.name);
      });
      const colRow = element('tr', {class: 'g-cols'},
        element('th', {scope: 'col', class: 'g-rowhead', text: '顯示 ' + rows.length + ' 家'}));
      for (const m of cols) {
        const sort = sorted === m ? state.sort.dir : 'none';
        const description = {none: '目前為預設順序', descending: '目前由高到低', ascending: '目前由低到高'}[sort];
        const sortButton = button(titleOf(m, true), () => {
          const next = {none: 'descending', descending: 'ascending', ascending: null}[sort];
          state.sort = next ? {key: m.key, dir: next} : null;
          drawMatrix();
        }, {class: 'g-colbtn', 'aria-label': m.label + '，' + description + '，切換排序',
          'data-g-focus': focusId('sort', m.key), 'data-tip': m.label + '｜' + periodOf(m)});
        sortButton.append(element('span', {class: 'g-arrow', 'aria-hidden': 'true',
          text: {none: '↕', ascending: '↑', descending: '↓'}[sort]}));
        const shown = rows.filter(profile => outlookCompat.has(m.points,profile.name)).length;
        colRow.append(element('th', {scope: 'col', 'aria-sort': sort, 'data-key': m.key},
          element('div', {class: 'g-column-actions'}, sortButton,
            button('', () => openMetric(m.key), {class: 'g-distribution-open', 'aria-label': '看 ' + m.label + ' 的各家分布',
              title: '看分布'})),
          element('span', {class: 'g-col-meta', text: [periodOf(m), unitOf(m), '顯示 ' + shown + '／全樣本 ' + m.count + ' 家'].filter(Boolean).join(' · ')})));
        colRow.lastChild.querySelector('.g-distribution-open').append(svg('svg', {viewBox: '0 0 16 16', 'aria-hidden': 'true'},
          svg('path', {d: 'M2 13h12M4 10V6m4 4V3m4 7V5', fill: 'none', stroke: 'currentColor', 'stroke-width': 1.5})));
      }
      const summaryRow = (label, className, render) => element('tr', {class: className},
        element('th', {class: 'g-rowhead', scope: 'row', text: label}),
        cols.map(m => element('td', {'data-key': m.key}, render(m))));
      const head = element('thead', null, colRow,
        summaryRow('全樣本中位數', 'g-summary g-median-row', m => element('span', {class: 'g-cell g-value', text: fmt(m.median, m)})),
        summaryRow('全樣本分布', 'g-summary g-dist-row', distribution));
      const body = element('tbody', null, rows.map(p => {
        const name = p.name;
        const row = element('tr', {'data-g-hover': name, 'data-name': name, class: selectionClass(name)});
        const pin = state.pins.includes(name);
        row.append(element('th', {class: 'g-rowhead', scope: 'row'}, element('div', {class: 'g-row-label'},
          institutionButton(name, name, 'g-instbtn', 'matrix', element('b', {text: name})),
          button(pin ? '−' : '+', () => togglePin(name), {class: 'g-row-pin', 'aria-pressed': String(pin),
            'aria-label': (pin ? '取消釘選 ' : '釘選比較 ') + name, 'data-g-focus': focusId('row-pin', name),
            'aria-disabled': String(!pin && state.pins.length >= 3)}))));
        for (const m of cols) {
          const value = m.points[name];
          if (value === undefined) {
            row.append(element('td', null, element('span', {class: 'g-cell is-empty', text: '·'})));
            continue;
          }
          const relay = m.relay.has(name);
          row.append(element('td', null, button(fmt(value, m), e => openDrawer(name, m.key, e.currentTarget), {
            class: 'g-cell g-value' + (relay ? ' is-relay' : ''),
            style: 'background:' + shade(value, m).wash,
            dataset: {gInst: name, gMetric: m.key, gFocus: focusId('cell', name, m.key), tip: metricTip(m, name),
              ...asDataset(markData(m, m.observations.get(name), name, true))},
          })));
          if (relay) row.lastChild.firstChild.append(element('sup', {text: '轉'}));
        }
        return row;
      }));
      const measure = mayMeasure(matrixFrame);
      const hadTable = measure && Boolean(matrixWrap.firstElementChild);
      const [left, top] = hadTable && !resetScroll ? [matrixWrap.scrollLeft, matrixWrap.scrollTop] : [0, 0];
      replaceKeepingFocus(matrixWrap, element('table', {class: 'g-matrix'}, head, body));
      if (hadTable && (resetScroll || left || top)) matrixWrap.scrollTo(left, top);
      matrixEmpty.replaceChildren();
      if (!rows.length) matrixEmpty.append(emptyState('目前沒有符合條件的機構。' +
        [state.group, state.type && TYPE_LABEL[state.type], state.query && '搜尋「' + state.query + '」',
          state.coverage && '至少 ' + minimum + ' 項'].filter(Boolean).join(' · '), () => {
        state.query = matrixSearch.value = '';
        state.coverage = coverage.checked = false;
        changeType('');
        matrixSearch.focus();
      }));
      if (measure) updateMatrixScroll();
      drawHover();
    }

    // The table fits when its columns fit the panel (the key metrics at 1440 px): it then grows to the panel and its
    // header sticks below the masthead as the page scrolls. Otherwise it scrolls inside a box of about one screen, so
    // both scroll bars and the sticky first column and header stay in reach. The table is at least as wide as the
    // panel, so its width alone tells whether the columns fit, in either state.
    function updateMatrixScroll() {
      const table = matrixWrap.querySelector('.g-matrix');
      if (!table || !matrixFrame.isConnected) return;
      const heads = [...table.querySelectorAll('.g-cols > th')];
      const available = matrixFrame.getBoundingClientRect().width - 2;
      if (available <= 0) return;
      const fits = table.getBoundingClientRect().width <= available + .5;
      matrixFrame.classList.toggle('is-fit', fits);
      // The edge shadow sits inside the scroll bars. Gather all geometry before changing the hint or the shadows.
      const bar = fits ? 0 : Math.max(0, matrixWrap.offsetWidth - matrixWrap.clientWidth - 2);
      const hbar = fits ? 0 : Math.max(0, matrixWrap.offsetHeight - matrixWrap.clientHeight - 2);
      const box = fits ? null : matrixWrap.getBoundingClientRect();
      const columns = fits ? [] : heads.slice(1).map(th => th.getBoundingClientRect());
      const right = box ? columns.filter(r => r.right > box.right + 2).length : 0;
      const stuck = box ? heads[0]?.getBoundingClientRect().right ?? box.left : 0;
      const left = columns.filter(r => r.left < stuck - 2).length;
      matrixFrame.style.setProperty('--matrix-bar', bar + 'px');
      matrixFrame.style.setProperty('--matrix-hbar', hbar + 'px');
      matrixHint.hidden = fits || !(left || right);
      if (matrixMore.dataset.state !== left + '|' + right) {
        matrixMore.dataset.state = left + '|' + right;
        matrixMore.replaceChildren(...[left && element('span', {'data-i18n-unit': '', text: '左側還有 ' + left + ' 欄'}),
          right && element('span', {'data-i18n-unit': '', text: '右側還有 ' + right + ' 欄'})].filter(Boolean));
      }
      // aria-disabled keeps the focus on a step button that reaches the end.
      matrixPrev.setAttribute('aria-disabled', String(!left));
      matrixNext.setAttribute('aria-disabled', String(!right));
      matrixFrame.classList.toggle('has-left', left > 0);
      matrixFrame.classList.toggle('has-right', right > 0);
    }
    function stepMatrix(direction) {
      if ((direction < 0 ? matrixPrev : matrixNext).getAttribute('aria-disabled') === 'true') return;
      const stuck = matrixWrap.querySelector('.g-cols > th')?.offsetWidth || 0;
      matrixWrap.scrollBy({left: direction * Math.max(104, (matrixWrap.clientWidth - stuck) * .8)});
      updateMatrixScroll();
    }

    function selectionClass(name) {
      return [state.pins.includes(name) && 'is-pinned', state.teams.has(name) && 'is-viewed'].filter(Boolean).join(' ');
    }
    function institutionButton(name, label, className, context, ...children) {
      const trigger = button(children.length ? '' : label, e => openDrawer(name, null, e.currentTarget), {
        class: className, title: name, 'data-g-inst': name, 'data-g-focus': focusId(context, name),
      });
      trigger.append(...renderableChildren(children));
      return trigger;
    }
    const refValue = r => r.value ?? (bounds(r) ? (bounds(r)[0] + bounds(r)[1]) / 2 : null);
    const refName = r => r.reference || r.sourceInstitution || r.institution;
    const refText = (r,m) => r.value == null && bounds(r)
      ? fmtOriginal(bounds(r)[0],m,false) + '–' + fmtOriginal(bounds(r)[1],m)
      : fmtOriginal(r.value,m);
    function drawMetric() {
      const m = byKey.get(state.metric);
      if (!m) return;
      setSegment(metricChips, focusMetrics.map(metric => [metric.key, titleOf(metric, true)]), state.metric, changeMetric);
      moreMetric.value = m.key;
      const references = m.references || [];
      const related = themes.filter(t => themeMetrics(t.id).includes(m.key));
      // A7: the basis paragraph and the nature of each reference value are endnotes.
      const sample = labeledValue(sampleOf(m), m.count + ' 家');
      noteAt(sample.firstChild, m.basis);
      const referenceNote = references.length ? ['參考值口徑', ...references.map(r => [refName(r), r.basis].filter(Boolean).join(' · '))].join('\n') : '';
      metricSummary.replaceChildren(element('div', null,
        element('div', {class: 'g-stats'},
          labeledValue('中位數', fmt(m.median, m)), labeledValue('平均', fmt(m.mean, m)),
          labeledValue('最低', fmt(m.min, m), extremeNames(m, m.min)), labeledValue('最高', fmt(m.max, m), extremeNames(m, m.max)),
          sample),
        references.length ? element('ul', {class: 'g-reference-list', 'aria-label': '參考值'},
          element('li', {class: 'g-reference-label'}, element('span', {'data-i18n-unit': '', text: '參考值'}), note(referenceNote)),
          references.map((r, i) => element('li', null,
            element('span', {class: 'g-ref-number', text: i + 1}), refName(r), ' ',
            element('b', {class: 'g-value', text: refText(r,m)})))) : null,
        m.chart && document.getElementById('chart-' + m.chart) && element('a', {href: '#consensus-' + m.key, class: 'g-text-link', text: '看季度路徑 →'})),
        related.length ? element('div', {class: 'g-metric-related'}, related.map(t => {
          const overlap = t.stances.filter(s => outlookCompat.has(m.points, s.institution)).length;
          const top = t.largest;
          return element('div', null, themeLink(t, themeName(t) + ' →', 'g-text-link'),
            stanceBar(t, {legend: true}),
            element('p', {text: t.stances.length + ' 家表態，' + (top ? top.list.length + ' 家' + top.short + '。' : '') +
              '其中 ' + overlap + ' 家同時給了這項數字。'}));
        })) : null);
      drawRanks(m);
      drawScatter(m);
      drawHover();
    }

    function fitRankAxis() {
      const placements = [];
      for (const axis of rankPanel.querySelectorAll('.g-rank-axis')) {
        // Columns of one- and two-column blocks differ in width; each axis places its labels on its own width.
        const trackWidth = axis.getBoundingClientRect().width;
        if (!trackWidth) continue;
        for (const labels of axis.querySelectorAll('.g-reference-ticks, .g-rank-ticks')) {
          const lanes = [];
          const offsets = [];
          const references = labels.classList.contains('g-reference-ticks');
          const step = references ? 17 : 16;
          const gap = references ? 4 : 2;
          for (const label of labels.children) {
            const center = Number(label.dataset.x) * trackWidth;
            const half = label.offsetWidth / 2;
            let lane = lanes.findIndex(right => center - half >= right + gap);
            if (lane === -1) lane = lanes.length;
            lanes[lane] = center + half;
            offsets.push([label, lane * step + 'px']);
          }
          placements.push([labels, lanes.length * step + 'px', offsets]);
        }
      }
      for (const [labels, height, offsets] of placements) {
        for (const [label, top] of offsets) if (label.style.top !== top) label.style.top = top;
        if (labels.style.height !== height) labels.style.height = height;
      }
    }

    function drawRanks(m) {
      const typed = name => !state.type || !profiles.has(name) || profiles.get(name).type === state.type;
      const rows = m.ranked.filter(([name]) => typed(name));
      const refs = (m.references || []).map((r, i) => ({
        value: refValue(r), boundaries:r.value == null ? bounds(r) : null,
        name: refName(r), text: refText(r,m), index: i + 1, row: r
      }))
        .filter(r => Number.isFinite(r.value));
      // R5: hollow rings join their team's row when the team is counted; other teams, and references of another
      // basis or period, get rows under the counted ranking. None of them changes N, the median or the quartiles.
      const counted = new Set(m.ranked.map(([name]) => name));
      const attached = outlookCompat.group(m.hollow.filter(row => counted.has(row.institution)), row => row.institution);
      const byValue = (a, b) => plotValue(b) - plotValue(a) || compareNames(otherName(a), otherName(b));
      const loose = m.hollow.filter(row => !counted.has(row.institution) && typed(row.institution)).sort(byValue);
      const extraRefs = m.extraRefs.slice().sort(byValue);
      const range = [m.min, m.max, ...refs.flatMap(r => r.boundaries || [r.value]), ...[...m.observations.values()].flatMap(o => bounds(o) || []),
        ...[...m.hollow, ...m.extraRefs].flatMap(row => bounds(row) || [plotValue(row)])];
      const scale = spanScale(Math.min(...range), Math.max(...range));
      const x = value => 100 * scale(value) + '%';
      const mid = x(m.median);
      const q1 = x(quantile(m.values, .25)), q3 = x(quantile(m.values, .75));
      const guides = () => [
        element('span', {class: 'g-quartiles', style: '--l:' + q1 + ';--r:' + q3}),
        element('span', {class: 'g-rank-median', style: '--x:' + mid}),
        ...refs.flatMap(r => (r.boundaries || [r.value]).map(value => element('span', {class: 'g-rank-reference', style: '--x:' + x(value)}))),
      ];
      const axis = () => {
        const ticks = [...new Set([m.min, m.median, m.max])];
        return element('div', {class: 'g-rank-axis-row', 'aria-hidden': 'true'},
          element('div', {class: 'g-rank-axis'},
            refs.length > 0 && element('div', {class: 'g-reference-ticks', style: 'height:17px'}, refs.slice().sort((a, b) => a.value - b.value).map(r =>
              element('span', {class: 'g-ref-number', 'data-x': scale(r.value), style: '--x:' + x(r.value), text: r.index,
                title: r.name + ' ' + r.text, ...markData(m, r.row, r.name, false)}))),
            element('div', {class: 'g-rank-ticks', style: 'height:16px'}, ticks.map(value =>
              element('span', {class: 'g-rank-tick', 'data-x': scale(value), style: '--x:' + x(value),
                text: fmt(value, m, unitOf(m).length <= 2)}))),
            element('div', {class: 'g-rank-axis-line'}, ticks.map(value =>
              element('i', {style: '--x:' + x(value)})))));
      };
      const ring = row => {
        const interval = bounds(row);
        return [interval && element('span', {class: 'g-range-line is-excluded', style: '--l:' + x(interval[0]) + ';--r:' + x(interval[1])}),
          element('i', {class: 'g-rank-dot is-excluded' + (REFERENCE_CLASSES.has(row.class) ? ' is-reference' : ''),
            style: '--x:' + x(plotValue(row)) + ';--point:' + shade(plotValue(row), m).ink, 'data-tip': otherTip(m, row),
            'data-g-hover': row.institution,
            ...markData(m, row, REFERENCE_CLASSES.has(row.class) ? otherName(row) : row.institution, false)})];
      };
      function rankRow([name, value]) {
        const row = m.observations.get(name), interval = bounds(row), relay = m.relay.has(name);
        const withUnit = unitOf(m).length <= 2;
        const text = interval ? fmtOriginal(interval[0], m, false) + '–' + fmtOriginal(interval[1], m, withUnit) : fmt(value, m, withUnit);
        const at = x(value);
        const box = element('span', {class: 'g-rank-track', 'aria-hidden': 'true'}, guides(),
          (attached.get(name) || []).map(ring),
          interval && element('span', {class: 'g-range-line', style: '--l:' + x(interval[0]) + ';--r:' + x(interval[1])}),
          element('i', {class: 'g-rank-dot' + (interval ? ' is-interval' : '') + (relay ? ' is-relayed' : ''), style: '--x:' + at,
            'aria-hidden': 'true'}));
        const flag = basisFlag(m,row);
        const extra = (attached.get(name) || []).map(other => otherTip(m, other).split('｜').slice(0, 2).join('，'));
        const trigger = button('', e => openDrawer(name, m.key, e.currentTarget), {
          class: 'g-rank-row ' + selectionClass(name), title: name,
          'aria-label': [metricTip(m, name).replace(/｜/g, '，'), ...extra].join('；'),
          style: '--point:' + shade(value, m).ink,
          dataset: {gHover: name, gInst: name, gFocus: focusId('rank', m.key, name), tip: metricTip(m, name),
            ...asDataset(markData(m, row, name, true))},
        });
        trigger.append(element('span', {class: 'g-rank-name'}, shortName(name),
          flag && element('sup', {class: 'g-basis-flag', 'aria-label': '口徑有差異', text: '†'})), box,
          element('span', {class: 'g-rank-value g-value', text: text + (relay ? ' 轉' : '')}));
        return trigger;
      }
      // A row outside the sample: one observation with its value, and under the name its reason and actual period,
      // written out in full (it wraps; nothing is cut).
      function otherRow(row) {
        const name = otherName(row), reference = REFERENCE_CLASSES.has(row.class);
        const tip = otherTip(m, row);
        const attrs = {class: 'g-rank-row is-excluded' + (reference ? ' is-reference' : '') + ' ' + selectionClass(row.institution),
          title: name, 'aria-label': tip.replace(/｜/g, '，'),
          dataset: {gHover: row.institution, tip, gFocus: focusId('rank-other', m.key, name, row.rawPeriod || row.period, plotValue(row))}};
        const content = [element('span', {class: 'g-rank-name'}, shortName(name)),
          element('span', {class: 'g-rank-track', 'aria-hidden': 'true'}, guides(), ring(row)),
          element('span', {class: 'g-rank-value g-value', text: otherText(m, row, unitOf(m).length <= 2)}),
          element('small', {class: 'g-excluded-tag', 'data-i18n-unit': '', text: reasonText(row)})];
        if (!reference && profiles.has(row.institution)) {
          const trigger = button('', e => openDrawer(row.institution, m.key, e.currentTarget), attrs);
          trigger.append(...content);
          return trigger;
        }
        return element('div', attrs, content);
      }
      const column = (list, render, excluded) => element('div', {class: 'g-rank-columns' + (excluded ? ' is-excluded' : '')},
        element('div', {class: 'g-rank-column'}, axis(), list.map(render)));
      // Rows outside the sample (another basis or period; official, survey and market references) fold into one line
      // on the ranking's own axis: how many, which firms, the span and where the hollow marks fall. Opened, the rows
      // are listed in full; the marks stay in the page while folded.
      function fold(id, list, reference) {
        if (!list.length) return null;
        const bodyId = rootId + '-rank-' + id;
        const open = state.folds.has(id);
        const withUnit = unitOf(m).length <= 2;
        const extent = list.flatMap(row => bounds(row) || [plotValue(row)]);
        const [low, high] = [Math.min(...extent), Math.max(...extent)];
        const span = low === high ? fmtExact(low, m, withUnit) : fmtExact(low, m, false) + '–' + fmtExact(high, m, withUnit);
        const firms = new Set(list.map(otherName)).size;
        const body = element('div', {class: 'g-rank-fold-body', id: bodyId, hidden: !open}, column(list, otherRow, true));
        const toggle = button('', null, {class: 'g-rank-summary' + (reference ? ' is-reference' : ''),
          'aria-expanded': String(open), 'aria-controls': bodyId, 'data-fold': id, 'data-g-focus': focusId('rank-fold', id)});
        toggle.addEventListener('click', () => {
          const opening = body.hidden;
          body.hidden = !opening;
          toggle.setAttribute('aria-expanded', String(opening));
          state.folds[opening ? 'add' : 'delete'](id);
          fitRankAxis();
        });
        toggle.append(
          element('span', {class: 'g-rank-name'},
            element('b', {'data-i18n-unit': '', text: (reference ? '參考值 ' : '不計入 ') + list.length + ' 筆'}),
            element('small', null, element('span', {'data-i18n-unit': '', text: reference ? '官方、調查、市場' : '原因見各列'}),
              reference ? null : [' · ', element('span', {'data-i18n-unit': '', text: firms + ' 家'})])),
          element('span', {class: 'g-rank-track', 'aria-hidden': 'true'}, guides(), list.map(row =>
            element('i', {class: 'g-rank-dot is-excluded is-summary' + (reference ? ' is-reference' : ''),
              style: '--x:' + x(plotValue(row)) + ';--point:' + shade(plotValue(row), m).ink}))),
          element('span', {class: 'g-rank-value g-value'}, span,
            element('i', {class: 'g-fold-chevron', 'aria-hidden': 'true'})));
        return element('div', {class: 'g-rank-fold', 'data-fold': id}, toggle, body);
      }
      // The key names every mark the ranking draws for this metric: colour, interval, relay, notes, hollow and references.
      const shown = rows.map(([name]) => m.observations.get(name));
      const keys = [
        element('span', {class: 'g-rank-key'}, element('i'), '中位數 ' + fmt(m.median, m)),
        element('span', {class: 'g-rank-key is-iqr'}, element('i'), '中間 50%'),
        refs.length ? element('span', {class: 'g-rank-key is-ref', title: refs.map(r => r.name + ' ' + r.text).join('\n')},
          element('i'), '參考值') : null,
        shadeKey('g-rank-key'),
        shown.some(bounds) ? element('span', {class: 'g-rank-key is-interval'}, element('i'),
          element('span', {'data-i18n-unit': '', text: '區間與中點'})) : null,
        rows.some(([name]) => m.relay.has(name)) ? relayKey('g-rank-key is-relay') : null,
        rows.some(([name]) => basisFlag(m, m.observations.get(name))) ? element('span', {class: 'g-rank-key is-flag'},
          element('b', {text: '†'}), element('span', {'data-i18n-unit': '', text: '期間、方法或口徑另有說明'})) : null,
        m.hollow.length ? countKey() : null,
        extraRefs.length ? element('span', {class: 'g-rank-key is-ref-row'}, element('i'),
          element('span', {'data-i18n-unit': '', text: '官方、調查或市場參考值，不計入'})) : null,
      ];
      replaceKeepingFocus(rankPanel, element('div', {class: 'g-rank-heading'},
        element('h4', {text: '各家排名' + (unitOf(m).length > 2 ? '（' + unitOf(m) + '）' : '')}),
        element('div', {class: 'g-rank-keys'}, keys)),
        rows.length ? column(rows, rankRow) : element('p', {class: 'g-empty', text: '此類型沒有提供這項預測。'}),
        fold('excluded', loose, false),
        fold('references', extraRefs, true));
      if (mayMeasure(rankPanel)) fitRankAxis();
    }

    function refreshScatter() {
      const widthChanged = scatterWidth && Math.abs(scatterWidth - drawnScatterWidth) > 2;
      if (!widthChanged && !scatterLabelsDirty) return;
      const metric = byKey.get(state.metric);
      if (metric) { drawScatter(metric); drawHover(); }
    }
    function drawScatter(m) {
      const pair = byKey.get(state.pair || defaultPair(m.key));
      drawnScatterWidth = scatterWidth || 460;
      scatterLabelsDirty = false;
      if (!pair) { scatterPanel.replaceChildren(); return; }
      const pick = metricSelect('另一項指標', key => {
        state.pair = key;
        writeMetricLocation();
        drawScatter(m);
        drawHover();
      }, m.key);
      pick.value = pair.key;
      pick.dataset.gFocus = 'scatter-select';
      const names = m.ranked.map(([n]) => n).filter(n => outlookCompat.has(pair.points, n) && (!state.type || profiles.get(n).type === state.type));
      const count = element('p', {class: 'g-scatter-count', text: names.length + ' 家同時提供兩項預測'});
      replaceKeepingFocus(scatterPanel, element('h4', {text: '兩項預測怎麼搭配'}),
        element('label', {class: 'g-select'}, '另一項指標', pick),
        names.length < 4 ? element('p', {class: 'g-empty', text: '兩項都有數字的機構少於 4 家。'}) : scatterPlot(m, pair, names, drawnScatterWidth), count);
    }

    // Quadrants against each metric's full-sample median (the dashed lines): both above (warm), both below (cool),
    // split or on a line (grey). The corners say which is which.
    const QUADRANTS = [['high', '兩項都高於中位數'], ['low', '兩項都低於中位數'], ['mixed', '一高一低或落在中位數上']];
    const LABEL_FONT = '600 10.5px -apple-system,BlinkMacSystemFont,"PingFang TC","Noto Sans TC",Arial,sans-serif';
    let measureContext;
    const labelWidth = text => {
      if(!measureContext)measureContext=document.createElement('canvas').getContext('2d');
      if (!measureContext) return text.length * 7;
      measureContext.font = LABEL_FONT;
      return measureContext.measureText(text).width;
    };
    function scatterPlot(m, pair, names, width) {
      const W = Math.round(Math.min(Math.max(width || 460, 280), 760));
      const H = Math.round(Math.min(Math.max(W * .8, 290), 470));
      const [left, right, top, bottom] = [52, W - 10, 26, H - 42];
      const scaleX = spanScale(Math.min(m.min, m.median), Math.max(m.max, m.median), .1);
      const scaleY = spanScale(Math.min(pair.min, pair.median), Math.max(pair.max, pair.median), .1);
      const x = value => left + scaleX(value) * (right - left);
      const y = value => bottom - scaleY(value) * (bottom - top);
      const xMid = x(m.median), yMid = y(pair.median);
      const axisLabel = metric => titleOf(metric, true) + (unitOf(metric) ? '（' + unitOf(metric) + '）' : '（匯率）');
      const diagram = svg('svg', {viewBox: '0 0 ' + W + ' ' + H, width: W, height: H, 'aria-label': axisLabel(m) + ' × ' + axisLabel(pair),
        'data-width': W},
        svg('rect', {class: 'g-scatter-bg', x: left, y: top, width: right - left, height: bottom - top}),
        svg('rect', {class: 'g-scatter-q is-high', x: xMid, y: top, width: right - xMid, height: yMid - top}),
        svg('rect', {class: 'g-scatter-q is-low', x: left, y: yMid, width: xMid - left, height: bottom - yMid}),
        svg('path', {class: 'g-scatter-mid', d: 'M' + xMid + ' ' + top + 'V' + bottom + 'M' + left + ' ' + yMid + 'H' + right}),
        svg('text', {x: left, y: 14, class: 'g-axis-label', text: axisLabel(pair)}),
        svg('text', {x: (left + right) / 2, y: H - 5, 'text-anchor': 'middle', class: 'g-axis-label', text: axisLabel(m)}));
      // Ticks: the lowest, the median (bold) and the highest; an end tick that would collide with another is left out.
      const ticks = (metric, at, gap) => {
        const placed = [];
        return [metric.median, metric.min, metric.max].filter((value, i, list) => list.indexOf(value) === i).filter(value => {
          if (placed.some(other => Math.abs(at(other) - at(value)) < gap)) return false;
          placed.push(value);
          return true;
        });
      };
      for (const value of ticks(m, x, 40)) diagram.append(svg('text', {x: x(value), y: bottom + 16, 'text-anchor': 'middle',
        class: value === m.median ? 'g-scatter-tick is-median' : 'g-scatter-tick', text: fmt(value, m, false)}));
      for (const value of ticks(pair, y, 15)) diagram.append(svg('text', {x: left - 6, y: y(value) + 4, 'text-anchor': 'end',
        class: value === pair.median ? 'g-scatter-tick is-median' : 'g-scatter-tick', text: fmt(value, pair, false)}));
      // Corner words go under the points; they and the points are obstacles for the firm labels.
      const boxes = [];
      const overlaps = box => boxes.some(other => box.x0 < other.x1 && box.x1 > other.x0 && box.y0 < other.y1 && box.y1 > other.y0);
      const inside = box => box.x0 >= left + 2 && box.x1 <= right - 2 && box.y0 >= top + 2 && box.y1 <= bottom - 2;
      const show = text => window.outlookI18n?.text(text) ?? text;
      for (const [text, cx, cy, anchor] of [['橫軸偏低、縱軸偏高', left + 6, top + 14, 'start'], ['兩項都偏高', right - 6, top + 14, 'end'],
        ['兩項都偏低', left + 6, bottom - 7, 'start'], ['橫軸偏高、縱軸偏低', right - 6, bottom - 7, 'end']]) {
        const w = labelWidth(show(text));
        boxes.push({x0: anchor === 'end' ? cx - w : cx, x1: anchor === 'end' ? cx : cx + w, y0: cy - 10, y1: cy + 3});
        diagram.append(svg('text', {x: cx, y: cy, 'text-anchor': anchor, class: 'g-scatter-corner', text}));
      }
      const quadrant = (vx, vy) => vx - m.median > 1e-9 && vy - pair.median > 1e-9 ? 'high'
        : m.median - vx > 1e-9 && pair.median - vy > 1e-9 ? 'low' : 'mixed';
      const counts = {high: 0, low: 0, mixed: 0};
      const points = [];
      for (const name of [...names].sort((a, b) => Number(selected(a)) - Number(selected(b)))) {
        const vx = m.points[name], vy = pair.points[name], q = quadrant(vx, vy);
        // A mark drawn over another point's centre hides it from the pointer, so equal and nearly equal pairs step aside
        // along a small spiral until every centre is clear.
        let cx = x(vx), cy = y(vy);
        const clear = selected(name) ? 6.5 : 5.5;
        for (let step = 1; step < 60 && points.some(p => Math.hypot(p.cx - cx, p.cy - cy) < clear - .01); step++) {
          cx = x(vx) + Math.cos(step * 2.4) * clear * Math.sqrt(step);
          cy = y(vy) + Math.sin(step * 2.4) * clear * Math.sqrt(step);
        }
        counts[q]++;
        const tip = [name, titleOf(m) + ' ' + fmt(vx, m), titleOf(pair) + ' ' + fmt(vy, pair),
          QUADRANTS.find(([id]) => id === q)[1]].join('｜');
        const mark = svg('g', {class: 'g-scatter-point is-' + q + ' ' + selectionClass(name), role: 'button', tabindex: '0',
          'aria-label': tip.replace(/｜/g, '，'), 'data-tip': tip, 'data-quadrant': q,
          'data-g-hover': name, 'data-g-focus': focusId('scatter', m.key, name)},
          svg('circle', {cx, cy, r: selected(name) ? 5.5 : 4.5}));
        const open = () => openDrawer(name, m.key, mark);
        mark.addEventListener('click', open);
        mark.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(); } });
        boxes.push({x0: cx - 5.5, x1: cx + 5.5, y0: cy - 5.5, y1: cy + 5.5});
        points.push({name, vx, vy, cx, cy, mark});
      }
      // Firm labels: pinned or viewed firms first, then the ends of each axis, then the points furthest from the
      // medians. A label takes the first free spot around its point; a point without room keeps its name in the tip.
      const ends = new Set(['vx', 'vy'].flatMap(field => {
        const sorted = points.slice().sort((a, b) => a[field] - b[field]);
        return [sorted[0]?.name, sorted[sorted.length-1]?.name];
      }));
      const distance = p => Math.hypot(scaleX(p.vx) - scaleX(m.median), scaleY(p.vy) - scaleY(pair.median));
      const order = points.slice().sort((a, b) => Number(selected(b.name)) - Number(selected(a.name)) ||
        Number(ends.has(b.name)) - Number(ends.has(a.name)) || distance(b) - distance(a) || compareNames(a.name, b.name));
      let unlabelled = 0;
      for (const p of order) {
        const text = shortName(p.name), w = labelWidth(show(text)), h = 12;
        const towardCentre = p.cx > (left + right) / 2 ? -1 : 1;
        const spots = [[towardCentre, 0], [-towardCentre, 0], [towardCentre, -1], [towardCentre, 1], [-towardCentre, -1],
          [-towardCentre, 1], [0, -1], [0, 1]].map(([sx, sy]) => {
          const x0 = sx > 0 ? p.cx + (sy ? 5 : 8) : sx < 0 ? p.cx - (sy ? 5 : 8) - w : p.cx - w / 2;
          const y0 = sy > 0 ? p.cy + (sx ? 4 : 7) : sy < 0 ? p.cy - (sx ? 4 : 7) - h : p.cy - h / 2;
          return {x0, x1: x0 + w, y0, y1: y0 + h};
        });
        let spot = spots.find(box => inside(box) && !overlaps(box));
        if (!spot && selected(p.name)) spot = spots.find(inside);
        if (!spot) { unlabelled++; continue; }
        boxes.push(spot);
        p.mark.dataset.labelled = 'true';
        p.mark.append(svg('text', {class: 'g-scatter-label', x: spot.x0, y: spot.y1 - 2.5, text}));
      }
      // Pinned and viewed firms come last in the list, so they are drawn on top.
      for (const p of points) diagram.append(p.mark);
      const legend = element('div', {class: 'g-scatter-legend'},
        QUADRANTS.map(([id, text]) => element('span', {class: 'g-scatter-key is-' + id},
          element('i', {'aria-hidden': 'true'}), element('span', {'data-i18n-unit': '', text}), ' ', element('b', {text: String(counts[id])}))),
        element('span', {class: 'g-scatter-key is-median'}, element('i', {'aria-hidden': 'true'}),
          element('span', {'data-i18n-unit': '', text: '虛線＝各項全樣本中位數（軸上粗體）'})),
        unlabelled ? element('span', {class: 'g-scatter-key is-hint'},
          element('span', {'data-i18n-unit': '', text: '未標名的點：滑過或點選看機構'})) : null);
      return element('div', {class: 'g-scatter-figure'}, diagram, legend);
    }

    const themeViews = group('議題檢視');
    const themeSort = group('議題排序');
    const themeControls = element('div', {class: 'g-controls'}, themeViews, themeSort);
    const themesContent = element('div');
    const themeGrid = element('div', {class: 'g-themes'});
    const stanceWrap = element('div', {class: 'g-stance-table-wrap', tabindex: '0', role: 'region', 'aria-label': '機構議題立場總表'});
    const themeTypes = group('立場總表機構類型');
    const themeSearch = searchBox('搜尋立場總表機構', q => { state.themeQuery = q; drawStanceTable(); });
    const allStances = group('表態議題數');
    const stanceTablePanel = element('div', null, element('div', {class: 'g-controls g-stance-controls'},
      themeTypes, themeSearch, allStances), stanceWrap);
    // A7: the colour key becomes an endnote; the full key is drawn inside each theme window.
    const themeLegendNote = ['方向題依各題的方向排列，例如利率從低到高、信用從偏多到偏空。', '分類題依觀點數由多到少排列。'].join('\n');
    if (themes.length) {
      const themeSection = section('g-themes', '議題地圖', themeControls, themesContent);
      noteAt(themeSection.firstChild, themeLegendNote);
      root.append(themeSection);
    }

    function themeOrder() {
      const concentration = t => (t.largest?.list.length || 0) / (t.stances.length || 1);
      const order = [...themes];
      if (state.themeSort === 'split') {
        order.sort((a, b) => Number(directional(b)) - Number(directional(a)) ||
          (directional(a) && directional(b) ? concentration(a) - concentration(b) : 0));
      }
      if (state.themeSort === 'cover') order.sort((a, b) => b.stances.length - a.stances.length);
      return order;
    }

    function drawThemes() {
      if (!themes.length) return;
      setSegment(themeViews, [['cards', '議題卡'], ['table', '立場總表']], state.themeView, view => {
        state.themeView = view;
        drawThemes();
      });
      themeSort.hidden = state.themeView !== 'cards';
      if (state.themeView === 'table') {
        if (!stanceTablePanel.isConnected) themesContent.replaceChildren(stanceTablePanel);
        drawStanceTable();
        return;
      }
      if (!themeGrid.isConnected) themesContent.replaceChildren(themeGrid);
      setSegment(themeSort, [['default', '依主題順序'], ['split', '分歧最大'], ['cover', '最多機構談']], state.themeSort,
        order => { state.themeSort = order; drawThemes(); });
      replaceKeepingFocus(themeGrid, ...themeOrder().map(themeCard));
      drawHover();
    }

    // The title links to the evidence and full institution list in the chapter.
    function themeLink(t, text, className) {
      return element('a', {href: '#theme-' + t.id, class: className, 'data-theme-link': t.id, title: t.title, text,
        'data-g-focus': focusId('theme-link', className, t.id)});
    }
    function themeCard(t) {
      return element('article', {id: 'g-theme-' + t.id, class: 'g-theme', 'data-theme': t.id},
        element('h3', null, themeLink(t, t.title, 'g-theme-open')),
        themeFigure(t),
        t.consensus && element('p', {class: 'g-theme-consensus', text: t.consensus}));
    }

    const focusable = box => [...box.querySelectorAll('button:not([disabled]),a[href],input,select,[tabindex]:not([tabindex="-1"])')]
      .filter(node => node.getClientRects().length && !node.closest('[hidden]'));
    // Escape, a backdrop click and Tab stay with the window that is on top.
    function modalBehaviour(dialog, close) {
      dialog.addEventListener('click', e => {
        if (e.target !== dialog) return;
        const box = dialog.getBoundingClientRect();
        if (e.clientX < box.left || e.clientX > box.right || e.clientY < box.top || e.clientY > box.bottom) close();
      });
      dialog.addEventListener('cancel', e => { e.preventDefault(); close(); });
      dialog.addEventListener('keydown', e => {
        if (e.key === 'Escape') {
          e.preventDefault();
          close();
          return;
        }
        if (e.key !== 'Tab') return;
        const items = focusable(dialog);
        const current = document.activeElement;
        const outside = !dialog.contains(current) || !items.includes(current);
        const destination = e.shiftKey && (outside || current === items[0]) ? items[items.length-1]
          : !e.shiftKey && (outside || current === items[items.length-1]) ? items[0] : null;
        if (destination) { e.preventDefault(); destination.focus(); }
      });
    }
    // Search results lead to the theme's chapter section.
    function openTheme(id) {
      const target = themeById.has(id) && document.getElementById('theme-' + id);
      if (!target) return false;
      target.scrollIntoView({block: 'start'});
      const heading = target.querySelector('.subhead') || target;
      if (!heading.matches('a,button,[tabindex]')) heading.tabIndex = -1;
      heading.focus({preventScroll: true});
      return true;
    }

    // @theme in a chapter (editorial.theme_block): the overview's distribution curve with each camp's firms on hover,
    // the consensus and divergence lines, and the camps with a one-line summary per firm. Names open the drawer.
    const campTip = c => c.full + ' · ' + c.list.length + ' 個觀點\n' + c.list.map(s => shortName(s.institution)).join('、');
    function themeFigure(t) {
      const camps = t.camps.filter(c => c.list.length);
      if (!directional(t)) camps.sort((a,b) => b.list.length - a.list.length);
      const shares = pct(t.camps);
      const bar = element('div', {class:'stance-stack', 'aria-hidden':'true'}, camps.map(c =>
        element('span', {class:'stance-segment', 'data-tone':c.tone, 'data-position':c.id,
          'data-count':c.list.length, style:'--votes:'+c.list.length, 'data-tooltip':campTip(c)},
        element('b', {text:String(c.list.length)}))));
      const labels = camps.map(c => element('span', {class:'theme-hit', tabindex:'0', role:'img',
        'data-position':c.id, 'data-tooltip':campTip(c),
        'aria-label':c.full + ' ' + c.list.length + ' 個觀點（' + shares.get(c.id) + '%）'},
        element('i', {'data-tone':c.tone}), element('span', {'data-i18n-unit':'', text:c.short}),
        element('b', {text:String(c.list.length)})));
      return element('figure', {class:'theme-curve', 'data-theme':t.id, 'data-kind':directional(t) ? 'directional' : 'category'},
        bar, element('figcaption', {class:'g-theme-legend'}, labels));
    }
    function themeCamps(t) {
      return t.camps.filter(c => c.list.length).map(c => element('div', {class: 'theme-camp', 'data-position': c.id},
        element('h4', null, element('span', {class: 'g-tag', 'data-tone': c.tone, text: c.short}), ' ',
          element('span', {class: 'theme-camp-name', text: c.full}), ' ', element('b', {text: String(c.list.length)})),
        element('ul', null, [...c.list].sort((a, b) => pinOrder(a.institution, b.institution) ||
          compareNames(a.institution, b.institution)).map(s => element('li', {'data-name': s.institution},
          profiles.has(s.institution) ? institutionButton(s.institution, shortName(s.institution), 'g-text-link theme-inst',
            'theme-' + t.id) : element('span', {class: 'theme-inst', text: shortName(s.institution)}),
          element('span', {class: 'theme-summary', text: s.summary}))))));
    }
    // Count distinct published views, not probability. A tile always means one
    // observation. All rows in a topic use the same zero and tile width.
    function inArticleDistribution(t, root) {
      const live = t.camps.filter(c => c.list.length);
      if (!live.length || !root) return;
      const order = directional(t) ? live : live.slice().sort((a,b) => b.list.length - a.list.length);
      const shares = pct(t.camps);
      const limit = Math.max(...live.map(c => c.list.length));
      root.style.setProperty('--most', String(limit));
      const label = text => element('span', {'data-i18n-unit':'', text});
      const head = element('div',{class:'view-columns'},label('每格代表一個觀點'),label('觀點數'),label('占比'));
      const rows = order.map(c => {
        const n = c.list.length;
        const name = t.positions.find(p => p.id===c.id)?.label || c.full;
        return element('button',{type:'button',class:'view-option','aria-haspopup':'dialog',
          'data-opinion':c.id,'data-tone':c.tone,'data-count':n},
          element('span',{class:'view-label','data-i18n-unit':'',text:name}),
          // A repeating gradient can round a fractional step down in WebKit,
          // painting a partial extra vote. Give each observation its own cell.
          element('span',{class:'view-tiles','aria-hidden':'true'},
            element('i',{style:'--votes:'+n},c.list.map(()=>element('span')))),
          element('b',{class:'view-n',text:String(n)}),
          element('span',{class:'view-share',text:shares.get(c.id)+'%'}),
          element('span',{class:'view-next','aria-hidden':'true'}));
      });
      root.replaceChildren(head,...rows);
    }
    function drawThemeBlocks() {
      for (const block of document.querySelectorAll('[data-theme-block]')) {
        const t = themeById.get(block.dataset.themeBlock);
        if (!t) continue;
        inArticleDistribution(t,block.closest('.topic')?.querySelector('.view-split'));
        block.querySelector('.theme-figure')?.replaceChildren(
          element('p', {class: 'theme-count'}, element('span', {'data-i18n-unit': '', text: '立場分布'}), ' ',
            element('small', {'data-i18n-unit': '', text: t.stances.length + ' 個觀點'})), themeFigure(t));
        const list = block.querySelector('.theme-camp-list');
        if (list) replaceKeepingFocus(list, ...themeCamps(t));
        block.classList.add('is-drawn');
      }
    }

    function drawStanceTable() {
      typeControls(themeTypes, stanceProfiles, state.themeType, type => { state.themeType = type; drawStanceTable(); });
      setSegment(allStances, [[false, '至少 3 題'], [true, '全部']], state.allStances, value => {
        state.allStances = value;
        drawStanceTable();
      });
      const list = stanceProfiles.filter(p => (state.allStances || p.stances.size >= 3 || selected(p.name)) &&
        (!state.themeType || state.themeType === p.type) && matchesQuery(p, state.themeQuery));
      list.sort((a, b) => pinOrder(a.name, b.name) || b.stances.size - a.stances.size || compareNames(a.name, b.name));
      const head = element('thead', null, element('tr', null, element('th', {scope: 'col', text: '顯示 ' + list.length + ' 家'}),
        themes.map(t => element('th', {scope: 'col', 'data-theme': t.id},
          themeLink(t, themeName(t), 'g-text-link'),
          stanceBar(t)))));
      const body = element('tbody', null, list.map(p => element('tr', {
        'data-name': p.name, 'data-g-hover': p.name, class: selectionClass(p.name),
      }, element('th', {scope: 'row'}, institutionButton(p.name, shortName(p.name), 'g-text-link', 'stance-profile')),
      themes.map(t => {
        const stance = p.stances.get(t.id);
        if (!stance) return element('td');
        const pos = position(t, stance.position);
        const label = [p.name, t.title, pos.full, stance.summary].filter(Boolean);
        return element('td', null, button('', e => openDrawer(p.name, null, e.currentTarget), {
          class: 'g-stance-cell', 'data-tone': pos.tone, 'data-position': stance.position, 'data-theme': t.id,
          'aria-label': label.join('，'), 'data-tip': label.join('｜'), 'data-g-focus': focusId('stance-cell', p.name, t.id),
        }, element('span', {text: pos.short})));
      }))));
      const top = stanceWrap.scrollTop, left = stanceWrap.scrollLeft;
      replaceKeepingFocus(stanceWrap, element('table', {class: 'g-stance-table'}, head, body),
        !list.length && emptyState('目前沒有符合條件的機構。', () => {
          state.themeType = '';
          state.themeQuery = themeSearch.value = '';
          state.allStances = true;
          drawStanceTable();
          themeSearch.focus();
        }));
      stanceWrap.scrollTo(left, top);
    }

    // A5: the institution list lives in a window opened from the contents rail.
    const instModal = element('dialog', {class: 'g-modal g-inst-modal', 'aria-labelledby': 'g-inst-modal-title'});
    const instTypes = group('機構一覽類型');
    const instSearch = searchBox('搜尋機構一覽', q => { state.instQuery = q; drawInstitutions(); });
    const instList = element('ul', {class: 'g-inst-list'});
    const instStatus = element('p', {class: 'g-modal-status'});
    let instOpener = null;
    instModal.append(element('header', {class: 'g-modal-head'},
      element('div', {class: 'g-modal-titles'}, element('h2', {id: 'g-inst-modal-title', tabindex: '-1', text: '機構一覽'})),
      element('div', {class: 'g-modal-actions'}, button('關閉', () => closeInstitutions(), {class: 'g-close'}))),
    element('div', {class: 'g-modal-body'}, element('div', {class: 'g-controls'}, instSearch, instTypes), instStatus, instList));
    modalBehaviour(instModal, () => closeInstitutions());
    instModal.addEventListener('close', () => {
      if (instModal.open) return;
      if (instOpener?.isConnected) instOpener.focus({preventScroll: true});
      instOpener = null;
    });
    // With a name (a search result), the list opens filtered to that firm and its drawer opens on top.
    function openInstitutions(opener = document.activeElement, name = '') {
      if (!instModal.open) {
        instOpener = opener instanceof Element && opener !== document.body ? opener : null;
        state.instType = '';
        state.instQuery = name.toLowerCase();
        instSearch.value = name;
      }
      hideTip();
      drawInstitutions(true);
      if (!instModal.open) outlookCompat.openDialog(instModal);
      instModal.querySelector('.g-modal-body').scrollTop = 0;
      const row = name && [...instList.querySelectorAll('.g-inst-row')].find(item => item.dataset.gInst === name);
      if (row) openDrawer(name, null, row);
      else instSearch.focus({preventScroll: true});
    }
    function closeInstitutions() {
      if (instModal.open) instModal.close();
    }

    const coverageOrder = all.slice().sort((a, b) => (b.numbers.length + b.stances.size) -
      (a.numbers.length + a.stances.size) || compareNames(a.name, b.name));
    const stanceOrder = [...new Set([...STANCE_PRIORITY, ...themes.map(t => t.id)])];
    function drawInstitutions(force = false) {
      if (!force && !instModal.open) return;
      typeControls(instTypes, all, state.instType, type => { state.instType = type; drawInstitutions(); });
      const list = coverageOrder.filter(p => (!state.instType || p.type === state.instType) && matchesQuery(p, state.instQuery));
      replaceKeepingFocus(instList, ...list.map(p => element('li', null,
        institutionButton(p.name, p.name, 'g-inst-row ' + selectionClass(p.name), 'institution-list',
          element('b', {class: 'g-inst-name', text: p.name}),
          element('span', {class: 'g-inst-type', text: TYPE_LABEL[p.type]}),
          element('span', {class: 'g-inst-forecasts', text: p.numbers.length + ' 項預測'}),
          element('span', {class: 'g-inst-themes', text: p.stances.size + ' 個議題'})))),
      !list.length && emptyState('目前沒有符合條件的機構。', () => {
        state.instType = '';
        state.instQuery = instSearch.value = '';
        drawInstitutions();
        instSearch.focus();
      }));
      instStatus.textContent = '顯示 ' + list.length + ' 家';
    }

    const drawer = element('dialog', {class: 'g-drawer', role: 'dialog', 'aria-modal': 'true', 'aria-labelledby': 'g-drawer-title', tabindex: '-1'});
    const pinStatus = element('span', {class: 'g-pin-status', role: 'status'});
    const drawerPin = button('釘選比較', () => togglePin(drawerName), {class: 'g-drawer-pin'});
    function updateDrawerPin() {
      const pinned = state.pins.includes(drawerName);
      drawerPin.textContent = pinned ? '取消釘選' : '釘選比較';
      drawerPin.setAttribute('aria-pressed', String(pinned));
      drawerPin.setAttribute('aria-disabled', String(!pinned && state.pins.length >= 3));
      pinStatus.textContent = state.pins.length >= 3 ? '已釘選 3 家，移除一張標籤即可換一家。' : '已釘選 ' + state.pins.length + '／3 家';
    }

    function forecastDifferences(p) {
      return p.numbers.map(m => {
        const value = m.points[p.name];
        const highRank = 1 + m.ranked.filter(([, v]) => v - value > 1e-8).length;
        const lowRank = 1 + m.ranked.filter(([, v]) => value - v > 1e-8).length;
        const high = value > m.median;
        const rank = high ? highRank : lowRank;
        const scale = Math.max(m.max - m.median, m.median - m.min) || 1;
        return {m, value, high, rank, distance: Math.abs(value - m.median) / scale};
      }).filter(({m, distance, rank}) => distance > 1e-8 && rank <= Math.max(1, Math.ceil(m.count / 4)))
        .sort((a, b) => a.rank / a.m.count - b.rank / b.m.count || b.distance - a.distance).slice(0, 3);
    }

    function profileSources(p) {
      const list = new Map();
      function add(id, fallback) {
        const original = sources[id];
        const title = original?.title || fallback?.source_title;
        const url = original ? original.url || original.also : fallback?.url;
        const date = original?.date || original?.published || fallback?.published;
        const key = url || id || title;
        if (title && key && !list.has(key)) list.set(key, {title, url, date});
      }
      for (const s of p.stances.values()) add(s.source, s);
      for (const m of p.numbers) {
        const observation = m.observations.get(p.name);
        add(observation?.source);
      }
      return [...list.values()];
    }

    function openDrawer(name, metricKey, trigger = document.activeElement) {
      const p = profiles.get(name);
      if (!p) return;
      if (!drawer.open) {
        lastFocus = trigger === document.body ? document.getElementById('search-open') : trigger;
        lastFocusKey = trigger?.dataset.gFocus;
      }
      drawerName = name;
      const differences = forecastDifferences(p);
      const links = profileSources(p);
      const body = element('div', {class: 'g-drawer-body'});
      body.append(element('div', {class: 'g-drawer-actions'}, drawerPin, pinStatus));
      if (differences.length) body.append(element('section', {class: 'g-differences'},
        element('h4', {text: '相對機構預測分布偏高或偏低的項目'}),
        element('ul', null, differences.map(({m, value, high, rank}) => {
          const row = m.observations.get(name);
          // The period and basis follow the value they describe, so the ranking clause stays last in both languages.
          return element('li', {text: titleOf(m, true) + ' ' + fmt(value, m) +
            '（' + [timing(m,row), row?.basis || sampleOf(m), methodNote(row)].filter(Boolean).join(' · ') + '）' +
            '，' + m.count + ' 家中' +
            (rank === 1 ? (high ? '最高' : '最低') : '第 ' + rank + (high ? ' 高' : ' 低')) + '，' + delta(value, m)});
        }))));
      body.append(element('h4', {text: '議題立場'}));
      if (!p.stances.size) body.append(element('p', {class: 'g-basis', text: '目前收錄這家的數值預測。'}));
      for (const id of stanceOrder.filter(key => p.stances.has(key))) {
        const t = themeById.get(id), s = p.stances.get(id), pos = position(t, s.position);
        body.append(element('div', {class: 'g-view'}, element('div', null, element('b', {text: themeName(t)}),
          element('span', {class: 'g-tag', 'data-tone': pos.tone, text: pos.full})),
          element('p', {text: s.summary})));
      }
      if (p.oneLiner && ![...p.stances.values()].some(s => (s.summary || '').trim() === p.oneLiner.trim())) body.append(element('p', {class: 'g-one-liner', text: p.oneLiner}));
      // R5: each number links to its comparison chart; numbers outside a sample say why, and conditional
      // scenarios are labelled as such (the scenario chart is linked where the report has one).
      const viewLink = key => {
        const href = typeof window.outlookViewHash === 'function' ? window.outlookViewHash(key) : '';
        return href && element('a', {class: 'g-view-link', href, text: '看比較圖', onclick: leaveForChart});
      };
      const own = row => canon(row.institution || '') === name;
      const excluded = metrics.flatMap(m => outlookCompat.has(m.points, name) ? [] :
        m.hollow.filter(own).map(row => ({m, row})));
      const scenarioRows = m => typeof window.outlookScenarios === 'function' ? window.outlookScenarios(m.key)
        : (m.others || []).filter(scenarioRow);
      const scenarios = metrics.flatMap(m => scenarioRows(m).filter(own).map(row => ({m, row})));
      if (p.numbers.length) {
        body.append(element('h4', {text: '數字與中位數比較'}));
        for (const m of p.numbers) {
          const value = m.points[name], x = spanScale(m.min, m.max);
          body.append(element('div', {class: 'g-num', id: m.key === metricKey ? 'g-num-focus' : null,
            ...markData(m, m.observations.get(name), name, true)},
            element('b', {text: titleOf(m) + ' · ' + periodOf(m)}),
            element('strong', {class: 'g-value', text: observationText(m, name)}),
            element('div', {class: 'g-bullet', title: '全樣本 ' + rangeText(m.min, m.max, m) + '，中位數 ' + fmt(m.median, m)},
              element('i', {style: 'left:' + x(m.median) * 100 + '%'}),
              element('span', {style: 'left:' + x(value) * 100 + '%;background:' + shade(value, m).ink})),
            element('small', null, delta(value, m) + ' · ' + m.count + ' 家中位數 ' + fmt(m.median, m), ' ', viewLink(m.key))));
        }
      }
      if (excluded.length || scenarios.length) {
        body.append(element('h4', {text: '不計入的其他觀測'}));
        for (const {m, row} of excluded) body.append(element('div', {class: 'g-num is-excluded', ...markData(m, row, name, false)},
          element('b', {text: titleOf(m) + ' · ' + periodOf(m)}),
          element('strong', {class: 'g-value', text: otherText(m, row)}),
          element('small', null, element('span', {class: 'g-excluded-tag', 'data-i18n-unit': '', text: reasonText(row)}),
            ' ', viewLink(m.key))));
        for (const {m, row} of scenarios) {
          const href = typeof scenarioChart === 'function' ? scenarioChart(row) : '';
          body.append(element('div', {class: 'g-num is-scenario', 'data-institution': name, 'data-metric': m.key, 'data-counted': 'false',
            'data-scenario': 'true'},
            element('b', {text: titleOf(m) + ' · ' + (row.rawPeriod || row.period)}),
            element('strong', {class: 'g-value', text: otherText(m, row)}),
            element('small', null, element('span', {class: 'g-excluded-tag is-scenario', 'data-i18n-unit': '', text: '條件情境，不屬預測'}),
              [row.scenario, row.rawBasis || row.basis].filter(Boolean)[0] ? ' ' + [row.scenario, row.rawBasis || row.basis].filter(Boolean)[0] : '',
              href && ' ', href && element('a', {class: 'g-view-link', href, text: '看情境圖', onclick: leaveForChart}))));
        }
      }
      if (links.length) body.append(element('h4', {text: '原文連結'}), element('ul', {class: 'g-drawer-sources'},
        links.map(({title, url, date}) => {
          const label = title + (date ? ' · ' + date : '');
          return element('li', null, /^https?:\/\//i.test(url || '') ?
            element('a', {href: url, target: '_blank', rel: 'noopener noreferrer', text: label + ' ↗'}) : label);
        })));
      if (data.reportHref != null) body.append(element('a', {class: 'g-text-link',
        href: data.reportHref + '?inst=' + encodeURIComponent(name) + '#macro', text: '在完整報告中標亮這家機構 →'}));
      drawer.replaceChildren(element('header', null, element('div', null, element('h3', {id: 'g-drawer-title', text: p.name}),
        element('small', {text: TYPE_LABEL[p.type]})), button('關閉', closeDrawer, {class: 'g-close'})), body);
      updateDrawerPin();
      hideTip();
      drawer.inert = false;
      if (!drawer.open) outlookCompat.openDialog(drawer);
      drawer.classList.add('is-open');
      drawer.scrollTop = 0;
      drawer.focus({preventScroll: true});
    }

    // A link from the drawer to a chart below closes the overview windows first, then follows the anchor.
    function leaveForChart() {
      closeDrawer();
      closeInstitutions();
    }
    function closeDrawer() {
      if (!drawer.open) return;
      drawer.close();
    }
    drawer.addEventListener('close', () => {
      if (drawer.open) return;
      drawer.classList.remove('is-open');
      drawerName = '';
      focusOn(lastFocus, lastFocusKey);
    });
    drawer.addEventListener('click', e => {
      if (e.target !== drawer) return;
      const box = drawer.getBoundingClientRect();
      if (e.clientX < box.left || e.clientX > box.right || e.clientY < box.top || e.clientY > box.bottom) closeDrawer();
    });
    drawer.addEventListener('keydown', e => {
      if (e.key === 'Escape') {
        e.preventDefault();
        closeDrawer();
      }
      if (e.key !== 'Tab') return;
      const focusable = [...drawer.querySelectorAll('button:not([disabled]),a[href]')];
      const current = document.activeElement;
      const destination = e.shiftKey && (current === drawer || current === focusable[0]) ? focusable[focusable.length-1]
        : !e.shiftKey && current === focusable[focusable.length-1] ? focusable[0] : null;
      if (destination) { e.preventDefault(); destination.focus(); }
    });

    const methods = element('details', {class: 'g-methods', id: 'g-methods'},
      element('summary', {text: '來源與口徑'}),
      element('p', {text: (meta.cutoff ? '研究截止日 ' + meta.cutoff : '') + (meta.prepared ? ' · 整理日 ' + meta.prepared : '')}),
      element('dl', null,
        element('dt', {text: '可比預測點位數 ' + metrics.reduce((n, m) => n + m.count, 0)}),
        element('dd', {text: '每項指標中，每家機構的一筆可比預測計一點。'}),
        element('dt', {text: '議題立場數 ' + themes.reduce((n, t) => n + t.stances.length, 0)}),
        element('dd', {text: '每個議題中，每家機構歸納出的主要立場計一筆。'}),
        element('dt', {text: '機構或團隊數 ' + all.length}),
        element('dd', {text: '合計 ' + numericProfiles.length + ' 家有數字、' + stanceProfiles.length + ' 家有立場，其中 ' +
          all.filter(p => p.numbers.length && p.stances.size).length + ' 家兩者都有。'})),
      element('p', {text: '「轉」表示採用媒體或第三方轉述；官方預測、調查和市場定價列為參考值。'}),
      document.getElementById('forecast-methods') && element('a', {href: '#forecast-methods', text: '各指標口徑與來源 →'}));
    const tip = element('div', {class: 'g-tip', id: rootId + '-tooltip', role: 'tooltip', hidden: true});
    root.append(methods, instModal, drawer, tip);
    // A7: the endnotes point back to the appendix's methods and sources, which stay in place. The shared module
    // keeps this item after the list whenever it redraws the section (the id lets a remount replace it).
    notes?.append(element('p', {class: 'endnotes-more', id: 'endnotes-methods'},
      element('a', {href: '#methods', 'data-i18n-unit': '', text: '方法與來源 ↑'})));

    function drawHover() {
      const matching = hovered ? new Set(root.querySelectorAll('[data-g-hover="' + CSS.escape(hovered) + '"]')) : new Set();
      for (const active of root.querySelectorAll('.is-hovered')) {
        if (!matching.has(active)) active.classList.remove('is-hovered');
      }
      for (const active of matching) active.classList.add('is-hovered');
    }
    function highlight(target) {
      const name = target?.closest('[data-g-hover]')?.dataset.gHover || '';
      if (name !== hovered) {
        hovered = name;
        drawHover();
      }
    }
    function showTip(target) {
      if (!target) { hideTip(); return; }
      if (lastTip !== target) {
        hideTip();
        lastTip = target;
        target.setAttribute('aria-describedby', tip.id);
        // i18n: The source's separators define tooltip rows.
        const source = window.outlookI18n?.sourceAttr(target, 'data-tip') ?? target.dataset.tip;
        tip.replaceChildren(...source.split('｜').map(line => element('div', {text: line})));
      }
      tip.hidden = false;
      const box = target.getBoundingClientRect();
      tip.style.left = Math.max(8, Math.min(innerWidth - tip.offsetWidth - 8, box.left + (box.width - tip.offsetWidth) / 2)) + 'px';
      tip.style.top = Math.max(8, box.top > tip.offsetHeight + 12 ? box.top - tip.offsetHeight - 8 :
        Math.min(box.bottom + 8, innerHeight - tip.offsetHeight - 8)) + 'px';
    }
    function hideTip() {
      lastTip?.removeAttribute('aria-describedby');
      lastTip = null;
      tip.hidden = true;
    }
    for (const kind of ['pointerover', 'focusin']) root.addEventListener(kind, e => {
      highlight(e.target);
      showTip(e.target.closest('[data-tip]'));
    });
    for (const kind of ['pointerout', 'focusout']) root.addEventListener(kind, e => {
      const next = e.relatedTarget;
      if (next instanceof Element && root.contains(next)) {
        highlight(next);
        if (!lastTip?.contains(next)) hideTip();
      } else {
        highlight(null);
        hideTip();
      }
    });
    root.addEventListener('scroll', hideTip, true);
    addEventListener('scroll', hideTip, {passive: true});

    document.addEventListener('change', e => { if (e.target.closest('#institution-dialog,#institution-open')) readView(); });
    // The masthead currently uses buttons. Its delegated handler saves the new choice before this listener runs.
    document.addEventListener('click', e => { if (e.target.closest('#institution-results [data-pick],#institution-clear')) readView(); });
    addEventListener('popstate', () => {
      const url = new URL(location.href);
      const metricLocation = isMetricLocation(url);
      if (!metricLocation && !url.hash.startsWith('#g-')) return;
      if (metricLocation) {
        const key = url.searchParams.get('metric');
        const pair = url.searchParams.get('pair');
        setMetric(byKey.has(key) ? key : initialMetric, pair);
      }
      // A history entry without an institution parameter predates the later choice in this tab.
      const choice = url.searchParams.has('inst') ? locationInstitution() : '';
      if (choice !== state.view && typeof setInstitution === 'function') setInstitution(choice, false);
      readView(choice);
    });
    document.addEventListener('outlook:metric', e => openMetric(e.detail?.key));

    drawMatrixTypes();
    const initialUrl = new URL(location.href);
    // Other anchors may inherit a previous metric in the query. They retain their own destination.
    if (isMetricLocation(initialUrl) && initialUrl.searchParams.has('metric')) {
      const key = initialUrl.searchParams.get('metric');
      const pair = initialUrl.searchParams.get('pair');
      requestAnimationFrame(() => { if (setMetric(key, pair)) focusMetric(); });
    }
    if (state.metric) state.pair = defaultPair(state.metric);
    updateSelection();
    readView();
    drawThemeBlocks();
    return {openDrawer, closeDrawer, openTheme, openMetric, openInstitutions, closeInstitutions,
      institutionNames: () => coverageOrder.map(p => p.name)};
  }

  global.mountGlance = mountGlance;
})(typeof window !== 'undefined' ? window : globalThis);

function prepareWorkbenchTabs(charts, initialTarget) {
  const root=$('#workbench');
  const toolbar=$('.workbench-toolbar',root), tablist=$('.workbench-nav',root);
  const tabs=$$('a',tablist);
  const panels=tabs.map(tab=>document.getElementById(tab.hash.slice(1)));
  const shortcuts=panels.map(panel=>$('.workbench-charts[data-panel="'+panel.id+'"]',toolbar));
  const storageKey='outlook-workbench-chapter';
  const untilFound='onbeforematch' in document.documentElement;
  let selected=-1, remembered, jump;
  try { remembered=localStorage.getItem(storageKey); } catch {}

  function size(){
    root.style.setProperty('--workbench-toolbar-height',toolbar.offsetHeight+'px');
  }
  function showTab(tab){
    // Scroll only the tab strip, even when focus is set from elsewhere in the report.
    const strip=tablist.getBoundingClientRect(), box=tab.getBoundingClientRect();
    if(box.left<strip.left)tablist.scrollLeft+=box.left-strip.left;
    if(box.right>strip.right)tablist.scrollLeft+=box.right-strip.right;
  }
  function storePanel(){
    const id=panels[selected].id;
    if(history.state?.outlookWorkbench!==id)
      try { history.replaceState({...history.state,outlookWorkbench:id},''); } catch {}
  }
  function select(index,{mount=true,keepToolbar=false,remember=true}={}){
    if(index<0)return;
    if(index===selected){
      storePanel();
      if(mount)mountPanel(index);
      return;
    }
    jump?.abort();
    const previousTop=keepToolbar?toolbar.getBoundingClientRect().top:0;
    const stickyTop=parseFloat(getComputedStyle(toolbar).top);
    const wasSticky=keepToolbar&&Math.abs(previousTop-stickyTop)<=2;
    selected=index;
    tabs.forEach((tab,i)=>{
      const active=i===index;
      tab.setAttribute('aria-selected',String(active));
      tab.tabIndex=active?0:-1;
      if(active)panels[i].removeAttribute('hidden');
      else panels[i].setAttribute('hidden',untilFound?'until-found':'');
      if(shortcuts[i])shortcuts[i].hidden=!active;
    });
    storePanel();
    size();
    showTab(tabs[index]);
    if(remember){
      remembered=panels[index].id;
      try { localStorage.setItem(storageKey,remembered); } catch {}
    }
    if(mount)mountPanel(index);
    if(wasSticky){
      const first=$('[data-chart]',panels[index]);
      if(first)scrollBy({top:first.getBoundingClientRect().top-stickyTop-toolbar.offsetHeight-12,behavior:'instant'});
    }else if(keepToolbar){
      const shift=toolbar.getBoundingClientRect().top-previousTop;
      if(Math.abs(shift)>1)scrollBy({top:shift,behavior:'instant'});
    }
  }
  function mountPanel(index){
    if(charts.mountAll({root:panels[index]}))window.outlookNotes.refresh();
  }
  function reveal(element){
    const panel=element?.closest('.workbench');
    if(!panel)return false;
    select(panels.indexOf(panel));
    return true;
  }

  function scrollToTarget(element){
    jump?.abort();
    const controller=jump=new AbortController();
    const {signal}=controller;
    const options={once:true,capture:true,signal};
    let lastScroll=scrollY;
    function align(){
      if(signal.aborted||!element.isConnected||element.closest('[hidden]'))return;
      element.scrollIntoView({behavior:'instant'});
      lastScroll=scrollY;
    }
    function settle(){
      // Chart controls, note numbers and plot labels settle after the initial draw.
      if(Math.abs(scrollY-lastScroll)<innerHeight/4)align();
      else controller.abort();
    }
    for(const type of ['wheel','pointerdown','touchstart','keydown','hashchange','pagehide'])
      addEventListener(type,()=>controller.abort(),options);
    align();
    requestAnimationFrame(()=>requestAnimationFrame(settle));
    const timer=setTimeout(()=>{settle();controller.abort();},300);
    signal.addEventListener('abort',()=>clearTimeout(timer),{once:true});
  }

  tablist.setAttribute('role','tablist');
  tabs.forEach((tab,i)=>{
    const panel=panels[i];
    tab.setAttribute('role','tab');
    tab.setAttribute('aria-controls',panel.id);
    panel.setAttribute('role','tabpanel');
    panel.setAttribute('aria-labelledby',tab.id);
    panel.tabIndex=0;
    panel.addEventListener('beforematch',()=>select(i));
    tab.addEventListener('click',event=>{
      if(event.button||event.metaKey||event.ctrlKey||event.shiftKey||event.altKey)return;
      event.preventDefault();
      if(i===selected){
        select(i);
        return;
      }
      history.pushState(null,'',tab.hash);
      select(i,{keepToolbar:true});
    });
    tab.addEventListener('keydown',event=>{
      const index={ArrowLeft:(i+tabs.length-1)%tabs.length,ArrowRight:(i+1)%tabs.length,Home:0,End:tabs.length-1}[event.key];
      if(index===undefined||event.altKey||event.metaKey||event.ctrlKey)return;
      event.preventDefault();
      tabs[index].click();
      tabs[index].focus({preventScroll:true});
    });
  });
  root.classList.add('workbench-tabbed');
  function restore(target,mount=true){
    const panel=target?.closest('.workbench');
    const index=panels.indexOf(panel);
    if(index>=0)select(index,{mount});
    else{
      const saved=[history.state?.outlookWorkbench,remembered]
        .map(id=>panels.findIndex(panel=>panel.id===id)).find(i=>i>=0);
      select(saved??0,{mount,remember:false});
    }
  }
  restore(initialTarget,Boolean(initialTarget?.closest('.workbench')));
  outlookCompat.observeSize(size).observe(toolbar);
  addEventListener('resize',size,{passive:true});
  document.addEventListener('outlook:language',()=>{size();showTab(tabs[selected]);});
  return {reveal,restore,scrollToTarget};
}

let activeTooltipMark = null;
let pinnedTooltip = false;
let pointerPosition = null;

let lockedPlot = null;

function clearChartPath() {
  if (!lockedPlot) return;
  lockedPlot.removeAttribute('data-locked-path');
  $('.path-lock-label',lockedPlot).hidden=true;
  $$('[aria-pressed=true][data-path-target]',lockedPlot).forEach(mark=>mark.setAttribute('aria-pressed','false'));
  $$('.is-locked',lockedPlot).forEach(group=>group.classList.remove('is-locked'));
  lockedPlot=null;
}

function toggleChartPath(mark, pointer) {
  const plot=mark.closest('.line-plot'), key=mark.dataset.pathTarget;
  const wasLocked=plot.dataset.lockedPath===key;
  clearChartPath();
  if (wasLocked) {
    hideChartTooltip();
    return;
  }
  lockedPlot=plot;
  plot.dataset.lockedPath=key;
  const path=$('[data-path="'+key+'"]',plot);
  path.classList.add('is-locked');
  $('[data-path-marks="'+key+'"]',plot).classList.add('is-locked');
  $$('[aria-pressed][data-path-target="'+key+'"]',plot).forEach(point=>point.setAttribute('aria-pressed','true'));
  const label=$('.path-lock-label',plot);
  const endX=Number(path.dataset.endX), endY=Number(path.dataset.endY);
  // i18n: Keep generated tooltip text reversible, even if the source attribute is already English.
  label.textContent=window.outlookI18n?.sourceAttr(path,'data-path-name') ?? path.dataset.pathName;
  label.style.setProperty('--path-x',endX+'%');
  label.style.setProperty('--path-y',endY+'%');
  label.style.setProperty('--path-color',path.dataset.pathColor);
  label.classList.toggle('align-end',endX>56);
  label.hidden=false;
  showChartTooltip(mark,pointer,Boolean(pointer?.touch));
}

function hideChartTooltip() {
  if (activeTooltipMark) {
    activeTooltipMark.removeAttribute('aria-describedby');
    const line=$('.plot-guide',activeTooltipMark.closest('svg')||activeTooltipMark);
    if (line) line.setAttribute('hidden','');
  }
  activeTooltipMark=null;
  pinnedTooltip=false;
  pointerPosition=null;
  const tooltip=chartTooltip();
  tooltip.hidden=true;
  if (tooltip.parentElement!==document.body) document.body.append(tooltip);
}

// The tooltip may sit in an open dialog (see showChartTooltip), whose redraw can detach it; keep a reference.
let tooltipElement=null;
const chartTooltip=()=>tooltipElement||(tooltipElement=document.getElementById('chart-tooltip'));

function positionTooltip() {
  const tooltip=chartTooltip();
  const box=activeTooltipMark.getBoundingClientRect();
  const x=pointerPosition?.x ?? box.left+box.width/2;
  const y=pointerPosition?.y ?? box.bottom;
  const left=Math.max(8,Math.min(x+12,innerWidth-tooltip.offsetWidth-8));
  const top=y+12+tooltip.offsetHeight<=innerHeight-8 ? y+12 : y-tooltip.offsetHeight-12;
  tooltip.style.left=left+'px';
  tooltip.style.top=Math.max(8,Math.min(top,innerHeight-tooltip.offsetHeight-8))+'px';
}

function showChartTooltip(mark, pointer = null, pin = false) {
  const changed=activeTooltipMark!==mark;
  if (changed) hideChartTooltip();
  activeTooltipMark=mark;
  pointerPosition=pointer;
  pinnedTooltip=pin;
  const tooltip=chartTooltip();
  // A modal dialog sits in the top layer; the tooltip joins the open dialog of its mark to stay above it.
  const host=mark.closest('dialog[open]')||document.body;
  if (tooltip.parentElement!==host) host.append(tooltip);
  if (changed) {
    // i18n: Preserve the original tooltip text for a later language switch.
    tooltip.textContent=window.outlookI18n?.sourceAttr(mark,'data-tooltip') ?? mark.dataset.tooltip;
    tooltip.hidden=false;
    mark.setAttribute('aria-describedby',tooltip.id);
  }
  if (changed&&mark.dataset.guideX) {
    const line=$('.plot-guide',mark.closest('svg'));
    line.setAttribute('x1',mark.dataset.guideX);
    line.setAttribute('x2',mark.dataset.guideX);
    line.removeAttribute('hidden');
  }
  positionTooltip();
}

function mountChartTooltips() {
  const details=$('#chart-details');
  const content=$('.chart-details-content',details);
  const close=$('[data-close]',details);
  let origin=null;
  close.addEventListener('click',()=>details.close());
  details.addEventListener('close',()=>{
    if (origin?.isConnected) {
      origin.focus({preventScroll:true});
      hideChartTooltip();
    }
    origin=null;
  });
  function activate(mark, pointer = null) {
    if (mark.dataset.pathTarget!=null) toggleChartPath(mark,pointer);
    else if (mark.dataset.tooltipDetail) {
      origin=mark.hasAttribute('tabindex')?mark:document.activeElement;
      // i18n: Preserve original line breaks and wording for restoration.
      content.textContent=window.outlookI18n?.sourceAttr(mark,'data-tooltip-detail') ?? mark.dataset.tooltipDetail;
      hideChartTooltip();
      outlookCompat.openDialog(details);
      content.scrollTop=0;
    } else if (pinnedTooltip&&mark===activeTooltipMark) hideChartTooltip();
    else showChartTooltip(mark,pointer,true);
  }
  function hover(event) {
    // The theme window shows chart marks too (IA); other dialogs keep tooltips to focus and click.
    if (event.pointerType==='touch'||pinnedTooltip||event.target.closest?.('dialog:not(.g-theme-modal)')) return;
    const mark=event.target.closest?.('[data-tooltip]');
    if (mark) showChartTooltip(mark,{x:event.clientX,y:event.clientY});
    else if (activeTooltipMark&&!activeTooltipMark.matches(':focus-visible')) hideChartTooltip();
  }
  document.addEventListener('pointerover',hover);
  document.addEventListener('pointermove',hover);
  document.addEventListener('pointerout',event=>{
    if (event.pointerType==='touch'||pinnedTooltip||!activeTooltipMark||activeTooltipMark.matches(':focus-visible')) return;
    if (!(event.relatedTarget instanceof Node) || !activeTooltipMark.contains(event.relatedTarget)) hideChartTooltip();
  });
  document.addEventListener('focusin',event=>{
    const mark=event.target.closest?.('[data-tooltip]');
    if (mark) showChartTooltip(mark);
    else hideChartTooltip();
  });
  document.addEventListener('focusout',event=>{
    if (event.target===activeTooltipMark&&!pinnedTooltip) hideChartTooltip();
  });
  document.addEventListener('click',event=>{
    const mark=event.target.closest?.('[data-tooltip]');
    if (!mark) hideChartTooltip();
    else activate(mark,{x:event.clientX,y:event.clientY,touch:event.pointerType==='touch'});
  });
  document.addEventListener('keydown',event=>{
    const mark=event.target.closest?.('[data-tooltip]');
    if (mark && ['Enter',' '].includes(event.key) && !event.repeat) {
      event.preventDefault();
      activate(mark);
    }
    if (event.key==='Escape'&&!$('dialog[open]')) {
      if (activeTooltipMark) hideChartTooltip();
      clearChartPath();
    }
  });
  addEventListener('scroll',()=>{
    if (!activeTooltipMark) return;
    if (pinnedTooltip||activeTooltipMark.matches(':focus-visible')) {
      const box=activeTooltipMark.getBoundingClientRect();
      if (box.bottom<0||box.top>innerHeight) hideChartTooltip();
      else {
        pointerPosition=null;
        positionTooltip();
      }
    } else hideChartTooltip();
  },{passive:true});
  addEventListener('resize',()=>{if (activeTooltipMark) positionTooltip();},{passive:true});
}

const chartTextObserver = observeNextFrame(entries=>{
  for (const {target:svg} of entries) {
    const scale=svg.getScreenCTM()?.a;
    if (!scale) continue;
    // A wide chapter figure has more room for labels than a small related
    // chart. Compute screen type without scaling any of the data values.
    const targetSize=svg.closest('.lead-exhibit')?Math.min(15,Math.max(12,svg.viewBox.baseVal.width*scale*.0195)):12;
    svg.style.setProperty('--plot-font',targetSize/scale+'px');
    for (const text of $$('[data-segment-width]',svg)) {
      const width=Number(text.dataset.segmentWidth);
      const height=Number(text.dataset.segmentHeight)||28;
      text.style.visibility=(width-text.getComputedTextLength())*scale>=6&&height*scale>=16?'visible':'hidden';
    }
  }
});

function observePlotText(root) {
  $$('.chart svg, #hero-chart svg, svg.narrative-plot',root).forEach(svg=>chartTextObserver.observe(svg));
  if (root.matches?.('.chart,#hero-chart')) $$('svg',root).forEach(svg=>chartTextObserver.observe(svg));
}

const INSTITUTION_FAMILIES = Object.freeze({
  'Barclays PB':'Barclays', 'Danske／LSEG':'Danske', 'GS（Research）':'GS', 'GS／FactSet':'GS',
  'JPM（AM）':'JPM', 'JPM（PB）':'JPM', 'JPM（Research）':'JPM', 'JPM（GR＋AM）':'JPM',
  'JPM AM EMEA':'JPM', 'JPM 引 FactSet':'JPM', 'MS／CREFC':'MS', 'NY Fed':'Fed',
  'PIMCO 引 Bloomberg':'PIMCO', 'PIMCO／Bloomberg':'PIMCO', 'RBC Economics':'RBC',
  'S&P Ratings':'S&P', 'SC CIO':'Standard Chartered', 'UBS CIO':'UBS',
  'GS（AM）':'GS', 'MS Research':'MS', 'Morgan Stanley Investment Management':'MS',
  'Citi Research':'Citi', 'Citi Wealth CIO':'Citi', 'Deutsche Bank CIO':'DB',
  'BNP Paribas Wealth Management':'BNP Paribas', 'BNP Paribas Global Markets':'BNP Paribas',
  'BNP Paribas AM':'BNP Paribas', 'BofA CIO':'BofA', 'BNY iFlow':'BNY',
  'Wells Fargo Economics':'Wells Fargo', 'Wells Fargo Investment Institute':'Wells Fargo',
  'RBC Capital Markets':'RBC', 'RBC BlueBay':'RBC', 'RBC Wealth Management':'RBC', 'UBS Asset Management':'UBS',
  'HSBC Asset Management':'HSBC', 'HSBC Global Research':'HSBC', 'BofA Global Research':'BofA',
  'Franklin Templeton Fixed Income':'Franklin Templeton', 'Franklin Templeton Institute':'Franklin Templeton',
  'BlackRock Investment Institute':'BlackRock',
  'Wells Fargo Research':'Wells Fargo', 'WFII':'Wells Fargo',
  'Standard Chartered（Wealth CIO）':'Standard Chartered'
});

function applyInstitutionMarks(root = document) {
  // The overview draws its own selection (pins and the institution view); its per-point markers stay unmuted.
  $$('[data-institution]',root).filter(element=>!element.closest('.glance')||element.closest('.g-longform')).forEach(element=>{
    const selected=matchesInstitution(element.dataset.institution);
    element.classList.toggle('institution-match',Boolean(institutionView)&&selected);
    element.classList.toggle('institution-muted',Boolean(institutionView)&&!selected);
  });
}

const institutionGroups = new Map();
function recordInstitution(name, count) {
  const family=institutionFamily(name);
  if (!institutionGroups.has(family)) institutionGroups.set(family,{name:family,count:0,teams:new Map()});
  const entry=institutionGroups.get(family);
  entry.count+=count;
  entry.teams.set(name,(entry.teams.get(name)||0)+count);
}
for (const rows of Object.values(db)) {
  for (const {institution:name,class:category} of rows) {
    if (nonInstitutions.has(name)||category&&category!=='institution') continue;
    recordInstitution(name,1);
  }
}
for (const {institution:name,type} of report.themes?.institutions||[]) {
  if (type!=='official'&&!nonInstitutions.has(name)) recordInstitution(name,0);
}
const institutionOrder = [...institutionGroups.values()].sort((a,b)=>b.count-a.count||a.name.localeCompare(b.name,'zh-Hant'));
const institutionTeams = new Set(institutionOrder.flatMap(entry=>[...entry.teams.keys()]));

function readInstitution() {
  let stored;
  try { stored=sessionStorage.getItem('2027-outlook-institution'); } catch {}
  const name=new URLSearchParams(location.search).get('inst') ?? stored;
  if (institutionGroups.has(name)) return name;
  const team=name?.startsWith('team:')?name.slice(5):name;
  return institutionTeams.has(team)?'team:'+team:'';
}

function dashboardInstitutionPoints(metric) {
  const values=Object.entries(metric.points).filter(([team])=>matchesInstitution(team));
  return values.map(([team,value])=>{
    const delta=value-metric.median;
    const trillions=metric.unit==='十億美元'&&value>=1000;
    const deltaUnit=trillions?' 兆美元':metric.unit==='%'?' 個百分點':' '+metric.unit;
    const unit=trillions?' 兆美元':metric.unit==='%'?'%':' '+metric.unit;
    const name=values.length>1?team+' ':'';
    return name+num(trillions?value/1000:value,metric.precision+(trillions?3:0))+unit+
      '（'+(delta>0?'+':'')+num(trillions?delta/1000:delta,trillions?3:Math.min(2,metric.precision+1))+deltaUnit+'）';
  });
}

function setInstitution(name, persist = true) {
  institutionView=name;
  const trigger=$('#institution-open');
  trigger.textContent=name?'機構視角 · '+name.replace(/^team:/,''):'機構視角';
  trigger.title=trigger.textContent;
  $('#institution-clear').hidden=!name;
  document.body.classList.toggle('has-institution',Boolean(name));
  $$('.consensus-institution').forEach(cell=>{cell.hidden=!name;});
  for (const metric of report.consensus) {
    const cell=$('[data-metric="'+metric.key+'"] .consensus-institution');
    const points=name?dashboardInstitutionPoints(metric):[];
    cell.innerHTML=points.length?points.map(point=>'<span>'+escapeHtml(point)+'</span>').join(''):'—';
  }
  if (!persist) { applyInstitutionMarks(); return; }
  const url=new URL(location.href);
  const hadQuery=url.searchParams.has('inst');
  if (name) url.searchParams.set('inst',name);
  else url.searchParams.delete('inst');
  let updatedUrl=false, saved=false;
  try {
    history.replaceState(null,'',url);
    updatedUrl=saved=true;
  } catch {}
  try {
    if (name) sessionStorage.setItem('2027-outlook-institution',name);
    else sessionStorage.removeItem('2027-outlook-institution');
    saved=true;
  } catch {}
  if ((!saved || hadQuery&&!updatedUrl) && url.href!==location.href) {
    location.replace(url);
    return;
  }
  if (activeTooltipMark) hideChartTooltip();
  chartControls.forEach(control=>control.update());
  applyInstitutionMarks();
}

const normalized = value => value.normalize('NFKC').toLocaleLowerCase().replace(/\s+/g,' ').trim();
const latin = /[a-z0-9]/;
function searchPattern(term) {
  const literal=term.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
  return new RegExp((latin.test(term[0])?'(?<![a-z0-9])':'')+literal+
    (latin.test(term[term.length-1])?'(?![a-z0-9])':''));
}
const searchTerms = query => normalized(query).split(' ').filter(Boolean).map(searchPattern);

function chartHash(id, params) {
  const state=params.toString();
  return '#chart-'+id+(state?'?'+state:'');
}

const institutionSearch = institutionOrder.flatMap(({name,count,teams})=>[
  {name,count,family:true},
  ...[...teams].filter(([team])=>team!==name).map(([name,count])=>({name,count,family:false}))
]);

function setupDialog(dialog, trigger, input, render) {
  let opener=null;
  const open=()=>{
    if (dialog.open) return;
    opener=document.activeElement;
    if (activeTooltipMark) hideChartTooltip();
    input.value='';
    render();
    outlookCompat.openDialog(dialog);
    input.focus();
  };
  trigger.addEventListener('click',open);
  $('[data-close]',dialog).addEventListener('click',()=>dialog.close());
  dialog.addEventListener('close',()=>{
    if (!dialog.dataset.followed) (opener?.isConnected?opener:trigger).focus({preventScroll:true});
    delete dialog.dataset.followed;
  });
  input.addEventListener('input',render);
  input.addEventListener('keydown',event=>{
    if (event.isComposing) return;
    if (event.key==='Escape') {
      event.preventDefault();
      event.stopPropagation();
      dialog.close();
      return;
    }
    const first=$$('.navigation-results :is(button,a)',dialog).find(item=>!item.closest('details:not([open])'));
    if (!first || !['Enter','ArrowDown'].includes(event.key)) return;
    event.preventDefault();
    if (event.key==='Enter') first.click();
    else first.focus();
  });
  return open;
}

function mountInstitutionPicker() {
  const dialog=$('#institution-dialog'), input=$('#institution-query'), results=$('#institution-results');
  const button=(label,key,count)=>'<button type="button" data-pick="'+escapeHtml(key)+'" aria-pressed="'+(key===institutionView)+'">'
    +escapeHtml(label)+' <small>'+count+' 筆</small></button>';
  function render() {
    const terms=searchTerms(input.value);
    // i18n: Accept the rendered institution name as well as its stable source value.
    const matches=name=>terms.every(term=>term.test(normalized(name)) ||
      term.test(normalized(window.outlookI18n?.text(name) ?? name)));
    const found=institutionOrder.filter(({name,teams})=>matches(name)||[...teams.keys()].some(matches));
    results.innerHTML=found.length?'<ul>'+found.map(({name,count,teams})=>{
      const children=teams.size>1||!teams.has(name)
        ? '<details'+(!matches(name)||teams.has(institutionView.slice(5))?' open':'')+'><summary>個別團隊 · '+teams.size+'</summary><ul>'
          +[...teams].sort(([a,ac],[b,bc])=>bc-ac||a.localeCompare(b,'zh-Hant'))
            .map(([team,total])=>'<li>'+button(team,'team:'+team,total)+'</li>').join('')+'</ul></details>'
        : '';
      return '<li class="institution-family">'+button(name,name,count)+children+'</li>';
    }).join('')+'</ul>':'<p>找不到符合的機構。</p>';
  }
  setupDialog(dialog,$('#institution-open'),input,render);
  results.addEventListener('click',event=>{
    const item=event.target.closest('[data-pick]');
    if (!item) return;
    setInstitution(item.dataset.pick);
    dialog.close();
  });
  $('#institution-clear').addEventListener('click',()=>{
    setInstitution('');
    $('#institution-open').focus({preventScroll:true});
  });
}

function mountGlanceLayer() {
  const root=$('#glance'), mast=$('.mast');
  const api=mountGlance(root,{consensus:report.consensus,themes:report.themes,reportHref:'',alias:{}});
  // Report-first layout: the overview's sources and basis join 「方法與來源」, and the institution list opens from its
  // own appendix block (the contents entry opens it too).
  const methods=$('#methods'), summary=$('#g-methods',root);
  if (methods&&summary) $('.appendix-title',methods).after(summary);
  const institutions=$('#g-institutions .institutions-open');
  if (institutions) {
    const open=document.createElement('button');
    open.type='button';
    open.className='action institutions-button';
    open.setAttribute('aria-haspopup','dialog');
    open.textContent='開啟機構一覽（'+api.institutionNames().length+' 家）';
    open.addEventListener('click',()=>api.openInstitutions(open));
    institutions.replaceChildren(open);
  }
  for (const type of ['focusin','mouseover']) {
    root.addEventListener(type,event=>{
      // i18n: Truncate the original attribute using its original separators.
      const column=event.target.closest('.g-colbtn[data-tip]');
      if (column) {
        const source=window.outlookI18n?.sourceAttr(column,'data-tip') ?? column.dataset.tip;
        const shortened=source.split('｜').slice(0,2).join('｜');
        if (source!==shortened) column.dataset.tip=shortened;
      }
      const relay=event.target.closest('.g-cell.is-relay[data-tip]');
      if (relay) {
        const source=window.outlookI18n?.sourceAttr(relay,'data-tip') ?? relay.dataset.tip;
        const shortened=source.replace(/｜轉述來源$/, '');
        if (source!==shortened) relay.dataset.tip=shortened;
      }
    },true);
  }
  observeNextFrame(([entry])=>{
    const size=entry.borderBoxSize?.[0]?.blockSize??entry.borderBoxSize?.blockSize;
    const height=(Number.isFinite(size)?Math.round(size):mast.offsetHeight)+'px';
    if(root.style.getPropertyValue('--glance-top')!==height)root.style.setProperty('--glance-top',height);
  }).observe(mast);
  const drawer=$('.g-drawer',root);
  drawer.inert=true;
  let opener=null;
  let restoreMatrixFocus=null;
  // The component redraws the whole matrix as the drawer opens and closes.
  root.addEventListener('click',event=>{
    const button=event.target.closest('.g-instbtn, .g-matrix button.g-cell, .g-inst');
    if (!button) return;
    opener=button;
    restoreMatrixFocus=null;
    const cell=button.closest('td,th');
    if (cell) {
      // i18n: Restore focus by the stable institution ID, independent of its rendered name.
      const name=cell.parentElement.dataset.name, index=cell.cellIndex;
      restoreMatrixFocus=()=>$$('.g-matrix tbody tr',root).find(row=>row.dataset.name===name)
        ?.cells[index]?.querySelector('button');
    }
  },true);
  new MutationObserver(()=>{
    const open=drawer.classList.contains('is-open');
    drawer.inert=!open;
    if (open) drawer.focus({preventScroll:true});
    else {
      const target=opener?.isConnected?opener:restoreMatrixFocus?.();
      target?.focus({preventScroll:true});
      opener=null;
      restoreMatrixFocus=null;
    }
  }).observe(drawer,{attributes:true,attributeFilter:['class']});
  // A5: every link to the former institution section now opens the institution window.
  document.addEventListener('click',event=>{
    const link=event.target.closest('a[href="#g-institutions"]');
    if (!link||event.defaultPrevented||event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
    event.preventDefault();
    api.openInstitutions(link.closest('#toc')&&!link.offsetParent?$('.mobile-nav'):link);
  });
  const institutionHash=()=>{
    if (location.hash!=='#g-institutions') return;
    try { history.replaceState(history.state,'',location.pathname+location.search); } catch {}
    api.openInstitutions($('#search-open'));
  };
  addEventListener('hashchange',institutionHash);
  requestAnimationFrame(institutionHash);
  return {
    ...api,
    openDrawer(name) {
      opener=$('#search-open');
      api.openDrawer(name);
    },
    openTheme(id) {
      api.openTheme(id);
    },
    // A5: a searched institution opens the institution window, filtered to it, with its drawer on top.
    openInstitution(name) {
      api.openInstitutions($('#search-open'),name);
    }
  };
}

const tenorAliases={'二':2,'兩':2,'五':5,'十':10,'三十':30};
function canonicalSearch(text) {
  return normalized(text)
    .replace(/(\d+|三十|二|兩|五|十)\s*(?:年\s*期?|y(?![a-z0-9])|[-– ]\s*years?\b)/g,
      (_,years)=>' '+(tenorAliases[years]||years)+'y ')
    .replace(/美國\s*(\d+y)\s*公債(?:\s*殖利率)?/g,' ust $1 ')
    .replace(/\bus\s+(\d+y)(?![a-z0-9])/g,' ust $1 ')
    .replace(/\bus\s+(?=treasur(?:y|ies)\b)/g,'')
    .replace(/\b(2|5|10|30)\s*[sy]\s*[-–/]?\s*(2|5|10|30)\s*[sy]\b/g,' $1s$2s ')
    .replace(/美國\s*公債(?:\s*殖利率)?|美債|公債\s*殖利率|\b(?:ust|treasur(?:y|ies))\b/g,' ust ')
    .replace(/利差|\b(?:spreads?|oas)\b/g,' spread ')
    .replace(/投資\s*等級|\big\b/g,' ig ')
    .replace(/高\s*收益|\bhy\b/g,' hy ')
    .replace(/聯準會|\bfed\b/g,' fed ')
    .replace(/歐洲央行|\becb\b/g,' ecb ')
    .replace(/日本央行|日銀|\bboj\b/g,' boj ')
    .replace(/英國央行|英倫銀行|\bboe\b/g,' boe ')
    .replace(/新[台臺]幣|[台臺]幣|\btwd\b/g,' twd ')
    .replace(/\s*[/／]\s*/g,'/')
    .replace(/(?<=\p{Script=Han})\s+(?=\p{Script=Han})/gu,'')
    .replace(/\s+/g,' ').trim();
}

const metricAliases={
  fed:['Fed','聯準會利率'], 'ecb-rate':['ECB','歐洲央行利率'],
  'boj-rate':['BoJ','日銀利率'], 'boe-rate':['BoE','英國央行利率'],
  'us-ig-spread':['IG 利差','美國 IG 利差','US IG spread'],
  'us-hy-spread':['HY 利差','美國 HY 利差','US HY spread'],
  'eu-ig-spread':['歐洲 IG 利差','歐元 IG 利差','EUR IG spread'],
  'eu-hy-spread':['歐洲 HY 利差','歐元 HY 利差','EUR HY spread'],
  'usd-twd':['台幣','美元兌台幣','美元對台幣','USD TWD'],
  'us-gdp':['美國 GDP','美國實質 GDP']
};

// Use the questions a reader is likely to start with, alongside the displayed titles.
const comparisonSearch={
  'fed-ten':['rates','Fed','4.25','Fed 與十年券','Fed and the 10Y','Fed rate ceiling','Fed endpoint','Fed 10Y','同一利率假設'],
  regional:['credit','美歐','美歐信用利差','美歐 IG 與 HY','US vs European credit','US vs Europe spreads','US vs EU','regional credit spreads','美國 歐洲 IG HY US EU'],
  funding:['ai','AI','融資','AI 融資','AI funding','AI funding mix','financing','資本支出','發債','年度發債','annual issuance','到 2030'],
  shock:['scenarios','利率 利差','利率與利差','rate spread','rate and spread impact','duration spread','利率衝擊','利差擴張'],
  curve:['rates','2s10s','10s30s','曲線斜率','殖利率曲線','yield curve','curve steepening','期限溢酬','term premium'],
  europe:['fiscal','歐洲供給','歐債','政府債供給','歐洲發債','European sovereign supply','European duration supply','Bunds','Gilts'],
  dollar:['fx','避險','匯率避險','hedging','USD/TWD','USD/JPY','EUR/USD','美元路徑','dollar paths','hedged returns']
};

const summarySearch={
  macro:['Fed','聯準會','4.25','短券續作','policy rate'],
  rates:['2s10s','殖利率曲線','curve','Fed 10Y'],
  credit:['美歐','IG HY','信用利差','credit spreads'],
  ai:['AI','融資','AI funding','financing'],
  fiscal:['歐洲供給','長券供給','duration supply'],
  fx:['避險','USD/TWD','hedging','dollar'],
  scenarios:['利率 利差','rate spread','downside hedge'],
  private:['私募','private credit']
};

const searchLabels={
  comparison:['跨市場比較','Comparison'],
  highlight:['本期重點','Key insight'],
  passage:['報告段落','Report passage'],
  指標:['指標','Metric'],
  議題:['議題','Theme'],
  章節與小標:['章節','Section'],
  圖表:['圖表','Chart'],
  圖表檢視:['圖表檢視','Chart view'],
  工具:['工具','Tool'],
  附錄比較表:['附錄比較表','Appendix table'],
  機構:['機構','Institution'],
  來源索引:['研究來源','Research source']
};

function searchDistance(left,right) {
  let previous=Array.from({length:right.length+1},(_,i)=>i);
  for (let i=0;i<left.length;i++) {
    const next=[i+1];
    for (let j=0;j<right.length;j++) {
      next.push(Math.min(next[j]+1,previous[j+1]+1,previous[j]+Number(left[i]!==right[j])));
    }
    previous=next;
  }
  return previous[previous.length-1];
}

function mountSearch(follow, glance) {
  const dialog=$('#search-dialog'), input=$('#site-query'), results=$('#site-results');
  const sourceEntries=[];
  const chartEntries=new Map();
  let entries=[], dirty=true;
  const secondary=new Set(['圖表檢視','附錄比較表','來源索引']);
  function entry(group,title,target,detail='',extra='',action=null,aliases=[],titleNode=null) {
    if (!title||!target) return;
    return {group,title,hash:/^[#?]/.test(target)?target:'#'+target,detail,extra,action,aliases,titleNode};
  }
  function add(...args) {
    const item=entry(...args);
    if (item) sourceEntries.push(item);
    return item;
  }
  for (const metric of report.consensus) {
    const summary='中位數 '+chartValue(metric.median,metric.chart==='fx'?metric.selection:metric.unit,metric.unit)+' · '+metric.period+' · '+metric.count+' 家';
    add('指標',metric.label,'?metric='+encodeURIComponent(metric.key)+'#g-numbers',summary,'',
      {metric:metric.key},[metric.key,...(metricAliases[metric.key]||[])]);
  }
  // Report-first layout: a theme is discussed in its chapter section (#theme-<id>), found by its title and question.
  for (const theme of report.themes?.themes||[]) {
    if (!document.getElementById('theme-'+theme.id)) continue;
    const talking=(theme.talking_points||[]).map(point=>typeof point==='string'?point:
      point.text||point.label||point.point||point.title||'');
    add('議題',theme.title,'theme-'+theme.id,theme.question,talking,null,theme.id==='ig'?['IG']:theme.id==='hy'?['HY']:[]);
  }
  for (const link of $$('#toc a:not(.toc-sub)')) {
    const target=document.getElementById(link.hash.slice(1));
    if (!target||link.matches('.back-to-top')) continue;
    add('章節與小標',link.textContent,target.id,$('h2',target)?.textContent||'','',null,[],link);
  }
  for (const target of $$('.subhead[id], .workbench[id], #consensus, #explorer-title, #reading-room, #source-watch, #highlights, #methods')) {
    const title=$('h2, h3, summary',target)?.textContent||target.textContent;
    const section=target.closest('.story');
    const context=$('.story-head .kicker',section||document)?.textContent||'';
    const workbench=target.classList.contains('workbench');
    add('章節與小標',target.id==='consensus'?'共識指標明細':workbench?$('header h3',target).textContent:title,target.id,
      section?context:workbench?$('header .kicker',target).textContent:'');
  }
  // Report-first layout: an inline comparison is found by its caption (a translation unit of its own), with its view.
  for (const figure of $$('.inline-chart[id]')) {
    const caption=$('.inline-caption',figure), view=$('.inline-kicker > span:last-child',figure);
    if (!caption) continue;
    const copy=caption.cloneNode(true);
    for (const sup of $$('sup',copy)) sup.replaceWith('');
    add('圖表',copy.textContent.trim(),figure.id,view?.textContent||'','',null,[],caption);
  }
  for (const target of $$('figure[id], .market-figure[id], [data-chart]')) {
    if (target.closest('.static-alternative')||target.matches('.inline-chart')) continue;
    const titleNode=$('h3,h2',target)||$('figcaption',target);
    const heading=titleNode?.cloneNode(true);
    if (heading) $('.copy-chart-link',heading)?.remove();
    const rubric=$('.cover-rubric, figcaption > span',target)?.textContent||'';
    const context=target.closest('.story');
    const names=$$('[data-institution]',target).map(mark=>mark.dataset.institution);
    const entry=add('圖表',heading?.textContent.trim(),target.id,
      rubric||(context?$('.story-head .kicker',context).textContent:''),names.join(' '),null,[],titleNode);
    if (target.dataset.chart) {
      const id=target.dataset.chart, cfg=chartConfig(id);
      if (entry) {
        const view=report.workbenchViews?.[id]?.views.find(view=>view.selection===cfg.initial);
        entry.extra=unique([...names,...(cfg.filter||[]),...(view?.points||[]).map(row=>row.institution)]).join(' ');
        chartEntries.set(target,entry);
      }
      for (const view of cfg.select??[]) {
        add('圖表檢視',cfg.labels?.get(view)||view,chartHash(id,new URLSearchParams({view,mode:'stats'})),cfg.title);
      }
    }
  }
  add('工具',$('#sensitivity-title').textContent,'sensitivity','試算器');
  add('工具',$('#jpm-matrix > summary').textContent,'jpm-matrix','相關係數');
  for (const target of $$('#full-notes .archive-chapter, #full-notes h3[id], .archive-table')) {
    const title=target.classList.contains('archive-table') ? target.getAttribute('aria-label')
      : target.matches('details') ? $('summary',target).textContent : target.textContent;
    add('附錄比較表',title,target.id);
  }
  const glanceNames=new Set(glance.institutionNames?.()??[]);
  for (const name of glanceNames) {
    const metrics=report.consensus.filter(metric=>outlookCompat.has(metric.points,name)).length;
    add('機構',name,'g-institutions',metrics?metrics+' 項預測':'議題立場','',{institution:name});
  }
  institutionSearch.forEach(({name,count},index)=>{
    if (!glanceNames.has(name)) add('機構',name,'institution-data-'+index,count+' 筆觀測');
  });
  report.library.forEach((row,index)=>add('來源索引',row.title,'library-source-'+index,row.id+' · '+row.topic,row.location));

  const highlights=$$('#highlights .highlight[data-chapter]');
  for (const item of highlights) if(!item.id)item.id='highlight-'+item.dataset.chapter;
  // Editorial comparisons are mounted after the main report script, before the reader can search.
  function indexReading() {
    const reading=[];
    const source=node=>node&&(window.outlookI18n?.sourceContent(node) ?? node.textContent).trim();
    const copy=(...nodes)=>nodes.flatMap(node=>node?[source(node),node.textContent.trim()]:[]).filter(Boolean);
    for (const [id,[chapter,...aliases]] of Object.entries(comparisonSearch)) {
      const host=document.getElementById('compare-'+id);
      if (!host) continue;
      const title=document.getElementById(host.getAttribute('aria-labelledby')) || $('h3,h2,h4',host);
      const detail=$('#toc a[href="#'+chapter+'"]');
      const links=$$('#toc a[href="#'+host.id+'"], #highlights a[href="#'+host.id+'"]');
      const choices=id==='fed-ten' ? $$('[data-choice]',host).flatMap(button=>[button.dataset.choice,button.dataset.choice+'%']) : [];
      reading.push(entry('comparison',source(title),host.id,source(detail),copy(title,$('.comparison-caption',host)),null,
        [...aliases,...links.map(link=>source(link)),...choices],title));
    }
    for (const item of highlights) {
      const title=$('.highlight-thesis',item), support=$('.highlight-support',item);
      const chapter=$('.highlight-chapter [data-i18n-unit]',item);
      const route=$('.highlight-figure',item);
      reading.push(entry('highlight',source(title),item.id,source(chapter),copy(support,route),null,summarySearch[item.dataset.chapter]??[],title));
    }
    for (const item of $$('.essay-step[id][data-beat]')) {
      const title=$('h4',item);
      const chapter=$('#toc a[href="#'+item.closest('section.chapter')?.id+'"]');
      reading.push(entry('passage',source(title),item.id,source(chapter),copy($('.essence',item)),null,[],title));
    }
    return reading.filter(Boolean);
  }

  // i18n: Rebuild the visible labels and search terms while retaining action IDs and aliases.
  function rebuild() {
    dirty=false;
    const translate=window.outlookI18n?.text ?? (value=>value);
    const english=window.outlookI18n?.language()==='en';
    entries=sourceEntries.concat(indexReading()).map(({group,title,hash,detail,extra,action,aliases,titleNode})=>{
      const translated=translate(title);
      const label=english&&translated===title&&titleNode?.isConnected ? titleNode.textContent.trim() : translated;
      const subtitle=translate(detail);
      const keywords=Array.isArray(extra)?extra.flatMap(text=>[text,translate(text)]).join(' '):extra;
      const terms=[label,...(label===title?[]:[title]),...aliases].map(canonicalSearch);
      return {group,title:label,hash,detail:subtitle,action,terms,
        search:canonicalSearch([label,...(label===title?[]:[title]),group==='圖表檢視'?'':subtitle,keywords,...aliases].join(' ｜ '))};
    });
  }
  document.addEventListener('outlook:language',()=>{
    dirty=true;
    if (dialog.open) queueMicrotask(render);
  });
  document.addEventListener('outlook:chart-mounted',event=>{
    const entry=chartEntries.get(event.target);
    if (!entry) return;
    const names=$$('[data-institution]',event.target).map(mark=>mark.dataset.institution);
    entry.extra=unique([entry.extra,...names]).join(' ');
    dirty=true;
  });

  function render() {
    const query=canonicalSearch(input.value);
    const terms=searchTerms(query);
    if (!terms.length) {
      results.innerHTML='<p>輸入關鍵字搜尋。</p>';
      return;
    }
    if (dirty) rebuild();
    const compact=value=>value.replace(/\s/g,'');
    const exact=({terms})=>terms.some(title=>compact(title)===compact(query));
    const isPrimary=item=>item.group==='指標'||item.group==='議題';
    const isReading=item=>['comparison','highlight','passage'].includes(item.group);
    function rank(item) {
      if (exact(item)&&isPrimary(item)) return 0;
      if (exact(item)) return item.group==='comparison'?1:2;
      const titleMatch=item.terms.some(title=>terms.every(term=>term.test(title)));
      if (titleMatch&&isReading(item)) return 3;
      if (titleMatch) return 4;
      return isReading(item)?5:6;
    }
    const found=entries.filter(item=>exact(item)||terms.every(term=>term.test(item.search)))
      .sort((a,b)=>rank(a)-rank(b));
    const main=found.filter(item=>!secondary.has(item.group));
    const featured=main.slice(0,8);
    const more=found.filter(item=>!featured.includes(item));
    const language=Number(window.outlookI18n?.language()==='en');
    function comparisonHref(hash) {
      if (hash==='#compare-fed-ten') {
        const value=/^(?:fed\s+)?(\d+(?:\.\d+)?)\s*%?$/.exec(query)?.[1];
        if (value&&document.getElementById('compare-fed-ten')?.querySelector('[data-choice="'+Number(value)+'"]')) return hash+'?fed='+Number(value);
      }
      if (hash==='#compare-curve'&&['2s10s','10s30s'].includes(query)) return hash+'?curve='+query;
      if (hash==='#compare-funding'&&['annual issuance','年度發債'].includes(query)) return hash+'?basis=annual';
      if (hash==='#compare-regional'&&/^(?:美歐|us vs eu)\s+(?:ig|hy)$/.test(query)) return hash+'?grade='+query.slice(-2);
      return hash;
    }
    // Keep the navigable label and the type separate, including for screen readers.
    const renderItems=(items,region)=>'<ul>'+items.map(({title,hash,detail,action,group},index)=>{
      const type=escapeHtml(searchLabels[group][language]), labelId='search-type-'+region+'-'+index;
      return '<li><span hidden data-i18n-skip id="'+labelId+'">'+type+'</span><a data-search-result href="'+escapeHtml(comparisonHref(hash))+'"'
        +' aria-describedby="'+labelId+'"'+(action?' data-glance="'+escapeHtml(JSON.stringify(action))+'"':'')+'>'
        +'<span class="search-kind" data-kind="'+escapeHtml(group)+'" data-label="'+type+'" aria-hidden="true" data-i18n-skip></span>'
        +escapeHtml(title)+'<small data-i18n-unit>'+escapeHtml(detail||group)+'</small></a></li>';
    }).join('')+'</ul>';
    if (!found.length) {
      const closest=entries.filter(isPrimary).map(item=>({
        title:item.title,
        distance:Math.min(...item.terms.map(term=>searchDistance(compact(query).slice(0,120),compact(term))))
      })).sort((a,b)=>a.distance-b.distance).slice(0,3);
      results.innerHTML='<p>找不到符合的結果。試試這些關鍵字。</p><ul>'+closest.map(({title})=>
        '<li><button type="button" data-suggest="'+escapeHtml(title)+'">'+escapeHtml(title)+'</button></li>').join('')+'</ul>';
      return;
    }
    results.innerHTML=(featured.length?renderItems(featured,'main'):'')+(more.length
      ?'<details class="search-more"'+(featured.length?'':' open')+'><summary>更多結果（'+more.length+'）</summary>'
        +renderItems(more.slice(0,24),'more')+(more.length>24?'<p>可縮小搜尋範圍。</p>':'')+'</details>':'');
  }
  const open=setupDialog(dialog,$('#search-open'),input,render);
  addEventListener('keydown',event=>{
    if ($('dialog[open]')||event.defaultPrevented||event.isComposing) return;
    const editing=event.target.closest('input,textarea,select,[contenteditable="true"]');
    if (((event.metaKey||event.ctrlKey)&&event.key.toLowerCase()==='k')||(!editing&&event.key==='/')) {
      event.preventDefault();
      open();
    }
  });
  results.addEventListener('keydown',event=>{
    if (!['ArrowDown','ArrowUp'].includes(event.key)) return;
    const current=event.target.closest('a[data-search-result],button[data-suggest]');
    if (!current) return;
    const choices=$$('a[data-search-result],button[data-suggest]',results).filter(item=>!item.closest('details:not([open])'));
    const next=choices[choices.indexOf(current)+(event.key==='ArrowDown'?1:-1)];
    event.preventDefault();
    (next||(event.key==='ArrowUp'?input:current)).focus();
  });
  results.addEventListener('click',event=>{
    const suggestion=event.target.closest('[data-suggest]');
    if (suggestion) {
      input.value=suggestion.dataset.suggest;
      render();
      input.focus();
      return;
    }
    const link=event.target.closest('a');
    if (!link||event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
    event.preventDefault();
    dialog.dataset.followed='true';
    dialog.close();
    if (link.dataset.glance) {
      const action=JSON.parse(link.dataset.glance);
      if (action.metric) follow('#g-numbers',true,action.metric);
      else glance.openInstitution(action.institution);
    } else follow(link.hash,true);
  });
}

function addCopyLinks() {
  const status=$('#copy-status');
  for (const figure of $$('figure.exhibit[id], [data-chart]')) {
    if (figure.closest('.static-alternative')) continue;
    const title=$('.panel-head > h3, figcaption h3',figure);
    if (!title) continue;
    const btn=document.createElement('button');
    btn.type='button';
    btn.className='copy-chart-link';
    btn.innerHTML='<svg aria-hidden="true" viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" '
      +'stroke-width="1.4" stroke-linecap="round"><path d="m6 10 4-4m-5.5 2L3 9.5a2.5 2.5 0 0 0 3.5 3.5L8 11.5m0-7L9.5 3a2.5 2.5 0 0 1 3.5 3.5L11.5 8"/></svg>';
    btn.title='複製連結';
    btn.setAttribute('aria-label','複製連結：'+title.textContent);
    title.classList.add('chart-title');
    title.append(' ',btn);
    btn.addEventListener('click',async()=>{
      const url=new URL(location.href);
      const id=figure.dataset.chart;
      url.hash=id?chartHash(id,window.outlookCharts.mount(figure).shareParams()):figure.id;
      let copied=false;
      const copyFromSelection=()=>{
        const field=document.createElement('textarea');
        field.className='screen-reader';
        field.value=url.href;
        document.body.append(field);
        field.select();
        try { copied=document.execCommand('copy'); } catch {}
        field.remove();
        btn.focus({preventScroll:true});
      };
      if (location.protocol==='file:') copyFromSelection();
      if (!copied) {
        try {
          await navigator.clipboard.writeText(url.href);
          copied=true;
        } catch {
          if (location.protocol!=='file:') copyFromSelection();
        }
      }
      if (!copied) {
        const dialog=$('#copy-dialog');
        outlookCompat.openDialog(dialog);
        const field=$('input',dialog);
        field.value=url.href;
        field.select();
        return;
      }
      status.textContent='已複製圖表連結';
      btn.dataset.copied='true';
      setTimeout(()=>{delete btn.dataset.copied;},1600);
    });
  }
}

function prepareReportCharts() {
  const pending=new Set($$('[data-chart]'));
  const nearby=new Set();
  let observer, recovered, scheduled=false;
  const inactive=root=>root.closest('.workbench[hidden]');
  function mount(root, params, deferLayout=false, includeInactive=false) {
    if (!root?.dataset.chart||(!includeInactive&&inactive(root))) return;
    let control=chartControls.get(root.dataset.chart);
    if (pending.has(root)) {
      mountChart(root,params,deferLayout);
      control=chartControls.get(root.dataset.chart);
      pending.delete(root);
      recovered?.(root);
      nearby.delete(root);
      observer?.unobserve(root);
      root.style.removeProperty('min-block-size');
      root.dispatchEvent(new CustomEvent('outlook:chart-mounted',{bubbles:true}));
    } else if (params) control?.restore(params);
    return control;
  }
  function mountAll({includeInactive=false,root=document}={}) {
    let mounted=false;
    for (const chart of pending) {
      if (root.contains(chart)&&(includeInactive||!inactive(chart))) {
        mount(chart,undefined,false,includeInactive);
        mounted=true;
      }
    }
    return mounted;
  }
  for (const root of pending) {
    mountChartHeading(root);
    root.style.minBlockSize='300px';
  }
  if (typeof IntersectionObserver==='function'&&!outlookCompat.useStatic) {
    observer=outlookCompat.watch(entries=>{
      for (const {target,isIntersecting} of entries) {
        if (isIntersecting&&pending.has(target)&&!inactive(target)) nearby.add(target);
        else nearby.delete(target);
      }
      schedule();
    },{rootMargin:'1300px 0px'});
    for (const root of pending) observer?.observe(root);
    if(observer)recovered=outlookCompat.onScreen(pending,nodes=>{
      for(const root of nodes)if(pending.has(root)&&!inactive(root))nearby.add(root);
      schedule();
    });
  }
  function schedule() {
    if(scheduled||!pending.size||(observer&&!nearby.size))return;
    scheduled=true;
    requestChartIdle(()=>{
      scheduled=false;
      // Shared links and keyboard focus can request a visible figure immediately.
      for(const root of nearby)if(inactive(root))nearby.delete(root);
      const visible=observer?nearestChart(nearby):[...pending].find(root=>!inactive(root));
      if(!visible)return;
      const frame=visible.closest('.lead-exhibit')||visible;
      renderAtReadingPosition(frame,defer=>mount(visible,undefined,defer));
      schedule();
    });
  }
  if(!observer)requestAnimationFrame(schedule);
  document.addEventListener('outlook:static',()=>{
    observer?.disconnect();observer=null;nearby.clear();mountAll();
  },{once:true});
  document.addEventListener('focusin',event=>mount(event.target.closest?.('[data-chart]')));
  addEventListener('keydown',event=>{
    if ((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='f'&&mountAll()) window.outlookI18n?.flush();
  },{capture:true});
  function preparePrint(){
    if (document.body.classList.contains('cx-printing')) return;
    mountAll({includeInactive:true});
    window.outlookInlineCharts?.mountAll();
    window.outlookNotes.refresh();
    window.outlookI18n?.flush();
    layoutDotStrips($$('.dot-strip'));
  }
  // Print preview can announce media changes without a beforeprint event.
  // Hidden appendix placeholders must not become blank printouts.
  addEventListener('beforeprint',preparePrint);
  matchMedia('print').addEventListener('change',e=>{if(e.matches)preparePrint();});
  return {mount,mountAll};
}

function mountReport() {
  setInstitution(readInstitution(),false);
  mountPlates();
  const charts=window.outlookCharts=prepareReportCharts();
  mountSensitivity();
  mountJpmMatrix();
  const explorer=mountExplorer();
  const resetReadingFilter=mountReading();
  // The former briefs' exhibits are in the chapters (@brief-figure): bind their quarter select and hedge slider.
  mountThemeContent(document);
  mountInlineCharts();
  mountChartTooltips();
  mountInstitutionPicker();
  const glance=mountGlanceLayer();
  mountNavigation();
  document.documentElement.classList.add('interactive-ready');
  observePlotText(document);
  $('.mast-actions').hidden=false;

  const metrics=new Map(report.consensus.map(row=>['consensus-'+row.key,row]));
  const hashId=hash=>{
    try { return decodeURIComponent(hash.replace(/^#/,'').split('?')[0]); }
    catch { return ''; }
  };
  const alias=id=>id==='consensus-us-hy-default-sep-ltm'||id==='consensus-us-hy-default'
    ? specByKey.get('us-hy-default') : null;
  const incoming=location.hash;
  const initialId=hashId(incoming), initialMetric=metrics.get(initialId)||alias(initialId);
  const workbench=window.outlookWorkbench=prepareWorkbenchTabs(charts,
    document.getElementById(initialMetric?'chart-'+initialMetric.chart:initialId));
  function reveal(hash, focus = false) {
    const separator=hash.indexOf('?');
    let id=hashId(hash);
    if (/^note-(?:ref-)?\d+(?:-anchor)?$/.test(id)) return; // Shared endnotes handle their own highlight and focus.
    if (id==='inline-us-hy-default-sep-ltm') id='inline-us-hy-default';
    const source=/^library-source-(\d+)$/.exec(id);
    if (source) explorer.showSource(Number(source[1]));
    const institution=/^institution-data-(\d+)$/.exec(id);
    if (institution) {
      const entry=institutionSearch[Number(institution[1])];
      if (!entry) return;
      explorer.showInstitution(entry.name,entry.family);
    }
    const metric=metrics.get(id)||alias(id);
    const element=document.getElementById(institution?'explorer-title':metric?'chart-'+metric.chart:id);
    if (!element) return;
    if(element.id==='workbench')workbench.restore(element);
    const inWorkbench=workbench.reveal(element);
    if(element.closest('.chapter.story') && document.documentElement.classList.contains('read-main') &&
       element.closest('.inline-chart,.exhibit,.plate,.figure-evidence,.brief-embed,.theme-block,[data-background],.close-watch,.essay-step .body-copy,#credit .lead-exhibit,#scenarios .lead-exhibit')){
      if(window.outlookReading)window.outlookReading.setFull(true,null,false);
      else document.documentElement.classList.remove('read-main');
    }
    const quarter=element.closest('[data-quarter]');
    if (quarter?.hidden) {
      const select=$('select',quarter.closest('.japan-forecasts'));
      select.value=quarter.dataset.quarter;
      select.dispatchEvent(new Event('change'));
    }
    if (element.matches('.reading-item[hidden]')) resetReadingFilter();
    for (let closed=element.closest('details:not([open])');closed;closed=closed.parentElement.closest('details:not([open])')) closed.open=true;
    if (element.dataset.chart) {
      const params=metric ? new URLSearchParams({view:metric.selection,points:'1'})
        : separator>=0 ? new URLSearchParams(hash.slice(separator+1)) : undefined;
      charts.mount(element,params);
    } else if (element.matches('.inline-chart')) {
      window.outlookInlineCharts?.mount($('[data-inline-chart]',element));
    } else if (element.matches('.story,.lead-exhibit,.workbench')) {
      charts.mount($('[data-chart]',element));
    }
    if (focus) {
      const dest=id==='sensitivity'?$('select',element):id==='jpm-matrix'?$('.matrix-search',element):
        element.matches('details')?$('summary',element):element;
      if (dest.tabIndex<0&&!dest.hasAttribute('tabindex')&&!dest.matches('summary')) dest.tabIndex=-1;
      dest.focus({preventScroll:true});
    }
    if(inWorkbench)workbench.scrollToTarget(element);
    else {
      if(element.closest('.chapter.story,#highlights'))document.dispatchEvent(new Event('outlook:reading-jump'));
      element.scrollIntoView();
    }
    window.outlookReadTarget?.(hash);
  }
  function follow(hash, focus = false, metric = '') {
    const url=new URL(location.href);
    if (metric) url.searchParams.set('metric',metric);
    url.hash=hash;
    if (url.href!==location.href) {
      try { history.pushState(null,'',url); } catch { location.assign(url); return; }
    }
    if (metric) document.dispatchEvent(new CustomEvent('outlook:metric',{detail:{key:metric}}));
    else reveal(hash,focus);
  }
  mountSearch(follow,glance);
  addCopyLinks();
  const copyDialog=$('#copy-dialog');
  $('[data-close]',copyDialog).addEventListener('click',()=>copyDialog.close());
  addEventListener('popstate',()=>{
    const id=hashId(location.hash), metric=metrics.get(id)||alias(id);
    const target=document.getElementById(metric?'chart-'+metric.chart:id);
    // The hash handler applies chart parameters and aligns explicit destinations.
    workbench.restore(target,Boolean(target?.closest('#workbench')));
  });
  addEventListener('hashchange',()=>reveal(location.hash));
  document.addEventListener('click',event=>{
    const link=event.target.closest('a[href^="#"], a[data-compare-metric]');
    if (!link||event.defaultPrevented) return;
    // A chart link inside the raw-value window (e.g. 「看情境圖」) closes the window before it moves.
    if (link.matches('.scenario-link')) link.closest('dialog[open]')?.close();
    if (link.dataset.compareMetric) {
      if (event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
      event.preventDefault();
      follow('#g-numbers',true,link.dataset.compareMetric);
      return;
    }
    const id=hashId(link.hash);
    if (metrics.has(id)||alias(id)||document.getElementById(id)?.closest('#workbench')) {
      if (event.metaKey||event.ctrlKey||event.shiftKey||event.altKey) return;
      event.preventDefault();
      follow(link.hash,true);
    } else if (link.hash===location.hash) reveal(link.hash);
  });
  if (incoming) {
    if(!initialId.startsWith('theme-'))reveal(incoming);
    // Cold Pages loads and translations can change the height before a workbench anchor.
    const node=document.getElementById(initialMetric?'chart-'+initialMetric.chart:initialId);
    if (node?.closest('#workbench')) {
      const controller=new AbortController();
      const options={once:true,capture:true,signal:controller.signal};
      for (const type of ['wheel','pointerdown','touchstart','keydown','hashchange','pagehide'])
        addEventListener(type,()=>controller.abort(),options);
      const align=()=>Promise.resolve(document.fonts?.ready).then(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!controller.signal.aborted&&location.hash===incoming)workbench.scrollToTarget(node);
        controller.abort();
      })));
      if (new URLSearchParams(location.search).get('lang')==='en')
        document.addEventListener('outlook:language',align,options);
      else align();
    }
  }
  const hikeFilter=$('.hike-filter');
  if (hikeFilter) {
    hikeFilter.hidden=false;
    const select=$('select',hikeFilter);
    const rows=$$('.hike-table tbody tr');
    select.addEventListener('change',()=>{
      rows.forEach(row=>{
        row.hidden=Boolean(select.value) && row.lastElementChild.textContent!==('+'+select.value+' bp');
      });
    });
  }
}

mountReport();

;
{ let started = false; try { window.outlookI18n?.start(); started = true; } finally { if (!started || !window.outlookI18n?.pending?.()) document.documentElement.removeAttribute('data-i18n-loading'); } }
;

/* Operation layer for the 2027 outlook page. Runs after the page's own script.
   1. A note number opens its note in place instead of jumping to the end of the page.
   2. After a far in-page jump, a chip offers the way back to where the reader was.
   3. Each chapter ends with links to the previous and next chapter.
   4. Each chapter gets a switch that opens or closes all of its supporting blocks.
   It adds controls only and leaves the report's content, charts and layout as built. */
(function () {
  'use strict';
  if (window.__outlookUx) return;
  window.__outlookUx = true;

  var doc = document, root = doc.documentElement;
  var $ = function (s, r) { return (r || doc).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || doc).querySelectorAll(s)); };
  var isEn = function () { return root.lang === 'en'; };
  var TEXT = {
    note: ['註釋', 'Note'],
    close: ['關閉', 'Close'],
    inList: ['在註釋列表中查看 ↓', 'See it in the note list ↓'],
    back: ['↩ 回到剛才的位置', '↩ Back to where you were'],
    dismiss: ['關閉提示', 'Dismiss'],
    prev: ['← 上一章', '← Previous'],
    next: ['下一章', 'Next'],
    nav: ['章節切換', 'Chapter navigation'],
    expand: ['展開本章所有明細', 'Expand all details in this chapter'],
    collapse: ['收合本章明細', 'Collapse this chapter’s details']
  };
  var t = function (key) { return TEXT[key][isEn() ? 1 : 0]; };
  // The page's language switch leaves marked elements alone; this layer words its own controls in both languages.
  var make = function (tag, cls, text) {
    var el = doc.createElement(tag);
    if (cls) el.className = cls;
    if (text != null) el.textContent = text;
    el.setAttribute('data-i18n-skip', '');
    el.setAttribute('translate', 'no');
    return el;
  };
  var jumpTo = function (top) {
    try { window.scrollTo({top: top, behavior: 'instant'}); } catch (e) { window.scrollTo(0, top); }
  };

  /* ---------- 1. Note card ---------- */
  var card = null, cardLink = null, passThrough = false;

  function noteContent(link) {
    var sup = link.closest('.note-ref');
    var item = link.hash ? doc.getElementById(link.hash.slice(1)) : null;
    if (sup && (!item || item.dataset.text !== sup.dataset.note) && window.outlookNotes) {
      window.outlookNotes.refresh();
      item = link.hash ? doc.getElementById(link.hash.slice(1)) : null;
    }
    var copy = item && item.closest('#endnotes') ? $('.note-text', item) || item.firstElementChild : null;
    var frag = doc.createDocumentFragment();
    if (copy && copy.childNodes.length) {
      Array.prototype.forEach.call(copy.childNodes, function (node) { frag.appendChild(node.cloneNode(true)); });
    } else if (sup && sup.dataset.note) {
      frag.appendChild(doc.createTextNode(sup.dataset.note));
    } else return null;
    return frag;
  }

  function closeCard(refocus) {
    if (!card) return;
    var link = cardLink;
    card.remove();
    card = null; cardLink = null;
    if (link) {
      link.removeAttribute('aria-expanded');
      if (refocus) link.focus({preventScroll: true});
    }
  }

  function placeCard() {
    if (!card || !cardLink) return;
    var box = cardLink.getBoundingClientRect();
    var width = card.offsetWidth, height = card.offsetHeight;
    var viewWidth = root.clientWidth || window.innerWidth, viewHeight = window.innerHeight;
    var left = Math.max(12, Math.min(box.left - 16, viewWidth - width - 12));
    var below = box.bottom + 8, above = box.top - 8 - height;
    var top = below + height > viewHeight - 8 && above > 110 ? above : below;   // 110 clears the page's sticky header rows
    card.style.left = Math.round(left + window.scrollX) + 'px';
    card.style.top = Math.round(top + window.scrollY) + 'px';
  }

  function openCard(link, byKeyboard) {
    var content = noteContent(link);
    if (!content) return false;
    closeCard(false);
    var label = t('note') + ' ' + link.textContent.trim();
    card = make('div', 'ux-note');
    card.setAttribute('role', 'dialog');
    card.setAttribute('aria-label', label);
    card.tabIndex = -1;
    var head = make('div', 'ux-note-head');
    var close = make('button', 'ux-note-close', '×');
    close.type = 'button';
    close.setAttribute('aria-label', t('close'));
    close.addEventListener('click', function () { closeCard(true); });
    head.appendChild(make('span', 'ux-note-label', label));
    head.appendChild(close);
    var body = make('div', 'ux-note-body');
    body.appendChild(content);
    var more = make('button', 'ux-note-more', t('inList'));
    more.type = 'button';
    more.addEventListener('click', function () {
      var target = link;
      closeCard(false);
      passThrough = true;
      try { target.click(); } finally { passThrough = false; }
    });
    card.appendChild(head);
    card.appendChild(body);
    card.appendChild(more);
    doc.body.appendChild(card);
    cardLink = link;
    link.setAttribute('aria-expanded', 'true');
    placeCard();
    if (byKeyboard) card.focus({preventScroll: true});
    return true;
  }

  /* ---------- 2. The way back after a far jump ---------- */
  var chip = null, chipBack = null, chipClose = null, origin = null, watchTimer = 0, hideTimer = 0;

  function hideChip() {
    clearTimeout(watchTimer);
    clearTimeout(hideTimer);
    origin = null;
    if (chip) chip.hidden = true;
  }

  // Native Back may finish sooner than the delayed "return" chip.
  // Never show a control for a jump the reader has already undone.
  window.addEventListener('popstate',hideChip);
  doc.addEventListener('toggle',function(e){
    if(e.target.open&&e.target.matches('.matched-source,.passage-notes'))hideChip();
  },true);
  function showChip(from) {
    if (!chip) {
      chip = make('div', 'ux-chip');
      chipBack = make('button', 'ux-chip-back');
      chipBack.type = 'button';
      chipClose = make('button', 'ux-chip-x', '×');
      chipClose.type = 'button';
      chipBack.addEventListener('click', function () {
        var mark = origin;
        hideChip();
        if (!mark) return;
        if(mark.bookmark&&window.outlookReturnToReading){
          window.outlookReturnToReading(mark.bookmark);return;
        }
        var el = mark.el, top = mark.y;
        if (el && el.isConnected && el.getClientRects().length) {
          top = el.getBoundingClientRect().top + window.scrollY - mark.top;
        }
        jumpTo(Math.max(0, top));
        if (el && el.isConnected && el.focus) { try { el.focus({preventScroll: true}); } catch (e) {} }
      });
      chipClose.addEventListener('click', hideChip);
      chip.appendChild(chipBack);
      chip.appendChild(chipClose);
      chip.hidden = true;
      doc.body.appendChild(chip);
    }
    chipBack.textContent = t('back');
    chipClose.setAttribute('aria-label', t('dismiss'));
    if (chip.hidden || !origin) origin = from;   // while the chip shows, keep the first place the reader left
    chip.hidden = false;
    clearTimeout(hideTimer);
    hideTimer = setTimeout(hideChip, 60000);
  }

  function trackJump(link) {
    var inDialog = !!link.closest('dialog');
    var from = {el: inDialog ? null : link, top: link.getBoundingClientRect().top, y: window.scrollY,
      bookmark:inDialog?link.closest('dialog')?.dataset.readingBack:null};
    var tries = 0;
    clearTimeout(watchTimer);
    (function check() {
      watchTimer = setTimeout(function () {
        if (Math.abs(window.scrollY - from.y) > window.innerHeight * 1.5) showChip(from);
        else if (++tries < 5) check();
      }, 400);
    })();
  }

  var plainNav = '#toc, .depth, .brand, .skip, .back-to-top, .ux-chapter-nav, .workbench-nav';

  window.addEventListener('click', function (event) {
    var target = event.target;
    if (!target || !target.closest) return;
    if (card && !target.closest('.ux-note') && !target.closest('.note-ref > a')) closeCard(false);
    if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey || event.button) return;
    var note = target.closest('.note-ref > a');
    if (note && !passThrough && !note.closest('dialog, #endnotes, .static-alternative')) {
      if (cardLink === note) {
        event.preventDefault();
        event.stopPropagation();
        closeCard(false);
        return;
      }
      if (openCard(note, event.detail === 0)) {
        event.preventDefault();
        event.stopPropagation();
        return;
      }
    }
    var link = target.closest('a[href^="#"], a[data-compare-metric]');
    if (!link || link.closest('.ux-note')) return;
    if (link.closest(plainNav)) { hideChip(); return; }
    if (link.matches('.note-back')) return;   // the page's own way back from the note list
    // A consensus number opens a card in place (see the display layer below), so there is no jump to come back from.
    if (window.__outlookUx3 && link.matches('a[data-compare-metric]:not(.ux-metric-full)') && !link.closest('dialog')) return;
    trackJump(link);
  }, true);

  window.addEventListener('keydown', function (event) {
    if (event.key === 'Escape' && card && !$('dialog[open]')) {
      event.stopPropagation();
      closeCard(true);
    }
  }, true);
  // A phone fires resize as its address bar hides while scrolling, so only a change of width closes the card.
  var lastWidth = window.innerWidth;
  window.addEventListener('resize', function () {
    if (window.innerWidth === lastWidth) return;
    lastWidth = window.innerWidth;
    closeCard(false);
  });
  window.addEventListener('scroll', function () {
    if (!origin || !chip || chip.hidden) return;
    if (Math.abs(window.scrollY - origin.y) < window.innerHeight * 0.5) hideChip();
  }, {passive: true});


  /* ---------- 3 and 4. Chapter links and the expand-all switch ---------- */
  var chapters = $$('main > section.chapter.story[data-depth="research"]').filter(function (s) { return s.id; });
  var order = ['overview'].concat(chapters.map(function (s) { return s.id; }), ['appendix']);
  var openedHere = new WeakSet();   // blocks this layer opened, so that collapsing closes only those
  var tocName = function (id) {
    var link = $('#toc a[href="#' + id + '"]');
    return link ? link.textContent.replace(/\s+/g, ' ').trim() : '';
  };
  var closedBlocks = function (section) {
    return $$('details:not([open])', section).filter(function (d) { return !d.closest('.static-alternative'); });
  };
  // The page draws each inline chart when it nears the viewport; its supporting block arrives with it.
  var pendingCharts = function (section) {
    return $$('[data-inline-chart]', section).filter(function (m) { return !m.dataset.mounted; });
  };
  var openAll = function (section) {
    closedBlocks(section).forEach(function (d) { d.open = true; openedHere.add(d); });
  };

  function setExpanded(section, on, anchor) {
    var before = anchor ? anchor.getBoundingClientRect().top : 0;
    if (on) {
      openAll(section);
      var charts = window.outlookInlineCharts;
      if (charts && typeof charts.mount === 'function') {
        pendingCharts(section).forEach(function (m) { try { charts.mount(m); } catch (e) {} });
        openAll(section);
      }
      section.setAttribute('data-ux-expanded', '');
    } else {
      $$('details[open]', section).forEach(function (d) {
        if (openedHere.has(d)) { d.open = false; openedHere.delete(d); }
      });
      section.removeAttribute('data-ux-expanded');
    }
    label(section);
    if (anchor && anchor.isConnected && !anchor.hidden) {
      var shift = anchor.getBoundingClientRect().top - before;
      if (Math.abs(shift) > 1) jumpTo(window.scrollY + shift);
    }
  }

  function label(section) {
    var on = section.hasAttribute('data-ux-expanded');
    var any = on || closedBlocks(section).length > 0 || pendingCharts(section).length > 0;
    $$('.ux-expand', section).forEach(function (button) {
      button.textContent = on ? t('collapse') : t('expand');
      button.setAttribute('aria-pressed', on ? 'true' : 'false');
      button.hidden = button.closest('.ux-chapter-nav') ? !on : !any;   // the end-of-chapter copy only offers to collapse
    });
    var tools = $(':scope > .ux-tools', section);
    if (tools) tools.hidden = !any;
    var nav = $(':scope > .ux-chapter-nav', section);
    if (!nav) return;
    nav.setAttribute('aria-label', t('nav'));
    var index = order.indexOf(section.id), gap = isEn() ? ' ' : '　';
    var prev = $('.ux-prev', nav), next = $('.ux-next', nav);
    if (prev) prev.textContent = t('prev') + gap + tocName(order[index - 1]);
    if (next) next.textContent = t('next') + gap + tocName(order[index + 1]) + ' →';
  }

  function expandButton(section) {
    var button = make('button', 'ux-expand');
    button.type = 'button';
    button.addEventListener('click', function () {
      // Keep what the reader pressed where it is on screen while the blocks above it open or close.
      setExpanded(section, !section.hasAttribute('data-ux-expanded'), button.closest('.ux-chapter-nav') || button);
    });
    return button;
  }

  chapters.forEach(function (section) {
    var index = order.indexOf(section.id);
    var head = $(':scope > .story-head', section);
    if (head) {
      var tools = make('div', 'ux-tools');
      tools.appendChild(expandButton(section));
      head.after(tools);
    }
    var nav = make('nav', 'chapter-links ux-chapter-nav');
    [['ux-prev', order[index - 1]], ['ux-next', order[index + 1]]].forEach(function (pair) {
      if (!pair[1] || !doc.getElementById(pair[1])) return;
      var link = make('a', pair[0]);
      link.href = '#' + pair[1];
      nav.appendChild(link);
    });
    nav.appendChild(expandButton(section));
    section.appendChild(nav);
    label(section);
  });

  // Reword this layer's controls when the reader switches language (the page translates its own text a moment later).
  var relabel = function () { chapters.forEach(label); };
  new MutationObserver(function () {
    closeCard(false);
    if (chip && !chip.hidden) { chipBack.textContent = t('back'); chipClose.setAttribute('aria-label', t('dismiss')); }
    relabel();
    setTimeout(relabel, 300);
    setTimeout(relabel, 1500);
  }).observe(root, {attributes: true, attributeFilter: ['lang']});
})();
/* Display layer, third round (runs after the page's own script and the reading aids).
   5. A consensus number opens a compact card in place, drawn by the page's own comparison, instead of jumping to the appendix.
   6. An in-text comparison whose strip already shows the sample keeps its full firm list behind one button. */
(function () {
  'use strict';
  if (window.__outlookUx3) return;
  window.__outlookUx3 = true;

  var doc = document, root = doc.documentElement;
  var $$ = function (s, r) { return Array.prototype.slice.call((r || doc).querySelectorAll(s)); };
  var isEn = function () { return root.lang === 'en'; };
  var TEXT = {
    close: ['關閉', 'Close'],
    full: ['看完整排名與來源 →', 'Full ranking and sources →'],
    showList: ['展開各家數字', 'Show every firm'],
    hideList: ['收合各家數字', 'Hide the firm list'],
    card: ['共識數字', 'Consensus number']
  };
  var t = function (key) { return TEXT[key][isEn() ? 1 : 0]; };
  var make = function (tag, cls, text) {
    var el = doc.createElement(tag);
    if (cls) el.className = cls;
    if (text != null) el.textContent = text;
    el.setAttribute('data-i18n-skip', '');
    el.setAttribute('translate', 'no');
    return el;
  };

  /* ---------- 6. The firm list of a comparison that already shows a strip ---------- */
  function foldLists(scope) {
    $$('.dot-plot', scope).forEach(function (plot) {
      if (!plot.querySelector(':scope > .dot-strip')) return;
      var group = plot.querySelector(':scope > .dot-group:not(.is-excluded)');
      if (!group) return;
      var before = group.previousElementSibling;
      if (before && before.classList.contains('ux-list-toggle')) return;
      var count = plot.querySelector('.stat-count b');
      var button = make('button', 'ux-list-toggle');
      button.type = 'button';
      var open = scope.getAttribute('data-ux-list-open') === '1';
      var paint = function () {
        group.classList.toggle('ux-list-folded', !open);
        button.setAttribute('aria-expanded', open ? 'true' : 'false');
        button.textContent = open ? t('hideList') : t('showList') + (count ? '（' + count.textContent.trim() + '）' : '');
      };
      button.addEventListener('click', function () {
        open = !open;
        scope.setAttribute('data-ux-list-open', open ? '1' : '0');   // kept while the chart redraws (a period tab, a sort)
        paint();
      });
      group.before(button);
      paint();
    });
  }
  function watchLists(scope) {
    foldLists(scope);
    var observer = new MutationObserver(function () { foldLists(scope); });
    observer.observe(scope, {childList: true, subtree: true});
    return observer;
  }
  $$('.inline-mount[data-inline-chart]').forEach(watchLists);

  /* ---------- 5. Consensus card ---------- */
  var card = null, cardLink = null, cardObserver = null;

  function closeCard(refocus) {
    if (!card) return;
    var link = cardLink;
    if (cardObserver) cardObserver.disconnect();
    card.remove();
    card = null; cardLink = null; cardObserver = null;
    if (link) {
      link.removeAttribute('aria-expanded');
      if (refocus && link.isConnected) link.focus({preventScroll: true});
    }
  }

  function placeCard() {
    if (!card || !cardLink) return;
    var box = cardLink.getBoundingClientRect();
    var width = card.offsetWidth, height = card.offsetHeight;
    var viewWidth = root.clientWidth || window.innerWidth, viewHeight = window.innerHeight;
    var left = Math.max(12, Math.min(box.left, viewWidth - width - 12));
    var below = box.bottom + 8, above = box.top - 8 - height;
    var top = below + height > viewHeight - 8 && above > 110 ? above : below;   // 110 clears the page's sticky header rows
    card.style.left = Math.round(left + window.scrollX) + 'px';
    card.style.top = Math.round(top + window.scrollY) + 'px';
  }

  function openCard(link, key, byKeyboard) {
    if (typeof window.mountComparison !== 'function' || !key) return false;
    closeCard(false);
    var box = doc.createElement('div');
    box.className = 'ux-metric';
    box.setAttribute('role', 'dialog');
    box.tabIndex = -1;
    var head = make('div', 'ux-metric-head');
    var label = make('span', 'ux-metric-label', '');
    var close = make('button', 'ux-metric-close', '×');
    close.type = 'button';
    close.setAttribute('aria-label', t('close'));
    close.addEventListener('click', function () { closeCard(true); });
    head.appendChild(label);
    head.appendChild(close);
    var body = doc.createElement('div');
    body.className = 'ux-metric-body';
    var full = make('a', 'ux-metric-full', t('full'));
    full.href = link.getAttribute('href') || '#g-numbers';
    full.setAttribute('data-compare-metric', key);
    full.addEventListener('click', function () { setTimeout(function () { closeCard(false); }, 0); });
    box.appendChild(head);
    box.appendChild(body);
    box.appendChild(full);
    doc.body.appendChild(box);
    var mounted;
    try { mounted = window.mountComparison(body, key, {compact: true, title: false}); }
    catch (error) { box.remove(); return false; }
    var name = link.querySelector('.g-focus-name');
    label.textContent = (mounted && mounted.view && mounted.view.label) || (name && name.textContent.trim()) || t('card');
    box.setAttribute('aria-label', label.textContent);
    card = box; cardLink = link;
    cardObserver = watchLists(body);
    link.setAttribute('aria-expanded', 'true');
    placeCard();
    if (byKeyboard) box.focus({preventScroll: true});
    return true;
  }

  window.addEventListener('click', function (event) {
    var target = event.target;
    if (!target || !target.closest) return;
    var link = target.closest('a[data-compare-metric]');
    if (card && !target.closest('.ux-metric') && link !== cardLink) closeCard(false);
    if (event.defaultPrevented || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey || event.button) return;
    if (!link || link.classList.contains('ux-metric-full') || link.closest('dialog, .ux-metric')) return;
    if (cardLink === link) {
      event.preventDefault();
      event.stopPropagation();
      closeCard(false);
      return;
    }
    if (openCard(link, link.dataset.compareMetric, event.detail === 0)) {
      event.preventDefault();
      event.stopPropagation();
    }
  }, true);

  window.addEventListener('keydown', function (event) {
    if (event.key === 'Escape' && card && !doc.querySelector('dialog[open]')) {
      event.stopPropagation();
      closeCard(true);
    }
  }, true);
  var lastWidth = window.innerWidth;
  window.addEventListener('resize', function () {
    if (window.innerWidth === lastWidth) return;
    lastWidth = window.innerWidth;
    closeCard(false);
  });
  new MutationObserver(function () {
    closeCard(false);
    $$('.ux-list-toggle').forEach(function (button) {
      var open = button.getAttribute('aria-expanded') === 'true';
      var tail = /（[^）]*）$/.exec(button.textContent);
      button.textContent = open ? t('hideList') : t('showList') + (tail ? tail[0] : '');
    });
  }).observe(root, {attributes: true, attributeFilter: ['lang']});
})();
/* Display layer, fourth round, part B1: the chapters outside the lead charts (runs after the third-round layer).
   2. One place for each set of statistics.
      a. A wide block that repeats the stat row of a chart in the same section keeps its distribution and points to
         the chart. It gets its own numbers back as soon as the chart shows another period.
      b. Stacked small panels (credit spreads, Japan) share one small table; each panel keeps its distribution and fold.
   3. The legend under a stance curve names the camps of its own question.
   4. Chapter titles wrap between word groups; a long key figure is set smaller.
   Without this script the page reads as before: every change here only adds marks that the style sheet acts on. */
(function () {
  'use strict';
  if (window.__outlookUx4b1) return;
  window.__outlookUx4b1 = true;

  var doc = document, root = doc.documentElement;
  var $$ = function (s, r) { return Array.prototype.slice.call((r || doc).querySelectorAll(s)); };
  var isEn = function () { return root.lang === 'en'; };
  var clean = function (el) { return el ? (el.textContent || '').replace(/\s+/g, ' ').trim() : ''; };
  var TEXT = {
    same: ['統計數字同', 'Same statistics as '],
    see: ['統計數字見', 'Statistics are in '],
    rowSame: ['同', 'Same as '],
    rowEnd: ['，不重複列出。', '.'],
    only: ['，這裡只留分布。', '; only the distribution is kept here.'],
    chartAbove: ['上方的互動比較圖', 'the interactive chart above'],
    chartBelow: ['下方的互動比較圖', 'the interactive chart below'],
    tableAbove: ['上方的統計摘要表', 'the summary table above'],
    tableBelow: ['下方的統計摘要表', 'the summary table below'],
    summary: ['統計摘要', 'Summary statistics'],
    metric: ['指標', 'Metric'],
    median: ['中位數', 'Median'],
    mean: ['平均', 'Mean'],
    min: ['最低', 'Low'],
    max: ['最高', 'High'],
    count: ['機構數', 'Firms']
  };
  var t = function (key) { return TEXT[key][isEn() ? 1 : 0]; };
  var make = function (tag, cls, text) {
    var el = doc.createElement(tag);
    if (cls) el.className = cls;
    if (text != null) el.textContent = text;
    el.setAttribute('data-i18n-skip', '');
    el.setAttribute('translate', 'no');
    return el;
  };
  var PANEL = 'div[data-metric][data-selection]';

  /* ---------- Shared: do two stat rows state the same five numbers for the same period? ---------- */
  var FIELDS = ['count', 'min', 'max', 'median', 'mean'];
  function sameNumber(a, b) {
    var x = parseFloat(a), y = parseFloat(b);
    if (!isFinite(x) || !isFinite(y)) return false;
    return Math.abs(x - y) <= 1e-6 * Math.max(1, Math.abs(x), Math.abs(y));
  }
  function sameBoard(a, b) {
    if (!a || !b) return false;
    var pa = a.getAttribute('data-stat-period'), pb = b.getAttribute('data-stat-period');
    if (pa && pb && pa !== pb) return false;
    return FIELDS.every(function (f) { return sameNumber(a.getAttribute('data-' + f), b.getAttribute('data-' + f)); });
  }
  // The stat rows a reader can see inside a block: not the ones this layer has folded away.
  function shownBoards(block) {
    return $$('.stat-board', block).filter(function (board) {
      var panel = board.parentElement;
      if (panel && panel.classList.contains('ux-stat-dup')) return false;
      if (board.closest('.ux-merged') && panel && panel.getAttribute('data-ux-row') !== 'numbers') return false;
      return true;
    });
  }
  function shows(block, board) {
    return !!block && shownBoards(block).some(function (other) { return other !== board && sameBoard(other, board); });
  }
  function isAbove(target, here) { return !!(here.compareDocumentPosition(target) & 2); }
  function jump(target) {
    return function (event) {
      var el = target.querySelector('.ux-mini') || target;
      if (!el.scrollIntoView) return;
      event.preventDefault();
      el.scrollIntoView({block: 'center'});
    };
  }
  function linkTo(target, key) {
    var a = make('a', '', t(key));
    a.href = '#' + target.id;
    a.addEventListener('click', jump(target));
    return a;
  }

  /* ---------- 2b. Stacked small panels share one table ---------- */
  var GROUPS = [
    {root: '#figure-spread .spread-ranges', dups: {}},   // a comparison table reads best complete, so US IG keeps its numbers here
    {root: '[data-brief="analysis-japan"] [data-quarter="2027Q3"]', dups: {}},
    {root: '[data-brief="analysis-japan"] [data-quarter="2027Q4"]', dups: {}}
  ];
  function readPanel(panel) {
    var board = panel.querySelector(':scope > .stat-board');
    var label = panel.querySelector('.comparison-track > strong');
    if (!board || !label) return null;
    var cell = function (name) {
      var el = board.querySelector('.stat-cell.stat-' + name);
      var value = el && el.querySelector('b');
      if (!value || !clean(value)) return null;
      return {value: clean(value), who: clean(el.querySelector('small'))};
    };
    var cells = ['median', 'mean', 'min', 'max', 'count'].map(cell);
    if (cells.some(function (c) { return !c; })) return null;
    return {panel: panel, board: board, label: clean(label), title: clean(board.querySelector('.stat-board-title')), cells: cells};
  }
  function drawGroup(group) {
    var host = doc.querySelector(group.root);
    if (!host) return;
    var rows = $$(':scope > ' + PANEL, host).map(readPanel);
    if (rows.length < 2 || rows.some(function (r) { return !r; })) return;   // anything unexpected: leave the panels as they are
    rows.forEach(function (row) {
      var sel = group.dups[row.panel.getAttribute('data-metric')];
      var target = sel && doc.querySelector(sel);
      row.target = target && target.closest('.topic') === host.closest('.topic') && shows(target, row.board) ? target : null;
    });
    var title = rows.every(function (r) { return r.title === rows[0].title; }) ? rows[0].title : '';
    var signature = JSON.stringify([isEn(), title, rows.map(function (r) { return [r.label, r.target ? r.target.id : r.cells]; })]);
    var old = host.querySelector(':scope > .ux-mini');
    if (old && old.getAttribute('data-ux-signature') === signature) return;

    var box = make('div', 'ux-mini');
    box.setAttribute('data-ux-signature', signature);
    var table = make('table', 'ux-mini-table');
    table.appendChild(make('caption', '', t('summary') + (title ? (isEn() ? ' (' + title + ')' : '（' + title + '）') : '')));
    var head = make('tr');
    ['metric', 'median', 'mean', 'min', 'max', 'count'].forEach(function (key) {
      var th = make('th', '', t(key));
      th.setAttribute('scope', 'col');
      head.appendChild(th);
    });
    var thead = make('thead');
    thead.appendChild(head);
    table.appendChild(thead);
    var body = make('tbody');
    rows.forEach(function (row) {
      var tr = make('tr');
      tr.setAttribute('data-ux-metric', row.panel.getAttribute('data-metric'));
      var th = make('th', '', row.label);
      th.setAttribute('scope', 'row');
      tr.appendChild(th);
      if (row.target) {
        var note = make('td', 'ux-mini-note');
        note.colSpan = 5;
        note.appendChild(doc.createTextNode(t('rowSame')));
        note.appendChild(linkTo(row.target, isAbove(row.target, host) ? 'chartAbove' : 'chartBelow'));
        note.appendChild(doc.createTextNode(t('rowEnd')));
        tr.appendChild(note);
      } else {
        row.cells.forEach(function (c, i) {
          var td = make('td', i === 0 ? 'ux-mini-median' : '');
          td.appendChild(make('b', '', c.value));
          if (c.who) td.appendChild(make('small', '', c.who));
          tr.appendChild(td);
        });
      }
      row.panel.setAttribute('data-ux-row', row.target ? 'pointer' : 'numbers');
      body.appendChild(tr);
    });
    table.appendChild(body);
    box.appendChild(table);
    if (old) old.replaceWith(box); else rows[0].panel.before(box);
    host.classList.add('ux-merged');
    // One key for the strips of the group: the last one stays.
    var keys = $$(':scope > ' + PANEL + ' .comparison-legend', host);
    keys.forEach(function (key, i) { key.classList.toggle('ux-legend-dup', i < keys.length - 1); });
  }

  /* ---------- 2a. A wide block under a chart with the same statistics ---------- */
  var DUPS = [
    {panel: '[data-brief="analysis-twd-hedge"] ' + PANEL + '[data-metric="usd-twd"]', target: '#inline-usd-twd-path', kind: 'chart'},
    {panel: '#figure-brent-path ' + PANEL + '[data-metric="brent"]', target: '#inline-brent', kind: 'chart'},
    {panel: '[data-brief="analysis-curve"] ' + PANEL + '[data-metric="2s10s"]', target: '#inline-2s10s-path-q4', kind: 'chart'},
    {panel: '[data-brief="analysis-curve"] ' + PANEL + '[data-metric="10s30s"]', target: '#inline-10s30s-path-q4', kind: 'chart'},
    {panel: '[data-brief="analysis-eur-credit"] ' + PANEL + '[data-metric="eu-ig-spread"]', target: '#figure-spread', kind: 'table'},
    {panel: '[data-brief="analysis-eur-credit"] ' + PANEL + '[data-metric="eu-hy-spread"]', target: '#figure-spread', kind: 'table'}
  ];
  function drawDup(dup) {
    var target = doc.querySelector(dup.target);
    $$(dup.panel).forEach(function (panel) {
      var board = panel.querySelector(':scope > .stat-board');
      if (!board) return;
      var on = !!target && target.closest('.topic') === panel.closest('.topic') && shows(target, board);
      var note = panel.querySelector(':scope > .ux-stat-pointer');
      if (!on) {
        panel.classList.remove('ux-stat-dup');
        if (note) note.remove();
        return;
      }
      var key = dup.kind + (isAbove(target, panel) ? 'Above' : 'Below');
      var signature = (isEn() ? 'en:' : 'zh:') + key;
      panel.classList.add('ux-stat-dup');
      if (note && note.getAttribute('data-ux-signature') === signature) return;
      var fresh = make('p', 'ux-stat-pointer');
      fresh.setAttribute('data-ux-signature', signature);
      fresh.appendChild(doc.createTextNode(t(dup.kind === 'table' ? 'see' : 'same')));
      fresh.appendChild(linkTo(target, key));
      fresh.appendChild(doc.createTextNode(t('only')));
      if (note) note.replaceWith(fresh); else board.after(fresh);
    });
  }
  function drawStats() {
    GROUPS.forEach(drawGroup);   // first: a block may point to one of these tables
    DUPS.forEach(drawDup);
  }

  /* ---------- 4. Chapter titles wrap between word groups; a long key figure is set smaller ---------- */
  var TITLES = {
    macro: ['會後樣本與 ', 'Fed 點陣圖', '只差半碼'],
    rates: ['十年券年內回落，', '年底仍可能接近現值'],
    credit: ['長券靠買盤，', '低評級債靠現金流'],
    ai: ['AI 建設先考驗買盤，', '再考驗收款'],
    fiscal: ['政府借得更多，', '長券供給也可能減少'],
    fx: ['美元走弱，', '匯損會吃掉多少債息？'],
    scenarios: ['股市下跌，', '哪一種衝擊', '會讓長債也跌？'],
    'private': ['私募債的報價', '有多少能變成現金？']
  };
  function drawTitles() {
    Object.keys(TITLES).forEach(function (id) {
      var h2 = doc.querySelector('#' + id + ' > .story-head h2');
      if (!h2) return;
      var groups = TITLES[id], whole = groups.join('');
      var grouped = h2.hasAttribute('data-ux-title');
      if (isEn()) {
        // Hand the title back as plain text, so the translation finds its sentence.
        if (grouped) {
          h2.textContent = whole;
          h2.removeAttribute('data-ux-title');
          h2.removeAttribute('data-i18n-skip');
          h2.removeAttribute('translate');
        }
        return;
      }
      if (grouped || h2.children.length || h2.textContent !== whole) return;   // a changed title keeps its own wrapping
      h2.textContent = '';
      groups.forEach(function (group) {
        var span = doc.createElement('span');
        span.className = 'ux-nb';
        span.textContent = group;
        h2.appendChild(span);
      });
      h2.setAttribute('data-ux-title', '');
      h2.setAttribute('data-i18n-skip', '');
      h2.setAttribute('translate', 'no');
    });
  }
  function drawKeys() {
    $$('.chapter.story > .chapter-key > div').forEach(function (tile) {
      var value = clean(tile.querySelector('strong'));
      var width = 0;   // in ems, roughly: a full-width character counts one, anything else a little over half
      for (var i = 0; i < value.length; i++) width += /[⺀-鿿＀-￯]/.test(value.charAt(i)) ? 1 : .55;
      tile.classList.toggle('ux-key-long', width >= 10.5);
    });
  }

  /* ---------- Wiring ---------- */
  function drawAll() {
    try { drawTitles(); } catch (e) { /* the page's own title stays */ }
    try { drawKeys(); } catch (e) { /* the tile keeps its size */ }
    try { drawStats(); } catch (e) { /* the panels stay as built */ }
  }
  var pending = 0;
  function later(ms) {
    if (pending) return;
    pending = setTimeout(function () { pending = 0; drawAll(); }, ms == null ? 40 : ms);
  }
  function start() {
    drawAll();
    // A chart in the text draws late and redraws on a period tab: follow it.
    var charts = {};
    GROUPS.forEach(function (g) { Object.keys(g.dups).forEach(function (k) { charts[g.dups[k]] = true; }); });
    DUPS.forEach(function (d) { if (d.kind === 'chart') charts[d.target] = true; });
    Object.keys(charts).forEach(function (sel) {
      var figure = doc.querySelector(sel);
      // A newly mounted comparison can replace repeated statistics in a
      // preceding exhibit. Finish that change before the reader measures
      // the paragraph, including in browsers without scroll anchoring.
      if (figure) figure.addEventListener('outlook:before-chart-measure', function () {
        DUPS.forEach(function (dup) { if (dup.target === sel) drawDup(dup); });
      });
      // characterData too: a late translation rewrites the chart's text in place, and the comparison must follow it.
      if (figure) new MutationObserver(function () { later(); }).observe(figure, {childList: true, subtree: true, characterData: true});
    });
    // The wide blocks and stacked panels can themselves draw or be translated late (a slow device): follow their
    // containers too. drawStats changes the page only when its answer changes, so following its own output settles.
    var statsPending = 0;
    var statsLater = function () {
      if (statsPending) return;
      statsPending = setTimeout(function () {
        statsPending = 0;
        try { drawStats(); } catch (e) { /* the panels stay as built */ }
      }, 60);
    };
    var boxes = [];
    GROUPS.map(function (g) { return g.root; }).concat(DUPS.map(function (d) { return d.panel; })).forEach(function (sel) {
      var box = doc.querySelector(sel.split(' ')[0]);
      if (!box || boxes.indexOf(box) >= 0) return;
      boxes.push(box);
      new MutationObserver(statsLater).observe(box, {childList: true, subtree: true, characterData: true});
    });
    // The stance blocks are redrawn by the page: follow each one.
    $$('.chapter.story [data-theme-block] .theme-figure').forEach(function (figure) {
      new MutationObserver(function () { later(); }).observe(figure, {childList: true});
    });
    var relabel = function () { drawAll(); setTimeout(drawAll, 120); setTimeout(drawAll, 700); };
    doc.addEventListener('outlook:language', relabel);
    new MutationObserver(relabel).observe(root, {attributes: true, attributeFilter: ['lang']});
    [300, 1200, 3000].forEach(function (ms) { setTimeout(drawAll, ms); });
  }
  if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', start); else start();
})();
/* Display layer, fourth round, part B2 (runs after the page's own script and the earlier layers).
   7. Long lists show their first rows, with one button for the rest:
      the firm list under each 方法與來源 metric, and long tables in the 數據工作台.
   8. Phone widths: every library row carries its column names (the style sheet draws it as a card),
      a page turn brings the list top back into view, and the consensus card gets a shade behind it. */
(function () {
  'use strict';
  if (window.__outlookUx4b2) return;
  window.__outlookUx4b2 = true;

  var doc = document, root = doc.documentElement;
  var $$ = function (s, r) { return Array.prototype.slice.call((r || doc).querySelectorAll(s)); };
  var isEn = function () { return root.lang === 'en'; };
  var TEXT = {
    allFirms: ['顯示全部 {n} 家', 'Show all {n} firms'],
    fewerFirms: ['收合名單', 'Show fewer firms'],
    allRows: ['顯示全部 {n} 列', 'Show all {n} rows'],
    fewerRows: ['只顯示前 {m} 列', 'Show the first {m} rows']
  };
  var t = function (key, n, m) { return TEXT[key][isEn() ? 1 : 0].replace('{n}', n).replace('{m}', m); };
  var make = function (tag, cls) {
    var el = doc.createElement(tag);
    if (cls) el.className = cls;
    el.setAttribute('data-i18n-skip', '');
    el.setAttribute('translate', 'no');
    return el;
  };
  // Keeps what the reader pressed at the same place on screen while the list above or around it grows or shrinks.
  var holdInPlace = function (el, change) {
    var before = el.getBoundingClientRect().top;
    change();
    var shift = el.getBoundingClientRect().top - before;
    if (shift) window.scrollBy(0, shift);
  };

  /* ---------- 7a. 方法與來源: the firm list of a metric ---------- */
  var FIRM_LIMIT = 12;
  $$('#forecast-methods dd').forEach(function (dd) {
    var list = dd.querySelector(':scope > p');
    if (!list || dd.querySelector(':scope > .ux4-more-firms')) return;
    var count = list.querySelectorAll(':scope > span').length;
    if (count <= FIRM_LIMIT) return;
    var open = false;
    var button = make('button', 'ux4-more ux4-more-firms');
    button.type = 'button';
    var paint = function () {
      list.classList.toggle('ux4-firms-folded', !open);
      button.setAttribute('aria-expanded', open ? 'true' : 'false');
      button.textContent = open ? t('fewerFirms') : t('allFirms', count);
    };
    button._ux4Paint = paint;
    button.addEventListener('click', function () {
      holdInPlace(button, function () { open = !open; paint(); });
    });
    // A link reached by keyboard below the visible lines opens the list, so focus never lands on a hidden name.
    list.addEventListener('focusin', function (event) {
      if (open || !event.target || !event.target.getBoundingClientRect) return;
      if (event.target.getBoundingClientRect().bottom > list.getBoundingClientRect().bottom + 1) { open = true; paint(); }
    });
    list.after(button);
    paint();
  });

  /* ---------- 7b. 數據工作台: long tables ---------- */
  var ROW_LIMIT = 12, ROW_SHOW = 10;
  var workbench = doc.getElementById('workbench');
  var rowsOpen = function (panel) { return panel.getAttribute('data-ux4-rows-open') === '1'; };
  var setRowsOpen = function (panel, open) {
    panel.setAttribute('data-ux4-rows-open', open ? '1' : '0');   // kept while the chart redraws (a filter, a sort)
    $$('.ux4-more-rows', panel).forEach(function (button) { if (button._ux4Paint) button._ux4Paint(); });
  };
  function capTables() {
    $$('.chart > .table-wrap > table', workbench).forEach(function (table) {
      if (table.hasAttribute('data-ux4-rows')) return;
      var body = table.tBodies[0], panel = table.closest('[data-chart]'), wrap = table.parentElement;
      if (!body || !panel) return;
      // Rows another script already hides are not counted, so a cap is never laid over a cap.
      var rows = Array.prototype.filter.call(body.rows, function (row) { return !row.hidden && row.style.display !== 'none'; });
      table.setAttribute('data-ux4-rows', rows.length);
      if (rows.length <= ROW_LIMIT) return;
      rows.slice(ROW_SHOW).forEach(function (row) { row.classList.add('ux4-row-extra'); });
      var button = make('button', 'ux4-more ux4-more-rows');
      button.type = 'button';
      button._ux4Paint = function () {
        var open = rowsOpen(panel);
        table.classList.toggle('ux4-capped', !open);
        button.setAttribute('aria-expanded', open ? 'true' : 'false');
        button.textContent = open ? t('fewerRows', rows.length, ROW_SHOW) : t('allRows', rows.length, ROW_SHOW);
      };
      button.addEventListener('click', function () {
        holdInPlace(button, function () { setRowsOpen(panel, !rowsOpen(panel)); });
      });
      wrap.after(button);
      button._ux4Paint();
    });
  }
  if (workbench) {
    var capQueued = false;
    new MutationObserver(function () {
      if (capQueued) return;
      capQueued = true;
      Promise.resolve().then(function () { capQueued = false; capTables(); });
    }).observe(workbench, {childList: true, subtree: true});
    capTables();
    // Reveal a capped row before the note's return scroll, including on history navigation.
    workbench.addEventListener('outlook:note-target',function(event){
      var row = event.target.closest('table.ux4-capped tr.ux4-row-extra');
      if (row) setRowsOpen(row.closest('[data-chart]'), true);
    });
  }

  /* ---------- 8a. Library: column names on every cell, so a row can stand alone as a card ---------- */
  var explorer = doc.getElementById('explorer');
  var WIDE = {'章節或位置': 1, '主題': 1, '指標／市場': 1, '類別／口徑': 1, '來源': 1};
  function labelCells() {
    var table = explorer.querySelector('.data-area table');
    if (!table || table.hasAttribute('data-ux4-cards') || !table.tHead || !table.tBodies[0]) return;
    var i18n = window.outlookI18n;
    // The column names are read in the page's source language; the page's own language switch translates
    // data-label and puts it back, as it does for the consensus table.
    var heads = Array.prototype.map.call(table.tHead.rows[0].cells, function (th) {
      return ((i18n && i18n.sourceContent ? i18n.sourceContent(th) : th.textContent) || '').trim();
    });
    table.setAttribute('data-ux4-cards', heads[0] === '機構' ? 'data' : 'sources');
    table.setAttribute('role', 'table');
    table.tHead.setAttribute('role', 'rowgroup');
    table.tHead.rows[0].setAttribute('role', 'row');
    Array.prototype.forEach.call(table.tHead.rows[0].cells, function (th) { th.setAttribute('role', 'columnheader'); });
    table.tBodies[0].setAttribute('role', 'rowgroup');
    Array.prototype.forEach.call(table.tBodies[0].rows, function (row) {
      row.setAttribute('role', 'row');
      Array.prototype.forEach.call(row.cells, function (cell, index) {
        cell.setAttribute('role', index ? 'cell' : 'rowheader');
        if (!index || !heads[index]) return;
        cell.setAttribute('data-label', heads[index]);
        if (WIDE[heads[index]]) cell.classList.add('ux4-wide');
      });
    });
  }
  if (explorer) {
    var labelQueued = false;
    new MutationObserver(function () {
      if (labelQueued) return;
      labelQueued = true;
      Promise.resolve().then(function () { labelQueued = false; labelCells(); });
    }).observe(explorer, {childList: true, subtree: true});
    labelCells();
    // A page turn at the foot of a long page of rows brings the top of the list back into view.
    explorer.addEventListener('click', function (event) {
      var button = event.target && event.target.closest ? event.target.closest('.page-controls .action') : null;
      var status = explorer.querySelector('.explorer-status');
      if (!button || !status) return;
      if (status.getBoundingClientRect().top < 0) status.scrollIntoView({block: 'start'});
    });
  }

  /* ---------- 8b. Consensus card: a shade behind it (the style sheet shows it at phone width only) ---------- */
  var shade = null;
  new MutationObserver(function () {
    var card = doc.querySelector('body > .ux-metric');
    if (card && !shade) {
      shade = make('div', 'ux4-sheet-shade');
      shade.setAttribute('aria-hidden', 'true');
      doc.body.insertBefore(shade, card);   // a tap on it closes the card through the card's own click-away rule
    } else if (!card && shade) {
      shade.remove();
      shade = null;
    }
  }).observe(doc.body, {childList: true});

  // Reword this layer's buttons when the reader switches language.
  new MutationObserver(function () {
    $$('.ux4-more').forEach(function (button) { if (button._ux4Paint) button._ux4Paint(); });
  }).observe(root, {attributes: true, attributeFilter: ['lang']});
})();

;
/* A continuous, edited article and the unabridged research share one set of
   anchors. Opening a source never discards current filter or quarter choices. */
(()=>{
  'use strict';
  const {$,$$,lang,el}=outlookArt;
  const doc=document.documentElement,rail=$('.rail'),toc=$('#toc');
  const contextLinks=el('div','toc-context',toc);
  toc.insertBefore(contextLinks,$('.toc-appendix',toc));
  contextLinks.setAttribute('data-i18n-skip','');
  const related={
    macro:['fed-ten','curve','dollar'],rates:['curve','fed-ten','shock'],
    credit:['regional','funding','shock'],ai:['funding','regional'],
    fiscal:['europe','dollar'],fx:['dollar','europe','fed-ten'],
    scenarios:['shock','curve','regional'],private:['regional','funding','shock']
  };
  const shortcuts=[
    ['compare-curve','美債曲線變化','US curve shifts'],
    ['compare-fed-ten','Fed 與十年券','Fed and the 10Y'],
    ['compare-regional','美歐 IG 與 HY','US–Europe credit'],
    ['compare-funding','AI 發債與資金來源','AI funding'],
    ['compare-europe','英德長債與政策','Gilts vs Bunds'],
    ['compare-dollar','美元與美歐利差','USD & rate gap'],
    ['compare-shock','利率與利差試算','Rate/spread test']
  ];
  function shortcut(host,[id,zh,en]){
    const link=el('a','',host);link.href='#'+id;
    link.addEventListener('click',()=>{if(toc.classList.contains('open'))$('.mobile-nav').click();});
    return ()=>link.textContent=lang(zh,en);
  }
  const fastLinks=shortcuts.map(x=>shortcut(contextLinks,x));
  // A chapter's subtopics and its most useful cross-checks live together.
  // The shorter mobile menu already lists all seven comparisons directly.
  for(const [chapter,ids] of Object.entries(related)){
    const group=$('.toc-chapter[data-chapter="'+chapter+'"]>.toc-subs',toc);
    if(!group)continue;
    const box=el('div','toc-checks',group);box.setAttribute('data-i18n-skip','');
    for(const id of ids){
      const item=shortcuts.find(x=>x[0]==='compare-'+id);
      if(item)fastLinks.push(shortcut(box,item));
    }
  }
  function navLabels(){
    contextLinks.dataset.label=lang('跨市場比較','Cross-market comparisons');fastLinks.forEach(f=>f());
    $$('.toc-chapter:not(.toc-appendix):not(.toc-appendix + .toc-chapter)',toc).forEach(g=>{
      const link=$('a',g);
      const subs=$('.toc-subs',g);
      if(subs)subs.dataset.label=link.dataset.navNumber+'  '+link.textContent;
    });
  }
  navLabels();document.addEventListener('outlook:language',navLabels);

  const full=()=>!doc.classList.contains('read-main');
  const switches=[];
  function addSwitch(position,relative){
    const node=el('div','edition-switch');
    node.setAttribute('role','group');node.classList.add(position);
    for(const wide of [false,true]){
      const b=el('button','edition-choice',node);b.type='button';
      b.dataset.reading=wide?'full':'main';
      b.addEventListener('click',()=>{
        setFull(wide);
        if(node.closest('.rail')&&toc.classList.contains('open'))$('.mobile-nav').click();
      });
    }
    switches.push(node);
    if(position==='edition-rail')rail.insertBefore(node,toc);
    else if(position==='edition-menu')toc.prepend(node);
    else relative.prepend(node);
  }
  addSwitch('edition-rail');addSwitch('edition-menu');
  const sectionIntro=el('div','edition-inline');
  $('#highlights-title').after(sectionIntro);
  const hint=el('span','edition-hint',sectionIntro);
  addSwitch('edition-top',sectionIntro);
  const modal=el('dialog','passage-notes',document.body);
  modal.setAttribute('aria-labelledby','passage-heading');
  const header=el('header','passage-top',modal);
  const heading=el('h2','passage-heading',header);heading.id='passage-heading';
  const dismiss=el('button','passage-close',header);dismiss.type='button';dismiss.textContent='×';
  dismiss.setAttribute('autofocus','');
  const content=el('div','passage-content',modal),buttons=el('div','passage-links',modal);
  // Source templates keep the original link and page locator. Allow the
  // document's translator to process these once inserted into the dialog.
  for(const n of [modal,content])n.removeAttribute('data-i18n-skip');
  const read=el('button','passage-button',buttons);read.type='button';
  const done=el('button','passage-button',buttons);done.type='button';
  const noteBack=el('button','passage-button return-to-quote',buttons);noteBack.type='button';noteBack.hidden=true;
  buttons.insertBefore(noteBack,done);
  let target;
  const place=$('#position');
  // Keep a usable location label even when English titles outgrow the phone bar.
  function locationTag(){
    const item=$('#toc a[aria-current="location"]'),id=item?.hash.slice(1);
    const tags={
      overview:['01 本期重點','01 Overview'],macro:['02 總經','02 Macro'],rates:['03 利率','03 Rates'],
      credit:['04 信用','04 Credit'],ai:['05 AI 融資','05 AI'],fiscal:['06 財政','06 Fiscal'],
      fx:['07 匯率','07 FX'],scenarios:['08 情境','08 Scenarios'],private:['09 私募','09 Private'],
      appendix:['數據與工具','Data'],library:['研究原文','Library']
    };
    if(tags[id])place.dataset.mini=lang(...tags[id]);
    else delete place.dataset.mini;
  }
  if(place){
    locationTag();
    new MutationObserver(locationTag).observe(toc,{subtree:true,attributes:true,attributeFilter:['aria-current']});
  }
  const rawPlotFor=item=>{
    const block=item.closest('[data-story]'),slug=block.dataset.story;
    const index=Array.from(block.querySelectorAll('.essay-step')).indexOf(item);
    let offset=0;
    for(const plot of report.narrative.sequences[slug]?.plots||[]){
      if(index<offset+plot.steps.length)return plot;
      offset+=plot.steps.length;
    }
  };
  const local=v=>String(v).includes('|')?lang(...v.split('|')):String(v);
  function valuesFor(item){
    const p=rawPlotFor(item);
    if(!p||p.kind==='route')return;
    const frame=el('div','passage-values',content);
    el('h3','',frame).textContent=local(p.title);
    const shared=p.kind==='observations'||p.kind==='splitGrowth';
    const displayed=shared?readingArt.displayRows(p):null;
    if(p.kind==='splitGrowth')el('p','',frame).textContent=readingArt.growthTotal(p);
    const scroll=el('div','values-scroll',frame),table=el('table','',scroll),head=table.createTHead().insertRow();
    const body=table.createTBody(),observations=p.kind==='observations',range=p.kind==='range'||observations;
    for(const label of [lang('比較項目','Series'),...((!range&&p.cols)||[lang('數值','Value')])]){
      const cell=el('th','',head);cell.scope='col';cell.textContent=local(label);
    }
    const fmt=v=>typeof v==='number'?v.toLocaleString('en-US',{minimumFractionDigits:p.digits??0,maximumFractionDigits:Math.max(4,p.digits??0)}):local(v);
    for(const [i,[name,...values]] of p.rows.entries()){
      const row=body.insertRow();
      const h=el('th','',row);h.scope='row';h.textContent=local(name);
      if(displayed){
        const {group,name,value}=displayed[i];
        h.textContent=group?group+' · '+name:name;
        row.insertCell().textContent=value;
      }else if(range&&values.length===3){
        row.insertCell().textContent=fmt(values[0])+'–'+fmt(values[2])+lang('，中位數 ',' · median ')+fmt(values[1]);
      }else if(range){
        row.insertCell().textContent=values.map(fmt).join('–');
      }else for(const [j,value] of values.entries()){
        row.insertCell().textContent=(p.kind==='pair'?p.qualifiers?.[j]??'':'')+fmt(value)+(p.unit==='%'?'%':'');
      }
    }
    el('small','',frame).textContent=local(p.note);
  }
  function labels(){
    if(place)locationTag();
    for(const group of switches){
      group.setAttribute('aria-label',lang('正文閱讀方式','Article view'));
      for(const button of group.children){
        const long=button.dataset.reading==='full';
        button.textContent=long?lang('全文','Full text'):lang('摘要','Summary');
        button.setAttribute('aria-pressed',String(long===full()));
      }
    }
    hint.textContent=full()?lang('含逐家論據、明細圖表與原始圖頁','Includes evidence, detailed comparisons and source figures'):
      lang('各章直接對照預測與分歧','A cross-institution view of each market');
    read.textContent=lang('從這段讀全文','Read the full passage in context');
    done.textContent=lang('返回主文','Back to article');
    noteBack.textContent=lang('回到引文','Back to text');
    dismiss.setAttribute('aria-label',lang('關閉','Close'));
  }
  function here(){
    const at=document.elementFromPoint(innerWidth*.42,innerHeight*.62);
    const mark=at?.closest('.essay-step,.scroll-essay,.topic,.lead-exhibit,.story-head,.chapter,.highlights,.buy-lens');
    if(!mark)return null;
    return mark.matches('.scroll-essay')?$('.is-reading',mark)||mark:mark;
  }
  function setFull(on,element=here(),record=true){
    if(full()===on)return;
    // Preserve the exact paragraph when switching edition, including on mobile.
    const top=element?.getBoundingClientRect().top;
    doc.classList.toggle('read-main',!on);labels();
    if(record){
      try{
        const url=new URL(location.href);
        if(on)url.searchParams.set('read','full');else url.searchParams.delete('read');
        history.replaceState(history.state,'',url.href);
      }catch(_){/* File readers can disallow replaceState. */}
    }
    if(element?.isConnected){
      const y=element.getBoundingClientRect().top;
      if(Number.isFinite(y)&&Number.isFinite(top)&&Math.abs(y-top)>1)scrollBy({top:y-top,behavior:'instant'});
    }
    document.dispatchEvent(new Event('outlook:reading'));
    window.dispatchEvent(new Event('resize'));
  }
  function openCopy(item){
    if(!item)return;
    target=item;
    const signals=item.matches('.topic-close');
    if(signals)delete modal.dataset.readingBack;
    else modal.dataset.readingBack=item.id;
    heading.textContent=$(signals?'.close-signal p':'h4',item).textContent;
    content.replaceChildren();noteBack.hidden=true;noteBack.onclick=null;
    if(!signals)valuesFor(item);
    const sources=new Map();
    for(const paragraph of $$(signals?'.close-watch li':':scope > .body-copy',item)){
      let copy=paragraph.cloneNode(true);
      if(signals){
        const para=document.createElement('p');
        para.append(...copy.childNodes);
        copy=para;
      }
      for(const ref of $$('sup.note-ref',copy)){
        const original=document.getElementById(ref.id);
        if(original){
          const index=sources.size+1,data=$('template',original)?.content;
          const token=original.dataset.note;
          if(!sources.has(token))sources.set(token,{index,data});
          const sup=document.createElement('sup');
          sup.dataset.localNote=String(sources.get(token).index);ref.replaceWith(sup);
        }else ref.remove();
      }
      // Bundle adjacent notes into one keyboard target. Numbering restarts in
      // this dialog, independently from the long-form endnotes.
      for(const tag of $$('sup[data-local-note]',copy)){
        if(!copy.contains(tag))continue;
        const numbers=[Number(tag.dataset.localNote)];
        for(;;){
          const next=tag.nextSibling;
          if(next?.nodeType===3&&!next.textContent.trim()&&next.nextSibling?.matches?.('sup[data-local-note]')){next.remove();continue;}
          if(!next?.matches?.('sup[data-local-note]'))break;
          const n=Number(next.dataset.localNote);
          if(!numbers.includes(n))numbers.push(n);
          next.remove();
        }
        const description=numbers.length>2&&numbers.every((v,k)=>v===numbers[0]+k)?
          numbers[0]+'–'+numbers[numbers.length-1]:numbers.join(', ');
        const local=el('button','local-note',tag);local.type='button';
        local.textContent='['+description+']';local.setAttribute('aria-label',lang('查看來源 '+description,'See sources '+description));
        local.addEventListener('click',()=>{
          const rows=$$('.passage-list:not(.passage-additional) li',content);
          rows.forEach((row,i)=>row.classList.toggle('origin-focus',numbers.includes(i+1)));
          const target=rows[numbers[0]-1];if(!target)return;
          target.tabIndex=-1;target.focus({preventScroll:true});
          content.scrollTop+=target.getBoundingClientRect().top-content.getBoundingClientRect().top-10;
          noteBack.hidden=false;noteBack.onclick=()=>{
            content.scrollTop+=local.getBoundingClientRect().top-content.getBoundingClientRect().top-50;
            local.focus({preventScroll:true});noteBack.hidden=true;rows.forEach(row=>row.classList.remove('origin-focus'));
          };
        });
      }
      copy.removeAttribute('id');copy.className='';content.appendChild(copy);
    }
    if(sources.size){
      const sub=el('h3','passage-sources',content);
      sub.textContent=lang('來源與數據位置','Sources and locations');
      const list=el('ol','passage-list',content);
      for(const [txt,{data}] of sources){
        const li=el('li','',list);
        if(data)li.appendChild(data.cloneNode(true));else li.textContent=txt;
      }
    }
    // A table can compare every firm in a small group while the current
    // paragraph discusses just one. Include sources from the other steps.
    const block=item.closest('[data-story]'),seq=block&&report.narrative.sequences[block.dataset.story];
    const related=new Map();
    for(const ref of block?$$('.body-copy sup.note-ref',block):[]){
      const token=ref.dataset.note;
      if(!sources.has(token)&&!related.has(token))related.set(token,$('template',ref)?.content);
    }
    if(related.size||seq?.extraSources?.length){
      el('h3','passage-sources',content).textContent=lang('這組圖表的其他來源','Further sources for this comparison');
      const list=el('ul','passage-list passage-additional',content);
      for(const [txt,data] of related){
        const li=el('li','',list);
        if(data)li.appendChild(data.cloneNode(true));else li.textContent=txt;
      }
      for(const html of seq?.extraSources||[])el('li','',list).innerHTML=html;
    }
    if(seq?.metrics?.length){
      const row=el('div','passage-metrics',$('.passage-values',content)||content);
      el('span','',row).textContent=lang('比較各家預測','Compare individual forecasts');
      for(const key of seq.metrics){
        const m=report.consensus.find(m=>m.key===key);
        if(!m)continue;
        const a=el('a','',row);
        a.dataset.compareMetric=key;
        a.href='?metric='+encodeURIComponent(key)+'#g-numbers';
        a.textContent=(window.outlookI18n?.text(m.label)||m.label)+' →';
        a.addEventListener('click',()=>modal.close());
      }
    }
    for(const n of $$('.passage-list,.passage-list li',content))n.removeAttribute('data-i18n-skip');
    window.outlookI18n?.flush();
    if(!modal.open)outlookCompat.openDialog(modal);content.scrollTop=0;
  }
  function openOpinions(trigger){
    target=trigger.closest('.topic');
    delete modal.dataset.readingBack;
    const block=$('[data-theme-block]',target);
    const groups=$$('[data-opinion]',target);
    const source=$$('.theme-camp',block);
    heading.textContent=$('.theme-question',block)?.textContent||$('.subhead',target).textContent;
    content.replaceChildren();noteBack.hidden=true;noteBack.onclick=null;
    const chooser=el('div','opinion-options',content);
    const list=el('div','opinion-list',content);
    function select(key){
      for(const b of chooser.children)b.setAttribute('aria-pressed',String(b.dataset.key===key));
      const original=source.find(c=>c.dataset.position===key);
      list.replaceChildren();
      if(!original)return;
      for(const row of $$('li',original)){
        const entry=el('div','opinion-row',list);
        el('b','',entry).textContent=$('.theme-inst',row).textContent;
        const words=el('div','opinion-words',entry);
        el('span','',words).textContent=$('.theme-summary',row).textContent;
        const item=report.themes?.themes?.find(t=>t.id===block.dataset.themeBlock)?.stances?.find(o=>
          o.position===key&&o.institution===(row.dataset.name||$('.theme-inst',row).dataset.gInst||$('.theme-inst',row).dataset.inst));
        const url=item?.url||report.sources[item?.source]?.url;
        if(/^https?:\/\//.test(url||'')){
          const link=el('a','opinion-original',words);
          link.href=url;link.target='_blank';link.rel='noopener noreferrer';
          link.textContent=[item?.published,lang('原文 ↗','Source ↗')].filter(Boolean).join(' · ');
          link.title=window.outlookI18n?.text(item?.source_title||'')||item?.source_title||'';
        }
      }
      content.scrollTop=0;
    }
    for(const control of groups){
      const b=el('button','',chooser);
      b.type='button';b.textContent=$('.view-label',control).textContent+' '+control.dataset.count;
      b.dataset.key=control.dataset.opinion;
      b.addEventListener('click',()=>select(b.dataset.key));
    }
    select(trigger.dataset.opinion);
    outlookCompat.openDialog(modal);
  }
  document.addEventListener('click',e=>{
    const opinion=e.target.closest('[data-opinion]');
    if(opinion)openOpinions(opinion);
    const indicators=e.target.closest('.watch-open');
    if(indicators)openCopy(indicators.closest('.topic-close'));
  });
  const close=()=>modal.close();
  done.addEventListener('click',close);dismiss.addEventListener('click',close);
  modal.addEventListener('click',evt=>{if(evt.target===modal)close();});
  read.addEventListener('click',()=>{close();setFull(true,target);});
  document.addEventListener('outlook:language',labels);
  // A browser Find operation also includes the original supporting research.
  addEventListener('keydown',e=>{
    if(!full()&&(e.metaKey||e.ctrlKey)&&e.key.toLowerCase()==='f'&&!e.defaultPrevented)setFull(true,here(),false);
  },{capture:true});
  labels();
  window.outlookReading={setFull,openCopy,full};
})();

/* Cross-market questions whose answers are hard to see in separate outlooks.
   The referenced tables and the complete source-based exhibits share these
   inputs. All calculations are local. */
(()=>{
  'use strict';
  const {$,$$,lang,small,clamp,numeric,pct,sign,svg,line,dot,text,gradient,color,reduce}=outlookArt;
  const {esc}=readingArt;
  const teal=color.teal,slate=color.blue,gold='#94621e',red=color.red,tint='#d7e8e1';
  const metric=k=>report.consensus.find(row=>row.key===k);
  const forecasts=Object.fromEntries(Object.values(report.workbenchViews).flatMap(g=>g.views.map(v=>[v.key,v.points])));
  const dotData=new Map();
  const hosts=[];
  const med=a=>{const s=[...a].sort((x,y)=>x-y);return (s[Math.floor((s.length-1)/2)]+s[Math.floor(s.length/2)])/2;};
  const t=(x,y,str,cls='axis',anchor='middle',colour=color.ink)=>text(x,y,esc(str),cls,anchor,colour);
  const button=(name,id,on=false)=>`<button type="button" data-choice="${esc(id)}" aria-pressed="${on}">${esc(name)}</button>`;
  const blank=(label,mount,where,content)=>{
    const host=document.createElement('section');
    host.id='compare-'+label;
    host.className='inside-compare compare-'+label;
    host.setAttribute('data-i18n-skip','');
    host.setAttribute('aria-labelledby','caption-'+label);
    mount[where](host);
    hosts.push(()=>content(host));
  };
  function layout(host,heading,cap,body,alt,options=''){
    const id=host.id.replace('compare-','');
    host.innerHTML=`<div class="comparison-plot"><div class="comparison-top"><h3 id="caption-${id}">${heading}</h3>${options}</div>
       <div class="compare-canvas"></div><div class="comparison-caption">${cap}</div></div>
       <div class="comparison-reader"><h4>${body}</h4><div class="comparison-result" aria-live="polite"></div>${alt}</div>`;
    return [$('.compare-canvas',host),$('.comparison-result',host)];
  }
  function linkTo(id,label){
    return `<a href="#${id}" class="comparison-more">${esc(label)} <span aria-hidden="true">→</span></a>`;
  }
  function refresh(host,index){
    $$('[data-choice]',host).forEach(b=>{
      const picked=b.dataset.choice===String(index);
      b.setAttribute('aria-pressed',String(picked));
      if(picked&&b.closest('.comparison-tabs'))b.closest('.comparison-tabs').dataset.printMode=b.textContent;
    });
  }
  function keys(container){
    container.addEventListener('keydown',ev=>{
      const btn=ev.target.closest('[data-choice]');
      if(!btn||!['ArrowLeft','ArrowRight','Home','End'].includes(ev.key))return;
      const buttons=$$('[data-choice]',container);ev.preventDefault();
      const index=ev.key==='Home'?0:ev.key==='End'?buttons.length-1:
        (buttons.indexOf(btn)+(ev.key==='ArrowRight'?1:-1)+buttons.length)%buttons.length;
      buttons[index].focus({preventScroll:true});buttons[index].click();
    });
  }
  // Group 10Y forecasts by the same team's Fed upper-bound assumption. No
  // fitted relationship and no substitution when one of the legs is missing.
  const f=metric('fed').points,long=metric('ust-10y').points;
  for(const [name,v] of Object.entries(f)){
    if(!Number.isFinite(long[name]))continue;
    if(!dotData.has(v))dotData.set(v,[]);
    dotData.get(v).push([name,long[name]]);
  }
  const keysFed=[...dotData.keys()].sort((a,b)=>a-b);
  const joint=[...dotData.values()].flat(),n=joint.length;
  let selectedFed=keysFed.includes(report.narrative.executive.current)?report.narrative.executive.current:keysFed[Math.floor(keysFed.length/2)];
  // Row-level dates and sources belong with the selected group. A September
  // endpoint remains visible in the broad comparison, with its effect shown
  // if it determines the outer bound.
  const samples=Object.fromEntries(['fed','ust-10y'].map(k=>[k,new Map(metric(k).observations.map(r=>[r.institution,r]))]));
  const isNear=team=>['fed','ust-10y'].some(k=>samples[k].get(team)?.scope==='month');
  const englishName=v=>lang(v,window.outlookI18n?.text(v)||v);
  function displayName(team){
    return esc(englishName(team).replace(/（/g,' ').replace(/）/g,''));
  }
  function srcLink(row,label){
    const src=report.sources[row.source],url=src?.url;
    if(!url||!/^https?:\/\//i.test(url)){
      const title=src?.title?englishName(src.title):lang('研究摘錄','Research excerpt');
      return '<span data-no-public-url>'+esc(label)+' · '+esc(title)+' ('+lang('無公開原表','source table unavailable')+')</span>';
    }
    return `<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(label)} ↗</a>`;
  }
  function leg(team,key){
    const row=samples[key].get(team);
    if(!row)return '';
    const when=row.scope==='month'?row.rawPeriod:row.scope==='quarter-average'?lang('Q4 季均','Q4 avg'):lang('第四季末','Q4 end');
    const pts=v=>v.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:3});
    let from='';
    if(row.methods?.includes('fed-mid')||row.methods?.includes('fed-grid')){
      if(Number.isFinite(row.rawValue))from=lang('，原表 ',' from ')+pts(row.rawValue)+'%';
    }else if(Number.isFinite(row.low)&&Number.isFinite(row.high)){
      from=lang('，區間 ',' range ')+pts(row.low)+'–'+pts(row.high)+'%';
    }
    return srcLink(row,(key==='fed'?'Fed ':'10Y ')+when+' · '+pct(row.value)+from);
  }

  function conditioned(host){
    const [art,caption]=layout(host,lang('Fed 上限相同，十年券差多少？','Same Fed ceiling, how far apart are ten-year forecasts?'),
      lang('選 Fed 上限（%）看十年券分布。實心為第四季末或季均，空心含九月預測。','Select a Fed ceiling (%). Solid dots use Q4 ends or averages. Open dots include September.'),
      lang('政策利率相同，長債定價仍有落差','One policy rate, different long yields'),
      `<p>${lang('長端還反映通膨、成長和承接新券需要的補償。即使押對 Fed，十年券價格仍可能偏離預期。','Inflation, growth and the premium needed to absorb new supply can move the ten-year even when a Fed call proves correct.')}</p>
      <details class="matched-source"><summary>${lang('查看同組預測','View matched forecasts')}</summary><div></div></details>`);
    const values=joint.map(row=>row[1]),lo=Math.floor((Math.min(...values)-.09)*4)/4,hi=Math.ceil((Math.max(...values)+.03)*4)/4;
    const x=i=>101+441*i/Math.max(1,keysFed.length-1), y=v=>251-(v-lo)/(hi-lo)*204;
    let base=t(7,24,lang('美債 10Y，%','UST 10Y, %'),'axis','start')+t(585,24,lang(n+' 組配對',n+' pairs'),'tick','end');
    for(let i=lo;i<=hi;i+=.25)base+=line(53,y(i),583,y(i))+t(45,y(i)+6,i.toFixed(2),'tick','end');
    let layers='';
    keysFed.forEach((rate,i)=>{
      const points=dotData.get(rate).sort((a,b)=>a[1]-b[1]),xx=x(i);
      let dots='',used=[];
      for(const [name,val]of points){
        const yy=y(val);
        const shift=[0,15,-15,30,-30].find(k=>!used.some(([a,b])=>Math.abs(k-a)<14&&Math.abs(yy-b)<15))??0;
        used.push([shift,yy]);
        dots+=`<circle class="${isNear(name)?'near-month':'both-q4'}" cx="${xx+shift}" cy="${yy}" r="6.6" stroke="var(--paper)" stroke-width="1.5"><title>${esc(name)}  ·  ${pct(val)}</title></circle>`;
      }
      const aligned=points.filter(([name])=>!isNear(name));
      const alignedSpan=aligned.length?line(xx,y(aligned[0][1]),xx,y(aligned[aligned.length-1][1]),teal,'stroke-width="2.2"'):'';
      layers+=`<g class="dot-column" data-rate="${rate}"><rect x="${xx-39}" width="78" y="36" height="225" rx="5" fill="${tint}"/>${line(xx,y(points[0][1]),xx,y(points[points.length-1][1]),'#8a9394','stroke-dasharray="3 4"')}${alignedSpan}${dots}${t(xx,284,rate.toFixed(2),'value')}${t(xx,307,'n='+points.length,'tick')}</g>`;
    });
    art.innerHTML=svg(600,320,base+layers,lang('Fed 上限與美債 10 年期殖利率分布','Fed ceiling and ten-year Treasury yield distribution'),'pairs-plot')+
      `<div class="buckets" role="group" aria-label="${lang('Fed 利率上限','Fed rate ceiling')}">${keysFed.map((rate,i)=>`<button type="button" style="left:${(x(i)-40)/6}%" data-choice="${rate}" aria-label="Fed ${pct(rate)} · n=${dotData.get(rate).length}"></button>`).join('')}</div>`;
    function focus(rate){
      selectedFed=rate;refresh(art,rate);
      $$('.dot-column',art).forEach(g=>g.classList.toggle('picked',+g.dataset.rate===rate));
      const rows=dotData.get(rate),lo=rows[0][1],hi=rows[rows.length-1][1];
      const spread=Math.round((hi-lo)*100);
      const inQ4=rows.filter(([team])=>!isNear(team)),aligned=inQ4.length>=2;
      const primary=aligned?inQ4:rows;
      const bottom=primary[0][1],top=primary[primary.length-1][1];
      const w=Math.round(100*(top-bottom));
      caption.innerHTML=`<div class="compare-stat"><b>${w} bp</b><span>${aligned?lang('第四季 10Y 預測全距','Q4 10Y forecast span'):lang('10Y 預測全距','10Y forecast span')}</span></div>
        <p>${lang(`Fed 上限同為 ${pct(rate)} 的 ${primary.length} 組預測，十年券落在 ${pct(bottom)} 至 ${pct(top)}，中位數 ${pct(med(primary.map(r=>r[1])))}。`,
        `With the Fed ceiling at ${pct(rate)}, ${primary.length} ten-year forecasts span ${pct(bottom)} to ${pct(top)}. The median is ${pct(med(primary.map(r=>r[1])))}.`)}</p>`;
      if(inQ4.length<rows.length){
        const effect=spread===w?lang('全距不變','the span is unchanged'):lang(`全距擴至 ${spread} bp`,`the span rises to ${spread} bp`);
        caption.innerHTML+=`<p class="date-effect">${lang(`納入九月點位後共 ${rows.length} 組，${effect}（${pct(lo)}–${pct(hi)}）。`,
          `Including September gives ${rows.length} pairs and ${effect} (${pct(lo)}–${pct(hi)}).`)}</p>`;
      }
      const scroller=$('.matched-source>div',host);
      scroller.setAttribute('tabindex','0');
      if(scroller.parentElement.open)scroller.scrollTop=0;
      $('.matched-source>div',host).innerHTML=`<p>${lang('依研究團隊配對，兩項預測可能來自不同報告。Fed 採可比上限，原表利率與換算值有別時並列。','Latest pair for each team, sometimes from different reports. The Fed target is expressed as an upper bound. Original rates are shown when converted.')}</p>`+
        rows.map(([team,yieldValue])=>`<div class="matched-row"><span>${displayName(team)}</span><b>${pct(yieldValue)}</b><div class="leg-links">${leg(team,'fed')}${leg(team,'ust-10y')}</div></div>`).join('');

    }
    $$('button',art).forEach(b=>b.addEventListener('click',()=>focus(+b.dataset.choice)));
    keys(art);focus(selectedFed);
  }
  let grade='ig';
  function spread(host){
    const [art,caption]=layout(host,lang('美歐公司債，哪邊多給利差？','Where is the wider spread?'),
      `<span class="market-us">${lang('美國','US')}</span><span class="market-eu">${lang('歐洲','Europe')}</span><span>${lang('同一團隊兩地配對，單位 bp','Matched pairs, bp')}</span>`,
      lang('同一評級，地區排序也會翻轉','Regional rankings can reverse'),
      `<p>${lang('選市場還要比較久期、產業權重和換匯成本。跨區利差較寬，未必能多留下同樣幅度的收益。','Match duration, sector weights and hedging costs. A wider regional spread need not deliver the same extra return.')}</p>
        <small>${lang('JPM PB 取區間中點。DB、JPM PB 與 Allianz 為年底，DWS 為九月。','JPM PB uses midpoints. DB, JPM PB and Allianz are for year-end, DWS for September.')}</small>
        <details class="matched-source regional-basis"><summary>${lang('比對原始區間與基準','Compare original ranges and benchmarks')}</summary><div></div></details>
        ${linkTo('chart-defaults',lang('查看違約情境','Explore default cases'))}`,
      `<div class="comparison-tabs" role="group" aria-label="${lang('信用級別','Credit grade')}">${button('IG','ig')}${button('HY','hy')}</div>`);
    function change(value){
      grade=value;refresh(host,grade);
      const points=market=>forecasts[market+'-'+grade+'-spread'];
      const rows=points('us').map(us=>{
        const eu=points('eu').find(r=>r.institution===us.institution&&r.source===us.source&&r.period===us.period);
        return eu?[us.institution,us.value,eu.value,us.period]:null;
      }).filter(Boolean);
      const legValue=r=>Number.isFinite(r.low)&&Number.isFinite(r.high)?r.low+'–'+r.high:String(r.value);
      $('.regional-basis>div',host).innerHTML=rows.map(([name])=>{
        const leg=market=>points(market).find(r=>r.institution===name);
        const left=leg('us'),right=leg('eu');
        return `<div class="matched-row"><span>${srcLink(left,englishName(name).replace(/（/g,' ').replace(/）/g,''))}</span><b>${legValue(left)} / ${legValue(right)}</b></div>`;
      }).join('')+`<p>${lang('美國／歐洲，單位 bp。DWS 分別以美債和德債為基準。DB 與 Allianz 未明列基準，JPM PB 為原始區間。','US / Europe, bp. DWS uses Treasuries and Bunds, respectively. DB and Allianz do not specify a benchmark. JPM PB shows original ranges.')}</p>`;

      const values=rows.flatMap(r=>r.slice(1,3)), min=Math.min(...values),max=Math.max(...values);
      const step=grade==='ig'?10:25,lo=Math.floor((min-1)/step)*step,hi=Math.ceil((max+1)/step)*step;
      const x=v=>142+314*(v-lo)/(hi-lo);
      // Three rows need 282; each further pair adds its own 81.
      const height=39+81*Math.max(3,rows.length);
      let g=t(8,27,'2027 · '+grade.toUpperCase(),'axis','start')+t(588,27,lang('美 − 歐','US − EU'),'axis','end');
      for(let v=lo;v<=hi;v+=step)g+=line(x(v),49,x(v),height-22)+t(x(v),28,v,'tick');
      const delta=rows.map(([name,a,b])=>a-b);
      rows.forEach(([name,a,b,period],i)=>{
        const yy=83+i*81;
        const when=period==='2027Q4'?lang('年底','Year-end'):period==='2027-09'?lang('9 月','Sep'):period;
        g+=`<g class="range-pair" data-period="${esc(period)}">${t(8,yy-3,name.replace('（PB）',' PB'),'axis','start')}${t(8,yy+20,when,'tick pair-date','start')}${line(x(a),yy,x(b),yy,'#94aaa6','stroke-width="4"')}
          ${dot(x(a),yy,teal,6.5)}${dot(x(b),yy,gold,6.5)}${t(x(a),yy-15,a,'value halo','middle',teal)}${t(x(b),yy+28,b,'value halo','middle',gold)}
          ${t(586,yy+6,sign(delta[i]),'prominent','end',delta[i]>0?teal:gold)}</g>`;
      });
      art.innerHTML=svg(600,height,g,rows.map(([name,a,b,period])=>name+' '+period+' US '+a+', EU '+b).join(' / '),'compare-spread');
      const a=sign(Math.min(...delta)),b=sign(Math.max(...delta)), pos=delta.filter(x=>x>0).length;
      caption.innerHTML=`<div class="compare-stat"><b>${a}${lang(' 至 ',' to ')}${b}</b><span>bp</span></div><p>${lang(
        `${rows.length} 組美歐 ${grade.toUpperCase()} 配對中，有 ${pos} 組預估美國利差較寬。以美國減歐洲計，各組的方向和幅度都不同。`,
        `${pos} of ${rows.length} paired ${grade.toUpperCase()} forecasts put the US spread above Europe. Both the size and direction of the gap vary.`)}</p>`;
    }
    for(const b of $$('.comparison-tabs button',host))b.addEventListener('click',()=>change(b.dataset.choice));
    keys($('.comparison-tabs',host));change(grade);
  }


  // Multi-year funding is deliberately separated from annual gross issuance.
  let basis='capital';
  function funding(host){
    const [art,caption]=layout(host,lang('從年度發債，到建設資金來源','From annual issuance to funding sources'),
      '',lang('單年新券和五年需求，回答不同問題','Annual issuance versus longer funding needs'),
      `<p>${lang('短期先看新券需要多少買盤。拉長到建設期，還要看企業能拿出多少現金、股東能否補足缺口，以及哪些資產能做證券化。','Annual issuance measures the need for buyers. Over the build cycle, internal cash, equity and assets available for securitisation also matter.')}</p>
      ${linkTo('plate-jpm-funding',lang('對照原始資金圖','View original funding exhibit'))}`,
      `<div class="comparison-tabs" role="group" aria-label="${lang('資金需求期間','Funding horizon')}">${button('2027','annual')}${button(lang('至 2030','To 2030'),'capital')}</div>`);
    const data=report.datasets,amount=(d,src,item)=>data[d].find(r=>r.source===src&&r.item===item&&!r.superseded).value;
    const annual=['Hyperscaler IG','DC／晶片 IG'].map(k=>amount('issuance','JPM-R-13',k));
    const all=amount('issuance','JPM-R-13','US IG gross'),total=amount('ai-capital','JP10','合計');
    const share=100*(annual[0]+annual[1])/all;
    const parts=['Hyperscaler 自有現金流','股權融資','投資等級債','HY／槓桿貸款','證券化產品','Alternative capital']
      .map(item=>amount('ai-capital','JP10',item));
    const approx=amount('ai-debt','BOE-SEP','報告總額');
    function change(key){
      basis=key;refresh(host,basis);
      const yearly=basis==='annual',sum=yearly?all:total;
      const values=yearly?[...annual,all-annual[0]-annual[1]]:parts;
      const names=yearly?lang(['雲端直債','資料中心與晶片','其餘美國 IG'],['Cloud IG','Data centres & chips','Other US IG']):
        lang(['自有現金流','股權','投資級債券','高收益債與貸款','證券化','其他資金'],['Own cash flow','Equity','Investment grade','HY and loans','Securitisation','Other capital']);
      const paints=yearly?[teal,gold,'#7c93a3']:['#4d7e81','#97afaa','#1a615d','#b57936','#d0a76f','#3d5b73'];
      let g='',at=8;
      values.forEach((v,i)=>{
        const w=v/sum*584,h=yearly?58:48;
        g+=`<rect class="funding-piece" x="${at}" y="42" width="${w-2}" height="${h}" fill="${paints[i]}" rx="2"/>`;
        if(w>52)g+=t(at+w/2,yearly?78:72,(100*v/sum).toFixed(0)+'%','axis share-number','middle',yearly&&i===2?'#102735':'#fff');
        const col=yearly?0:i%2,x=col===0?8:321,y=yearly?147+51*i:133+50*Math.floor(i/2);
        g+=`<rect x="${x}" y="${y-13}" width="11" height="11" fill="${paints[i]}" rx="2"/>`+
          t(x+23,y,names[i],'axis','start')+t(yearly?590:x+266,y,yearly?numeric(v):v.toFixed(1),'value','end',color.ink)+
          line(x,y+14,yearly?590:x+266,y+14);
        at+=w;
      });
      g+=t(8,23,yearly?lang('美國 IG 毛發行，十億美元','US IG gross issuance, USD bn'):lang('建設資金，兆美元','Funding, USD tn'),'axis','start');
      art.innerHTML=svg(600,269,g,esc(names.map((name,i)=>name+' '+values[i]).join(', ')),'funding-art');
      $('.comparison-caption',host).textContent=yearly?lang('JPM Research，經公開媒體轉引。總發行含其他產業。','JPM Research via public reporting. The total includes other sectors.'):lang('JPM AM 長期資本市場假設，累積至 2030 年。各分項已四捨五入。','JPM AM long-term assumptions, cumulative through 2030. Components are rounded.');
      const debt=parts.slice(2).reduce((s,x)=>s+x,0);
      caption.innerHTML=yearly?
        `<div class="compare-stat"><b>${share.toFixed(1)}%</b><span>${lang('AI 相關發行占比','AI-linked share')}</span></div><p>${lang(
        `雲端直債和資料中心、晶片合計 ${numeric(annual[0]+annual[1])} 十億美元，已包含在 ${numeric(all)} 十億美元的美國 IG 總量中。`,
        `Cloud, data centre and chip debt accounts for $${numeric(annual[0]+annual[1])}bn of the $${numeric(all)}bn US IG total.`)}</p>`:
        `<div class="compare-stat"><b>$${total.toFixed(1)}tn</b><span>${lang('累積資金來源','Cumulative funding')}</span></div><p>${lang(
        `其中四類融資圖示合計約 ${debt.toFixed(1)} 兆美元。英國央行另引述的五年債務估計約 ${approx.toFixed(1)} 兆，不能再加到圖中。`,
        `Four financing channels sum to roughly $${debt.toFixed(1)}tn on the chart. The BoE separately cites a $${approx.toFixed(1)}tn five-year debt estimate. Do not add it to this total.`)}</p>`;
    }
    for(const b of $$('.comparison-tabs button',host))b.addEventListener('click',()=>change(b.dataset.choice));
    keys($('.comparison-tabs',host));change(basis);
  }

  // First-order price effect with separate rate and spread duration. All
  // changes are illustrative, not added to the forecast sample or stored.
  let rates=-50,credit=75,duration=7,spreadDuration=6;
  function shock(host){
    const [art,caption]=layout(host,lang('公債上漲，能抵銷多少利差走闊？','How much widening can a bond rally offset?'),
      lang('價格變動採一階久期估算。含息報酬另計一年持有收益與信用損失，未計匯率與凸性。','First-order price changes. The one-year USD return adds carry and deducts credit losses, excluding FX and convexity.'),
      lang('利率與利差的淨影響','Net price effect of rates and spreads'),
      `<div class="shock-tenors">
         <label>${lang('利率久期（年）','Rate duration (yr)')}<input type="number" id="shock-duration" step="0.5" min="0" max="30" inputmode="decimal" required value="${duration}"></label>
         <label>${lang('利差久期（年）','Spread duration (yr)')}<input type="number" id="shock-sd" step="0.5" min="0" max="30" inputmode="decimal" required value="${spreadDuration}"></label>
       </div><div class="shock-slides">
        <label>${lang('公債殖利率變動','Government yield')}<b></b><input type="range" min="-150" max="150" step="5" value="${rates}" id="shock-rate"></label>
        <label>${lang('信用利差變動','Credit spread')}<b></b><input type="range" min="-75" max="225" step="5" value="${credit}" id="shock-credit"></label>
       </div><div class="shock-links"><button type="button" class="shock-default">${lang('重設','Reset')}</button>
       ${linkTo('sensitivity',lang('帶入這組變動，試算含息與匯率報酬','Apply these moves to carry and FX returns'))}</div>`);
    const a=$('#shock-rate',host),b=$('#shock-credit',host),d=$('#shock-duration',host),sd=$('#shock-sd',host);
    const badge=document.createElement('span');badge.className='assumption';
    badge.textContent=lang('自訂情境','Illustrative scenario');
    $('.comparison-top',host).before(badge);
    function paint(){
      rates=+a.value;credit=+b.value;
      const valid=[d,sd].every(t=>t.value!==''&&Number.isFinite(t.valueAsNumber)&&t.valueAsNumber>=0&&t.valueAsNumber<=30);
      const more=$('.comparison-more',host);
      more.hidden=!valid;
      if(!valid){
        art.replaceChildren();
        caption.innerHTML='<p role="alert">'+lang('久期須介於 0 至 30 年，請補齊兩欄。','Enter both durations from 0 to 30 years.')+'</p>';
        delete caption.dataset.result;return;
      }
      duration=+d.value;spreadDuration=+sd.value;
      more.href='#sensitivity?rates='+rates+'&credit='+credit+'&duration='+duration+'&sd='+spreadDuration;
      [a,b].forEach(el=>{
        const label=sign(+el.value)+' bp';el.setAttribute('aria-valuetext',label);$('b',el.parentElement).textContent=label;
      });
      const move=-duration*rates/100,spread=-spreadDuration*credit/100,
            result=Math.round((move+spread)*1e7)/1e7,breakeven=spreadDuration?-duration*rates/spreadDuration:null;
      const peak=Math.max(Math.abs(move),Math.abs(result),Math.abs(spread));
      const limit=[6,12,15,25,45,60,90,120].find(v=>peak<=v)||150,unit=163/limit;
      const x=v=>302+v*unit,c=v=>v<0?red:teal;
      const values=[move,spread,result],labels=lang(['利率','利差','價格損益'],['Rates','Spread','Price effect']);
      const start=[0,move,0],end=[move,result,result];
      const paintValue=v=>(v<0?'−':v>0?'+':'')+Math.abs(v).toFixed(2)+'%';
      let g='';
      for(let tick=limit===25?-20:-limit;tick<=limit;tick+=limit===25?10:limit/3){
        g+=line(x(tick),35,x(tick),270,tick===0?'#78968e':color.grid,tick?'stroke-dasharray="2 5"':'stroke-width="1.5"')+
           t(x(tick),23,sign(tick)+'%','tick');
      }
      values.forEach((v,i)=>{
        const low=Math.min(x(start[i]),x(end[i])),w=Math.abs(v)*unit,top=61+85*i;
        g+=t(0,top+21,labels[i],'axis','start')+t(595,top+22,paintValue(v),'prominent','end',c(v))+
           `<rect x="${low}" y="${top}" width="${Math.max(1,w)}" height="31" rx="2" fill="${c(v)}" fill-opacity="${i===2?1:.8}"/>`;
        if(i<2)g+=line(x(end[i]),top+31,x(end[i]),top+85,c(v),'stroke-dasharray="3 4"');
      });
      art.innerHTML=svg(600,283,g,esc(labels.map((v,i)=>v+' '+paintValue(values[i])).join(' · ')),'shock-plot');
      const dir=breakeven>0?lang('走闊','widening'):lang('收窄','tightening');
      const distance=Math.abs(breakeven).toFixed(1);
      const statement=breakeven===null?lang('利差久期為零，利差變動不影響此估計。','A zero spread duration gives no price response to spreads.'):
        !breakeven?lang('利率的價格影響為零，損益來自利差變動。','Rates have no price impact here. The spread move determines the result.'):
        lang(`利差${dir} ${distance} bp 時，兩項價格影響正好抵銷。`,`A spread ${dir} of ${distance} bp offsets the rate move.`);
      const carry=$('#sens-carry')?.valueAsNumber,loss=$('#sens-loss')?.valueAsNumber;
      const net=result+carry-loss;
      const cash=Number.isFinite(net)&&carry>=0&&carry<=30&&loss>=0&&loss<=25?
        `<div class="shock-net" data-usd="${net.toFixed(6)}">
           <span>${lang('一年美元報酬','One-year USD return')} <b>${paintValue(net)}</b></span>
           <small>${lang(`含持有收益 ${pct(carry)}，扣信用損失 ${pct(loss)}`,`Includes ${pct(carry)} carry, less ${pct(loss)} credit loss`)}</small>
         </div>`:'';
      caption.innerHTML=`<div class="compare-stat"><b style="color:${c(result)}">${paintValue(result)}</b><span>${lang('一階價格變動','Price change')}</span></div><p>${statement}</p>${cash}`;
      $('.comparison-caption',host).dataset.durations=lang(`利率久期 ${duration} 年，利差久期 ${spreadDuration} 年。`,`Rate duration ${duration} yr, spread duration ${spreadDuration} yr. `);
      caption.dataset.result=String(result);
    }
    let id;
    const request=()=>{
      // Store the choice before the next paint. A late English dictionary can
      // rebuild the controls during the frame that loads a shared scenario.
      rates=+a.value;credit=+b.value;
      if(d.value!==''&&+d.value>=0&&+d.value<=30)duration=+d.value;
      if(sd.value!==''&&+sd.value>=0&&+sd.value<=30)spreadDuration=+sd.value;
      if(!id)id=requestAnimationFrame(()=>{id=null;if(a.isConnected)paint();});
    };
    for(const item of [a,b,d,sd])item.addEventListener('input',request);
    host.requestShock=request;
    $('.shock-default',host).addEventListener('click',()=>{a.value=-50;b.value=75;d.value=7;sd.value=6;paint();});
    paint();
  }
  blank('fed-ten',$('#story-rates'),'before',conditioned);
  blank('regional',$('#credit .lead-exhibit'),'before',spread);
  blank('funding',$('#story-ai-cycle'),'after',funding);
  blank('shock',$('#scenarios .lead-exhibit'),'before',shock);
  for(const type of ['input','change','click']){
    $('#sensitivity')?.addEventListener(type,e=>{
      if(e.target.closest('#sens-carry,#sens-loss,select,.reset,.carried-shocks'))$('#compare-shock')?.requestShock?.();
    });
  }
  // Keep the chapter route on the headline. Readers who know the question can
  // go directly to its figure, including in reduced-motion and mobile layouts.
  const routes={
    macro:['story-policy-clock','對照 Fed 升降息時程','Compare policy paths'],
    rates:['compare-fed-ten','同一個 Fed 終點，十年券差多少？','Compare 10Y yields at the same Fed rate'],
    credit:['compare-regional','比較美歐 IG 與 HY 利差','Compare US and European IG and HY spreads'],
    ai:['compare-funding','從年度發債看到建設資金來源','Trace annual issuance and funding sources'],
    fiscal:['story-europe-supply','比較歐洲政府債供給','Compare European sovereign supply'],
    fx:['story-hedge','對照三種避險比率的報酬','Compare three hedge ratios'],
    scenarios:['compare-shock','試算利率與利差的抵銷幅度','Test a rate rally against wider spreads'],
    private:['story-available-cash','比較帳面收入和實收現金','Compare accrued income and cash receipts']
  };
  const shortcuts=$$('#highlights [data-chapter]').map(row=>{
    const [id,zh,en]=routes[row.dataset.chapter];
    const a=document.createElement('a');
    a.className='highlight-figure';
    a.href='#'+id;a.setAttribute('data-i18n-skip','');
    row.appendChild(a);
    return ()=>{a.textContent=lang(zh,en)};
  });
  hosts.push(...shortcuts);
  for(const host of hosts)host();
  document.addEventListener('outlook:language',()=>{
    const open=$$('.inside-compare:not(.paired-panel) .matched-source[open]').map(node=>[node.closest('.inside-compare'),$('div',node)?.scrollTop||0]);
    hosts.forEach(render=>render());
    open.forEach(([host,top])=>{
      const detail=$('.matched-source',host);
      if(detail){detail.open=true;const box=$('div',detail);if(box)box.scrollTop=top;}
    });
  });
})();


/* Read changes within one forecast before pooling across teams.
   All points use the original report's Q1 and Q4, in its original units. */
(()=>{
  'use strict';
  const {$,$$,el,lang,svg,text,line,numeric,sign,color,reduce}=outlookArt;
  const {esc}=readingArt, data=report.narrative.pairs;
  const median=values=>{
    const a=values.slice().sort((x,y)=>x-y);
    return (a[(a.length-1)>>1]+a[a.length>>1])/2;
  };
  const rate=x=>x.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:3})+'%';
  const px=x=>x.toFixed(2);
  const bp=(a,b)=>Math.round((a-b)*1000)/10;
  const c=(v)=>v>0?color.teal:v<0?'#a05b28':'#54677a';
  const who=row=>lang(row.institution,window.outlookI18n?.text(row.institution)||row.institution);
  const title=(x,y,s,k='tick',a='middle',fill=color.ink)=>text(x,y,esc(String(s)),k,a,fill);
  const panels=[];
  const tag=(value,label,choice)=>`<button type="button" data-choice="${value}" aria-pressed="${choice===value}">${label}</button>`;
  function points(key,fromSpot=false){
    return data[key].map(r=>{
      const start=key==='2s10s'?[0,2]:[2,3];
      const [a,b]=[fromSpot?start.map(i=>report.narrative.market.par[i]):r.q1,r.q4];
      if(key==='giltBund')return {r,x:bp(b[2]-b[3],a[2]-a[3]),y:bp(b[0]-b[1],a[0]-a[1]),end:bp(b[0],b[1])};
      if(key==='eurUsd')return {r,x:bp(b[0]-b[1],a[0]-a[1]),y:Math.round((b[2]-a[2])*10000),end:b[2]};
      const x=bp(b[0],a[0]),y=bp(b[1],a[1]);
      return {r,x,y,change:bp(b[1]-b[0],a[1]-a[0])};
    }).sort((a,b)=>(a.change??a.y)-(b.change??b.y)||a.x-b.x);
  }
  function describe(key,rows,fromSpot=false){
    const n=rows.length,europe=key==='giltBund',fx=key==='eurUsd';
    if(!europe&&!fx){
      const first=key==='2s10s',short=first?'2Y':'10Y',long=first?'10Y':'30Y';
      const up=rows.filter(r=>r.change>0),down=rows.filter(r=>r.change<0),both=up.filter(r=>r.x<0&&r.y<0).length;
      const delta=sign(median(rows.map(r=>r.change)));
      const market=report.narrative.market,mark=first?market.slope:market.longSlope;
      const last=median(rows.map(p=>bp(p.r.q4[1],p.r.q4[0])));
      const broad=report.consensus.find(d=>d.key===key);
      const gap=lang(`12/11 利差為 ${mark} bp，這 ${n} 組的第四季中位數是 ${last} bp。放寬到所有 ${broad.count} 組年底預測，中位數為 ${broad.median} bp。`,`The Dec 11 spread was ${mark} bp. This cohort ends Q4 at a median of ${last} bp, versus ${broad.median} bp across all ${broad.count} year-end forecasts.`);
      return {
        fields:[short,long],modes:[['2s10s','2s10s'],['10s30s','10s30s']],
        question:lang('曲線變陡，哪一端在動？','Which leg drives the curve?'),
        call:lang(`${n} 組中有 ${up.length} 組變陡`,`${up.length} of ${n} curves steepen`),
        metric:delta+' bp',label:lang(`${key} 斜率變化中位數`,`Median change in ${key}`),
        copy:fromSpot?gap:lang(`其中 ${both} 組兩端殖利率都下行，${short} 降幅更大。${first?'若這條路徑實現，短券到期再投資時，可鎖定的收益率會更低。':'即使十年券受惠，三十年券殖利率的降幅也可能較小。比較價格表現，還要乘上各券久期。'}`,
          `In ${both} steepeners, both yields fall and the ${short} falls further. ${first?'That would leave less yield available as short bonds mature and the cash rolls over.':'The thirty-year yield can fall less in a Treasury rally. Compare each bond’s duration before drawing conclusions about price returns.'}`),
        legend:lang('斜線上方為曲線變陡，下方為變平，落在線上代表斜率不變。','Above the diagonal the curve steepens, below it flattens. Points on the line show no change in slope.'),
        bands:[lang(`變陡 ${up.length}`,`Steeper ${up.length}`),lang(`變平 ${down.length}`,`Flatter ${down.length}`)],
        details:lang('每組分別計算長端減短端，再取利差變化的中位數。切換起點時保留相同團隊，明細列首季與第四季原表。','Subtract the shorter yield from the longer one, then take the median of the changes. Switching the starting point holds the panel fixed. Source rows show Q1 and Q4.')+
          ' '+gap+' <a target="_blank" rel="noopener noreferrer" href="'+esc(market.source)+'">US Treasury ↗</a>',
        unit:'bp'
      };
    }
    const count=rows.filter(a=>europe?a.y<0:a.y>0).length;
    const narrow=rows.filter(a=>a.x<0).length,flat=rows.filter(a=>!a.x).length;
    const mid=median(rows.map(a=>a.y));
    const value=sign(mid)+(europe?' bp':' pips');
    const normal=lang('變化','Change'),level=lang('第四季','Q4 level');
    if(europe)return {
      fields:['Gilt','Bund','BoE','ECB'],modes:[['move',normal],['level',level]],
      question:lang('英德長債利差跟著政策走嗎？','Do gilt–Bund spreads track policy?'),
      call:lang(`${count} 組看窄，只有 ${narrow} 組也看政策利差收斂`,`${count} see tighter spreads, just ${narrow} a narrower policy gap`),
      metric:value,label:lang('英德十年券利差變化中位數','Median change in the 10Y spread'),
      copy:lang('英債走強和德債走弱，兩者都能縮小利差。如果英債殖利率持平、德債上升 20 bp，看對兩國相對表現，單買英債卻賺不到價差。','The spread can narrow as gilt yields fall or as Bund yields rise. If gilt yields are flat while Bund yields rise 20 bp, gilts outperform without a price gain.'),
      legend:lang('左列按英國減歐元區的政策利差變化分組，各點為英債減德債的利差預測。','Rows group forecasts by the change in BoE less ECB rates. Each dot shows one gilt–Bund spread forecast.'),
      groups:lang('英歐政策差','BoE − ECB'),unit:'bp',variable:lang('英德 10Y','10Y gilt − Bund'),
      details:lang('英國銀行利率減 ECB 存款利率。兩國公債均採十年期。','Bank Rate less the ECB deposit rate. Both government yields are ten-year forecasts.')
    };
    return {
      fields:['Fed','ECB','EUR/USD'],modes:[['move',normal],['level',level]],
      question:lang('歐元走強，需要美歐利差收窄嗎？','Must the US rate premium fall for the euro to rise?'),
      call:lang(`${count} 組看歐元升值，${narrow?'政策利差走勢分歧':'無一組看美歐政策利差縮小'}`,
        `${count} see a stronger euro, ${narrow?'policy paths differ':'none a smaller US policy premium'}`),
      metric:value,label:lang('EUR/USD 變化中位數','Median change in EUR/USD'),
      copy:lang(`${n} 組中有 ${flat} 組預期政策利差不變，歐元卻有升有貶。判斷美元資產換回歐元的報酬，要把匯率損益與利息收入分開試算。`,
        `${flat} of ${n} forecasts keep the policy gap unchanged, yet the euro moves in both directions. For a euro investor in dollar bonds, stress the currency move separately from interest income.`),
      legend:lang('左列按美國減歐元區的政策利差變化分組，EUR/USD 上升代表歐元走強。','Rows group forecasts by the change in Fed less ECB rates. Higher EUR/USD means a stronger euro.'),
      groups:lang('美歐政策差','Fed − ECB'),unit:'pips',variable:'EUR/USD',
      details:lang('Fed 目標區間上限減 ECB 存款利率，並非遠期換匯成本。1 pip 為 0.0001 美元。','Fed upper bound less ECB deposit rate. This gap does not measure forward hedging costs. One pip is USD 0.0001.')
    };
  }
  function reference(point,key,desc){
    const {r}=point,src=report.sources[r.source];
    const name=esc(who(r)),url=src?.url;
    const link=/^https?:\/\//.test(url||'')?`<a href="${esc(url)}" target="_blank" rel="noopener noreferrer" aria-label="${name} · ${lang('開啟原始資料','Open source')}">${name} ↗</a>`:name;
    const aux=report.sources[r.secondSource]?.url;
    const second=/^https?:\/\//.test(aux||'')?` <a href="${esc(aux)}" target="_blank" rel="noopener noreferrer" aria-label="${name} FX">FX ↗</a>`:'';
    const notes=[r.published||lang('日期待確認','Date unavailable'),r.scope==='quarter-average'?lang('季均','Quarterly average'):'',r.rangeMidpoint?lang('區間中點','Midpoints'):''].filter(Boolean).join(' · ');
    const fields=desc.fields.map((field,i)=>{
      const v=field==='EUR/USD'?px:rate;
      return `<span class="pair-leg"><b>${field}</b><span>${v(r.q1[i])} → ${v(r.q4[i])}</span></span>`;
    }).join('');
    return `<div class="pair-ref"><div>${link}${second}<small>${esc(notes)}</small></div>${fields}</div>`;
  }
  function chart(key,rows,desc,w,mode){
    // A diagonal and two different axes only for changes measured in the same unit.
    const W=Math.max(270,Math.round(w)),thin=W<405;
    const H=Math.round(Math.min(333,226+W*.16));
    const L=thin?34:42,R=W-15,T=34,B=H-48;
    let g='',marks=[];
    if(key==='2s10s'||key==='10s30s'){
      const tickStep=key==='2s10s'?25:20;
      const floor=v=>Math.floor(v/tickStep)*tickStep,ceil=v=>Math.ceil(v/tickStep)*tickStep;
      const bottomX=floor(Math.min(0,...rows.map(p=>p.x))),bottomY=floor(Math.min(0,...rows.map(p=>p.y)));
      const top=ceil(Math.max(...rows.flatMap(p=>[p.x,p.y]),1));
      const padding=tickStep*.28,minX=bottomX-padding,minY=bottomY-padding,max=top+padding*.25;
      const x=v=>L+(R-L)*(v-minX)/(max-minX),y=v=>B-(B-T)*(v-minY)/(max-minY);
      const edge=Math.max(minX,minY),junction=`${x(edge)} ${y(edge)}`;
      g+=`<path d="M${L} ${T}H${R}L${junction}H${L}Z" fill="#deece6" fill-opacity=".76"/><path d="M${junction}V${B}H${R}V${T}Z" fill="#f5e9d6" fill-opacity=".6"/>`;
      for(let v=Math.min(bottomX,bottomY);v<=top;v+=tickStep){
        const k=v?'stroke-dasharray="2 4"':'stroke-width="1.2"';
        if(v>=bottomX){
          g+=line(x(v),T,x(v),B,v?'#bccdc7':'#829799',k);
          if(!thin||v%(tickStep*2)===0||v===top||v===bottomX)g+=title(x(v),B+19,sign(v),'tick',v===top?'end':'middle');
        }
        if(v>=bottomY)g+=line(L,y(v),R,y(v),v?'#bccdc7':'#829799',k)+title(L-5,y(v)+4,sign(v),'tick','end');
      }
      g+=line(x(edge),y(edge),R,T,'#657b78','stroke-width="1.4"')+
         title(L,17,'Δ '+desc.fields[1]+'  ·  bp','axis','start')+
         title(R,H-3,'Δ '+desc.fields[0]+'  ·  bp','axis','end')+
         title(L+8,T+23,desc.bands[0],'label','start',color.teal)+
         title(R-9,B-11,desc.bands[1],'label','end','#8c5220');
      marks=rows.map(p=>[x(p.x),y(p.y),c(p.change)]);
    }else{
      const fx=key==='eurUsd',level=mode==='level',left=thin?97:126,right=R-5;
      const v=p=>level?p.end:p.y,scale=level?(fx?.05:10):(fx?200:10);
      const vs=rows.map(v);
      const a=Math.floor(((level?Math.min(...vs):Math.min(0,...vs))+.00001*scale)/scale)*scale;
      const b=Math.ceil(((level?Math.max(...vs):Math.max(0,...vs))-.00001*scale)/scale)*scale;
      const x=n=>left+8+(right-left-13)*(n-a)/(b-a||1);
      const y=p=>T+(B-T)*(.5+Math.sign(p.x)/3),dy=(B-T)/3;
      const metric=level?desc.variable+(fx?'':' · bp'):'Δ '+desc.variable+' · '+desc.unit;
      g+=title(1,17,desc.groups,'axis','start')+title(right+8,17,metric,'axis','end');
      const steps=Math.round((b-a)/scale),stride=Math.max(1,Math.ceil(steps/(thin?4:7)));
      for(let i=0;i<=3;i++)g+=line(0,T+i*dy,R,T+i*dy);
      for(let i=0;i<=steps;i++){
        const val=+(a+i*scale).toFixed(4);
        if(Math.abs(Math.round(val/scale))%stride&&val!==0)continue;
        g+=line(x(val),T,x(val),B,val===0?'#7d9691':'#cfd7cd',val?'stroke-dasharray="3 4"':'stroke-width="1.4"');
        if(i<steps&&Math.abs(val)<stride*scale&&val!==0&&!level)continue;
        g+=title(x(val),B+21,level?(fx?px(val):val):sign(val),'tick',i===steps&&level&&fx?'end':'middle');
      }
      [lang('收窄','Narrows'),lang('不變','Flat'),lang('擴大','Widens')].forEach((label,i)=>{
        const group=rows.filter(p=>Math.sign(p.x)===i-1),yy=T+(i+.5)*dy;
        g+=title(1,yy+5,label,'label','start',color.ink)+title(left-23,yy+5,group.length,'tick','end');
        if(!group.length)g+=title((right+left)/2,yy+4,'—','tick');
      });
      const taken=[];
      marks=rows.map(p=>{
        const xx=x(v(p)),yy=y(p);
        const shift=[0,-17,17].find(d=>!taken.some(([i,j])=>Math.hypot(xx-i,yy+d-j)<16))??0;
        taken.push([xx,yy+shift]);return [xx,yy+shift,level?color.teal:c(p.y*(fx?1:-1))];
      });
    }
    marks.forEach(([x,y,fill],i)=>{
      const p=rows[i];
      g+=`<circle class="pair-target" data-index="${i}" cx="${x}" cy="${y}" r="${thin?6.25:7.4}" fill="${fill}" stroke="var(--paper)" stroke-width="1.8"/>`;
    });
    marks.forEach(([x,y],i)=>{
      const ids=marks.flatMap(([a,b],ix)=>Math.hypot(x-a,y-b)<.05?[ix]:[]);
      if(ids.length>1&&ids[0]===i)g+=title(x,y-12,lang(ids.length+' 組','×'+ids.length),'tick');
    });
    return {drawing:svg(W,H,g,esc(desc.question+' · '+desc.call),'pair-art'),marks};
  }

  function rowText(key,p,desc,mode){
    const name=esc(who(p.r));
    const a=desc.fields[0],b=desc.fields[1];
    const steps=(s,n)=>`<span>${s} <b>${n}</b></span>`;
    let detail=key==='giltBund'||key==='eurUsd'
      ?steps('Δ '+desc.groups,sign(p.x)+' bp')+(mode==='level'?steps('Q4 '+desc.variable,key==='giltBund'?p.end+' bp':px(p.end)):'')+steps(mode==='level'?'Δ':'Δ '+desc.variable,sign(p.y)+' '+desc.unit)
      :steps(a,sign(p.x)+' bp')+steps(b,sign(p.y)+' bp')+steps(key,sign(p.change)+' bp');
    return `<strong>${name}</strong>${detail}`;
  }
  function mount(id,anchor,key){
    const target=$(anchor);
    if(!target||!data[key]?.length)return;
    const root=el('section','inside-compare paired-panel compare-'+id);
    root.id='compare-'+id;
    root.setAttribute('aria-labelledby','caption-'+id);
    target.before(root);
    const curve=id==='curve';
    let mode=curve?key:'move',pick=null,painted=0,pointsXY,rows,desc;
    let lastWidth=0,fromSpot=false;
    const draw=width=>{
      lastWidth=width;
      const plot=$('.pair-plot',root);
      if(!width||width===painted)return;
      painted=width;
      const result=chart(key,rows,desc,width,mode);
      pointsXY=result.marks;
      plot.innerHTML=result.drawing;
      select(pick);
    };
    const select=i=>{
      pick=i;
      const hit=rows[pick];
      const label=$('.pair-live',root);
      if(!label)return;
      $$('.pair-target',root).forEach(node=>node.classList.toggle('selected',+node.dataset.index===pick));
      label.innerHTML=hit?rowText(key,hit,desc,mode):`<span>${lang('選取圖上的點，查看同一組預測的變化。','Select a dot to inspect the paired changes.')}</span>`;
      label.classList.toggle('at-rest',!hit);
      $('.pair-controls',root).classList.toggle('chosen',!!hit);
      $$('.pair-ref',root).forEach((r,j)=>r.classList.toggle('marked',j===pick));
      const reset=$('.pair-clear',root);
      reset.hidden=!hit;
    };
    const render=()=>{
      const opened=$('details',root)?.open,at=$('.pair-list',root)?.scrollTop||0;
      painted=0;rows=points(key,fromSpot);desc=describe(key,rows,fromSpot);
      const details=rows.map(p=>reference(p,key,desc)).join('');
      root.innerHTML=`<div class="comparison-plot">
        <div class="comparison-top"><h3 id="caption-${id}">${desc.question}</h3>
          <div class="comparison-tabs" data-print-mode="${desc.modes.find(([id])=>id===mode)[1]}" role="group" aria-label="${lang('比較方式','View')}">${desc.modes.map(([id,label])=>tag(id,label,mode)).join('')}</div>
        </div>
        <div class="pair-period">${fromSpot?lang('12/11 現券 → 2027 Q4','Dec 11 spot → Q4 2027'):'2027 Q1 → Q4'} <span>${lang(`同源配對 · ${rows.length} 組`,`${rows.length} matched forecasts`)}</span>${curve?`<button type="button" class="shift-origin" aria-pressed="${fromSpot}">${fromSpot?lang('改從首季算起','Start at Q1'):lang('改從 12/11 算起','Start at Dec 11')}</button>`:''}</div>
        <div class="compare-canvas"><div class="pair-plot"></div></div>
        <div class="pair-controls">
          <button type="button" data-jump="-1" aria-label="${lang('上一組','Previous forecast')}">‹</button>
          <div class="pair-live" role="status" aria-live="polite"></div>
          <button type="button" class="pair-clear" hidden aria-label="${lang('清除選取','Clear selection')}">×</button>
          <button type="button" data-jump="1" aria-label="${lang('下一組','Next forecast')}">›</button>
        </div>
        <div class="comparison-caption">${desc.legend}</div>
      </div>
      <div class="comparison-reader"><h4>${desc.call}</h4><div class="comparison-result" aria-live="polite">
        <div class="compare-stat"><b>${desc.metric}</b><span>${desc.label}</span></div><p>${desc.copy}</p>
        </div>
        <details class="matched-source" ${opened?'open':''}><summary>${lang(`核對 ${rows.length} 組首季與第四季原數字`,`Check all ${rows.length} pairs and sources`)}</summary>
        <div class="pair-list" tabindex="0"><p>${desc.details}</p>${details}</div></details>
      </div>`;
      if(opened&&at)$('.pair-list',root).scrollTop=at;
      // Measure in the shared ResizeObserver pass. No layout read after a
      // new block of article markup is inserted.
      if(lastWidth)draw(lastWidth);else select(pick);
      const plot=$('.pair-plot',root);
      observer.disconnect();observer.observe(plot);
      const targetAt=(ev,cycle=false)=>{
        if(!pointsXY)return null;
        const box=plot.querySelector('svg')?.getBoundingClientRect();
        if(!box)return null;
        let near=null,dist=ev.pointerType==='mouse'?18:27;
        pointsXY.forEach(([x,y],j)=>{
          const d=Math.hypot(ev.clientX-box.left-x,ev.clientY-box.top-y);
          if(d<dist){dist=d;near=j;}
        });
        if(cycle&&near!==null){
          const [x,y]=pointsXY[near];
          const same=pointsXY.flatMap(([a,b],i)=>Math.hypot(x-a,y-b)<.05?[i]:[]);
          if(same.length>1&&same.includes(pick))return same[(same.indexOf(pick)+1)%same.length];
        }
        return near;
      };
      plot.addEventListener('pointermove',e=>{
        if(e.pointerType!=='mouse')return;
        const n=targetAt(e);
        if(n!==null&&n!==pick)select(n);
      });
      plot.addEventListener('click',e=>select(targetAt(e,true)));
      $('.shift-origin',root)?.addEventListener('click',()=>{
        fromSpot=!fromSpot;pick=null;render();$('.shift-origin',root).focus({preventScroll:true});
      });
      const tabs=$$('[data-choice]',root);
      for(const [i,btn] of tabs.entries()){
        btn.addEventListener('click',()=>{
          if(mode!==btn.dataset.choice){
            mode=btn.dataset.choice;
            if(curve){key=mode;pick=null;}
            render();
            $$('[data-choice]',root)[i].focus({preventScroll:true});
          }
        });
        btn.addEventListener('keydown',ev=>{
          if(['ArrowLeft','ArrowRight','Home','End'].includes(ev.key)){
            ev.preventDefault();tabs[ev.key==='Home'?0:ev.key==='End'?tabs.length-1:1-i].click();
          }
        });
      }
      const jump=d=>select(pick===null?(d===1?0:rows.length-1):(pick+d+rows.length)%rows.length);
      $$('[data-jump]',root).forEach(btn=>btn.addEventListener('click',()=>jump(+btn.dataset.jump)));
      $('.pair-clear',root).addEventListener('click',()=>{select(null);$('[data-jump="1"]',root).focus({preventScroll:true});});
      $('.pair-controls',root).onkeydown=e=>{
        if(e.key==='Escape')$('.pair-clear',root).click();
        if(e.key==='ArrowLeft'||e.key==='ArrowRight'){e.preventDefault();jump(e.key==='ArrowLeft'?-1:1);}
      };
      $('details',root).addEventListener('toggle',e=>{
        if(!e.target.open||pick===null)return;
        const list=$('.pair-list',root),ref=$('.pair-ref.marked',list);
        if(ref)list.scrollTop+=ref.getBoundingClientRect().top-list.getBoundingClientRect().top-8;
      });
    };
    // Only a width change needs a redraw. An SVG changes the reported height
    // of its container and all following chapters. Write on the next frame,
    // outside the observer's layout pass (notably WebKit's first delivery).
    let pendingFrame=0;
    const observer=outlookCompat.observeSize(entries=>{
      for(const entry of entries){
        if(!entry.target.isConnected)continue;
        if(pendingFrame)cancelAnimationFrame(pendingFrame);
        pendingFrame=0;
        const width=Math.round(entry.contentRect.width);
        if(!width||width===painted)continue;
        pendingFrame=requestAnimationFrame(()=>{
          pendingFrame=0;
          if(entry.target.isConnected)draw(width);
        });
      }
    });
    render();panels.push(render);
  }
  mount('curve','#theme-duration','2s10s');
  mount('europe','#story-runoff','giltBund');
  mount('dollar','#theme-usd-fx','eurUsd');
  document.addEventListener('outlook:language',()=>panels.forEach(render=>render()));
})();


/* Stable bookmarks for the edited report. The address changes only on an
   explicit jump, never in response to a scroll event or a pointer hover. */
(()=>{
  'use strict';
  const {$,$$,lang,small,reduce}=outlookArt;
  const doc=document.documentElement;
  const choices={'fed-ten':'fed',regional:'grade',funding:'basis',curve:'curve',europe:'mode',dollar:'mode'};
  const urlFor=id=>{const u=new URL(location.href);u.hash=id;return u;};
  const compareId=host=>host.id.slice(8);
  const thumb=(host,name)=>$('input#shock-'+name,host);
  const rangeNumber=(raw,max)=>{
    if(raw==null||!/^\d+(?:\.\d{1,5})?$/.test(raw))return null;
    const v=Number(raw);return v<=max?v:null;
  };
  const current=host=>{
    const q=new URLSearchParams(),id=compareId(host);
    const attr=choices[id],selected=$('[data-choice][aria-pressed="true"]',host);
    if(attr&&selected)q.set(attr,selected.dataset.choice);
    if(id==='curve'&&$('.shift-origin',host)?.getAttribute('aria-pressed')==='true')q.set('base','spot');
    if(id==='shock'){
      q.set('rates',thumb(host,'rate').value);q.set('credit',thumb(host,'credit').value);
      for(const [k,initial] of [['duration',7],['sd',6],['carry',5.2],['loss',.15]]){
        const val=(thumb(host,k)||$('#sens-'+k))?.valueAsNumber;
        if(Number.isFinite(val)&&val!==initial)q.set(k,String(val));
      }
    }
    return host.id+(q.size?'?'+q:'');
  };
  const apply=(host,q)=>{
    const id=compareId(host);
    if(id==='shock'){
      if(q.has('rates')||q.has('credit')){
        for(const [k,initial,max] of [['duration',7,30],['sd',6,30],['carry',5.2,30],['loss',.15,25]]){
          const field=thumb(host,k)||$('#sens-'+k),next=rangeNumber(q.get(k),max)??initial;
          if(field&&+field.value!==next){
            field.value=next;field.dispatchEvent(new Event('input',{bubbles:true}));
          }
        }
      }
      for(const [param,key] of [['rates','rate'],['credit','credit']]){
        const raw=q.get(param);
        if(!raw||!/^[-+]?\d{1,3}$/.test(raw))continue;
        const n=Number(raw),input=thumb(host,key);
        if(n<+input.min||n>+input.max||(n-input.min)%input.step!==0)continue;
        if(+input.value!==n){input.value=n;input.dispatchEvent(new Event('input',{bubbles:true}));}
      }
    }
    if(id==='curve'&&(q.has('curve')||q.has('base'))){
      const button=$('.shift-origin',host);
      if(button&&(button.getAttribute('aria-pressed')==='true')!==(q.get('base')==='spot'))button.click();
    }
    const choice=q.get(choices[id]);
    if(!choice)return;
    const button=$$('[data-choice]',host).find(b=>b.dataset.choice===choice);
    if(button&&button.getAttribute('aria-pressed')!=='true')button.click();
  };
  function restoreHash(key){
    if(!key)return;
    try{
      const next=urlFor(key);
      if(next.href!==location.href)history.replaceState(history.state,'',next);
    }catch(_){}
  }
  const position=el=>{
    if(!el?.isConnected||!el.getClientRects().length)return;
    const r=el.getBoundingClientRect(),story=el.closest('[data-story]');
    const top=innerWidth<=900?58:85;
    let y=r.top-top;
    if(story&&!story.classList.contains('story-static')){
      const h=$('.sticky-frame',story)?.offsetHeight||0;
      const line=small.matches?Math.min(innerHeight*.84,49+h+(innerHeight-49-h)*.38):
        innerHeight*(story.dataset.story==='brief'?.454:.50);
      const upper=small.matches?49+h+8:top+10;
      const offset=Math.max(0,Math.min(line-upper,r.height*(small.matches?.74:.43)));
      y=r.top-line+offset;
    }
    if(Math.abs(y)>1){
      document.dispatchEvent(new Event('outlook:reading-jump'));
      window.scrollBy({top:y,behavior:'instant'});
    }
  };
  let transition=0;
  const cancel=()=>{transition++;};
  // A keyboard command, scroll gesture or click always wins over a delayed
  // layout pass (fonts, the English dictionary, a newly visible figure).
  for(const event of ['wheel','touchstart','pointerdown','keydown','pagehide'])addEventListener(event,cancel,{passive:true,capture:true});
  const settle=(fn,pass=++transition)=>{
    const when=()=>{if(pass===transition)fn();};
    const place=()=>{
      if(pass!==transition)return;
      requestAnimationFrame(()=>{when();requestAnimationFrame(when);});
      // WebKit can install the history scroll position after popstate.
      Promise.resolve(document.fonts?.ready).then(()=>{if(pass===transition)requestAnimationFrame(when);});
      setTimeout(when,175);
    };
    if(doc.hasAttribute('data-i18n-loading')){
      const done=new MutationObserver(()=>{
        if(!doc.hasAttribute('data-i18n-loading')){done.disconnect();place();}
      });
      done.observe(doc,{attributes:true,attributeFilter:['data-i18n-loading']});
    }else place();
  };
  window.outlookReadTarget=fragment=>{
    const [key,params='']=String(fragment||'').replace(/^#/,'').split('?');
    if(key==='sensitivity'&&params){
      const q=new URLSearchParams(params),rates=q.get('rates'),credit=q.get('credit');
      if(![rates,credit].every(x=>x!==null&&/^-?\d{1,3}$/.test(x)&&Number(x)%5===0))return;
      if(+rates< -150||+rates>150||+credit< -75||+credit>225)return;
      const root=$('#sensitivity');
      if(root&&typeof root.loadMoves==='function')root.loadMoves(+rates,+credit,rangeNumber(q.get('duration'),30)??7,rangeNumber(q.get('sd'),30)??6);
      return;
    }
    if(!/^(?:read-|compare-|highlight-)/.test(key))return;
    const node=document.getElementById(key);if(!node)return;
    const q=new URLSearchParams(params);
    if(node.matches('.inside-compare'))apply(node,q);
    settle(()=>position(node));
  };
  window.outlookReturnToReading=key=>{
    if(!document.getElementById(key))return;
    restoreHash(key);window.outlookReadTarget(location.hash);
  };
  addEventListener('popstate',()=>{
    if(location.hash.startsWith('#read-')||location.hash.startsWith('#highlight-'))$('.ux-chip-x')?.click();
    window.outlookReadTarget(location.hash);
  });
  document.addEventListener('click',event=>{
    if(event.button||event.metaKey||event.ctrlKey||event.altKey||event.shiftKey)return;
    const a=event.target.closest('a[href^="#"], a[data-compare-metric]');if(!a)return;
    // Capture exactly the paragraph the evidence belongs to, not the start
    // of the chapter recorded by a possibly much earlier navigation event.
    const prior=a.closest('.passage-notes')?.dataset.readingBack;
    if(prior){restoreHash(prior);return;}
    const comp=a.closest('.inside-compare');
    if(comp){restoreHash(current(comp));return;}
    const highlight=a.closest('.highlight');
    if(highlight?.id)restoreHash(highlight.id);
  },true);
  const pathIcon='<svg aria-hidden="true" width="15" height="15" viewBox="0 0 20 20" stroke="currentColor" fill="none" stroke-width="1.65" stroke-linecap="round"><path d="M7 13l6-6m-7 2L4 11a3.5 3.5 0 005 5l2-2m3-3 2-2a3.5 3.5 0 00-5-5L9 6"/></svg>';
  async function copy(btn,fragment){
    const url=urlFor(fragment);
    // Don't put unrelated source filters, ranking pairs or private paths
    // into a shared comparison. The matching deployed issue owns the link.
    const published='https://ken851109-spec.github.io/2027outlook/';
    const to=new URL(location.protocol==='file:'?published:url.origin+url.pathname);
    to.hash=url.hash;to.searchParams.set('lang',lang('zh','en'));
    if(!doc.classList.contains('read-main'))to.searchParams.set('read','full');
    let ok=false;
    try{await navigator.clipboard.writeText(to.href);ok=true;}catch(_){
      const field=document.createElement('textarea');field.className='screen-reader';field.value=to.href;
      const open=$('dialog[open]');(open||document.body).append(field);field.select();
      try{ok=document.execCommand('copy');}catch(_){}
      field.remove();btn.focus({preventScroll:true});
    }
    if(!ok){
      const box=$('#copy-dialog'),field=$('input',box);field.value=to.href;
      outlookCompat.openDialog(box);field.select();return;
    }
    const status=$('#copy-status');status.setAttribute('data-i18n-skip','');
    status.textContent=lang('已複製連結','Link copied');
    btn.dataset.copied='true';
    setTimeout(()=>{delete btn.dataset.copied;},1700);
  }
  function makeShare(parent,fragment,isPassage=false){
    const button=document.createElement('button');
    button.type='button';button.className='share-reading';
    button.setAttribute('data-i18n-skip','');button.innerHTML=pathIcon;
    button.addEventListener('click',()=>copy(button,fragment()));
    parent.append(button);
    button.title=isPassage?lang('複製本段連結','Copy passage link'):lang('複製這組比較與設定的連結','Copy link with current comparison settings');
    button.setAttribute('aria-label',button.title);
  }
  function mountShare(host){
    const target=$('.comparison-top h3',host);
    if(target&&!$('.share-reading',target))makeShare(target,()=>current(host));
  }
  for(const host of $$('.inside-compare')){
    mountShare(host);
    // Mode and language changes replace only this comparison, not the article.
    const watch=new MutationObserver(()=>mountShare(host));
    watch.observe(host,{childList:true});
  }
  const modal=$('.passage-notes');
  const heading=$('.passage-top',modal);
  const space=document.createElement('div');space.className='link-slot';space.setAttribute('data-i18n-skip','');
  $('.passage-close',heading).before(space);
  const label=()=>{
    space.replaceChildren();
    makeShare(space,()=>modal.dataset.readingBack,true);
  };
  label();
  let saved;
  function bookmark(){
    // Record only on a language or chart layout change, never in a frame loop.
    if(scrollY<8)return null;
    const probeY=Math.min(innerHeight*.54,Math.max(innerHeight*.38,204));
    for(const x of [.48,.27,.70]){
      const element=document.elementFromPoint(innerWidth*x,probeY);
      const anchor=element?.closest('.inside-compare,.lead-exhibit,.scroll-essay,.highlights,.highlight,.essay-step,.story-head,.buy-lens,.view-split,.segue,#g-metric,.workbench,.topic');
      if(!anchor)continue;
      const root=anchor.closest('[data-story]');
      const item=root&&(root.classList.contains('story-static')?element.closest('.essay-step,.highlight'):$('.is-reading',root));
      if(item?.id)return {element:item,story:true};
      const box=anchor.getBoundingClientRect();
      if(anchor.matches('.inside-compare')){
        const scroller=$('details[open] > div',anchor);
        if(scroller){
          const clip=scroller.getBoundingClientRect();
          return {element:anchor,top:box.top,active:clip.top,inner:scroller.scrollTop};
        }
      }
      return {element:anchor,top:box.top};
    }
    return null;
  }
  const savePlace=()=>{saved=bookmark();};
  function restorePlace(){
    const state=saved;saved=null;
    if(!state)return;
    settle(()=>{
      if(state.story){position(state.element);return;}
      if(!state.element.isConnected)return;
      const body=$('details[open] > div',state.element);
      if(state.active!==undefined&&body){
        body.scrollTop=state.inner;
        const y=body.getBoundingClientRect().top-state.active;
        if(Math.abs(y)>1)scrollBy({top:y,behavior:'instant'});
      }else{
        const y=state.element.getBoundingClientRect().top-state.top;
        if(Math.abs(y)>1)scrollBy({top:y,behavior:'instant'});
      }
    });
  }
  document.addEventListener('outlook:before-language',savePlace);
  document.addEventListener('outlook:language',()=>{label();restorePlace();});
  document.addEventListener('outlook:before-figures',savePlace);
  document.addEventListener('outlook:figures',restorePlace);
  // Details remain secondary. If the chapter is long, put the first actual
  // source in reach without covering the question with the sticky header.
  document.addEventListener('toggle',event=>{
    const node=event.target;
    if(!(node instanceof HTMLDetailsElement)||!node.open||!node.classList.contains('matched-source'))return;
    const slot=$(':scope>div',node);if(!slot)return;
    slot.tabIndex=0;
    slot.setAttribute('aria-label',$('summary',node).textContent);
    if(!node.matches(':focus-within'))return;
    const rect=slot.getBoundingClientRect();
    if(rect.top>innerHeight-118)scrollBy({top:Math.min(rect.bottom-innerHeight+24,rect.top-116),behavior:'instant'});
  },true);
  if(/^#(read-|highlight-|compare-|sensitivity\?)/.test(location.hash))window.outlookReadTarget(location.hash);
})();


document.dispatchEvent(new Event("outlook:controls"));