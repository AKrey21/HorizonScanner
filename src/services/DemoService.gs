/*********************************
 * DemoService.gs — Demo mode fixture data & loader
 *
 * Activated via Script Property DEMO_MODE=true.
 * Provides pre-baked articles so the Fresh Search flow
 * completes in ~10-15 seconds for live demos.
 *********************************/

/**
 * Returns whether demo mode is active.
 * Called by frontend on bootstrap to decide which flow to use.
 */
function ui_isDemoMode_v1() {
  return { ok: true, demo: isDemoMode_() };
}

/**
 * Populates Raw Articles sheet with pre-scored demo fixtures.
 * Called by the frontend demo flow instead of the real ingest + LLM scoring pipeline.
 */
function ui_loadDemoFixtures_v1() {
  try {
    var sh = repo_getOrCreateSheet_(repo_getRawSheetName_());

    // Clear existing data (keep header)
    var lastRow = sh.getLastRow();
    if (lastRow >= 2) {
      sh.getRange(2, 1, lastRow - 1, sh.getMaxColumns()).clearContent();
    }
    repo_ensureRawArticlesHeader_(sh);

    // Ensure LLM columns exist
    var headerValues = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var llmCols = raw_ensureLlmColumns_(sh, headerValues);

    // Build rows: base 8 cols + LLM columns
    var totalCols = sh.getLastColumn();
    var fixtures = demo_getFixtures_();
    var rows = fixtures.map(function(f) {
      var row = new Array(totalCols).fill("");
      row[0] = f.title;
      row[1] = f.link;
      row[2] = f.date;
      row[3] = f.source;
      row[4] = f.theme;
      row[5] = f.poi;
      row[6] = f.keywords;
      // col 7 = Carry Over (leave empty)
      if (llmCols.scoreCol)   row[llmCols.scoreCol - 1]   = f.llmScore;
      if (llmCols.recCol)     row[llmCols.recCol - 1]     = f.llmRecommendation;
      if (llmCols.summaryCol) row[llmCols.summaryCol - 1] = f.llmSummary;
      if (llmCols.reasonsCol) row[llmCols.reasonsCol - 1] = f.llmReasons;
      return row;
    });

    if (rows.length) {
      sh.getRange(2, 1, rows.length, totalCols).setValues(rows);
    }

    var recommended = fixtures.filter(function(f) {
      return f.llmRecommendation === "publish" || f.llmRecommendation === "maybe";
    }).length;

    return {
      ok: true,
      fixtureCount: fixtures.length,
      recommended: recommended,
      message: "Demo fixtures loaded"
    };
  } catch (e) {
    Logger.log("ui_loadDemoFixtures_v1 error: " + e);
    return { ok: false, message: String(e) };
  }
}

/**
 * Returns demo fixture articles.
 * Dates are set relative to today so they always look fresh.
 */
function demo_getFixtures_() {
  var today = new Date();
  var d = function(daysAgo) {
    var dt = new Date(today);
    dt.setDate(dt.getDate() - daysAgo);
    return dt;
  };

  return [
    {
      title: "MOM announces revised Employment Pass salary criteria effective September 2026",
      link: "https://www.straitstimes.com/singapore/politics/mom-revised-ep-salary-criteria-sep-2026",
      date: d(1),
      source: "The Straits Times",
      theme: "Foreign Workforce Policy",
      poi: "Employment Pass Changes",
      keywords: "employment pass, salary criteria, MOM, foreign workforce",
      llmScore: 92,
      llmRecommendation: "publish",
      llmSummary: "Singapore's Ministry of Manpower has announced a significant revision to Employment Pass qualifying salary thresholds, raising the minimum to $5,600 for new applicants. The move is part of a broader strategy to ensure foreign professionals complement rather than displace the local workforce, with sector-specific benchmarks for financial services remaining higher.",
      llmReasons: "Direct policy change from MOM | Immediate impact on foreign talent hiring | Aligns with COMPASS framework evolution | High relevance to workforce planning"
    },
    {
      title: "Singapore tops Asia-Pacific talent competitiveness index for fifth consecutive year",
      link: "https://www.channelnewsasia.com/singapore/talent-competitiveness-index-asia-pacific-2026",
      date: d(1),
      source: "CNA",
      theme: "Talent Competitiveness",
      poi: "Global Rankings",
      keywords: "talent competitiveness, ranking, Asia-Pacific, skills",
      llmScore: 78,
      llmRecommendation: "publish",
      llmSummary: "Singapore has retained its top position in the 2026 INSEAD Global Talent Competitiveness Index for the Asia-Pacific region, scoring highly on regulatory environment and talent attraction. The report highlights Singapore's investment in AI upskilling and flexible work arrangements as key differentiators.",
      llmReasons: "Validates Singapore workforce strategy | Benchmarks against regional competitors | Highlights AI skills investment | Relevant to talent attraction policy"
    },
    {
      title: "Tripartite guidelines on flexible work arrangements see 73% employer adoption",
      link: "https://www.mom.gov.sg/newsroom/press-releases/2026/fwa-guidelines-adoption-update",
      date: d(2),
      source: "MOM",
      theme: "Workplace Flexibility",
      poi: "Flexible Work Arrangements",
      keywords: "flexible work, tripartite guidelines, remote work, hybrid",
      llmScore: 88,
      llmRecommendation: "publish",
      llmSummary: "A year after the Tripartite Guidelines on Flexible Work Arrangement Requests took effect, MOM reports that 73% of employers have formal FWA policies in place. The adoption rate exceeds initial projections, with SMEs showing the strongest year-on-year improvement following government support grants.",
      llmReasons: "Tracks key MOM policy implementation | Quantitative adoption data | SME-specific insight | Directly relevant to workplace policy monitoring"
    },
    {
      title: "AI-displaced workers to receive enhanced career conversion support under new SkillsFuture initiative",
      link: "https://www.straitstimes.com/singapore/jobs/ai-displaced-workers-skillsfuture-conversion-2026",
      date: d(2),
      source: "The Straits Times",
      theme: "Skills & Training",
      poi: "AI Workforce Impact",
      keywords: "AI displacement, SkillsFuture, career conversion, reskilling",
      llmScore: 85,
      llmRecommendation: "publish",
      llmSummary: "The government has unveiled a new SkillsFuture initiative specifically targeting workers displaced by AI adoption, offering up to 90% course fee subsidies and a monthly training allowance. The programme focuses on mid-career professionals in administrative, finance, and customer service roles identified as most vulnerable to automation.",
      llmReasons: "New government policy response to AI displacement | Directly addresses workforce transition | Specific sector targeting | Actionable for policy monitoring"
    },
    {
      title: "Workplace fatality rate drops to record low in 2025, but injuries rise in construction sector",
      link: "https://www.straitstimes.com/singapore/workplace-safety-2025-annual-report",
      date: d(3),
      source: "The Straits Times",
      theme: "Workplace Safety & Health",
      poi: "Safety Statistics",
      keywords: "workplace safety, fatality, injury, construction, WSH",
      llmScore: 76,
      llmRecommendation: "publish",
      llmSummary: "Singapore's workplace fatality rate fell to 0.8 per 100,000 workers in 2025, marking a record low. However, the Workplace Safety and Health Council flagged a concerning 12% rise in major injuries within the construction sector, prompting targeted enforcement measures.",
      llmReasons: "Annual WSH data release | Mixed safety trends warrant attention | Construction sector concern | Relevant to MOM enforcement priorities"
    },
    {
      title: "Platform workers bill passes second reading; CPF contributions for gig workers to begin January 2027",
      link: "https://www.channelnewsasia.com/singapore/platform-workers-bill-cpf-gig-economy-2026",
      date: d(3),
      source: "CNA",
      theme: "Gig Economy & Platform Work",
      poi: "Platform Worker Protections",
      keywords: "platform workers, CPF, gig economy, legislation",
      llmScore: 90,
      llmRecommendation: "publish",
      llmSummary: "Parliament has passed the Platform Workers Bill, mandating CPF contributions and work injury compensation for ride-hail and delivery platform workers starting January 2027. The phased implementation gives platform companies 12 months to adapt their systems, with an estimated 70,000 workers to benefit in the first year.",
      llmReasons: "Major legislative milestone | Direct impact on gig worker protections | Implementation timeline clarity | 70,000 affected workers"
    },
    {
      title: "Singapore and Malaysia sign mutual recognition agreement for professional qualifications",
      link: "https://www.businesstimes.com.sg/government-economy/singapore-malaysia-mra-professional-qualifications",
      date: d(3),
      source: "The Business Times",
      theme: "Regional Workforce Integration",
      poi: "Cross-Border Talent Mobility",
      keywords: "mutual recognition, professional qualifications, Malaysia, ASEAN",
      llmScore: 63,
      llmRecommendation: "maybe",
      llmSummary: "Singapore and Malaysia have signed a mutual recognition agreement covering engineering, architecture, and accounting qualifications. The MRA is expected to facilitate cross-border professional mobility and support both countries' efforts to address skills shortages in technical fields.",
      llmReasons: "Bilateral workforce agreement | Affects professional mobility | Addresses skills shortages | Regional integration signal"
    },
    {
      title: "Survey: 4 in 10 Singapore firms plan to reduce headcount due to AI automation in next 2 years",
      link: "https://www.straitstimes.com/business/firms-reduce-headcount-ai-automation-survey-2026",
      date: d(4),
      source: "The Straits Times",
      theme: "Skills & Training",
      poi: "AI Workforce Impact",
      keywords: "AI automation, headcount reduction, survey, workforce planning",
      llmScore: 82,
      llmRecommendation: "publish",
      llmSummary: "A survey by the Singapore Business Federation finds that 42% of firms plan to reduce headcount over the next two years as AI tools become integrated into operations. However, 67% of the same firms plan to hire for new AI-adjacent roles, suggesting a net restructuring rather than pure job loss.",
      llmReasons: "Quantitative survey data on AI impact | Nuanced hiring vs displacement picture | Relevant to workforce planning | From credible business federation"
    },
    {
      title: "MOM introduces mandatory mental health first aid training for large employers",
      link: "https://www.mom.gov.sg/newsroom/press-releases/2026/mental-health-first-aid-mandate",
      date: d(4),
      source: "MOM",
      theme: "Workplace Safety & Health",
      poi: "Mental Health at Work",
      keywords: "mental health, workplace wellness, MOM, employer mandate",
      llmScore: 80,
      llmRecommendation: "publish",
      llmSummary: "MOM has announced that companies with 200 or more employees must train certified mental health first aiders by mid-2027. The new requirement follows a tripartite review that found only 28% of large employers had structured mental health support programmes despite rising workplace stress claims.",
      llmReasons: "New MOM employer mandate | Mental health policy expansion | Specific size threshold (200+ employees) | Implementation deadline"
    },
    {
      title: "NTUC launches $50M fund to support worker training in green economy transitions",
      link: "https://www.channelnewsasia.com/singapore/ntuc-green-economy-training-fund-50m-2026",
      date: d(5),
      source: "CNA",
      theme: "Skills & Training",
      poi: "Green Economy Skills",
      keywords: "NTUC, green economy, training fund, sustainability, skills",
      llmScore: 68,
      llmRecommendation: "maybe",
      llmSummary: "NTUC has launched a $50 million fund to subsidise training for workers transitioning to green economy roles, targeting sectors including clean energy, sustainable finance, and carbon management. The fund will operate over five years and complement existing SkillsFuture programmes.",
      llmReasons: "Significant funding commitment | Green transition workforce angle | Complements SkillsFuture ecosystem | 5-year programme horizon"
    },
    {
      title: "Foreign domestic worker levy to be restructured with tiered system based on household income",
      link: "https://www.todayonline.com/singapore/fdw-levy-restructured-tiered-household-income-2026",
      date: d(5),
      source: "TODAY",
      theme: "Foreign Workforce Policy",
      poi: "Domestic Worker Policy",
      keywords: "foreign domestic worker, levy, household income, tiered",
      llmScore: 65,
      llmRecommendation: "maybe",
      llmSummary: "The government is restructuring the foreign domestic worker levy into an income-based tiered system, with lower-income households paying reduced levies. The change aims to make caregiving support more accessible for sandwich-generation families while maintaining controls on foreign worker numbers.",
      llmReasons: "FDW levy policy change | Equity-focused restructuring | Affects household caregiving economics | Moderate relevance to MOM workforce policy"
    },
    {
      title: "Report: Remote work reduces office space demand by 15% across Singapore CBD",
      link: "https://www.businesstimes.com.sg/property/remote-work-office-demand-singapore-cbd-2026",
      date: d(5),
      source: "The Business Times",
      theme: "Workplace Flexibility",
      poi: "Remote Work Trends",
      keywords: "remote work, office space, CBD, commercial property",
      llmScore: 55,
      llmRecommendation: "maybe",
      llmSummary: "A CBRE report shows CBD office space demand has fallen 15% compared to pre-pandemic levels as hybrid work becomes entrenched. The shift is driving increased demand for suburban co-working spaces and flexible lease arrangements.",
      llmReasons: "Quantifies hybrid work impact on commercial real estate | Trend relevant to FWA policy | Suburban co-working angle | Moderate policy relevance"
    },
    {
      title: "Tech layoffs in Southeast Asia slow significantly in Q1 2026 as sector stabilises",
      link: "https://www.techinasia.com/southeast-asia-tech-layoffs-q1-2026-slowdown",
      date: d(6),
      source: "Tech in Asia",
      theme: "Labour Market Trends",
      poi: "Tech Sector Employment",
      keywords: "tech layoffs, Southeast Asia, employment, recovery",
      llmScore: 52,
      llmRecommendation: "maybe",
      llmSummary: "Tech layoffs across Southeast Asia dropped 78% in Q1 2026 compared to the same period last year, with Singapore-based firms accounting for the largest recovery in hiring. AI-related roles and cybersecurity positions are driving the rebound.",
      llmReasons: "Regional tech employment recovery data | Singapore-specific hiring trends | AI and cybersecurity hiring signal | Moderate relevance"
    },
    {
      title: "New Zealand trials four-day work week for public servants; results draw regional interest",
      link: "https://www.theguardian.com/world/2026/new-zealand-four-day-work-week-trial-results",
      date: d(6),
      source: "The Guardian",
      theme: "Workplace Flexibility",
      poi: "International Work Models",
      keywords: "four-day work week, New Zealand, public sector, trial",
      llmScore: 45,
      llmRecommendation: "skip",
      llmSummary: "New Zealand's six-month trial of a four-day work week for public servants reported a 19% productivity increase and 34% drop in sick leave. While not directly applicable to Singapore, the results may influence regional discussions on work arrangement reform.",
      llmReasons: "International precedent only | Not directly Singapore-relevant | Informational value for comparative analysis | Low immediate policy impact"
    },
    {
      title: "US-China tech tensions reshape semiconductor talent flows across Asia",
      link: "https://www.ft.com/content/us-china-semiconductor-talent-asia-reshaping-2026",
      date: d(6),
      source: "Financial Times",
      theme: "Labour Market Trends",
      poi: "Global Talent Flows",
      keywords: "semiconductor, US-China, talent flows, Asia, geopolitics",
      llmScore: 42,
      llmRecommendation: "skip",
      llmSummary: "US-China tensions are reshaping semiconductor talent flows, with engineers increasingly relocating to Singapore, Japan, and South Korea. Singapore has seen a 25% rise in chip-related EP applications, though overall numbers remain modest.",
      llmReasons: "Geopolitical talent flow shift | Singapore-specific data point (25% rise) | Niche sector relevance | Background context rather than actionable policy"
    },

    // --- Additional maybe articles (16-18) ---
    {
      title: "Japan raises mandatory retirement age to 70, employers scramble to adapt",
      link: "https://asia.nikkei.com/economy/japan-retirement-age-70-employer-adaptation-2026",
      date: d(4),
      source: "Nikkei Asia",
      theme: "Ageing Workforce",
      poi: "Retirement & Re-employment",
      keywords: "retirement age, Japan, ageing workforce, elderly employment",
      llmScore: 62,
      llmRecommendation: "maybe",
      llmSummary: "Japan has legislated a mandatory retirement age increase to 70, requiring employers to offer continued employment options. Early implementation data shows 40% of firms opting for contract-based re-employment rather than extending permanent positions.",
      llmReasons: "(i) International learning from Japan's ageing policy | Comparable demographic challenge | Implementation data available | Moderate transferability to Singapore"
    },
    {
      title: "ILO report: Global youth unemployment falls but quality of jobs remains a concern",
      link: "https://www.ilo.org/global/about-the-ilo/newsroom/news/2026/youth-unemployment-quality-jobs",
      date: d(5),
      source: "ILO",
      theme: "Labour Market Trends",
      poi: "Youth Employment",
      keywords: "youth unemployment, ILO, job quality, global trends",
      llmScore: 58,
      llmRecommendation: "maybe",
      llmSummary: "The ILO's 2026 Global Employment Trends for Youth report shows a decline in youth unemployment to 12.6% globally, but highlights persistent issues with informal work, underemployment, and skills mismatch across developing economies.",
      llmReasons: "(iv) Research findings from ILO | Global benchmarking data | Job quality dimension | Moderate Singapore relevance"
    },
    {
      title: "South Korea mandates salary transparency in all job postings from 2027",
      link: "https://www.scmp.com/news/asia/east-asia/south-korea-salary-transparency-job-postings-2027",
      date: d(6),
      source: "South China Morning Post",
      theme: "Employment Standards",
      poi: "Wage Transparency",
      keywords: "salary transparency, South Korea, job postings, pay equity",
      llmScore: 60,
      llmRecommendation: "maybe",
      llmSummary: "South Korea will require all job postings to include salary ranges from January 2027, following similar moves in the EU and several US states. The legislation aims to address gender pay gaps and improve labour market efficiency.",
      llmReasons: "(i) International policy precedent | Pay transparency trend | Gender pay gap relevance | Informational for Singapore policy consideration"
    },

    // --- Additional skip articles (19-24) ---
    {
      title: "OpenAI launches enterprise workforce planning tool powered by GPT-5",
      link: "https://www.reuters.com/technology/openai-enterprise-workforce-planning-gpt5-2026",
      date: d(2),
      source: "Reuters",
      theme: "Technology & Future of Work",
      poi: "AI Tools",
      keywords: "OpenAI, GPT-5, workforce planning, enterprise AI",
      llmScore: 35,
      llmRecommendation: "skip",
      llmSummary: "OpenAI has launched a GPT-5-powered workforce planning tool for enterprises, offering headcount forecasting and skills gap analysis. The product competes with existing HR analytics platforms from Workday and SAP.",
      llmReasons: "Product announcement rather than policy | No workforce/workplace policy implications | Commercial AI tool launch | Low relevance to MOM mandate"
    },
    {
      title: "Australian mining sector faces worker shortage as green transition accelerates",
      link: "https://www.bloomberg.com/news/australia-mining-worker-shortage-green-transition-2026",
      date: d(3),
      source: "Bloomberg",
      theme: "Labour Market Trends",
      poi: "Sector-Specific Shortages",
      keywords: "mining, Australia, worker shortage, green transition",
      llmScore: 32,
      llmRecommendation: "skip",
      llmSummary: "Australia's mining sector faces a shortage of 25,000 workers as experienced miners transition to renewable energy projects. The competition for skilled tradespeople is driving up wages in remote regions.",
      llmReasons: "Sector-specific and geographically distant | Limited transferability to Singapore context | No policy innovation to learn from | Low relevance"
    },
    {
      title: "LinkedIn data shows remote job postings plateau globally after three-year surge",
      link: "https://www.cnbc.com/2026/03/linkedin-remote-job-postings-plateau-global",
      date: d(4),
      source: "CNBC",
      theme: "Workplace Flexibility",
      poi: "Remote Work Trends",
      keywords: "remote work, LinkedIn, job postings, plateau",
      llmScore: 28,
      llmRecommendation: "skip",
      llmSummary: "LinkedIn data shows that remote job postings have stabilised at around 20% of all listings globally, ending a three-year growth trend. Hybrid arrangements now dominate at 35% of postings.",
      llmReasons: "Data point only, no policy angle | Global aggregate with no Singapore specifics | Well-established trend | Low actionability"
    },
    {
      title: "UK gig economy tribunal ruling narrows scope of worker classification protections",
      link: "https://www.theguardian.com/business/2026/uk-gig-economy-tribunal-worker-classification",
      date: d(5),
      source: "The Guardian",
      theme: "Gig Economy & Platform Work",
      poi: "Worker Classification",
      keywords: "gig economy, UK, tribunal, worker classification, employment status",
      llmScore: 38,
      llmRecommendation: "skip",
      llmSummary: "A UK Employment Tribunal has ruled that a subset of gig workers for a cleaning platform are independent contractors rather than workers, narrowing previous protections. The decision contrasts with the broader trend toward stronger gig worker rights.",
      llmReasons: "UK-specific legal ruling | Limited direct applicability | Singapore has its own platform workers legislation | Niche jurisdictional interest only"
    },
    {
      title: "Workplace dress codes evolve as Gen Z preferences reshape corporate culture surveys show",
      link: "https://www.todayonline.com/commentary/workplace-dress-codes-gen-z-corporate-culture-2026",
      date: d(5),
      source: "TODAY",
      theme: "Workplace Culture",
      poi: "Generational Workplace Trends",
      keywords: "dress code, Gen Z, corporate culture, workplace norms",
      llmScore: 22,
      llmRecommendation: "skip",
      llmSummary: "A survey of 500 Singapore employers finds 62% have relaxed dress codes in the past two years, driven by Gen Z workforce preferences and hybrid work norms. HR consultants note the shift reflects broader changes in workplace culture expectations.",
      llmReasons: "Soft culture topic | No policy or regulatory angle | Generic lifestyle/trend piece | Very low relevance to MOM mandate"
    },
    {
      title: "India's IT sector adds 180,000 jobs in FY2026 as outsourcing demand recovers",
      link: "https://www.livemint.com/technology/india-it-sector-180000-jobs-fy2026-outsourcing-recovery",
      date: d(6),
      source: "Mint",
      theme: "Labour Market Trends",
      poi: "Global Tech Employment",
      keywords: "India, IT sector, jobs, outsourcing, recovery",
      llmScore: 25,
      llmRecommendation: "skip",
      llmSummary: "India's IT services sector added 180,000 net new jobs in FY2026, marking a recovery from the previous year's slowdown. The rebound is driven by AI implementation projects and cloud migration demand from Western clients.",
      llmReasons: "India-specific labour market data | No direct Singapore policy relevance | Background context only | Low actionability for MOM"
    }
  ];
}
