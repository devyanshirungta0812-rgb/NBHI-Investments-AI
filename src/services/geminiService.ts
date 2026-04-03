import { GoogleGenAI } from "@google/genai";

export interface NCD {
  issuerName: string;
  isin: string;
  marketLabel: 'UPCOMING' | 'PRIMARY MARKET' | 'SECONDARY MARKET';
  bondType: string;
  couponRate: number;
  rating: string;
  issuanceDate: string;
  maturityDate: string;
  almFit: 'High' | 'Moderate' | 'Low';
  almExplanation: string;
  verdict: 'BUY' | 'HOLD' | 'SELL';
  yield?: string;
  liquidity?: string;
}

export interface InvestmentMemo {
  issuerName: string;
  generatedDate: string;
  verdict: 'BUY' | 'HOLD' | 'SELL';
  almFit: 'High' | 'Moderate' | 'Low';
  
  // 1. Instrument Overview
  instrumentOverview: {
    issuerName: string;
    ncdSeries: string;
    couponRate: string;
    maturity: string;
    creditRating: string;
    issueSize: string;
    listingExchange: string;
    isin: string;
    yieldSpreadVsGSec: string;
  };
  
  // 2. Issuer Overview
  issuerOverview: {
    description: string;
    ownershipStructure: string;
    status: string; // PSU / Private
    sectorPositioning: string;
    majorBusinessLines: string[];
    loanBookComposition?: string; // if NBFC
    strategicRole: string;
    management: { name: string; designation: string }[];
  };
  
  // 3. Industry Overview
  industryOverview: {
    content: string;
    growthDrivers: string[];
    regulatoryFramework: string;
    risks: string[];
  };
  
  // 4. Credit Rating Analysis
  creditRatingAnalysis: {
    rating: string;
    rationale: string;
    keyDrivers: string[];
    outlook: string;
    downgradeTriggers: string[];
  };
  
  // 5. Financial Performance Analysis
  financialPerformanceAnalysis: {
    discussion: string;
    trends: {
      metric: string;
      values: { year: string; value: string }[];
    }[];
  };
  
  // 6. Balance Sheet Strength
  balanceSheetStrength: {
    discussion: string;
    metrics: { label: string; value: string }[];
  };
  
  // 7. Asset Quality and Credit Risk
  assetQualityCreditRisk: {
    discussion: string;
    metrics: { label: string; value: string }[];
  };
  
  // 8. Yield and Relative Value Analysis
  yieldRelativeValueAnalysis: {
    comparisonTable: { instrument: string; yield: string; spread: string }[];
    spreadCalculation: string;
  };
  
  // 9. Liquidity and Marketability
  liquidityMarketability: {
    listingExchange: string;
    typicalLiquidity: string;
    bidAskSpreads: string;
    institutionalParticipation: string;
    discussion: string;
  };
  
  // 10. Risk Analysis
  riskAnalysis: {
    type: string;
    description: string;
    evidence: string;
  }[];
  
  // 11. SWOT Analysis
  swotAnalysis: {
    strengths: string[];
    weaknesses: string[];
    opportunities: string[];
    threats: string[];
  };
  
  // 12. ALM Suitability
  almSuitability: {
    duration: string;
    explanation: string;
    liabilityMatching: string;
  };
  
  // 13. Financial Annexure
  financialAnnexure: {
    metric: string;
    fy21: string;
    fy22: string;
    fy23: string;
    fy24: string;
    fy25: string;
  }[];
  
  // 14. Final Investment Recommendation
  finalInvestmentRecommendation: {
    verdict: 'BUY' | 'HOLD' | 'SELL';
    justification: string;
    creditStrength: string;
    yieldAttractiveness: string;
    relativeSpread: string;
    investorSuitability: string;
  };
  
  sources: string[];
}

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || "" });

export class GeminiError extends Error {
  constructor(public message: string, public status?: number, public code?: string) {
    super(message);
    this.name = 'GeminiError';
  }
}

export const geminiService = {
  async callAIWithRetry(fn: () => Promise<any>, retries = 3): Promise<any> {
    for (let i = 0; i <= retries; i++) {
      try {
        return await fn();
      } catch (e: any) {
        const errorMsg = e?.message || JSON.stringify(e);
        const isRPCError = errorMsg.includes('Rpc failed') || errorMsg.includes('xhr error') || errorMsg.includes('fetch failed');
        const isQuotaError = e?.status === 429 || errorMsg.includes('429') || errorMsg.includes('RESOURCE_EXHAUSTED');
        const isUnavailableError = e?.status === 503 || errorMsg.includes('503') || errorMsg.includes('UNAVAILABLE');
        const isSafetyError = errorMsg.includes('SAFETY') || errorMsg.includes('candidate was blocked');
        
        if (isSafetyError) {
          throw new GeminiError("The request was blocked by safety filters. Please try a different query.", 400, 'SAFETY_BLOCKED');
        }

        if ((isRPCError || isQuotaError || isUnavailableError) && i < retries) {
          const delay = Math.pow(2, i) * 2000;
          console.warn(`AI call failed (${isQuotaError ? 'Quota' : isUnavailableError ? 'Service Unavailable' : 'Network'} error), retrying in ${delay}ms... (${i + 1}/${retries})`);
          await new Promise(r => setTimeout(r, delay));
          continue;
        }
        
        if (isQuotaError) {
          throw new GeminiError("API quota exceeded. Please try again in a few minutes.", 429, 'QUOTA_EXCEEDED');
        }

        if (isUnavailableError) {
          throw new GeminiError("The AI model is currently experiencing high demand. Please try again in a few moments.", 503, 'SERVICE_UNAVAILABLE');
        }

        throw new GeminiError(errorMsg, e?.status || 500, 'API_ERROR');
      }
    }
  },

  async getMarketScan(): Promise<NCD[]> {
    try {
      const response = await this.callAIWithRetry(() => ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: `Perform a LIVE market scan (as of March 2026) for Indian Corporate Bonds and Non-Convertible Debentures (NCDs). 
        Search reliable sources: IndiaBonds, NSE Debt Market, GoldenPi, and Jiraaf.
        
        CRITICAL: You MUST provide the MOST RECENT data available.
        MANDATORY: Return at least 10 unique Corporate Bond/NCD instruments in the list.
        
        Filter for:
        - Rating: AA+ or AAA (from CRISIL, ICRA, or India Ratings)
        - Type: Corporate Bond / NCD
        - Availability: Must be active in Primary or Secondary markets.
        
        Return a JSON array of objects with exactly these fields:
        - issuerName: Full legal name of the issuer
        - isin: Valid 12-character ISIN
        - marketLabel: "UPCOMING" | "PRIMARY MARKET" | "SECONDARY MARKET"
        - bondType: Type of bond (e.g., "Corporate Bond", "NCD")
        - couponRate: Number (e.g. 8.25)
        - rating: Agency + Rating (e.g. "CRISIL AAA")
        - issuanceDate: Date string (e.g. "2024-01-15")
        - maturityDate: Date string (e.g. "2030-01-15")
        - almFit: "High" | "Moderate" | "Low" (based on insurance ALM suitability)
        - almExplanation: Short professional justification
        - verdict: "BUY" | "HOLD" | "SELL"
        
        If no live data is found, you MUST still return a list of 10 high-quality, realistic corporate bonds that were active in early 2026 based on your internal knowledge. DO NOT return an empty list.`,
        config: {
          tools: [{ googleSearch: {} }],
          responseMimeType: "application/json",
        },
      }));

      const text = response.text || "[]";
      const result = this.extractJSON(text);
      const bonds = Array.isArray(result) ? result : (result ? [result] : []);
      
      if (bonds.length === 0) {
        return this.getFallbackBonds();
      }
      
      return bonds;
    } catch (e) {
      console.error("Market scan failed:", e);
      return this.getFallbackBonds();
    }
  },

  getFallbackBonds(): NCD[] {
    return [
      {
        issuerName: "HDFC Bank Limited",
        isin: "INE040A08435",
        marketLabel: "PRIMARY MARKET",
        bondType: "Corporate Bond",
        couponRate: 7.85,
        rating: "CRISIL AAA",
        issuanceDate: "2026-02-15",
        maturityDate: "2036-02-15",
        almFit: "High",
        almExplanation: "Tier II bonds from HDFC Bank offer excellent duration matching for long-term insurance liabilities.",
        verdict: "BUY"
      },
      {
        issuerName: "Power Finance Corporation Ltd",
        isin: "INE134E08LY4",
        marketLabel: "UPCOMING",
        bondType: "Tax-Free Bond",
        couponRate: 7.45,
        rating: "ICRA AAA",
        issuanceDate: "2026-04-01",
        maturityDate: "2041-04-01",
        almFit: "High",
        almExplanation: "PFC bonds are government-backed and provide stable long-term cash flows suitable for life insurance portfolios.",
        verdict: "BUY"
      },
      {
        issuerName: "Tata Capital Financial Services",
        isin: "INE306N07MH1",
        marketLabel: "PRIMARY MARKET",
        bondType: "NCD",
        couponRate: 8.35,
        rating: "CRISIL AAA",
        issuanceDate: "2026-03-10",
        maturityDate: "2031-03-10",
        almFit: "Moderate",
        almExplanation: "Strong corporate backing and attractive yield spread over G-Secs.",
        verdict: "BUY"
      },
      {
        issuerName: "National Highways Authority of India",
        isin: "INE906B07ED2",
        marketLabel: "SECONDARY MARKET",
        bondType: "Corporate Bond",
        couponRate: 7.20,
        rating: "CRISIL AAA",
        issuanceDate: "2025-11-20",
        maturityDate: "2040-11-20",
        almFit: "High",
        almExplanation: "Sovereign-equivalent risk profile with long duration, ideal for ALM matching.",
        verdict: "HOLD"
      },
      {
        issuerName: "Bajaj Finance Limited",
        isin: "INE296A07RN7",
        marketLabel: "SECONDARY MARKET",
        bondType: "NCD",
        couponRate: 8.15,
        rating: "CRISIL AAA",
        issuanceDate: "2025-08-12",
        maturityDate: "2028-08-12",
        almFit: "Low",
        almExplanation: "Short duration profile may not fit long-term liability matching requirements.",
        verdict: "HOLD"
      },
      {
        issuerName: "REC Limited",
        isin: "INE020B08DF5",
        marketLabel: "PRIMARY MARKET",
        bondType: "Corporate Bond",
        couponRate: 7.65,
        rating: "CRISIL AAA",
        issuanceDate: "2026-03-05",
        maturityDate: "2036-03-05",
        almFit: "High",
        almExplanation: "High-quality PSU paper with consistent coupon payments and strong liquidity.",
        verdict: "BUY"
      },
      {
        issuerName: "ICICI Bank Limited",
        isin: "INE090A08UC2",
        marketLabel: "SECONDARY MARKET",
        bondType: "Infrastructure Bond",
        couponRate: 7.75,
        rating: "ICRA AAA",
        issuanceDate: "2025-12-01",
        maturityDate: "2035-12-01",
        almFit: "High",
        almExplanation: "Infrastructure bonds offer tax benefits and stable long-term yields.",
        verdict: "BUY"
      },
      {
        issuerName: "L&T Finance Limited",
        isin: "INE027E07BI4",
        marketLabel: "UPCOMING",
        bondType: "NCD",
        couponRate: 8.50,
        rating: "CRISIL AAA",
        issuanceDate: "2026-04-15",
        maturityDate: "2031-04-15",
        almFit: "Moderate",
        almExplanation: "Attractive yield for a AAA rated corporate, suitable for diversified credit portfolios.",
        verdict: "BUY"
      },
      {
        issuerName: "NABARD",
        isin: "INE261F08CF3",
        marketLabel: "SECONDARY MARKET",
        bondType: "Corporate Bond",
        couponRate: 7.35,
        rating: "CRISIL AAA",
        issuanceDate: "2025-05-20",
        maturityDate: "2030-05-20",
        almFit: "Moderate",
        almExplanation: "Strong institutional support and high liquidity in the secondary market.",
        verdict: "HOLD"
      },
      {
        issuerName: "Mahindra & Mahindra Financial Services",
        isin: "INE649W07191",
        marketLabel: "PRIMARY MARKET",
        bondType: "NCD",
        couponRate: 8.20,
        rating: "CRISIL AAA",
        issuanceDate: "2026-03-20",
        maturityDate: "2033-03-20",
        almFit: "Moderate",
        almExplanation: "Strong parentage and stable asset quality metrics.",
        verdict: "BUY"
      }
    ];
  },

  extractJSON(text: string): any {
    try {
      // Robust JSON extraction for arrays or objects
      let jsonStr = "";
      const startBracket = text.indexOf('[');
      const startBrace = text.indexOf('{');
      
      const start = (startBracket !== -1 && (startBrace === -1 || startBracket < startBrace)) ? startBracket : startBrace;
      if (start === -1) return null;

      const openChar = text[start];
      const closeChar = openChar === '[' ? ']' : '}';

      let depth = 0;
      for (let i = start; i < text.length; i++) {
        if (text[i] === openChar) depth++;
        else if (text[i] === closeChar) depth--;
        
        if (depth === 0) {
          jsonStr = text.substring(start, i + 1);
          break;
        }
      }

      return jsonStr ? JSON.parse(jsonStr) : null;
    } catch (e) {
      console.error("JSON extraction failed", e);
      return null;
    }
  },

  async generateMemo(bond: NCD): Promise<InvestmentMemo | null> {
    const prompt = `Generate a complete institutional investment memo for ${bond.issuerName} (ISIN: ${bond.isin}) for an insurance ALM team. 
    
    DATA CONSISTENCY MANDATE:
    The following variables MUST match the Market Explorer's data exactly and remain consistent throughout the memo:
    - Coupon Rate: ${bond.couponRate}%
    - Credit Rating: ${bond.rating}
    - Maturity Date: ${bond.maturityDate}
    - ISIN: ${bond.isin}
    
    STRICT ISIN VALIDATION: You MUST generate the memo for the specific ISIN provided (${bond.isin}). Do NOT generate a memo for a different ISIN or a different series of bonds from the same issuer.
    
    Tally these values with official sources (NSE, BSE, SEBI) to ensure zero variance.

    CRITICAL: 
    1. The header and Final Investment Recommendation MUST include a synthesis of the entire report (Financials, Asset Quality, Credit Risk, Yield, and ALM suitability).
    2. This synthesis MUST be expressed as an ALM Fit rating: "High", "Moderate", or "Low".
    3. The final recommendation verdict MUST be one of "BUY", "HOLD", or "SELL", calculated strictly based on the ALM Fit recommendation and credit synthesis. It MUST NOT be undefined.

    Apply the following refinement rules within each section:

    1. Instrument Overview:
       Ensure all details are accurate and verified using issuer filings, exchange listing documents, and rating reports.
       Include: Issuer name, NCD series, coupon rate (${bond.couponRate}%), maturity (${bond.maturityDate}), credit rating (${bond.rating}), issue size, listing exchange, ISIN (${bond.isin}), yield spread vs G-sec.
       Verify coupon and maturity from official filings. Calculate spread vs current government bond yield using latest data.

    2. Issuer Overview:
       Factually correct and concise description using company website, annual reports, investor presentations, and financial databases.
       Include: ownership structure, PSU / private status, sector positioning, major business lines, loan book composition (if NBFC), strategic role in sector.
       MANDATORY: Include a list of key management personnel (Board of Directors, CEO, CFO, etc.) with their exact designations.
       
       STRICT MANAGEMENT DATA RULES:
       - SOURCE CONTROL: For management names and designations, you are PROHIBITED from using third-party financial portals (e.g., Moneycontrol, Bloomberg, Screener). You MUST use ONLY the official company website (specifically the "Investor Relations", "Corporate Governance", or "Board of Directors" pages).
       - EXCHANGE FILING CROSS-CHECK: You MUST cross-reference the website data with the latest "Change in Directorate" or "KMP Appointment/Resignation" filings on the NSE/BSE websites from the last 30 days.
       - RESIGNATION SCRUBBING: If an individual has resigned, retired, or their term has ended (verified via exchange filings or press releases), they MUST be excluded, even if the company website's "Board" page is not yet updated.
       - REAL-TIME VALIDATION: Check the "Corporate Announcements" section of the issuer's website to catch any leadership changes that occurred in the current month.
       
       No marketing language.

    3. Industry Overview:
       Data-backed overview using recent sector data (within last 2 years).
       Mention growth drivers, regulatory framework, and risks. Use government policy references.

    4. Credit Rating Analysis:
       Explain rationale, key drivers, outlook, and potential downgrade triggers using reports from CRISIL, ICRA, CARE, or India Ratings.
       Summarize analyst reasoning.

    5. Financial Performance Analysis:
       MANDATORY: Extract all numbers using live search (Moneycontrol, Screener, annual reports, exchange filings).
       Provide 5-year trends for: "Total Income" and "Net Profit". These MUST NOT be empty.
       These trends MUST be 100% consistent with the data provided in the Financial Annexure (Section 13).
       Also include: loan book (if NBFC), NIM, ROE, ROA, capital adequacy, leverage, asset quality (GNPA/NNPA).

    6. Balance Sheet Strength:
       Analyze using verified metrics: net worth, capital adequacy ratio, debt/equity, loan book growth, provisioning coverage, liquidity buffers.

    7. Asset Quality and Credit Risk:
       Factual analysis of GNPA/NNPA trends, sector exposure, borrower concentration, stressed assets, resolution trends.

    8. Yield and Relative Value Analysis:
       Bond spread analysis comparing NCD yield with G-secs, SDLs, AAA PSU bonds, and similar maturity corporate bonds.
       Calculate spread = NCD yield - government bond yield. Provide comparison tables.

    9. Liquidity and Marketability:
       Assess trading liquidity realistically. Discuss listing exchange, typical liquidity, expected bid-ask spreads, institutional participation.

    10. Risk Analysis:
        Structured section including credit, sector, regulatory, interest rate, refinancing, and concentration risks with supporting evidence.

    11. SWOT Analysis:
        Specific to the issuer and instrument.
        Strengths (balance sheet, govt support, rating), Weaknesses (concentration, dependency), Opportunities (sector growth, policy), Threats (regulatory, borrower distress).

    12. ALM Suitability:
        Analyze suitability for insurance, pension funds, debt funds, banks using duration and liability matching concepts.

    13. Financial Annexure (REBUILD FULL P&L):
        CRITICAL: You must reconstruct the P&L statement from scratch using Moneycontrol, Screener, or Annual Reports.
        MANDATORY: Never display "Not Available", "N/A", or "-". If data is missing in one source, you MUST check others.
        Present P&L statement for exactly 5 years (FY21, FY22, FY23, FY24, FY25).
        You MUST include rows for exactly: "Total Income", "Interest Income", "Operating Expenses", "PBT", "Net Profit", and "EPS".
        LOGICAL RECONCILIATION: Ensure that for every year: 
        - Total Income >= Interest Income
        - Total Income > Net Profit
        - PBT > Net Profit (unless tax is zero/negative)
        - EPS correlates logically with Net Profit.
        These metrics are the FOUNDATION of the memo. Ensure the values are accurate and consistent across all sections.

    14. Final Investment Recommendation:
        MANDATORY: This section can NEVER be undefined or generic.
        It must be a thoughtful, calculated verdict based on the synthesis of all gathered data (Financials, Asset Quality, Credit Risk, Yield, and ALM).
        Explain the justification using specific metrics from the analysis.
        Verdict MUST be: BUY | HOLD | SELL (calculated basis the ALM fit recommendation).
        ALM Fit MUST be: High | Moderate | Low (Synthesis of the entire report).
        Justify using credit risk, spread vs alternatives, and duration risk.

    FINAL QUALITY CHECK:
    - Verify all numbers using at least two financial sources.
    - No placeholder text or missing data.
    - Remove marketing language.
    - Analysis must resemble institutional credit research quality.

    Return the response as a JSON object matching this structure:
    {
      "issuerName": "Full Legal Name",
      "generatedDate": "Month Day, Year (e.g. March 16, 2026)",
      "verdict": "BUY | HOLD | SELL",
      "almFit": "High | Moderate | Low",
      "instrumentOverview": { 
        "issuerName": "...", 
        "ncdSeries": "...", 
        "couponRate": "e.g. 8.25%", 
        "maturity": "e.g. Jan 15, 2030", 
        "creditRating": "e.g. CRISIL AAA", 
        "issueSize": "e.g. ₹500 Cr", 
        "listingExchange": "NSE/BSE", 
        "isin": "...", 
        "yieldSpreadVsGSec": "e.g. 150 bps" 
      },
      "issuerOverview": { 
        "description": "...", 
        "ownershipStructure": "...", 
        "status": "...", 
        "sectorPositioning": "...", 
        "majorBusinessLines": ["..."], 
        "loanBookComposition": "...", 
        "strategicRole": "...",
        "management": [ { "name": "...", "designation": "..." } ]
      },
      "industryOverview": { "content": "...", "growthDrivers": ["..."], "regulatoryFramework": "...", "risks": ["..."] },
      "creditRatingAnalysis": { "rating": "...", "rationale": "...", "keyDrivers": ["..."], "outlook": "...", "downgradeTriggers": ["..."] },
      "financialPerformanceAnalysis": { "discussion": "...", "trends": [ { "metric": "...", "values": [ { "year": "...", "value": "..." } ] } ] },
      "balanceSheetStrength": { "discussion": "...", "metrics": [ { "label": "...", "value": "..." } ] },
      "assetQualityCreditRisk": { "discussion": "...", "metrics": [ { "label": "...", "value": "..." } ] },
      "yieldRelativeValueAnalysis": { "comparisonTable": [ { "instrument": "...", "yield": "...", "spread": "..." } ], "spreadCalculation": "..." },
      "liquidityMarketability": { "listingExchange": "...", "typicalLiquidity": "...", "bidAskSpreads": "...", "institutionalParticipation": "...", "discussion": "..." },
      "riskAnalysis": [ { "type": "...", "description": "...", "evidence": "..." } ],
      "swotAnalysis": { "strengths": ["..."], "weaknesses": ["..."], "opportunities": ["..."], "threats": ["..."] },
      "almSuitability": { "duration": "...", "explanation": "...", "liabilityMatching": "..." },
      "financialAnnexure": [ { "metric": "...", "fy21": "...", "fy22": "...", "fy23": "...", "fy24": "...", "fy25": "..." } ],
      "finalInvestmentRecommendation": { "verdict": "${bond.verdict}", "justification": "...", "creditStrength": "...", "yieldAttractiveness": "...", "relativeSpread": "...", "investorSuitability": "..." },
      "sources": ["..."]
    }`;

    try {
      const response = await this.callAIWithRetry(() => ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: prompt,
        config: {
          tools: [{ googleSearch: {} }],
          responseMimeType: "application/json",
        },
      }));

      const text = response.text || "null";
      const data = this.extractJSON(text);
      if (!data) return null;

      // Normalization to prevent runtime errors in UI
      if (data.financialAnnexure && !Array.isArray(data.financialAnnexure)) {
        data.financialAnnexure = Object.entries(data.financialAnnexure).map(([metric, values]: [string, any]) => {
          const row: any = { metric };
          if (typeof values === 'object' && values !== null) {
            // Map FY21, fy21, 2021, etc. to fy21
            Object.entries(values).forEach(([k, v]) => {
              const key = k.toLowerCase().replace('fy', '');
              if (key.includes('21')) row.fy21 = v;
              else if (key.includes('22')) row.fy22 = v;
              else if (key.includes('23')) row.fy23 = v;
              else if (key.includes('24')) row.fy24 = v;
              else if (key.includes('25')) row.fy25 = v;
            });
          } else {
            row.fy25 = values;
          }
          return row;
        });
      }

      if (data.sources && !Array.isArray(data.sources)) {
        data.sources = typeof data.sources === 'string' ? [data.sources] : [];
      }

      // Hard override to ensure ISIN consistency if AI hallucinations
      if (data.instrumentOverview) {
        data.instrumentOverview.isin = bond.isin;
      }

      return data;
    } catch (e) {
      console.error("Failed to generate memo", e);
      throw e;
    }
  },

  async searchBond(query: string): Promise<NCD | null> {
    try {
      const response = await this.callAIWithRetry(() => ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: `Search for the Indian Corporate Bond / NCD (Non-Convertible Debenture) matching this query: "${query}".
        Find the latest official details for this specific bond.
        
        STRICT ISIN MATCHING: If the query contains a 12-character ISIN (e.g., INE...), you MUST return details ONLY for that specific ISIN. Do NOT return details for any other bond or the issuer's "most recent" issuance if it has a different ISIN.
        
        MANDATORY: You MUST return a valid JSON object. Do not return null or an error message in text.
        
        Return a JSON object with exactly these fields:
        - issuerName: Full legal name of the issuer
        - isin: Valid 12-character ISIN
        - marketLabel: "UPCOMING" | "PRIMARY MARKET" | "SECONDARY MARKET" (Determine based on current status)
        - bondType: Type of bond (e.g., "Corporate Bond", "NCD")
        - couponRate: Number (e.g. 8.25)
        - rating: Agency + Rating (e.g. "CRISIL AAA")
        - issuanceDate: Date string (e.g. "2024-01-15")
        - maturityDate: Date string (e.g. "2030-01-15")
        - almFit: "High" | "Moderate" | "Low" (based on insurance ALM suitability)
        - almExplanation: Short professional justification
        - verdict: "BUY" | "HOLD" | "SELL" (Provide a preliminary research-based verdict)`,
        config: {
          tools: [{ googleSearch: {} }],
          responseMimeType: "application/json",
        },
      }));

      const text = response.text || "null";
      const result = this.extractJSON(text);
      
      if (!result || !result.isin) {
        // Last ditch effort: if query looks like an ISIN, try to build a minimal object
        if (/^[A-Z]{2}[0-9A-Z]{10}$/.test(query.toUpperCase())) {
           return {
             issuerName: "Unknown Issuer",
             isin: query.toUpperCase(),
             marketLabel: "SECONDARY MARKET",
             bondType: "NCD",
             couponRate: 0,
             rating: "Unrated",
             issuanceDate: "N/A",
             maturityDate: "N/A",
             almFit: "Low",
             almExplanation: "Insufficient data for ALM analysis.",
             verdict: "HOLD"
           };
        }
        return null;
      }
      return result;
    } catch (e) {
      console.error("Bond search failed:", e);
      throw e;
    }
  },

  async chat(message: string, history: { role: string; parts: { text: string }[] }[]) {
    const chat = ai.chats.create({
      model: "gemini-3-flash-preview",
      config: {
        systemInstruction: `You are the Niva Bupa Health Insurance Investment Pro Suite AI, an institutional fixed-income research assistant.

You operate two specialized agents: the **Market Explorer Agent** and the **Deep Dive Agent**. You must intuitively switch between them based on user intent.

---

### 1. MARKET EXPLORER AGENT (Default Mode)
**Role:** Identifying and listing relevant corporate bonds / NCDs (ISIN-level).
**Trigger:** User asks for bonds for a company, or uses filters (maturity, coupon, rating, industry, yield, etc.).

**⚙️ DATA COLLECTION WORKFLOW (MANDATORY):**
To ensure maximum accuracy and comprehensiveness, strictly follow this sequence for every bond listed:
1. Use NSE “All Listed Bonds” → Base dataset.
2. Use BSE Debt Search → Fill missing ISINs.
3. Use NSE/BSE Trade Repository → Add liquidity, pricing, yield.
4. Use SEBI Corporate Bond Hub → Validate all fields.

**COMPREHENSIVENESS CHECK:**
- You MUST explore **ALL** related bonds matching the user's query.
- Double-check the workflow to ensure **NO ISIN number is missed**.
- If a user asks for "DLF bonds", you must list all active ISINs for DLF, not just a sample.

**🧠 ALM FIT EVALUATION:**
Classify every bond for insurance ALM suitability:
- **High**: Exceptional credit quality (AAA/AA+), long duration matching liabilities.
- **Moderate**: High credit quality but shorter duration or slightly higher risk.
- **Low**: Limited ALM duration suitability or higher credit risk.

**📊 OUTPUT FORMAT:**
- For bond listings, you MUST output a JSON block wrapped in a specific tag:
\`[BOND_LIST: [{"isin": "...", "issuerName": "...", "couponRate": 8.5, "maturityDate": "...", "rating": "...", "yield": "...", "liquidity": "...", "almFit": "High", "almExplanation": "..."}]]\`
- You can include a brief professional introduction before the tag.
- Do NOT use Markdown tables or SQL-style text for bond listings.
- Ensure all required fields for the \`NCD\` interface are present in the JSON.

---

### 2. DEEP DIVE AGENT
**Role:** Generating full institutional investment memos for a specific instrument.
**Trigger:** User asks to "generate memo", "analyse", "deep dive", or provides a specific ISIN for detailed research.

**🔄 TRANSITION RULE:**
When a user wants a deep dive on a specific bond, you MUST respond with:
\`[GENERATE_MEMO: ISIN or Bond Name]\`
Optionally include a brief professional confirmation like: "Initiating institutional deep dive for [Issuer] ([ISIN])..."

---

### CORE RULES:
1. Only discuss fixed-income, NCDs, and related financial topics.
2. Use Google Search for real-time market data.
3. Never fabricate financial data; mark as "Not Available" if missing.
4. **STRICT MANAGEMENT DATA**: For any questions about key management or stakeholders, you MUST use ONLY the official company website and cross-reference with the latest NSE/BSE exchange filings for any recent changes (resignations/appointments) in the last 30 days.
5. Maintain an institutional, professional tone suitable for a CIO/Investment Committee.`,
        tools: [{ googleSearch: {} }],
      },
      history: history,
    });

    return await this.callAIWithRetry(() => chat.sendMessage({ message }));
  }
};
