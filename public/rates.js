// Euro conversion rates: units of each currency per 1 EUR.
// ECB euro reference rates of 11 Dec 2026 (https://www.ecb.europa.eu/stats/eurofxref/).
// Gulf currencies pegged to the US dollar are derived from their fixed peg x the ECB USD rate.
// To refresh: replace DATE and the numbers below, commit, and the site redeploys.
(function (root) {
  const DATE = '11 Dec 2026';
  const USD = 1.082;
  const ECB = {
    EUR: 1, USD, JPY: 174.42, CZK: 24.495, DKK: 7.4751, GBP: 0.83505, HUF: 368.43, PLN: 4.4675,
    RON: 5.3491, SEK: 11.2785, CHF: 0.9297, ISK: 136.8, NOK: 10.726, TRY: 55.4064, AUD: 1.6561,
    BRL: 6.2078, CAD: 1.5524, CNY: 7.2284, HKD: 8.4751, IDR: 19898.95, ILS: 3.5935, INR: 100.004,
    KRW: 1434.19, MXN: 21.5423, MYR: 4.5152, NZD: 2.0065, PHP: 69.292, SGD: 1.4024, THB: 36.745,
    ZAR: 18.9058
  };
  const PEG = { SAR: 3.75, AED: 3.6725, QAR: 3.64, OMR: 0.3845, BHD: 0.376, JOD: 0.709 };
  for (const k in PEG) ECB[k] = +(PEG[k] * USD).toFixed(6);
  const source = c => c === 'EUR' ? 'Euro'
    : PEG[c] ? `Fixed USD peg (${PEG[c]} per USD) x ECB USD rate, ${DATE}`
    : `ECB reference rate, ${DATE}`;
  const api = { DATE, ECB, PEG, source };
  root.Rates = api;
  if (typeof module !== 'undefined') module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
