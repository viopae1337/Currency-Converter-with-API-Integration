const form = document.querySelector('#converter-form');
const amountInput = document.querySelector('#amount');
const fromSelect = document.querySelector('#from-currency');
const toSelect = document.querySelector('#to-currency');
const fromFlag = document.querySelector('#from-flag');
const toFlag = document.querySelector('#to-flag');
const swapBtn = document.querySelector('#swap-btn');
const rateText = document.querySelector('#rate-text');

const mainCurrencies = ['INR', 'USD', 'EUR', 'GBP', 'KGS', 'RUB', 'KZT', 'TRY', 'CNY', 'JPY'];
const cacheKey = 'rates_cache';

const flags = {
  INR: '<svg viewBox="0 0 28 20"><rect width="28" height="7" fill="#FF9933"/><rect y="7" width="28" height="6" fill="#fff"/><rect y="13" width="28" height="7" fill="#138808"/><circle cx="14" cy="10" r="2" fill="#000080"/></svg>',
  USD: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#B22234"/><rect y="3" width="28" height="3" fill="#fff"/><rect y="9" width="28" height="3" fill="#fff"/><rect y="15" width="28" height="3" fill="#fff"/><rect width="12" height="11" fill="#3C3B6E"/></svg>',
  EUR: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#003399"/><circle cx="14" cy="10" r="5" fill="none" stroke="#FFCC00" stroke-width="2" stroke-dasharray="1 2.2"/></svg>',
  GBP: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#012169"/><path d="M14 0V20M0 10H28" stroke="#fff" stroke-width="5"/><path d="M14 0V20M0 10H28" stroke="#C8102E" stroke-width="3"/></svg>',
  KGS: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#E8112D"/><circle cx="14" cy="10" r="4" fill="#FFEF00"/></svg>',
  RUB: '<svg viewBox="0 0 28 20"><rect width="28" height="7" fill="#fff"/><rect y="7" width="28" height="6" fill="#0039A6"/><rect y="13" width="28" height="7" fill="#D52B1E"/></svg>',
  KZT: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#00AFCA"/><circle cx="14" cy="10" r="4" fill="#FEC50C"/></svg>',
  TRY: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#E30A17"/><circle cx="12" cy="10" r="4.5" fill="#fff"/><circle cx="13.5" cy="10" r="3.5" fill="#E30A17"/></svg>',
  CNY: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#DE2910"/><circle cx="6" cy="6" r="2.5" fill="#FFDE00"/></svg>',
  JPY: '<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#fff"/><circle cx="14" cy="10" r="5" fill="#BC002D"/></svg>',
};

let savedBase = '';
let savedRates = {};
let latestRequest = 0;

function isValidRates(rates) {
  if (rates === null || typeof rates !== 'object' || Array.isArray(rates)) {
    return false;
  }

  const values = Object.values(rates);
  const validCurrencyCodes = Object.keys(rates).every((code) => /^[A-Z]{3}$/.test(code));

  return validCurrencyCodes && values.length > 0 && values.every((rate) => (
    typeof rate === 'number' && Number.isFinite(rate) && rate > 0
  ));
}

function getCachedRates(base) {
  let cacheText;

  try {
    cacheText = localStorage.getItem(cacheKey);
  } catch (error) {
    console.warn('Could not read the saved exchange rates.', error);
    return null;
  }

  if (!cacheText) {
    return null;
  }

  let cache;
  try {
    cache = JSON.parse(cacheText);
  } catch (error) {
    console.warn('The saved exchange-rate data is not valid JSON.', error);
    return null;
  }

  if (
    cache === null
    || typeof cache !== 'object'
    || Array.isArray(cache)
    || cache.base !== base
    || !isValidRates(cache.rates)
  ) {
    return null;
  }

  return {
    rates: cache.rates,
    savedAt: Number.isFinite(cache.savedAt) ? cache.savedAt : null,
  };
}

function saveRates(base, rates) {
  try {
    localStorage.setItem(cacheKey, JSON.stringify({
      base,
      rates,
      savedAt: Date.now(),
    }));
  } catch (error) {
    console.warn('Could not save the exchange rates for offline use.', error);
  }
}

// Рисуем флаг выбранной валюты
function showFlags() {
  const getFlag = (code) => {
    if (Boolean(flags[code])) {
      return flags[code];
    }
    return `<svg viewBox="0 0 28 20"><rect width="28" height="20" fill="#EDE9FE"/><text x="14" y="13.5" text-anchor="middle" font-size="9" font-weight="800" fill="#3D005B">${code.slice(0, 2)}</text></svg>`;
  };

  fromFlag.innerHTML = getFlag(fromSelect.value);
  toFlag.innerHTML = getFlag(toSelect.value);
}

// Заполняем выпадающие списки через цикл for...of
function fillCurrencies(rates, selectedFrom, selectedTo) {
  const allCodes = Object.keys(rates).filter(Boolean);
  const list = [];

  for (let code of mainCurrencies) {
    if (allCodes.includes(code)) {
      list.push(code);
    }
  }

  for (let code of allCodes.sort()) {
    if (!list.includes(code)) {
      list.push(code);
    }
  }

  fromSelect.innerHTML = '';
  toSelect.innerHTML = '';

  for (let code of list) {
    const opt1 = document.createElement('option');
    opt1.value = code;
    opt1.textContent = code;
    if (code === selectedFrom) opt1.selected = true;
    fromSelect.appendChild(opt1);

    const opt2 = document.createElement('option');
    opt2.value = code;
    opt2.textContent = code;
    if (code === selectedTo) opt2.selected = true;
    toSelect.appendChild(opt2);
  }
}

// Запрос курса через Fetch API + async/await + try...catch
async function getExchangeRate(event) {
  if (event) {
    event.preventDefault();
  }

  const requestId = ++latestRequest;
  const text = amountInput.value.trim().replace(',', '.');
  const amount = Number(text);

  if (!Boolean(text) || !Number.isFinite(amount) || amount <= 0) {
    rateText.classList.add('error');
    rateText.textContent = 'Enter a valid amount';
    return;
  }

  const from = fromSelect.value;
  const to = toSelect.value;

  rateText.classList.remove('error');

  if (from === to) {
    rateText.textContent = `${amount} ${from} = ${amount.toFixed(3)} ${to}`;
    return;
  }

  rateText.textContent = 'Getting exchange rate...';

  try {
    if (savedBase !== from || Object.keys(savedRates).length === 0) {
      const res = await fetch(`https://open.er-api.com/v6/latest/${from}`);
      if (!res.ok) {
        throw new Error(`Exchange-rate request failed with status ${res.status}.`);
      }

      const data = await res.json();
      if (data?.result !== 'success' || !isValidRates(data.rates)) {
        throw new Error('The API returned an invalid exchange-rate response.');
      }

      if (requestId !== latestRequest) return;

      savedBase = from;
      savedRates = data.rates;
      fillCurrencies(savedRates, from, to);
      showFlags();
      saveRates(from, savedRates);
    }

    const rate = from === to ? 1 : savedRates?.[to];
    if (typeof rate !== 'number' || !Number.isFinite(rate) || rate <= 0) {
      throw new Error(`No exchange rate was found for ${to}.`);
    }

    if (requestId !== latestRequest) return;

    const total = amount * rate;
    const formatted = total >= 1 ? total.toFixed(3) : total.toFixed(4);
    rateText.textContent = `${amount} ${from} = ${formatted} ${to}`;
  } catch (error) {
    if (requestId !== latestRequest) return;

    const cache = getCachedRates(from);
    const oldRate = cache?.rates?.[to];

    if (typeof oldRate === 'number' && Number.isFinite(oldRate) && oldRate > 0) {
      const total = amount * oldRate;
      const formatted = total >= 1 ? total.toFixed(3) : total.toFixed(4);
      const savedDate = cache.savedAt
        ? `, saved ${new Date(cache.savedAt).toLocaleString()}`
        : '';
      rateText.textContent = `${amount} ${from} = ${formatted} ${to} (saved rate${savedDate})`;
      console.warn('Live exchange rates are unavailable; using the saved rate.', error);
    } else {
      rateText.classList.add('error');
      rateText.textContent = 'Could not load exchange rates. Check your connection and try again.';
      console.error('Could not load exchange rates.', error);
    }
  }
}

// Кнопка обмена валют местами
swapBtn.addEventListener('click', () => {
  const temp = fromSelect.value;
  fromSelect.value = toSelect.value;
  toSelect.value = temp;
  showFlags();
  getExchangeRate();
});

form.addEventListener('submit', getExchangeRate);
fromSelect.addEventListener('change', () => {
  showFlags();
  getExchangeRate();
});
toSelect.addEventListener('change', () => {
  showFlags();
  getExchangeRate();
});

const startingCache = getCachedRates(fromSelect.value);
if (startingCache) {
  fillCurrencies(startingCache.rates, fromSelect.value, toSelect.value);
}

showFlags();
getExchangeRate();
