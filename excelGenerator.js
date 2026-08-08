const xl = require("excel4node");
const { validateEsppGains } = require('./esppGainValidator');
// Year detection and the "already in CZK" rule live in serverHelpers.js and are shared, so the
// workbook can never disagree with the year selection / currency-requirement scan that decided
// which rate rows it is given. serverHelpers.js requires nothing from this module, so there is no
// import cycle.
const { getYearFromDate, isCzkDenominatedSource } = require('./serverHelpers');

const SKIP_ROW = 2;
const SKIP_HEADER = 2;

const TITLE = {
    font: {
        bold: true
    }
};

const HEADER = {
    alignment: {
        horizontal: 'center'
    }
};

const YELLOW = {
    fill: {
        type: 'pattern',
        patternType: 'solid',
        bgColor: '#FFFED1',
        fgColor: '#FFFED1'
    }
};

const BLUE = {
    fill: {
        type: 'pattern',
        patternType: 'solid',
        bgColor: '#A1CCFA',
        fgColor: '#A1CCFA'
    }
};

const WARNING = {
    fill: {
        type: 'pattern',
        patternType: 'solid',
        bgColor: '#FFCC00',
        fgColor: '#FFCC00'
    }
};

const PERCENTAGE = {
    numberFormat: "0.00%"
};

const CZK = {
    numberFormat: '#,##0.00 "Kč"'
};

const USD = {
    numberFormat: '[$$-en-US]#,##0.00'
};

const EUR = {
    numberFormat: '[$€-x-euro2]#,##0.00'
};

const WORKSHEET_OPTIONS = {
    sheetFormat: {
        baseColWidth: 20
    }
};

const INSTRUCTIONS_WORKSHEET_OPTIONS = {
    sheetFormat: {
        baseColWidth: 25
    }
};

const GREEN = {
    fill: {
        type: 'pattern',
        patternType: 'solid',
        bgColor: '#C6EFCE',
        fgColor: '#C6EFCE'
    }
};

const LIGHT_GRAY = {
    fill: {
        type: 'pattern',
        patternType: 'solid',
        bgColor: '#F2F2F2',
        fgColor: '#F2F2F2'
    }
};

const GREEN_CZK = { ...GREEN, ...CZK };
const GREEN_TITLE = { ...GREEN, ...TITLE };

const PLAIN_NUMBER = {
    numberFormat: '0.00'
};
const GREEN_PLAIN_NUMBER = { ...GREEN, ...PLAIN_NUMBER };

// Sort by date in MM-DD-YYYY format chronologically (year, month, day)
const compareDates = (a, b) => {
    const [am, ad, ay] = a.date.split('-').map(Number);
    const [bm, bd, by] = b.date.split('-').map(Number);
    return (ay - by) || (am - bm) || (ad - bd);
};

// A tax year converts only the currencies its own data uses: Degiro amounts are already CZK and
// crypto is the only EUR-denominated source, so the server marks each year's rates with
// needsUsd/needsEur (see getCurrencyRequirementsForYears in serverHelpers.js). Rate objects that
// predate that metadata — a direct generator caller, the excelTest smoke run — keep the previous
// conservative behaviour: USD is assumed required, EUR follows the input's hasEurEntries flag.
const currencyNeedsForYear = (rates, hasEurEntries) => {
    const yearRates = rates || {};
    return {
        needsUsd: yearRates.needsUsd !== undefined ? !!yearRates.needsUsd : true,
        needsEur: yearRates.needsEur !== undefined ? !!yearRates.needsEur : !!hasEurEntries,
    };
};

const isUsableExchangeRate = value =>
    typeof value === 'number' && isFinite(value) && value > 0;

// Groups EUR amounts by the tax year of their own date. A Czech return is filed per tax year and
// § 38 publishes one unified rate per year, so amounts from different years may never be added
// together before conversion. Entries whose date carries no readable year are kept in their own
// bucket (key '') rather than being folded into a real year: there is no rate that may honestly
// convert them, and the caller flags them instead.
const sumEurByYear = (entries, getDate, getValue) => {
    const totals = new Map();
    entries.forEach(entry => {
        const year = getYearFromDate(getDate(entry)) || '';
        totals.set(year, (totals.get(year) || 0) + getValue(entry));
    });
    return totals;
};

// Sorted tax years of a set of entries, unreadable ones last.
const sortYearKeys = years => Array.from(years).sort((a, b) => {
    if (a === b) return 0;
    if (a === '') return 1;
    if (b === '') return -1;
    return a < b ? -1 : 1;
});

const getInputTaxYears = input => {
    const years = new Set();
    const addDate = date => {
        const year = getYearFromDate(date);
        if (year) years.add(year);
    };

    (input.stocks || []).forEach(entry => addDate(entry.date));
    (input.dividends || []).forEach(entry => addDate(entry.date));
    (input.esppStocks || []).forEach(entry => addDate(entry.date));
    (((input.crypto || {}).transactions) || []).forEach(entry => addDate(entry.dateSold));
    (((input.crypto || {}).incomeTransactions) || []).forEach(entry => addDate(entry.date));
    if (input.coi && input.coi.year) years.add(String(input.coi.year));

    return Array.from(years).sort();
};

const YELLOW_CZK = { ... YELLOW, ... CZK };
const YELLOW_TITLE = { ... YELLOW, ... TITLE };
const BLUE_CZK = { ... BLUE, ... CZK };
const BLUE_TITLE = { ... BLUE, ... TITLE };

const EN = {
    sheet: 'English fixed USD-CZK',
    sheetCustomExchangeRate: 'English daily USD-CZK',
    inputs: 'Inputs',
    exchangeRate: 'Exchange Rate',
    gainUSD: 'Gain from Purchase (USD)',
    gainCZK: 'Gain from Purchase (CZK)',
    stocksReceived: 'Stocks received',
    date: 'Date',
    amount: 'Amount',
    pricePerUnitUSD: 'Price per Unit (USD)',
    priceUSD: 'Price (USD)',
    exchangeRateUSDCZK: "Exchange rate USD-CZK",
    exchangeRateEURCZK: "Exchange rate EUR-CZK",
    priceCZK: 'Price (CZK)',
    total: 'Total',
    dividendsReceived: 'Dividends received',
    dividendsUSD: 'Dividends',
    dividendsCZK: 'Dividends (CZK)',
    taxUSD: 'Tax withheld',
    taxCZK: 'Tax withheld (CZK)',
    esppStocks: 'ESPP Stocks',
    overallStocksCZK: 'Overall stocks acquired (CZK)',
    overallDividendsCZK: 'Overall dividends acquired (CZK)',
    overallTaxCZK: 'Dividend tax withheld (CZK)',
    source: 'Source',
    coiSection: 'Confirmation of Income (COI)',
    coiEmployer: 'Employer',
    coiYear: 'Tax Year',
    coiGrossIncome: 'Gross Employment Income (ř.1)',
    coiIncomePaid: 'Income Paid by Jan 31 (ř.2)',
    coiMonths: 'Months Worked (ř.3)',
    coiBackpay: 'Backpay from Previous Periods (ř.4)',
    coiTaxBase: 'Tax Base (ř.5)',
    coiTaxAdvance: 'Tax Advances Withheld (ř.8)',
    coiTaxAdvanceFromIncome: 'Tax Advance from Income (ř.6)',
    coiTaxAdvanceFromBackpay: 'Tax Advance from Backpay (ř.7)',
    coiTaxBonuses: 'Monthly Tax Bonuses (ř.9)',
    coiEmployerContributions: 'Employer Contributions (ř.10)',
    cryptoIncomeSection: 'Cryptocurrencies rewards',
    seeCryptoGainsPage: 'See crypto gains page',
    cryptoIncomeEUR: 'Crypto income (EUR)',
    cryptoIncomeCZK: 'Crypto income (CZK)',
    cryptoCapGainSection: 'Net capital gain from sale of crypto',
    cryptoCapGainEUR: 'Net capital gain from sale of crypto (EUR)',
    cryptoCapGainCZK: 'Net capital gain from sale of crypto (CZK)',
    cryptoTotalSection: 'Total income from crypto',
    cryptoTotalEUR: 'Total income from crypto (EUR)',
    cryptoTotalCZK: 'Total income from crypto (CZK)',
    taxInstructionsSheet: 'Tax Form Instructions',
    taxInstructionsTitle: 'Tax Return Filing Instructions',
    taxInstructionsSubtitle: 'How to use computed values in the Czech Personal Income Tax Return (DAP)',
    taxFormSection: 'Tax Form Section',
    taxFormRow: 'Row / Field',
    taxDescription: 'Description',
    taxValue: 'Your Value (CZK)',
    taxNotes: 'Notes',
    taxSectionEmployment: 'Form instructions',
    taxSectionDividends: 'Dividend Income',
    taxSectionAttachments: 'Attachments',
    taxSectionSummary: 'Summary',
    taxRow31: 'Row 31',
    taxRow31Desc: 'Gross employment income from COI + Stock Award / ESPP income',
    taxRow31Note: 'COI row 1 + Stock/ESPP income. If COI was uploaded, this is auto-computed.',
    taxRow31AutoPrefix: 'Auto-computed: ',
    taxRow31AutoCoi: 'COI ř.1',
    taxRow31AutoStocks: 'Stock/ESPP income',
    taxRow401a: 'Row 401a / 406 / 411',
    taxRow401aDesc: 'Dividend income (CZK) – if using Attachment 4 (Separate Tax Base)',
    taxRow401aDescWithCrypto: 'Dividend income + crypto rewards income (CZK) – if using Attachment 4 (Separate Tax Base)',
    taxRow401aNote: '',
    taxRow401aNotWithCrypto: 'Auto-computed: dividends + crypto rewards income',
    taxRow36: 'Row 36',
    taxRow36Desc: 'Copy from Row 34. If no other income, copy to Rows 42 and 45 as well.',
    taxRow40: 'Row 40',
    taxRow40Desc: 'Net gain from total crypto and stocks sold within past 3 years',
    taxRow84: 'Row 84',
    taxRow84Desc: 'Row 6 from COI',
    taxDivOption: 'Choose ONE of the two options below for dividend income:',
    taxDivOptionA: 'Option A: Attachment 3 (Foreign Tax Credit)',
    taxDivOptionB: 'Option B: Attachment 4 (Separate Tax Base) – RECOMMENDED',
    taxRow321: 'Row 321',
    taxRow321Desc: 'Dividend income (CZK) – only if using Attachment 3',
    taxRow323: 'Row 323',
    taxRow323Desc: 'Tax withheld (CZK) – only if using Attachment 3',
    taxRow38: 'Row 38',
    taxRow38Desc: 'Sum of capital income (dividends) – only if using Attachment 3',
    taxRow401: 'Row 401 / 406 / 411',
    taxRow401Desc: 'Dividend income (CZK) – if using Attachment 4 (Separate Tax Base)',
    taxRow412: 'Row 412',
    taxRow412Desc: 'Tax withheld (CZK) – if using Attachment 4 (Separate Tax Base)',
    taxAtt2Title: 'Attachment 2',
    taxAtt3Title: 'Attachment 3 – Avoiding Double Taxation',
    taxAtt3Col1: 'Column 1: Foreign entity (e.g. Microsoft US)',
    taxAtt3Col2: 'Column 2: Source country (US)',
    taxAtt3Col3: 'Column 3: Tax paid abroad (foreign currency)',
    taxAtt3Col4: 'Column 4: Tax paid abroad (CZK)',
    taxAtt3Col5: 'Column 5: Income taxed abroad (CZK)',
    taxAtt4Title: 'Attachment 4 – Separate Tax Base for Dividends',
    taxRow207: 'Row 207',
    taxRow207Desc: 'Total Proceeds (CZK)',
    taxRow208: 'Row 208',
    taxRow208Desc: 'Total Acquisition Cost (CZK)',
    taxRow209: 'Row 209',
    taxRow209Desc: 'Net Capital Gain (CZK)',
    taxMethodNote: 'For taxpayers who do not keep accounting, this workbook converts USD/EUR amounts for every tax year with a configured non-zero rate using that year\'s annual unified exchange rate (jednotný kurz) under § 38 of the Czech Income Taxes Act. Within such a tax year, do not mix it with daily Czech National Bank (ČNB) rates.',
    taxMultiYearNote: 'This workbook covers more than one tax year. Czech income tax returns are filed separately for each year, so filing-row values are intentionally omitted. Select one tax year to generate values that can be copied to that year\'s return.',
    taxYearSourceLabel: 'Official exchange rate instruction by tax year:',
    taxYearRateUnavailableTemplate: '{year}: exchange rate unavailable — CZK values for this year are 0. Do not file this workbook as-is.',
    taxYearInstructionMissingTemplate: '{year}: official GFŘ instruction not recorded — verify the annual unified exchange rate for this year before filing.',
    taxYearNoConversionTemplate: '{year}: no foreign-currency conversion was applied. Amounts from the uploaded sources are treated as CZK; verify this against the source statements before filing.',
    taxFormUrl: 'https://www.daneelektronicky.cz/',
};

const CZ = {
    sheet: 'Česky roční USD-CZK',
    sheetCustomExchangeRate: 'Česky denní USD-CZK',
    inputs: 'Vstupy',
    exchangeRate: 'Kurz',
    gainUSD: 'Příjem z nákupu (USD)',
    gainCZK: 'Příjem z nákupu (CZK)',
    stocksReceived: 'Nabytí akcií',
    date: 'Datum',
    amount: 'Počet',
    pricePerUnitUSD: 'Cena za jednotku (USD)',
    priceUSD: 'Cena (USD)',
    exchangeRateUSDCZK: "Kurz USD-CZK",
    exchangeRateEURCZK: "Kurz EUR-CZK",
    priceCZK: 'Cena (CZK)',
    total: 'Celkem',
    dividendsReceived: 'Dividendy z držení akcií',
    dividendsUSD: 'Dividendy',
    dividendsCZK: 'Dividendy (CZK)',
    taxUSD: 'Srážková daň',
    taxCZK: 'Srážková daň (CZK)',
    esppStocks: 'Nabytí akcií ESPP',
    overallStocksCZK: 'Nabyté akcie celkem (CZK)',
    overallDividendsCZK: 'Dividendy z držení akcií celkem (CZK)',
    overallTaxCZK: 'Srážková daň z dividendů (CZK)',
    source: 'Zdroj',
    coiSection: 'Potvrzení o zdanitelných příjmech (COI)',
    coiEmployer: 'Zaměstnavatel',
    coiYear: 'Zdaňovací období',
    coiGrossIncome: 'Úhrn příjmů (ř.1)',
    coiIncomePaid: 'Příjmy vyplacené do 31.1. (ř.2)',
    coiMonths: 'Měsíce (ř.3)',
    coiBackpay: 'Doplatky za minulá období (ř.4)',
    coiTaxBase: 'Základ daně (ř.5)',
    coiTaxAdvance: 'Zálohy na daň celkem (ř.8)',
    coiTaxAdvanceFromIncome: 'Záloha z příjmů (ř.6)',
    coiTaxAdvanceFromBackpay: 'Záloha z doplatků (ř.7)',
    coiTaxBonuses: 'Daňové bonusy (ř.9)',
    coiEmployerContributions: 'Příspěvky zaměstnavatele (ř.10)',
    cryptoIncomeSection: 'Příjmy z kryptoměn',
    seeCryptoGainsPage: 'Viz stránka krypto zisků',
    cryptoIncomeEUR: 'Příjem z kryptoměn (EUR)',
    cryptoIncomeCZK: 'Příjem z kryptoměn (CZK)',
    cryptoCapGainSection: 'Čistý kapitálový zisk z prodeje kryptoměn',
    cryptoCapGainEUR: 'Čistý kapitálový zisk z prodeje kryptoměn (EUR)',
    cryptoCapGainCZK: 'Čistý kapitálový zisk z prodeje kryptoměn (CZK)',
    cryptoTotalSection: 'Celkový příjem z kryptoměn',
    cryptoTotalEUR: 'Celkový příjem z kryptoměn (EUR)',
    cryptoTotalCZK: 'Celkový příjem z kryptoměn (CZK)',
    taxInstructionsSheet: 'Pokyny k daňovému přiznání',
    taxInstructionsTitle: 'Pokyny k podání daňového přiznání',
    taxInstructionsSubtitle: 'Jak použít vypočtené hodnoty v českém daňovém přiznání (DAP)',
    taxFormSection: 'Část formuláře',
    taxFormRow: 'Řádek / Pole',
    taxDescription: 'Popis',
    taxValue: 'Vaše hodnota (CZK)',
    taxNotes: 'Poznámky',
    taxSectionEmployment: 'Pokyny k formuláři',
    taxSectionDividends: 'Příjmy z dividend',
    taxSectionAttachments: 'Přílohy',
    taxSectionSummary: 'Souhrn',
    taxRow31: 'Řádek 31',
    taxRow31Desc: 'Hrubé příjmy ze zaměstnání (COI + akcie/ESPP)',
    taxRow31Note: 'COI ř.1 + příjmy z akcií/ESPP. Pokud bylo nahráno COI, hodnota se vypočítá automaticky.',
    taxRow31AutoPrefix: 'Automaticky: ',
    taxRow31AutoCoi: 'COI ř.1',
    taxRow31AutoStocks: 'Příjmy z akcií/ESPP',
    taxRow401a: 'Řádek 401a / 406 / 411',
    taxRow401aDesc: 'Dividendové příjmy (CZK) – při použití přílohy 4 (samostatný základ daně)',
    taxRow401aDescWithCrypto: 'Dividendové příjmy + příjmy z kryptoměn (odměny) (CZK) – při použití přílohy 4 (samostatný základ daně)',
    taxRow401aNote: '',
    taxRow401aNotWithCrypto: 'Automaticky: dividendy + příjmy z kryptoměn',
    taxRow36: 'Řádek 36',
    taxRow36Desc: 'Přepište z řádku 34. Pokud nemáte jiné příjmy, přepište také na řádky 42 a 45.',
    taxRow40: 'Řádek 40',
    taxRow40Desc: 'Čistý zisk z prodeje kryptoměn a akcií za poslední 3 roky',
    taxRow84: 'Řádek 84',
    taxRow84Desc: 'Řádek 6 z COI',
    taxDivOption: 'Zvolte JEDNU z níže uvedených možností pro dividendové příjmy:',
    taxDivOptionA: 'Možnost A: Příloha 3 (Zápočet daně zaplacené v zahraničí)',
    taxDivOptionB: 'Možnost B: Příloha 4 (Samostatný základ daně) – DOPORUČENO',
    taxRow321: 'Řádek 321',
    taxRow321Desc: 'Dividendové příjmy (CZK) – pouze při použití přílohy 3',
    taxRow323: 'Řádek 323',
    taxRow323Desc: 'Srážková daň (CZK) – pouze při použití přílohy 3',
    taxRow38: 'Řádek 38',
    taxRow38Desc: 'Součet kapitálových příjmů (dividendy) – pouze při použití přílohy 3',
    taxRow401: 'Řádek 401 / 406 / 411',
    taxRow401Desc: 'Dividendové příjmy (CZK) – při použití přílohy 4 (samostatný základ daně)',
    taxRow412: 'Řádek 412',
    taxRow412Desc: 'Srážková daň (CZK) – při použití přílohy 4 (samostatný základ daně)',
    taxAtt2Title: 'Příloha 2',
    taxAtt3Title: 'Příloha 3 – Zamezení dvojího zdanění',
    taxAtt3Col1: 'Sloupec 1: Zahraniční subjekt (např. Microsoft US)',
    taxAtt3Col2: 'Sloupec 2: Zdrojová země (USA)',
    taxAtt3Col3: 'Sloupec 3: Daň zaplacená v zahraničí (cizí měna)',
    taxAtt3Col4: 'Sloupec 4: Daň zaplacená v zahraničí (CZK)',
    taxAtt3Col5: 'Sloupec 5: Příjmy zdaněné v zahraničí (CZK)',
    taxAtt4Title: 'Příloha 4 – Samostatný základ daně z dividend',
    taxRow207: 'Řádek 207',
    taxRow207Desc: 'Celkové výnosy (CZK)',
    taxRow208: 'Řádek 208',
    taxRow208Desc: 'Celkové pořizovací náklady (CZK)',
    taxRow209: 'Řádek 209',
    taxRow209Desc: 'Čistý kapitálový zisk (CZK)',
    taxMethodNote: 'Pro poplatníky, kteří nevedou účetnictví, tento sešit přepočítává částky v USD/EUR za každé zdaňovací období s nastaveným nenulovým kurzem ročním jednotným kurzem podle § 38 zákona o daních z příjmů. V rámci takového zdaňovacího období jej nekombinujte s denními kurzy ČNB.',
    taxMultiYearNote: 'Tento sešit zahrnuje více zdaňovacích období. Daňové přiznání se podává za každé období samostatně, proto jsou hodnoty řádků přiznání záměrně vynechány. Pro hodnoty přenositelné do přiznání vyberte pouze jedno zdaňovací období.',
    taxYearSourceLabel: 'Oficiální pokyn ke kurzu podle zdaňovacího období:',
    taxYearRateUnavailableTemplate: '{year}: kurz není k dispozici — částky v CZK jsou pro toto období 0. Sešit v tomto stavu nepodávejte.',
    taxYearInstructionMissingTemplate: '{year}: oficiální pokyn GFŘ není evidován — před podáním přiznání ověřte roční jednotný kurz pro toto období.',
    taxYearNoConversionTemplate: '{year}: nebyl použit přepočet cizí měny. Částky z nahraných zdrojů jsou považovány za CZK; před podáním je ověřte podle zdrojových výpisů.',
    taxFormUrl: 'https://www.daneelektronicky.cz/',
};

/**
 * @param {*} input
 * @return {xl.Workbook} Workbook
 */
const generate = (input) => {
    validateEsppGains(input.esppStocks);

    const wb = new xl.Workbook();

    const en_ws = wb.addWorksheet(EN.sheet, WORKSHEET_OPTIONS);
    input.inputs.exchangeRateKind = 'fixed';
    const { summaryRefs: enSummaryRefs, yearExchangeRateRows: enYearExchangeRateRows } = populateWorksheet(en_ws, input, EN);

    // const en_custom_ws = wb.addWorksheet(EN.sheetCustomExchangeRate, WORKSHEET_OPTIONS);
    // input.inputs.exchangeRateKind = 'variable';
    // populateWorksheet(en_custom_ws, input, EN);

    const cz_ws = wb.addWorksheet(CZ.sheet, WORKSHEET_OPTIONS);
    input.inputs.exchangeRateKind = 'fixed';
    const { summaryRefs: czSummaryRefs } = populateWorksheet(cz_ws, input, CZ);

    // const cz_custom_ws = wb.addWorksheet(CZ.sheetCustomExchangeRate, WORKSHEET_OPTIONS);
    // input.inputs.exchangeRateKind = 'variable';
    // populateWorksheet(cz_custom_ws, input, CZ);

    let netCapGainCzkRef = null;
    let totalIncomeCzkRef = null;
    let totalProceedsCzkRef = null;
    let totalAcquisitionCostCzkRef = null;
    let hasPositiveNetCapGain = false;
    let hasShortTermCryptoActivity = false;
    if (input.crypto && (
        (input.crypto.transactions && input.crypto.transactions.length > 0) ||
        (input.crypto.incomeTransactions && input.crypto.incomeTransactions.length > 0)
    )) {
        const crypto_ws = wb.addWorksheet('Crypto Gains', WORKSHEET_OPTIONS);
        ({
            netCapGainCzkRef,
            totalIncomeCzkRef,
            totalProceedsCzkRef,
            totalAcquisitionCostCzkRef,
            hasPositiveNetCapGain,
            hasShortTermCryptoActivity,
        } = populateCryptoCapitalGainsSheet(crypto_ws, input, enYearExchangeRateRows));
    }

    const instructions_ws = wb.addWorksheet(EN.taxInstructionsSheet, INSTRUCTIONS_WORKSHEET_OPTIONS);
    populateTaxInstructionsSheet(instructions_ws, input, EN, enSummaryRefs, netCapGainCzkRef, totalIncomeCzkRef, totalProceedsCzkRef, totalAcquisitionCostCzkRef, hasPositiveNetCapGain, hasShortTermCryptoActivity);

    const cz_instructions_ws = wb.addWorksheet(CZ.taxInstructionsSheet, INSTRUCTIONS_WORKSHEET_OPTIONS);
    populateTaxInstructionsSheet(cz_instructions_ws, input, CZ, czSummaryRefs, netCapGainCzkRef, totalIncomeCzkRef, totalProceedsCzkRef, totalAcquisitionCostCzkRef, hasPositiveNetCapGain, hasShortTermCryptoActivity);

    return wb;
}

const populateWorksheet = (ws, input, locale) => {
    let rowCursor = 1;

    // Inputs: per-year exchange rates
    ws.cell(rowCursor + 0, 1).string(locale.inputs).style(TITLE);

    const exchangeRatesForYears = input.inputs.exchangeRatesForYears || {};
    const years = Object.keys(exchangeRatesForYears).sort();
    const hasEurEntries = input.inputs.hasEurEntries !== undefined ? input.inputs.hasEurEntries : true;

    // Map: year -> { usdRow, eurRow } for cell references later. A year only gets the rate rows
    // it actually converts with: a crypto-only year gets EUR, a Degiro/COI-only year gets none.
    const yearExchangeRateRows = {};
    let rateRowOffset = 1;
    years.forEach(year => {
        const rates = exchangeRatesForYears[year];
        const { needsUsd, needsEur } = currencyNeedsForYear(rates, hasEurEntries);

        let usdRow = null;
        if (needsUsd) {
            usdRow = rowCursor + rateRowOffset;
            ws.cell(usdRow, 1).string(`${locale.exchangeRateUSDCZK} (${year})`);
            if (input.inputs.exchangeRateKind === 'fixed') {
                if (rates.usdCzk === 0) {
                    ws.cell(usdRow, 2).number(0).style({ ...CZK, ...WARNING });
                } else {
                    ws.cell(usdRow, 2).number(rates.usdCzk).style(CZK);
                }
            } else {
                ws.cell(usdRow, 2).string(input.inputs.exchangeRateKind);
            }
            rateRowOffset += 1;
        }

        let eurRow = null;
        if (needsEur) {
            eurRow = rowCursor + rateRowOffset;
            ws.cell(eurRow, 1).string(`${locale.exchangeRateEURCZK} (${year})`);
            if (input.inputs.exchangeRateKind === 'fixed') {
                if (rates.eurCzk === 0) {
                    ws.cell(eurRow, 2).number(0).style({ ...CZK, ...WARNING });
                } else {
                    ws.cell(eurRow, 2).number(rates.eurCzk).style(CZK);
                }
            } else {
                ws.cell(eurRow, 2).string(input.inputs.exchangeRateKind);
            }
            rateRowOffset += 1;
        }
        yearExchangeRateRows[year] = {
            usdRow,
            eurRow,
            usdUsable: !needsUsd || isUsableExchangeRate(rates.usdCzk),
            eurUsable: !needsEur || isUsableExchangeRate(rates.eurCzk),
        };
    });

    // If no years configured (backward compat), write a single generic row
    if (years.length === 0) {
        ws.cell(rowCursor + 1, 1).string(locale.exchangeRateUSDCZK);
        const usdRate = input.inputs.exchangeRate || 0;
        ws.cell(rowCursor + 1, 2).number(usdRate).style(CZK);
        rateRowOffset = 2;
        if (hasEurEntries) {
            ws.cell(rowCursor + 2, 1).string(locale.exchangeRateEURCZK);
            const eurRate = input.inputs.exchangeRateEur || 0;
            ws.cell(rowCursor + 2, 2).number(eurRate).style(CZK);
            yearExchangeRateRows['_default'] = {
                usdRow: rowCursor + 1,
                eurRow: rowCursor + 2,
                usdUsable: isUsableExchangeRate(usdRate),
                eurUsable: isUsableExchangeRate(eurRate),
            };
            rateRowOffset = 3;
        } else {
            yearExchangeRateRows['_default'] = {
                usdRow: rowCursor + 1,
                eurRow: null,
                usdUsable: isUsableExchangeRate(usdRate),
                eurUsable: false,
            };
        }
    }

    // Helper: USD-CZK rate cell ref for an entry, or null when the entry's year has no USD rate
    // row (a year whose data needs no USD conversion, or a year with no rate row at all). Callers
    // must not invent a rate: a missing row means the amount cannot be converted and is written
    // as a flagged 0 instead. Only the entry's own year — or the legacy single-rate `_default`
    // block written when no years are configured — may ever be used; borrowing another year's
    // rate would silently misstate the amount.
    const usdRateRefForEntry = (dateString) => {
        const year = getYearFromDate(dateString);
        const yearRows = (year && yearExchangeRateRows[year]) || yearExchangeRateRows['_default'];
        if (!yearRows || !yearRows.usdRow || !yearRows.usdUsable) {
            return null;
        }
        return xl.getExcelCellRef(yearRows.usdRow, 2);
    };

    // Same rule for EUR: exact tax year, or the legacy `_default` block. Never another year.
    const eurRateRefForYear = (year) => {
        const yearRows = (year && yearExchangeRateRows[year]) || yearExchangeRateRows['_default'];
        if (!yearRows || !yearRows.eurRow || !yearRows.eurUsable) {
            return null;
        }
        return xl.getExcelCellRef(yearRows.eurRow, 2);
    };

    // Writes `amountRef` converted to CZK with the entry year's USD rate, or a flagged 0 when
    // that year carries no USD rate at all.
    const writeUsdConvertedCell = (row, col, amountRef, dateString) => {
        const exchangeRate = usdRateRefForEntry(dateString);
        if (exchangeRate) {
            ws.cell(row, col).formula(`${amountRef}*${exchangeRate}`).style(CZK);
        } else {
            ws.cell(row, col).number(0).style({ ...CZK, ...WARNING });
        }
    };

    // Stocks
    rowCursor = rowCursor + rateRowOffset + SKIP_ROW;
    ws.cell(rowCursor + 0, 1).string(locale.stocksReceived).style(TITLE);
    if (input.stocks.length > 0) {
        ws.cell(rowCursor + 0, 1).string(`${locale.stocksReceived} (${input.stocks[0].source})`).style(TITLE);
    }
    ws.cell(rowCursor + 1, 1).string(locale.date).style(HEADER);
    ws.cell(rowCursor + 1, 2).string(locale.pricePerUnitUSD).style(HEADER);
    ws.cell(rowCursor + 1, 3).string(locale.priceUSD).style(HEADER);
    ws.cell(rowCursor + 1, 4).string(locale.amount).style(HEADER);
    ws.cell(rowCursor + 1, 5).string(locale.priceCZK).style(HEADER);

    rowCursor += SKIP_HEADER;
    input.stocks.sort(compareDates).forEach((s, i) => {
        ws.cell(rowCursor + i, 1).string(s.date);
        const style = isCzkDenominatedSource(s.source) ? CZK : USD;
        ws.cell(rowCursor + i, 2).number(s.pricePerUnit).style(style);
        ws.cell(rowCursor + i, 3).number(s.price).style(style);
        ws.cell(rowCursor + i, 4).number(s.amount);

        const price = xl.getExcelCellRef(rowCursor + i, 3);
        if (isCzkDenominatedSource(s.source)) {
            ws.cell(rowCursor + i, 5).formula(`${price}`).style(CZK);
        } else {
            writeUsdConvertedCell(rowCursor + i, 5, price, s.date);
        }
    });

    ws.cell(rowCursor + input.stocks.length, 1).string(locale.total).style(YELLOW_TITLE);
    ws.cell(rowCursor + input.stocks.length, 2).style(YELLOW);
    ws.cell(rowCursor + input.stocks.length, 3).style(YELLOW);
    ws.cell(rowCursor + input.stocks.length, 4  ).style(YELLOW);
    const stockPriceBegin = xl.getExcelCellRef(rowCursor, 5);
    const stockPriceEnd = xl.getExcelCellRef(rowCursor + input.stocks.length - 1, 5);
    ws.cell(rowCursor + input.stocks.length, 5).formula(`SUM(${stockPriceBegin}:${stockPriceEnd})`).style(YELLOW_CZK);
    const stockPriceSumCzk = xl.getExcelCellRef(rowCursor + input.stocks.length, 5);


    // Stock dividends
    rowCursor += input.stocks.length + SKIP_ROW;
    ws.cell(rowCursor + 0, 1).string(locale.dividendsReceived).style(TITLE);
    ws.cell(rowCursor + 1, 1).string(locale.date).style(HEADER);
    ws.cell(rowCursor + 1, 2).string(locale.source).style(HEADER);
    ws.cell(rowCursor + 1, 3).string(locale.dividendsUSD).style(HEADER);
    ws.cell(rowCursor + 1, 4).string(locale.dividendsCZK).style(HEADER);
    ws.cell(rowCursor + 1, 5).string(locale.taxUSD).style(HEADER);
    ws.cell(rowCursor + 1, 6).string(locale.taxCZK).style(HEADER);

    rowCursor += SKIP_HEADER;
    input.dividends.sort(compareDates).forEach((d, i) => {
        ws.cell(rowCursor + i, 1).string(d.date);
        ws.cell(rowCursor + i, 2).string(d.source || '');
        const style = isCzkDenominatedSource(d.source) ? CZK : USD;
        ws.cell(rowCursor + i, 3).number(d.amount).style(style);
        const dividends = xl.getExcelCellRef(rowCursor + i, 3);
        ws.cell(rowCursor + i, 5).number(d.tax).style(style);
        const tax = xl.getExcelCellRef(rowCursor + i, 5);
        if (isCzkDenominatedSource(d.source)) {
            ws.cell(rowCursor + i, 4).formula(`${dividends}`).style(CZK);
            ws.cell(rowCursor + i, 6).formula(`${tax}`).style(CZK);
        } else {
            writeUsdConvertedCell(rowCursor + i, 4, dividends, d.date);
            writeUsdConvertedCell(rowCursor + i, 6, tax, d.date);
        }
    });

    ws.cell(rowCursor + input.dividends.length, 1).string(locale.total).style(YELLOW_TITLE);
    ws.cell(rowCursor + input.dividends.length, 2).style(YELLOW);
    ws.cell(rowCursor + input.dividends.length, 3).style(YELLOW);
    const dividendsBegin = xl.getExcelCellRef(rowCursor, 4);
    const dividendsEnd = xl.getExcelCellRef(rowCursor + input.dividends.length - 1, 4);
    ws.cell(rowCursor + input.dividends.length, 4).formula(`SUM(${dividendsBegin}:${dividendsEnd})`).style(YELLOW_CZK);
    const dividendsPriceCzk = xl.getExcelCellRef(rowCursor + input.dividends.length, 4);
    ws.cell(rowCursor + input.dividends.length, 5).style(YELLOW);
    const dividendsTaxBegin = xl.getExcelCellRef(rowCursor, 6);
    const dividendsTaxEnd = xl.getExcelCellRef(rowCursor + input.dividends.length - 1, 6);
    ws.cell(rowCursor + input.dividends.length, 6).formula(`SUM(${dividendsTaxBegin}:${dividendsTaxEnd})`).style(YELLOW_CZK);
    const dividendsTaxCzk = xl.getExcelCellRef(rowCursor + input.dividends.length, 6);


    // ESPP
    rowCursor += input.dividends.length + 1 + SKIP_ROW;
    let esppGainSumCzk;
    if (input.esppStocks && input.esppStocks.length) {
        ws.cell(rowCursor + 0, 1).string(`${locale.esppStocks} (${input.esppStocks[0].source})`).style(TITLE);
        ws.cell(rowCursor + 1, 1).string(locale.date).style(HEADER);
        ws.cell(rowCursor + 1, 2).string(locale.pricePerUnitUSD).style(HEADER);
        ws.cell(rowCursor + 1, 3).string(locale.priceUSD).style(HEADER);
        ws.cell(rowCursor + 1, 4).string(locale.amount).style(HEADER);
        ws.cell(rowCursor + 1, 5).string(locale.priceCZK).style(HEADER);
        ws.cell(rowCursor + 1, 6).string(locale.gainUSD).style(HEADER);
        ws.cell(rowCursor + 1, 7).string(locale.gainCZK).style(HEADER);

        rowCursor += SKIP_HEADER;
        input.esppStocks.sort(compareDates).forEach((s, i) => {
            ws.cell(rowCursor + i, 1).string(s.date);
            const style = isCzkDenominatedSource(s.source) ? CZK : USD;
            ws.cell(rowCursor + i, 2).number(s.pricePerUnit).style(style);
            ws.cell(rowCursor + i, 3).number(s.price).style(style);
            ws.cell(rowCursor + i, 4).number(s.amount);

            const price = xl.getExcelCellRef(rowCursor + i, 3);
            if (isCzkDenominatedSource(s.source)) {
                ws.cell(rowCursor + i, 5).formula(`${price}`).style(CZK);
            } else {
                writeUsdConvertedCell(rowCursor + i, 5, price, s.date);
            }

            // Gain from Purchase (directly from Fidelity statement)
            const gain = s.gainFromPurchase;
            ws.cell(rowCursor + i, 6).number(gain).style(style);
            if (isCzkDenominatedSource(s.source)) {
                ws.cell(rowCursor + i, 7).number(gain).style(CZK);
            } else {
                const gainCell = xl.getExcelCellRef(rowCursor + i, 6);
                writeUsdConvertedCell(rowCursor + i, 7, gainCell, s.date);
            }
        });

        ws.cell(rowCursor + input.esppStocks.length, 1).string(locale.total).style(YELLOW_TITLE);
        ws.cell(rowCursor + input.esppStocks.length, 2).style(YELLOW);
        ws.cell(rowCursor + input.esppStocks.length, 3).style(YELLOW);
        ws.cell(rowCursor + input.esppStocks.length, 4).style(YELLOW);
        const esppStockPriceBegin = xl.getExcelCellRef(rowCursor, 5);
        const esppStockPriceEnd = xl.getExcelCellRef(rowCursor + input.esppStocks.length - 1, 5);
        ws.cell(rowCursor + input.esppStocks.length, 5).formula(`SUM(${esppStockPriceBegin}:${esppStockPriceEnd})`).style(YELLOW_CZK);

        const esppGainBegin = xl.getExcelCellRef(rowCursor, 7);
        const esppGainEnd = xl.getExcelCellRef(rowCursor + input.esppStocks.length - 1, 7);
        ws.cell(rowCursor + input.esppStocks.length, 6).style(YELLOW);
        ws.cell(rowCursor + input.esppStocks.length, 7).formula(`SUM(${esppGainBegin}:${esppGainEnd})`).style(YELLOW_CZK);
        esppGainSumCzk = xl.getExcelCellRef(rowCursor + input.esppStocks.length, 7);

        rowCursor += input.esppStocks.length + SKIP_ROW;
    }


    ws.cell(rowCursor + 0, 1).string(locale.overallStocksCZK).style(BLUE_TITLE);
    ws.cell(rowCursor + 0, 2).formula(esppGainSumCzk
        ? `${stockPriceSumCzk}+${esppGainSumCzk}`
        : `${stockPriceSumCzk}`
    ).style(BLUE_CZK);
    ws.cell(rowCursor + 1, 1).string(locale.overallDividendsCZK).style(BLUE_TITLE);
    ws.cell(rowCursor + 1, 2).formula(`${dividendsPriceCzk}`).style(BLUE_CZK);
    ws.cell(rowCursor + 2, 1).string(locale.overallTaxCZK).style(BLUE_TITLE);
    ws.cell(rowCursor + 2, 2).formula(`${dividendsTaxCzk}`).style(BLUE_CZK);

    // Track summary cell references for cross-sheet formulas
    const summaryRefs = {
        overallStocksCzk: xl.getExcelCellRef(rowCursor + 0, 2),
        overallDividendsCzk: xl.getExcelCellRef(rowCursor + 1, 2),
        overallTaxCzk: xl.getExcelCellRef(rowCursor + 2, 2),
        coiGrossIncome: null,
        coiTaxBase: null,
        coiTaxAdvanceFromIncome: null,
        coiTotalTaxAdvance: null,
        coiTaxBonuses: null,
        coiEmployerContributions: null,
    };
    rowCursor += 2; // advance to last summary row (overallTaxCZK)

    // Cryptocurrency sections
    const cryptoIncomeTxs = (input.crypto && input.crypto.incomeTransactions) || [];
    const cryptoTxs = (input.crypto && input.crypto.transactions) || [];
    if (cryptoIncomeTxs.length > 0 || cryptoTxs.length > 0) {
        rowCursor += 1 + SKIP_ROW;
        let lastCryptoSectionEndRow = rowCursor - 1;

        if (cryptoIncomeTxs.length > 0) {
            // One row per tax year: each year's EUR total is converted with that year's own § 38
            // unified rate. Adding the years together first and multiplying by a single rate would
            // misstate every year but one.
            const incomeEurByYear = sumEurByYear(cryptoIncomeTxs, tx => tx.date, tx => tx.value);
            const incomeYears = sortYearKeys(incomeEurByYear.keys());
            const sectionStartRow = rowCursor;

            ws.cell(sectionStartRow, 1).string(`${locale.cryptoIncomeSection} (${locale.seeCryptoGainsPage})`).style(TITLE);
            ws.cell(sectionStartRow + 1, 1).string(locale.date).style(HEADER);
            ws.cell(sectionStartRow + 1, 2).string(locale.cryptoIncomeEUR).style(HEADER);
            ws.cell(sectionStartRow + 1, 3).string(locale.cryptoIncomeCZK).style(HEADER);

            incomeYears.forEach((year, i) => {
                const r = sectionStartRow + 2 + i;
                ws.cell(r, 1).string(year ? `12-31-${year}` : '');
                ws.cell(r, 2).number(incomeEurByYear.get(year)).style(EUR);
                const yearEurCell = xl.getExcelCellRef(r, 2);
                const eurCzkRef = eurRateRefForYear(year);
                if (eurCzkRef) {
                    ws.cell(r, 3).formula(`${yearEurCell}*${eurCzkRef}`).style(CZK);
                } else {
                    ws.cell(r, 3).number(0).style({ ...CZK, ...WARNING });
                }
            });

            lastCryptoSectionEndRow = sectionStartRow + 1 + incomeYears.length;
        }

        if (cryptoTxs.length > 0) {
            const MS_PER_YEAR = 365.25 * 24 * 60 * 60 * 1000;
            const shortTermTxs = cryptoTxs
                .filter(tx => (parseMDY(tx.dateSold) - parseMDY(tx.dateAcquired)) / MS_PER_YEAR < 3);
            const netCapGainEurByYear = sumEurByYear(
                shortTermTxs,
                tx => tx.dateSold,
                tx => (tx.proceeds || 0) - (tx.cost || 0)
            );
            const capGainYears = sortYearKeys(netCapGainEurByYear.keys());

            if (capGainYears.length > 0) {
                const capGainStartRow = cryptoIncomeTxs.length > 0
                    ? lastCryptoSectionEndRow + 2
                    : rowCursor;

                ws.cell(capGainStartRow, 1).string(`${locale.cryptoCapGainSection} (${locale.seeCryptoGainsPage})`).style(TITLE);

                ws.cell(capGainStartRow + 1, 1).string(locale.date).style(HEADER);
                ws.cell(capGainStartRow + 1, 2).string(locale.cryptoCapGainEUR).style(HEADER);
                ws.cell(capGainStartRow + 1, 3).string(locale.cryptoCapGainCZK).style(HEADER);

                capGainYears.forEach((year, i) => {
                    const r = capGainStartRow + 2 + i;
                    ws.cell(r, 1).string(year ? `12-31-${year}` : '');
                    ws.cell(r, 2).number(Math.max(netCapGainEurByYear.get(year), 0)).style(EUR);
                    const yearEurCell = xl.getExcelCellRef(r, 2);
                    const capGainEurCzkRef = eurRateRefForYear(year);
                    if (capGainEurCzkRef) {
                        ws.cell(r, 3).formula(`${yearEurCell}*${capGainEurCzkRef}`).style(CZK);
                    } else {
                        ws.cell(r, 3).number(0).style({ ...CZK, ...WARNING });
                    }
                });

                lastCryptoSectionEndRow = capGainStartRow + 1 + capGainYears.length;
            }
        }

        rowCursor = lastCryptoSectionEndRow; // advance past the last crypto row
    }

    // COI Section (if COI data is available)
    if (input.coi) {
        rowCursor += 1 + SKIP_ROW;
        ws.cell(rowCursor, 1).string(locale.coiSection).style(BLUE_TITLE);
        ws.cell(rowCursor, 2).style(BLUE);
        ws.cell(rowCursor, 3).style(BLUE);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiEmployer);
        ws.cell(rowCursor, 2).string(input.coi.employer || '');
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiYear);
        ws.cell(rowCursor, 2).string(input.coi.year || '');
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiMonths);
        ws.cell(rowCursor, 2).string(input.coi.months || '');
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiGrossIncome).style(TITLE);
        ws.cell(rowCursor, 2).number(input.coi.grossIncome).style(CZK);
        summaryRefs.coiGrossIncome = xl.getExcelCellRef(rowCursor, 2);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiIncomePaid);
        ws.cell(rowCursor, 2).number(input.coi.incomePaid).style(CZK);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiBackpay);
        ws.cell(rowCursor, 2).number(input.coi.backpay).style(CZK);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiTaxBase);
        ws.cell(rowCursor, 2).number(input.coi.taxBase).style(CZK);
        summaryRefs.coiTaxBase = xl.getExcelCellRef(rowCursor, 2);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiTaxAdvanceFromIncome);
        ws.cell(rowCursor, 2).number(input.coi.taxAdvanceFromIncome).style(CZK);
        summaryRefs.coiTaxAdvanceFromIncome = xl.getExcelCellRef(rowCursor, 2);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiTaxAdvanceFromBackpay);
        ws.cell(rowCursor, 2).number(input.coi.taxAdvanceFromBackpay).style(CZK);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiTaxAdvance).style(YELLOW_TITLE);
        ws.cell(rowCursor, 2).number(input.coi.totalTaxAdvance).style(YELLOW_CZK);
        summaryRefs.coiTotalTaxAdvance = xl.getExcelCellRef(rowCursor, 2);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiTaxBonuses);
        ws.cell(rowCursor, 2).number(input.coi.taxBonuses).style(CZK);
        summaryRefs.coiTaxBonuses = xl.getExcelCellRef(rowCursor, 2);
        rowCursor += 1;

        ws.cell(rowCursor, 1).string(locale.coiEmployerContributions);
        ws.cell(rowCursor, 2).number(input.coi.employerContributions).style(CZK);
        summaryRefs.coiEmployerContributions = xl.getExcelCellRef(rowCursor, 2);
    }

    return { summaryRefs, yearExchangeRateRows };
}

const populateTaxInstructionsSheet = (ws, input, locale, summaryRefs, netCapGainCzkRef, totalIncomeCzkRef, totalProceedsCzkRef, totalAcquisitionCostCzkRef, hasPositiveNetCapGain, hasShortTermCryptoActivity) => {
    let row = 1;

    // Cross-sheet formula helper: references cells on the data sheet for this locale
    const enRef = (cellRef) => `'${locale.sheet}'!${cellRef}`;
    const refs = summaryRefs;
    const hasCoi = !!input.coi;

    // Column widths
    ws.column(1).setWidth(22);
    ws.column(2).setWidth(28);
    ws.column(3).setWidth(55);
    ws.column(4).setWidth(22);
    ws.column(5).setWidth(65);

    // § 38 conversion method note: for taxpayers who do not keep accounting, every tax year with a
    // configured non-zero rate is converted with that year's annual unified exchange rate
    // (jednotný kurz), never the daily ČNB rate, so the two must not be mixed within such a year.
    ws.cell(row, 1).string(locale.taxMethodNote).style({ font: { italic: true } });
    row += 1;

    // Per tax year: the official GFŘ instruction that published the unified rate, or — when the
    // workbook cannot honestly cite one — what the taxpayer has to do before filing.
    const exchangeRatesForYears = (input.inputs && input.inputs.exchangeRatesForYears) || {};
    const configuredYears = Object.keys(exchangeRatesForYears).sort();
    const workbookYears = configuredYears.length > 0 ? configuredYears : getInputTaxYears(input);
    const hasEurEntries = input.inputs && input.inputs.hasEurEntries !== undefined
        ? input.inputs.hasEurEntries
        : true;
    // A Czech return is filed per tax year. Multi-year workbooks keep their source data, but omit
    // filing-row values so no cross-year aggregate can be copied into a return.
    if (workbookYears.length > 1) {
        ws.cell(row, 1).string(locale.taxMultiYearNote).style({ font: { italic: true } });
        row += 1;
    }

    if (configuredYears.length > 0) {
        ws.cell(row, 1).string(locale.taxYearSourceLabel).style({ font: { bold: true } });
        row += 1;
        configuredYears.forEach((year) => {
            const rates = exchangeRatesForYears[year] || {};
            const instruction = typeof rates.gfrInstruction === 'string' ? rates.gfrInstruction.trim() : '';
            // Only the currencies this year's data actually converts may decide its verdict: a
            // crypto-only year is not unusable because the USD rate is missing, and a
            // Degiro/COI-only year converts nothing, so no instruction applies to it at all.
            const { needsUsd, needsEur } = currencyNeedsForYear(rates, hasEurEntries);
            const requiredRatesUsable = (!needsUsd || isUsableExchangeRate(rates.usdCzk))
                && (!needsEur || isUsableExchangeRate(rates.eurCzk));

            if (!needsUsd && !needsEur) {
                ws.cell(row, 1).string(locale.taxYearNoConversionTemplate.replace('{year}', year));
            } else if (!requiredRatesUsable) {
                ws.cell(row, 1).string(locale.taxYearRateUnavailableTemplate.replace('{year}', year)).style(WARNING);
            } else if (instruction !== '') {
                ws.cell(row, 1).string(`${year}: ${instruction}`);
            } else {
                ws.cell(row, 1).string(locale.taxYearInstructionMissingTemplate.replace('{year}', year)).style(WARNING);
            }
            row += 1;
        });
    }
    row += 1;

    if (workbookYears.length > 1) {
        return;
    }

    // Table headers
    const headerStyle = { ...HEADER, ...TITLE, ...LIGHT_GRAY };
    ws.cell(row, 1).string(locale.taxFormSection).style(headerStyle);
    ws.cell(row, 2).string(locale.taxFormRow).style(headerStyle);
    ws.cell(row, 3).string(locale.taxDescription).style(headerStyle);
    ws.cell(row, 4).string(locale.taxValue).style(headerStyle);
    ws.cell(row, 5).string(locale.taxNotes).style(headerStyle);
    row += 1;

    // === SECTION: Employment Income ===
    ws.cell(row, 1).string(locale.taxSectionEmployment).style(BLUE_TITLE);
    ws.cell(row, 2).style(BLUE);
    ws.cell(row, 3).style(BLUE);
    ws.cell(row, 4).style(BLUE);
    ws.cell(row, 5).style(BLUE);
    row += 1;

    // Row 31
    const hasCryptoIncome = !!totalIncomeCzkRef;
    const row31Parts = [];
    if (hasCoi) row31Parts.push(enRef(refs.coiGrossIncome));
    row31Parts.push(enRef(refs.overallStocksCzk));
    const row31Note = hasCoi
        ? `${locale.taxRow31AutoPrefix}${[hasCoi && locale.taxRow31AutoCoi, locale.taxRow31AutoStocks].filter(Boolean).join(' + ')}`
        : locale.taxRow31Note;
    ws.cell(row, 1).string('');
    ws.cell(row, 2).string(locale.taxRow31).style(TITLE);
    ws.cell(row, 3).string(locale.taxRow31Desc);
    ws.cell(row, 4).formula(`ROUND(${row31Parts.join('+')},2)`).style(GREEN_PLAIN_NUMBER);
    ws.cell(row, 5).string(row31Note);
    row += 1;

    // Row 40 — the § 10 partial tax base, which can never be negative: only tax years that ended
    // in a net gain reach it, and a year without one simply has no row to fill in.
    if (netCapGainCzkRef && hasPositiveNetCapGain) {
        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow40).style(TITLE);
        ws.cell(row, 3).string(locale.taxRow40Desc);
        ws.cell(row, 4).formula(`ROUND('Crypto Gains'!${netCapGainCzkRef},2)`).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string('');
        row += 1;
    }

    // Row 84
    if (summaryRefs.coiTaxAdvanceFromIncome) {
        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow84).style(TITLE);
        ws.cell(row, 3).string(locale.taxRow84Desc);
        ws.cell(row, 4).formula(`${enRef(summaryRefs.coiTaxAdvanceFromIncome)}`).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string('');
        row += 1;
    }

    row += 2;

    // === SECTION: Dividend Income ===
    ws.cell(row, 1).string(locale.taxSectionDividends).style(BLUE_TITLE);
    ws.cell(row, 2).style(BLUE);
    ws.cell(row, 3).style(BLUE);
    ws.cell(row, 4).style(BLUE);
    ws.cell(row, 5).style(BLUE);
    row += 1;

    // Attachment 4
    ws.cell(row, 1).string(locale.taxAtt4Title).style(GREEN_TITLE);
    ws.cell(row, 2).style(GREEN);
    ws.cell(row, 3).style(GREEN);
    ws.cell(row, 4).style(GREEN);
    ws.cell(row, 5).style(GREEN);
    row += 1;

    // Row 401a (dividends + optional crypto rewards)
    {
        const dividendsRef = enRef(refs.overallDividendsCzk);
        const row401aFormula = hasCryptoIncome
            ? `ROUND(${dividendsRef}+'Crypto Gains'!${totalIncomeCzkRef},2)`
            : `ROUND(${dividendsRef},2)`;
        const row401aDesc = hasCryptoIncome ? locale.taxRow401aDescWithCrypto : locale.taxRow401aDesc;
        const row401aNote = hasCryptoIncome ? locale.taxRow401aNotWithCrypto : locale.taxRow401aNote;
        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow401a).style(TITLE);
        ws.cell(row, 3).string(row401aDesc);
        ws.cell(row, 4).formula(row401aFormula).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string(row401aNote);
        row += 1;
    }

    // Row 412
    ws.cell(row, 1).string('');
    ws.cell(row, 2).string(locale.taxRow412).style(TITLE);
    ws.cell(row, 3).string(locale.taxRow412Desc);
    ws.cell(row, 4).formula(`ROUND(${enRef(refs.overallTaxCzk)},2)`).style(GREEN_PLAIN_NUMBER);
    ws.cell(row, 5).string('');
    row += 2;

    // === SECTION: Attachment 2 (crypto capital gains) ===
    if (hasShortTermCryptoActivity) {
        const cgRef = (ref) => `'Crypto Gains'!${ref}`;

        ws.cell(row, 1).string(locale.taxAtt2Title).style(BLUE_TITLE);
        ws.cell(row, 2).style(BLUE);
        ws.cell(row, 3).style(BLUE);
        ws.cell(row, 4).style(BLUE);
        ws.cell(row, 5).style(BLUE);
        row += 1;

        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow207).style(TITLE);
        ws.cell(row, 3).string(locale.taxRow207Desc);
        ws.cell(row, 4).formula(`ROUND(${cgRef(totalProceedsCzkRef)},2)`).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string('');
        row += 1;

        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow208).style(TITLE);
        ws.cell(row, 3).string(locale.taxRow208Desc);
        ws.cell(row, 4).formula(`ROUND(${cgRef(totalAcquisitionCostCzkRef)},2)`).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string('');
        row += 1;

        ws.cell(row, 1).string('');
        ws.cell(row, 2).string(locale.taxRow209).style(TITLE);
        ws.cell(row, 3).string(locale.taxRow209Desc);
        ws.cell(row, 4).formula(`ROUND(${cgRef(netCapGainCzkRef)},2)`).style(GREEN_PLAIN_NUMBER);
        ws.cell(row, 5).string('');
        row += 2;
    }

};

/**
 * Populate the "Crypto Capital Gains" worksheet.
 * @param {xl.Worksheet} ws
 * @param {object} input  Full excelGenerator input (input.crypto, input.inputs)
 */
/**
 * Parse a MM-DD-YYYY date string into a JS Date (time = midnight).
 */
const parseMDY = str => {
    const [m, d, y] = str.split('-').map(Number);
    return new Date(y, m - 1, d);
};

const populateCryptoCapitalGainsSheet = (ws, input, enYearExchangeRateRows) => {
    const txs = input.crypto.transactions;

    // Helper: cross-sheet EUR-CZK rate reference for a given tax year. Only that year's own rate
    // row — or the legacy single-rate `_default` block — may be used. Borrowing a neighbouring
    // year's rate would convert a EUR amount at a rate that never applied to it.
    const getEurCzkRef = (year) => {
        const yearRows = enYearExchangeRateRows
            && ((year && enYearExchangeRateRows[year]) || enYearExchangeRateRows['_default']);
        if (!yearRows || !yearRows.eurRow || !yearRows.eurUsable) return null;
        return `'${EN.sheet}'!${xl.getExcelCellRef(yearRows.eurRow, 2)}`;
    };

    // Column indices
    const COL_DATE_SOLD      = 1;
    const COL_DATE_ACQUIRED  = 2;
    const COL_ASSET          = 3;
    const COL_AMOUNT         = 4;
    const COL_COST           = 5;
    const COL_PROCEEDS       = 6;
    const COL_GAIN           = 7;
    const COL_WITHIN_3Y      = 8;
    const COL_YEAR_SOLD      = 9;

    let row = 1;

    // Row 1: Title
    ws.cell(row, 1).string('Crypto Capital Gains (Koinly FIFO)').style(TITLE);
    row += 2; // blank gap before headers

    // Column headers
    ws.cell(row, COL_DATE_SOLD).string('Date Sold').style(HEADER);
    ws.cell(row, COL_DATE_ACQUIRED).string('Date Acquired').style(HEADER);
    ws.cell(row, COL_ASSET).string('Asset').style(HEADER);
    ws.cell(row, COL_AMOUNT).string('Amount').style(HEADER);
    ws.cell(row, COL_COST).string('Cost (EUR)').style(HEADER);
    ws.cell(row, COL_PROCEEDS).string('Proceeds (EUR)').style(HEADER);
    ws.cell(row, COL_GAIN).string('Gain/Loss (EUR)').style(HEADER);
    ws.cell(row, COL_WITHIN_3Y).string('Sold within 3 years').style(HEADER);
    // The tax year a sale belongs to, so the CZK totals below can sum each year separately and
    // convert it with that year's own § 38 unified rate.
    ws.cell(row, COL_YEAR_SOLD).string('Tax Year Sold').style(HEADER);
    row += 1;

    // Rows 5..N: Transaction data
    const dataStartRow = row;
    const MS_PER_YEAR = 365.25 * 24 * 60 * 60 * 1000;
    // Net short-term gain per tax year. A loss may only be set against income of the same kind in
    // the same tax year (§ 10) — it is never carried into another return — so the years are kept
    // apart here and the summary below reports only the ones that ended up in a gain.
    const netShortTermGainEurByYear = new Map();
    txs.forEach((tx, i) => {
        const r = row + i;
        ws.cell(r, COL_DATE_SOLD).string(tx.dateSold);
        ws.cell(r, COL_DATE_ACQUIRED).string(tx.dateAcquired);
        ws.cell(r, COL_ASSET).string(tx.asset);
        ws.cell(r, COL_AMOUNT).number(tx.amount).style(PLAIN_NUMBER);
        ws.cell(r, COL_COST).number(tx.cost).style(EUR);
        ws.cell(r, COL_PROCEEDS).number(tx.proceeds).style(EUR);
        ws.cell(r, COL_GAIN).number(tx.gain).style(EUR);

        const soldDate     = parseMDY(tx.dateSold);
        const acquiredDate = parseMDY(tx.dateAcquired);
        const holdingYears = (soldDate - acquiredDate) / MS_PER_YEAR;
        ws.cell(r, COL_WITHIN_3Y).string(holdingYears < 3 ? 'Yes' : 'No');

        const yearSold = getYearFromDate(tx.dateSold) || '';
        ws.cell(r, COL_YEAR_SOLD).string(yearSold);
        if (holdingYears < 3) {
            const taxableResult = (tx.proceeds || 0) - (tx.cost || 0);
            netShortTermGainEurByYear.set(yearSold, (netShortTermGainEurByYear.get(yearSold) || 0) + taxableResult);
        }
    });

    const dataEndRow = row + txs.length - 1;
    row += txs.length;

    // Row N+2: Totals row (all transactions, for reference)
    row += 1; // blank gap
    const totalRow = row;
    ws.cell(totalRow, 1).string('Total (all)').style(YELLOW_TITLE);
    for (let c = 2; c <= COL_YEAR_SOLD; c++) ws.cell(totalRow, c).style(YELLOW);

    const costBegin    = xl.getExcelCellRef(dataStartRow, COL_COST);
    const costEnd      = xl.getExcelCellRef(dataEndRow, COL_COST);
    const procBegin    = xl.getExcelCellRef(dataStartRow, COL_PROCEEDS);
    const procEnd      = xl.getExcelCellRef(dataEndRow, COL_PROCEEDS);
    const gainBegin    = xl.getExcelCellRef(dataStartRow, COL_GAIN);
    const gainEnd      = xl.getExcelCellRef(dataEndRow, COL_GAIN);
    const within3yBegin = xl.getExcelCellRef(dataStartRow, COL_WITHIN_3Y);
    const within3yEnd   = xl.getExcelCellRef(dataEndRow, COL_WITHIN_3Y);
    const yearSoldBegin = xl.getExcelCellRef(dataStartRow, COL_YEAR_SOLD);
    const yearSoldEnd   = xl.getExcelCellRef(dataEndRow, COL_YEAR_SOLD);

    ws.cell(totalRow, COL_COST).formula(`SUM(${costBegin}:${costEnd})`).style({ ...YELLOW, ...EUR });
    ws.cell(totalRow, COL_PROCEEDS).formula(`SUM(${procBegin}:${procEnd})`).style({ ...YELLOW, ...EUR });
    ws.cell(totalRow, COL_GAIN).formula(`SUM(${gainBegin}:${gainEnd})`).style({ ...YELLOW, ...EUR });

    // Row N+4: Capital Gains Summary section — reportable short-term sales. § 10 expenses are
    // capped at the income of the same type in each tax year, so a loss year still reports its
    // proceeds but contributes a zero partial tax base rather than disappearing.
    row += 2; // blank gap after totals
    const reportYears = sortYearKeys(netShortTermGainEurByYear.keys())
        .filter(year => year);
    const gainYears = reportYears
        .filter(year => netShortTermGainEurByYear.get(year) > 0);
    const excludedLossYears = reportYears
        .filter(year => netShortTermGainEurByYear.get(year) <= 0);

    const summaryTitleRow = row;
    ws.cell(summaryTitleRow, 1).string('Capital Gains Summary (sold within 3 years)').style(BLUE_TITLE);
    ws.cell(summaryTitleRow, 2).style(BLUE);
    row += 1;

    if (excludedLossYears.length > 0) {
        ws.cell(row, 1).string(`${excludedLossYears.join(', ')}: net loss — proceeds are reported, deductible cost is capped at proceeds, the partial tax base is 0, and the loss is not carried into another return.`);
        row += 1;
    }

    const sumByReportYear = (valueBegin, valueEnd) => {
        if (reportYears.length === 0) {
            return `SUMIF(${within3yBegin}:${within3yEnd},"Yes",${valueBegin}:${valueEnd})*0`;
        }
        return reportYears
            .map(year => `SUMIFS(${valueBegin}:${valueEnd},${within3yBegin}:${within3yEnd},"Yes",${yearSoldBegin}:${yearSoldEnd},"${year}")`)
            .join('+');
    };

    const allowedCostForYear = year => {
        const cost = `SUMIFS(${costBegin}:${costEnd},${within3yBegin}:${within3yEnd},"Yes",${yearSoldBegin}:${yearSoldEnd},"${year}")`;
        const proceeds = `SUMIFS(${procBegin}:${procEnd},${within3yBegin}:${within3yEnd},"Yes",${yearSoldBegin}:${yearSoldEnd},"${year}")`;
        return `MIN(${cost},${proceeds})`;
    };

    const allowedCostEurFormula = reportYears.length === 0
        ? `SUMIF(${within3yBegin}:${within3yEnd},"Yes",${costBegin}:${costEnd})*0`
        : reportYears.map(allowedCostForYear).join('+');

    const sumByReportYearInCzk = (perYearFormula) => {
        if (reportYears.length === 0) {
            return '0';
        }
        return reportYears
            .map(year => {
                const rateRef = getEurCzkRef(year);
                return `${perYearFormula(year)}*${rateRef || 0}`;
            })
            .join('+');
    };

    const proceedsForYear = year =>
        `SUMIFS(${procBegin}:${procEnd},${within3yBegin}:${within3yEnd},"Yes",${yearSoldBegin}:${yearSoldEnd},"${year}")`;
    const totalProceedsCzkFormula = sumByReportYearInCzk(proceedsForYear);
    const totalAcquisitionCostCzkFormula = sumByReportYearInCzk(allowedCostForYear);

    const summaryRows = [
        {
            label:   'Total Proceeds (EUR)',
            formula: sumByReportYear(procBegin, procEnd),
            style:   { ...BLUE, ...EUR },
        },
        {
            label:   'Total Proceeds (CZK)',
            formula: totalProceedsCzkFormula,
            style:   { ...BLUE, ...CZK },
        },
        {
            label:   'Total Acquisition Cost (EUR)',
            formula: allowedCostEurFormula,
            style:   { ...BLUE, ...EUR },
        },
        {
            label:   'Total Acquisition Cost (CZK)',
            formula: totalAcquisitionCostCzkFormula,
            style:   { ...BLUE, ...CZK },
        },
        {
            label:   'Net Capital Gain (EUR)',
            formula: `ROUND(${sumByReportYear(procBegin, procEnd)}-(${allowedCostEurFormula}),2)`,
            style:   { ...BLUE, ...EUR },
        },
        {
            // Proceeds minus acquisition cost, both already converted per tax year, so the net
            // gain can never be produced by one year's rate applied across years.
            label:   'Net Capital Gain (CZK)',
            formula: `ROUND(${totalProceedsCzkFormula}-(${totalAcquisitionCostCzkFormula}),2)`,
            style:   { ...BLUE, ...CZK },
        },
    ];

    let netCapGainCzkRef = null;
    let totalIncomeCzkRef = null;
    let totalProceedsCzkRef = null;
    let totalAcquisitionCostCzkRef = null;
    // Attachment 2 is due when *any* tax year ended in a net short-term gain. Deciding it from the
    // cross-year sum would let a loss in one return cancel a gain that another return still owes
    // tax on, and would contradict the per-year rows on the main data sheet.
    const hasPositiveNetCapGain = gainYears.length > 0;
    const hasShortTermCryptoActivity = reportYears.length > 0;
    summaryRows.forEach(({ label, formula, style }) => {
        ws.cell(row, 1).string(label).style(BLUE_TITLE);
        ws.cell(row, 2).formula(formula).style(style);
        if (label === 'Net Capital Gain (CZK)') {
            netCapGainCzkRef = xl.getExcelCellRef(row, 2);
        }
        if (label === 'Total Proceeds (CZK)') {
            totalProceedsCzkRef = xl.getExcelCellRef(row, 2);
        }
        if (label === 'Total Acquisition Cost (CZK)') {
            totalAcquisitionCostCzkRef = xl.getExcelCellRef(row, 2);
        }
        row += 1;
    });

    // Income Transactions section
    const incomeTxs = (input.crypto && input.crypto.incomeTransactions) || [];
    if (incomeTxs.length > 0) {
        row += 2; // blank gap

        ws.cell(row, 1).string('Income Transactions').style(BLUE_TITLE);
        row += 1;

        const INC_COL_DATE   = 1;
        const INC_COL_ASSET  = 2;
        const INC_COL_AMOUNT = 3;
        const INC_COL_VALUE  = 4;
        const INC_COL_TYPE   = 5;
        const INC_COL_YEAR   = 6;

        ws.cell(row, INC_COL_DATE).string('Date').style(HEADER);
        ws.cell(row, INC_COL_ASSET).string('Asset').style(HEADER);
        ws.cell(row, INC_COL_AMOUNT).string('Amount').style(HEADER);
        ws.cell(row, INC_COL_VALUE).string('Value (EUR)').style(HEADER);
        ws.cell(row, INC_COL_TYPE).string('Type').style(HEADER);
        ws.cell(row, INC_COL_YEAR).string('Tax Year').style(HEADER);
        row += 1;

        const incDataStartRow = row;
        const incomeYearSet = new Set();
        incomeTxs.forEach((tx, i) => {
            const r = row + i;
            ws.cell(r, INC_COL_DATE).string(tx.date);
            ws.cell(r, INC_COL_ASSET).string(tx.asset);
            ws.cell(r, INC_COL_AMOUNT).number(tx.amount).style(PLAIN_NUMBER);
            ws.cell(r, INC_COL_VALUE).number(tx.value).style(EUR);
            ws.cell(r, INC_COL_TYPE).string(tx.type);

            const incomeYear = getYearFromDate(tx.date) || '';
            ws.cell(r, INC_COL_YEAR).string(incomeYear);
            incomeYearSet.add(incomeYear);
        });

        const incDataEndRow = row + incomeTxs.length - 1;
        row += incomeTxs.length;

        // Totals row
        const incValueBegin = xl.getExcelCellRef(incDataStartRow, INC_COL_VALUE);
        const incValueEnd   = xl.getExcelCellRef(incDataEndRow,   INC_COL_VALUE);
        const incYearBegin  = xl.getExcelCellRef(incDataStartRow, INC_COL_YEAR);
        const incYearEnd    = xl.getExcelCellRef(incDataEndRow,   INC_COL_YEAR);
        ws.cell(row, 1).string('Total').style(YELLOW_TITLE);
        for (let c = 2; c <= INC_COL_YEAR; c++) ws.cell(row, c).style(YELLOW);
        ws.cell(row, INC_COL_VALUE).formula(`SUM(${incValueBegin}:${incValueEnd})`).style({ ...YELLOW, ...EUR });
        const incTotalValueCell = xl.getExcelCellRef(row, INC_COL_VALUE);
        row += 2; // gap before summary

        // Income summary
        ws.cell(row, 1).string('Total Income (EUR)').style(BLUE_TITLE);
        ws.cell(row, 2).formula(`${incTotalValueCell}`).style({ ...BLUE, ...EUR });
        row += 1;

        // Rewards income is taxed in the year it was received, so each year's EUR total converts
        // with that year's own unified rate; a year with no rate row contributes a flagged `*0`.
        const incomeYears = sortYearKeys(incomeYearSet);
        const totalIncomeCzkFormula = incomeYears.length === 0
            ? `${incTotalValueCell}*0`
            : incomeYears
                .map(year => {
                    const rateRef = getEurCzkRef(year);
                    const perYear = `SUMIFS(${incValueBegin}:${incValueEnd},${incYearBegin}:${incYearEnd},"${year}")`;
                    return `${perYear}*${rateRef || 0}`;
                })
                .join('+');

        ws.cell(row, 1).string('Total Income (CZK)').style(BLUE_TITLE);
        ws.cell(row, 2).formula(totalIncomeCzkFormula).style({ ...BLUE, ...CZK });
        totalIncomeCzkRef = xl.getExcelCellRef(row, 2);
    }

    return {
        netCapGainCzkRef,
        totalIncomeCzkRef,
        totalProceedsCzkRef,
        totalAcquisitionCostCzkRef,
        hasPositiveNetCapGain,
        hasShortTermCryptoActivity,
    };
};

module.exports = {
    generate
};
