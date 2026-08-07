const fs = require("fs");
const path = require("path");
const { generate } = require("./excelGenerator");
const config = require('./config.json');

// Get the first known year's rates for the test
const firstKnownYear = Object.keys(config.exchangeRates).find(y => {
    const r = config.exchangeRates[y];
    return typeof r.usdCzk === 'number' && typeof r.eurCzk === 'number';
});
const rates = config.exchangeRates[firstKnownYear];

// Entries use the MM-DD-YYYY format the generator expects, and fall in the year whose rates are
// configured above, so the smoke run converts through the real per-year rate rows instead of a
// fallback.
const input = {
    "inputs": {
        "exchangeRatesForYears": {
            [firstKnownYear]: {
                usdCzk: rates.usdCzk,
                eurCzk: rates.eurCzk,
                gfrInstruction: rates.gfrInstruction,
            }
        },
    },
    "stocks": [{
        "date": `03-31-${firstKnownYear}`,
        "amount": 20,
        "pricePerUnit": 90.14,
        "price": 1802.80,
        "source": "Fidelity"
    }, {
        "date": `05-31-${firstKnownYear}`,
        "amount": 50,
        "pricePerUnit": 98.84,
        "price": 4942.00,
        "source": "Fidelity"
    }],
    "dividends": [{
        "date": `02-15-${firstKnownYear}`,
        "amount": 20,
        "tax": 6.57,
        "source": "Fidelity"
    }, {
        "date": `04-22-${firstKnownYear}`,
        "amount": 33,
        "tax": 11.02,
        "source": "Fidelity"
    }],
    "esppStocks": [{
        "date": `01-12-${firstKnownYear}`,
        "amount": 11.18,
        "pricePerUnit": 12.35,
        "price": 138.07,
        "gainFromPurchase": 20.35,
        "source": "Fidelity"
    }, {
        "date": `04-11-${firstKnownYear}`,
        "amount": 41.02,
        "pricePerUnit": 13.07,
        "price": 536.1314,
        "gainFromPurchase": 78.92,
        "source": "Fidelity"
    }]
};

const outputPath = path.join("out", "report.xlsx");

// The out directory is not in the repository, so a clean checkout has to create it before the
// workbook is written — excel4node throws ENOENT instead of creating the path itself.
fs.mkdirSync(path.dirname(outputPath), { recursive: true });

const wb = generate(input);
wb.write(outputPath);
