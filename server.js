const path = require('path');
const express = require('express')
const upload = require('multer')();
const uuidv4 = require('uuid/v4')
const config = require('./config.json');
const app = express()
app.use(express.json());
const port = process.env.port || process.env.PORT || 3000;

const { generate } = require('./excelGenerator');
const { getExchangeRateForDay } = require('./utils/getExchangeRateForDay');
const { parseFromMemory: parseFidelityFromMemory } = require('./fidelityReportsParser');
const { translateFidelityReports } = require('./fidelityTranslator');
const { parseFromMemory: parseMorganFromMemory  } = require('./morganStanleyParser');
const { translateMorganStanleyReports  } = require('./morganStanleyTranslator');
const { parseFromMemory: parseMorganNewFromMemory } = require('./morganStanleyNewParser');
const { translateMorganStanleyNewReports } = require('./morganStanleyNewTranslator');
const { parseFromMemory: parseDegiroFromMemory  } = require('./degiroParser');
const { translateDegiroReports  } = require('./degiroTranslator');
const { parseFromMemory: parseCoiFromMemory } = require('./coiParser');
const { translateCoiReport } = require('./coiTranslator');
const { parseFromMemory: parseCryptoFifoFromMemory } = require('./cryptoFifoParser');

const processing_queue = {};
const getReport = token => processing_queue[token];
const enqueueReportsProcessing = (files) => {
    const token = uuidv4();
    const fileBuffers = files.map(({ buffer }) => buffer);
    const fileInfos = files.map(({ buffer, ...fileInfo }) => fileInfo);

    const report = processing_queue[token] = {
        startedAt: Date.now(),
        status: {
            fidelity: 'none',
            morganStanley: 'none',
            morganStanleyNew: 'none',
            degiro: 'none',
            coi: 'none',
            crypto: 'none',
            excel: 'waiting',
            aggregate: 'in-progress'
        },
        output: {
            fidelity: { },
            morganStanley: { },
            morganStanleyNew: { },
            degiro: { },
            coi: null,
            crypto: null,
            excel: { }
        },
        files: fileInfos
    };

    const processFidelityReports = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.fidelity = 'parsing')
            .then(() => parseFidelityFromMemory(fileBuffers))
            .then(json => {
                report.status.fidelity = 'done'
                report.output.fidelity = json;
            });

    const processMorganStanleyReports = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.morganStanley = 'parsing')
            .then(() => parseMorganFromMemory(fileBuffers))
            .then(json => {
                report.status.morganStanley = 'done'
                report.output.morganStanley = json;
            })
            .catch(e => {
                report.status.morganStanley = 'failed';
                report.output.morganStanley = e;

                throw e;
            });

    const processMorganStanleyNewReports = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.morganStanleyNew = 'parsing')
            .then(() => parseMorganNewFromMemory(fileBuffers))
            .then(json => {
                report.status.morganStanleyNew = 'done'
                report.output.morganStanleyNew = json;
            })
            .catch(e => {
                console.log('Morgan Stanley New parser error:', e);
                report.status.morganStanleyNew = 'failed';
                report.output.morganStanleyNew = [];
            });

    const processDegiroReports = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.degiro = 'parsing')
            .then(() => parseDegiroFromMemory(fileBuffers))
            .then(json => {
                report.status.degiro = 'done'
                report.output.degiro = json;
            })
            .catch(e => {
                console.log(e);
                report.status.degiro = 'failed';
                report.output.degiro = e;

                throw e;
            });

    const processCoiReport = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.coi = 'parsing')
            .then(() => parseCoiFromMemory(fileBuffers))
            .then(json => {
                report.status.coi = 'done';
                report.output.coi = json;
            })
            .catch(e => {
                console.log('COI parser error:', e);
                report.status.coi = 'failed';
                report.output.coi = null;
            });

    const processCryptoFifoReports = fileBuffers =>
        Promise.resolve()
            .then(() => report.status.crypto = 'parsing')
            .then(() => parseCryptoFifoFromMemory(fileBuffers))
            .then(json => {
                report.status.crypto = 'done';
                report.output.crypto = json;
            })
            .catch(e => {
                console.log('Crypto FIFO parser error:', e);
                report.status.crypto = 'failed';
                report.output.crypto = null;
            });

    const prepareData = () =>
        Promise.resolve()
            .then(() => {
                report.status.excel = 'awaiting-year-selection';
            })
            .then(() => {
                const morganStanleyInput = translateMorganStanleyReports(report.output.morganStanley);
                const morganStanleyNewInput = translateMorganStanleyNewReports(report.output.morganStanleyNew);
                const degiroInput = translateDegiroReports(report.output.degiro);
                const fidelityInput = translateFidelityReports(report.output.fidelity);
                const coiInput = translateCoiReport(report.output.coi);

                // Sort entries by date (MM-DD-YYYY) ascending
                const sortByDate = (a, b) => {
                    const [am, ad, ay] = a.date.split('-').map(Number);
                    const [bm, bd, by] = b.date.split('-').map(Number);
                    return (ay - by) || (am - bm) || (ad - bd);
                };

                const excelGeneratorInput = {
                    inputs: {
                        getExchangeRateForDay,
                    },
                    stocks: [
                        ...morganStanleyInput.stocks,
                        ...morganStanleyNewInput.stocks,
                        ...fidelityInput.stocks
                    ].sort(sortByDate),
                    dividends: [
                        ...morganStanleyInput.dividends,
                        ...morganStanleyNewInput.dividends,
                        ...fidelityInput.dividends,
                        ...degiroInput.dividends
                    ].sort(sortByDate),
                    esppStocks: fidelityInput.esppStocks.sort(sortByDate),
                    coi: coiInput.coi,
                    crypto: report.output.crypto,
                };

                report.output.excelRaw = excelGeneratorInput;
                report.status.foundYears = getFoundYears(excelGeneratorInput);
            })
            .catch(e => {
                console.log('Error: ', e);

                // No excel has ever been generated yet at this point, so there is never a
                // previous workbook to preserve: recordExcelGenerationFailure will set
                // status.excel to 'failed'.
                recordExcelGenerationFailure(report, e);

                throw e;
            });

    Promise.all([
        processFidelityReports(fileBuffers),
        processMorganStanleyReports(fileBuffers),
        processMorganStanleyNewReports(fileBuffers),
        processDegiroReports(fileBuffers),
        processCoiReport(fileBuffers),
        processCryptoFifoReports(fileBuffers),
    ])
    .then(() => prepareData())
    .then(() => {
        report.status.aggregate = 'done';
    })
    .catch(e => {
        report.status.aggregate = 'failed';
    })
    .then(() => {
        // cleanup the report after 15 minutes
        setTimeout(() => {
            delete processing_queue[token];
        }, 15 * 60 * 1000)
    });

    return token;
}

const {
    getFoundYears,
    getESPPCount,
    filterByYears,
    sendExcelGenerationError,
    generateAndStoreExcel,
    recordExcelGenerationFailure,
    buildJsonOutput,
    buildExchangeRatesForYears,
    getCurrencyRequirementsForYears,
    resolveSelectYearsRequest,
    resolveXlsxResponse,
} = require('./serverHelpers');

app.get('/api/config', (req, res) => {
    res.json({ exchangeRates: config.exchangeRates });
});

app.use(express.static(path.join(__dirname, 'public')));
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, './public/index.html'))
});
app.post('/', upload.array('files'), (req, res) => {
    const uniquePdfs = new Map(req.files
        .filter(f => f.mimetype === 'application/pdf')
        .map(f => [f.originalname + f.size, f])
    );
    const reportToken = enqueueReportsProcessing(Array.from(uniquePdfs.values()));

    res.redirect(`./status/${reportToken}`)
});

app.get('/status/:token/json', (req, res) => {
    const report = getReport(req.params.token);

    if (report) {
        res.json({
            ...report,
            files: report.files.map(({ buffer, ...fileInfo}) => fileInfo),
            output: buildJsonOutput(report.output)
        })
    } else {
        res.status(404).json({ error: 'Report not found' });
    }
});

app.post('/status/:token/select-years', (req, res) => {
    const report = getReport(req.params.token);
    const { selectedYears } = req.body || {};

    // Every pre-generation check in one pure decision (see resolveSelectYearsRequest): the report
    // must exist, its prepared data must be ready, and every selected year must actually be
    // present in the pristine upload. A year with no data of its own would otherwise be given a
    // rate row, be judged to convert nothing and have the workbook claim its amounts are already
    // in CZK.
    const decision = resolveSelectYearsRequest(report, selectedYears);
    if (decision.type !== 'ok') {
        return res.status(decision.status).json({ error: decision.error });
    }

    try {
        report.status.excel = 'generating-excel';

        // Work with the decision's normalised years from here on: every helper below matches them
        // against the string a date parses to, so the numbers a JSON body may carry would filter
        // every entry away instead of failing loudly.
        const years = decision.selectedYears;

        const filtered = filterByYears(report.output.excelRaw, years);

        // Which currency each selected year actually converts, decided by the data: Degiro
        // amounts are already CZK, and crypto is the only EUR-denominated source. The workbook
        // may only create — and may only be judged against — the rates a year really uses.
        const currencyRequirementsByYear = getCurrencyRequirementsForYears(filtered, years);

        // Build per-year exchange rates (and the GFŘ instruction that published them) for the
        // excel generator, warning only about currencies the selected years actually need.
        const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(config.exchangeRates, years, currencyRequirementsByYear);

        // EUR-denominated data means crypto, not Degiro: a Degiro-only report converts nothing.
        const hasEurEntries = Object.values(currencyRequirementsByYear).some(requirement => requirement.needsEur);

        filtered.inputs = {
            ...filtered.inputs,
            exchangeRatesForYears,
            getExchangeRateForDay,
            hasEurEntries,
            currencyRequirementsByYear,
        };

        generateAndStoreExcel(report, filtered, generate);
        // status.foundYears must always reflect the complete pristine upload (excelRaw), never
        // the narrower `filtered` selection just generated, so a later attempt can still widen it.
        report.status.foundYears = getFoundYears(report.output.excelRaw);
        report.status.selectedYears = years;
        report.status.esppCount = getESPPCount(filtered, years);
        report.status.exchangeRateWarnings = warnings;
        report.status.excel = 'done';

        res.json({
            status: report.status,
            warnings,
            hasEurEntries
        });
    } catch (e) {
        console.log('Error generating excel:', e);
        // Single owner of the failure state: if a previous workbook is still usable, this keeps
        // status.excel at 'done' and preserves excelSelected/selectedYears so a failed retry never
        // removes a report the user could already download.
        recordExcelGenerationFailure(report, e);
        return sendExcelGenerationError(res, e);
    }
});

app.get('/status/:token/xlsx', (req, res) => {
    const decision = resolveXlsxResponse(getReport(req.params.token));

    if (decision.type === 'ready') {
        return decision.workbook.write('report.xlsx', res);
    }

    return res.status(decision.status).json({ error: decision.error });
});

app.get('/status/:token', (req, res) => {
    if (!getReport(req.params.token)) {
        res.status(404);
        return res.sendFile(path.join(__dirname, './public/report-404.html'));
    }
    res.sendFile(path.join(__dirname, './public/report-status.html'))
});

app.get('*', (req, res) => {
    res.status(404);
    res.sendFile(path.join(__dirname, './public/report-404.html'));
});

app.listen(port, () => {
    console.log(`Your tax-robot web-ui is available at http://127.0.0.1:${port}`);
});
