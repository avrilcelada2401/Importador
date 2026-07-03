document.addEventListener('DOMContentLoaded', async () => {
    const importTypeCard = document.getElementById('importTypeCard');
    const importTypeButtons = document.querySelectorAll('.import-type-option');
    const uploadBtn = document.getElementById('uploadBtn');
    const excelInput = document.getElementById('excelInput');
    const fileInfo = document.getElementById('fileInfo');
    const fileNameDisplay = document.getElementById('fileName');
    const processBtn = document.getElementById('processBtn');
    const statusMsg = document.getElementById('status');
    const uploadCard = document.querySelector('.upload-card');
    const uploadTitle = document.getElementById('uploadTitle');
    const uploadDescription = document.getElementById('uploadDescription');

    const mappingCard = document.getElementById('mappingCard');
    const mappingBody = document.getElementById('mappingBody');
    const confirmMappingBtn = document.getElementById('confirmMappingBtn');
    const mappingTitle = document.getElementById('mappingTitle');
    const mappingDescription = document.getElementById('mappingDescription');
    const mappingTargetHeader = document.getElementById('mappingTargetHeader');
    const fieldGroupsPanel = document.getElementById('fieldGroupsPanel');
    const fieldGroupsContainer = document.getElementById('fieldGroupsContainer');

    const addCustomValueBtn = document.getElementById('addCustomValueBtn');
    const customValuesContainer = document.getElementById('customValuesContainer');
    const addRemoveWordBtn = document.getElementById('addRemoveWordBtn');
    const removeWordsContainer = document.getElementById('removeWordsContainer');
    const chatForm = document.getElementById('chatForm');
    const chatInput = document.getElementById('chatInput');
    const chatMessages = document.getElementById('chatMessages');
    const chatActiveRules = document.getElementById('chatActiveRules');
    const clearChatRulesBtn = document.getElementById('clearChatRulesBtn');

    const downloadCard = document.getElementById('downloadCard');
    const downloadBtn = document.getElementById('downloadBtn');
    const downloadTutorsBtn = document.getElementById('downloadTutorsBtn');
    const tutorsInfo = document.getElementById('tutorsInfo');
    const resetBtn = document.getElementById('resetBtn');

    let workbook = null;
    let originalData = null;
    let sourceHeaders = [];
    let transformedWorkbook = null;
    let transformedTutorWorkbook = null;
    let transformedTutorRowCount = 0;
    let templateWorkbookBytes = null;
    let finalHeaders = [];
    let finalHeadersNorm = new Set();
    let chatRules = [];
    let currentImportType = 'associated';

    const FIELD_GROUP_DEFAULTS = {
        professionalData: true
    };

    const FIELD_GROUPS = [
        {
            id: 'professionalData',
            importTypes: ['associated'],
            label: 'Datos profesionales',
            toggleLabel: 'Incluir datos profesionales',
            fields: [
                'Datos profesionales - Organización',
                'Datos profesionales - NIF',
                'Datos profesionales - Delegación',
                'Datos profesionales - Departamento',
                'Datos profesionales - Cargo',
                'Datos profesionales - Dirección',
                'Datos profesionales - Código postal',
                'Datos profesionales - Municipio',
                'Datos profesionales - Nacionalidad',
                'Datos profesionales - Email principal',
                'Datos profesionales - Email secundario',
                'Datos profesionales - principal',
                'Datos profesionales - secundario',
                'Datos profesionales - Fax'
            ],
            defaultEnabled: FIELD_GROUP_DEFAULTS.professionalData
        }
    ];

    const fieldGroupState = FIELD_GROUPS.reduce((state, group) => {
        state[group.id] = group.defaultEnabled !== false;
        return state;
    }, {});

    /** Limpia espacios duplicados y trim (mantiene acentos/mayúsculas visibles). */
    function cleanHeaderKey(key) {
        return String(key).replace(/\s+/g, ' ').trim();
    }

    /** Normaliza para comparar: minúsculas, sin acentos, sin espacios. */
    function normalizeKey(str) {
        return String(str || '')
            .toLowerCase()
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, '')
            .trim();
    }

    function getFieldGroupsForImportType(type = currentImportType) {
        return FIELD_GROUPS.filter(group => group.importTypes.includes(type));
    }

    function getFieldGroupForHeader(header, type = currentImportType) {
        const normalizedHeader = normalizeKey(header);
        if (!normalizedHeader) return null;

        return getFieldGroupsForImportType(type).find(group =>
            group.fields.some(field => normalizeKey(field) === normalizedHeader)
        ) || null;
    }

    function isFieldEnabledForImport(header, type = currentImportType) {
        const group = getFieldGroupForHeader(header, type);
        if (!group) return true;
        return fieldGroupState[group.id] !== false;
    }

    function getVisibleHeaders(headers, type = currentImportType) {
        return headers.filter(header => isFieldEnabledForImport(header, type));
    }

    function initHeadersFromTemplate(wb) {
        const sheetName = wb.SheetNames[0];
        if (!sheetName) throw new Error('La plantilla universal no contiene hojas.');

        const sheet = wb.Sheets[sheetName];
        const headerRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        finalHeaders = (headerRows[0] || [])
            .map(h => cleanHeaderKey(h))
            .filter(Boolean);

        if (finalHeaders.length === 0) {
            throw new Error('La plantilla universal no contiene columnas.');
        }

        finalHeadersNorm = new Set(finalHeaders.map(normalizeKey));
    }

    async function loadUniversalTemplate() {
        let buffer = null;

        try {
            const response = await fetch('plantilla-universal.xlsx');
            if (response.ok) {
                buffer = await response.arrayBuffer();
            }
        } catch (_) {
            // fetch puede fallar al abrir el HTML como file://
        }

        if (!buffer && typeof window.PLANTILLA_UNIVERSAL_BASE64 === 'string') {
            const binary = atob(window.PLANTILLA_UNIVERSAL_BASE64);
            const bytes = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) {
                bytes[i] = binary.charCodeAt(i);
            }
            buffer = bytes.buffer;
        }

        if (!buffer) {
            throw new Error('No se pudo cargar la plantilla universal.');
        }

        templateWorkbookBytes = buffer.slice(0);
        const templateWorkbook = XLSX.read(templateWorkbookBytes, { type: 'array', cellDates: true });
        initHeadersFromTemplate(templateWorkbook);
    }

    function buildWorkbookFromTemplate(rows, headers) {
        const wb = XLSX.read(templateWorkbookBytes.slice(0), { type: 'array', cellDates: true });
        const sheetName = wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];

        const headerCellByName = new Map();
        const headerCellByIndex = new Map();

        if (ws['!ref']) {
            const range = XLSX.utils.decode_range(ws['!ref']);
            for (let c = range.s.c; c <= range.e.c; c++) {
                const cellAddress = XLSX.utils.encode_cell({ r: 0, c });
                const cell = ws[cellAddress];
                if (!cell) continue;

                const cellCopy = { ...cell };
                headerCellByIndex.set(c, cellCopy);

                const headerName = cleanHeaderKey(cell.v);
                if (headerName) {
                    headerCellByName.set(normalizeKey(headerName), cellCopy);
                }
            }

            for (let r = 0; r <= range.e.r; r++) {
                for (let c = range.s.c; c <= range.e.c; c++) {
                    delete ws[XLSX.utils.encode_cell({ r, c })];
                }
            }
        }

        headers.forEach((header, colIdx) => {
            const templateCell = headerCellByName.get(normalizeKey(header)) ||
                headerCellByIndex.get(colIdx) ||
                {};
            const headerCell = {
                ...templateCell,
                t: 's',
                v: String(header)
            };
            delete headerCell.w;
            ws[XLSX.utils.encode_cell({ r: 0, c: colIdx })] = headerCell;
        });

        rows.forEach((row, rowIdx) => {
            headers.forEach((header, colIdx) => {
                const value = row[header];
                if (value === undefined || value === null || value === '') return;

                ws[XLSX.utils.encode_cell({ r: rowIdx + 1, c: colIdx })] = {
                    t: 's',
                    v: String(value)
                };
            });
        });

        ws['!ref'] = XLSX.utils.encode_range({
            s: { r: 0, c: 0 },
            e: { r: Math.max(1, rows.length), c: Math.max(0, headers.length - 1) }
        });

        return wb;
    }

    function normalizeForMatch(str) {
        return String(str || '')
            .toLowerCase()
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ')
            .trim();
    }

    function cellToString(value) {
        if (value === null || value === undefined) return '';
        if (value instanceof Date) {
            return isNaN(value.getTime()) ? '' : formatDateToOfficial(value);
        }
        return String(value).trim();
    }

    function isNonEmptyValue(value) {
        return cellToString(value) !== '';
    }

    function pad2(n) {
        return String(n).padStart(2, '0');
    }

    function formatDateParts(day, month, year) {
        return `${pad2(day)}/${pad2(month)}/${year}`;
    }

    function formatDateToOfficial(value) {
        if (value === null || value === undefined || value === '') return '';

        if (value instanceof Date) {
            if (isNaN(value.getTime())) return '';
            return formatDateParts(value.getDate(), value.getMonth() + 1, value.getFullYear());
        }

        if (typeof value === 'number' && isFinite(value)) {
            if (typeof XLSX !== 'undefined' && XLSX.SSF && XLSX.SSF.parse_date_code) {
                const parsed = XLSX.SSF.parse_date_code(value);
                if (parsed) return formatDateParts(parsed.d, parsed.m, parsed.y);
            }
            const date = new Date((value - 25569) * 86400 * 1000);
            if (!isNaN(date.getTime())) {
                return formatDateParts(date.getUTCDate(), date.getUTCMonth() + 1, date.getUTCFullYear());
            }
            return '';
        }

        if (typeof value === 'string') {
            const trimmed = value.trim();
            const dmy = trimmed.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
            if (dmy) {
                let year = parseInt(dmy[3], 10);
                if (year < 100) year += 2000;
                return formatDateParts(parseInt(dmy[1], 10), parseInt(dmy[2], 10), year);
            }
            const iso = trimmed.match(/^(\d{4})-(\d{2})-(\d{2})/);
            if (iso) {
                return formatDateParts(parseInt(iso[3], 10), parseInt(iso[2], 10), parseInt(iso[1], 10));
            }
            const parsed = new Date(trimmed);
            if (!isNaN(parsed.getTime())) {
                return formatDateParts(parsed.getDate(), parsed.getMonth() + 1, parsed.getFullYear());
            }
            return trimmed;
        }

        const parsed = new Date(value);
        if (!isNaN(parsed.getTime())) {
            return formatDateParts(parsed.getDate(), parsed.getMonth() + 1, parsed.getFullYear());
        }
        return cellToString(value);
    }

    function isDateField(header) {
        const h = normalizeForMatch(header);
        return h.includes('fecha') || h.includes('nacimiento') || h.includes('alta') || h.includes('baja') || h.includes('generacion');
    }

    function compactCountryText(value) {
        return normalizeForMatch(value)
            .replace(/&/g, ' and ')
            .replace(/\+/g, ' and ')
            .replace(/[^a-z0-9]+/g, '');
    }

    const ISO_ALPHA2_CODES = new Set([
        'AD', 'AE', 'AF', 'AG', 'AI', 'AL', 'AM', 'AO', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AW', 'AX', 'AZ',
        'BA', 'BB', 'BD', 'BE', 'BF', 'BG', 'BH', 'BI', 'BJ', 'BL', 'BM', 'BN', 'BO', 'BQ', 'BR', 'BS',
        'BT', 'BV', 'BW', 'BY', 'BZ', 'CA', 'CC', 'CD', 'CF', 'CG', 'CH', 'CI', 'CK', 'CL', 'CM', 'CN',
        'CO', 'CR', 'CU', 'CV', 'CW', 'CX', 'CY', 'CZ', 'DE', 'DJ', 'DK', 'DM', 'DO', 'DZ', 'EC', 'EE',
        'EG', 'EH', 'ER', 'ES', 'ET', 'FI', 'FJ', 'FK', 'FM', 'FO', 'FR', 'GA', 'GB', 'GD', 'GE', 'GF',
        'GG', 'GH', 'GI', 'GL', 'GM', 'GN', 'GP', 'GQ', 'GR', 'GS', 'GT', 'GU', 'GW', 'GY', 'HK', 'HM',
        'HN', 'HR', 'HT', 'HU', 'ID', 'IE', 'IL', 'IM', 'IN', 'IO', 'IQ', 'IR', 'IS', 'IT', 'JE', 'JM',
        'JO', 'JP', 'KE', 'KG', 'KH', 'KI', 'KM', 'KN', 'KP', 'KR', 'KW', 'KY', 'KZ', 'LA', 'LB', 'LC',
        'LI', 'LK', 'LR', 'LS', 'LT', 'LU', 'LV', 'LY', 'MA', 'MC', 'MD', 'ME', 'MF', 'MG', 'MH', 'MK',
        'ML', 'MM', 'MN', 'MO', 'MP', 'MQ', 'MR', 'MS', 'MT', 'MU', 'MV', 'MW', 'MX', 'MY', 'MZ', 'NA',
        'NC', 'NE', 'NF', 'NG', 'NI', 'NL', 'NO', 'NP', 'NR', 'NU', 'NZ', 'OM', 'PA', 'PE', 'PF', 'PG',
        'PH', 'PK', 'PL', 'PM', 'PN', 'PR', 'PS', 'PT', 'PW', 'PY', 'QA', 'RE', 'RO', 'RS', 'RU', 'RW',
        'SA', 'SB', 'SC', 'SD', 'SE', 'SG', 'SH', 'SI', 'SJ', 'SK', 'SL', 'SM', 'SN', 'SO', 'SR', 'SS',
        'ST', 'SV', 'SX', 'SY', 'SZ', 'TC', 'TD', 'TF', 'TG', 'TH', 'TJ', 'TK', 'TL', 'TM', 'TN', 'TO',
        'TR', 'TT', 'TV', 'TW', 'TZ', 'UA', 'UG', 'UM', 'US', 'UY', 'UZ', 'VA', 'VC', 'VE', 'VG', 'VI',
        'VN', 'VU', 'WF', 'WS', 'YE', 'YT', 'ZA', 'ZM', 'ZW'
    ]);

    const MANUAL_COUNTRY_ALIASES = {
        espana: 'ES',
        spain: 'ES',
        esp: 'ES',
        reinoespana: 'ES',
        francia: 'FR',
        france: 'FR',
        francais: 'FR',
        franca: 'FR',
        italia: 'IT',
        italy: 'IT',
        italien: 'IT',
        alemana: 'DE',
        alemania: 'DE',
        germany: 'DE',
        deutschland: 'DE',
        allemagne: 'DE',
        germania: 'DE',
        estadosunidos: 'US',
        estadosunidosdeamerica: 'US',
        unitedstates: 'US',
        unitedstatesofamerica: 'US',
        usa: 'US',
        us: 'US',
        eeuu: 'US',
        eua: 'US',
        'reino unido': 'GB',
        reinounido: 'GB',
        granbretana: 'GB',
        inglaterra: 'GB',
        unitedkingdom: 'GB',
        greatbritain: 'GB',
        britain: 'GB',
        england: 'GB',
        uk: 'GB',
        ukingdom: 'GB',
        holanda: 'NL',
        paisesbajos: 'NL',
        netherlands: 'NL',
        holland: 'NL',
        belgica: 'BE',
        belgium: 'BE',
        suisse: 'CH',
        suiza: 'CH',
        switzerland: 'CH',
        portugal: 'PT',
        austria: 'AT',
        polonia: 'PL',
        poland: 'PL',
        rumania: 'RO',
        romania: 'RO',
        marruecos: 'MA',
        morocco: 'MA',
        maruecos: 'MA',
        argelia: 'DZ',
        algeria: 'DZ',
        argentina: 'AR',
        brasil: 'BR',
        brazil: 'BR',
        chile: 'CL',
        colombia: 'CO',
        mexico: 'MX',
        peru: 'PE',
        uruguay: 'UY',
        paraguay: 'PY',
        bolivia: 'BO',
        ecuador: 'EC',
        venezuela: 'VE',
        cuba: 'CU',
        china: 'CN',
        japon: 'JP',
        japan: 'JP',
        india: 'IN',
        pakistan: 'PK',
        rusia: 'RU',
        russianfederation: 'RU',
        federacionrusa: 'RU',
        ucrania: 'UA',
        ukraine: 'UA',
        irlanda: 'IE',
        ireland: 'IE',
        suecia: 'SE',
        sweden: 'SE',
        noruega: 'NO',
        norway: 'NO',
        dinamarca: 'DK',
        denmark: 'DK',
        finlandia: 'FI',
        finland: 'FI',
        grecia: 'GR',
        greece: 'GR',
        turquia: 'TR',
        turkey: 'TR',
        turkiye: 'TR',
        canada: 'CA',
        australia: 'AU',
        sudafrica: 'ZA',
        southafrica: 'ZA',
        emiratosarabesunidos: 'AE',
        unitedarabemirates: 'AE',
        uae: 'AE',
        coreadelsur: 'KR',
        southkorea: 'KR',
        republicofkorea: 'KR',
        coreadelnorte: 'KP',
        northkorea: 'KP'
    };

    let countryAliasMap = null;
    const countryNormalizationCache = new Map();

    function addCountryAlias(map, alias, isoCode) {
        if (!alias || !ISO_ALPHA2_CODES.has(isoCode)) return;
        const key = compactCountryText(alias);
        if (!key) return;

        if (map.has(key)) {
            const existing = map.get(key);
            if (existing !== isoCode) {
                map.set(key, null);
            }
            return;
        }

        map.set(key, isoCode);
    }

    function getCountryAliasMap() {
        if (countryAliasMap) return countryAliasMap;

        countryAliasMap = new Map();
        Object.keys(MANUAL_COUNTRY_ALIASES).forEach(alias => {
            addCountryAlias(countryAliasMap, alias, MANUAL_COUNTRY_ALIASES[alias]);
        });

        if (typeof Intl !== 'undefined' && typeof Intl.DisplayNames === 'function') {
            ['es', 'en', 'fr', 'de', 'it', 'pt', 'ca'].forEach(locale => {
                try {
                    const regionNames = new Intl.DisplayNames([locale], { type: 'region' });
                    ISO_ALPHA2_CODES.forEach(code => addCountryAlias(countryAliasMap, regionNames.of(code), code));
                } catch (_) {
                    // Algunos navegadores antiguos no soportan todos los locales.
                }
            });
        }

        return countryAliasMap;
    }

    function levenshteinDistance(a, b) {
        if (a === b) return 0;
        if (!a) return b.length;
        if (!b) return a.length;

        const prev = Array.from({ length: b.length + 1 }, (_, index) => index);
        const curr = Array(b.length + 1).fill(0);

        for (let i = 1; i <= a.length; i++) {
            curr[0] = i;
            for (let j = 1; j <= b.length; j++) {
                const cost = a[i - 1] === b[j - 1] ? 0 : 1;
                curr[j] = Math.min(
                    curr[j - 1] + 1,
                    prev[j] + 1,
                    prev[j - 1] + cost
                );
            }
            for (let j = 0; j <= b.length; j++) prev[j] = curr[j];
        }

        return prev[b.length];
    }

    function findFuzzyCountryCode(compactValue) {
        if (compactValue.length < 4) return '';

        const maxDistance = compactValue.length >= 8 ? 2 : 1;
        let best = { code: '', distance: Infinity };
        let secondBestDistance = Infinity;

        getCountryAliasMap().forEach((code, aliasKey) => {
            if (!code || Math.abs(aliasKey.length - compactValue.length) > maxDistance) return;

            const distance = levenshteinDistance(compactValue, aliasKey);
            if (distance < best.distance) {
                secondBestDistance = best.distance;
                best = { code, distance };
            } else if (distance < secondBestDistance && code !== best.code) {
                secondBestDistance = distance;
            }
        });

        if (best.distance <= maxDistance && secondBestDistance >= best.distance + 1) {
            return best.code;
        }

        return '';
    }

    function normalizeCountryToIso(value) {
        const original = cellToString(value);
        const cacheKey = normalizeForMatch(original);
        if (countryNormalizationCache.has(cacheKey)) return countryNormalizationCache.get(cacheKey);

        if (!original) {
            countryNormalizationCache.set(cacheKey, 'UNKNOWN');
            return 'UNKNOWN';
        }

        const compactValue = compactCountryText(original);
        const upperCompact = compactValue.toUpperCase();

        if (upperCompact.length === 2 && ISO_ALPHA2_CODES.has(upperCompact)) {
            countryNormalizationCache.set(cacheKey, upperCompact);
            return upperCompact;
        }

        const codeTokens = normalizeForMatch(original)
            .toUpperCase()
            .match(/\b[A-Z]{2}\b/g) || [];
        const validTokenCodes = [...new Set(codeTokens.filter(code => ISO_ALPHA2_CODES.has(code)))];
        if (validTokenCodes.length === 1) {
            countryNormalizationCache.set(cacheKey, validTokenCodes[0]);
            return validTokenCodes[0];
        }

        const directAlias = getCountryAliasMap().get(compactValue);
        if (directAlias) {
            countryNormalizationCache.set(cacheKey, directAlias);
            return directAlias;
        }

        const fuzzyAlias = findFuzzyCountryCode(compactValue);
        const normalized = fuzzyAlias || 'UNKNOWN';
        countryNormalizationCache.set(cacheKey, normalized);
        return normalized;
    }

    function isOriginCountryHeader(header) {
        const compact = compactHeader(header);
        return compact === 'fechadeorigen' ||
            compact === 'paisdeorigen' ||
            compact === 'paisorigen' ||
            compact === 'countryoforigin' ||
            compact === 'origincountry' ||
            compact === 'nacionalidadorigen';
    }

    function isCountryField(header) {
        const compact = compactHeader(header);
        return isOriginCountryHeader(header) ||
            compact === 'nacionalidad' ||
            compact === 'paisdomicilio' ||
            compact === 'datosprofesionalesnacionalidad' ||
            compact.endsWith('nacionalidad');
    }

    function normalizeCountryColumnsInRow(row) {
        const normalizedRow = { ...row };
        Object.keys(normalizedRow).forEach(key => {
            if (isOriginCountryHeader(key) || (isCountryField(key) && cellToString(normalizedRow[key]))) {
                normalizedRow[key] = normalizeCountryToIso(normalizedRow[key]);
            }
        });
        return normalizedRow;
    }

    function normalizeCountryFields(newRow, targetToSource = {}) {
        Object.keys(newRow).forEach(header => {
            const sourceHeader = targetToSource[header];
            const shouldNormalizeOrigin = isOriginCountryHeader(header) || isOriginCountryHeader(sourceHeader);
            const shouldNormalizeCountryValue = isCountryField(header) && cellToString(newRow[header]) !== '';
            if (shouldNormalizeOrigin || shouldNormalizeCountryValue) {
                newRow[header] = normalizeCountryToIso(newRow[header]);
            }
        });
    }

    function buildCleanedData(raw) {
        const originalToClean = new Map();
        const usedCleanKeys = new Set();

        raw.forEach(row => {
            Object.keys(row).forEach(originalKey => {
                if (originalToClean.has(originalKey)) return;

                let cleanKey = cleanHeaderKey(originalKey);
                if (!cleanKey) cleanKey = 'Columna';

                let uniqueKey = cleanKey;
                let suffix = 2;
                while (usedCleanKeys.has(uniqueKey)) {
                    uniqueKey = `${cleanKey} (${suffix})`;
                    suffix += 1;
                }
                usedCleanKeys.add(uniqueKey);
                originalToClean.set(originalKey, uniqueKey);
            });
        });

        return raw.map(row => {
            const cleanRow = {};
            Object.keys(row).forEach(originalKey => {
                const targetKey = originalToClean.get(originalKey);
                if (targetKey !== undefined) {
                    cleanRow[targetKey] = row[originalKey];
                }
            });
            return cleanRow;
        });
    }

    function countHeaderKeywords(row) {
        const headerWords = [
            'nombre',
            'apellido',
            'apellidos',
            'cognom',
            'cognoms',
            'fecha',
            'nacimiento',
            'tutor',
            'tutora',
            'responsable',
            'telefono',
            'telefon',
            'teléfono',
            'correo',
            'email',
            'dni',
            'nif',
            'nie',
            'pasaporte',
            'iban',
            'direccion',
            'dirección',
            'domicilio',
            'sexo',
            'genero',
            'género',
            'poblacion',
            'población',
            'provincia',
            'curso',
            'horario'
        ];

        let count = 0;
        row.forEach(value => {
            const norm = normalizeForMatch(value);
            if (!norm) return;
            if (headerWords.some(word => norm.includes(normalizeForMatch(word)))) {
                count += 1;
            }
        });
        return count;
    }

    function detectHeaderRowIndex(rows) {
        let bestIndex = -1;
        let bestScore = -1;

        rows.slice(0, 25).forEach((row, index) => {
            const nonEmptyCount = row.filter(value => cellToString(value) !== '').length;
            if (nonEmptyCount === 0) return;

            const keywordCount = countHeaderKeywords(row);
            const textCount = row.filter(value => {
                const text = cellToString(value);
                return text !== '' && Number.isNaN(Number(text));
            }).length;
            const uniqueCount = new Set(row.map(cellToString).filter(Boolean)).size;
            const nextRowsWithData = rows
                .slice(index + 1, index + 6)
                .filter(nextRow => nextRow.some(value => cellToString(value) !== ''))
                .length;
            const score =
                (keywordCount * 8) +
                (textCount * 3) +
                Math.min(uniqueCount, 20) +
                Math.min(nonEmptyCount, 20) +
                (nextRowsWithData * 2) -
                (index * 0.1);

            if (score > bestScore) {
                bestScore = score;
                bestIndex = index;
            }
        });

        return bestIndex >= 0 ? bestIndex : 0;
    }

    function makeUniqueHeadersFromRow(headerRow) {
        const used = new Set();

        return headerRow.map((value, index) => {
            let baseHeader = cleanHeaderKey(value);
            if (!baseHeader) baseHeader = `Columna ${index + 1}`;

            let uniqueHeader = baseHeader;
            let suffix = 2;
            while (used.has(uniqueHeader)) {
                uniqueHeader = `${baseHeader} (${suffix})`;
                suffix += 1;
            }

            used.add(uniqueHeader);
            return uniqueHeader;
        });
    }

    function isGeneratedSheetHeader(header) {
        const value = cellToString(header);
        return value === '' || /^__EMPTY(?:_\d+)?$/.test(value);
    }

    function parseWorksheetClassic(sheet) {
        const raw = XLSX.utils.sheet_to_json(sheet, { defval: '' });
        if (!raw || raw.length === 0) return null;

        const rawHeaders = collectAllSourceKeys(raw);
        const meaningfulHeaders = rawHeaders.filter(header => !isGeneratedSheetHeader(header));
        if (meaningfulHeaders.length === 0) return null;

        const data = buildCleanedData(raw);
        const headers = collectAllSourceKeys(data);
        return { data, headers };
    }

    function parseWorksheetByDetectedHeader(sheet) {
        const rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: '',
            blankrows: false
        }).filter(row => row.some(value => cellToString(value) !== ''));

        return rowsToParsedData(rows);
    }

    function rowsToParsedData(rows) {
        rows = (rows || []).filter(row => row.some(value => cellToString(value) !== ''));

        if (!rows || rows.length === 0) {
            return { data: [], headers: [] };
        }

        const headerRowIndex = detectHeaderRowIndex(rows);
        const headerRow = rows[headerRowIndex] || [];
        const maxColumnCount = Math.max(
            headerRow.length,
            ...rows.slice(headerRowIndex + 1).map(row => row.length)
        );
        const paddedHeaderRow = Array.from({ length: maxColumnCount }, (_, index) =>
            headerRow[index] === undefined || headerRow[index] === null ? '' : headerRow[index]
        );
        const headers = makeUniqueHeadersFromRow(paddedHeaderRow);

        const data = rows.slice(headerRowIndex + 1)
            .map(row => {
                const output = {};
                headers.forEach((header, index) => {
                    output[header] = row[index] === undefined || row[index] === null ? '' : row[index];
                });
                return output;
            })
            .filter(row => Object.values(row).some(value => cellToString(value) !== ''));

        return { data, headers };
    }

    function parseWorksheet(sheet) {
        return parseWorksheetClassic(sheet) || parseWorksheetByDetectedHeader(sheet);
    }

    function worksheetToData(sheet) {
        return parseWorksheet(sheet).data;
    }

    function arrayBufferToBinaryString(buffer) {
        const bytes = new Uint8Array(buffer);
        const chunkSize = 32768;
        let binary = '';

        for (let i = 0; i < bytes.length; i += chunkSize) {
            const chunk = bytes.subarray(i, i + chunkSize);
            binary += String.fromCharCode.apply(null, chunk);
        }

        return binary;
    }

    function decodeTextFromArrayBuffer(buffer) {
        if (typeof TextDecoder !== 'undefined') {
            const utf8Text = new TextDecoder('utf-8').decode(buffer);
            const utf8ReplacementCount = (utf8Text.match(/\uFFFD/g) || []).length;

            if (utf8ReplacementCount > 0) {
                try {
                    const latinText = new TextDecoder('iso-8859-1').decode(buffer);
                    const latinReplacementCount = (latinText.match(/\uFFFD/g) || []).length;
                    if (latinReplacementCount < utf8ReplacementCount) return latinText;
                } catch (_) {
                    // Algunos navegadores no soportan la etiqueta iso-8859-1.
                }
            }

            return utf8Text;
        }

        return arrayBufferToBinaryString(buffer);
    }

    function countDelimiterOutsideQuotes(line, delimiter) {
        let count = 0;
        let inQuotes = false;

        for (let i = 0; i < line.length; i++) {
            const char = line[i];
            if (char === '"') {
                if (inQuotes && line[i + 1] === '"') {
                    i += 1;
                } else {
                    inQuotes = !inQuotes;
                }
                continue;
            }

            if (!inQuotes && char === delimiter) {
                count += 1;
            }
        }

        return count;
    }

    function detectTextDelimiter(text) {
        const sampleLines = text
            .replace(/^\uFEFF/, '')
            .replace(/\r\n/g, '\n')
            .replace(/\r/g, '\n')
            .split('\n')
            .filter(line => line.trim() !== '')
            .slice(0, 20);

        const candidates = [';', '\t', ','];
        let bestDelimiter = ',';
        let bestScore = -1;

        candidates.forEach(delimiter => {
            const score = sampleLines.reduce((sum, line) => sum + countDelimiterOutsideQuotes(line, delimiter), 0);
            if (score > bestScore) {
                bestScore = score;
                bestDelimiter = delimiter;
            }
        });

        return bestDelimiter;
    }

    function parseDelimitedText(text) {
        const normalizedText = String(text || '')
            .replace(/^\uFEFF/, '')
            .replace(/\r\n/g, '\n')
            .replace(/\r/g, '\n');
        const delimiter = detectTextDelimiter(normalizedText);
        const rows = [];
        let row = [];
        let field = '';
        let inQuotes = false;

        for (let i = 0; i < normalizedText.length; i++) {
            const char = normalizedText[i];

            if (char === '"') {
                if (inQuotes && normalizedText[i + 1] === '"') {
                    field += '"';
                    i += 1;
                } else {
                    inQuotes = !inQuotes;
                }
                continue;
            }

            if (!inQuotes && char === delimiter) {
                row.push(field.trim());
                field = '';
                continue;
            }

            if (!inQuotes && char === '\n') {
                row.push(field.trim());
                rows.push(row);
                row = [];
                field = '';
                continue;
            }

            field += char;
        }

        if (field !== '' || row.length > 0 || normalizedText.endsWith(delimiter)) {
            row.push(field.trim());
            rows.push(row);
        }

        return rows.filter(parsedRow => parsedRow.some(value => cellToString(value) !== ''));
    }

    function isDelimitedTextUpload(file, text) {
        const name = (file && file.name ? file.name : '').toLowerCase();
        if (/\.(csv|txt|tsv)$/.test(name)) return true;

        const sample = String(text || '').slice(0, 4096);
        const nullCount = (sample.match(/\u0000/g) || []).length;
        if (nullCount > 0) return false;

        return /[;\t,\n]/.test(sample);
    }

    function readWorkbookFromArrayBuffer(buffer) {
        const readOptions = { cellDates: true };
        const attempts = [
            () => XLSX.read(new Uint8Array(buffer), { ...readOptions, type: 'array' }),
            () => XLSX.read(buffer, { ...readOptions, type: 'array' }),
            () => XLSX.read(arrayBufferToBinaryString(buffer), { ...readOptions, type: 'binary' })
        ];
        let lastError = null;

        for (const attempt of attempts) {
            try {
                const candidateWorkbook = attempt();
                if (candidateWorkbook && candidateWorkbook.SheetNames && candidateWorkbook.SheetNames.length > 0) {
                    return candidateWorkbook;
                }
            } catch (error) {
                lastError = error;
            }
        }

        throw lastError || new Error('No se pudo interpretar el archivo como Excel o CSV.');
    }

    function parseFirstWorkbookSheet(candidateWorkbook) {
        const firstSheetName = candidateWorkbook.SheetNames[0];
        if (!firstSheetName) {
            return { data: [], headers: [] };
        }

        return parseWorksheet(candidateWorkbook.Sheets[firstSheetName]);
    }

    function shouldPreferTextParsing(parsedSheet, textParsedSheet) {
        if (!textParsedSheet || textParsedSheet.headers.length === 0) return false;
        if (!parsedSheet || parsedSheet.headers.length === 0) return true;

        const parsedHeaderText = parsedSheet.headers.join(' ');
        const parsedLooksJoined = parsedSheet.headers.length === 1 && /[;\t]/.test(parsedHeaderText);
        if (parsedLooksJoined) return true;

        return textParsedSheet.headers.length > parsedSheet.headers.length;
    }

    function parseUploadedFile(file, buffer) {
        let parsedWorkbook = null;
        let parsedSheet = null;
        let workbookError = null;

        try {
            parsedWorkbook = readWorkbookFromArrayBuffer(buffer);
            parsedSheet = parseFirstWorkbookSheet(parsedWorkbook);
        } catch (error) {
            workbookError = error;
        }

        const decodedText = decodeTextFromArrayBuffer(buffer);
        if (isDelimitedTextUpload(file, decodedText)) {
            const textParsedSheet = rowsToParsedData(parseDelimitedText(decodedText));
            if (shouldPreferTextParsing(parsedSheet, textParsedSheet)) {
                return {
                    workbook: parsedWorkbook,
                    parsedSheet: textParsedSheet
                };
            }
        }

        if (parsedSheet) {
            return {
                workbook: parsedWorkbook,
                parsedSheet
            };
        }

        if (workbookError) throw workbookError;

        return {
            workbook: null,
            parsedSheet: { data: [], headers: [] }
        };
    }

    function collectAllSourceKeys(rows) {
        const keys = new Set();
        rows.forEach(row => Object.keys(row).forEach(k => keys.add(k)));
        return [...keys];
    }

    function findFirstValueByHeader(row, predicate) {
        for (const key of Object.keys(row)) {
            const norm = normalizeKey(key);
            if (predicate(norm)) {
                const val = cellToString(row[key]);
                if (val) return val;
            }
        }
        return '';
    }

    function findNifInRow(row) {
        return findFirstValueByHeader(row, (norm) => {
            if (
                norm.includes('tutor') ||
                norm.includes('responsable') ||
                norm.includes('progenitor') ||
                norm.includes('representante')
            ) {
                return false;
            }

            return norm.includes('nif') ||
                norm.includes('dni') ||
                norm.includes('nie') ||
                norm.includes('identidad');
        });
    }

    function findSocioPasaporteInRow(row) {
        return findFirstValueByHeader(row, (norm) => {
            if (!norm.includes('socio')) return false;
            return norm.includes('numero') || norm.includes('num') || norm.includes('nº') || norm.includes('no');
        });
    }

    const DNI_CONTROL_LETTERS = 'TRWAGMYFPDXBNJZSQVHLCKE';
    const NIE_PREFIX_TO_NUMBER = { X: '0', Y: '1', Z: '2' };

    function normalizeSpanishDocument(value) {
        return cellToString(value)
            .toUpperCase()
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/[^A-Z0-9]/g, '');
    }

    function expectedDniLetter(numberText) {
        return DNI_CONTROL_LETTERS[Number(numberText) % 23];
    }

    function validateSpanishDniNie(value) {
        const original = cellToString(value);
        const normalized = normalizeSpanishDocument(original);

        if (!normalized) {
            return { hasValue: false, isValid: false, original: '', normalized: '' };
        }

        const dniMatch = normalized.match(/^(\d{1,8})([A-Z])$/);
        if (dniMatch) {
            const digits = dniMatch[1].padStart(8, '0');
            const letter = dniMatch[2];
            return {
                hasValue: true,
                isValid: letter === expectedDniLetter(digits),
                original,
                normalized: `${digits}${letter}`
            };
        }

        const nieMatch = normalized.match(/^([XYZ])(\d{1,7})([A-Z])$/);
        if (nieMatch) {
            const prefix = nieMatch[1];
            const digits = nieMatch[2].padStart(7, '0');
            const letter = nieMatch[3];
            const controlNumber = `${NIE_PREFIX_TO_NUMBER[prefix]}${digits}`;
            return {
                hasValue: true,
                isValid: letter === expectedDniLetter(controlNumber),
                original,
                normalized: `${prefix}${digits}${letter}`
            };
        }

        return { hasValue: true, isValid: false, original, normalized };
    }

    const TUTOR_TEMPLATE_HEADERS = [
        'Dni Socio',
        'Pasaporte Socio',
        'Nombre T1',
        'Apellidos T1',
        'Fecha Nacimiento T1',
        'Relacion T1',
        'Dni T1',
        'Pasaporte T1',
        'Tel prin. T1',
        'Tel sec. T1',
        'Email T1',
        'Nombre T2',
        'Apellidos T2',
        'Fecha Nacimiento T2',
        'Relacion T2',
        'Dni T2',
        'Pasaporte T2',
        'Tel Fijo T2',
        'Tel Movil T2',
        'Email T2'
    ];

    const TUTOR_ONLY_HEADERS = TUTOR_TEMPLATE_HEADERS.filter(header =>
        header !== 'Dni Socio' && header !== 'Pasaporte Socio'
    );

    const CUSTOM_SECTION_HEADERS = [
        'NIF',
        'Pasaporte socio',
        'UUID',
        'Fecha prueba',
        'Prueba',
        'Marca temporal',
        'Comentarios',
        'Evaluador'
    ];

    function getImportConfig(type = currentImportType) {
        if (type === 'tutors') {
            return {
                type,
                label: 'tutores',
                uploadTitle: 'Sube el archivo de tutores',
                uploadDescription: 'Selecciona el Excel o CSV con datos de tutores.',
                mappingDescription: 'Asigna las columnas de tu archivo a la plantilla de tutores.',
                targetHeader: 'Destino en plantilla de tutores',
                headers: TUTOR_TEMPLATE_HEADERS,
                downloadLabel: 'Descargar tutores',
                fileName: 'Plantilla_Tutores_Import.xlsx',
                sheetName: 'Tutores',
                allowExtraColumns: false
            };
        }

        if (type === 'customSections') {
            return {
                type,
                label: 'registros secciones personalizadas',
                uploadTitle: 'Sube el archivo de registros personalizados',
                uploadDescription: 'Selecciona el Excel o CSV con registros de secciones personalizadas.',
                mappingDescription: 'Asigna columnas a NIF, UUID, prueba, fecha, comentarios y evaluador.',
                targetHeader: 'Destino en registros personalizados',
                headers: CUSTOM_SECTION_HEADERS,
                downloadLabel: 'Descargar registros personalizados',
                fileName: 'Plantilla_Registros_Secciones_Personalizadas.xlsx',
                sheetName: 'Registros',
                allowExtraColumns: false
            };
        }

        return {
            type: 'associated',
            label: 'asociados',
            uploadTitle: 'Sube tu archivo de asociados',
            uploadDescription: 'Selecciona el archivo del club (.xlsx, .csv).',
            mappingDescription: 'Verifica y asigna las columnas de tu archivo a la Plantilla Universal.',
            targetHeader: 'Destino en Plantilla Universal',
            headers: finalHeaders,
            downloadLabel: 'Descargar asociados',
            fileName: 'Plantilla_Asociados_Import.xlsx',
            sheetName: 'Asociados',
            allowExtraColumns: true
        };
    }

    function getActiveTargetHeaders() {
        const config = getImportConfig();
        return getVisibleHeaders(config.headers, config.type);
    }

    function updateImportTypeUI() {
        const config = getImportConfig();
        uploadTitle.textContent = config.uploadTitle;
        uploadDescription.textContent = config.uploadDescription;
        mappingTitle.textContent = `Mapeo de ${config.label}`;
        mappingDescription.textContent = config.mappingDescription;
        mappingTargetHeader.textContent = config.targetHeader;
        downloadBtn.textContent = config.downloadLabel;
    }

    function compactHeader(str) {
        return normalizeForMatch(str).replace(/[^a-z0-9]/g, '');
    }

    function headerTokens(str) {
        return normalizeForMatch(str)
            .split(/[^a-z0-9]+/)
            .filter(Boolean);
    }

    function hasAnyToken(tokens, accepted) {
        return tokens.some(token => accepted.includes(token));
    }

    function hasTutorKeyword(tokens, compact) {
        return hasAnyToken(tokens, [
            'tutor',
            'tutora',
            'tutores',
            'responsable',
            'responsables',
            'progenitor',
            'progenitora',
            'progenitores',
            'representante',
            'legal',
            'guardian',
            'guardia'
        ]) ||
            compact.includes('tutor') ||
            compact.includes('tutora') ||
            compact.includes('responsable') ||
            compact.includes('progenitor') ||
            compact.includes('representante') ||
            compact.includes('responsablelegal');
    }

    function inferTutorGroupFromHeader(header) {
        const norm = normalizeForMatch(header);
        const compact = compactHeader(header);
        const tokens = headerTokens(header);

        if (/(^|[^a-z0-9])t\s*2($|[^a-z0-9])/.test(norm) ||
            compact.includes('tutor2') ||
            compact.includes('tutora2') ||
            compact.includes('responsable2') ||
            compact.includes('progenitor2') ||
            compact.endsWith('t2')) {
            return 2;
        }

        if (/(^|[^a-z0-9])t\s*1($|[^a-z0-9])/.test(norm) ||
            compact.includes('tutor1') ||
            compact.includes('tutora1') ||
            compact.includes('responsable1') ||
            compact.includes('progenitor1') ||
            compact.endsWith('t1')) {
            return 1;
        }

        if (hasAnyToken(tokens, ['madre', 'mare', 'mother'])) return 1;
        if (hasAnyToken(tokens, ['padre', 'pare', 'father'])) return 2;

        if (hasTutorKeyword(tokens, compact)) {
            if (hasAnyToken(tokens, ['2', 'segundo', 'segunda'])) return 2;
            return 1;
        }

        return null;
    }

    function classifyTutorHeaderField(header) {
        const tokens = headerTokens(header);
        const compact = compactHeader(header);

        if (hasAnyToken(tokens, ['pasaporte', 'passport'])) return 'passport';
        if (
            hasAnyToken(tokens, ['dni', 'nif', 'nie']) ||
            compact.includes('dni') ||
            compact.includes('nif') ||
            compact.includes('nie') ||
            compact.includes('documento') ||
            compact.includes('identidad')
        ) return 'dni';
        if (hasAnyToken(tokens, ['email', 'mail', 'correo']) || compact.includes('email')) return 'email';

        const isBirthDate = (hasAnyToken(tokens, ['fecha', 'data', 'date']) || compact.includes('fecha')) &&
            (hasAnyToken(tokens, ['nacimiento', 'naixement', 'birth']) || compact.includes('nac'));
        if (isBirthDate) return 'birthDate';

        if (hasAnyToken(tokens, ['relacion', 'parentesco', 'vinculo', 'vincle', 'relacio'])) return 'relation';

        const isPhone = tokens.some(token =>
            token === 'tel' ||
            token === 'telefono' ||
            token === 'telefon' ||
            token === 'phone' ||
            token === 'movil' ||
            token === 'mobile' ||
            token === 'celular' ||
            token === 'fijo' ||
            token.startsWith('tel')
        );
        if (isPhone) {
            if (hasAnyToken(tokens, ['sec', 'secundario', 'secundaria', 'secondary', '2'])) return 'phoneSecondary';
            if (hasAnyToken(tokens, ['fijo', 'fix', 'fixe', 'landline'])) return 'phoneFixed';
            if (hasAnyToken(tokens, ['movil', 'mobile', 'celular'])) return 'phoneMobile';
            return 'phonePrimary';
        }

        if (hasAnyToken(tokens, ['apellidos', 'apellido', 'cognoms', 'cognom', 'surname', 'surnames'])) return 'surname';
        if (hasAnyToken(tokens, ['nombre', 'nom', 'name'])) return 'name';

        if (hasTutorKeyword(tokens, compact)) return 'name';

        if (hasAnyToken(tokens, ['madre', 'mare', 'mother', 'padre', 'pare', 'father'])) return 'name';

        return '';
    }

    function getTutorHeaderInfo(header) {
        return {
            group: inferTutorGroupFromHeader(header),
            field: classifyTutorHeaderField(header),
            tokens: headerTokens(header),
            compact: compactHeader(header)
        };
    }

    function rowHasTutorMarker(row, tutorIndex) {
        return Object.keys(row).some(key => {
            if (!cellToString(row[key])) return false;

            const info = getTutorHeaderInfo(key);
            return info.group === tutorIndex && (
                info.field === 'name' ||
                hasTutorKeyword(info.tokens, info.compact)
            );
        });
    }

    function findTutorValueByField(row, tutorIndex, fields) {
        const acceptedFields = Array.isArray(fields) ? fields : [fields];

        for (const key of Object.keys(row)) {
            const value = cellToString(row[key]);
            if (!value) continue;

            const info = getTutorHeaderInfo(key);
            if (info.group !== tutorIndex) continue;
            if (acceptedFields.includes(info.field)) return value;
        }

        if (tutorIndex === 1 && rowHasTutorMarker(row, tutorIndex)) {
            const genericFields = ['phonePrimary', 'phoneSecondary', 'phoneFixed', 'phoneMobile', 'email'];
            if (acceptedFields.some(field => genericFields.includes(field))) {
                for (const key of Object.keys(row)) {
                    const value = cellToString(row[key]);
                    if (!value) continue;

                    const info = getTutorHeaderInfo(key);
                    if (info.group !== null) continue;
                    if (acceptedFields.includes(info.field)) return value;
                }
            }
        }

        return '';
    }

    function inferTutorRelation(row, tutorIndex) {
        const explicitRelation = findTutorValueByField(row, tutorIndex, 'relation');
        if (explicitRelation) return explicitRelation;

        for (const key of Object.keys(row)) {
            const value = cellToString(row[key]);
            if (!value) continue;

            const info = getTutorHeaderInfo(key);
            if (info.group !== tutorIndex) continue;

            if (hasAnyToken(info.tokens, ['madre', 'mare', 'mother'])) return 'Madre';
            if (hasAnyToken(info.tokens, ['padre', 'pare', 'father'])) return 'Padre';
            if (hasAnyToken(info.tokens, ['tutor', 'tutora', 'tutores'])) return 'Tutor';
            if (hasAnyToken(info.tokens, ['responsable', 'responsables'])) return 'Responsable';
            if (hasAnyToken(info.tokens, ['progenitor', 'progenitora', 'progenitores'])) return 'Progenitor';
            if (hasAnyToken(info.tokens, ['representante'])) return 'Representante';
        }

        return '';
    }

    function moveDocumentToTutorColumns(row, documentValue, dniHeader, passportHeader) {
        const validation = validateSpanishDniNie(documentValue);
        if (!validation.hasValue) return;

        if (validation.isValid) {
            row[dniHeader] = validation.normalized;
            return;
        }

        row[dniHeader] = '';
        if (!cellToString(row[passportHeader])) {
            row[passportHeader] = validation.normalized || validation.original;
        }
    }

    function findSocioDniInRow(row) {
        return findFirstValueByHeader(row, (norm) =>
            norm.includes('socio') &&
            (
                norm.includes('dni') ||
                norm.includes('nif') ||
                norm.includes('nie') ||
                norm.includes('identidad')
            )
        );
    }

    function findSocioPassportDocumentInRow(row) {
        return findFirstValueByHeader(row, (norm) =>
            norm.includes('socio') &&
            (
                norm.includes('pasaporte') ||
                norm.includes('passport')
            )
        );
    }

    function createEmptyTutorRow() {
        const row = {};
        TUTOR_TEMPLATE_HEADERS.forEach(header => {
            row[header] = '';
        });
        return row;
    }

    function splitFullPersonName(fullName) {
        const cleaned = cellToString(fullName).replace(/\s+/g, ' ').trim();
        if (!cleaned) return { name: '', surname: '' };

        if (cleaned.includes(',')) {
            const parts = cleaned.split(',').map(part => part.trim()).filter(Boolean);
            if (parts.length >= 2) {
                return {
                    name: parts.slice(1).join(' '),
                    surname: parts[0]
                };
            }
        }

        const parts = cleaned.split(' ');
        if (parts.length === 1) return { name: cleaned, surname: '' };

        const firstName = normalizeForMatch(parts[0]);
        const compoundFirstNames = ['maria', 'ma', 'm', 'jose', 'juan', 'ana'];
        const namePartCount = parts.length >= 4 && compoundFirstNames.includes(firstName) ? 2 : 1;

        return {
            name: parts.slice(0, namePartCount).join(' '),
            surname: parts.slice(namePartCount).join(' ')
        };
    }

    function buildTutorImportRow(sourceRow, associatedRow) {
        const tutorRow = createEmptyTutorRow();

        tutorRow['Dni Socio'] = cellToString(associatedRow['NIF']);
        tutorRow['Pasaporte Socio'] = cellToString(associatedRow['Pasaporte']);

        if (!tutorRow['Dni Socio']) {
            const socioDni = findSocioDniInRow(sourceRow);
            const validation = validateSpanishDniNie(socioDni);
            if (validation.isValid) {
                tutorRow['Dni Socio'] = validation.normalized;
            } else if (validation.hasValue && !tutorRow['Pasaporte Socio']) {
                tutorRow['Pasaporte Socio'] = validation.normalized || validation.original;
            }
        }

        if (!tutorRow['Pasaporte Socio']) {
            tutorRow['Pasaporte Socio'] = findSocioPassportDocumentInRow(sourceRow);
        }

        [1, 2].forEach(tutorIndex => {
            const suffix = `T${tutorIndex}`;

            tutorRow[`Nombre ${suffix}`] = findTutorValueByField(sourceRow, tutorIndex, 'name');
            tutorRow[`Apellidos ${suffix}`] = findTutorValueByField(sourceRow, tutorIndex, 'surname');
            tutorRow[`Fecha Nacimiento ${suffix}`] = formatDateToOfficial(findTutorValueByField(sourceRow, tutorIndex, 'birthDate'));
            tutorRow[`Relacion ${suffix}`] = inferTutorRelation(sourceRow, tutorIndex);
            tutorRow[`Pasaporte ${suffix}`] = findTutorValueByField(sourceRow, tutorIndex, 'passport');

            if (tutorRow[`Nombre ${suffix}`] && !tutorRow[`Apellidos ${suffix}`]) {
                const nameParts = splitFullPersonName(tutorRow[`Nombre ${suffix}`]);
                tutorRow[`Nombre ${suffix}`] = nameParts.name;
                tutorRow[`Apellidos ${suffix}`] = nameParts.surname;
            }

            moveDocumentToTutorColumns(
                tutorRow,
                findTutorValueByField(sourceRow, tutorIndex, 'dni'),
                `Dni ${suffix}`,
                `Pasaporte ${suffix}`
            );

            if (tutorIndex === 1) {
                tutorRow['Tel prin. T1'] = findTutorValueByField(sourceRow, tutorIndex, ['phonePrimary', 'phoneMobile', 'phoneFixed']);
                tutorRow['Tel sec. T1'] = findTutorValueByField(sourceRow, tutorIndex, 'phoneSecondary');
                tutorRow['Email T1'] = findTutorValueByField(sourceRow, tutorIndex, 'email');
            } else {
                tutorRow['Tel Fijo T2'] = findTutorValueByField(sourceRow, tutorIndex, ['phoneFixed', 'phonePrimary']);
                tutorRow['Tel Movil T2'] = findTutorValueByField(sourceRow, tutorIndex, ['phoneMobile', 'phoneSecondary', 'phonePrimary']);
                tutorRow['Email T2'] = findTutorValueByField(sourceRow, tutorIndex, 'email');
            }
        });

        const hasTutorData = TUTOR_ONLY_HEADERS.some(header => cellToString(tutorRow[header]) !== '');
        return hasTutorData ? tutorRow : null;
    }

    function buildTutorWorkbook(rows) {
        const sheetData = [
            TUTOR_TEMPLATE_HEADERS,
            ...rows.map(row => TUTOR_TEMPLATE_HEADERS.map(header => {
                const value = row[header];
                return value === undefined || value === null ? '' : String(value);
            }))
        ];

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(sheetData);
        ws['!cols'] = TUTOR_TEMPLATE_HEADERS.map(header => ({
            wch: Math.max(12, Math.min(24, header.length + 3))
        }));
        XLSX.utils.book_append_sheet(wb, ws, 'Tutores');
        return wb;
    }

    function applyNifPasaporteRules(newRow, sourceRow) {
        const existingNif = cellToString(newRow['NIF']);
        const existingPasaporte = cellToString(newRow['Pasaporte']);

        const autoNif = existingNif || findNifInRow(sourceRow);

        if (existingPasaporte) {
            newRow['Pasaporte'] = existingPasaporte;
        }

        if (autoNif) {
            const validation = validateSpanishDniNie(autoNif);
            if (validation.isValid) {
                newRow['NIF'] = validation.normalized;
                if (!existingPasaporte) newRow['Pasaporte'] = '';
                return;
            }

            newRow['NIF'] = '';
            if (!existingPasaporte) {
                newRow['Pasaporte'] = validation.normalized || validation.original;
            }
            return;
        }

        if (existingPasaporte) {
            return;
        }

        const autoPasaporte = findSocioPasaporteInRow(sourceRow);
        if (autoPasaporte) {
            newRow['Pasaporte'] = autoPasaporte;
        }
    }

    try {
        await loadUniversalTemplate();
    } catch (error) {
        console.error(error);
        uploadBtn.disabled = true;
        processBtn.disabled = true;
        showStatus('Error al cargar la plantilla universal: ' + error.message, 'error');
        return;
    }

    updateImportTypeUI();

    importTypeButtons.forEach(button => {
        button.addEventListener('click', () => {
            currentImportType = button.dataset.importType || 'associated';
            updateImportTypeUI();
            importTypeCard.classList.add('hidden');
            uploadCard.classList.remove('hidden');
            statusMsg.classList.add('hidden');
        });
    });

    uploadBtn.addEventListener('click', () => excelInput.click());

    excelInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file) return;

        fileNameDisplay.textContent = file.name;
        fileInfo.classList.remove('hidden');
        statusMsg.classList.add('hidden');
        processBtn.disabled = true;
        processBtn.textContent = 'Leyendo archivo...';
        workbook = null;
        originalData = null;
        sourceHeaders = [];

        const reader = new FileReader();
        reader.onload = (event) => {
            try {
                const parsedUpload = parseUploadedFile(file, event.target.result);
                workbook = parsedUpload.workbook;

                const parsedSheet = parsedUpload.parsedSheet;
                originalData = parsedSheet.data;
                sourceHeaders = parsedSheet.headers.length > 0
                    ? parsedSheet.headers
                    : (originalData.length > 0 ? collectAllSourceKeys(originalData) : []);

                if (sourceHeaders.length === 0) {
                    processBtn.disabled = true;
                    processBtn.textContent = 'Analizar Columnas';
                    showStatus('No se encontraron columnas con datos. Prueba a subir el Excel/CSV original, sin hojas completamente vacías.', 'error');
                    return;
                }

                processBtn.disabled = false;
                processBtn.textContent = 'Analizar Columnas';
                showStatus(`Archivo leído correctamente: ${sourceHeaders.length} columnas detectadas.`, 'success');
            } catch (err) {
                console.error(err);
                originalData = null;
                sourceHeaders = [];
                processBtn.disabled = true;
                processBtn.textContent = 'Analizar Columnas';
                showStatus('No se pudo leer el archivo: ' + err.message, 'error');
            }
        };
        reader.onerror = () => {
            processBtn.disabled = true;
            processBtn.textContent = 'Analizar Columnas';
            showStatus('Error al leer el archivo.', 'error');
        };
        reader.readAsArrayBuffer(file);
    });

    processBtn.addEventListener('click', () => {
        if (getActiveTargetHeaders().length === 0) {
            showStatus('La plantilla seleccionada no está disponible.', 'error');
            return;
        }

        if (!originalData || sourceHeaders.length === 0) {
            showStatus('El archivo está vacío o no se pudo leer.', 'error');
            return;
        }

        uploadCard.classList.add('hidden');
        mappingCard.classList.remove('hidden');
        renderFieldGroupToggles();
        generateMappingUI();
    });

    function collectMappingFromUI() {
        const containers = document.querySelectorAll('#mappingBody .multiselect-container');
        const mapping = {};
        containers.forEach(container => {
            const checked = container.querySelectorAll('input[type="checkbox"]:checked');
            mapping[container.dataset.sourceId] = Array.from(checked).map(cb => cb.value);
        });
        return mapping;
    }

    function findCheckboxByValue(container, value) {
        return Array.from(container.querySelectorAll('input[type="checkbox"]'))
            .find(checkbox => checkbox.value === value);
    }

    function setCheckboxSelected(checkbox, selected) {
        if (!checkbox) return;
        checkbox.checked = selected;
        const option = checkbox.closest('.multiselect-option');
        if (!option) return;
        option.classList.toggle('selected', selected);
    }

    function selectMappingTargets(container, targets) {
        const checkboxes = container.querySelectorAll('input[type="checkbox"]');
        checkboxes.forEach(checkbox => setCheckboxSelected(checkbox, false));

        const targetList = Array.isArray(targets) ? targets : [];
        let applied = false;

        targetList.forEach(target => {
            if (target === '__IGNORE__') return;
            if (target !== '__EXTRA__' && !isFieldEnabledForImport(target)) return;

            const checkbox = findCheckboxByValue(container, target);
            if (!checkbox) return;

            setCheckboxSelected(checkbox, true);
            applied = true;
        });

        const ignoreCheckbox = findCheckboxByValue(container, '__IGNORE__');
        if (!applied && ignoreCheckbox) {
            setCheckboxSelected(ignoreCheckbox, true);
        }

        updateTriggerText(container);
    }

    function populateCustomValueTargetSelect(select, selectedValue = '') {
        select.innerHTML = '';

        const defaultOpt = document.createElement('option');
        defaultOpt.value = '';
        defaultOpt.textContent = '-- Columna destino --';
        select.appendChild(defaultOpt);

        getActiveTargetHeaders().forEach(target => {
            const opt = document.createElement('option');
            opt.value = target;
            opt.textContent = target;
            select.appendChild(opt);
        });

        select.value = isFieldEnabledForImport(selectedValue) ? selectedValue : '';
    }

    function syncCustomValueTargetOptions() {
        document
            .querySelectorAll('.custom-value-row:not(.remove-word-row) .custom-value-select')
            .forEach(select => populateCustomValueTargetSelect(select, select.value));
    }

    function renderFieldGroupToggles() {
        if (!fieldGroupsPanel || !fieldGroupsContainer) return;

        const groups = getFieldGroupsForImportType();
        if (groups.length === 0) {
            fieldGroupsPanel.classList.add('hidden');
            fieldGroupsContainer.innerHTML = '';
            return;
        }

        const activeHeaders = getImportConfig().headers;
        fieldGroupsPanel.classList.remove('hidden');
        fieldGroupsContainer.innerHTML = '';

        groups.forEach(group => {
            const row = document.createElement('div');
            row.className = 'field-group-toggle-row';

            const text = document.createElement('div');
            text.className = 'field-group-toggle-text';

            const label = document.createElement('strong');
            label.textContent = group.toggleLabel;

            const count = group.fields.filter(field =>
                activeHeaders.some(header => normalizeKey(header) === normalizeKey(field))
            ).length;
            const meta = document.createElement('span');
            meta.textContent = `${count} campos`;

            text.appendChild(label);
            text.appendChild(meta);

            const switchLabel = document.createElement('label');
            switchLabel.className = 'field-group-switch';
            switchLabel.setAttribute('aria-label', group.toggleLabel);

            const input = document.createElement('input');
            input.type = 'checkbox';
            input.checked = fieldGroupState[group.id] !== false;

            const slider = document.createElement('span');
            slider.className = 'field-group-slider';

            input.addEventListener('change', () => {
                const currentMapping = collectMappingFromUI();
                fieldGroupState[group.id] = input.checked;
                generateMappingUI(currentMapping);
                syncCustomValueTargetOptions();
            });

            switchLabel.appendChild(input);
            switchLabel.appendChild(slider);

            row.appendChild(text);
            row.appendChild(switchLabel);
            fieldGroupsContainer.appendChild(row);
        });
    }

    function updateTriggerText(container) {
        const triggerText = container.querySelector('.multiselect-text');
        const checkedCheckboxes = container.querySelectorAll('.multiselect-dropdown input[type="checkbox"]:checked');
        
        if (checkedCheckboxes.length === 0) {
            triggerText.textContent = '🚫 No usar esta columna';
            const ignoreCheckbox = container.querySelector('input[value="__IGNORE__"]');
            if (ignoreCheckbox) {
                ignoreCheckbox.checked = true;
                ignoreCheckbox.closest('.multiselect-option').classList.add('selected');
            }
            return;
        }

        const values = Array.from(checkedCheckboxes).map(cb => cb.value);
        if (values.includes('__IGNORE__')) {
            triggerText.textContent = '🚫 No usar esta columna';
        } else if (values.includes('__EXTRA__')) {
            triggerText.textContent = '➕ Columna extra';
        } else {
            const displayNames = Array.from(checkedCheckboxes).map(cb => {
                const val = cb.value;
                return val === '__APELLIDO2__' ? 'Apellidos (2ª parte)' : val;
            });
            triggerText.textContent = displayNames.join(', ');
        }
    }

    function setupMultiselectEvents(container) {
        const trigger = container.querySelector('.multiselect-trigger');
        const dropdown = container.querySelector('.multiselect-dropdown');
        
        trigger.addEventListener('click', (e) => {
            e.stopPropagation();
            document.querySelectorAll('.multiselect-container').forEach(c => {
                if (c !== container) {
                    c.classList.remove('open');
                    const otherDropdown = c.querySelector('.multiselect-dropdown');
                    if (otherDropdown) otherDropdown.classList.add('hidden');
                }
            });
            container.classList.toggle('open');
            dropdown.classList.toggle('hidden');
        });

        dropdown.addEventListener('click', (e) => {
            e.stopPropagation();
        });

        const checkboxes = container.querySelectorAll('input[type="checkbox"]');
        checkboxes.forEach(cb => {
            cb.addEventListener('change', () => {
                const isChecked = cb.checked;
                const value = cb.value;
                const optionLabel = cb.closest('.multiselect-option');

                if (isChecked) {
                    optionLabel.classList.add('selected');
                    
                    if (value === '__IGNORE__') {
                        checkboxes.forEach(otherCb => {
                            if (otherCb !== cb) {
                                otherCb.checked = false;
                                otherCb.closest('.multiselect-option').classList.remove('selected');
                            }
                        });
                    } else if (value === '__EXTRA__') {
                        checkboxes.forEach(otherCb => {
                            if (otherCb !== cb) {
                                otherCb.checked = false;
                                otherCb.closest('.multiselect-option').classList.remove('selected');
                            }
                        });
                    } else {
                        const ignoreCb = container.querySelector('input[value="__IGNORE__"]');
                        const extraCb = container.querySelector('input[value="__EXTRA__"]');
                        if (ignoreCb) {
                            ignoreCb.checked = false;
                            ignoreCb.closest('.multiselect-option').classList.remove('selected');
                        }
                        if (extraCb) {
                            extraCb.checked = false;
                            extraCb.closest('.multiselect-option').classList.remove('selected');
                        }
                    }
                } else {
                    optionLabel.classList.remove('selected');
                    const checkedCount = container.querySelectorAll('.multiselect-dropdown input[type="checkbox"]:checked').length;
                    if (checkedCount === 0) {
                        const ignoreCb = container.querySelector('input[value="__IGNORE__"]');
                        if (ignoreCb) {
                            ignoreCb.checked = true;
                            ignoreCb.closest('.multiselect-option').classList.add('selected');
                        }
                    }
                }

                updateTriggerText(container);
            });
        });
    }

    // Global listener to close dropdowns when clicking outside
    document.addEventListener('click', () => {
        document.querySelectorAll('.multiselect-container').forEach(c => {
            c.classList.remove('open');
            const d = c.querySelector('.multiselect-dropdown');
            if (d) d.classList.add('hidden');
        });
    });

    function generateMappingUI(preferredMapping = null) {
        mappingBody.innerHTML = '';
        const config = getImportConfig();
        const targetHeaders = getActiveTargetHeaders();

        sourceHeaders.forEach(sourceHeader => {
            const tr = document.createElement('tr');

            const tdSource = document.createElement('td');
            tdSource.textContent = sourceHeader;
            tr.appendChild(tdSource);

            const tdTarget = document.createElement('td');
            
            const container = document.createElement('div');
            container.className = 'multiselect-container';
            container.dataset.sourceId = sourceHeader;

            const trigger = document.createElement('div');
            trigger.className = 'multiselect-trigger';
            trigger.innerHTML = `
                <span class="multiselect-text">🚫 No usar esta columna</span>
                <svg class="chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"></polyline></svg>
            `;
            
            const dropdown = document.createElement('div');
            dropdown.className = 'multiselect-dropdown hidden';

            const ignoreLabel = document.createElement('label');
            ignoreLabel.className = 'multiselect-option special selected';
            ignoreLabel.innerHTML = `
                <input type="checkbox" value="__IGNORE__" checked>
                <span>🚫 No usar esta columna</span>
            `;
            dropdown.appendChild(ignoreLabel);

            if (config.allowExtraColumns) {
                const extraLabel = document.createElement('label');
                extraLabel.className = 'multiselect-option special';
                extraLabel.innerHTML = `
                    <input type="checkbox" value="__EXTRA__">
                    <span>-- Añadir como columna extra al final --</span>
                `;
                dropdown.appendChild(extraLabel);
            }

            const divider = document.createElement('div');
            divider.className = 'multiselect-divider';
            dropdown.appendChild(divider);

            const listContainer = document.createElement('div');
            listContainer.className = 'multiselect-options-list';

            const allTargets = config.type === 'associated' ? [...targetHeaders, '__APELLIDO2__'] : [...targetHeaders];

            let bestMatch = '';
            let bestMatchScore = 0;

            allTargets.forEach(target => {
                const optLabel = document.createElement('label');
                optLabel.className = 'multiselect-option';
                const displayName = target === '__APELLIDO2__' ? 'Apellidos (Segunda Parte)' : target;
                optLabel.innerHTML = `
                    <input type="checkbox" value="${target}">
                    <span>${displayName}</span>
                `;
                listContainer.appendChild(optLabel);

                const score = calculateMatchScore(sourceHeader, target);
                if (score > bestMatchScore) {
                    bestMatchScore = score;
                    bestMatch = target;
                }
            });
            
            dropdown.appendChild(listContainer);
            container.appendChild(trigger);
            container.appendChild(dropdown);
            tdTarget.appendChild(container);
            tr.appendChild(tdTarget);
            mappingBody.appendChild(tr);

            if (preferredMapping && Array.isArray(preferredMapping[sourceHeader])) {
                selectMappingTargets(container, preferredMapping[sourceHeader]);
            } else if (bestMatch && bestMatchScore >= 80) {
                selectMappingTargets(container, [bestMatch]);
            } else {
                updateTriggerText(container);
            }
            setupMultiselectEvents(container);
        });
    }

    function calculateMatchScore(sourceHeader, targetId) {
        const s = normalizeForMatch(sourceHeader);
        const t = normalizeForMatch(targetId === '__APELLIDO2__' ? 'apellido 2' : targetId);
        const sc = compactHeader(sourceHeader);
        const tc = compactHeader(targetId === '__APELLIDO2__' ? 'apellido 2' : targetId);
        const isDuplicateSource = /\(\d+\)\s*$/.test(s);

        if (s === t) return 100;
        if (sc === tc) return 100;

        if (t === 'apellido 2' && (s === 'apellido 2' || s.includes('segundo') || s.includes('cognom 2') || s === 'apellido2')) return 90;

        if (t === 'nombre' && !isDuplicateSource && (s === 'nombre' || s === 'name' || s === 'nom')) return 95;
        if (t === 'apellidos' && !isDuplicateSource && (s === 'apellido 1' || s === 'apellido1' || s === 'apellidos' || s === 'cognoms' || s === 'cognom 1' || s === 'cognom1' || s === 'cognom' || s === 'apellido')) return 90;
        if (isOriginCountryHeader(sourceHeader) && t === 'nacionalidad') return 92;
        if (isOriginCountryHeader(sourceHeader) && t.includes('nacionalidad')) return 88;
        if ((t === 'nif' || t.includes('dni')) &&
            !sc.includes('tutor') &&
            !sc.includes('responsable') &&
            !sc.includes('progenitor') &&
            !sc.includes('representante') &&
            (s === 'dni' || s === 'nif' || s === 'nie' || s.includes('identidad'))
        ) return 90;
        if (t === 'genero' && (s === 'sexo' || s === 'genero' || s === 'género')) return 90;
        if (t.includes('fecha nacimiento') && (s.includes('nacimiento') || s.includes('naixement'))) return 85;
        if (t.includes('telefono principal') && (s.includes('telefono') || s.includes('teléfono') || s === 'movil' || s === 'móvil' || s === 'tel')) return 90;
        if (t === 'email' && (s === 'email' || s === 'correo' || s === 'e-mail')) return 90;
        if (t === 'iban' && (s.includes('iban') || s.includes('cuenta'))) return 90;
        if (t === 'domicilio' && (s.includes('domicilio') || s.includes('direccion') || s.includes('dirección') || s === 'carrer')) return 90;
        if (t.includes('codigo postal') && (s.includes('codigo postal') || s === 'cp' || s === 'c.p.')) return 90;
        if (t === 'municipio' && (s === 'municipio' || s === 'ciudad' || s.includes('poblacion') || s.includes('població'))) return 90;
        if (t === 'observaciones' && s.includes('observacion')) return 90;
        if (t.includes('pasaporte') && (s.includes('pasaporte') || s.includes('passport'))) return 90;
        if (t === 'uuid' && (s === 'uuid' || s.includes('id') || sc.includes('uuid'))) return 90;
        if (t === 'fecha prueba' && (s.includes('fecha prueba') || s.includes('fecha') || s.includes('data'))) return 88;
        if (t === 'prueba' && (s.includes('prueba') || s.includes('test') || s.includes('curso') || s.includes('actividad'))) return 88;
        if (t === 'marca temporal' && (s.includes('marca temporal') || s.includes('timestamp') || s.includes('fecha') || s.includes('hora'))) return 86;
        if (t === 'comentarios' && (s.includes('comentario') || s.includes('observacion') || s.includes('nota'))) return 90;
        if (t === 'evaluador' && (s.includes('evaluador') || s.includes('profesor') || s.includes('monitor'))) return 90;
        if (tc === 'nombret1' && (sc.includes('tutor') || sc.includes('responsable') || sc.includes('progenitor'))) return 90;
        if (tc === 'dnit1' && (sc.includes('dnitutor') || sc.includes('niftutor') || sc.includes('nietutor'))) return 92;
        if (tc === 'emailt1' && (s.includes('correo') || s.includes('email'))) return 86;
        if (tc === 'telprint1' && (s.includes('telefono') || sc.includes('telefon') || sc.includes('tel'))) return 86;

        if (!isDuplicateSource && t.length > 4 && s.length > 4) {
            if (t.includes(s) || s.includes(t)) return 80;
        }

        return 0;
    }

    addCustomValueBtn.addEventListener('click', () => {
        const row = document.createElement('div');
        row.className = 'custom-value-row';

        const select = document.createElement('select');
        select.className = 'mapping-select custom-value-select';
        populateCustomValueTargetSelect(select);

        const searchInput = document.createElement('input');
        searchInput.type = 'text';
        searchInput.className = 'custom-value-input custom-value-search-input';
        searchInput.placeholder = 'Texto a buscar (vacío = valor fijo)';

        const modeSelect = document.createElement('select');
        modeSelect.className = 'mapping-select custom-value-mode-select';

        const numberOpt = document.createElement('option');
        numberOpt.value = 'number';
        numberOpt.textContent = '🔢 Número';
        modeSelect.appendChild(numberOpt);

        const textOpt = document.createElement('option');
        textOpt.value = 'text';
        textOpt.textContent = '📝 Texto';
        modeSelect.appendChild(textOpt);

        const valueInput = document.createElement('input');
        valueInput.type = 'number';
        valueInput.className = 'custom-value-input custom-value-value-input custom-value-number-input';
        valueInput.placeholder = 'Nº';
        valueInput.step = 'any';

        modeSelect.addEventListener('change', () => {
            valueInput.value = '';
            if (modeSelect.value === 'text') {
                valueInput.type = 'text';
                valueInput.placeholder = 'Texto';
                valueInput.classList.remove('custom-value-number-input');
            } else {
                valueInput.type = 'number';
                valueInput.placeholder = 'Nº';
                valueInput.classList.add('custom-value-number-input');
            }
        });

        const deleteBtn = document.createElement('button');
        deleteBtn.type = 'button';
        deleteBtn.className = 'btn-delete';
        deleteBtn.textContent = 'X';
        deleteBtn.onclick = () => row.remove();

        row.appendChild(select);
        row.appendChild(searchInput);
        row.appendChild(modeSelect);
        row.appendChild(valueInput);
        row.appendChild(deleteBtn);

        customValuesContainer.appendChild(row);
    });

    addRemoveWordBtn.addEventListener('click', () => {
        const row = document.createElement('div');
        row.className = 'custom-value-row remove-word-row';

        const textInput = document.createElement('input');
        textInput.type = 'text';
        textInput.className = 'custom-value-input remove-word-input';
        textInput.placeholder = 'Palabra o texto (ej: N/A, xxxx, -)';

        const modeSelect = document.createElement('select');
        modeSelect.className = 'mapping-select remove-word-mode-select';

        const exactOpt = document.createElement('option');
        exactOpt.value = 'exact';
        exactOpt.textContent = 'Coincidencia exacta';
        modeSelect.appendChild(exactOpt);

        const containsOpt = document.createElement('option');
        containsOpt.value = 'contains';
        containsOpt.textContent = 'Contiene texto';
        modeSelect.appendChild(containsOpt);

        const deleteBtn = document.createElement('button');
        deleteBtn.type = 'button';
        deleteBtn.className = 'btn-delete';
        deleteBtn.textContent = 'X';
        deleteBtn.onclick = () => row.remove();

        row.appendChild(textInput);
        row.appendChild(modeSelect);
        row.appendChild(deleteBtn);

        removeWordsContainer.appendChild(row);
    });

    // ─── Chat de Transformaciones ───────────────────────────────────────────

    function resolveColumnName(name, candidates) {
        const search = normalizeKey(name);
        if (!search) return name;

        for (const candidate of candidates) {
            if (normalizeKey(candidate) === search) return candidate;
        }

        let bestMatch = null;
        let bestScore = 0;

        for (const candidate of candidates) {
            const norm = normalizeForMatch(candidate);
            const query = normalizeForMatch(name);
            if (norm === query) return candidate;
            if (norm.includes(query) || query.includes(norm)) {
                const score = Math.min(norm.length, query.length);
                if (score > bestScore) {
                    bestScore = score;
                    bestMatch = candidate;
                }
            }
        }

        return bestMatch || name;
    }

    function parseTextToNumberMappings(text) {
        const mappings = [];
        const parts = text.split(/,\s*(?=[^,]+?\s+a\s+)/i);

        parts.forEach(part => {
            const match = part.trim().match(/^(.+?)\s+a\s+(-?\d+(?:\.\d+)?)$/i);
            if (!match) return;
            const searchText = match[1].trim();
            const parsed = Number(match[2]);
            mappings.push({
                searchText,
                number: Number.isFinite(parsed) ? parsed : match[2]
            });
        });

        return mappings;
    }

    const TRANSFORMATION_PARSERS = [
        {
            type: 'text_to_number',
            test: (msg) => /convierte?\s+.+\s+en\s+(?:la\s+)?columna\s+/i.test(msg),
            parse(message) {
                const match = message.match(/^convierte?\s+(.+)\s+en\s+(?:la\s+)?columna\s+(.+)$/i);
                if (!match) return null;

                const mappings = parseTextToNumberMappings(match[1]);
                if (mappings.length === 0) return null;

                return {
                    type: 'text_to_number',
                    targetColumn: match[2].trim(),
                    mappings
                };
            },
            describe(rule) {
                const pairs = rule.mappings.map(m => `"${m.searchText}" → ${m.number}`).join(', ');
                return `Convertir texto a número en "${rule.targetColumn}": ${pairs}.`;
            }
        },
        {
            type: 'filter_rows',
            test: (msg) => /elimina(?:r)?\s+(?:todas?\s+las?\s+)?filas?\s+donde/i.test(msg),
            parse(message) {
                const match = message.match(/^elimina(?:r)?\s+(?:todas?\s+las?\s+)?filas?\s+donde\s+(.+?)\s+(?:sea|es|ser|tenga|tengan)\s+(.+)$/i);
                if (!match) return null;

                return {
                    type: 'filter_rows',
                    column: match[1].trim(),
                    value: match[2].trim().replace(/^["']|["']$/g, ''),
                    mode: 'exact'
                };
            },
            describe(rule) {
                return `Eliminar filas donde "${rule.column}" sea "${rule.value}".`;
            }
        },
        {
            type: 'combine_columns',
            test: (msg) => /^combina?\s+.+\s+en\s+(?:una\s+)?columna/i.test(msg),
            parse(message) {
                const match = message.match(/^combina?\s+(.+?)\s+en\s+(?:una\s+)?columna\s+(?:llamada\s+)?(.+)$/i);
                if (!match) return null;

                const sources = match[1]
                    .split(/\s+y\s+|,\s*/i)
                    .map(s => s.trim())
                    .filter(Boolean);

                if (sources.length < 2) return null;

                return {
                    type: 'combine_columns',
                    sources,
                    target: match[2].trim().replace(/^["']|["']$/g, ''),
                    separator: ' '
                };
            },
            describe(rule) {
                return `Combinar ${rule.sources.map(s => `"${s}"`).join(' + ')} → "${rule.target}".`;
            }
        },
        {
            type: 'default_if_empty',
            test: (msg) => /^si\s+.+\s+vac[ií]o/i.test(msg),
            parse(message) {
                const match = message.match(/^si\s+(.+?)\s+(?:est[aá]\s+)?vac[ií]o,?\s+(?:pon|asigna|coloca|usa)\s+(.+)$/i);
                if (!match) return null;

                return {
                    type: 'default_if_empty',
                    column: match[1].trim(),
                    defaultValue: match[2].trim().replace(/^["']|["']$/g, '')
                };
            },
            describe(rule) {
                return `Si "${rule.column}" está vacío, usar "${rule.defaultValue}".`;
            }
        },
        {
            type: 'extract_numbers',
            test: (msg) => /extrae?\s+(?:solo\s+)?(?:los\s+)?n[uú]meros?/i.test(msg),
            parse(message) {
                const match = message.match(/^extrae?\s+(?:solo\s+)?(?:los\s+)?n[uú]meros?\s+(?:de\s+)?(?:la\s+)?columna\s+(.+)$/i);
                if (!match) return null;

                return {
                    type: 'extract_numbers',
                    column: match[1].trim().replace(/^["']|["']$/g, '')
                };
            },
            describe(rule) {
                return `Extraer solo números de "${rule.column}".`;
            }
        },
        {
            type: 'remove_value',
            test: (msg) => /elimina(?:r)?\s+(?:el\s+)?(?:valor|texto|palabra)/i.test(msg) && !/filas?\s+donde/i.test(msg),
            parse(message) {
                const match = message.match(/^elimina(?:r)?\s+(?:el\s+)?(?:valor|texto|palabra)\s+(.+?)(?:\s+(?:en\s+(?:todas?\s+las?\s+)?columnas?|de\s+(?:todas?\s+las?\s+)?columnas?))?\.?$/i);
                if (!match) return null;

                return {
                    type: 'remove_value',
                    text: match[1].trim().replace(/^["']|["']$/g, ''),
                    mode: 'exact'
                };
            },
            describe(rule) {
                return `Vaciar celdas con valor "${rule.text}" (coincidencia exacta).`;
            }
        }
    ];

    function describeChatRule(rule) {
        const parser = TRANSFORMATION_PARSERS.find(p => p.type === rule.type);
        return parser ? parser.describe(rule) : 'Regla personalizada.';
    }

    function parseChatMessage(message) {
        const trimmed = message.trim();
        if (!trimmed) {
            return { ok: false, reply: 'Escribe una instrucción para continuar.' };
        }

        if (/^(limpiar|borrar|resetear)\s+reglas?$/i.test(trimmed)) {
            chatRules = [];
            updateChatActiveRulesUI();
            return { ok: true, reply: 'He eliminado todas las reglas del chat. Puedes escribir nuevas instrucciones.' };
        }

        if (/^(listar|mostrar|ver)\s+reglas?$/i.test(trimmed)) {
            if (chatRules.length === 0) {
                return { ok: true, reply: 'No hay reglas activas todavía.' };
            }
            const list = chatRules.map((rule, i) => `${i + 1}. ${describeChatRule(rule)}`).join('\n');
            return { ok: true, reply: `Reglas activas (${chatRules.length}):\n${list}` };
        }

        for (const parser of TRANSFORMATION_PARSERS) {
            if (!parser.test(trimmed)) continue;
            const rule = parser.parse(trimmed);
            if (!rule) continue;

            chatRules.push(rule);
            updateChatActiveRulesUI();

            return {
                ok: true,
                reply: `Entendido. Al transformar aplicaré:\n• ${describeChatRule(rule)}\n\nReglas activas: ${chatRules.length}. Puedes añadir más instrucciones o pulsar "Confirmar y Transformar".`
            };
        }

        return {
            ok: false,
            reply: 'No he podido interpretar esa instrucción. Prueba con frases como:\n• Convierte X a 1, Y a 2 en la columna Tipo\n• Elimina todas las filas donde Estado sea Inactivo\n• Combina Nombre y Apellidos en una columna llamada Nombre Completo\n• Si Email está vacío, pon no-disponible@club.com\n• Extrae solo los números de la columna Teléfono'
        };
    }

    function appendChatMessage(text, role = 'assistant') {
        const wrapper = document.createElement('div');
        wrapper.className = `chat-message ${role}`;

        const bubble = document.createElement('div');
        bubble.className = 'chat-bubble';
        bubble.textContent = text;

        wrapper.appendChild(bubble);
        chatMessages.appendChild(wrapper);
        chatMessages.scrollTop = chatMessages.scrollHeight;
    }

    function updateChatActiveRulesUI() {
        if (chatRules.length === 0) {
            chatActiveRules.classList.add('hidden');
            chatActiveRules.innerHTML = '';
            return;
        }

        chatActiveRules.classList.remove('hidden');
        chatActiveRules.innerHTML = chatRules
            .map((rule, index) => `<span class="chat-rule-badge">${index + 1}. ${describeChatRule(rule)}</span>`)
            .join('');
    }

    chatForm.addEventListener('submit', (e) => {
        e.preventDefault();
        const message = chatInput.value.trim();
        if (!message) return;

        appendChatMessage(message, 'user');
        chatInput.value = '';

        const result = parseChatMessage(message);
        appendChatMessage(result.reply, result.ok ? 'assistant' : 'error');
    });

    chatInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            chatForm.requestSubmit();
        }
    });

    clearChatRulesBtn.addEventListener('click', () => {
        chatRules = [];
        updateChatActiveRulesUI();
        appendChatMessage('He eliminado todas las reglas del chat.', 'assistant');
    });

    function mergeRemoveRules(baseRules, chatRulesList) {
        const merged = [...baseRules];
        chatRulesList.forEach(rule => {
            if (rule.type === 'remove_value') {
                merged.push({ text: rule.text, mode: rule.mode || 'exact' });
            }
        });
        return merged;
    }

    function mergeCustomRules(baseRules, chatRulesList) {
        const merged = [...baseRules];
        chatRulesList.forEach(rule => {
            if (rule.type !== 'text_to_number') return;
            const target = rule.targetColumn;
            rule.mappings.forEach(mapping => {
                merged.push({
                    target,
                    searchText: mapping.searchText,
                    isFixed: false,
                    number: mapping.number
                });
            });
        });
        return merged;
    }

    function applyChatFilterRows(data, rules, sourceColumns) {
        let result = data;
        rules.forEach(rule => {
            if (rule.type !== 'filter_rows') return;

            const column = resolveColumnName(rule.column, sourceColumns);
            result = result.filter(row => {
                const value = cellToString(row[column]);
                const normValue = normalizeForMatch(value);
                const normSearch = normalizeForMatch(rule.value);

                if (rule.mode === 'contains') {
                    return !normValue.includes(normSearch);
                }
                return normValue !== normSearch;
            });
        });
        return result;
    }

    function applyChatRowRules(newRow, sourceRow, rules, outputColumns) {
        rules.forEach(rule => {
            if (rule.type === 'combine_columns') {
                const parts = rule.sources.map(sourceName => {
                    const col = resolveColumnName(sourceName, outputColumns);
                    return cellToString(newRow[col]);
                }).filter(Boolean);

                newRow[rule.target] = parts.join(rule.separator || ' ');
            }

            if (rule.type === 'default_if_empty') {
                const col = resolveColumnName(rule.column, outputColumns);
                if (!cellToString(newRow[col])) {
                    newRow[col] = rule.defaultValue;
                }
            }

            if (rule.type === 'extract_numbers') {
                const col = resolveColumnName(rule.column, outputColumns);
                const value = cellToString(newRow[col]);
                newRow[col] = value.replace(/\D/g, '');
            }
        });
    }

    function collectChatExtraHeaders(rules, existingHeaders) {
        const extras = [];
        const existingNorm = new Set(existingHeaders.map(normalizeKey));

        const addColumn = (name) => {
            if (!name) return;
            if (!isFieldEnabledForImport(name)) return;

            const norm = normalizeKey(name);
            if (!existingNorm.has(norm) && !extras.some(h => normalizeKey(h) === norm)) {
                extras.push(name);
                existingNorm.add(norm);
            }
        };

        rules.forEach(rule => {
            if (rule.type === 'combine_columns') addColumn(rule.target);
            if (rule.type === 'text_to_number') addColumn(rule.targetColumn);
        });

        return extras;
    }

    confirmMappingBtn.addEventListener('click', () => {
        try {
            const mapping = collectMappingFromUI();

            const customValueRows = document.querySelectorAll('.custom-value-row:not(.remove-word-row)');
            const customRules = [];
            customValueRows.forEach(row => {
                const target = row.querySelector('.custom-value-select').value;
                const searchText = row.querySelector('.custom-value-search-input').value.trim();
                const modeSelect = row.querySelector('.custom-value-mode-select');
                const mode = modeSelect ? modeSelect.value : 'number';
                const valueInput = row.querySelector('.custom-value-value-input');
                const valRaw = valueInput ? valueInput.value.trim() : '';

                if (!target || valRaw === '') return;

                let parsedValue = valRaw;
                if (mode === 'number') {
                    const parsedNumber = Number(valRaw);
                    if (Number.isFinite(parsedNumber)) {
                        parsedValue = parsedNumber;
                    }
                }

                customRules.push({
                    target,
                    searchText,
                    isFixed: searchText === '',
                    number: parsedValue
                });
            });

            const removeWordRows = document.querySelectorAll('.remove-word-row');
            const removeRules = [];
            removeWordRows.forEach(row => {
                const text = row.querySelector('.remove-word-input').value.trim();
                const mode = row.querySelector('.remove-word-mode-select').value;
                if (!text) return;
                removeRules.push({ text, mode });
            });

            processImportData(originalData, mapping, customRules, removeRules, chatRules);

            downloadTutorsBtn.classList.add('hidden');
            tutorsInfo.classList.add('hidden');
            tutorsInfo.textContent = '';

            mappingCard.classList.add('hidden');
            downloadCard.classList.remove('hidden');
            showStatus('Transformación completada con éxito', 'success');
        } catch (error) {
            console.error(error);
            showStatus('Error al procesar el archivo: ' + error.message, 'error');
        }
    });

    resetBtn.addEventListener('click', () => {
        location.reload();
    });

    function showStatus(msg, type) {
        statusMsg.textContent = msg;
        statusMsg.className = 'status-msg ' + type;
        statusMsg.classList.remove('hidden');
    }

    function rowMatchesSearchText(sourceRow, searchText) {
        const normalizedSearch = normalizeForMatch(searchText);
        if (!normalizedSearch) return false;

        for (const col of Object.keys(sourceRow)) {
            const cellValue = cellToString(sourceRow[col]);
            if (!cellValue) continue;

            const normalizedCell = normalizeForMatch(cellValue);
            if (normalizedCell === normalizedSearch || normalizedCell.includes(normalizedSearch)) {
                return true;
            }
        }
        return false;
    }

    function applyCustomConversionRules(newRow, sourceRow, customRules, targetToSource) {
        if (!Array.isArray(customRules) || customRules.length === 0) return;

        const rulesByTarget = new Map();
        customRules.forEach(rule => {
            if (!rulesByTarget.has(rule.target)) rulesByTarget.set(rule.target, []);
            rulesByTarget.get(rule.target).push(rule);
        });

        rulesByTarget.forEach((rules, target) => {
            const resolvedTarget = resolveColumnName(target, Object.keys(newRow));
            if (!Object.prototype.hasOwnProperty.call(newRow, resolvedTarget)) {
                newRow[resolvedTarget] = '';
            }

            let originalValue = '';
            const mappedSourceCol = targetToSource ? targetToSource[target] : null;
            if (mappedSourceCol) {
                const val = sourceRow[mappedSourceCol];
                originalValue = val === undefined || val === null ? '' : cellToString(val);
            } else {
                originalValue = newRow[resolvedTarget] || '';
            }

            const sortedRules = [...rules].sort((a, b) =>
                cellToString(b.searchText).length - cellToString(a.searchText).length
            );

            let matched = false;
            for (const rule of sortedRules) {
                if (rule.isFixed || rowMatchesSearchText(sourceRow, rule.searchText)) {
                    newRow[resolvedTarget] = rule.number;
                    matched = true;
                    break;
                }
            }

            if (!matched) {
                newRow[resolvedTarget] = originalValue;
            }
        });
    }

    function shouldRemoveCellValue(value, removeRules) {
        if (value === null || value === undefined || value === '') return false;

        const cellStr = cellToString(value);
        if (!cellStr) return false;

        const normalizedCell = normalizeForMatch(cellStr);

        for (const rule of removeRules) {
            const normalizedSearch = normalizeForMatch(rule.text);
            if (!normalizedSearch) continue;

            if (rule.mode === 'contains') {
                if (normalizedCell.includes(normalizedSearch)) return true;
            } else if (normalizedCell === normalizedSearch) {
                return true;
            }
        }

        return false;
    }

    function applyUnwantedValueCleanup(data, removeRules) {
        if (!Array.isArray(removeRules) || removeRules.length === 0) return data;

        return data.map(row => {
            const cleanedRow = {};
            Object.keys(row).forEach(key => {
                const value = row[key];
                cleanedRow[key] = shouldRemoveCellValue(value, removeRules) ? '' : value;
            });
            return cleanedRow;
        });
    }

    function buildWorkbookFromHeaders(rows, headers, sheetName) {
        const sheetData = [
            headers,
            ...rows.map(row => headers.map(header => {
                const value = row[header];
                return value === undefined || value === null ? '' : String(value);
            }))
        ];

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(sheetData);
        ws['!cols'] = headers.map(header => ({
            wch: Math.max(12, Math.min(28, String(header).length + 4))
        }));
        XLSX.utils.book_append_sheet(wb, ws, sheetName || 'Import');
        return wb;
    }

    function applyDocumentPairValidation(row, dniHeader, passportHeader) {
        const documentValue = cellToString(row[dniHeader]);
        if (!documentValue) return;

        const validation = validateSpanishDniNie(documentValue);
        if (validation.isValid) {
            row[dniHeader] = validation.normalized;
            return;
        }

        row[dniHeader] = '';
        if (!cellToString(row[passportHeader])) {
            row[passportHeader] = validation.normalized || validation.original;
        }
    }

    function applySimpleTemplateDocumentRules(row, type) {
        if (type === 'customSections') {
            applyDocumentPairValidation(row, 'NIF', 'Pasaporte socio');
            return;
        }

        if (type === 'tutors') {
            applyDocumentPairValidation(row, 'Dni Socio', 'Pasaporte Socio');
            applyDocumentPairValidation(row, 'Dni T1', 'Pasaporte T1');
            applyDocumentPairValidation(row, 'Dni T2', 'Pasaporte T2');
        }
    }

    function collectTargetToSource(mapping) {
        const targetToSource = {};
        const extraHeaders = [];

        Object.keys(mapping).forEach(sourceCol => {
            const targets = mapping[sourceCol] || [];
            if (targets.length === 0 || targets.includes('__IGNORE__')) return;

            if (targets.includes('__EXTRA__')) {
                if (isFieldEnabledForImport(sourceCol)) {
                    extraHeaders.push(sourceCol);
                }
                return;
            }

            targets.forEach(targetCol => {
                if (!isFieldEnabledForImport(targetCol)) return;
                targetToSource[targetCol] = sourceCol;
            });
        });

        return { targetToSource, extraHeaders };
    }

    function processSimpleTemplateData(data, mapping, customRules = [], removeRules = [], chatRulesList = []) {
        transformedTutorWorkbook = null;
        transformedTutorRowCount = 0;

        const config = getImportConfig();
        const mergedRemoveRules = mergeRemoveRules(removeRules, chatRulesList);
        const mergedCustomRules = mergeCustomRules(customRules, chatRulesList);
        let cleanedData = applyUnwantedValueCleanup(data, mergedRemoveRules);

        const sourceColumns = cleanedData.length > 0 ? collectAllSourceKeys(cleanedData) : sourceHeaders;
        cleanedData = applyChatFilterRows(cleanedData, chatRulesList, sourceColumns);
        cleanedData = cleanedData.map(normalizeCountryColumnsInRow);

        const { targetToSource } = collectTargetToSource(mapping);
        const activeHeaders = getVisibleHeaders(config.headers, config.type);
        const chatExtraHeaders = collectChatExtraHeaders(chatRulesList, activeHeaders);
        const allHeaders = [...activeHeaders, ...chatExtraHeaders];

        const transformedRows = cleanedData.map(row => {
            const newRow = {};
            allHeaders.forEach(header => { newRow[header] = ''; });

            activeHeaders.forEach(header => {
                const mappedSourceCol = targetToSource[header];
                if (!mappedSourceCol) return;

                let value = row[mappedSourceCol];
                if (value === undefined || value === null) value = '';
                const shouldNormalizeCountry = isOriginCountryHeader(header) ||
                    isOriginCountryHeader(mappedSourceCol) ||
                    (isCountryField(header) && cellToString(value) !== '');
                if (shouldNormalizeCountry) {
                    value = normalizeCountryToIso(value);
                } else if (isDateField(header) || normalizeForMatch(header).includes('fecha') || normalizeForMatch(header).includes('marca temporal')) {
                    value = formatDateToOfficial(value);
                } else {
                    value = cellToString(value);
                }

                newRow[header] = value;
            });

            applyCustomConversionRules(newRow, row, mergedCustomRules, targetToSource);
            applyChatRowRules(newRow, row, chatRulesList, allHeaders);
            applySimpleTemplateDocumentRules(newRow, config.type);
            normalizeCountryFields(newRow, targetToSource);

            allHeaders.forEach(header => {
                if (newRow[header] === undefined || newRow[header] === null) newRow[header] = '';
            });

            return newRow;
        });

        transformedWorkbook = buildWorkbookFromHeaders(transformedRows, allHeaders, config.sheetName);
    }

    function processImportData(data, mapping, customRules = [], removeRules = [], chatRulesList = []) {
        if (currentImportType === 'associated') {
            processExcelData(data, mapping, customRules, removeRules, chatRulesList);
            return;
        }

        processSimpleTemplateData(data, mapping, customRules, removeRules, chatRulesList);
    }

    function processExcelData(data, mapping, customRules = [], removeRules = [], chatRulesList = []) {
        transformedTutorWorkbook = null;
        transformedTutorRowCount = 0;

        const mergedRemoveRules = mergeRemoveRules(removeRules, chatRulesList);
        const mergedCustomRules = mergeCustomRules(customRules, chatRulesList);
        let cleanedData = applyUnwantedValueCleanup(data, mergedRemoveRules);

        const sourceColumns = cleanedData.length > 0 ? collectAllSourceKeys(cleanedData) : sourceHeaders;
        cleanedData = applyChatFilterRows(cleanedData, chatRulesList, sourceColumns);
        cleanedData = cleanedData.map(normalizeCountryColumnsInRow);

        const targetToSource = {};
        const unmappedSources = [];
        const extraHeaders = [];

        Object.keys(mapping).forEach(sourceCol => {
            const targets = mapping[sourceCol] || [];
            if (targets.length === 0 || targets.includes('__IGNORE__')) {
                unmappedSources.push(sourceCol);
            } else if (targets.includes('__EXTRA__')) {
                if (isFieldEnabledForImport(sourceCol)) {
                    extraHeaders.push(sourceCol);
                }
            } else {
                targets.forEach(targetCol => {
                    if (targetCol === '__APELLIDO2__') {
                        targetToSource['__APELLIDO2__'] = sourceCol;
                    } else if (isFieldEnabledForImport(targetCol)) {
                        targetToSource[targetCol] = sourceCol;
                    }
                });
            }
        });

        const activeFinalHeaders = getVisibleHeaders(finalHeaders, 'associated');
        const chatExtraHeaders = collectChatExtraHeaders(chatRulesList, [...activeFinalHeaders, ...extraHeaders]);
        const allFinalHeaders = [...activeFinalHeaders, ...extraHeaders, ...chatExtraHeaders];

        const transformedRows = cleanedData.map((row, index) => {
            const newRow = {};
            allFinalHeaders.forEach(h => { newRow[h] = ''; });

            newRow['Número'] = index + 1;
            newRow['Nacionalidad'] = 'ES';
            newRow['País domicilio'] = 'ES';

            activeFinalHeaders.forEach(fh => {
                const mappedSourceCol = targetToSource[fh];
                if (!mappedSourceCol) return;

                let value = row[mappedSourceCol];
                if (value === undefined || value === null) value = '';
                const shouldNormalizeCountry = isOriginCountryHeader(fh) ||
                    isOriginCountryHeader(mappedSourceCol) ||
                    (isCountryField(fh) && cellToString(value) !== '');
                if (shouldNormalizeCountry) value = normalizeCountryToIso(value);
                else if (isDateField(fh)) value = formatDateToOfficial(value);
                else value = cellToString(value);

                newRow[fh] = value;
            });

            const srcNombre = targetToSource['Nombre'];
            const srcApellidos = targetToSource['Apellidos'];
            const srcApellido2 = targetToSource['__APELLIDO2__'];

            const valNombre = srcNombre ? cellToString(row[srcNombre]) : cellToString(newRow['Nombre']);
            let valApellidos = srcApellidos ? cellToString(row[srcApellidos]) : cellToString(newRow['Apellidos']);
            const valApellido2 = srcApellido2 ? cellToString(row[srcApellido2]) : '';

            if (valApellido2) {
                valApellidos = (valApellidos + ' ' + valApellido2).trim();
            }

            if (!valApellidos && valNombre.includes(' ')) {
                const parts = valNombre.trim().split(/\s+/);
                newRow['Nombre'] = parts[0];
                newRow['Apellidos'] = parts.slice(1).join(' ');
            } else {
                if (srcNombre || valNombre) newRow['Nombre'] = valNombre.trim();
                if (srcApellidos || srcApellido2 || valApellidos) newRow['Apellidos'] = valApellidos.trim();
            }

            extraHeaders.forEach(extraCol => {
                const val = row[extraCol];
                newRow[extraCol] = val === undefined || val === null ? '' : val;
            });

            applyCustomConversionRules(newRow, row, mergedCustomRules, targetToSource);
            applyChatRowRules(newRow, row, chatRulesList, allFinalHeaders);
            applyNifPasaporteRules(newRow, row);
            normalizeCountryFields(newRow, targetToSource);

            allFinalHeaders.forEach(h => {
                if (newRow[h] === undefined || newRow[h] === null) newRow[h] = '';
            });

            return newRow;
        });

        const safeHeaders = allFinalHeaders.map(h => String(h).trim());
        transformedWorkbook = buildWorkbookFromTemplate(transformedRows, safeHeaders);
    }

    downloadBtn.addEventListener('click', () => {
        if (!transformedWorkbook) return;
        XLSX.writeFile(transformedWorkbook, getImportConfig().fileName);
    });

    downloadTutorsBtn.addEventListener('click', () => {
        if (!transformedTutorWorkbook) return;
        XLSX.writeFile(transformedTutorWorkbook, 'Plantilla_Tutores_Import.xlsx');
    });
});
