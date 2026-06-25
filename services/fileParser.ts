
import { LogisticsEntry } from '../types';

declare var XLSX: any;

export const normalizeHeader = (header: string): string => {
    if (!header) return '';
    return header.toLowerCase()
        .replace(/[\s/._-]/g, '')
        .replace(/[ç]/g, 'c').replace(/[ãáâ]/g, 'a').replace(/[éê]/g, 'e')
        .replace(/[í]/g, 'i').replace(/[óô]/g, 'o').replace(/[ú]/g, 'u')
        .replace(/[^a-z0-9]/g, '');
};

export const headerToKeyMap: Record<string, keyof LogisticsEntry> = {
  // Core Identifiers & Entities
  'cntrsoriginal': 'cntrsOriginal',
  'containernumber': 'cntrsOriginal',
  'cntr': 'cntrsOriginal',
  'shipper': 'shipper',
  'freightforwarder': 'freightForwarder',
  'freightforwaderdestination': 'freightForwarder',
  'shipowner': 'shipowner',
  'armador': 'shipowner',
  'bondedwarehouse': 'bondedWarehouse',
  'bl': 'bl',
  'blnumber': 'bl',
  'masterbl': 'bl',
  'blawb': 'bl',
  'technicianresponsiblechinateam': 'responsibleAnalyst',
  'analistaresponsavel': 'responsibleAnalyst',
  'technicianresponsiblebrazil': 'responsibleAnalyst',
  'technicianresponsablechinateam': 'responsibleAnalyst', // Fallback spelling
  'technicianresponsablebrazil': 'responsibleAnalyst', // Fallback spelling
  'responsibleanalyst': 'responsibleAnalyst', // Additional fallback
  'posap': 'poSap',
  'batch': 'batch',
  'batchchina': 'batch',
  'lot': 'batch',
  'component': 'component',
  'description': 'description',
  'typeofcargo': 'typeOfCargo',
  'costcenter': 'costCenter',
  'responsavelcomex': 'comexSponsor',
  'comexsponsor': 'comexSponsor', // Additional fallback
  'quantity': 'quantity',
  'qty': 'quantity',
  'qtycarbattery': 'quantity',
  'qtycontainerinspection': 'quantity',

  // Status & Workflow
  'statuscomex': 'statusComex',
  'statuscomexcol': 'statusComex',
  'status': 'status',
  'statusentregabyd': 'status',
  'statusdepot': 'statusDepot',
  'statuscntrwarehouse': 'statusCntrWarehouse',
  'damagestatus': 'damageStatus',
  'damagereport': 'damageStatus',
  'avaria': 'damageStatus',
  'pendingdepotreturn': 'pendingDepotReturn',

  // Customs & Financial
  'di': 'di',
  'uniquedi': 'di',
  'notafiscal': 'notaFiscal',
  'invoice': 'notaFiscal',
  'datenotafiscal': 'dateNotaFiscal',
  'nfissuedate': 'dateNotaFiscal',
  'parametrization': 'parametrization',
  'channeldate': 'channelDate',
  'greenchannelordeveryauthorizeddate': 'channelDate',
  'greenchannelordeliveryauthorizeddate': 'channelDate', // Additional spelling
  'valuepercntr': 'valuePerCntr',
  'valuepercontainer': 'valuePerCntr',
  'incoterm': 'incoterm',

  // Transportation & Delivery
  'carrier': 'carrier',
  'transportadora': 'carrier',
  'carriergwbyd': 'carrier',
  'typeoftruck': 'typeOfTruck',
  'tmsdespatchno': 'tmsDespatchNo',
  'tmsdispatchn': 'tmsDespatchNo',
  'tmsdispatchno': 'tmsDespatchNo', // Additional fallback
  'onsiteplaceofdelivery': 'onSitePlaceOfDelivery',
  'localdeentrega': 'onSitePlaceOfDelivery',
  'location': 'onSitePlaceOfDelivery',
  'depot': 'depot',

  // Dates & Timelines
  'arrivalvessel': 'arrivalVessel',
  'departurevessel': 'arrivalVessel',
  'ata': 'ata',
  'actualeta': 'ata',
  'cargoreadydate': 'cargoReadyDate',
  'cargoready': 'cargoReadyDate',
  'deadlinepickupdsa': 'deadlinePickUpDsa',
  'dsa': 'deadlinePickUpDsa',
  'freetimedeadline': 'deadlinePickUpDsa',
  'desembaracodeadlinereturncntr': 'desembaracoDeadlineReturnCntr',
  'unloaddate': 'unloadDate',
  'containerunloaded': 'unloadDate',
  'estimateddeliverydate': 'estimatedDeliveryDate',
  'deliverydateatbyd': 'deliveryDateAtByd',
  'estimateddepotdate': 'estimatedDepotDate',
  'actualdepotreturndate': 'actualDepotReturnDate',
  'storagedeadline': 'storageDeadline',

  // Demurrage Cost Control
  'freetime': 'freeTime',
  'demurragestarted1periodo': 'demurrageStarted1Periodo',
  'demurragestarted1period': 'demurrageStarted1Periodo', // Fallback
  'demurragestarted1': 'demurrageStarted1Periodo', // Fallback
  'daysdemurrage1period': 'daysDemurrage1Period',
  'costdemurrage1period': 'costDemurrage1Period',
  'demurragestarted2period': 'demurrageStarted2Period',
  'demurragestarted2periodo': 'demurrageStarted2Period', // Fallback
  'demurragestarted2': 'demurrageStarted2Period', // Fallback
  'daysdemurrage2period': 'daysDemurrage2Period',
  'costdemurrage2period': 'costDemurrage2Period',
  'demurragestarted3period': 'demurrageStarted3Period',
  'demurragestarted3periodo': 'demurrageStarted3Period', // Fallback
  'demurragestarted3': 'demurrageStarted3Period', // Fallback
  'daysdemurrage3period': 'daysDemurrage3Period',
  'costdemurrage3period': 'costDemurrage3Period',
  'costdemurragetotal': 'costDemurrageTotal',
  'costbydouterceiros': 'costBydOuTerceiros',
  'disputeyorn': 'disputeYOrN',

  // Romaneio (Packing List)
  'romaneio': 'romaneio',
  'maderomaneio': 'madeRomaneio',
  'signedromaneio': 'signedRomaneio',
  'receivedromaneio': 'receivedRomaneio',
  'scannedromaneio': 'scannedRomaneio',
  'romaneioobs': 'romaneioObs',
  'observation': 'romaneioObs',

  // Extra Metadata
  'filename': 'fileName',
  'sourcefile': 'fileName',
  'originalcntrmodel': 'originalCntrModel',
  'typecontainer': 'originalCntrModel',
  'cntrmodel': 'originalCntrModel',
  'equipamento': 'originalCntrModel',
};

export const parseLogisticsFile = (rows: any[][]): { data: LogisticsEntry[], error: string | null } => {
    try {
        if (!rows || rows.length === 0) {
            return { data: [], error: "File contains no data rows." };
        }
        
        let headerRowIndex = -1;
        let mappedHeaders: { index: number, key: keyof LogisticsEntry }[] = [];
        
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i];
            if (!Array.isArray(row) || row.length === 0) continue;
            
            let possibleMap: { index: number, key: keyof LogisticsEntry }[] = [];
            let hasPrimaryId = false;
            let matchCount = 0;

            row.forEach((cell, index) => {
                 if (typeof cell !== 'string') return;
                 const normalized = normalizeHeader(cell);
                 const key = headerToKeyMap[normalized];
                 
                 if (key) {
                     possibleMap.push({ index, key });
                     matchCount++;
                     if (key === 'cntrsOriginal') {
                         hasPrimaryId = true;
                     }
                 }
            });

            if (hasPrimaryId) {
                headerRowIndex = i;
                mappedHeaders = possibleMap;
                break;
            }
        }

        if (headerRowIndex === -1) {
             return { data: [], error: "Could not locate a valid header row containing 'CNTRS ORIGINAL' (or any variation)." };
        }

        const entries: LogisticsEntry[] = [];
        const cntrsOriginalIndex = mappedHeaders.find(m => m.key === 'cntrsOriginal')?.index;

        if (cntrsOriginalIndex === undefined) {
             return { data: [], error: "Missing required column 'CNTRS ORIGINAL' in the header row." };
        }

        for (let i = headerRowIndex + 1; i < rows.length; i++) {
            const row = rows[i];
            if (!Array.isArray(row) || row.length === 0) continue;

            const cntrOriginalValue = row[cntrsOriginalIndex];
            if (cntrOriginalValue === undefined || cntrOriginalValue === null || String(cntrOriginalValue).trim() === '') continue;

            // Normalize: Uppercase and Trim to ensure uniqueness and prevent duplicates
            const normalizedCntr = String(cntrOriginalValue)
                .trim()
                .toUpperCase()
                .replace(/[\s/._-]/g, '');
            const newEntry: Partial<LogisticsEntry> = { cntrsOriginal: normalizedCntr };

            for (const { index, key } of mappedHeaders) {
                const value = row[index];
                
                let finalValue = value;
                if (typeof value === 'string') {
                    const trimmed = value.trim().toUpperCase();
                    if (trimmed === '(VAZIO)' || trimmed === 'N/A' || trimmed === 'SEM INFO') {
                        finalValue = null;
                    }
                }
                
                if (key !== 'cntrsOriginal') {
                   (newEntry as any)[key] = (finalValue !== null && finalValue !== '') ? finalValue : null;
                }
            }

            // Type Coercion
            const numberFields: (keyof LogisticsEntry)[] = ['freeTime', 'valuePerCntr', 'daysDemurrage1Period', 'costDemurrage1Period', 'daysDemurrage2Period', 'costDemurrage2Period', 'daysDemurrage3Period', 'costDemurrage3Period', 'costDemurrageTotal', 'averageTimeDeliveredBydXDepot', 'averageTimeDateNfXDeliveredByd', 'yearEstimated', 'yearDelivery', 'yearAta', 'quantity'];
            numberFields.forEach(field => {
                if (newEntry[field] !== undefined && newEntry[field] !== null) {
                    const val = newEntry[field];
                    if (typeof val === 'number') {
                        return; // already a number
                    }
                    
                    // Clean currency, spaces, and other non-numeric chars
                    let strVal = String(val).toUpperCase().replace(/R\$/g, '').replace(/\$/g, '').trim();
                    
                    // Match pattern: if we have both dot and comma
                    // To handle typical BRL: "1.500,50" -> "1500.50"
                    // Or typical USD: "1,500.50" -> "1500.50"
                    if (strVal.includes(',') && strVal.includes('.')) {
                        const lastComma = strVal.lastIndexOf(',');
                        const lastDot = strVal.lastIndexOf('.');
                        if (lastComma > lastDot) {
                            // "1.500,50": comma is decimal
                            strVal = strVal.replace(/\./g, '').replace(',', '.');
                        } else {
                            // "1,500.50": dot is decimal
                            strVal = strVal.replace(/,/g, '');
                        }
                    } else if (strVal.includes(',')) {
                        // "1500,50"
                        strVal = strVal.replace(',', '.');
                    }
                    
                    // Now strip anything that isn't a digit, dot, or minus sign
                    strVal = strVal.replace(/[^0-9.-]/g, '');

                    const numVal = parseFloat(strVal);
                    (newEntry as any)[field] = isNaN(numVal) ? null : numVal;
                }
            });

            const dateFields: (keyof LogisticsEntry)[] = ['ata', 'channelDate', 'dateNotaFiscal', 'cargoReadyDate', 'deadlinePickUpDsa', 'desembaracoDeadlineReturnCntr', 'unloadDate', 'estimatedDeliveryDate', 'deliveryDateAtByd', 'estimatedDepotDate', 'actualDepotReturnDate', 'storageDeadline', 'demurrageStarted1Periodo', 'demurrageStarted2Period', 'demurrageStarted3Period'];
            dateFields.forEach(field => {
                const value = newEntry[field];
                if (value === undefined || value === null || value === '' || String(value).trim() === '00/01/1900' || String(value).trim().startsWith('1900-01')) {
                    (newEntry as any)[field] = null; return;
                }
                let isoString: string | null = null;
                if (typeof value === 'number') {
                    const d = XLSX.SSF.parse_date_code(value);
                    if (d && d.y > 1900) {
                        const date = new Date(Date.UTC(d.y, d.m - 1, d.d));
                        isoString = isNaN(date.getTime()) ? null : date.toISOString().split('T')[0];
                    }
                } else if (typeof value === 'string') {
                    const dateStr = value.trim();
                    if (/^\d{2}\/\d{2}\/\d{4}$/.test(dateStr)) {
                        const [d, m, y] = dateStr.split('/');
                        isoString = (y.length === 4 && parseInt(y) > 1900) ? `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}` : null;
                    } else if (dateStr.startsWith('1900-01')) {
                        isoString = null;
                    } else if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
                        isoString = dateStr;
                    }
                }
                (newEntry as any)[field] = isoString;
            });

            entries.push(newEntry as LogisticsEntry);
        }

        if (entries.length === 0 && rows.length > 0) {
            return { data: [], error: "No valid data rows with an identifier ('CNTRS ORIGINAL') could be found." };
        }

        return { data: entries, error: null };
    } catch (e: any) {
        return { data: [], error: e.message || "An unknown parsing error occurred." };
    }
};
