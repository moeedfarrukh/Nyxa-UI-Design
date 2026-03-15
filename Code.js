/**
 * Note: This file is an archive of the Google Apps Script backend logic.
 * It is meant to be run on Google's servers, not in the browser.
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Partner Intel Brain')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getUserName() {
  try {
    const email = Session.getActiveUser().getEmail();
    if (!email) return "Partner";
    const namePart = email.split('@')[0];
    const firstName = namePart.split('.')[0]; 
    return firstName.charAt(0).toUpperCase() + firstName.slice(1);
  } catch(e) { return "Partner"; }
}

/**
 * 15-MODEL AI ARCHITECTURE (Strict Minimal Output Display)
 */
function processSearch(query) {
  try {
    const q = (query || "").toString().toLowerCase().replace(/[.,?!:;]/g, '').trim();
    if (!q) return { data: [], msg: "Brain active. Awaiting query." };

    // ==========================================
    // 1. CONTEXT MASKING & THE SWITCHBOARD
    // ==========================================
    let intentQ = q.replace(/\b(total orders|total order|total order count|rescued total|total rescues|rescue total)\b/gi, 'metric');

    let isRanking = /\b(most|top|highest|max|lowest|bottom|ascnd|descend)\b/i.test(q);
    let sortAscending = /\b(ascnd|asc|ascending|lowest|bottom|worst)\b/i.test(q);
    
    let forceAggregate = /\b(total|sum|overall|aggregate|together|add)\b/i.test(intentQ);
    let forceRaw = /\b(daily|each day|every day|individual)\b/i.test(q);
    
    let isRate = /\b(rate|percentage|%|pct)\b/i.test(q);
    let isTrend = /\b(trend|day by day|breakdown|history)\b/i.test(q);
    let isLookup = /\b(who is|what is|tell me about|find manager)\b/i.test(q);
    let isCompare = /\b(compare|vs|versus)\b/i.test(q);
    
    let isCohortArea = /\b(by area|by location|by city|areas|city wise|area wise|location wise)\b/i.test(q);
    let isCohortManager = /\b(by manager|by account manager|account managers)\b/i.test(q);
    let isChannelSplit = /\b(by channel|channel split|channels)\b/i.test(q);
    
    let isExecutive = /\b(executive summary|network overview|total network)\b/i.test(q);
    let isAverage = /\b(average|mean|avg)\b/i.test(q);
    let isGhost = /\b(zero|no orders|no rescues|ghost)\b/i.test(q);
    let isWeekend = /\b(weekend|weekends)\b/i.test(q);
    let isWeekday = /\b(weekday|weekdays)\b/i.test(q);
    let isAnomaly = /\b(spike|jump|sudden|anomaly|unusual)\b/i.test(q);
    let isHealthCheck = /\b(health check|report card|full stats|360 profile)\b/i.test(q);

    let drillReason = /\b(reason|reasons|complain|complaint|cause|why|complain wise|reason wise)\b/i.test(q);
    let drillBranch = /\b(branch|branches|outlet|outlets|each|individual)\b/i.test(q);
    let drillCity = /\b(city|cities|city wise)\b/i.test(q);
    let drillArea = /\b(area|areas|location|area wise)\b/i.test(q);

    let driver = "merchant"; 
    if (/\b(rescue|rescued|resuce)\b/.test(q)) driver = "rescue";
    else if (/\b(cancel|cancellation|cancellations|cancelled|complain|reason)\b/.test(q)) driver = "cancellation";
    else if (/\b(fir|firs)\b/.test(q)) driver = "fir";
    else if (/\b(pos|non pos|non-pos)\b/.test(q)) driver = "pos";
    else if (/\b(brand|brands)\b/.test(q)) driver = "brand";
    else if (/\b(market|city daily|delivered orders)\b/.test(q)) driver = "market";

    const configs = {
      merchant:     { id: "local", tab: "Sheet1" },
      brand:        { id: "1RhuzovNcdS3IlH57JqqMXA0cksclWyIfWNMrozNOc2A", tab: "Sheet1" },
      rescue:       { id: "1nTtD11N1xCwwrs8gAj5n_J7CFyI62f2mS7Umjrqs6TA", tab: "Sheet1" },
      cancellation: { id: "1wIXU9HXa6Oqly1mchDZA2naCQzRmtZpXSjWMZ8kbBew", tab: "Summary Final" },
      fir:          { id: "PASTE_YOUR_FIR_SHEET_ID_HERE", tab: "Sheet1" },
      pos:          { id: "PASTE_YOUR_POS_SHEET_ID_HERE", tab: "Sheet1" }
    };

    if (driver === "cancellation") {
      if (/\bdubai\b/i.test(q)) configs.cancellation.tab = "Summary - Dubai";
      else if (/\babu dhabi\b/i.test(q)) configs.cancellation.tab = "Summary - Abu Dhabi";
      else if (/\bal ain\b/i.test(q)) configs.cancellation.tab = "Summary - Al Ain";
    }

    // ==========================================
    // 2. SMART DATA LOADER (CITY TABS STITCHER)
    // ==========================================
    let driverData = [];
    let isCityQuery = /\b(city|cities|city wise)\b/i.test(q);

    if (driver === "cancellation" && isCityQuery && !/\bdubai\b|\babu dhabi\b|\bal ain\b/i.test(q)) {
      try {
        let ss = SpreadsheetApp.openById(configs.cancellation.id);
        let tabsToLoad = ["Summary - Dubai", "Summary - Abu Dhabi", "Summary - Al Ain"];
        let combinedRows = [];
        let headers = [];
        
        tabsToLoad.forEach(tName => {
          let sheet = ss.getSheetByName(tName);
          if (sheet) {
            let data = sheet.getDataRange().getDisplayValues();
            if (data.length > 1) {
              if (headers.length === 0) headers = [...data[0], "City"]; 
              let cityName = tName.replace("Summary - ", "").trim();
              for (let i = 1; i < data.length; i++) {
                combinedRows.push([...data[i], cityName]); 
              }
            }
          }
        });
        driverData = headers.length ? [headers].concat(combinedRows) : [];
      } catch(e) {
        driverData = SpreadsheetApp.openById(configs.cancellation.id).getSheetByName(configs.cancellation.tab).getDataRange().getDisplayValues();
      }
    } else {
      driverData = driver === "merchant" 
        ? SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getDisplayValues()
        : SpreadsheetApp.openById(configs[driver].id).getSheetByName(configs[driver].tab).getDataRange().getDisplayValues();
    }

    if (driverData.length < 2) return { data: [], msg: `The ${driver} sheet is empty.` };

    const driverHeaders = driverData[0].map(h => h.toLowerCase().trim());
    const driverIdIdx = driverHeaders.findIndex(h => h.replace(/\s+/g, '_') === "merchant_id" || h === "id");
    const nameIdx = driverHeaders.findIndex(h => h.includes("merchant_name") || h.includes("name"));
    const dayIdx = driverHeaders.findIndex(h => h === "day" || h === "date");
    const areaIdx = driverHeaders.findIndex(h => h.includes("area"));
    const amIdx = driverHeaders.findIndex(h => h.includes("manager"));
    const channelIdx = driverHeaders.findIndex(h => h.includes("channel"));
    const reasonIdx = driverHeaders.findIndex(h => /reason|complain/i.test(h));
    const cityIdx = driverHeaders.findIndex(h => h === "city" || h.includes("city") || h.includes("emirate"));

    if (driverIdIdx === -1) return { data: [], msg: `Could not find an ID column in the ${driver} sheet.` };

    let threshold = 0;
    let tempQ = q; 
    let thresholdMatch = tempQ.match(/(?:minimum|min|at least|>|greater than|more than)\s*(\d+)/i);
    if (thresholdMatch) {
      threshold = parseInt(thresholdMatch[1]);
      tempQ = tempQ.replace(thresholdMatch[0], ' '); 
    }
    
    const limitMatch = tempQ.match(/\b\d{1,3}\b/);
    const limit = limitMatch ? parseInt(limitMatch[0]) : (/\ball\b/i.test(q) ? 1000 : 10);

    const aliases = {
      "day": ["days", "day", "date"],
      "merchant_id": ["merchants ids", "merchants id", "merchant ids", "merchant id"],
      "merchant_name": ["merchants names", "merchants name", "merchant names", "merchant name", "merchants", "merchant", "restaurant", "restaurants"],
      "area_name": ["merchant area", "merchants area", "areas", "area", "locations", "location", "neighborhood", "area name"],
      "brand_id": ["brands ids", "brands id", "brand ids", "brand id", "brand is"],
      "brand_name": ["brands names", "brands name", "brand names", "brand name", "brands", "brand"],
      "company_id": ["company ids", "company id", "company is"],
      "company_name": ["company names", "company name", "companies", "company"],
      "account_manager": ["account managers", "account manager", "am name", "ams", "am", "manager"],
      "total_orders": ["total orders", "orders", "order", "total order count", "order count"],
      "rescued_total_orders": ["rescue orders", "rescued orders", "rescued", "rescue count", "rescue", "resuce order", "resuce orders", "resuce"],
      "rescued_pos_orders": ["pos rescue", "rescued pos"],
      "rescued_non_pos_orders": ["non pos rescue", "rescued non pos"],
      "channel": ["channel", "channels", "platform"]
    };

    let targetCol = -1;
    let bestAliasLength = 0;
    let targetKey = "";

    for (let key in aliases) {
      aliases[key].forEach(alias => {
        if (new RegExp('\\b' + alias + '\\b', 'i').test(q)) {
          if (alias.length > bestAliasLength) {
             if (key.includes("total_orders") || key.includes("rescued") || key.includes("time") || key.includes("count")) {
               bestAliasLength = alias.length; targetKey = key;
             }
          }
        }
      });
    }

    if (targetKey !== "") targetCol = driverHeaders.findIndex(h => h.replace(/\s+/g, '_') === targetKey || h.includes(targetKey));
    if (targetCol === -1 && driver === "rescue") {
      targetCol = driverHeaders.findIndex(h => h.replace(/\s+/g, '_') === "rescued_total_orders");
      if (targetCol === -1) targetCol = driverHeaders.findIndex(h => h.includes("rescue"));
    }
    
    if (targetCol === -1 && driver === "cancellation") {
      targetCol = driverHeaders.findIndex(h => /count|number|no of/i.test(h));
    }

    let searchKey = q;
    let allKnownAliases = [];
    for (let key in aliases) allKnownAliases = allKnownAliases.concat(aliases[key]);
    allKnownAliases.sort((a, b) => b.length - a.length);
    allKnownAliases.forEach(alias => { searchKey = searchKey.replace(new RegExp('\\b' + alias + '\\b', 'gi'), ' '); });
    
    const fillers = [
      "can", "could", "would", "will", "shall", "should", "may", "might", "must", "please", "give", "show", "tell", "find", "get", "list", "provide", "pull", "fetch", "return", "bring", "search", "looking", "want", "need", "like", "who", "what", "where", "when", "why", "how", "which", "whose", "whom", "i", "me", "my", "mine", "we", "us", "our", "ours", "you", "your", "yours", "he", "him", "his", "she", "her", "hers", "it", "its", "they", "them", "their", "theirs", "this", "that", "these", "those", "is", "are", "am", "was", "were", "be", "been", "being", "do", "does", "did", "done", "has", "have", "had", "having", "a", "an", "the", "and", "but", "or", "nor", "so", "yet", "for", "of", "in", "to", "on", "with", "at", "by", "from", "up", "about", "into", "over", "after", "under", "between", "among", "through", "during", "before", "top", "most", "highest", "best", "minimum", "min", "at", "least", "greater", "than", "more", "less", "maximum", "max", "also", "well", "just", "only", "very", "too", "really", "quite", "all", "any", "some", "many", "much", "few", "last", "past", "week", "month", "days", "day", "year", "years", "today", "yesterday", "tomorrow", "now", "then", "there", "here", "ascnd", "asc", "ascending", "descend", "descending", "desc", "lowest", "bottom", "total", "sum", "overall", "aggregate", "rate", "percentage", "pct", "trend", "compare", "vs", "versus", "spike", "jump", "anomaly", "average", "mean", "avg", "zero", "ghost", "weekend", "weekends", "weekday", "weekdays", "health check", "report card", "executive summary", "network overview", "cancellation", "cancellations", "cancel", "cancelled", "reason", "reasons", "complain", "complaint", "wise", "outlet", "outlets", "branch", "branches", "city", "cities", "area", "areas", "location"
    ];
    fillers.forEach(word => { searchKey = searchKey.replace(new RegExp('\\b' + word + '\\b', 'gi'), ' '); });
    searchKey = searchKey.replace(/\b\d{1,3}\b/g, ' ');

    const includeWords = searchKey.trim().split(/\s+/).filter(w => w.length > 1);

    // ==========================================
    // 3. APPLY FILTERS (Text, Date, Weekday/Weekend)
    // ==========================================
    let primaryRows = driverData.slice(1);
    let filteredRows = primaryRows;
    
    if (includeWords.length > 0) {
      let tempFiltered = primaryRows.filter(row => {
        const rowStr = row.join(" ").toLowerCase();
        if (isCompare) return includeWords.some(word => rowStr.includes(word));
        return includeWords.every(word => rowStr.includes(word));
      });
      if (tempFiltered.length > 0) { filteredRows = tempFiltered; }
    }

    let daysToKeep = 1; 
    let daysMatch = q.match(/\b(\d+)\s+days?\b/i);
    if (daysMatch) daysToKeep = parseInt(daysMatch[1]);
    else if (q.includes("week")) daysToKeep = 7;
    else if (q.includes("month")) daysToKeep = 30;

    if (dayIdx > -1) {
      const todayRef = new Date(); 
      filteredRows = filteredRows.filter(row => {
        let rowDate = new Date(row[dayIdx]);
        if (isNaN(rowDate)) return false;
        
        let dayOfWeek = rowDate.getDay(); 
        if (isWeekend && dayOfWeek !== 0 && dayOfWeek !== 6) return false;
        if (isWeekday && (dayOfWeek === 0 || dayOfWeek === 6)) return false;

        let diff = (todayRef - rowDate) / (1000 * 60 * 60 * 24);
        return diff >= -2 && diff <= (daysToKeep + 1); 
      });
    }

    let totalColIdx = driverHeaders.findIndex(h => h.replace(/\s+/g, '_') === "total_orders" || h.replace(/\s+/g, '_') === "total_order_count" || h === "orders");
    if (totalColIdx === -1) totalColIdx = driverHeaders.findIndex(h => h.includes("total") && h.includes("order") && !h.includes("rescue"));

    // ==========================================
    // 7. DRILL-DOWN ENGINE (BRAND, REASON, CITY)
    // ==========================================
    let isSpecificBrand = (includeWords.length > 0);
    let triggerCustomTable = (drillReason || drillBranch || drillCity || drillArea || (isSpecificBrand && !isRanking)) && driver !== "market";

    if (triggerCustomTable) {
       let agg = {};
       let brandName = isSpecificBrand ? includeWords.map(s => s.charAt(0).toUpperCase() + s.slice(1)).join(" ") : "Network";

       filteredRows.forEach(row => {
           let branchName = row[nameIdx] || "Unknown Outlet";
           let areaName = areaIdx > -1 ? (row[areaIdx] || "Unknown Area") : "Unknown Area";
           
           let cityName = cityIdx > -1 ? (row[cityIdx] || "Unknown City") : areaName;
           let reasonStr = reasonIdx > -1 ? (row[reasonIdx] || "General") : "General";
           
           let entity = branchName; 
           if (drillCity) entity = cityName;
           else if (drillArea) entity = areaName;
           else if (!isSpecificBrand && !drillBranch) entity = "Network"; 
           
           let key = "";
           if (drillReason && (drillBranch || drillCity || drillArea)) key = entity + "|||" + reasonStr;
           else if (drillReason && !drillBranch && !drillCity && !drillArea) key = reasonStr;
           else if (!drillReason && (drillBranch || drillCity || drillArea)) key = entity;
           else key = branchName; 

           if (!agg[key]) {
               agg[key] = { entity: entity, reason: reasonStr, count: 0 };
           }
           agg[key].count += (parseFloat(String(row[targetCol]).replace(/[^0-9.-]+/g,"")) || 0);
       });

       let finalRows = Object.values(agg).sort((a,b) => b.count - a.count);
       if (finalRows.length === 0) return { data: [], msg: "No records found." };

       let table = [];
       let metricLabel = (driver === "cancellation") ? "Total Cancellations" : "Total Orders";
       
       let entityLabel = "Branch Name";
       if (drillCity) entityLabel = "City";
       else if (drillArea) entityLabel = "Area";
       else if (!isSpecificBrand && !drillBranch) entityLabel = "Network";

       if (drillReason && (drillBranch || drillCity || drillArea)) {
           let col1 = isSpecificBrand ? brandName.toUpperCase() + " (" + entityLabel + ")" : entityLabel;
           table.push([col1, "Cancellation Reason", metricLabel]);
           finalRows.forEach(r => table.push([r.entity, r.reason, r.count]));
       } else if (drillReason) {
           if (isSpecificBrand) {
               table.push([brandName.toUpperCase(), "Cancellation Reason", metricLabel]);
               finalRows.forEach(r => table.push([brandName, r.reason, r.count]));
           } else {
               table.push(["Cancellation Reason", metricLabel]);
               finalRows.forEach(r => table.push([r.reason, r.count]));
           }
       } else {
           let col1 = isSpecificBrand ? brandName.toUpperCase() + " (" + entityLabel + ")" : entityLabel;
           table.push([col1, metricLabel]);
           finalRows.forEach(r => table.push([r.entity, r.count]));
       }

       if (!/\ball\b/i.test(q) && limitMatch) {
           table = [table[0]].concat(table.slice(1, limit + 1));
       }

       return { data: table, msg: "Success" };
    }

    // ==========================================
    // 4. THE SMART ROUTER: AGGREGATE VS RAW
    // ==========================================
    let shouldAggregate = false;
    
    if (isLookup || isTrend || forceRaw || isHealthCheck) {
      shouldAggregate = false; 
    } else if (forceAggregate || isCompare || isRate || isCohortArea || isCohortManager || isChannelSplit || isExecutive || (!isRanking && daysToKeep > 1)) {
      shouldAggregate = true; 
    }

    if (shouldAggregate && daysToKeep > 1) {
      let aggregatedData = {};
      
      filteredRows.forEach(row => {
        let key = String(row[driverIdIdx]).trim();
        let displayLabel = String(row[nameIdx]);

        if (isExecutive) { key = "NETWORK"; displayLabel = "Total Network Performance"; }
        else if (isCohortArea && areaIdx > -1) { key = String(row[areaIdx]); displayLabel = key; }
        else if (isCohortManager && amIdx > -1) { key = String(row[amIdx]); displayLabel = key; }
        else if (isChannelSplit && channelIdx > -1) { key = String(row[channelIdx]); displayLabel = key; }

        if (!key || key === "null") return;

        if (!aggregatedData[key]) {
          aggregatedData[key] = [...row]; 
          aggregatedData[key][nameIdx] = displayLabel; 
          if (targetCol > -1) aggregatedData[key][targetCol] = 0; 
          if (totalColIdx > -1) aggregatedData[key][totalColIdx] = 0; 
          if (dayIdx > -1) aggregatedData[key][dayIdx] = "Aggregated (" + daysToKeep + " Days)"; 
        }
        
        if (targetCol > -1) aggregatedData[key][targetCol] += (parseFloat(String(row[targetCol]).replace(/[^0-9.-]+/g,"")) || 0);
        if (totalColIdx > -1 && targetCol !== totalColIdx) {
          aggregatedData[key][totalColIdx] += (parseFloat(String(row[totalColIdx]).replace(/[^0-9.-]+/g,"")) || 0);
        }
      });
      
      if (isAverage) {
        Object.keys(aggregatedData).forEach(k => {
          if (targetCol > -1) aggregatedData[k][targetCol] = (aggregatedData[k][targetCol] / daysToKeep).toFixed(1);
          if (totalColIdx > -1) aggregatedData[k][totalColIdx] = (aggregatedData[k][totalColIdx] / daysToKeep).toFixed(1);
        });
      }
      
      filteredRows = Object.values(aggregatedData);
    } 

    // ==========================================
    // 5. POST-MATH FILTERS (Threshold, Ghost, Anomaly)
    // ==========================================
    if (isGhost && targetCol > -1) {
      filteredRows = filteredRows.filter(row => (parseFloat(String(row[targetCol])) || 0) === 0);
    } 
    else if (threshold > 0 && totalColIdx > -1) {
      let tempThresh = filteredRows.filter(row => (parseFloat(String(row[totalColIdx]).replace(/[^0-9.-]+/g,"")) || 0) >= threshold);
      if (tempThresh.length > 0) { filteredRows = tempThresh; }
    }
    
    if (isAnomaly && targetCol > -1 && totalColIdx > -1) {
      filteredRows = filteredRows.filter(row => {
        let tgt = parseFloat(row[targetCol]) || 0;
        let tot = parseFloat(row[totalColIdx]) || 1;
        return (tgt / tot) > 0.3; 
      });
    }

    // ==========================================
    // 6. SORTING AND LIMITS
    // ==========================================
    let topResults = [];
    if (isTrend && dayIdx > -1) {
      topResults = filteredRows.sort((a, b) => new Date(a[dayIdx]) - new Date(b[dayIdx])).slice(0, limit);
    } else if (targetCol > -1 && !isExecutive) {
      topResults = filteredRows.sort((a, b) => {
        let valA = parseFloat(String(a[targetCol]).replace(/[^0-9.-]+/g,"")) || 0;
        let valB = parseFloat(String(b[targetCol]).replace(/[^0-9.-]+/g,"")) || 0;
        return sortAscending ? valA - valB : valB - valA; 
      }).slice(0, limit);
    } else {
      topResults = filteredRows.slice(0, limit); 
    }

    if (topResults.length === 0) return { data: [], msg: `No matching records found.` };

    // ==========================================
    // 7. LEFT JOIN ENGINE
    // ==========================================
    let targetIds = topResults.map(row => String(row[driverIdIdx]).trim());
    let joinedSecondaryData = {}; 
    let globalHeaders = new Set(driverHeaders);
    targetIds.forEach(id => { if (!joinedSecondaryData[id]) joinedSecondaryData[id] = {}; });

    Object.keys(configs).forEach(key => {
      if (key === driver || configs[key].id.includes("PASTE_YOUR_")) return; 
      try {
        let secData;
        if (key === "merchant") secData = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getDisplayValues();
        else secData = SpreadsheetApp.openById(configs[key].id).getSheetByName(configs[key].tab).getDataRange().getDisplayValues();
        
        const secHeaders = secData[0].map(h => h.toLowerCase().trim());
        secHeaders.forEach(h => globalHeaders.add(h));
        const secIdIdx = secHeaders.findIndex(h => h.replace(/\s+/g, '_') === "merchant_id" || h === "id");

        if (secIdIdx > -1) {
          secData.slice(1).forEach(row => {
            let id = String(row[secIdIdx]).trim();
            if (joinedSecondaryData.hasOwnProperty(id)) {
              secHeaders.forEach((h, i) => { if (row[i] !== "") joinedSecondaryData[id][h] = row[i]; });
            }
          });
        }
      } catch(e) { console.log("Left Join failed on " + key); }
    });

    // ==========================================
    // 8. THE DISPLAY SCRUBBER (Strict Output Builder)
    // ==========================================
    let allHeadersArr = Array.from(globalHeaders);
    let requestedColsSet = new Set();
    
    let finalQ = q; 
    let tMatch = finalQ.match(/(?:minimum|min|at least|>|greater than|more than)\s*(\d+)(?:\s+(?:total orders|orders|total|rescues|rescued|metric))?/i);
    if (tMatch) finalQ = finalQ.replace(tMatch[0], ' '); 
    finalQ = finalQ.replace(/\b(?:last|past)\s+\d+\s+(?:days|day|weeks|week|months|month)\b/gi, ' '); 

    let searchMappings = [];
    allHeadersArr.forEach(h => {
      let normH = h.replace(/\s+/g, '_');
      for (let key in aliases) {
        if (normH === key || normH.includes(key)) {
          aliases[key].forEach(alias => { searchMappings.push({ header: h, alias: alias }); });
        }
      }
    });

    searchMappings.sort((a, b) => b.alias.length - a.alias.length);
    searchMappings.forEach(mapping => {
      let regex = new RegExp('\\b' + mapping.alias + '\\b', 'i');
      if (regex.test(finalQ)) { requestedColsSet.add(mapping.header); finalQ = finalQ.replace(regex, ' '); }
    });

    // --- IDENTIFY THE MAIN ENTITY LABEL (Merchant Name, Area, etc.) ---
    let entityHeader = driverHeaders[nameIdx];
    if (isExecutive) entityHeader = driverHeaders[nameIdx];
    else if (isCohortArea && areaIdx > -1) entityHeader = driverHeaders[areaIdx];
    else if (isCohortManager && amIdx > -1) entityHeader = driverHeaders[amIdx];
    else if (isChannelSplit && channelIdx > -1) entityHeader = driverHeaders[channelIdx];

    // --- REQUIRED MINIMAL COLUMNS ONLY ---
    requestedColsSet.add(entityHeader); 
    if (targetCol > -1) requestedColsSet.add(driverHeaders[targetCol]); 
    
    // --- CONTEXTUAL FORCED COLUMNS ---
    if (isTrend && dayIdx > -1) requestedColsSet.add(driverHeaders[dayIdx]); 
    if (isRate && targetCol > -1 && totalColIdx > -1) requestedColsSet.add("Calculated Rate %");
    if (isHealthCheck) {
      allHeadersArr.forEach(h => {
        if (h.includes("rescue") || h.includes("cancel") || h.includes("fir") || h.includes("pos")) requestedColsSet.add(h);
      });
    }

    let requestedHeaderNames = Array.from(requestedColsSet);
    
    // Clean Column Sorting
    requestedHeaderNames.sort((a, b) => {
       if (a === "Calculated Rate %") return 1; 
       if (b === "Calculated Rate %") return -1;
       if (dayIdx > -1 && a === driverHeaders[dayIdx]) return -1; 
       if (dayIdx > -1 && b === driverHeaders[dayIdx]) return 1;
       if (a === entityHeader) return -1; 
       if (b === entityHeader) return 1;
       if (targetCol > -1 && a === driverHeaders[targetCol]) return 1; 
       if (targetCol > -1 && b === driverHeaders[targetCol]) return -1;
       return 0;
    });
    
    let finalRows = topResults.map(driverRow => {
      let id = String(driverRow[driverIdIdx]).trim();
      return requestedHeaderNames.map(h => {
        if (h === "Calculated Rate %") {
          let tgt = parseFloat(String(driverRow[targetCol]).replace(/[^0-9.-]+/g,"")) || 0;
          let tot = parseFloat(String(driverRow[totalColIdx]).replace(/[^0-9.-]+/g,"")) || 0;
          return tot > 0 ? ((tgt / tot) * 100).toFixed(2) + "%" : "0%";
        }
        let dIdx = driverHeaders.indexOf(h);
        if (dIdx > -1) return (driverRow[dIdx] === undefined || driverRow[dIdx] === "") ? "null" : driverRow[dIdx];
        let val = joinedSecondaryData[id] ? joinedSecondaryData[id][h] : "null";
        return (val === undefined || val === "") ? "null" : val;
      });
    });

    if (isRate) {
      let rateIdx = requestedHeaderNames.indexOf("Calculated Rate %");
      finalRows.sort((a, b) => {
        let valA = parseFloat(a[rateIdx]) || 0;
        let valB = parseFloat(b[rateIdx]) || 0;
        return sortAscending ? valA - valB : valB - valA;
      });
    }

    let displayHeaders = requestedHeaderNames.map(h => h.replace(/_/g, ' ').replace(/\b\w/g, char => char.toUpperCase()));
    return { data: [displayHeaders].concat(finalRows), msg: "Success" };

  } catch (e) { return { data: null, msg: "Backend Error: " + String(e) }; }
}

function exportToSheet(tableData) {
  try {
    if (!tableData || tableData.length < 1) return { msg: "No data to export!" };
    const fileName = "Partner_Intel_Export_" + Utilities.formatDate(new Date(), "GMT+4", "yyyy-MM-dd_HH:mm");
    const newSs = SpreadsheetApp.create(fileName);
    const sheet = newSs.getSheets()[0]; 
    sheet.getRange(1, 1, tableData.length, tableData[0].length).setValues(tableData);
    newSs.setFrozenRows(1);
    sheet.getRange(1, 1, 1, tableData[0].length).setFontWeight("bold");
    return { msg: "Successfully exported!", url: newSs.getUrl() };
  } catch (e) { return { msg: "Export failed: " + String(e) }; }
}