// HubSpot course label → canonical sheet course name
var COURSE_HS_TO_SHEET = {
  'python edublocks'                          : 'Python EduBlocks',
  'game development and ai with scratch'      : 'Game Dev and AI with Scratch',
  'design, code and create with roblox'       : 'Design Code and create with Roblox',
  'design code and create with roblox'        : 'Design Code and create with Roblox'
};

// Returns sheet-canonical course name for display (falls back to original if no alias).
function canonicalCourseName(name) {
  var key = (name || '').toLowerCase().trim();
  return COURSE_HS_TO_SHEET[key] || name;
}

// Normalize course name for comparison only — strips punctuation/abbreviations so both sides match.
function normalizeCourseNameForMatch(name) {
  var s = (name || '').toLowerCase().trim();
  s = s.replace(/\bgame development\b/, 'game dev');
  s = s.replace(/,/g, '');
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

function safeParseHubspotNumber(value, defaultValue = 0) {
  if (value === null || value === undefined) return defaultValue;
  if (typeof value === 'number') return value;
  // Remove everything that isn't a digit, a decimal point, or a minus sign
  const cleaned = String(value).replace(/[^0-9.-]/g, '');
  const parsed = parseFloat(cleaned);
  return isNaN(parsed) ? defaultValue : parsed;
}



// ── Execution-level JLID cache ──────────────────────────────────────────────
// GAS executions are isolated — this var resets each run, so it's safe to cache.
// Eliminates duplicate HubSpot calls (deals/search + contacts + tickets) for the
// same JLID within one trigger/function run.
var _hubspotJlidCache = {};

function fetchHubspotByJlid(jlid, skipChurnCheck) {
  Logger.log('fetchHubspotByJlid called for JLID: ' + jlid);

  if (!jlid) return { success: false, message: 'JLID is required.' };

  // Return cached result — avoids 4 API calls per duplicate JLID lookup
  if (_hubspotJlidCache[jlid]) {
    Logger.log('fetchHubspotByJlid: cache hit for ' + jlid);
    return _hubspotJlidCache[jlid];
  }

  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const hubspotApiUrl = 'https://api.hubapi.com/crm/v3/objects/deals/search';

  const properties = [
    'dealname', 'jetlearner_id', 'amount', 'deal_currency_code', 'hs_object_id', 'age', 'learner_status',
    'module_start_date', 'module_end_date', 'total_classes_committed_through_learner_s_journey',
    'current_teacher', 'current_course', 'time_zone', 'regular_class_day', 'frequency_of_classes',
    'payment_type', 'subscription', 'subscription_tenure', 'payment_term', 'class_timings',
    'regular_class_time__in_cet_', 'regular_class_time_in_cet',
    'learner_practice_document_link', 'installment_type', 'installment_terms_final',
    'installment_months', 'installment_received_months__cloned_', 'payment_due_date',
    'full_payment_received__y_n_', 'jet_guide', 'cls_manager', 'teacher_manager',
    'parent_email', 'parent_name', 'lastname', 'phone_number_deal_',
    'stage____payment_trigger_date', 'zoom_masked_link', 'urge_on_pause_date',
    'current_subscription_taken_classes', 'learner_health', 'learner_health_reason_code',
    'country', 'learning_kit_cost',
    'current_subscription___total_classes_offered', 'current_subscription_taken_classes_till_date',
    'number_of_classes_offered', 'total_number_of_complementary_classes_offered',
    'previous_teachers', 'migration_request_count'
  ];

  const requestBody = {
    filterGroups: [{ filters: [{ propertyName: 'jetlearner_id', operator: 'EQ', value: jlid }] }],
    properties: properties,
    limit: 1
  };

  const options = {
    method: 'post',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  };

  try {
    const response = monitoredFetch(hubspotApiUrl, options);
    const responseBody = response.getContentText();

    if (response.getResponseCode() !== 200) {
      Logger.log(`HubSpot API Error (${response.getResponseCode()}): ${responseBody}`);
      return { success: false, message: `HubSpot API Error (${response.getResponseCode()})` };
    }

    const jsonResponse = JSON.parse(responseBody);

    if (jsonResponse.results && jsonResponse.results.length > 0) {
      const contactProperties = jsonResponse.results[0].properties; 
      
      const smartPhone = getBestPhoneNumberForDeal(contactProperties.hs_object_id);
      const finalParentPhone = smartPhone || contactProperties.phone_number_deal_ || contactProperties.phone || '';

      const tenure = safeParseHubspotNumber(contactProperties.subscription_tenure);
      const dealAmount = safeParseHubspotNumber(contactProperties.amount);
      const currencyCode = contactProperties.deal_currency_code || 'EUR'; 
      let calculatedDiscount = 0;

      if (tenure > 0 && dealAmount > 0) {
          const standardPriceEur = tenure * 149; 
          const conversionRate = getConversionRate(currencyCode); 
          const standardPriceLocal = standardPriceEur * conversionRate;
          if (standardPriceLocal > dealAmount) {
              const rawDiscount = standardPriceLocal - dealAmount;
              calculatedDiscount = parseFloat(rawDiscount.toFixed(2));
          }
      }

      // --- NEW: CHURN RISK CALCULATION ---
      // Skippable (skipChurnCheck) — this runs an extra HubSpot ticket search
      // (limit 100, sorted) that most callers never asked for. Measured
      // (2026-07-30): a large chunk of fetchHubspotByJlid's cost on the
      // public address-page load, which never displays churnAlert at all.
      let churnAlert = null;
      if (!skipChurnCheck) try {
          const ticketStats = getMigrationHistoryStats(jlid);
          const today = new Date();
          const threeMonthsAgo = new Date();
          threeMonthsAgo.setMonth(today.getMonth() - 3);

          // Filter tickets: Only count migrations in the last 90 days
          const recentMigrations = ticketStats.events.filter(t => {
              const tDate = new Date(t.date);
              return tDate >= threeMonthsAgo;
          });

          if (recentMigrations.length >= 2) {
              churnAlert = {
                  level: 'Critical',
                  count: recentMigrations.length,
                  message: `⚠️ HIGH RISK: This learner has moved ${recentMigrations.length} times in the last 3 months!`
              };
          } else if (recentMigrations.length === 1) {
              churnAlert = {
                  level: 'Warning',
                  count: 1,
                  message: `Note: Learner moved 1 time recently.`
              };
          }
      } catch (statsErr) {
          Logger.log("Error calculating churn risk: " + statsErr.message);
      }
      // -----------------------------------

      // Helper: Parse Class Timings
      const parseClassTimings = (t) => { 
          if(!t) return []; 
          if(t.includes(' at ')) return t.split(';').map(s=>{const p=s.trim().match(/(\w+)\s+at\s+(\d{1,2}:\d{2}\s(?:AM|PM))/i);return p?{day:p[1],time:p[2]}:null}).filter(Boolean); 
          return t.split(/[,;]/).map(d=>d.trim()?{day:d.trim(),time:''}:null).filter(Boolean); 
      };

      // Helper: Parse Payment Plan
      const parsePaymentPlan = (h) => { 
          if(!h) return {paymentPlanType:'Upfront',installmentFrequency:'',customPlanDetails:''}; 
          h=h.toLowerCase(); 
          if(h.includes('installment')) return {paymentPlanType:'Installment',installmentFrequency:h.includes('quarterly')?'Quarterly':'Monthly',customPlanDetails:''}; 
          return {paymentPlanType:'Upfront',installmentFrequency:'',customPlanDetails:''}; 
      };

      const paymentPlanParsed = parsePaymentPlan(contactProperties.payment_type);

      const data = {
        dealId: contactProperties.hs_object_id || null,
        jlid: contactProperties.jetlearner_id || jlid,
        learnerName: `${contactProperties.dealname || ''}`.trim(),
        parentName: [contactProperties.parent_name, contactProperties.lastname].filter(function(n){ return n && String(n).trim() && String(n).trim() !== '--'; }).join(' ').trim() || '',
        parentEmail: contactProperties.parent_email || '',
        parentContact: finalParentPhone, 
        course: getCourseLabel(contactProperties.current_course) || '',
        subscriptionTenureMonths: tenure,
        dealAmount: dealAmount,
        age: contactProperties.age || '', 
        currentTeacher: getTeacherLabel(contactProperties.current_teacher) || '',
        newTeacher: '', 
        startingDate: contactProperties.module_start_date || '', 
        endDate: contactProperties.module_end_date || '',
        subscriptionStartDate: contactProperties.current_subscription_start_date || '', 
        planName: contactProperties.subscription || '',
        learnerStatus: contactProperties.learner_status || 'Unknown',
        pauseDate: contactProperties.urge_on_pause_date || null,
        classSessions: parseClassTimings(contactProperties.class_timings || contactProperties.regular_class_day),
        cetClassSessions: (function(){ var s = parseClassTimings(contactProperties.class_timings || contactProperties.regular_class_day); if (s.length > 0 && s[0].time) return s; var _t = contactProperties.regular_class_time_in_cet || contactProperties.regular_class_time__in_cet_ || ''; if (_t) return [{day: contactProperties.regular_class_day || '', time: _t}]; return s; })(),
        paymentType: paymentPlanParsed.paymentPlanType,
        installmentFrequency: paymentPlanParsed.installmentFrequency,
        customPlanDetails: paymentPlanParsed.customPlanDetails,
        zoomLink: contactProperties.zoom_masked_link || '',
        practiceDocumentLink: contactProperties.learner_practice_document_link || '',
        jetGuideName: getHSUserLabel(contactProperties.jet_guide) || '',
        clsManagerName: getHSUserLabel(contactProperties.cls_manager) || '',
        tpManagerName: getHSUserLabel(contactProperties.teacher_manager) || '',
        tpManagerHsId: contactProperties.teacher_manager || '',
        currency: contactProperties.deal_currency_code || 'EUR', 
        sessionsPerWeek: contactProperties.frequency_of_classes || '',
        timezone: contactProperties.time_zone || '',
        paymentReceivedDate: contactProperties.stage____payment_trigger_date || null,
        installmentTerms: contactProperties.installment_terms_final || '',
        installmentType: contactProperties.installment_type || '',
        paymentTypeRaw: contactProperties.payment_type || '',
        classesOffered: contactProperties.number_of_classes_offered || '',
        complementaryClasses: contactProperties.total_number_of_complementary_classes_offered || '',
        installmentMonths: contactProperties.installment_months || '',
        installmentReceivedMonths: contactProperties.installment_received_months__cloned_ || '',
        discount: calculatedDiscount,
        
        // Pass the alert object
        churnAlert: churnAlert,

        // Learner health & subscription detail
        learnerHealth:           contactProperties.learner_health || '',
        learnerHealthReasonCode: contactProperties.learner_health_reason_code || '',
        currentSubscriptionTakenClasses: contactProperties.current_subscription_taken_classes || '',
        moduleStartDate:         contactProperties.module_start_date || '',
        totalClassesJourney:     contactProperties.total_classes_committed_through_learner_s_journey || '',
        country:                 contactProperties.country || '',
        learningKitCost:         parseFloat(contactProperties.learning_kit_cost) || 0,
        currentSubscriptionTotalClassesOffered: contactProperties.current_subscription___total_classes_offered || '',
        currentSubscriptionTakenClassesTillDate: contactProperties.current_subscription_taken_classes_till_date || ''
      };
      
      var _cachedResult = { success: true, data: data };
      _hubspotJlidCache[jlid] = _cachedResult; // Cache for remainder of this execution
      return _cachedResult;
    } else {
      return { success: false, message: 'No learner found with this JLID.' };
    }
  } catch (error) {
    return { success: false, message: 'HubSpot Connection Error: ' + error.message };
  }
}



function logEmailToHubspot(dealId, subject, htmlBody) {
  if (!dealId) {
    Logger.log('[HubSpot Logging] Skipped: No Deal ID provided.');
    return;
  }

  Logger.log(`[HubSpot Logging] Logging email for Deal ID: ${dealId}`);
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!token) {
    Logger.log('[HubSpot Logging] Failed: HubSpot API token not configured.');
    return;
  }

  const hubspotApiUrl = 'https://api.hubapi.com/crm/v3/objects/emails';

  const requestBody = {
    properties: {
      hs_timestamp: new Date().toISOString(),
      hs_email_subject: subject,
      hs_email_html_body: htmlBody,
      hs_email_direction: 'EMAIL', // Indicates an email sent from your system
      hs_email_status: 'SENT'
    },
    associations: [
      {
        to: {
          id: dealId
        },
        types: [
          {
            // This is the standard HubSpot association type for an email to a deal
            associationCategory: "HUBSPOT_DEFINED",
            associationTypeId: 214 
          }
        ]
      }
    ]
  };

  const options = {
    method: 'post',
    headers: {
      'Authorization': 'Bearer ' + token,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  };

  try {
    const response = monitoredFetch(hubspotApiUrl, options);
    const responseCode = response.getResponseCode();
    if (responseCode === 201) { // 201 Created is the success code for this API call
      Logger.log(`[HubSpot Logging] Successfully logged email to deal ${dealId}.`);
    } else {
      Logger.log(`[HubSpot Logging] Error logging email. Status: ${responseCode}, Response: ${response.getContentText()}`);
    }
  } catch (error) {
    Logger.log(`[HubSpot Logging] FATAL ERROR logging email: ${error.message}`);
  }
}

function fetchLatestMigrationTicket(jlid) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const hubspotApiUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';

  const PIPELINE_ID = '66161281';
  
  const CANCELLED_STAGES = ['133821818', '153457301'];

  const properties = [
    'current_teacher__t_',
    'new_teacher',
    'reason_of_migration__t_',
    'current_course__t_',
    'current_course',
    'future_course_1',
    'future_course_2',
    'future_course_3',
    'regular_class_day__t_',
    'regular_class_time__in_cet_',
    'pre_migration_last_class_conducted_date__t_',
    'hs_pipeline_stage',
    'subject',
    'createdate' // Asking for it, but will fallback to root
  ];

  const requestBody = {
    filterGroups: [{
      filters: [
        { propertyName: "hs_pipeline", operator: "EQ", value: PIPELINE_ID },
        { propertyName: "learner_uid", operator: "EQ", value: jlid },
        { propertyName: "hs_pipeline_stage", operator: "NOT_IN", values: CANCELLED_STAGES }
      ]
    }],
    properties: properties,
    limit: 10
  };

  try {
    const options = {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    };
    
    const response = monitoredFetch(hubspotApiUrl, options);
    if (response.getResponseCode() !== 200) {
      Logger.log(`HubSpot ticket search error (${response.getResponseCode()}): ${response.getContentText()}`);
      return { found: false, message: `HubSpot API Error (${response.getResponseCode()})` };
    }
    const data = JSON.parse(response.getContentText());

    if (data.results && data.results.length > 0) {
      Logger.log(`Found ${data.results.length} tickets for JLID: ${jlid}`);

      // --- MANUAL SORTING LOGIC (FIXED) ---
      // We use 'ticket.createdAt' (Root Level) because 'properties.createdate' was null
      const sortedTickets = data.results.sort((a, b) => {
        const dateA = new Date(a.createdAt); 
        const dateB = new Date(b.createdAt);
        return dateB - dateA; // Descending (Newest first)
      });

      const latestTicket = sortedTickets[0];
      const props = latestTicket.properties;
      
      Logger.log(`✅ Selected Newest Ticket:`);
      Logger.log(`   ID: ${latestTicket.id}`);
      Logger.log(`   Root CreatedAt: ${latestTicket.createdAt}`);
      Logger.log(`   Subject: ${props.subject}`);
      Logger.log(`   current_course__t_: ${props.current_course__t_}`);
      Logger.log(`   current_course: ${props.current_course}`);
      Logger.log(`   future_course_1: ${props.future_course_1}`);
      Logger.log(`   future_course_2: ${props.future_course_2}`);

      return {
        found: true,
        ticketId: latestTicket.id,
        oldTeacher: getTeacherLabel(props.current_teacher__t_) || '',
        newTeacher: getTeacherLabel(props.new_teacher) || '',
        reason: props.reason_of_migration__t_ || '',
        ticketCourse: props.current_course__t_ ? (getCourseLabel(props.current_course__t_) || props.current_course__t_) : '',
        classDay: props.regular_class_day__t_ || '',
        classTime: props.regular_class_time__in_cet_ || '',
        preLastClassDate: props.pre_migration_last_class_conducted_date__t_ || '',
        rawProperties: props
      };
    }
    
    Logger.log(`No tickets found for JLID: ${jlid}`);
    return { found: false };

  } catch (e) {
    Logger.log("Error fetching ticket: " + e.message);
    return { found: false };
  }
}

function fetchMigrationHybridData(jlid) {
  // A. Fetch Deal Data
  const dealResult = fetchHubspotByJlid(jlid);
  if (!dealResult.success) return dealResult;

  const finalData = dealResult.data;

  // B. Fetch Ticket Data
  const ticketResult = fetchLatestMigrationTicket(jlid);

  if (ticketResult.found) {
    // 1. Teachers
    if (ticketResult.oldTeacher) finalData.currentTeacher = ticketResult.oldTeacher; 
    if (ticketResult.newTeacher) finalData.newTeacher = ticketResult.newTeacher; 
    
    // 2. Reason
    if (ticketResult.reason) finalData.migrationReason = ticketResult.reason;
    finalData.ticketId = ticketResult.ticketId || '';

    // 3. Course (CRITICAL FIX: Ticket course overrides Deal course)
    if (ticketResult.ticketCourse) {
        finalData.course = ticketResult.ticketCourse;
    }

    // 4. Schedule
    if (ticketResult.classDay || ticketResult.classTime) {
        finalData.ticketSchedule = {
            day: ticketResult.classDay,
            time: ticketResult.classTime
        };
    }

    // 5. Pre-migration last class date (CCTC warning)
    if (ticketResult.preLastClassDate) finalData.preLastClassDate = ticketResult.preLastClassDate;

    // 6. Future courses from ticket (needed for CCTC "Next Course" display)
    var _tp = ticketResult.rawProperties || {};
    finalData.futureCourse1 = getCourseLabel(_tp.future_course_1) || '';
    finalData.futureCourse2 = getCourseLabel(_tp.future_course_2) || '';
    finalData.futureCourse3 = getCourseLabel(_tp.future_course_3) || '';

    finalData.source = "Hybrid (Deal + Ticket)";
  } else {
    finalData.source = "Deal Only";
  }

  // Resolve a booking-ready IANA timezone — explicit deal timezone label preferred,
  // falls back to a country-based guess (e.g. Sri Lanka → Asia/Colombo) if the deal
  // has no timezone set at all.
  try {
    finalData.suggestedIana = _resolveIanaFromTimezoneOrCountry(finalData.timezone, finalData.country);
  } catch(tzErr) {
    Logger.log('[fetchMigrationHybridData] suggestedIana resolution failed: ' + tzErr.message);
    finalData.suggestedIana = '';
  }

  // Pre-warm Teacher Courses cache so upskilling check on teacher selection is instant.
  try { warmTeacherCoursesCache(); } catch(wce) {}

  return { success: true, data: finalData };
}

function fetchHubspotRenewalData(jlid) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  
  // 1. Search for potential deals
  const searchUrl = 'https://api.hubapi.com/crm/v3/objects/deals/search';
  const searchPayload = {
    filterGroups: [{ filters: [{ propertyName: 'jetlearner_id', operator: 'EQ', value: jlid }] }],
    sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }],
    properties: ['dealname', 'amount', 'deal_currency_code', 'parent_name', 'parent_email', 'jetlearner_id'],
    limit: 5
  };
  
  try {
    const searchRes = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(searchPayload),
      muteHttpExceptions: true
    });

    if (searchRes.getResponseCode() !== 200) {
        return { success: false, message: `HubSpot API Error (${searchRes.getResponseCode()})` };
    }
    const searchJson = JSON.parse(searchRes.getContentText());
    if (!searchJson.results || searchJson.results.length === 0) {
        return { success: false, message: "No Deal found for this JLID." };
    }

    // 2. Find the deal that actually has line items
    let targetDeal = null;
    let lineItemIds = [];

    for (const deal of searchJson.results) {
        const assocUrl = `https://api.hubapi.com/crm/v4/objects/deals/${deal.id}/associations/line_items`;
        const assocRes = monitoredFetch(assocUrl, {
            method: 'get',
            headers: { 'Authorization': 'Bearer ' + token },
            muteHttpExceptions: true
        });

        if (assocRes.getResponseCode() !== 200) continue;
        const assocJson = JSON.parse(assocRes.getContentText());
        if (assocJson.results && assocJson.results.length > 0) {
            targetDeal = deal;
            lineItemIds = assocJson.results.map(r => ({ id: r.toObjectId }));
            break; 
        }
    }

    if (!targetDeal) {
        return { success: false, message: "Deal found, but 0 line items attached." };
    }

    // 3. Fetch details for those line items
    const batchUrl = `https://api.hubapi.com/crm/v3/objects/line_items/batch/read`;
    const batchPayload = {
        properties: [
            'name', 'price', 'discount', 'hs_total_discount', 'net_price', 'currency', 'quantity', 'hs_createdate',
            // VALIDATED PROPERTIES FROM DEBUG LOGS
            'payment_received_date___cloned_', 
            'renewal__payment_type__cloned_', 
            'renewal__payment_term__cloned_',
            'full_payment_received__y_n___cloned_',
            'hs_recurring_billing_number_of_payments'
        ],
        inputs: lineItemIds
    };
    
    const batchRes = monitoredFetch(batchUrl, {
        method: 'post',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(batchPayload),
        muteHttpExceptions: true
    });

    if (batchRes.getResponseCode() !== 200) {
        Logger.log(`HubSpot batch line items error (${batchRes.getResponseCode()}): ${batchRes.getContentText()}`);
        return { success: false, message: `Failed to fetch line items (${batchRes.getResponseCode()})` };
    }
    const batchJson = JSON.parse(batchRes.getContentText());
    let processedItems = [];

    if (batchJson.results) {
        // Sort by ID Descending (Newest First) since createdate was null in logs
        const sortedResults = batchJson.results.sort((a, b) => parseInt(b.id) - parseInt(a.id));

        processedItems = sortedResults.map(item => {
            const p = item.properties;
            const qty = parseFloat(p.quantity) || 1;
            const price = parseFloat(p.price) || 0;
            const discount = parseFloat(p.hs_total_discount) || parseFloat(p.discount) || 0;
            const net = p.net_price ? parseFloat(p.net_price) : ((price * qty) - discount);

            // Date Parsing (Handle '2025-12-21')
            let finalDate = '';
            let rawDate = p.payment_received_date___cloned_;
            if (rawDate) {
                // If it's already YYYY-MM-DD, use it. If timestamp, convert.
                if (rawDate.includes('-')) finalDate = rawDate;
                else if (!isNaN(rawDate)) finalDate = new Date(parseInt(rawDate)).toISOString().split('T')[0];
            }

            return {
                id: item.id,
                name: p.name || 'Unknown Item',
                createdDate: p.hs_createdate || "N/A", // Display only
                unitPrice: (price * qty).toFixed(2),
                discount: discount.toFixed(2),
                netPrice: net.toFixed(2),
                currency: p.currency,
                
                // Mapped Custom Fields
                paymentDate: finalDate, 
                paymentType: p.renewal__payment_type__cloned_ || 'Upfront',
                frequency: p.renewal__payment_term__cloned_ || 'Monthly',
                installments: p.hs_recurring_billing_number_of_payments || '1',
                isFullPayment: p.full_payment_received__y_n___cloned_
            };
        });
    }

    return { 
        success: true, 
        data: {
            deal: {
                dealId: targetDeal.id,
                learnerName: targetDeal.properties.dealname || '',
                parentName: targetDeal.properties.parent_name || '',
                parentEmail: targetDeal.properties.parent_email || '',
                currency: targetDeal.properties.deal_currency_code || 'EUR'
            },
            lineItems: processedItems
        }
    };

  } catch (e) {
    Logger.log("Error: " + e.message);
    return { success: false, message: "Server Error: " + e.message };
  }
}

function fetchDealsByOnboardingCompletionDate(fromDate, toDate) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!token) throw new Error('HubSpot API token not configured.');

  const hubspotApiUrl = 'https://api.hubapi.com/crm/v3/objects/deals/search';
  const onboardingDateProperty = 'onboarding_completion_date';

  // Using the exact internal property names provided by the user
  const propertiesToFetch = [
    'dealname', 'jetlearner_id', 'amount', 'deal_currency_code', 'hs_object_id', 'age', 'learner_status',
    'module_start_date', 'module_end_date', 'total_classes_committed_through_learner_s_journey',
    'current_teacher', 'current_course', 'time_zone', 'regular_class_day', 'frequency_of_classes',
    'payment_type', 'subscription', 'subscription_tenure', 'payment_term',
    'learner_practice_document_link', onboardingDateProperty
  ];

  const requestBody = {
    filterGroups: [{
      filters: [{
        propertyName: onboardingDateProperty,
        operator: 'BETWEEN',
        highValue: new Date(`${toDate}T23:59:59Z`).getTime(),
        value: new Date(`${fromDate}T00:00:00Z`).getTime()
      }]
    }],
    properties: propertiesToFetch,
    limit: 100 
  };
  
  const options = {
    method: 'post',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  };

  const response = monitoredFetch(hubspotApiUrl, options);
  if (response.getResponseCode() !== 200) {
    throw new Error(`HubSpot API Error (${response.getResponseCode()}): ${response.getContentText()}`);
  }
  const jsonResponse = JSON.parse(response.getContentText());
  return jsonResponse.results || [];
}

function fetchLatestSalesNoteForDeal(dealId) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!token) throw new Error('HubSpot API key not configured.');

  // 1. Get associations to the 5 most recent notes
  const associationUrl = `https://api.hubapi.com/crm/v4/objects/deal/${dealId}/associations/note?limit=5`;
  const assocOptions = { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true };
  const assocResponse = monitoredFetch(associationUrl, assocOptions);

  if (assocResponse.getResponseCode() !== 200) {
      Logger.log(`Could not fetch note associations for deal ${dealId}. Status: ${assocResponse.getResponseCode()}`);
      return null;
  }
  
  const assocData = JSON.parse(assocResponse.getContentText());
  if (!assocData.results || assocData.results.length === 0) {
      Logger.log(`No notes found for deal ${dealId}.`);
      return null;
  }
  
  const noteIds = assocData.results.map(r => r.toObjectId);

  // 2. Fetch the content of those 5 notes
  const notesUrl = `https://api.hubapi.com/crm/v3/objects/notes/batch/read`;
  const notesOptions = {
    method: 'post',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify({
      properties: ["hs_note_body", "hs_createdate"],
      inputs: noteIds.map(id => ({ id }))
    }),
    muteHttpExceptions: true
  };

  const notesResponse = monitoredFetch(notesUrl, notesOptions);
  if (notesResponse.getResponseCode() !== 200) {
      Logger.log(`Could not fetch note details for deal ${dealId}. Status: ${notesResponse.getResponseCode()}`);
      return null;
  }

  const notesData = JSON.parse(notesResponse.getContentText());
  if (!notesData.results || notesData.results.length === 0) return null;

  // Sort notes by creation date, most recent first
  const sortedNotes = notesData.results.sort((a, b) => new Date(b.properties.hs_createdate) - new Date(a.properties.hs_createdate));
  const noteBodies = sortedNotes.map(n => n.properties.hs_note_body).filter(Boolean);

  // 3. Intelligently find the best note
  // Priority 1: Find the detailed 15-point Sales Note.
  const salesNote = noteBodies.find(note => /^\s*1:\s*Learner Name/im.test(note.replace(/<[^>]*>/g, '')));
  if (salesNote) {
    Logger.log(`Found detailed 15-point Sales Note for deal ${dealId}.`);
    return salesNote;
  }

  // Priority 2: Find the shorter Onboarding Note as a fallback.
  const onboardingNote = noteBodies.find(note => /payment received/i.test(note) && /athena checked/i.test(note));
  if (onboardingNote) {
    Logger.log(`Sales Note not found. Falling back to Onboarding Note for deal ${dealId}.`);
    return onboardingNote;
  }

  // Priority 3: Return the most recent note if no specific format is found.
  Logger.log(`No specific note format found. Returning most recent note for deal ${dealId}.`);
  return noteBodies[0] || null;
}

/**
 * [REWRITTEN] Parses different formats of sales/onboarding notes into a standardized object.
 * This version is robust and handles both the 15-point Sales Note and the shorter Onboarding Note.
 * @param {string} noteText - The raw text of the note.
 * @returns {Object} A structured object with the parsed data.
 */
function parseSalesNote(noteText) {
  if (!noteText) return {};
  const data = {};
  const cleanText = noteText.replace(/<[^>]*>/g, '\n'); // Strip HTML tags and replace with newlines for better regex matching

  // Helper function for robust extraction
  const extract = (regex, text = cleanText) => (text.match(regex) || [])[1]?.trim() || null;

  // --- Detection Logic ---
  const isSalesNote = /^\s*1:\s*Learner Name/im.test(cleanText);
  const isOnboardingNote = /payment received/i.test(cleanText) && /athena checked/i.test(cleanText);

  if (isSalesNote) {
    Logger.log("Parsing as a detailed 15-point Sales Note.");
    data.learnerName = extract(/1:\s*Learner Name:\s*([^\n]+)/i);
    
    // Improved regex to handle currency symbol before or after the amount
    const dealAmountMatch = cleanText.match(/3:\s*Total Deal Amount with currency:\s*([€$£A-Z]+)?\s*([\d.,]+)\s*([€$£A-Z]+)?/i);
    if (dealAmountMatch) {
        data.totalDealCurrency = (dealAmountMatch[1] || dealAmountMatch[3] || '').trim().toUpperCase();
        data.totalDealAmount = parseFloat(dealAmountMatch[2].replace(/[.,]$/g, '').replace(/,/g, ''));
    }
    
    data.paymentType = extract(/4:\s*Payment Type:\s*([^\n]+)/i);
    data.subscriptionDuration = parseInt(extract(/8:\s*Subscription Duration:\s*(\d+)/i), 10) || null;
    data.courseEnrolled = extract(/11:\s*Course enrolled on:\s*([^\n]+)/i);
    data.committedClasses = parseInt(extract(/12:\s*Number of committed class:\s*(\d+)/i), 10) || null;
    data.classFrequency = extract(/15:\s*Class Frequency:\s*(.+)/i);
    data.teacherPreference = extract(/10:\s*Pref teacher:\s*([^\n]+)/i);

  } else if (isOnboardingNote) {
    Logger.log("Parsing as a short Onboarding Note.");
    
    const paymentMatch = cleanText.match(/Payment Received\s*-\s*([\d.,]+)\s*([A-Z]{3})/i);
    if (paymentMatch) {
      data.totalDealAmount = parseFloat(paymentMatch[1].replace(/,/g, ''));
      data.totalDealCurrency = paymentMatch[2].toUpperCase();
    }
    
    data.courseEnrolled = extract(/Athena Checked\s*-\s*(.+)/i);
    data.teacherQualified = extract(/Teacher Qualified\s*-\s*(.+)/i);
    data.timeZone = extract(/TZ\s*-\s*(.+)/i);

  } else {
    Logger.log("Note format not recognized. No data parsed.");
  }

  // Sanitize null values and empty strings for consistency
  for (const key in data) {
    if (data[key] === null || data[key] === undefined || (typeof data[key] === 'number' && isNaN(data[key])) || data[key] === 'na') {
        data[key] = null;
    }
  }
  return data;
}

function getAuditDetails(dealId) {
    Logger.log(`Fetching audit details for deal ID: ${dealId}`);
    try {
        const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
        const properties = [
            'dealname', 'jetlearner_id', 'amount', 'deal_currency_code', 'age', 'learner_status',
            'module_start_date', 'module_end_date', 'total_classes_committed_through_learner_s_journey', 
            'current_teacher', 'current_course', 'time_zone', 'regular_class_day', 'frequency_of_classes', 
            'payment_type', 'subscription', 'subscription_tenure', 'payment_term', 
            'learner_practice_document_link'
        ];
        const dealUrl = `https://api.hubapi.com/crm/v3/objects/deals/${dealId}?properties=${properties.join(',')}`;
        
        const dealOptions = { 
            headers: { 'Authorization': 'Bearer ' + token },
            muteHttpExceptions: true
        };
        
        Logger.log("Fetching deal from HubSpot...");
        const dealResponse = monitoredFetch(dealUrl, dealOptions);

        if (dealResponse.getResponseCode() !== 200) {
            const errorBody = dealResponse.getContentText();
            Logger.log(`HubSpot API Error fetching deal ${dealId}: ${errorBody}`);
            throw new Error(`Failed to fetch HubSpot deal. Status: ${dealResponse.getResponseCode()}. Please check if the Deal ID is valid.`);
        }

        const dealData = JSON.parse(dealResponse.getContentText());
        const props = dealData.properties;
        Logger.log("Deal data fetched successfully.");

        // Use the NEW intelligent note finding function
        const noteText = fetchLatestSalesNoteForDeal(dealId);
        // Use the NEW multi-format parser
        const noteData = parseSalesNote(noteText);
        Logger.log("Sales note parsed.", noteData);

        const calendarResult = verifySubscriptionWithCalendar(
            props.jetlearner_id, 
            props.module_start_date, 
            props.module_end_date, 
            parseInt(props.total_classes_committed_through_learner_s_journey)
        );

        Logger.log("Building comparison details...");
        const details = [
            getComparisonResult('Amount', parseFloat(props.amount), noteData.totalDealAmount, (hs, note) => hs !== null && note !== null && Math.abs(hs - note) < 0.01),
            getComparisonResult('Currency', props.deal_currency_code, noteData.totalDealCurrency, (hs, note) => hs && note && hs.toUpperCase() === note.toUpperCase()),
            getComparisonResult('Payment Type', props.payment_type, noteData.paymentType, (hs, note) => hs && note && hs.toLowerCase().includes(note.toLowerCase())),
            getComparisonResult('Subscription Tenure (Months)', parseInt(props.subscription_tenure), noteData.subscriptionDuration),
            getComparisonResult('Committed Classes', parseInt(props.total_classes_committed_through_learner_s_journey), noteData.committedClasses),
            getComparisonResult('Current Course', getCourseLabel(props.current_course), noteData.courseEnrolled, (hs, note) => hs && note && (hs.toLowerCase().includes(note.toLowerCase()) || note.toLowerCase().includes(hs.toLowerCase()))),
            getComparisonResult('Class Frequency', props.frequency_of_classes, noteData.classFrequency, (hs, note) => hs && note && hs.toLowerCase().includes(note.toLowerCase().replace(" per week",""))),
            getComparisonResult('Time Zone', props.time_zone, noteData.timeZone, (hs, note) => hs && note && hs.toLowerCase().includes(note.toLowerCase())),
            getComparisonResult('Assigned Teacher', getTeacherLabel(props.current_teacher), noteData.teacherQualified),
            getComparisonResult('Age', props.age, null),
            getComparisonResult('Learner Status', props.learner_status, null)
        ];
        Logger.log("Comparison details built successfully.");

        const returnData = { 
            success: true, 
            details: details, 
            calendar: calendarResult, 
            rawNote: noteText || "No relevant sales or onboarding note found." 
        };

        // Return a stringified JSON to prevent Apps Script from converting it, which can cause issues client-side.
        return JSON.stringify(returnData);

    } catch (e) {
        Logger.log(`FATAL ERROR in getAuditDetails for deal ${dealId}: ${e.message}\nStack: ${e.stack}`);
        return JSON.stringify({ success: false, message: `A critical server error occurred: ${e.message}. Check Apps Script logs.` });
    }
}

function getComparisonResult(propertyName, hsValue, noteValue, comparisonFn = (a, b) => String(a) === String(b)) {
    const formatValue = (val) => (val === null || val === undefined) ? 'Not Found' : val;
    const result = { field: propertyName, hsValue: formatValue(hsValue), noteValue: formatValue(noteValue), status: 'Mismatch' };
    
    if (hsValue === null || hsValue === undefined) {
        result.status = 'Warning'; // HubSpot data is missing
        return result;
    }
    if (noteValue === null || noteValue === undefined) {
        result.status = 'Info'; // Note data is missing, can't compare
        return result;
    }

    if (comparisonFn(hsValue, noteValue)) {
        result.status = 'Match';
    }
    return result;
}

function runOnboardingAudit(params) {
  // CORRECTED: Added a validation block to prevent crashes
  if (!params || params.fromDate === undefined || params.toDate === undefined) {
    const errorMessage = "Audit function was called without the required date range. The 'params' object was not received correctly.";
    Logger.log(`FATAL ERROR in runOnboardingAudit: ${errorMessage}`);
    // Return a proper error object to the client instead of crashing
    return { 
      success: false, 
      message: errorMessage 
    };
  }

  Logger.log(`Running onboarding audit from ${params.fromDate} to ${params.toDate}`);
  try { // MASTER "SAFETY NET" CATCH BLOCK STARTS HERE
    
    const deals = fetchDealsByOnboardingCompletionDate(params.fromDate, params.toDate);
    if (deals.length === 0) {
      return { success: true, data: [], message: 'No deals found with an onboarding completion date in this range.' };
    }

    const auditResults = deals.map(deal => {
      // This inner try-catch ensures that if one deal fails, it doesn't stop the entire audit.
      try {
        const result = {
          dealId: deal.id,
          jlid: deal.properties.jetlearner_id || 'N/A',
          learnerName: deal.properties.dealname,
          onboardingDate: deal.properties.onboarding_completion_date ? new Date(deal.properties.onboarding_completion_date).toLocaleDateString('en-GB') : 'N/A',
          discrepancyCount: 0,
          status: 'Compliant'
        };

        const noteText = fetchLatestSalesNoteForDeal(deal.id);
        if (!noteText) {
          result.status = 'Warning';
          result.discrepancyCount = 1; // Count "no note" as a discrepancy
          return result;
        }
        
        const noteData = parseSalesNote(noteText);
        const props = deal.properties;

        const checks = [
          getComparisonResult('Amount', parseFloat(props.amount), noteData.totalDealAmount, (hs, note) => Math.abs(hs - note) < 1),
          getComparisonResult('Payment Type', props.payment_type, noteData.paymentType, (hs, note) => hs?.toLowerCase() === note?.toLowerCase()),
          getComparisonResult('Subscription Tenure', parseInt(props.subscription_tenure), noteData.subscriptionDuration),
          getComparisonResult('Committed Classes', parseInt(props.total_classes_committed_through_learner_s_journey), noteData.committedClasses),
          getComparisonResult('Current Course', props.current_course, noteData.courseEnrolled, (hs, note) => hs && note && (hs.toLowerCase().includes(note.toLowerCase()) || note.toLowerCase().includes(hs.toLowerCase()))),
        ];
        
        const calendarVerification = verifySubscriptionWithCalendar(props.jetlearner_id, props.module_start_date, props.module_end_date, parseInt(props.total_classes_committed_through_learner_s_journey));
        if(calendarVerification.dateCheck.status === 'Mismatch' || calendarVerification.countCheck.status === 'Mismatch') {
          result.discrepancyCount++;
        }

        result.discrepancyCount += checks.filter(c => c.status === 'Mismatch').length;
        if (checks.some(c => c.status === 'Warning') || calendarVerification.dateCheck.status === 'Warning' || calendarVerification.countCheck.status === 'Warning') {
          result.status = 'Warning';
        }
        if (result.discrepancyCount > 0) {
          result.status = 'Mismatch';
        }

        return result;

      } catch (loopError) {
          Logger.log(`Error processing a single deal (${deal.id || 'Unknown ID'}) inside audit loop: ${loopError.message}`);
          // Return an error object for this specific row so the UI can show it.
          return {
              dealId: deal.id || 'Unknown',
              jlid: deal.properties.jetlearner_id || 'N/A',
              learnerName: deal.properties.dealname || 'Unknown',
              onboardingDate: 'N/A',
              discrepancyCount: 1,
              status: 'Error',
          };
      }
    });

    Logger.log(`Audit completed. Processed ${auditResults.length} deals.`);
    return { success: true, data: auditResults };

  } catch (error) {
    // THIS IS THE CRITICAL PART.
    // It catches any catastrophic error from the functions called above.
    Logger.log(`!!!!!! FATAL ERROR in runOnboardingAudit !!!!!!\nMessage: ${error.message}\nStack: ${error.stack}`);
    
    // It then returns a PROPER error object to the client, preventing the crash.
    return { 
      success: false, 
      message: `A critical server error occurred: "${error.message}". Please check the Apps Script "Executions" log for a "FATAL ERROR" entry to see the full details.` 
    };
  }
}

function getAIAgentAnalysis(hubspotProps, noteData, calendarData, promptForBriefing) {
  // Use the consistent API key name from AIService.js
  const GOOGLE_API_KEY = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!GOOGLE_API_KEY) {
    // FIX: Return a consistent object that the dashboard can use.
    return { summary: "AI Agent could not run: API key not configured." };
  }

  // --- FIX: Corrected the model name ---
  // "gemini-2.5-flash" is not a valid model. It should be "gemini-1.5-flash-latest".
  const model = 'gemini-1.5-flash-latest'; 
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${GOOGLE_API_KEY}`;

  const prompt = promptForBriefing || `
    You are an automated Quality Assurance Agent for JetLearn...
    ... (the rest of the long prompt remains the same) ...
    Now, provide your analysis in the specified JSON format.
  `;

  try {
    const payload = { 
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        "temperature": 0.2,
        "maxOutputTokens": 256
      }
    };
    
    const response = monitoredFetch(endpoint, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();

    if (responseCode === 200) {
      const jsonResponse = JSON.parse(responseBody);
      const textPart = jsonResponse?.candidates?.[0]?.content?.parts?.[0]?.text || '{"summary": "AI response was empty."}';
      
      try {
          return JSON.parse(textPart.replace(/```json/g, '').replace(/```/g, '').trim());
      } catch (e) {
          return { summary: textPart.trim() };
      }

    } else {
        Logger.log(`[AI Agent] API Error (${responseCode}): ${responseBody}`);
        return { summary: `AI Agent connection error: AI API Error (${responseCode})` };
    }
    
  } catch (error) {
    Logger.log('[AI Agent] Error calling or parsing AI API: ' + error.message);
    return { summary: `AI Agent connection error: ${error.message}` };
  }
}

function generateSmartInvoicePlan(jlid) {
  try {
    // 1. Fetch All Necessary Data from HubSpot
    const hubspotResult = fetchHubspotByJlid(jlid);
    if (!hubspotResult.success) {
      throw new Error("Could not fetch HubSpot data for this JLID. Please check if the JLID is correct and exists in HubSpot.");
    }
    const dealId = hubspotResult.data.dealId;
    const noteText = fetchLatestSalesNoteForDeal(dealId);
    
    // 2. Construct the AI Prompt (The "Training")
    const prompt = `
      You are an expert financial assistant for JetLearn, tasked with creating a precise JSON object for invoicing based on raw data.

      **Your Core Directives:**
      1.  **Source of Truth:** The human-written 'Sales Note Text' is the absolute source of truth. If it mentions specific payment amounts, schedules, or discounts, those values MUST be used, overriding any conflicting 'HubSpot Properties'.
      2.  **Calculate Implied Discount:** The standard price is 149 per month. Calculate the 'Total Standard Price' as (subscription_tenure * 149). The 'discount' is always (Total Standard Price - HubSpot Deal Amount). For an Annual plan (12 months), the standard price is 1788. If the deal amount is 600, you MUST calculate the discount as 1188.
      3.  **Handle Uneven Installments:** If the sales note describes an uneven payment plan (e.g., '250 paid, 350 due next month'), you MUST create an 'installments' array that exactly matches this schedule. Mark payments already made as 'isPaid: true'.
      4.  **Strict JSON Output:** Your entire response MUST be ONLY the JSON object. Do not include any explanatory text, comments, or markdown like \`\`\`json.

      **Analyze the following data:**
      
      **HubSpot Properties (System Data):**
      ${JSON.stringify(hubspotResult.data, null, 2)}

      **Sales Note Text (Human Input):**
      ---
      ${noteText || "No sales note was found for this deal."}
      ---

      **Generate the JSON object using this exact format:**
      {
        "learnerName": "string",
        "parentName": "string",
        "parentEmail": "string",
        "parentContact": "string",
        "planName": "string",
        "currency": "string (e.g., EUR, GBP, USD)",
        "sessionsPerWeek": "string (e.g., 1 Session/week)",
        "discount": "float",
        "subscriptionTenure": "integer (months)",
        "startDate": "YYYY-MM-DD",
        "endDate": "YYYY-MM-DD",
        "paymentType": "'Upfront' or 'Installment'",
        "totalAmount": "float",
        "finalPayable": "float",
        "installments": [
          { "installmentNumber": 1, "amount": "float", "dueDate": "YYYY-MM-DD", "isPaid": "boolean" }
        ],
        "aiReasoning": "A brief explanation of how you derived the plan, especially for complex cases like uneven payments or implied discounts."
      }
    `;

    // 3. Call the Gemini API
    const GOOGLE_API_KEY = PropertiesService.getScriptProperties().getProperty('GOOGLE_GENERATIVE_AI_KEY');
    if (!GOOGLE_API_KEY) {
        throw new Error("AI Agent is offline: API key is not configured on the server.");
    }
    
    const model = 'gemini-2.5-flash'; 
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${GOOGLE_API_KEY}`;

    
    const payload = { contents: [{ parts: [{ text: prompt }] }] };
    const response = callGenerativeAIWithRetry(endpoint, payload); // Use the new retry wrapper

    const responseBody = response.getContentText();
    if (response.getResponseCode() !== 200) {
        Logger.log(`AI API Error Response: ${responseBody}`);
        throw new Error(`The AI Agent returned an error. Please check the logs for details.`);
    }
    
    const jsonResponse = JSON.parse(responseBody);
    const textPart = jsonResponse?.candidates?.[0]?.content?.parts?.[0]?.text;

    if (!textPart) {
      throw new Error("The AI returned an empty response. It might be unable to process this specific deal's data.");
    }

    // Clean the response to ensure it's valid JSON
    const cleanedText = textPart.replace(/```json/g, '').replace(/```/g, '').trim();
    const aiPlan = JSON.parse(cleanedText);
    
    // 4. Final Validation and Return
    if (!aiPlan.planName || !aiPlan.hasOwnProperty('finalPayable')) {
        throw new Error("The AI returned an incomplete or invalid plan. Please try again or enter the details manually.");
    }
    
    return { success: true, data: aiPlan };

  } catch (error) {
    Logger.log(`[FATAL] Error in generateSmartInvoicePlan for JLID ${jlid}: ${error.message}\nStack: ${error.stack}`);
    return { success: false, message: error.message };
  }
}

function runDailyAIAudit(manualTrigger = false) {
  Logger.log('Starting Daily AI Onboarding Audit...');
  
  const today = new Date();
  const yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  const toDate = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const fromDate = toDate;
  
  try {
    const deals = fetchDealsByOnboardingCompletionDate(fromDate, toDate);
    if (deals.length === 0) {
      const message = `No onboardings found for ${fromDate}. No audit report generated.`;
      Logger.log(message);
      if (manualTrigger) return { success: true, message: message };
      return;
    }

    let mismatches = [];

    deals.forEach(deal => {
      try {
        const props = deal.properties;
        const noteText = fetchLatestSalesNoteForDeal(deal.id);
        const noteData = parseSalesNote(noteText);
        const calendarResult = verifySubscriptionWithCalendar(
          props.jetlearner_id, 
          props.module_start_date, 
          props.module_end_date, 
          parseInt(props.total_classes_committed_through_learner_s_journey)
        );

        const aiAnalysis = getAIAgentAnalysis(props, noteData, calendarResult, noteText);

        if (aiAnalysis.isMismatch) {
          mismatches.push({
            learnerName: props.dealname,
            jlid: props.jetlearner_id,
            dealId: deal.id,
            summary: aiAnalysis.summary
          });
        }
      } catch(e) {
        Logger.log(`Error processing deal ${deal.id} in daily audit: ${e.message}`);
        mismatches.push({
          learnerName: deal.properties.dealname || 'Unknown',
          jlid: deal.properties.jetlearner_id || 'N/A',
          dealId: deal.id,
          summary: `Audit failed due to a system error: ${e.message}`
        });
      }
    });

    if (mismatches.length > 0) {
      Logger.log(`Found ${mismatches.length} mismatches. Sending report.`);
      
      let htmlBody = `
        <h2>Daily Onboarding Audit Report - ${fromDate}</h2>
        <p>The automated AI agent found the following ${mismatches.length} potential discrepancies in yesterday's onboardings. Please review and take action.</p>
      `;

      mismatches.forEach(m => {
        const dealUrl = `https://app.hubspot.com/contacts/19972323/deal/${m.dealId}`;
        htmlBody += `
          <div style="border: 1px solid #ccc; border-left: 4px solid #f44336; padding: 10px; margin-bottom: 15px;">
            <h3><a href="${dealUrl}">${m.learnerName} (${m.jlid || 'No JLID'})</a></h3>
            <p><strong>AI Agent Findings:</strong></p>
            <ul>${m.summary.replace(/-/g, '<li>')}</ul>
          </div>
        `;
      });
      
      sendAppMail({
        to: CONFIG.EMAIL.AUDIT_REPORT_RECIPIENTS,
        subject: `[ACTION REQUIRED] Daily Onboarding Audit Found ${mismatches.length} Mismatches`,
        htmlBody: htmlBody,
        name: `${CONFIG.EMAIL.FROM_NAME} (AI Agent)`,
        from: CONFIG.EMAIL.FROM
      });
      if (manualTrigger) return { success: true, message: `Audit complete. Found ${mismatches.length} mismatches. Report sent to ${CONFIG.EMAIL.AUDIT_REPORT_RECIPIENTS}.`};
    } else {
      const message = `Audit complete for ${fromDate}. All ${deals.length} onboardings are compliant.`;
      Logger.log(message);
      if (manualTrigger) return { success: true, message: message };
    }

  } catch (error) {
    Logger.log(`FATAL ERROR in Daily AI Audit: ${error.message}`);
    sendAppMail({
        to: CONFIG.EMAIL.AUDIT_REPORT_RECIPIENTS,
        subject: `[ERROR] Daily Onboarding AI Audit Failed to Run`,
        body: `The automated daily audit encountered a critical error and could not complete. Please check the script logs.\n\nError: ${error.message}`,
        name: `${CONFIG.EMAIL.FROM_NAME} (System Alert)`,
        from: CONFIG.EMAIL.FROM
      });
    if (manualTrigger) return { success: false, message: `Audit failed to run: ${error.message}` };
  }
}

function createDailyAuditTrigger() {
  // Delete existing triggers to prevent duplicates
  const existingTriggers = ScriptApp.getProjectTriggers();
  for (const trigger of existingTriggers) {
    if (trigger.getHandlerFunction() === 'runDailyAIAudit') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('Deleted existing daily audit trigger.');
    }
  }

  // Create a new trigger to run every day between 8 AM and 9 AM
  ScriptApp.newTrigger('runDailyAIAudit')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
  
  const message = 'Successfully created trigger for the Daily AI Audit. It will run every morning.';
  Logger.log(message);
  return { success: true, message: message };
}

function verifySubscriptionWithCalendar(jlid, expectedStartDate, expectedEndDate, expectedClassCount) {
    Logger.log(`Starting calendar verification for JLID: ${jlid}`);
    const calendarId = CONFIG.CLASS_SCHEDULE_CALENDAR_ID;
    const results = {
        dateCheck: { status: 'Skipped', message: 'Calendar ID not configured.' },
        countCheck: { status: 'Skipped', message: 'Calendar ID not configured.' }
    };

    if (!calendarId || calendarId === 'YOUR_GOOGLE_CALENDAR_ID_HERE') {
        Logger.log('Calendar verification skipped: CALENDAR_ID is not configured.');
        return results;
    }

    // This requires the Calendar API to be enabled in your Apps Script project.
    // Go to "Services" > "+" and add the "Google Calendar API".
    try {
        if (!jlid) {
            Logger.log('Calendar verification warning: JLID is missing.');
            results.dateCheck = { status: 'Warning', message: 'JLID is missing, cannot search calendar.' };
            results.countCheck = { status: 'Warning', message: 'JLID is missing, cannot search calendar.' };
            return results;
        }
        
        // Define a reasonable search window to avoid timeouts.
        const searchStartDate = expectedStartDate ? new Date(expectedStartDate) : new Date();
        searchStartDate.setDate(searchStartDate.getDate() - 7); // Start search 7 days prior to be safe
        const searchEndDate = new Date(searchStartDate.getFullYear() + 4, searchStartDate.getMonth(), searchStartDate.getDate()); // Search 4 years into the future

        Logger.log(`Searching calendar '${calendarId}' for events with "${jlid}" between ${searchStartDate} and ${searchEndDate}`);
        
        // Isolate the Calendar API call
        let events;
        try {
            events = Calendar.Events.list(calendarId, {
                q: jlid,
                timeMin: searchStartDate.toISOString(),
                timeMax: searchEndDate.toISOString(),
                singleEvents: true,
                orderBy: 'startTime'
            }).items;
            events = (events || []).filter(function(e) { return !_isReservedCalendarEvent(e.summary, e.description); }); // reserved slots are not classes
             Logger.log(`Calendar API call successful. Found ${events.length} potential events.`);
        } catch(apiError) {
            Logger.log(`CRITICAL CALENDAR API ERROR: ${apiError.message}. This might be a permissions issue. Ensure Calendar API is enabled.`);
            throw new Error(`Google Calendar API failed: ${apiError.message}. Please ensure the API service is enabled and permissions are correct.`);
        }


        if (!events || events.length === 0) {
            Logger.log('No classes found in calendar for this JLID.');
            results.dateCheck = { status: 'Warning', message: 'No classes found in the calendar for this JLID.' };
            results.countCheck = { status: 'Warning', message: `Expected ${expectedClassCount || 'N/A'} classes, but found 0 in calendar.` };
            return results;
        }

        // 1. Verify Class Count
        Logger.log(`Verifying class count. HubSpot: ${expectedClassCount}, Calendar: ${events.length}`);
        if (expectedClassCount !== null && !isNaN(expectedClassCount)) {
            if (events.length !== expectedClassCount) {
                results.countCheck = { status: 'Mismatch', message: `HubSpot expects ${expectedClassCount} classes, but calendar has ${events.length}.` };
            } else {
                results.countCheck = { status: 'Match', message: `Count matches: ${events.length} classes.` };
            }
        } else {
            results.countCheck = { status: 'Info', message: 'Committed classes not specified in HubSpot for comparison.' };
        }

        // 2. Verify Dates
        const firstEvent = events[0];
        const lastEvent = events[events.length - 1];

        const firstClassDate = new Date(firstEvent.start.dateTime || firstEvent.start.date);
        const lastClassDate = new Date(lastEvent.end.dateTime || lastEvent.end.date);
        const hsStartDate = expectedStartDate ? new Date(expectedStartDate) : null;
        const hsEndDate = expectedEndDate ? new Date(expectedEndDate) : null;
        
        Logger.log(`Verifying dates. HubSpot Start: ${hsStartDate}, Calendar First Class: ${firstClassDate}`);
        Logger.log(`HubSpot End: ${hsEndDate}, Calendar Last Class: ${lastClassDate}`);

        let dateMismatches = [];
        if (hsStartDate) {
            hsStartDate.setHours(0,0,0,0);
            firstClassDate.setHours(0,0,0,0);
            if (hsStartDate.getTime() !== firstClassDate.getTime()) {
                dateMismatches.push(`Start Date Mismatch (HS: ${formatDate(hsStartDate)}, Calendar: ${formatDate(firstClassDate)})`);
            }
        } else {
            dateMismatches.push("HubSpot Start Date is missing.");
        }

        if (hsEndDate) {
            hsEndDate.setHours(0,0,0,0);
            lastClassDate.setHours(0,0,0,0);
            if (hsEndDate.getTime() !== lastClassDate.getTime()) {
                dateMismatches.push(`End Date Mismatch (HS: ${formatDate(hsEndDate)}, Calendar: ${formatDate(lastClassDate)})`);
            }
        } else {
            dateMismatches.push("HubSpot End Date is missing.");
        }

        if (dateMismatches.length > 0) {
            results.dateCheck = { status: 'Mismatch', message: dateMismatches.join('; ') };
        } else {
            results.dateCheck = { status: 'Match', message: `Dates align (Start: ${formatDate(hsStartDate)}, End: ${formatDate(hsEndDate)}).` };
        }
        
        Logger.log("Calendar verification finished successfully.");
        return results;

    } catch (e) {
        Logger.log(`FATAL ERROR during calendar verification for JLID ${jlid}: ${e.message} \nStack: ${e.stack}`);
        const errorMsg = `Calendar verification failed: ${e.message}`;
        return {
            dateCheck: { status: 'Error', message: errorMsg },
            countCheck: { status: 'Error', message: errorMsg }
        };
    }
}

// Execution-level phone cache — same deal queried multiple times in one run
var _phoneByDealIdCache = {};
// Full contact-properties record per dealId, populated the same call as the
// phone lookup below (same associations + contacts/batch/read round trip) —
// lets other code (e.g. getAddressFormContext) reuse the already-resolved
// contact instead of re-doing its own associations+contact lookup.
var _contactRecordByDealIdCache = {};
function _getCachedContactRecordForDeal(dealId) {
  return _contactRecordByDealIdCache[dealId] || null;
}

function getBestPhoneNumberForDeal(dealId) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!dealId || !token) return null;

  // Cache hit — skip 2 API calls (associations + contacts/batch/read)
  if (_phoneByDealIdCache[dealId] !== undefined) {
    Logger.log('getBestPhoneNumberForDeal: cache hit for dealId=' + dealId);
    return _phoneByDealIdCache[dealId];
  }

  try {
    // 1. Get IDs of Contacts associated with this Deal
    const assocUrl = `https://api.hubapi.com/crm/v4/objects/deals/${dealId}/associations/contacts`;
    const assocOptions = {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    };
    
    const assocRes = monitoredFetch(assocUrl, assocOptions);
    if (assocRes.getResponseCode() !== 200) return null;
    const assocData = JSON.parse(assocRes.getContentText());

    if (!assocData.results || assocData.results.length === 0) {
      // No contacts found, fallback to deal property
      return null;
    }

    // Get all Contact IDs
    const contactIds = assocData.results.map(r => ({ id: r.toObjectId }));

    // 2. Fetch Phone Properties for these Contacts
    const contactsUrl = `https://api.hubapi.com/crm/v3/objects/contacts/batch/read`;
    const contactsPayload = {
      properties: ["mobilephone", "phone", "hs_whatsapp_phone_number", "email", "address", "city", "state", "zip", "country"],
      inputs: contactIds
    };

    const contactsRes = monitoredFetch(contactsUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(contactsPayload),
      muteHttpExceptions: true
    });

    if (contactsRes.getResponseCode() !== 200) return null;
    const contactsData = JSON.parse(contactsRes.getContentText());

    // Cache the primary contact's full properties (address fields ride along
    // free in the same request) so callers needing address/email don't have
    // to repeat the associations+contact-read round trip themselves.
    if (contactsData.results && contactsData.results.length > 0) {
      _contactRecordByDealIdCache[dealId] = contactsData.results[0].properties || {};
    }

    // 3. Logic to find the BEST number
    let bestNumber = null;

    if (contactsData.results && contactsData.results.length > 0) {
        // Loop through all parents/contacts attached to this deal
        for (const contact of contactsData.results) {
            const props = contact.properties;
            
            // Priority 1: Specific WhatsApp Field
            if (props.hs_whatsapp_phone_number) {
                return props.hs_whatsapp_phone_number;
            }
            
            // Priority 2: Mobile Phone
            if (props.mobilephone && !bestNumber) {
                bestNumber = props.mobilephone;
            }
            
            // Priority 3: Standard Phone (Fallback)
            if (props.phone && !bestNumber) {
                bestNumber = props.phone;
            }
        }
    }
    
    _phoneByDealIdCache[dealId] = bestNumber; // Cache result
    return bestNumber;

  } catch (e) {
    Logger.log(`[HubSpot Phone Fetch Error]: ${e.message}`);
    return null; // Fallback to the original deal property if this fails
  }
}

function getPhoneNumbersForDeal(dealId) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!dealId || !token) return { best: null, all: [] };

  try {
    // 1. Get IDs of Contacts
    const assocUrl = `https://api.hubapi.com/crm/v4/objects/deals/${dealId}/associations/contacts`;
    const assocOptions = { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true };
    const assocRes = monitoredFetch(assocUrl, assocOptions);
    if (assocRes.getResponseCode() !== 200) return { best: null, all: [] };
    const assocData = JSON.parse(assocRes.getContentText());

    if (!assocData.results || assocData.results.length === 0) return { best: null, all: [] };

    const contactIds = assocData.results.map(r => ({ id: r.toObjectId }));

    // 2. Fetch Phone Properties
    const contactsUrl = `https://api.hubapi.com/crm/v3/objects/contacts/batch/read`;
    const contactsPayload = {
      properties: ["mobilephone", "phone", "hs_whatsapp_phone_number"],
      inputs: contactIds
    };

    const contactsRes = monitoredFetch(contactsUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(contactsPayload),
      muteHttpExceptions: true
    });

    if (contactsRes.getResponseCode() !== 200) return { best: null, all: [] };
    const contactsData = JSON.parse(contactsRes.getContentText());
    
    // 3. Collect ALL numbers and pick the BEST one
    let bestNumber = null;
    let allNumbers = new Set();

    if (contactsData.results) {
        for (const contact of contactsData.results) {
            const p = contact.properties;
            
            if (p.hs_whatsapp_phone_number) {
                bestNumber = p.hs_whatsapp_phone_number;
                allNumbers.add(p.hs_whatsapp_phone_number + " (WhatsApp)");
            }
            if (p.mobilephone) {
                if (!bestNumber) bestNumber = p.mobilephone;
                allNumbers.add(p.mobilephone + " (Mobile)");
            }
            if (p.phone) {
                if (!bestNumber) bestNumber = p.phone;
                allNumbers.add(p.phone + " (Phone)");
            }
        }
    }
    
    return { best: bestNumber, all: Array.from(allNumbers) };

  } catch (e) {
    Logger.log(`[HubSpot Phone Fetch Error]: ${e.message}`);
    return { best: null, all: [] }; 
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// getEmailsForDeal(dealId)
// Returns all email addresses found on contacts associated with this deal.
// Used to let CLS pick additional email recipients (WhatsApp outage fallback).
// ─────────────────────────────────────────────────────────────────────────────
function getEmailsForDeal(dealId) {
  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!dealId || !token) return { best: null, all: [] };

  try {
    const assocUrl = `https://api.hubapi.com/crm/v4/objects/deals/${dealId}/associations/contacts`;
    const assocOptions = { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true };
    const assocRes = monitoredFetch(assocUrl, assocOptions);
    if (assocRes.getResponseCode() !== 200) return { best: null, all: [] };
    const assocData = JSON.parse(assocRes.getContentText());

    if (!assocData.results || assocData.results.length === 0) return { best: null, all: [] };

    const contactIds = assocData.results.map(r => ({ id: r.toObjectId }));

    const contactsUrl = `https://api.hubapi.com/crm/v3/objects/contacts/batch/read`;
    const contactsPayload = {
      properties: ["email", "hs_additional_emails"],
      inputs: contactIds
    };

    const contactsRes = monitoredFetch(contactsUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(contactsPayload),
      muteHttpExceptions: true
    });

    if (contactsRes.getResponseCode() !== 200) return { best: null, all: [] };
    const contactsData = JSON.parse(contactsRes.getContentText());

    let bestEmail = null;
    let allEmails = new Set();

    if (contactsData.results) {
      for (const contact of contactsData.results) {
        const p = contact.properties;
        if (p.email) {
          if (!bestEmail) bestEmail = p.email;
          allEmails.add(p.email.trim());
        }
        if (p.hs_additional_emails) {
          String(p.hs_additional_emails).split(/[;,]/).forEach(e => {
            const trimmed = e.trim();
            if (trimmed) allEmails.add(trimmed);
          });
        }
      }
    }

    return { best: bestEmail, all: Array.from(allEmails) };

  } catch (e) {
    Logger.log(`[HubSpot Email Fetch Error]: ${e.message}`);
    return { best: null, all: [] };
  }
}

function fetchHubspotHistory(dealId) {
  if (!dealId) return [];

  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const headers = { 'Authorization': 'Bearer ' + token };
  const historyEvents = [];

  try {
    // 1. Fetch Associated TICKETS
    const ticketUrl = `https://api.hubapi.com/crm/v4/objects/deals/${dealId}/associations/tickets`;
    const ticketRes = monitoredFetch(ticketUrl, { headers: headers, muteHttpExceptions: true });
    if (ticketRes.getResponseCode() !== 200) return [];
    const ticketAssoc = JSON.parse(ticketRes.getContentText()).results || [];

    if (ticketAssoc.length > 0) {
      const batchBody = {
        properties: ["subject", "content", "createdate", "hs_pipeline_stage"],
        inputs: ticketAssoc.map(t => ({ id: t.toObjectId }))
      };
      const detailsRes = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/batch/read', {
        method: 'post',
        headers: { ...headers, 'Content-Type': 'application/json' },
        payload: JSON.stringify(batchBody),
        muteHttpExceptions: true
      });

      if (detailsRes.getResponseCode() !== 200) return [];
      const tickets = JSON.parse(detailsRes.getContentText()).results || [];
      
      // --- FILTERING LOGIC ---
      // We only want to show tickets that impact the Teacher/Course
      const relevantKeywords = ["Migration", "Pause", "Escalation", "Teacher Change", "Slot Change", "Onboarding"];
      const ignoreKeywords = ["PRM", "Renewal", "Kit", "Device", "Laptop", "Feedback"];

      tickets.forEach(t => {
        const subject = t.properties.subject || "";
        
        // A. Exclude Noise (PRMs, Renewals)
        if (ignoreKeywords.some(kw => subject.includes(kw))) return;

        // B. (Optional) Only Include Specific Topics
        // If you want to be very strict, uncomment the next line:
        // if (!relevantKeywords.some(kw => subject.includes(kw))) return;

        historyEvents.push({
          timestamp: t.properties.createdate,
          type: 'hubspot-ticket',
          description: `[HubSpot Ticket] ${subject}`,
          source: 'HubSpot'
        });
      });
    }

    // 2. Fetch Associated NOTES
    // --- REMOVED ENTIRELY TO REDUCE NOISE ---
    // Notes are usually sales calls ("Called mom, no answer") which we don't need here.

    return historyEvents;

  } catch (e) {
    Logger.log("Error fetching HubSpot History: " + e.message);
    return []; 
  }
}


/**
 * getComprehensiveLearnerHistory(jlid)
 * Powers the Learner Migration Timeline page.
 * Returns: learnerProfile, migrationTimeline, auditLogTimeline, journeyAnalysis, aiSummary.
 */
function getComprehensiveLearnerHistory(jlid) {
  try {
    if (!jlid) return { success: false, message: 'JLID is required.' };
    Logger.log('[getLearnerTimeline] JLID: ' + jlid);

    var PORTAL_ID          = '7729491';
    var MIGRATION_PIPELINE = '66161281';
    var token              = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var headers            = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

    var STAGE_LABELS = {
      '128913747': 'Migration Triggered',
      '128913748': 'WIP',
      '128913750': 'WIP - TP Approval Pending',
      '128913752': 'WIP - CLS Approval Pending',
      '1030980247': 'WIP - Rejected by CLS',
      '133755411': 'WIP - Approved by CLS',
      '1065336836': 'Execution Pending',
      '128913749': 'WIP - PR Approval Pending',
      '128913753': 'Migration Completed'
    };
    var EXCLUDED_STAGES  = ['133821818', '153457301'];
    var INBOUND_REASONS  = ['Slot change - Learner request', 'Slot change -Learner request', 'Teacher Affinity', 'Pause Request', 'Special Learning Needs', 'Course Change'];
    var IGNORE_KEYWORDS  = ['PRM', 'Renewal', 'Feedback', 'Review', 'Kit', 'Laptop', 'Device', 'Tab'];

    // ── 1. Learner profile from HubSpot deal ─────────────────────────────
    var learnerProfile = { learnerName: jlid, jlid: jlid };
    var dealId = null;
    try {
      var dealResult = fetchHubspotByJlid(jlid);
      if (dealResult && dealResult.success && dealResult.data) {
        var d = dealResult.data;
        dealId = d.dealId || null;
        learnerProfile = {
          learnerName:             d.learnerName           || jlid,
          jlid:                    d.jlid                  || jlid,
          age:                     d.age                   || 'N/A',
          course:                  d.course                || 'N/A',
          currentTeacher:          d.currentTeacher        || 'N/A',
          currentSubscriptionType: d.paymentType           || 'N/A',
          startingDate:            d.startingDate          || null,
          subscriptionStartDate:   d.subscriptionStartDate || null,
          dealAmount:              d.dealAmount            || 0,
          currency:                d.currency              || 'EUR',
          tenure:                  d.subscriptionTenureMonths || 0,
          jetGuide:                d.jetGuideName          || 'N/A',
          hubspotLink:             dealId ? 'https://app.hubspot.com/contacts/' + PORTAL_ID + '/deal/' + dealId : null
        };
      }
    } catch(de) { Logger.log('[getLearnerTimeline] Deal fetch error: ' + de.message); }

    // ── 2. Migration tickets for this JLID ───────────────────────────────
    var migrationTimeline = [];
    var inboundCount = 0, outboundCount = 0;
    try {
      var ticketBody = {
        filterGroups: [{ filters: [
          { propertyName: 'learner_uid',  operator: 'EQ', value: jlid },
          { propertyName: 'hs_pipeline', operator: 'EQ', value: MIGRATION_PIPELINE }
        ]}],
        properties: [
          'subject', 'createdate', 'reason_of_migration__t_',
          'new_teacher', 'current_teacher__t_', 'hs_pipeline_stage',
          'migration_completed_date', 'hs_ticket_id', 'migration_intervened_by'
        ],
        sorts: [{ propertyName: 'createdate', direction: 'ASCENDING' }],
        limit: 100
      };
      var ticketRes  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
        method: 'post', headers: headers, payload: JSON.stringify(ticketBody), muteHttpExceptions: true
      });
      var ticketData = JSON.parse(ticketRes.getContentText());
      var rawTickets = (ticketData && ticketData.results) ? ticketData.results : [];

      rawTickets.forEach(function(t) {
        var props   = t.properties || {};
        var subject = String(props.subject                    || '').trim();
        var reason  = String(props.reason_of_migration__t_   || '').trim();
        var stage   = String(props.hs_pipeline_stage         || '').trim();

        if (EXCLUDED_STAGES.indexOf(stage) !== -1) return;
        if (IGNORE_KEYWORDS.some(function(kw){ return subject.indexOf(kw) !== -1; })) return;
        if (!reason && subject.indexOf('Migration') === -1) return;

        var isInbound     = INBOUND_REASONS.indexOf(reason) !== -1;
        var stageLabel    = STAGE_LABELS[stage] || (stage ? 'Stage ' + stage : 'Unknown');
        var isCompleted   = stageLabel === 'Migration Completed';
        var triggeredDate = t.createdAt ? new Date(t.createdAt) : (props.createdate ? new Date(props.createdate) : null);
        var completedDate = props.migration_completed_date ? new Date(props.migration_completed_date) : null;
        var daysToResolve = (triggeredDate && completedDate && isCompleted)
          ? Math.round((completedDate - triggeredDate) / 86400000) : null;

        if (isInbound) inboundCount++; else outboundCount++;

        migrationTimeline.push({
          id:            t.id,
          ticketId:      props.hs_ticket_id || t.id,
          hubspotLink:   'https://app.hubspot.com/contacts/' + PORTAL_ID + '/ticket/' + t.id,
          date:          triggeredDate ? triggeredDate.toISOString() : null,
          completedDate: completedDate ? completedDate.toISOString() : null,
          daysToResolve: daysToResolve,
          subject:       subject || 'Migration',
          reason:        reason  || 'Unspecified',
          fromTeacher:   getTeacherLabel(props.current_teacher__t_) || 'Unknown',
          toTeacher:     getTeacherLabel(props.new_teacher)         || 'Not assigned',
          stage:         stageLabel,
          isCompleted:   isCompleted,
          type:          isInbound ? 'inbound' : 'outbound',
          intervenedBy:  props.migration_intervened_by || ''
        });
      });
    } catch(te) { Logger.log('[getLearnerTimeline] Ticket fetch error: ' + te.message); }

    // ── 3. Audit log rows for this JLID ──────────────────────────────────
    var auditLogTimeline = [];
    try {
      var auditResult = getAuditLog({ limit: 500 });
      var auditRows   = (auditResult && auditResult.data) ? auditResult.data : [];
      auditRows.forEach(function(row) {
        if (String(row[2] || '').trim() !== jlid) return;
        var action = String(row[1] || '').trim();
        if (!action) return;
        auditLogTimeline.push({
          timestamp:   row[0]  || null,
          action:      action,
          fromTeacher: String(row[4] || '').trim(),
          toTeacher:   String(row[5] || '').trim(),
          course:      String(row[6] || '').trim(),
          status:      String(row[7] || '').trim(),
          notes:       String(row[8] || '').trim()
        });
      });
      auditLogTimeline.sort(function(a, b){ return new Date(a.timestamp||0) - new Date(b.timestamp||0); });
    } catch(ae) { Logger.log('[getLearnerTimeline] Audit log error: ' + ae.message); }

    // ── 4. Journey analysis ───────────────────────────────────────────────
    var total = migrationTimeline.length;
    var riskLevel, riskMessage;
    if      (outboundCount >= 3) { riskLevel = 'Critical'; riskMessage = 'Learner has been moved 3+ times by JetLearn. High churn risk — CLS review recommended immediately.'; }
    else if (outboundCount === 2) { riskLevel = 'High';     riskMessage = 'Two JetLearn-initiated moves on record. Monitor closely and ensure the current teacher is a strong fit.'; }
    else if (outboundCount === 1) { riskLevel = 'Medium';   riskMessage = 'One JetLearn-initiated move on record. Journey is mostly stable.'; }
    else if (inboundCount >= 2)   { riskLevel = 'Watch';    riskMessage = 'Parent has requested schedule or teacher changes more than once. Check if the current slot is working well.'; }
    else                          { riskLevel = 'Stable';   riskMessage = 'No major disruptions detected. Learner journey looks healthy.'; }

    // ── 5. Plain-English summary ──────────────────────────────────────────
    var aiSummary = learnerProfile.learnerName + ' has no migration history on record.';
    if (total > 0) {
      var first = migrationTimeline[0];
      var last  = migrationTimeline[total - 1];
      var fd    = first.date ? new Date(first.date).toLocaleDateString('en-GB', {day:'2-digit',month:'short',year:'numeric'}) : 'unknown';
      var ld    = last.date  ? new Date(last.date).toLocaleDateString('en-GB',  {day:'2-digit',month:'short',year:'numeric'}) : 'unknown';
      aiSummary = learnerProfile.learnerName
        + ' has had ' + total + ' migration event' + (total > 1 ? 's' : '')
        + ' (' + inboundCount + ' parent-requested, ' + outboundCount + ' JetLearn-initiated)'
        + ', first recorded on ' + fd + ' and most recently on ' + ld + '.'
        + ' Current teacher: ' + learnerProfile.currentTeacher + '.'
        + ' Overall journey stability: ' + riskLevel + '.';
    }

    return {
      success:           true,
      learnerProfile:    learnerProfile,
      migrationTimeline: migrationTimeline,
      auditLogTimeline:  auditLogTimeline,
      journeyAnalysis:   {
        totalMigrations: total,
        inbound:         inboundCount,
        outbound:        outboundCount,
        riskLevel:       riskLevel,
        riskMessage:     riskMessage,
        ticketDetails:   migrationTimeline
      },
      aiSummary: aiSummary
    };

  } catch(e) {
    Logger.log('[getLearnerTimeline] FATAL: ' + e.message + '\n' + e.stack);
    return { success: false, message: e.message };
  }
}

/**
 * Fetches ALL migration tickets to analyze churn risk (Inbound vs Outbound).
 */
/**
 * UPDATED: Fetches Migration tickets.
 * Filters: Pipeline, Keywords (Kits/PRM), and Cancelled Stages.
 */
function getMigrationHistoryStats(jlid) {
  // CacheService cache — tickets/search with limit:100 returns large JSON.
  // Cache for 5 min to avoid re-fetching on every fetchHubspotByJlid call for the same JLID.
  var _cacheKey = 'MIG_STATS_' + jlid;
  try {
    var _cached = CacheService.getScriptCache().get(_cacheKey);
    if (_cached) {
      Logger.log('getMigrationHistoryStats: cache hit for ' + jlid);
      return JSON.parse(_cached);
    }
  } catch(ce) {}

  const token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';
  
  const MIGRATION_PIPELINE_ID = '66161281'; 

  // --- CONFIGURATION: Exclude specific Ticket Stages ---
  // You can find these IDs in your HubSpot URL when viewing the pipeline settings
  // or by inspecting a ticket in that column.
  const EXCLUDED_STAGE_IDS = [
      "133821818", // Example: ID for "Cancelled"
      "153457301"  // Example: ID for "Rejected"
  ];

  const requestBody = {
    filterGroups: [{
      filters: [
        { propertyName: "learner_uid", operator: "EQ", value: jlid },
        { propertyName: "hs_pipeline", operator: "EQ", value: MIGRATION_PIPELINE_ID }
      ]
    }],
    limit: 100, 
    sorts: [{ propertyName: "createdate", direction: "DESCENDING" }],
    properties: [ 
      "subject", 
      "createdate", 
      "reason_of_migration__t_", 
      "new_teacher", 
      "current_teacher__t_",
      "hs_pipeline_stage" // Fetch the status/stage
    ]
  };

  try {
    const response = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    });
    
    const data = JSON.parse(response.getContentText());
    if (!data.results) return { total: 0, inbound: 0, outbound: 0, events: [] };

    const events = [];
    let inboundCount = 0;
    let outboundCount = 0;

    const inboundReasons = [
      "Slot change - Learner request", "Slot change -Learner request", 
      "Teacher Affinity", "Pause Request", "Special Learning Needs"
    ];
    
    // Keywords to ignore (Logistics, Reviews, etc.)
    const ignoreKeywords = ["PRM", "Renewal", "Feedback", "Review", "Kit", "Laptop", "Device", "Tab"]; 

    data.results.forEach(t => {
      const subject = t.properties.subject || "";
      const reason = t.properties.reason_of_migration__t_ || "";
      const stage = t.properties.hs_pipeline_stage;

      // 1. FILTER: Exclude specific Stages (Cancelled/Rejected)
      if (EXCLUDED_STAGE_IDS.includes(stage)) {
          return; 
      }

      // 2. FILTER: Skip non-migration subjects (Logistics/PRMs)
      if (ignoreKeywords.some(kw => subject.includes(kw))) {
          return; 
      }

      // 3. FILTER: Must have a Migration Reason OR explicitly say "Migration"
      // This filters out empty "placeholder" tickets
      if (!reason && !subject.includes("Migration")) {
          return; 
      }

      const is_inbound = inboundReasons.includes(reason);
      if (is_inbound) inboundCount++; else outboundCount++;

      events.push({
        id: t.id,
        date: t.properties.createdate,
        reason: reason || "Unspecified Migration",
        type: is_inbound ? 'Inbound (Parent)' : 'Outbound (JetLearn)',
        from: t.properties.current_teacher__t_,
        to: t.properties.new_teacher
      });
    });

    var _statsResult = { total: events.length, inbound: inboundCount, outbound: outboundCount, events: events };
    // Store in CacheService — 300s (5 min) TTL
    try { CacheService.getScriptCache().put(_cacheKey, JSON.stringify(_statsResult), 300); } catch(ce) {}
    return _statsResult;

  } catch (e) {
    Logger.log("Error analyzing migration stats: " + e.message);
    return { total: 0, inbound:0, outbound:0, events: [] };
  }
}

/**
 * Intelligence check for the migration page.
 * Called when a JLID + new teacher are selected.
 * Returns migration frequency alerts, teacher-learner history,
 * escalation events, and affinity detection.
 */
function checkNewTeacherForLearner(jlid, newTeacherName, slotParams) {
  try {
    var resolvedNew   = resolveTeacherName(newTeacherName);
    var normalizedNew = normalizeTeacherName(resolvedNew);

    // ── FAST path: lightweight cached fetch — no audit log, no duplicate ticket call ──
    // getComprehensiveLearnerHistory reads 500 audit rows + makes duplicate ticket search.
    // Here we fetch deal (hits _hubspotJlidCache) + tickets once + cache in CacheService 3 min.
    var PORTAL   = '7729491';
    var PIPELINE = '66161281';
    var COMPLETED_STAGE = '128913753';
    var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var headers  = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };
    var EXCLUDED_STAGES  = ['133821818', '153457301'];
    var INBOUND_REASONS  = ['Slot change - Learner request', 'Slot change -Learner request',
                            'Teacher Affinity', 'Pause Request', 'Special Learning Needs', 'Course Change'];
    var IGNORE_KEYWORDS  = ['PRM', 'Renewal', 'Feedback', 'Review', 'Kit', 'Laptop', 'Device', 'Tab'];
    var STAGE_LABELS = {
      '128913747': 'Migration Triggered', '128913748': 'WIP',
      '128913750': 'WIP - TP Approval Pending', '128913752': 'WIP - CLS Approval Pending',
      '1030980247': 'WIP - Rejected by CLS', '133755411': 'WIP - Approved by CLS',
      '1065336836': 'Execution Pending',    '128913749': 'WIP - PR Approval Pending',
      '128913753':  'Migration Completed'
    };

    // 1a. Learner deal — uses execution-level cache (_hubspotJlidCache) if already fetched
    var learnerProfile = { learnerName: jlid, currentTeacher: '' };
    try {
      var dr = fetchHubspotByJlid(jlid);
      if (dr && dr.success && dr.data) {
        learnerProfile.learnerName    = dr.data.learnerName    || jlid;
        learnerProfile.currentTeacher = dr.data.currentTeacher || '';
      }
    } catch(de) {}

    // 1b. Migration tickets — CacheService 3 min to avoid repeat hits on teacher-change
    var migrations = [];
    var cacheKey   = 'INTEL_TL_' + jlid;
    var cachedRaw  = null;
    try { cachedRaw = CacheService.getScriptCache().get(cacheKey); } catch(ce) {}

    if (cachedRaw) {
      try { migrations = JSON.parse(cachedRaw); } catch(pe) {}
      Logger.log('[checkNewTeacher] cache hit for ' + jlid);
    } else {
      var tBody = {
        filterGroups: [{ filters: [
          { propertyName: 'learner_uid',  operator: 'EQ', value: jlid },
          { propertyName: 'hs_pipeline',  operator: 'EQ', value: PIPELINE }
        ]}],
        properties: [
          'subject', 'createdate', 'reason_of_migration__t_',
          'new_teacher', 'current_teacher__t_', 'hs_pipeline_stage',
          'migration_completed_date', 'hs_ticket_id',
          'future_course_1', 'future_course_2', 'future_course_3'  // avoid separate fetchLatestMigrationTicket
        ],
        sorts:  [{ propertyName: 'createdate', direction: 'ASCENDING' }],
        limit:  100
      };
      var tRes  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
        method: 'post', headers: headers, payload: JSON.stringify(tBody), muteHttpExceptions: true
      });
      var tData = JSON.parse(tRes.getContentText());
      var raw   = (tData && tData.results) ? tData.results : [];

      raw.forEach(function(t) {
        var props   = t.properties || {};
        var subject = String(props.subject || '').trim();
        var reason  = String(props.reason_of_migration__t_ || '').trim();
        var stage   = String(props.hs_pipeline_stage || '').trim();
        if (EXCLUDED_STAGES.indexOf(stage) !== -1) return;
        if (IGNORE_KEYWORDS.some(function(kw){ return subject.indexOf(kw) !== -1; })) return;
        if (!reason && subject.indexOf('Migration') === -1) return;
        var stageLabel  = STAGE_LABELS[stage] || (stage ? 'Stage ' + stage : 'Unknown');
        var isCompleted = stage === COMPLETED_STAGE;
        var triggeredDate = t.createdAt ? new Date(t.createdAt) : null;
        var completedDate = props.migration_completed_date ? new Date(props.migration_completed_date) : null;
        var resolutionDays = (triggeredDate && completedDate) ? Math.floor((completedDate - triggeredDate) / 86400000) : null;
        migrations.push({
          id:          t.id,
          ticketId:    props.hs_ticket_id || t.id,
          date:        triggeredDate ? triggeredDate.toISOString() : null,
          completedDate: completedDate ? completedDate.toISOString() : null,
          resolutionDays: resolutionDays,
          reason:      reason || 'Unspecified',
          fromTeacher: getTeacherLabel(props.current_teacher__t_) || 'Unknown',
          toTeacher:   getTeacherLabel(props.new_teacher)         || 'Not assigned',
          stage:       stageLabel,
          isCompleted: isCompleted,
          type:        INBOUND_REASONS.indexOf(reason) !== -1 ? 'inbound' : 'outbound',
          rawProps: {
            future_course_1: props.future_course_1 || '',
            future_course_2: props.future_course_2 || '',
            future_course_3: props.future_course_3 || ''
          }
        });
      });
      try { CacheService.getScriptCache().put(cacheKey, JSON.stringify(migrations), 180); } catch(ce) {}
    }

    var now = new Date();

    // ── 1. Migration frequency counts ────────────────────────────────────────
    var count30 = 0, count60 = 0, count90 = 0;
    migrations.forEach(function(m) {
      if (!m.date) return;
      var days = (now - new Date(m.date)) / 86400000;
      if (days <= 30) count30++;
      if (days <= 60) count60++;
      if (days <= 90) count90++;
    });

    // ── 2. Was new teacher ever previously assigned to this learner? ──────────
    var assignmentHistory = migrations.filter(function(m) {
      return normalizeTeacherName(m.toTeacher || '') === normalizedNew;
    });
    var wasEverAssigned = assignmentHistory.length > 0;

    // Build periods: when assigned → when they left
    var assignmentPeriods = [];
    var hadDeparture = false;
    if (wasEverAssigned) {
      assignmentHistory.sort(function(a, b) { return new Date(a.date) - new Date(b.date); });
      assignmentHistory.forEach(function(assignment) {
        var assignedDate = assignment.date;
        var departure = null;
        for (var i = 0; i < migrations.length; i++) {
          var m = migrations[i];
          if (normalizeTeacherName(m.fromTeacher || '') === normalizedNew
              && new Date(m.date) > new Date(assignedDate)) {
            if (!departure || new Date(m.date) < new Date(departure.date)) departure = m;
          }
        }
        if (departure) hadDeparture = true;
        var fromFmt = assignedDate ? new Date(assignedDate).toLocaleDateString('en-GB', {day:'2-digit',month:'short',year:'numeric'}) : 'Unknown';
        var toFmt   = departure ? new Date(departure.date).toLocaleDateString('en-GB', {day:'2-digit',month:'short',year:'numeric'}) : 'Present';
        assignmentPeriods.push({
          from:            assignedDate,
          to:              departure ? departure.date : null,
          fromFormatted:   fromFmt,
          toFormatted:     toFmt,
          departureReason: departure ? departure.reason : null
        });
      });
    }
    // wasPreviousTeacher = only true if teacher was assigned AND subsequently departed.
    // If all periods show "Present", they are the current teacher — don't flag as previous.
    var wasPreviousTeacher = wasEverAssigned && hadDeparture;

    // ── 3. Escalation events involving the new teacher + this learner ─────────
    var escalationEvents = migrations.filter(function(m) {
      var r = (m.reason || '').toLowerCase();
      var isEscalation = r.includes('escalation');
      var involvesTeacher =
        normalizeTeacherName(m.fromTeacher || '') === normalizedNew ||
        normalizeTeacherName(m.toTeacher   || '') === normalizedNew;
      return isEscalation && involvesTeacher;
    });

    // ── 4. Affinity detection ─────────────────────────────────────────────────
    var isAffinityCase = assignmentHistory.some(function(m) {
      return (m.reason || '').toLowerCase().includes('affinity');
    });

    // ── 5. Last migration for this learner ────────────────────────────────────
    // Sort descending. sorted[0] = most recent ticket.
    // If it's still WIP (current open migration), skip it — show the one BEFORE it.
    var sorted = migrations.slice().sort(function(a, b) {
      return new Date(b.date || 0) - new Date(a.date || 0);
    });
    // "Previous migration" = most recent COMPLETED ticket (excludes current open WIP)
    var completedSorted = sorted.filter(function(m) { return m.isCompleted; });
    var lastMigration   = completedSorted[0] || null;

    // ── 6. Build alerts ───────────────────────────────────────────────────────
    var alerts = [];

    // Multiple migrations alerts (30/60/90d windows)
    if (count30 >= 2) {
      alerts.push({ level: 'danger', icon: 'exclamation-triangle',
        message: count30 + ' migrations in the last 30 days — high churn risk. CLS review recommended.' });
    } else if (count60 >= 2) {
      alerts.push({ level: 'warning', icon: 'exclamation-circle',
        message: count60 + ' migrations in the last 60 days — review if this migration is necessary.' });
    } else if (count90 >= 2) {
      alerts.push({ level: 'info', icon: 'info-circle',
        message: count90 + ' migrations in the last 90 days — within range but monitor closely.' });
    }

    // Escalation alert
    if (escalationEvents.length > 0) {
      alerts.push({ level: 'danger', icon: 'exclamation-triangle',
        message: escalationEvents.length + ' past escalation event(s) involving ' + resolvedNew + ' for this learner.' });
    }

    // Returning teacher alert — only if teacher actually departed previously, not if they're current
    if (wasPreviousTeacher && !isAffinityCase) {
      alerts.push({ level: 'warning', icon: 'history',
        message: resolvedNew + ' was a previous teacher for this learner. Confirm re-assignment is intentional.' });
    }
    if (isAffinityCase) {
      alerts.push({ level: 'success', icon: 'heart',
        message: 'Teacher Affinity case — parent/learner has previously requested ' + resolvedNew + '.' });
    }

    // Target window check: <2 courses in 30-60d = flag
    if (count30 === 1 && !isAffinityCase) {
      alerts.push({ level: 'info', icon: 'clock',
        message: 'Target: learners should stay with a teacher for at least 2 courses (30–60 days). Verify if criteria are met.' });
    }

    // ── 7. Future courses + upskill check ─────────────────────────────────────
    // No separate fetchLatestMigrationTicket call — extract from inline migrations (future_course props included above)
    var futureCourses = [];
    var mipTicketId   = null;
    var teacherUpskilledNames = [];
    try {
      // Most recent ticket (could be WIP = current migration being processed)
      var currentTicketEntry = sorted[0] || null;
      if (currentTicketEntry) {
        mipTicketId = currentTicketEntry.id;
        var rawProps = currentTicketEntry.rawProps || {};
        var teacherLoadResult = {};
        try { teacherLoadResult = getTeacherSpecificLoad(resolvedNew, true); } catch(te) {
          Logger.log('[checkNewTeacherForLearner] getTeacherSpecificLoad error: ' + te.message);
        }
        var teacherCourseList = (teacherLoadResult && teacherLoadResult.success) ? (teacherLoadResult.courses || []) : [];
        [rawProps.future_course_1, rawProps.future_course_2, rawProps.future_course_3].forEach(function(raw, idx) {
          if (!raw) return;
          var hsLabel = '';
          try { hsLabel = getCourseLabel(raw) || raw; } catch(ce) { hsLabel = raw; }
          var hsNorm = normalizeCourseNameForMatch(hsLabel);
          var matchedTc2 = null;
          teacherCourseList.some(function(tc) {
            if (normalizeCourseNameForMatch(tc.course) === hsNorm) { matchedTc2 = tc; return true; }
          });
          var displayLabel = matchedTc2 ? matchedTc2.course : canonicalCourseName(hsLabel);
          var fcPct = matchedTc2 ? _upskillPct(matchedTc2.proficiency) : 0;
          var fcTier = _upskillTier(fcPct);
          futureCourses.push({ index: idx + 1, courseLabel: displayLabel, rawValue: raw, isUpskilled: fcTier === 'full', tier: fcTier,
            pctText: matchedTc2 ? (String(matchedTc2.proficiency || '').trim() || '0%') : 'Not onboarded' });
        });
        // every course the teacher has, with its progress, so an Override in the popup can show the percentage too
        teacherCourseList.forEach(function(tc) {
          var p = _upskillPct(tc.proficiency);
          teacherUpskilledNames.push({ course: String(tc.course || '').trim().toLowerCase(), tier: _upskillTier(p), pctText: String(tc.proficiency || '').trim() || '0%' });
        });
      }
    } catch(fcErr) {
      Logger.log('[checkNewTeacherForLearner] Future courses error: ' + fcErr.message);
    }

    // ── 8. Teacher slot availability in CET ───────────────────────────────────
    var slotCheck = { checked: false, reason: 'No schedule provided.' };
    if (slotParams && slotParams.day && slotParams.hour && slotParams.timezone) {
      try {
        slotCheck = checkTeacherSlotForMigration(resolvedNew, slotParams);
      } catch(scErr) {
        Logger.log('[checkNewTeacherForLearner] Slot check error: ' + scErr.message);
        slotCheck = { checked: false, reason: 'Slot check failed: ' + scErr.message };
      }
    }

    return {
      success:           true,
      jlid:              jlid,
      ticketId:          mipTicketId,
      learnerName:       learnerProfile.learnerName || '',
      newTeacherName:    resolvedNew,
      migrationCount30d: count30,
      migrationCount60d: count60,
      migrationCount90d: count90,
      totalMigrations:   migrations.length,
      wasEverAssigned:   wasEverAssigned,
      wasPreviousTeacher: wasPreviousTeacher,
      assignmentPeriods: assignmentPeriods,
      isAffinityCase:    isAffinityCase,
      escalationCount:   escalationEvents.length,
      escalationEvents:  escalationEvents,
      lastMigrationDate:      lastMigration ? lastMigration.date      : null,
      lastMigrationReason:    lastMigration ? lastMigration.reason    : null,
      lastMigrationToTeacher: lastMigration ? lastMigration.toTeacher : null,
      lastMigrationFromTeacher: lastMigration ? lastMigration.fromTeacher : null,
      daysSinceLastMigration: lastMigration && lastMigration.date
        ? Math.floor((now - new Date(lastMigration.date)) / 86400000) : null,
      riskLevel:   'Unknown',
      riskMessage: '',
      alerts:      alerts,
      futureCourses:           futureCourses,
      teacherUpskilledCourses: teacherUpskilledNames,
      slotCheck:               slotCheck
    };

  } catch (e) {
    Logger.log('[checkNewTeacherForLearner] Error: ' + e.message + '\n' + e.stack);
    return { success: false, message: e.message };
  }
}

/**
 * Fast prefetch: returns learner migration history without teacher-specific logic.
 * Uses the same 3-min CacheService key as checkNewTeacherForLearner so the two share a warm cache.
 */
function getMigrationHistoryFast(jlid) {
  try {
    var PIPELINE        = '66161281';
    var COMPLETED_STAGE = '128913753';
    var token   = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var headers = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };
    var EXCLUDED_STAGES = ['133821818', '153457301'];
    var INBOUND_REASONS = ['Slot change - Learner request', 'Slot change -Learner request',
                           'Teacher Affinity', 'Pause Request', 'Special Learning Needs', 'Course Change'];
    var IGNORE_KEYWORDS = ['PRM', 'Renewal', 'Feedback', 'Review', 'Kit', 'Laptop', 'Device', 'Tab'];
    var STAGE_LABELS = {
      '128913747': 'Migration Triggered', '128913748': 'WIP',
      '128913750': 'WIP - TP Approval Pending', '128913752': 'WIP - CLS Approval Pending',
      '1030980247': 'WIP - Rejected by CLS', '133755411': 'WIP - Approved by CLS',
      '1065336836': 'Execution Pending',    '128913749': 'WIP - PR Approval Pending',
      '128913753':  'Migration Completed'
    };

    var learnerProfile = { learnerName: jlid, currentTeacher: '' };
    try {
      var dr = fetchHubspotByJlid(jlid);
      if (dr && dr.success && dr.data) {
        learnerProfile.learnerName    = dr.data.learnerName    || jlid;
        learnerProfile.currentTeacher = dr.data.currentTeacher || '';
      }
    } catch(de) {}

    var migrations = [];
    var cacheKey   = 'INTEL_TL_' + jlid;
    var cachedRaw  = null;
    try { cachedRaw = CacheService.getScriptCache().get(cacheKey); } catch(ce) {}

    if (cachedRaw) {
      try { migrations = JSON.parse(cachedRaw); } catch(pe) {}
    } else {
      var tBody = {
        filterGroups: [{ filters: [
          { propertyName: 'learner_uid', operator: 'EQ', value: jlid },
          { propertyName: 'hs_pipeline', operator: 'EQ', value: PIPELINE }
        ]}],
        properties: ['subject','createdate','reason_of_migration__t_','new_teacher',
                     'current_teacher__t_','hs_pipeline_stage','migration_completed_date',
                     'hs_ticket_id','future_course_1','future_course_2','future_course_3'],
        sorts:  [{ propertyName: 'createdate', direction: 'ASCENDING' }],
        limit:  100
      };
      var tRes  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
        method: 'post', headers: headers, payload: JSON.stringify(tBody), muteHttpExceptions: true
      });
      var tData = JSON.parse(tRes.getContentText());
      var raw   = (tData && tData.results) ? tData.results : [];
      raw.forEach(function(t) {
        var props   = t.properties || {};
        var subject = String(props.subject || '').trim();
        var reason  = String(props.reason_of_migration__t_ || '').trim();
        var stage   = String(props.hs_pipeline_stage || '').trim();
        if (EXCLUDED_STAGES.indexOf(stage) !== -1) return;
        if (IGNORE_KEYWORDS.some(function(kw){ return subject.indexOf(kw) !== -1; })) return;
        if (!reason && subject.indexOf('Migration') === -1) return;
        var stageLabel    = STAGE_LABELS[stage] || (stage ? 'Stage ' + stage : 'Unknown');
        var isCompleted   = stage === COMPLETED_STAGE;
        var triggeredDate = t.createdAt ? new Date(t.createdAt) : null;
        var completedDate = props.migration_completed_date ? new Date(props.migration_completed_date) : null;
        var resolutionDays = (triggeredDate && completedDate) ? Math.floor((completedDate - triggeredDate) / 86400000) : null;
        migrations.push({
          id: t.id, ticketId: props.hs_ticket_id || t.id,
          date:          triggeredDate ? triggeredDate.toISOString() : null,
          completedDate: completedDate  ? completedDate.toISOString()  : null,
          resolutionDays: resolutionDays,
          reason:      reason || 'Unspecified',
          fromTeacher: getTeacherLabel(props.current_teacher__t_) || 'Unknown',
          toTeacher:   getTeacherLabel(props.new_teacher)         || 'Not assigned',
          stage: stageLabel, isCompleted: isCompleted,
          type:  INBOUND_REASONS.indexOf(reason) !== -1 ? 'inbound' : 'outbound',
          rawProps: {
            future_course_1: props.future_course_1 || '',
            future_course_2: props.future_course_2 || '',
            future_course_3: props.future_course_3 || ''
          }
        });
      });
      try { CacheService.getScriptCache().put(cacheKey, JSON.stringify(migrations), 180); } catch(ce) {}
    }

    var now      = new Date();
    var count30  = 0, count60 = 0, count90 = 0;
    migrations.forEach(function(m) {
      if (!m.date) return;
      var days = (now - new Date(m.date)) / 86400000;
      if (days <= 30) count30++;
      if (days <= 60) count60++;
      if (days <= 90) count90++;
    });

    var sorted          = migrations.slice().sort(function(a, b) { return new Date(b.date||0) - new Date(a.date||0); });
    var completedSorted = sorted.filter(function(m) { return m.isCompleted; });
    var lastMigration   = completedSorted[0] || null;

    var jlInitiated = migrations.filter(function(m) { return m.type === 'outbound'; }).length;
    var parentReq   = migrations.filter(function(m) { return m.type === 'inbound';  }).length;
    var stability, stabilityColor, stabilityReason;
    if (jlInitiated === 0 && migrations.length <= 1) {
      stability = 'High';   stabilityColor = 'success';
      stabilityReason = migrations.length === 0
        ? 'No migrations on record. Journey is stable.'
        : 'No JetLearn-initiated moves. Journey is stable.';
    } else if (jlInitiated <= 1 && migrations.length <= 3) {
      stability = 'Medium'; stabilityColor = 'warning';
      stabilityReason = (jlInitiated === 1 ? 'One JetLearn-initiated move on record.' : 'Multiple migrations on record.')
        + ' Journey is mostly stable.';
    } else {
      stability = 'Low';    stabilityColor = 'danger';
      stabilityReason = jlInitiated + ' JetLearn-initiated move(s) on record. High churn risk.';
    }

    var firstDate = migrations.length > 0 && migrations[0].date
      ? new Date(migrations[0].date).toLocaleDateString('en-GB',{day:'numeric',month:'short',year:'numeric'}) : null;
    var recentDate = sorted.length > 0 && sorted[0].date
      ? new Date(sorted[0].date).toLocaleDateString('en-GB',{day:'numeric',month:'short',year:'numeric'}) : null;

    return {
      success:              true,
      jlid:                 jlid,
      learnerName:          learnerProfile.learnerName,
      currentTeacher:       learnerProfile.currentTeacher,
      migrations:           migrations,
      migrationCount30d:    count30,
      migrationCount60d:    count60,
      migrationCount90d:    count90,
      totalMigrations:      migrations.length,
      parentRequestedCount: parentReq,
      jlInitiatedCount:     jlInitiated,
      lastMigrationDate:    lastMigration ? lastMigration.date   : null,
      lastMigrationReason:  lastMigration ? lastMigration.reason : null,
      daysSinceLastMigration: lastMigration && lastMigration.date
        ? Math.floor((now - new Date(lastMigration.date)) / 86400000) : null,
      journeyStability:       stability,
      journeyStabilityColor:  stabilityColor,
      journeyStabilityReason: stabilityReason,
      firstMigrationDate:     firstDate,
      recentMigrationDate:    recentDate
    };
  } catch(e) {
    Logger.log('[getMigrationHistoryFast] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

/**
 * Checks whether the new teacher is free at the learner's class slot (converted to CET).
 * @param {string} teacherName
 * @param {{day,hour,min,meridiem,timezone}} slotParams  — from migration form first session
 * @returns {{checked,cetDate,cetTime,isAvailable,reason}}
 */
function checkTeacherSlotForMigration(teacherName, slotParams) {
  try {
    if (!slotParams || !slotParams.day || !slotParams.hour || !slotParams.timezone) {
      return { checked: false, reason: 'Class schedule not filled in the form.' };
    }

    // ── 1. Parse GMT offset from string like "(GMT+05:30) Chennai…" ──────────
    var tzStr   = String(slotParams.timezone);
    var tzMatch = tzStr.match(/GMT([+-])(\d{1,2}):(\d{2})/i);
    if (!tzMatch) return { checked: false, reason: 'Unrecognised timezone: ' + tzStr };
    var tzSign       = tzMatch[1] === '+' ? 1 : -1;
    var tzOffsetMins = tzSign * (parseInt(tzMatch[2], 10) * 60 + parseInt(tzMatch[3], 10));

    // ── 2. Convert 12-hour class time → minutes since midnight in learner TZ ─
    var h   = parseInt(slotParams.hour, 10);
    var m   = parseInt(slotParams.min  || '0', 10);
    var mer = (slotParams.meridiem || 'AM').toUpperCase();
    if (mer === 'PM' && h !== 12) h += 12;
    if (mer === 'AM' && h === 12) h = 0;
    var classMinsTZ = h * 60 + m;

    // ── 3. Convert to UTC then to CET ─────────────────────────────────────────
    var utcMins = classMinsTZ - tzOffsetMins;
    // Determine CET offset: UTC+2 Apr–Sep (CEST), UTC+1 Oct–Mar (CET)
    var now       = new Date();
    var mon       = now.getMonth() + 1; // 1-12
    var cetOffMin = (mon >= 4 && mon <= 9) ? 120 : 60; // minutes
    var cetMins   = utcMins + cetOffMin;

    // Day boundary shift (how many calendar days CET date differs from learner's day)
    var dayShift = 0;
    if (cetMins >= 1440) { cetMins -= 1440; dayShift =  1; }
    if (cetMins <     0) { cetMins += 1440; dayShift = -1; }
    var cetH = Math.floor(cetMins / 60);
    var cetM = cetMins % 60;

    // ── 4. Find next occurrence of the weekday (in CET-adjusted terms) ────────
    var DAY_NAMES = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
    // The learner's day — we need to account for dayShift to find the CET date
    var learnerDayIdx = DAY_NAMES.indexOf(slotParams.day);
    if (learnerDayIdx === -1) return { checked: false, reason: 'Unrecognised day: ' + slotParams.day };
    var cetDayIdx = ((learnerDayIdx + dayShift) % 7 + 7) % 7;

    var checkDate = new Date(now);
    var todayIdx  = checkDate.getDay();
    var diff      = cetDayIdx - todayIdx;
    if (diff < 0) diff += 7;
    if (diff === 0 && now.getHours() >= cetH) diff = 7; // slot already passed today
    checkDate.setDate(checkDate.getDate() + diff);
    var cetDateStr = Utilities.formatDate(checkDate, 'Europe/Paris', 'yyyy-MM-dd');
    var cetTimeStr = (cetH < 10 ? '0' : '') + cetH + ':' + (cetM < 10 ? '0' : '') + cetM;

    // ── 5. Look up teacher's calendar ID from Migration Teacher sheet ──────────
    var calId       = null;
    var teacherEmailLower = '';
    try {
      var migSS    = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
      var migSheet = migSS.getSheetByName('Migration Teacher');
      if (migSheet) {
        var migRows = migSheet.getDataRange().getValues();
        var resolvedNew = teacherName;
        try { resolvedNew = resolveTeacherName(teacherName); } catch(e) {}
        var normNew = normalizeTeacherName(resolvedNew);
        for (var ri = 1; ri < migRows.length; ri++) {
          var rName = String(migRows[ri][0] || '').trim();
          var rCal  = String(migRows[ri][1] || '').trim();
          if (rCal.indexOf('@') > -1 && normalizeTeacherName(rName) === normNew) {
            calId = rCal; break;
          }
        }
      }
      // Also get jetlearn email for master-cal matching
      var tdRows = _getCachedSheetData(CONFIG.SHEETS.TEACHER_DATA);
      var normNew2 = normalizeTeacherName(resolveTeacherName(teacherName));
      for (var ti = 1; ti < tdRows.length; ti++) {
        if (normalizeTeacherName(String(tdRows[ti][1] || '')) === normNew2) {
          teacherEmailLower = String(tdRows[ti][8] || '').trim().toLowerCase(); break;
        }
      }
    } catch(le) {
      Logger.log('[slotCheck] lookup error: ' + le.message);
    }

    var resolvedTeacher = teacherName;
    try { resolvedTeacher = resolveTeacherName(teacherName); } catch(e) {}
    var nameParts = resolvedTeacher.trim().toLowerCase().split(/\s+/).filter(function(p){ return p.length >= 3; });

    // Slot window in milliseconds (UTC) for the 1-hour class slot
    var dp         = cetDateStr.split('-');
    var cetOffHr   = cetOffMin / 60;
    var slotStartMs = Date.UTC(parseInt(dp[0]), parseInt(dp[1])-1, parseInt(dp[2]), cetH - cetOffHr, cetM, 0);
    var slotEndMs   = slotStartMs + 3600000;

    // ── 6. Check master calendar (hello@jet-learn.com) via REST API ───────────
    var oauthToken  = ScriptApp.getOAuthToken();
    var masterCalId = 'hello@jet-learn.com';
    var tMinStr     = new Date(slotStartMs).toISOString();
    var tMaxStr     = new Date(slotEndMs).toISOString();
    var masterUrl   = 'https://www.googleapis.com/calendar/v3/calendars/'
                    + encodeURIComponent(masterCalId)
                    + '/events?timeMin=' + encodeURIComponent(tMinStr)
                    + '&timeMax=' + encodeURIComponent(tMaxStr)
                    + '&singleEvents=true&maxResults=50';
    var masterResp  = monitoredFetch(masterUrl, {
      headers: { 'Authorization': 'Bearer ' + oauthToken },
      muteHttpExceptions: true
    });
    if (masterResp.getResponseCode() === 200) {
      var masterData = JSON.parse(masterResp.getContentText());
      var booked = (masterData.items || []).some(function(ev) {
        if (ev.status === 'cancelled') return false;
        if (/availability\s*hour/i.test(ev.summary || '')) return false; // open-slot marker, not a booking
        var guestEmails = (ev.attendees || []).map(function(a){ return (a.email || '').toLowerCase(); });
        var calIdLow = calId ? calId.toLowerCase() : '';
        var guestMatch = (calIdLow && guestEmails.indexOf(calIdLow) > -1)
                      || (teacherEmailLower && guestEmails.indexOf(teacherEmailLower) > -1);
        var titleLow  = (ev.summary || '').toLowerCase();
        var nameMatch = nameParts.length > 0 && nameParts.every(function(p){ return titleLow.indexOf(p) > -1; });
        return guestMatch || nameMatch;
      });
      if (booked) {
        return { checked: true, cetDate: cetDateStr, cetTime: cetTimeStr,
                 isAvailable: false, reason: 'Booked on class calendar at ' + cetTimeStr + ' CET' };
      }
    }

    // ── 7. Check teacher's personal calendar ──────────────────────────────────
    if (calId) {
      var persUrl  = 'https://www.googleapis.com/calendar/v3/calendars/'
                   + encodeURIComponent(calId)
                   + '/events?timeMin=' + encodeURIComponent(tMinStr)
                   + '&timeMax=' + encodeURIComponent(tMaxStr)
                   + '&singleEvents=true&maxResults=20';
      var persResp = monitoredFetch(persUrl, {
        headers: { 'Authorization': 'Bearer ' + oauthToken },
        muteHttpExceptions: true
      });
      if (persResp.getResponseCode() === 200) {
        var persData = JSON.parse(persResp.getContentText());
        var persEvents = (persData.items || []).filter(function(ev){
          if (ev.status === 'cancelled' || ev.transparency) return false; // transparent = free
          if (/availability\s*hour/i.test(ev.summary || '')) return false; // open-slot marker, not a booking
          return true;
        });
        if (persEvents.length > 0) {
          return { checked: true, cetDate: cetDateStr, cetTime: cetTimeStr,
                   isAvailable: false, reason: (persEvents[0].summary || 'Busy') + ' (personal calendar)' };
        }
      }
    } else {
      return { checked: true, cetDate: cetDateStr, cetTime: cetTimeStr,
               isAvailable: null, reason: 'Calendar ID not found — cannot verify' };
    }

    return { checked: true, cetDate: cetDateStr, cetTime: cetTimeStr,
             isAvailable: true, reason: 'Free at ' + cetTimeStr + ' CET on ' + cetDateStr };

  } catch(e) {
    Logger.log('[checkTeacherSlotForMigration] Error: ' + e.message);
    return { checked: false, reason: 'Error: ' + e.message };
  }
}

/**
 * Finds teachers who are upskilled in all the specified course labels.
 * Reads the Teacher Courses sheet in wide format.
 * @param {string[]} courseLabels  — display names of courses to check
 * @param {string}   excludeTeacher — the current new teacher to exclude from results
 * @param {string}   jlid — learner JLID to check teacher history against
 * @returns {{success, alternatives: [{teacherName, courses, wasEverAssigned, escalationCount, isAffinityCase}]}}
 */
function findUpskillAlternatives(courseLabels, excludeTeacher, jlid, learnerAge) {
  try {
    var sheetData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_COURSES);
    if (!sheetData || sheetData.length < 2) return { success: false, alternatives: [] };

    // Find header row
    var headerRowIndex = 0;
    for (var i = 0; i < Math.min(sheetData.length, 10); i++) {
      if (String(sheetData[i][0]).trim().toLowerCase() === 'teacher') { headerRowIndex = i; break; }
    }
    var headers = sheetData[headerRowIndex];
    var COURSE_START = 4; // Teacher, Email, Manager, Health

    var requiredLow = (courseLabels || []).map(function(c) { return normalizeCourseNameForMatch(c); });
    var excludeLow  = normalizeTeacherName(resolveTeacherName(excludeTeacher || ''));

    var alternatives = [];

    for (var r = headerRowIndex + 1; r < sheetData.length; r++) {
      var row         = sheetData[r];
      var teacherName = String(row[0] || '').trim();
      if (!teacherName) continue;
      if (normalizeTeacherName(teacherName) === excludeLow) continue;

      // Collect upskilled courses for this teacher
      var upskilledMap = {};
      for (var c = COURSE_START; c < headers.length; c++) {
        var colName     = String(headers[c] || '').trim();
        var proficiency = String(row[c]     || '').trim();
        if (colName && proficiency && proficiency.toLowerCase() !== 'not onboarded') {
          upskilledMap[normalizeCourseNameForMatch(colName)] = { course: colName, proficiency: proficiency };
        }
      }

      // Check if teacher covers every required course
      var coversAll = requiredLow.every(function(req) { return !!upskilledMap[req]; });
      if (!coversAll) continue;

      // Build course details for the required courses only
      var courseDetails = requiredLow.map(function(req) {
        return upskilledMap[req] || { course: req, proficiency: '?' };
      });
      alternatives.push({ teacherName: teacherName, courses: courseDetails });
    }

    // Sort: fully 100%-proficient teachers first
    alternatives.sort(function(a, b) {
      var aAll = a.courses.every(function(c) { return c.proficiency === '100%'; });
      var bAll = b.courses.every(function(c) { return c.proficiency === '100%'; });
      return (bAll ? 1 : 0) - (aAll ? 1 : 0);
    });

    // Enrich with learner history if jlid provided
    if (jlid) {
      var timeline = null;
      try { timeline = getComprehensiveLearnerHistory(jlid); } catch(he) {}
      var migrations = (timeline && timeline.migrationTimeline) ? timeline.migrationTimeline : [];

      alternatives.forEach(function(alt) {
        var normAlt = normalizeTeacherName(alt.teacherName);
        var wasEverAssigned = migrations.some(function(m) {
          return normalizeTeacherName(m.toTeacher || '') === normAlt;
        });
        var escalations = migrations.filter(function(m) {
          var r = (m.reason || '').toLowerCase();
          return r.includes('escalation') && (
            normalizeTeacherName(m.fromTeacher || '') === normAlt ||
            normalizeTeacherName(m.toTeacher   || '') === normAlt
          );
        });
        var isAffinity = migrations.some(function(m) {
          return normalizeTeacherName(m.toTeacher || '') === normAlt &&
                 (m.reason || '').toLowerCase().includes('affinity');
        });
        var lastAssigned = null;
        if (wasEverAssigned) {
          var periods = migrations.filter(function(m) { return normalizeTeacherName(m.toTeacher || '') === normAlt; });
          periods.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
          lastAssigned = periods[0] ? periods[0].date : null;
        }
        alt.wasEverAssigned  = wasEverAssigned;
        alt.escalationCount  = escalations.length;
        alt.isAffinityCase   = isAffinity;
        alt.lastAssignedDate = lastAssigned;
      });
    }

    // ── Enrich with learner stats (one shared HubSpot call via cache) ──
    var statsMap    = _buildAllTeacherStatsMap();
    var learnerAgeN = parseInt(learnerAge || '', 10) || 0;

    // Fuzzy teacher lookup: exact → first-name fallback
    function _findTeacherStats(teacherName) {
      var tKey = (teacherName || '').trim().toLowerCase();
      if (statsMap[tKey]) return statsMap[tKey];
      // First-name fallback
      var firstName = tKey.split(/\s+/)[0];
      if (firstName && firstName.length > 3) {
        var fk = Object.keys(statsMap).find(function(k) {
          return k.split(/\s+/)[0] === firstName;
        });
        if (fk) return statsMap[fk];
      }
      return {};
    }

    // Fuzzy course key lookup: exact → prefix/word-overlap
    function _findCourseKey(tStats, courseName) {
      var keys = Object.keys(tStats);
      var cl = (courseName || '').toLowerCase().trim();
      // Pass 1: exact
      for (var i = 0; i < keys.length; i++) { if (keys[i].toLowerCase() === cl) return keys[i]; }
      // Pass 2: prefix or word overlap
      var prefix   = cl.substring(0, 15);
      var appWords = cl.split(/\s+/).filter(function(w){ return w.length > 3; });
      for (var j = 0; j < keys.length; j++) {
        var kl = keys[j].toLowerCase();
        if (prefix.length >= 10 && (kl.indexOf(prefix) !== -1 || cl.indexOf(kl.substring(0,15)) !== -1)) return keys[j];
        var sheetWords = kl.split(/\s+/).filter(function(w){ return w.length > 3; });
        if (appWords.length && sheetWords.length) {
          var overlap = appWords.filter(function(w){ return sheetWords.indexOf(w) > -1; }).length;
          if (overlap >= Math.ceil(Math.min(appWords.length, sheetWords.length) * 0.6)) return keys[j];
        }
      }
      return null;
    }

    alternatives.forEach(function(alt) {
      var teacherStats = _findTeacherStats(alt.teacherName);

      // Per-course stats for the required courses
      alt.courses.forEach(function(cd) {
        var matchKey = _findCourseKey(teacherStats, cd.course);
        var s = matchKey ? teacherStats[matchKey] : null;
        if (s) {
          cd.learnerCount  = s.count;
          cd.ageRange      = _ageRangeStr(s.ages);
          cd.avgAge        = s.ages.length ? Math.round(s.ages.reduce(function(a,b){return a+b;},0)/s.ages.length) : null;
          var sorted       = s.startDates.slice().sort(function(a,b){return a-b;});
          cd.teachingSince = sorted.length ? Utilities.formatDate(sorted[0], Session.getScriptTimeZone(), 'MMM yyyy') : null;
        } else {
          cd.learnerCount = 0; cd.ageRange = null; cd.avgAge = null; cd.teachingSince = null;
        }
      });

      // Age fit: use primary course stats vs requested learner age
      var primary  = alt.courses[0] || {};
      var ageMatch = true;
      if (learnerAgeN > 0 && primary.ageRange) {
        var parts = primary.ageRange.replace(' yrs','').split('–');
        var minA  = parseInt(parts[0], 10);
        var maxA  = parseInt(parts[parts.length - 1], 10);
        ageMatch  = learnerAgeN >= minA - 2 && learnerAgeN <= maxA + 2;
      }
      alt.ageMatch = ageMatch;

      // Ideal: proficiency 100% on all + experience (≥2 learners on primary course) + age fits
      var allHundred = alt.courses.every(function(c) { return c.proficiency === '100%'; });
      alt.isIdeal    = allHundred && (primary.learnerCount || 0) >= 2 && ageMatch;

      // Upskill history
      alt.upskillHistory = _getTeacherUpskillHistory(alt.teacherName);
    });

    // Re-sort: ideal first, then 100% proficiency, then learner count desc
    alternatives.sort(function(a, b) {
      if (a.isIdeal !== b.isIdeal) return a.isIdeal ? -1 : 1;
      var aAll = a.courses.every(function(c) { return c.proficiency === '100%'; });
      var bAll = b.courses.every(function(c) { return c.proficiency === '100%'; });
      if (aAll !== bAll) return bAll ? 1 : -1;
      var aCount = (a.courses[0] && a.courses[0].learnerCount) || 0;
      var bCount = (b.courses[0] && b.courses[0].learnerCount) || 0;
      return bCount - aCount;
    });

    return { success: true, alternatives: alternatives };
  } catch(e) {
    Logger.log('[findUpskillAlternatives] Error: ' + e.message);
    return { success: false, alternatives: [], message: e.message };
  }
}

/**
 * Looks up a HubSpot owner ID by name from the HS User Values sheet.
 * Case-insensitive, trims whitespace.
 * @param {string} name  — TP Manager name (e.g. "Naureen Fatima")
 * @returns {string|null} Record ID or null
 */
function getHubSpotOwnerIdByName(name) {
  try {
    if (!name) return null;
    var needle = name.trim().toLowerCase();
    var data = _getCachedSheetData(CONFIG.SHEETS.HS_USER_DATA);
    for (var i = 1; i < data.length; i++) {
      var label = String(data[i][1] || '').trim().toLowerCase();
      if (label === needle) {
        Logger.log('[getHubSpotOwnerIdByName] ' + name + ' → ' + data[i][0]);
        return String(data[i][0]);
      }
    }
    Logger.log('[getHubSpotOwnerIdByName] No match for: ' + name);
    return null;
  } catch(e) {
    Logger.log('[getHubSpotOwnerIdByName] Error: ' + e.message);
    return null;
  }
}

/**
 * Looks up a HubSpot owner ID by email address (legacy — kept for reference).
 * @param {string} email
 * @returns {string|null} owner ID or null
 */
function getHubSpotOwnerIdByEmail(email) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var url = 'https://api.hubapi.com/crm/v3/owners?email=' + encodeURIComponent(email) + '&limit=1';
    var resp = monitoredFetch(url, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return null;
    var data = JSON.parse(resp.getContentText());
    return (data.results && data.results.length > 0) ? String(data.results[0].id) : null;
  } catch(e) {
    Logger.log('[getHubSpotOwnerIdByEmail] Error: ' + e.message);
    return null;
  }
}

/**
 * Creates a HubSpot task assigned to the TP Manager for teacher upskilling.
 * Associates the task with the learner's deal.
 * @param {string} jlid
 * @param {string} teacherName
 * @param {string} learnerName
 * @param {string} tpManagerHsId  — HubSpot internal owner ID (Record ID from HS User Values sheet)
 * @param {string[]} gapCourses
 * @param {string} dealId   — HubSpot deal object ID (hs_object_id)
 */
function createUpskillTaskOnHubSpot(jlid, teacherName, learnerName, tpManagerHsId, gapCourses, dealId, currentCourse) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) { Logger.log('[createUpskillTask] No API token'); return; }

    // Use the HS internal owner ID directly (from teacher_manager property / HS User Values sheet)
    var ownerId = tpManagerHsId ? String(tpManagerHsId) : null;
    var cover = _tpCover('', ownerId);
    if (cover) ownerId = cover.ownerId;

    // Due date: 7 days from now
    var dueDate = new Date();
    dueDate.setDate(dueDate.getDate() + 7);

    var subject = 'Upskilling Required: ' + teacherName + ' → ' + gapCourses.join(', ');
    var body = 'Teacher ' + teacherName + ' has been assigned learner ' + learnerName + ' (' + jlid + ').\n\n'
      + (currentCourse ? 'Current Course: ' + currentCourse + '\n\n' : '')
      + 'Upskilling needed before learner reaches the following courses:\n'
      + gapCourses.map(function(c, i) { return '• Future ' + (i + 1) + ': ' + c; }).join('\n')
      + '\n\nPlease arrange upskilling sessions promptly.';

    var properties = {
      hs_task_subject:   subject,
      hs_task_body:      body,
      hs_task_status:    'NOT_STARTED',
      hs_task_priority:  'HIGH',
      hs_task_type:      'TODO',
      hs_timestamp:      dueDate.getTime()
    };
    if (ownerId) properties.hubspot_owner_id = ownerId;

    var payload = { properties: properties };

    // Add deal association if dealId available
    if (dealId) {
      payload.associations = [{
        to: { id: String(dealId) },
        types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }] // task → deal
      }];
    }

    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    Logger.log('[createUpskillTask] HTTP ' + resp.getResponseCode() + ' — ' + resp.getContentText().substring(0, 200));
  } catch(e) {
    Logger.log('[createUpskillTask] Error: ' + e.message);
  }
}

/**
 * Adds a note engagement to a HubSpot ticket via the legacy engagements API.
 */
/**
 * Looks up the active migration ticket for this JLID and posts a note on it
 * so the assigned agent sees "Teacher Match Found" history directly on the
 * ticket they're working — flags if the teacher gets reassigned elsewhere.
 */
function registerTeacherMatchOnTicket(jlid, noteBody) {
  try {
    var ticketInfo = fetchLatestMigrationTicket(jlid);
    if (!ticketInfo || !ticketInfo.found || !ticketInfo.ticketId) {
      return { success: false, message: 'No active migration ticket found for ' + jlid + '.' };
    }
    addNoteToHubSpotTicket(ticketInfo.ticketId, noteBody);
    return { success: true, ticketId: ticketInfo.ticketId };
  } catch(e) {
    Logger.log('[registerTeacherMatchOnTicket] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

function addNoteToHubSpotTicket(ticketId, noteBody) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !ticketId || !noteBody) return;
    var payload = {
      engagement: { active: true, type: 'NOTE', timestamp: new Date().getTime() },
      associations: { ticketIds: [parseInt(ticketId, 10)] },
      metadata: { body: noteBody }
    };
    var resp = monitoredFetch('https://api.hubapi.com/engagements/v1/engagements', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    Logger.log('[addNote] Ticket ' + ticketId + ' → HTTP ' + resp.getResponseCode());
  } catch(e) {
    Logger.log('[addNote] Error: ' + e.message);
  }
}

/**
 * Adds a note engagement to a HubSpot DEAL (not ticket).
 * Used for attrition notes, class credit notes, etc.
 */
function _getCourseHsId(label) {
  if (!label) return null;
  var data = _getCachedSheetData(CONFIG.SHEETS.COURSE_HS_DATA);
  var low = String(label).trim().toLowerCase();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1] || '').trim().toLowerCase() === low) return String(data[i][0]).trim();
    if (String(data[i][0] || '').trim().toLowerCase() === low) return String(data[i][0]).trim();
  }
  return null;
}

function addNoteToHubSpotDeal(dealId, noteBody) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !dealId || !noteBody) return false;

    // Step 1: Create note via v3 API
    var createResp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/notes', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { hs_note_body: noteBody, hs_timestamp: String(new Date().getTime()) } }),
      muteHttpExceptions: true
    });
    var createCode = createResp.getResponseCode();
    Logger.log('[addNoteDeal] Create note → HTTP ' + createCode);
    if (createCode !== 201 && createCode !== 200) {
      Logger.log('[addNoteDeal] Create failed: ' + createResp.getContentText().substring(0, 200));
      return false;
    }
    var noteId = JSON.parse(createResp.getContentText()).id;

    // Step 2: Associate note with deal using default association
    var assocResp = monitoredFetch(
      'https://api.hubapi.com/crm/v4/objects/notes/' + noteId + '/associations/default/deals/' + dealId,
      {
        method: 'put',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        muteHttpExceptions: true
      }
    );
    var assocCode = assocResp.getResponseCode();
    Logger.log('[addNoteDeal] Associate note ' + noteId + ' → deal ' + dealId + ' HTTP ' + assocCode);
    if (assocCode !== 200 && assocCode !== 201 && assocCode !== 204) {
      Logger.log('[addNoteDeal] Association failed: ' + assocResp.getContentText().substring(0, 300));
      return false;
    }
    return true;
  } catch(e) {
    Logger.log('[addNoteDeal] Error: ' + e.message);
    return false;
  }
}

/**
 * Reverse-lookup: display name → HubSpot internal ID from TEACHER_HS_DATA sheet.
 * Col 1 = internal ID, Col 2 = display name.
 */
function _getTeacherInternalId(displayName) {
  try {
    var data = _getCachedSheetData(CONFIG.SHEETS.TEACHER_HS_DATA);
    var nameLow = String(displayName || '').toLowerCase().trim();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][2] || '').toLowerCase().trim() === nameLow) {
        return String(data[i][1] || '').trim();
      }
    }
  } catch(e) { Logger.log('[_getTeacherInternalId] ' + e.message); }
  return null;
}

/**
 * Assigns a new teacher to the latest migration ticket for a JLID.
 * Called from Teacher Persona "Migrate to" button.
 * Returns { success, ticketId, teacherName }
 */
function assignTeacherToTicket(jlid, teacherName) {
  if (!jlid || !teacherName) return { success: false, message: 'JLID and teacher name required.' };

  var ticketResult = fetchLatestMigrationTicket(jlid);
  if (!ticketResult.found) return { success: false, message: 'No open migration ticket found for ' + jlid + '. Create one in HubSpot first.' };

  var ticketId = ticketResult.ticketId;
  var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');

  // Prefer internal HubSpot ID; fall back to display name if not in sheet
  var valueToSet = getTeacherHsId(teacherName) || teacherName;
  Logger.log('[assignTeacher] ' + jlid + ' → ticket ' + ticketId + ' new_teacher=' + valueToSet);

  var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/' + ticketId, {
    method: 'PATCH',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify({ properties: { new_teacher: valueToSet } }),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  Logger.log('[assignTeacher] PATCH → HTTP ' + code);

  if (code === 200 || code === 204) {
    return { success: true, ticketId: ticketId, teacherName: teacherName };
  }
  return { success: false, message: 'HubSpot PATCH failed (' + code + '): ' + resp.getContentText().substring(0, 200) };
}

/**
 * Assigns/updates the teacher on the learner's deal for Onboarding (no migration ticket involved).
 * Updates the 'teacher_manager' deal property to the teacher's HubSpot owner ID.
 * Called from Teacher Persona "Onboard" button in Onboarding mode.
 * Returns { success, dealId, teacherName }
 */
function assignTeacherForOnboarding(jlid, teacherName) {
  if (!jlid || !teacherName) return { success: false, message: 'JLID and teacher name required.' };

  var hsResult = fetchHubspotByJlid(jlid);
  if (!hsResult.success || !hsResult.data || !hsResult.data.dealId) {
    return { success: false, message: 'No HubSpot deal found for ' + jlid + '.' };
  }
  var dealId = hsResult.data.dealId;
  var token  = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');

  var valueToSet = _getTeacherInternalId(teacherName) || teacherName;
  Logger.log('[assignTeacherForOnboarding] ' + jlid + ' → deal ' + dealId + ' teacher_manager=' + valueToSet);

  var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
    method: 'PATCH',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify({ properties: { teacher_manager: valueToSet } }),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  Logger.log('[assignTeacherForOnboarding] PATCH → HTTP ' + code);

  if (code === 200 || code === 204) {
    return { success: true, dealId: dealId, teacherName: teacherName };
  }
  return { success: false, message: 'HubSpot PATCH failed (' + code + '): ' + resp.getContentText().substring(0, 200) };
}

/**
 * Updates deal properties after a migration:
 *   - current_teacher: set to new teacher
 *   - previous_teachers: append old teacher (semicolon-separated, no duplicates)
 *   - migration_request_count: increment by 1 (dropdown internal value 1,2,3,4...)
 */
function updateMigrationDealProperties(jlid, oldTeacher, newTeacher, noteBody, classSessions, newCourse) {
  try {
    var hsResult = fetchHubspotByJlid(jlid);
    if (!hsResult.success || !hsResult.data || !hsResult.data.dealId) {
      Logger.log('[updateMigrationDealProps] No deal found for ' + jlid);
      return { success: false, message: 'No deal found.' };
    }
    var dealId = hsResult.data.dealId;
    var token  = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');

    // Direct GET to read raw current values — fetchHubspotByJlid doesn't map these properties
    var getRaw = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=previous_teachers,migration_request_count,regular_class_day,regular_class_time_in_cet,current_course',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    var rawProps = {};
    if (getRaw.getResponseCode() === 200) {
      rawProps = JSON.parse(getRaw.getContentText()).properties || {};
    }

    // Build previous_teachers — append old teacher, no duplicates
    var existing = String(rawProps.previous_teachers || '').trim();
    var prevList  = existing ? existing.split(';').map(function(s) { return s.trim(); }).filter(Boolean) : [];
    if (oldTeacher && prevList.indexOf(oldTeacher) === -1) prevList.push(oldTeacher);
    var previousTeachersVal = prevList.join('; ');

    // Increment migration_request_count — read live value, not stale cache
    var currentCount = parseInt(rawProps.migration_request_count || '0', 10);
    if (isNaN(currentCount)) currentCount = 0;
    var newCount = String(Math.min(currentCount + 1, 20));

    // current_teacher is a HubSpot enum — only update if internal ID found; display name causes 400
    var _resolvedNewTeacher = (typeof resolveTeacherName === 'function') ? resolveTeacherName(newTeacher) : newTeacher;
    var currentTeacherId = (typeof getTeacherHsId === 'function') ? (getTeacherHsId(_resolvedNewTeacher) || getTeacherHsId(newTeacher)) : null;

    // PATCH 1: teacher + count + previous_teachers (critical — never mix with optional fields)
    var corePayload = { properties: { migration_request_count: newCount } };
    if (previousTeachersVal) corePayload.properties.previous_teachers = previousTeachersVal;
    if (currentTeacherId)    corePayload.properties.current_teacher   = currentTeacherId;

    Logger.log('[updateMigrationDealProps] deal=' + dealId + ' newTeacher="' + newTeacher + '" resolved="' + _resolvedNewTeacher + '" current_teacher_id=' + (currentTeacherId || 'SKIPPED-no-id') + ' previous_teachers=' + (previousTeachersVal || 'SKIPPED-empty') + ' count=' + newCount);

    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
      method: 'PATCH',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(corePayload),
      muteHttpExceptions: true
    });

    var code = resp.getResponseCode();
    Logger.log('[updateMigrationDealProps] PATCH 1 (teacher/count) → HTTP ' + code);

    // Sync day / time / course to the deal when they differ. Ticket is the source for day + time
    // (CET), form values are the fallback. One PATCH per field so a bad value never blocks the rest.
    var syncLog = [];
    try {
      var tk = {};
      try { var tkRes = fetchLatestMigrationTicket(jlid); if (tkRes && tkRes.found) tk = tkRes; } catch(te) {}
      var tkProps = tk.rawProperties || {};
      var firstSession = (classSessions || []).filter(function(s) { return s && s.day; })[0] || {};

      var wantDay    = String(tk.classDay  || firstSession.day  || '').trim();
      var wantTime   = String(tk.classTime || firstSession.time || '').trim();
      // current_course is an internal enum value — a display label would be rejected with 400
      var wantCourse = _getCourseHsId(newCourse) || String(tkProps.current_course__t_ || '').trim();

      var syncFields = [
        ['regular_class_day',         wantDay,    rawProps.regular_class_day],
        ['regular_class_time_in_cet', wantTime,   rawProps.regular_class_time_in_cet],
        ['current_course',            wantCourse, rawProps.current_course]
      ];
      syncFields.forEach(function(f) {
        var fname = f[0], want = String(f[1] || '').trim(), have = String(f[2] || '').trim();
        if (!want || want.toLowerCase() === have.toLowerCase()) return;
        var body = { properties: {} };
        body.properties[fname] = want;
        var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
          method: 'PATCH',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: JSON.stringify(body),
          muteHttpExceptions: true
        });
        var rc = r.getResponseCode();
        Logger.log('[updateMigrationDealProps] sync ' + fname + ' "' + have + '" → "' + want + '" HTTP ' + rc);
        if (rc === 200 || rc === 204) syncLog.push(fname + ': "' + have + '" → "' + want + '"');
        else { syncLog.push(fname + ' FAILED (' + rc + ')'); Logger.log('[updateMigrationDealProps] sync ' + fname + ' error: ' + r.getContentText().substring(0, 200)); }
      });
    } catch(schedErr) {
      Logger.log('[updateMigrationDealProps] schedule/course sync error: ' + schedErr.message);
      syncLog.push('sync error: ' + schedErr.message);
    }

    // Note is independent of the teacher PATCH — a failed PATCH must not drop it
    var noteWritten = null;
    if (noteBody) {
      try { noteWritten = addNoteToHubSpotDeal(dealId, noteBody); } catch(ne) { noteWritten = false; Logger.log('[updateMigrationDealProps] Note error: ' + ne.message); }
    }

    if (code === 200 || code === 204) {
      return { success: true, noteWritten: noteWritten, syncLog: syncLog };
    }
    return { success: false, noteWritten: noteWritten, syncLog: syncLog, message: 'PATCH failed (' + code + '): ' + resp.getContentText().substring(0, 200) };
  } catch(e) {
    Logger.log('[updateMigrationDealProps] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}



/**
 * Checks new teacher upskilling across future courses and writes a note to the ticket.
 * Called after a successful migration submission.
 * @param {string} jlid
 * @param {string} newTeacherName
 * @param {Array}  confirmedCourses  [{courseLabel, isUpskilled}] from client-side popup confirms
 */
// The ticket's own Future Courses 1-3 (labels, "NA" / blank dropped). null when the ticket cannot be read, so the caller can fall back.
function _upskillTicketCourses(ticketId) {
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!token || !ticketId) return null;
  var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/' + encodeURIComponent(ticketId) + '?properties=future_course_1,future_course_2,future_course_3', {
    method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) return null;
  var j = JSON.parse(resp.getContentText());
  if (!j || !j.properties) return null;
  var out = [];
  ['future_course_1', 'future_course_2', 'future_course_3'].forEach(function(k) {
    var raw = j.properties[k];
    var s = String(raw || '').trim().toLowerCase();
    if (!s || s === 'na' || s === 'n/a' || s === 'not applicable' || s === '-') return;
    var lbl = raw; try { lbl = getCourseLabel(raw) || raw; } catch (e) {}
    out.push(lbl);
  });
  return { future: out };
}

// Teacher progress text ("100%", "61-70%", "Not onboarded") -> number. A range counts as its midpoint: "71-80%" = 75.5, "61-70%" = 65.5.
function _upskillPct(text) {
  var t = String(text || '').trim();
  if (!t || /not\s*onboarded/i.test(t)) return 0;
  var m = t.match(/(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)/);
  if (m) return (parseFloat(m[1]) + parseFloat(m[2])) / 2;
  var n = t.match(/\d+(?:\.\d+)?/);
  return n ? parseFloat(n[0]) : 0;
}
// 75%+ fully upskilled, 50-75% fast track needed, below 50% upskilling required
function _upskillTier(pct) { return pct >= 75 ? 'full' : (pct >= 50 ? 'fast' : 'upskill'); }

function checkAndWriteUpskillNote(jlid, newTeacherName, confirmedCourses, currentCourse, reasonOfMigration, forcedTicketId) {
  try {
    // forcedTicketId: the automation already knows which ticket it is migrating, so the note goes on THAT ticket
    // (the 'latest ticket' lookup can pick a different one when a learner has several).
    var ticketResult = forcedTicketId
      ? { found: true, ticketId: String(forcedTicketId), rawProperties: null }
      : fetchLatestMigrationTicket(jlid);
    if (!ticketResult.found || !ticketResult.ticketId) {
      Logger.log('[upskillNote] No ticket/ticketId for ' + jlid);
      return;
    }
    var ticketId = ticketResult.ticketId;

    var _isNaVal = function(v) { var s = String(v || '').trim().toLowerCase(); return !s || s === 'na' || s === 'n/a' || s === 'not applicable' || s === '-'; };
    var _reasonLow = (reasonOfMigration || '').toLowerCase();
    var isCCTC = _reasonLow.indexOf('course change') !== -1;

    // Build list of course labels to check — skip NA/blank values
    var courseLabels = [];
    // The TICKET decides which next courses are checked: whatever the migration form held (an override, an old roadmap row) must
    // never put courses in the note that the ticket does not list. If the ticket cannot be read, fall back to what the caller sent.
    var ticketCourses = null;
    try { ticketCourses = _upskillTicketCourses(ticketId); } catch (tce) { Logger.log('[upskillNote] ticket courses unreadable: ' + tce.message); }
    var noNextCourses = false;
    if (ticketCourses) {
      if (!isCCTC && currentCourse && !_isNaVal(currentCourse)) courseLabels.push(currentCourse);
      ticketCourses.future.forEach(function(l) { courseLabels.push(l); });
      noNextCourses = ticketCourses.future.length === 0;
      var sent = (confirmedCourses || []).filter(function(c) { return c && c.courseLabel && !_isNaVal(c.courseLabel); }).length;
      if (sent && sent !== ticketCourses.future.length) Logger.log('[upskillNote] form sent ' + sent + ' next course(s), ticket lists ' + ticketCourses.future.length + ' — using the ticket');
    } else {
      // (ticket not readable) the courses the caller sent
    // Non-CCTC: include current course (4 total); CCTC: current is being replaced, skip it
    if (!isCCTC && currentCourse && !_isNaVal(currentCourse)) courseLabels.push(currentCourse);
    if (confirmedCourses && confirmedCourses.length > 0) {
      confirmedCourses.forEach(function(c) { if (c && c.courseLabel && !_isNaVal(c.courseLabel)) courseLabels.push(c.courseLabel); });
    }
    if (courseLabels.length === 0) {
      // Fall back to HubSpot ticket data
      if (!ticketResult.rawProperties) { try { ticketResult.rawProperties = (fetchLatestMigrationTicket(jlid) || {}).rawProperties || null; } catch (fe) {} }
      var props = ticketResult.rawProperties || {};
      [props.future_course_1, props.future_course_2, props.future_course_3].forEach(function(raw) {
        if (!raw || _isNaVal(raw)) return;
        try { courseLabels.push(getCourseLabel(raw) || raw); } catch(e) { courseLabels.push(raw); }
      });
    }
    }
    if (courseLabels.length === 0) {
      Logger.log('[upskillNote] No future courses (all NA/blank) for ' + jlid + ' — skipping note');
      return;
    }

    // Check upskilling server-side (authoritative) — use wide-format loader
    var resolvedNew = newTeacherName;
    try { resolvedNew = resolveTeacherName(newTeacherName); } catch(e) {}
    var teacherLoadResult2 = {};
    try { teacherLoadResult2 = getTeacherSpecificLoad(resolvedNew, true); } catch(e) {}
    var teacherCourseList = (teacherLoadResult2 && teacherLoadResult2.success) ? (teacherLoadResult2.courses || []) : [];
    if (!teacherLoadResult2 || !teacherLoadResult2.success) {
      addNoteToHubSpotTicket(ticketId, '⚠️ Teacher Upskilling Check — could not run\n'
        + (currentCourse ? 'Current Course: ' + currentCourse + '\n' : '')
        + resolvedNew + ' was not found in the Teacher Courses sheet (the name may be spelled differently there), so nobody was told they need upskilling.\n'
        + 'Courses to check: ' + courseLabels.join(', '));
      Logger.log('[upskillNote] teacher not found in Teacher Courses: ' + resolvedNew + ' — wrote a could-not-check note instead of listing gaps');
      return;
    }

    var results = courseLabels.map(function(label) {
      var labelNorm = normalizeCourseNameForMatch(label);
      var matchedTc = null;
      teacherCourseList.some(function(tc) {
        if (normalizeCourseNameForMatch(tc.course) === labelNorm) { matchedTc = tc; return true; }
      });
      // display: sheet name from match, else alias map, else HubSpot label
      var displayLabel = matchedTc ? matchedTc.course : canonicalCourseName(label);
      var pct = matchedTc ? _upskillPct(matchedTc.proficiency) : 0;
      var tier = _upskillTier(pct);
      var pctText = matchedTc ? (String(matchedTc.proficiency || '').trim() || '0%') : 'Not onboarded';
      return { label: displayLabel, upskilled: tier === 'full', tier: tier, pct: pct, pctText: pctText };
    });

    // Resolve TP manager name for this teacher
    var tpManagerTag = 'Teacher Partner';
    try {
      var teacherList = getTeacherData();
      var resolvedLow = resolvedNew.toLowerCase().trim();
      var matchedTeacher = teacherList.filter(function(t) {
        return t.name && t.name.toLowerCase().trim() === resolvedLow;
      })[0];
      if (matchedTeacher && matchedTeacher.manager && matchedTeacher.manager.trim()) {
        tpManagerTag = matchedTeacher.manager.trim();
      }
    } catch(e) {
      Logger.log('[upskillNote] Could not resolve TP manager: ' + e.message);
    }

    var gapped = results.filter(function(r) { return !r.upskilled; });
    var currentCourseLine = currentCourse ? 'Current Course: ' + currentCourse + '\n' : '';
    var note;
    if (gapped.length === 0) {
      note = '✅ Teacher Upskilling Check\n'
        + currentCourseLine
        + resolvedNew + (noNextCourses ? ' is upskilled in the current course:\n' : ' is fully upskilled in all future courses:\n')
        + results.map(function(r) { return '• ' + r.label + ' — ' + r.pctText; }).join('\n')
        + (noNextCourses ? '\nNext courses: none on the ticket (NA).' : '')
        + '\n\nNo upskilling action required.';
    } else {
      var allList = results.map(function(r) { return (r.tier === 'full' ? '✓ ' : (r.tier === 'fast' ? '⏩ ' : '✗ ')) + r.label + ' — ' + r.pctText + (r.tier === 'full' ? ' (fully upskilled)' : (r.tier === 'fast' ? ' (fast track needed)' : ' (upskilling required)')); }).join('\n');
      note = '⚠️ Teacher Upskilling Gap — Action Required\n'
        + currentCourseLine
        + resolvedNew + ' needs upskilling:\n' + allList
        + (noNextCourses ? '\nNext courses: none on the ticket (NA).' : '')
        + '\n\nBands: 75%+ fully upskilled · 50-75% fast track needed · below 50% upskilling required.'
        + '\n\nFast track: ' + (gapped.filter(function(r) { return r.tier === 'fast'; }).map(function(r) { return r.label; }).join(', ') || 'none')
        + '\nUpskilling required: ' + (gapped.filter(function(r) { return r.tier === 'upskill'; }).map(function(r) { return r.label; }).join(', ') || 'none')
        + '\n\n@' + tpManagerTag + ' — please arrange upskilling before new sessions begin. Update the status in the TP Workspace (Upskilling started / done / not possible): ' + _tpwAppUrl();
    }

    addNoteToHubSpotTicket(ticketId, note);
    Logger.log('[upskillNote] Note written to ticket ' + ticketId + ' for ' + jlid);

    // Every course that is not fully upskilled becomes a request on the TP manager's dashboard (TPWorkspaceService.js).
    // Old behaviour logged one row per ticket with all courses in one cell; requests are now one row per teacher + course.
    if (gapped.length > 0) {
      try {
        var learnerNameForLog = (ticketResult.rawProperties && ticketResult.rawProperties.subject) || jlid;
        tpwCreateRequestsFromGaps({
          teacher: resolvedNew, manager: (tpManagerTag !== 'Teacher Partner' ? tpManagerTag : ''), jlid: jlid, learner: learnerNameForLog,
          gaps: gapped.map(function(r) { return { label: r.label, tier: r.tier, pct: r.pct }; })
        });
      } catch(logErr) {
        Logger.log('[upskillNote] TP request create failed: ' + logErr.message);
      }
    }
  } catch(e) {
    Logger.log('[checkAndWriteUpskillNote] Error: ' + e.message);
  }
}

function getTeacherAttritionReport(teacherName) {
  // 10-minute cache per teacher — HubSpot deal search, expensive
  var _tarCacheKey = 'teacherAttrition_' + String(teacherName || '').toLowerCase().replace(/\s+/g, '_');
  try {
    var _tarCached = CacheService.getScriptCache().get(_tarCacheKey);
    if (_tarCached) {
      Logger.log('[getTeacherAttritionReport] Cache hit for: ' + teacherName);
      return JSON.parse(_tarCached);
    }
  } catch(ce) {}

  var token     = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var searchUrl = 'https://api.hubapi.com/crm/v3/objects/deals/search';
  var PORTAL_ID = '7729491';

  var resolvedName = resolveTeacherName(teacherName);
  Logger.log('[getTeacherAttritionReport] "' + teacherName + '" → "' + resolvedName + '"');

  // current_teacher stores a HubSpot internal ID, not a name.
  // Look up the ID from Teacher HS values sheet first.
  var hsId = null;
  try {
    var teacherHsData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_HS_DATA);
    var resolvedLower = resolvedName.trim().toLowerCase();
    for (var hi = 1; hi < teacherHsData.length; hi++) {
      var rowName = String(teacherHsData[hi][2] || '').trim().toLowerCase();
      if (rowName === resolvedLower) {
        hsId = String(teacherHsData[hi][1] || '').trim();
        Logger.log('[getTeacherAttritionReport] Found HS ID: "' + hsId + '" for "' + resolvedName + '"');
        break;
      }
    }
    if (!hsId) Logger.log('[getTeacherAttritionReport] No HS ID for "' + resolvedName + '" — falling back to name');
  } catch (e) {
    Logger.log('[getTeacherAttritionReport] HS ID lookup error: ' + e.message);
  }

  // Use EQ on ID if found, else CONTAINS_TOKEN on name as fallback
  var teacherFilter = hsId
    ? { propertyName: 'current_teacher', operator: 'EQ',             value: hsId }
    : { propertyName: 'current_teacher', operator: 'CONTAINS_TOKEN', value: resolvedName };
 
  var requestBody = {
    filterGroups: [{
      filters: [
        teacherFilter,
        { propertyName: 'learner_status', operator: 'IN', values: ['Active Learner', 'Friendly Learner', 'VIP', 'Break & Return'] }
      ]
    }],
    limit: 100,
    properties: [
      'dealname', 'jetlearner_id', 'current_course', 'module_start_date',
      'learner_status', 'dealstage', 'amount', 'subscription_tenure',
      'deal_currency_code', 'payment_type', 'installment_type', 'subscription'
    ]
  };
 
  try {
    var response = monitoredFetch(searchUrl, {
      method:             'post',
      headers:            { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload:            JSON.stringify(requestBody),
      muteHttpExceptions: true
    });
 
    var data = JSON.parse(response.getContentText());
    if (!data.results) return { success: false, message: 'No students found.' };
 
    Logger.log('[getTeacherAttritionReport] Found ' + data.results.length + ' learners for "' + resolvedName + '"');
 
    var auditData = _getAppDataCachedSheetData(CONFIG.APP_DATA_SHEETS.AUDIT_LOG);
 
    var students = data.results.map(function(deal) {
      var jlid           = deal.properties.jetlearner_id;
      var amount         = safeParseHubspotNumber(deal.properties.amount);
      var tenure         = safeParseHubspotNumber(deal.properties.subscription_tenure);
      var currency       = deal.properties.deal_currency_code || 'EUR';
      var planName       = (deal.properties.subscription     || '').toLowerCase();
      var rawPaymentType = (deal.properties.payment_type     || '').toLowerCase();
      var rawInstType    = (deal.properties.installment_type || '').toLowerCase();
 
      Logger.log('[AttritionReport] JLID: ' + jlid + ' | ' + deal.properties.dealname + ' | payment_type: "' + deal.properties.payment_type + '" | tenure: ' + tenure + ' | amount: ' + amount + ' | currency: ' + currency);
 
      var isInstallment = rawPaymentType.includes('installment')
                       || rawPaymentType.includes('emi')
                       || rawPaymentType.includes('recurring')
                       || rawInstType.includes('installment')
                       || rawInstType.includes('emi')
                       || rawInstType.includes('monthly')
                       || rawInstType.includes('quarterly');
      var paymentTag = isInstallment ? 'Installment' : 'Upfront';
 
      var rate = getConversionRate(currency) || 1;
      var amountEur = (currency === 'EUR') ? amount : amount / rate;
      if (amountEur > 50000) amountEur = amount * rate;
      amountEur = Math.round(amountEur);
 
      // Deal value classification
      var dealValueLabel = 'Low Value', dealValueColor = '#b91c1c', dealValueBg = '#fee2e2';
      var setHigh    = function() { dealValueLabel = 'High Value'; dealValueColor = '#15803d'; dealValueBg = '#dcfce7'; };
      var setMid     = function() { dealValueLabel = 'Mid Value';  dealValueColor = '#b45309'; dealValueBg = '#fef3c7'; };
      var setUnknown = function() { dealValueLabel = 'Unknown';    dealValueColor = '#4a5568'; dealValueBg = '#e2e8f0'; };
 
      var applyTier = function(highFloor, midFloor) {
        if      (amountEur >= highFloor) setHigh();
        else if (amountEur >= midFloor)  setMid();
      };
      var applyPerMonthTier = function() {
        if (tenure <= 0) { setUnknown(); return; }
        var pmv = amountEur / tenure;
        if      (pmv >= 119) setHigh();
        else if (pmv >= 61)  setMid();
      };
 
      if (amountEur === 0 || tenure === 0)      setUnknown();
      else if (planName.includes('gcse'))        setHigh();
      else if (isInstallment)                    applyPerMonthTier();
      else if (tenure >= 36)                     setHigh();
      else if (tenure >= 24)                     applyTier(1400, 900);
      else if (tenure >= 12)                     applyTier(899,  600);
      else if (tenure >= 6)                      applyTier(499,  300);
      else if (tenure >= 3)                      applyTier(357,  183);
      else                                       applyPerMonthTier();
 
      // Migration history from audit log
      var recentMoves = 0, lastMoveDate = null, prevTeacher = 'N/A', moveReason = 'N/A';
      if (auditData && auditData.length > 1) {
        var now = new Date();
        var threeMonthsAgo = new Date(); threeMonthsAgo.setMonth(now.getMonth() - 3);
        auditData.forEach(function(row) {
          if (String(row[2]) === jlid && String(row[1]).includes('Migration')) {
            var d = parseSheetDate(row[0]);
            if (d && d > threeMonthsAgo) recentMoves++;
            if (d && (!lastMoveDate || d > lastMoveDate)) {
              lastMoveDate = d;
              prevTeacher  = row[4]  || 'Unknown';
              moveReason   = row[10] || 'Unspecified';
            }
          }
        });
      }
 
      return {
        name:             deal.properties.dealname,
        jlid:             jlid,
        course:           getCourseLabel(deal.properties.current_course),
        status:           deal.properties.learner_status,
        hubspotLink:      'https://app.hubspot.com/contacts/' + PORTAL_ID + '/deal/' + deal.id,
        dealValueLabel:   dealValueLabel,
        dealValueColor:   dealValueColor,
        dealValueBg:      dealValueBg,
        dealAmountLocal:  amount,
        dealAmountEur:    amountEur,
        dealCurrency:     currency,
        dealTenureMonths: tenure,
        paymentTag:       paymentTag,
        recentMoves:      recentMoves,
        lastMoveDate:     lastMoveDate ? lastMoveDate.toLocaleDateString('en-GB') : 'No Record',
        prevTeacher:      prevTeacher,
        moveReason:       moveReason
      };
    });
 
    students.sort(function(a, b) { return b.recentMoves - a.recentMoves; });
    var _tarResult = { success: true, students: students, teacher: resolvedName };
    try { CacheService.getScriptCache().put(_tarCacheKey, JSON.stringify(_tarResult), 600); } catch(ce) {}
    return _tarResult;

  } catch (e) {
    Logger.log('Error in getTeacherAttritionReport: ' + e.message);
    return { success: false, message: e.message };
  }
}



function getMigrationHistoryStatsByTeacher(teacherName) {
  var token     = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';
 
  var resolvedName = resolveTeacherName(teacherName);
  Logger.log('[getMigrationHistoryStatsByTeacher] "' + teacherName + '" → "' + resolvedName + '"');

  // current_teacher__t_ stores HS internal ID — look it up first
  var hsId = null;
  try {
    var teacherHsData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_HS_DATA);
    var resolvedLower = resolvedName.trim().toLowerCase();
    for (var hi = 1; hi < teacherHsData.length; hi++) {
      if (String(teacherHsData[hi][2] || '').trim().toLowerCase() === resolvedLower) {
        hsId = String(teacherHsData[hi][1] || '').trim();
        break;
      }
    }
  } catch(e) { Logger.log('[getMigrationHistoryStatsByTeacher] ID lookup error: ' + e.message); }

  var filterValue = hsId || resolvedName;
 
  var requestBody = {
    filterGroups: [{
      filters: [{ propertyName: 'current_teacher__t_', operator: 'EQ', value: filterValue }]
    }],
    properties: ['hs_pipeline_stage', 'createdate'],
    limit: 100
  };
 
  try {
    var response = monitoredFetch(searchUrl, {
      method:             'post',
      headers:            { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload:            JSON.stringify(requestBody),
      muteHttpExceptions: true
    });
    var data = JSON.parse(response.getContentText());
    return { total: data.total || 0 };
  } catch (e) {
    Logger.log('[getMigrationHistoryStatsByTeacher] Error: ' + e.message);
    return { total: 0 };
  }
}


function getActiveLearnersPerTeacher() {
  Logger.log('[HubSpot] getActiveLearnersPerTeacher started');

  // 15-minute cache — this is a paginated scan of ~2500+ deals, very expensive uncached
  const _alptCache = CacheService.getScriptCache();
  try {
    const _alptCached = _alptCache.get('activeLearnersPerTeacher');
    if (_alptCached) {
      Logger.log('[HubSpot] getActiveLearnersPerTeacher: cache hit');
      return JSON.parse(_alptCached);
    }
  } catch(ce) {}

  const token      = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const searchUrl  = 'https://api.hubapi.com/crm/v3/objects/deals/search';
  const counts     = {};
  const activeStatuses = ['Active Learner', 'Friendly Learner', 'VIP', 'Break & Return'];

  let after  = undefined;
  let page   = 0;
  const MAX_PAGES = 30;  // increased: 30×100 = 3000 max, covers ~2546 active learners

  try {
    do {
      const body = {
        filterGroups: [{
          filters: [{
            propertyName: 'learner_status',
            operator:     'IN',
            values:       activeStatuses
          }]
        }],
        properties: ['current_teacher', 'current_course'],
        limit: 100
      };
      if (after) body.after = after;

      const response = monitoredFetch(searchUrl, {
        method:           'post',
        headers:          { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload:          JSON.stringify(body),
        muteHttpExceptions: true
      });

      const data = JSON.parse(response.getContentText());
      if (!data.results) break;

      data.results.forEach(function(deal) {
        const rawTeacher = deal.properties.current_teacher || '';
        const course     = String(deal.properties.current_course || '').toLowerCase();
        const teacher    = getTeacherLabel(rawTeacher);
        if (!teacher) return;

        const teacherNorm = teacher.trim().toLowerCase().replace(/\s+/g, ' ');
        [teacher, teacherNorm].forEach(function(key) {
          if (!counts[key]) counts[key] = { total: 0, coding: 0, math: 0 };
          counts[key].total++;
          if (course.includes('math')) { counts[key].math++; }
          else                         { counts[key].coding++; }
        });
      });

      after = data.paging && data.paging.next ? data.paging.next.after : undefined;
      page++;

    } while (after && page < MAX_PAGES);

    Logger.log('[HubSpot] getActiveLearnersPerTeacher done. Teachers found: ' + Object.keys(counts).length);
    try { _alptCache.put('activeLearnersPerTeacher', JSON.stringify(counts), 900); } catch(ce) {}
    return counts;

  } catch (e) {
    Logger.log('[HubSpot] getActiveLearnersPerTeacher error: ' + e.message);
    return {};
  }
}

function getEscalatedTeachersLast90Days() {
  var token     = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';
  var MIGRATION_PIPELINE_ID = '66161281';
  var ESCALATION_REASONS = [
    'Teacher Performance Issue', 'Escalation On Teacher',
    'Escalation on Teacher', 'Escalation on Teacher Post Migration'
  ];
  var escalationMap = {}, after = undefined, page = 0, MAX_PAGES = 10;
  try {
    do {
      var requestBody = {
        filterGroups: [{ filters: [
          { propertyName: 'hs_pipeline',             operator: 'EQ', value: MIGRATION_PIPELINE_ID },
          { propertyName: 'reason_of_migration__t_', operator: 'IN', values: ESCALATION_REASONS }
        ]}],
        properties: ['current_teacher__t_', 'reason_of_migration__t_', 'createdate'],
        limit: 200, sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }]
      };
      if (after) requestBody.after = after;
      var response = monitoredFetch(searchUrl, {
        method: 'post',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(requestBody), muteHttpExceptions: true
      });
      var data = JSON.parse(response.getContentText());
      if (!data.results) { Logger.log('[getEscalatedTeachersLast90Days] No results page ' + page); break; }
      Logger.log('[getEscalatedTeachersLast90Days] Page ' + page + ': ' + data.results.length + ' tickets');
      data.results.forEach(function(ticket) {
        var rawTeacher    = ticket.properties.current_teacher__t_ || '';
        var teacherLabel  = getTeacherLabel(rawTeacher);
        var canonicalName = resolveTeacherName(teacherLabel);
        if (!canonicalName) return;
        var normalizedName = canonicalName.trim().toLowerCase().replace(/\s+/g, ' ');
        escalationMap[canonicalName]  = (escalationMap[canonicalName]  || 0) + 1;
        escalationMap[normalizedName] = (escalationMap[normalizedName] || 0) + 1;
        Logger.log('[getEscalatedTeachersLast90Days] +1 "' + canonicalName + '" id:' + rawTeacher);
      });
      after = data.paging && data.paging.next ? data.paging.next.after : undefined;
      page++;
    } while (after && page < MAX_PAGES);
    Logger.log('[getEscalatedTeachersLast90Days] Final map: ' + JSON.stringify(escalationMap));
    return escalationMap;
  } catch (e) {
    Logger.log('[getEscalatedTeachersLast90Days] Error: ' + e.message);
    return {};
  }
}

function getTeacherEscalationHistory(teacherName) {
  var _tescCacheKey = 'tchEscalation_' + String(teacherName || '').trim().toLowerCase().replace(/\s+/g, '_');
  try {
    var _tescCached = CacheService.getScriptCache().get(_tescCacheKey);
    if (_tescCached) { return JSON.parse(_tescCached); }
  } catch(ce) {}

  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';
  var MIGRATION_PIPELINE_ID = '66161281';
  var ESCALATION_REASONS = ['Escalation on Teacher','Escalation On Teacher','Teacher Performance Issue','Escalation on Teacher Post Migration'];
  var STAGE_LABELS = {
    '128913747':'Migration Triggered','128913748':'WIP','128913750':'WIP - TP Approval Pending',
    '128913752':'WIP - CLS Approval Pending','1030980247':'WIP - Rejected by CLS',
    '133755411':'WIP - Approved by CLS','1065336836':'Execution Pending',
    '128913749':'WIP - Pr Approval Pending','128913753':'Migration Completed'
  };
  var resolvedName = resolveTeacherName(teacherName);
  Logger.log('[getTeacherEscalationHistory] "' + teacherName + '" → "' + resolvedName + '"');
  var hsId = null;
  try {
    var teacherHsData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_HS_DATA);
    var resolvedLower = resolvedName.trim().toLowerCase();
    for (var hi = 1; hi < teacherHsData.length; hi++) {
      if (String(teacherHsData[hi][2] || '').trim().toLowerCase() === resolvedLower) {
        hsId = String(teacherHsData[hi][1] || '').trim();
        Logger.log('[getTeacherEscalationHistory] HS ID: "' + hsId + '"');
        break;
      }
    }
  } catch(e) { Logger.log('[getTeacherEscalationHistory] ID lookup error: ' + e.message); }

  var teacherFilter = hsId
    ? { propertyName: 'current_teacher__t_', operator: 'EQ', value: hsId }
    : { propertyName: 'current_teacher__t_', operator: 'EQ', value: resolvedName };

  var requestBody = {
    filterGroups: [{ filters: [
      { propertyName: 'hs_pipeline', operator: 'EQ', value: MIGRATION_PIPELINE_ID },
      teacherFilter
    ]}],
    properties: ['subject','current_teacher__t_','reason_of_migration__t_','createdate',
                 'migration_completed_date','hs_pipeline_stage','learner_full_name','learner_uid','hs_ticket_id'],
    limit: 200, sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }]
  };
  try {
    var response = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(requestBody), muteHttpExceptions: true
    });
    var data = JSON.parse(response.getContentText());
    if (!data.results) return { success: true, totalCount: 0, byReason: {}, tickets: [], lastEscalationDate: null };
    Logger.log('[getTeacherEscalationHistory] Total tickets: ' + data.results.length);
    var escalationTickets = data.results.filter(function(t) {
      var r = String(t.properties.reason_of_migration__t_ || '').trim();
      return ESCALATION_REASONS.some(function(c) { return r.toLowerCase() === c.toLowerCase(); });
    });
    var byReason = {}, tickets = [], lastEscalationDate = null;
    escalationTickets.forEach(function(ticket) {
      var props = ticket.properties;
      var reason = String(props.reason_of_migration__t_ || '').trim();
      var triggeredDate = ticket.createdAt ? new Date(ticket.createdAt) : (props.createdate ? new Date(props.createdate) : null);
      var completedDate = props.migration_completed_date ? new Date(props.migration_completed_date) : null;
      var stageId = String(props.hs_pipeline_stage || '').trim();
      var stageLabel = STAGE_LABELS[stageId] || ('Stage ' + stageId);
      var isCompleted = stageLabel === 'Migration Completed';
      var daysToResolve = (triggeredDate && completedDate && isCompleted)
        ? Math.round((completedDate - triggeredDate) / 86400000) : null;
      if (triggeredDate && (!lastEscalationDate || triggeredDate > lastEscalationDate)) lastEscalationDate = triggeredDate;
      byReason[reason] = (byReason[reason] || 0) + 1;
      tickets.push({
        ticketId: ticket.id || props.hs_ticket_id || 'N/A',
        ticketName: props.subject || 'N/A', learnerName: props.learner_full_name || 'N/A',
        learnerUid: props.learner_uid || 'N/A', reason: reason, stageId: stageId,
        status: stageLabel, isCompleted: isCompleted,
        triggeredDate: triggeredDate ? triggeredDate.toLocaleDateString('en-GB') : 'N/A',
        completedDate: completedDate ? completedDate.toLocaleDateString('en-GB') : 'N/A',
        daysToResolve: daysToResolve !== null ? daysToResolve : 'N/A'
      });
    });
    tickets.sort(function(a,b) {
      var da = a.triggeredDate!=='N/A'?new Date(a.triggeredDate.split('/').reverse().join('-')):new Date(0);
      var db = b.triggeredDate!=='N/A'?new Date(b.triggeredDate.split('/').reverse().join('-')):new Date(0);
      return db-da;
    });
    var _tescResult = { success:true, totalCount:escalationTickets.length, byReason:byReason, tickets:tickets,
             lastEscalationDate: lastEscalationDate ? lastEscalationDate.toLocaleDateString('en-GB') : null };
    try { CacheService.getScriptCache().put(_tescCacheKey, JSON.stringify(_tescResult), 900); } catch(ce) {}
    return _tescResult;
  } catch(e) {
    Logger.log('[getTeacherEscalationHistory] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}
// ── Fast accurate total active learner count from HubSpot ──────────────────
// Uses HubSpot's own total count field — no pagination needed, always accurate
// regardless of how many learners there are
function getTotalActiveLearnerCount() {
  const token      = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  const searchUrl  = 'https://api.hubapi.com/crm/v3/objects/deals/search';
  const activeStatuses = ['Active Learner', 'Friendly Learner', 'VIP', 'Break & Return'];
  try {
    const body = {
      filterGroups: [{ filters: [{ propertyName: 'learner_status', operator: 'IN', values: activeStatuses }] }],
      properties: ['hs_object_id'],
      limit: 1  // We only need the total count, not the actual records
    };
    const response = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const data = JSON.parse(response.getContentText());
    if (data.error) throw new Error(data.message || 'HubSpot error');
    const total = data.total || 0;
    Logger.log('[getTotalActiveLearnerCount] Total: ' + total);
    return { success: true, total: total };
  } catch (e) {
    Logger.log('[getTotalActiveLearnerCount] error: ' + e.message);
    return { success: false, total: 0 };
  }
}

function getNewDashboardData() {
  try {
    // --- CACHE CHECK (15 minute cache) ---
    const cache = CacheService.getScriptCache();
    const cached = cache.get('newDashboardData');
    if (cached) {
      Logger.log('[getNewDashboardData] Returning cached data.');
      return JSON.parse(cached);
    }

    // --- 1. Fetch Raw Data ---
    const today = new Date();
    const thisMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);
    const thirtyDaysAgo = new Date(); thirtyDaysAgo.setDate(today.getDate() - 30);
    const sixtyDaysAgo = new Date(); sixtyDaysAgo.setDate(today.getDate() - 60);

    const allTeachersData    = getActiveLearnersPerTeacher();
    const dealsThisMonth     = fetchDealsByOnboardingCompletionDate(
                                 thisMonthStart.toISOString().split('T')[0],
                                 today.toISOString().split('T')[0]
                               );
    // skipAI=true — Gemini call is not needed here, saves 2–5s per report call
    const migrationsLast30d  = getEnhancedMigrationReport({
                                 startDate: thirtyDaysAgo.toISOString().split('T')[0],
                                 endDate:   today.toISOString().split('T')[0],
                                 skipAI:    true
                               }).data;
    const migrationsPrev30d  = getEnhancedMigrationReport({
                                 startDate: sixtyDaysAgo.toISOString().split('T')[0],
                                 endDate:   thirtyDaysAgo.toISOString().split('T')[0],
                                 skipAI:    true
                               }).data;
    const activeLearnerCount = getTotalActiveLearnerCount().total;
    // Use calculateDashboardStats (sheet-only) instead of getDashboardStatistics (which fires
    // an extra HubSpot API call we don't need — activeLearnerCount already fetched above).
    const dashStats          = calculateDashboardStats();
    const onboardings        = dashStats.onboardings;

    // --- 2. Process Metrics ---

    // Revenue this month (converted to EUR)
    const newRevenueThisMonth = dealsThisMonth.reduce((sum, deal) => {
      const amount   = safeParseHubspotNumber(deal.properties.amount);
      const currency = deal.properties.deal_currency_code || 'EUR';
      const rate     = getConversionRate(currency) || 1;
      return sum + (currency === 'EUR' ? amount : amount / rate);
    }, 0);

    // Overloaded teachers (>20 learners)
    const teacherNames          = Object.keys(allTeachersData);
    const overloadedTeachersCount = teacherNames.filter(
      name => (allTeachersData[name].total || 0) > 20
    ).length;

    // Churn risk — use migration report's topUnstableLearners instead of
    // looping per-learner (avoids dozens of extra HubSpot calls)
    let highChurnRiskLearnersCount = 0;
    if (migrationsLast30d && migrationsLast30d.topUnstableLearners) {
      highChurnRiskLearnersCount = migrationsLast30d.topUnstableLearners.filter(
        l => (l.count || l.migrations || 0) >= 2
      ).length;
    }

    // Migration KPIs
    const migrationCount30d    = migrationsLast30d ? migrationsLast30d.kpis.totalMigrations.current : 0;
    const migrationCountPrev30d = migrationsPrev30d ? migrationsPrev30d.kpis.totalMigrations.current : 0;
    const migrationChange       = migrationCountPrev30d > 0
      ? ((migrationCount30d - migrationCountPrev30d) / migrationCountPrev30d) * 100
      : 0;

    const successRate30d     = migrationsLast30d
      ? (migrationsLast30d.kpis.successRate ? migrationsLast30d.kpis.successRate.current : 90)
      : 90;
    const successRatePrev30d = migrationsPrev30d
      ? (migrationsPrev30d.kpis.successRate ? migrationsPrev30d.kpis.successRate.current : 90)
      : 90;
    const successRateChange  = successRate30d - successRatePrev30d;

    // --- 3. Action Cards & Briefing ---
    const actionCards = [];

if (highChurnRiskLearnersCount > 0) {
  actionCards.push({
    type: 'risk', icon: 'fa-user-shield',
    title: `${highChurnRiskLearnersCount} High-Risk New Learners`,
    subtitle: 'Multiple system-initiated moves detected.',
    action: 'history'
  });
}
if (overloadedTeachersCount > 0) {
  actionCards.push({
    type: 'risk', icon: 'fa-fire-alt',
    title: `${overloadedTeachersCount} Overloaded Teachers`,
    subtitle: 'At risk of burnout. Review distribution.',
    action: 'load'
  });
}
if (migrationsLast30d && migrationsLast30d.topUnstableLearners && migrationsLast30d.topUnstableLearners.length > 0) {
  actionCards.push({
    type: 'info', icon: 'fa-retweet',
    title: 'Review Unstable Journeys',
    subtitle: `Investigate the top ${migrationsLast30d.topUnstableLearners.length} frequently moved learners.`,
    action: 'reports'
  });
}

    // --- 4. Assemble Payload ---
    const result = {
      success: true,
      data: {
        kpiData: {
          activeLearners: {
            value:  activeLearnerCount,
            trend:  [activeLearnerCount - onboardings.thisWeek, activeLearnerCount - 10, activeLearnerCount - 5, activeLearnerCount],
            change: onboardings.thisWeek
          },
          migrations: {
            value:  migrationCount30d,
            trend:  [25, 40, 30, migrationCount30d],
            change: Math.round(migrationChange)
          },
          revenue: {
            value:  newRevenueThisMonth,
            trend:  [15000, 12000, 18000, newRevenueThisMonth],
            change: ((newRevenueThisMonth - 17500) / 17500) * 100
          },
          successRate: {
            value:  Math.round(successRate30d),
            trend:  [95, 92, 94, Math.round(successRate30d)],
            change: Math.round(successRateChange)
          }
        },
        actionCards:      actionCards.slice(0, 3),
        // Bundled so frontend needs only ONE GAS call for entire dashboard
        recentActivities: dashStats.recentActivities || [],
        migrationReasons: (migrationsLast30d && migrationsLast30d.reasonBreakdown) ? migrationsLast30d.reasonBreakdown : []
      }
    };

    // --- 5. Cache for 15 minutes ---
    try {
      cache.put('newDashboardData', JSON.stringify(result), 900);
    } catch (cacheErr) {
      Logger.log('[getNewDashboardData] Cache write failed: ' + cacheErr.message);
    }

    return result;

  } catch (e) {
    Logger.log(`[getNewDashboardData] Error: ${e.message}\n${e.stack}`);
    return { success: false, message: e.message };
  }
}

function fetchPersonaSmartData(jlid) {
  Logger.log('[fetchPersonaSmartData] Logic start for JLID: ' + jlid);
  
  if (!jlid) return { success: false, message: 'JLID is required.' };
  
  // 1. Check Migration Pipeline first
  const ticketResult = fetchLatestMigrationTicket(jlid);
  
  // 2. Fetch Deal baseline
  const dealResult = fetchHubspotByJlid(jlid);
  if (!dealResult.success) return dealResult;
  
  const d = dealResult.data;
  let mode = "Onboarding"; // Default
  
  let contextData = {
    learnerName: d.learnerName || '',
    jlid: d.jlid || jlid,
    currentTeacher: d.currentTeacher || '',
    age: d.age || '',
    currentCourse: d.course || '',
    futureCourse1: "",
    futureCourse2: "",
    futureCourse3: "",
    sessionsPerWeek: d.sessionsPerWeek || "1 Session/week"
  };

  // 3. Logic: If active ticket exists, switch to Migration mode and override courses
  if (ticketResult.found) {
    mode = "Migration";
    contextData.currentCourse = ticketResult.ticketCourse || '';
    contextData.currentTeacher = ticketResult.oldTeacher || d.currentTeacher;
    contextData.migrationReason = ticketResult.reason || "";
    contextData.ticketId    = ticketResult.ticketId || '';
    contextData.ticketStage = (ticketResult.rawProperties || {}).hs_pipeline_stage || '';
    contextData.classDay  = ticketResult.classDay || '';   // ticket class times are saved in CET
    contextData.classTime = ticketResult.classTime || '';

    const props = ticketResult.rawProperties || {};
    contextData.futureCourse1 = getCourseLabel(props.future_course_1) || "";
    contextData.futureCourse2 = getCourseLabel(props.future_course_2) || "";
    contextData.futureCourse3 = getCourseLabel(props.future_course_3) || "";
  }

  // Best-guess IANA timezone — explicit deal timezone preferred, country fallback otherwise
  try {
    contextData.suggestedIana = _resolveIanaFromTimezoneOrCountry(d.timezone, d.country);
  } catch(tzErr) {
    contextData.suggestedIana = '';
  }

  // ── Current teacher upskill on next course ──────────────────────────────────
  // "Next course" = futureCourse1 when a migration ticket exists, else futureCourse1 from deal
  // This lets the caller decide whether migration is actually needed.
  try {
    var _ctName   = contextData.currentTeacher;
    var _nextCourse = contextData.futureCourse1 || '';
    if (_ctName && _nextCourse) {
      var _tcMap = getTeacherCourses();
      // Normalise for fuzzy matching
      function _normCourse(s) { return String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, ''); }
      var _normNext = _normCourse(_nextCourse);
      // Try exact teacher name first, then normalised
      var _courses = _tcMap[_ctName] || _tcMap[_ctName.trim()] || null;
      if (!_courses) {
        // fuzzy name match
        var _normCt = _ctName.trim().toLowerCase();
        Object.keys(_tcMap).forEach(function(k) {
          if (!_courses && k.trim().toLowerCase() === _normCt) _courses = _tcMap[k];
        });
      }
      if (_courses) {
        var _match = null;
        _courses.forEach(function(c) {
          if (!_match && _normCourse(c.course) === _normNext) _match = c;
        });
        if (!_match) {
          // partial fuzzy: both must share ≥60% of words longer than 3 chars
          _courses.forEach(function(c) {
            if (_match) return;
            var aw = _normNext.match(/[a-z]{4,}/g) || [];
            var bw = _normCourse(c.course).match(/[a-z]{4,}/g) || [];
            var shared = aw.filter(function(w) { return bw.indexOf(w) !== -1; }).length;
            if (shared >= Math.ceil(Math.min(aw.length, bw.length) * 0.6)) _match = c;
          });
        }
        contextData.currentTeacherNextCourseUpskill = _match
          ? (function() {
              var shown = _match.progress || _match.status || '';
              var pc = _upskillPct(shown);
              return { upskilled: _upskillTier(pc) === 'full', tier: _upskillTier(pc), course: _nextCourse, status: _match.status || '', progress: _match.progress || '' };
            })()
          : { upskilled: false, tier: 'upskill', course: _nextCourse };
      } else {
        contextData.currentTeacherNextCourseUpskill = { upskilled: false, course: _nextCourse, noData: true };
      }
    }
  } catch(upErr) {
    Logger.log('[fetchPersonaSmartData] upskill check error: ' + upErr.message);
  }

  return {
    success: true,
    mode: mode,
    data: contextData
  };
}


// ─────────────────────────────────────────────────────────────────────────────
// Teacher Replacement History
// Returns all migration tickets where this teacher was involved as
// "from" (learner left) or "to" (learner joined), newest first.
// ─────────────────────────────────────────────────────────────────────────────
// fromDate / toDate ('yyyy-MM-dd', both optional): only tickets created in that range are fetched from HubSpot, so a short range is also a faster one.
function getTeacherReplacementHistory(teacherName, fromDate, toDate) {
  try {
    if (!teacherName) return { success: false, message: 'Teacher name required.' };

    var _fromMs = null, _toMs = null;
    if (fromDate && /^\d{4}-\d{2}-\d{2}$/.test(String(fromDate))) _fromMs = new Date(fromDate + 'T00:00:00').getTime();
    if (toDate && /^\d{4}-\d{2}-\d{2}$/.test(String(toDate)))     _toMs   = new Date(toDate   + 'T23:59:59').getTime();
    var _trhCacheKey = 'tchRepHistory_' + String(teacherName || '').trim().toLowerCase().replace(/\s+/g, '_') + '_' + (fromDate || '') + '_' + (toDate || '');
    try {
      var _trhCached = CacheService.getScriptCache().get(_trhCacheKey);
      if (_trhCached) { return JSON.parse(_trhCached); }
    } catch(ce) {}

    var token      = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var PORTAL_ID  = '7729491';
    var PIPELINE   = '66161281';
    var EXCLUDED   = ['133821818', '153457301'];
    var headers    = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

    // Look up teacher HS internal ID from Teacher HS Values sheet
    var resolvedName = resolveTeacherName(teacherName);
    var hsId = null;
    try {
      var hsData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_HS_DATA);
      var nl = resolvedName.trim().toLowerCase();
      for (var i = 1; i < hsData.length; i++) {
        if (String(hsData[i][2] || '').trim().toLowerCase() === nl) {
          hsId = String(hsData[i][1] || '').trim();
          break;
        }
      }
    } catch(e) { Logger.log('[RepHistory] HS ID lookup error: ' + e.message); }

    var filterValue = hsId || resolvedName;
    Logger.log('[RepHistory] teacher="' + teacherName + '" → resolved="' + resolvedName + '" hsId="' + hsId + '"');

    var TICKET_PROPS = [
      'subject', 'createdate', 'reason_of_migration__t_',
      'new_teacher', 'current_teacher__t_', 'hs_pipeline_stage',
      'learner_uid', 'hs_ticket_id'
    ];

    function fetchTickets(filterProp) {
      var filters = [
        { propertyName: filterProp,    operator: 'EQ', value: filterValue },
        { propertyName: 'hs_pipeline', operator: 'EQ', value: PIPELINE }
      ];
      if (_fromMs !== null) filters.push({ propertyName: 'createdate', operator: 'GTE', value: String(_fromMs) });
      if (_toMs   !== null) filters.push({ propertyName: 'createdate', operator: 'LTE', value: String(_toMs) });
      var body = {
        filterGroups: [{ filters: filters }],
        properties: TICKET_PROPS,
        sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }],
        limit: 100
      };
      var res  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
        method: 'post', headers: headers,
        payload: JSON.stringify(body), muteHttpExceptions: true
      });
      var data = JSON.parse(res.getContentText());
      var rs = (data && data.results) ? data.results : [];
      if (rs.length >= 100) _trhTruncated = true;
      return rs;
    }

    var _trhTruncated = false;
    var leftTickets   = fetchTickets('current_teacher__t_'); // learner left this teacher
    var joinedTickets = fetchTickets('new_teacher');         // learner joined this teacher

    var IGNORE_KW = ['PRM', 'Renewal', 'Feedback', 'Review', 'Kit', 'Laptop', 'Device', 'Tab'];
    var STAGE_LABELS = {
      '128913747': 'Migration Triggered', '128913748': 'WIP',
      '128913750': 'WIP - TP Approval', '128913752': 'WIP - CLS Approval',
      '133755411': 'Approved by CLS',   '128913749': 'WIP - PR Approval',
      '128913753': 'Migration Completed'
    };

    function processTicket(t, direction) {
      var props   = t.properties || {};
      var stage   = String(props.hs_pipeline_stage || '').trim();
      if (EXCLUDED.indexOf(stage) !== -1) return null;
      var subject = String(props.subject || '').trim();
      if (IGNORE_KW.some(function(kw) { return subject.indexOf(kw) !== -1; })) return null;
      var reason  = String(props.reason_of_migration__t_ || '').trim();
      if (!reason && subject.indexOf('Migration') === -1) return null;

      var dateMs   = props.createdate ? new Date(props.createdate).getTime() : 0;
      var jlid     = String(props.learner_uid || '').trim();
      return {
        direction:   direction, // 'left' or 'joined'
        date:        props.createdate ? new Date(props.createdate).toISOString().split('T')[0] : '',
        dateMs:      dateMs,
        jlid:        jlid,
        learnerName: subject || jlid,
        reason:      reason || 'Unspecified',
        fromTeacher: getTeacherLabel(props.current_teacher__t_) || 'Unknown',
        toTeacher:   getTeacherLabel(props.new_teacher)         || 'Not assigned',
        stage:       STAGE_LABELS[stage] || stage || 'Unknown',
        hubspotLink: 'https://app.hubspot.com/contacts/' + PORTAL_ID + '/ticket/' + t.id
      };
    }

    var results = [];
    leftTickets.forEach(function(t) {
      var r = processTicket(t, 'left');
      if (r) results.push(r);
    });
    joinedTickets.forEach(function(t) {
      var r = processTicket(t, 'joined');
      if (r) {
        // Deduplicate: if same ticket already added as 'left' (edge case), skip
        var dup = results.some(function(x) {
          return x.jlid === r.jlid && x.date === r.date && x.direction !== r.direction;
        });
        if (!dup) results.push(r);
      }
    });

    // Sort newest first
    results.sort(function(a, b) { return b.dateMs - a.dateMs; });

    var leftCount   = results.filter(function(r) { return r.direction === 'left';   }).length;
    var joinedCount = results.filter(function(r) { return r.direction === 'joined'; }).length;

    var _trhResult = {
      success:     true,
      teacherName: teacherName,
      total:       results.length,
      leftCount:   leftCount,
      joinedCount: joinedCount,
      truncated:   _trhTruncated,
      fromDate:    fromDate || '',
      toDate:      toDate || '',
      history:     results
    };
    try { CacheService.getScriptCache().put(_trhCacheKey, JSON.stringify(_trhResult), 900); } catch(ce) {}
    return _trhResult;
  } catch(e) {
    Logger.log('[getTeacherReplacementHistory] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}


// ─────────────────────────────────────────────────────────────────────────────
// Stuck Migration Tracker
// Returns open HubSpot migration tickets that have been in a WIP stage
// for more than `thresholdDays` days (default 7).
// ─────────────────────────────────────────────────────────────────────────────
function getStuckMigrations(thresholdDays) {
  try {
    thresholdDays = thresholdDays || 7;
    var token     = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var PORTAL_ID = '7729491';
    var PIPELINE  = '66161281';
    var headers   = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

    // WIP stage IDs (not completed/cancelled)
    var WIP_STAGES = ['128913748','128913750','128913752','1030980247','133755411','128913749','1065336836'];
    var STAGE_LABELS = {
      '128913748': 'WIP',
      '128913750': 'WIP - TP Approval Pending',
      '128913752': 'WIP - CLS Approval Pending',
      '1030980247': 'WIP - Rejected by CLS',
      '133755411': 'WIP - Approved by CLS',
      '128913749': 'WIP - PR Approval Pending',
      '1065336836': 'Execution Pending'
    };

    var cutoffMs = Date.now() - thresholdDays * 86400000;
    var stuck    = [];

    // Fetch open tickets per WIP stage in one search
    var body = {
      filterGroups: [{ filters: [
        { propertyName: 'hs_pipeline',       operator: 'EQ', value: PIPELINE },
        { propertyName: 'hs_pipeline_stage', operator: 'IN', values: WIP_STAGES }
      ]}],
      properties: ['subject','createdate','hs_pipeline_stage','current_teacher__t_',
                   'new_teacher','reason_of_migration__t_','learner_uid'],
      sorts: [{ propertyName: 'createdate', direction: 'ASCENDING' }],
      limit: 100
    };
    var res  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
      method: 'post', headers: headers, payload: JSON.stringify(body), muteHttpExceptions: true
    });
    var data = JSON.parse(res.getContentText());
    var tickets = (data && data.results) ? data.results : [];

    tickets.forEach(function(t) {
      var props     = t.properties || {};
      var createdMs = props.createdate ? new Date(props.createdate).getTime() : 0;
      if (createdMs > cutoffMs) return; // not stuck yet
      var daysStuck = Math.floor((Date.now() - createdMs) / 86400000);
      stuck.push({
        ticketId:    t.id,
        hubspotLink: 'https://app.hubspot.com/contacts/' + PORTAL_ID + '/ticket/' + t.id,
        subject:     props.subject || 'Migration',
        jlid:        props.learner_uid || '',
        stage:       STAGE_LABELS[props.hs_pipeline_stage] || props.hs_pipeline_stage,
        fromTeacher: getTeacherLabel(props.current_teacher__t_) || 'Unknown',
        toTeacher:   getTeacherLabel(props.new_teacher)         || 'Not assigned',
        reason:      props.reason_of_migration__t_ || 'Unspecified',
        createdDate: props.createdate ? new Date(props.createdate).toISOString().split('T')[0] : '',
        daysStuck:   daysStuck
      });
    });

    // Sort by most stuck first
    stuck.sort(function(a, b) { return b.daysStuck - a.daysStuck; });

    return { success: true, count: stuck.length, tickets: stuck, threshold: thresholdDays };
  } catch(e) {
    Logger.log('[getStuckMigrations] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}


// ─────────────────────────────────────────────────────────────────────────────
// Migration Registry
// Returns all migration pipeline tickets for the Learner Migration Center page.
// ─────────────────────────────────────────────────────────────────────────────
function getMigrationRegistry() {
  try {
    var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var PORTAL   = '7729491';
    var PIPELINE = '66161281';
    var headers  = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

    var STAGE_LABELS = {
      '128913747':  'Migration Triggered',
      '128913748':  'WIP',
      '128913750':  'WIP - TP Approval Pending',
      '128913752':  'WIP - CLS Approval Pending',
      '1030980247': 'WIP - Rejected by CLS',
      '133755411':  'WIP - Approved by CLS',
      '1065336836': 'Execution Pending',
      '128913749':  'WIP - PR Approval Pending',
      '128913753':  'Migration Completed'
    };
    var COMPLETED_STAGE = '128913753';

    var body = {
      filterGroups: [{ filters: [
        { propertyName: 'hs_pipeline', operator: 'EQ', value: PIPELINE }
      ]}],
      properties: [
        'subject', 'createdate', 'hs_pipeline_stage',
        'current_teacher__t_', 'new_teacher',
        'reason_of_migration__t_', 'learner_uid',
        'current_course__t_', 'hs_date_entered_hs_pipeline_stage'
      ],
      sorts:  [{ propertyName: 'createdate', direction: 'DESCENDING' }],
      limit:  100
    };

    var res  = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
      method: 'post', headers: headers,
      payload: JSON.stringify(body), muteHttpExceptions: true
    });
    var data = JSON.parse(res.getContentText());
    var raw  = (data && data.results) ? data.results : [];

    var tickets = raw.map(function(t) {
      var props      = t.properties || {};
      var stageId    = props.hs_pipeline_stage || '';
      var createdMs  = t.createdAt ? new Date(t.createdAt).getTime() : 0;
      var stageMs    = props.hs_date_entered_hs_pipeline_stage
                       ? new Date(props.hs_date_entered_hs_pipeline_stage).getTime()
                       : createdMs;
      var daysInStage = Math.floor((Date.now() - stageMs) / 86400000);
      return {
        ticketId:    t.id,
        jlid:        props.learner_uid                           || '',
        learnerName: props.subject || props.learner_uid          || 'Unknown',
        fromTeacher: getTeacherLabel(props.current_teacher__t_)  || 'Unknown',
        toTeacher:   getTeacherLabel(props.new_teacher)          || 'Not assigned',
        course:      getCourseLabel(props.current_course__t_)    || '',
        reason:      props.reason_of_migration__t_               || 'Unspecified',
        stage:       stageId,
        stageLabel:  STAGE_LABELS[stageId] || stageId,
        createdDate: t.createdAt ? new Date(t.createdAt).toISOString().split('T')[0] : '',
        daysInStage: daysInStage,
        hubspotLink: 'https://app.hubspot.com/contacts/' + PORTAL + '/ticket/' + t.id
      };
    });

    var completed   = tickets.filter(function(t) { return t.stage === COMPLETED_STAGE; }).length;
    var pending     = tickets.length - completed;
    var successRate = tickets.length > 0 ? Math.round((completed / tickets.length) * 100) : 0;

    return {
      success: true,
      stats:   { total: tickets.length, pending: pending, completed: completed, successRate: successRate },
      tickets: tickets
    };
  } catch(e) {
    Logger.log('[getMigrationRegistry] Error: ' + e.message);
    return {
      success: false, message: e.message,
      stats:   { total: 0, pending: 0, completed: 0, successRate: 0 },
      tickets: []
    };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Migration Communications Status
// For all "Migration Completed" tickets this month, checks whether comms
// (parent WhatsApp, new teacher email, old teacher email) were sent via tool.
// Source of truth: Audit Log sheet (col B = 'Migration Process', col I = notes).
// ─────────────────────────────────────────────────────────────────────────────
function getMigrationCommsStatus() {
  try {
    var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var PORTAL   = '7729491';
    var PIPELINE = '66161281';
    var COMPLETED_STAGE = '128913753';
    var headers  = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

    // Current month start (UTC midnight)
    var now        = new Date();
    var monthStart = new Date(now.getFullYear(), now.getMonth(), 1).getTime();

    // ── 1. Fetch Migration Completed tickets ──────────────────────────────────
    var body = {
      filterGroups: [{ filters: [
        { propertyName: 'hs_pipeline',       operator: 'EQ', value: PIPELINE },
        { propertyName: 'hs_pipeline_stage', operator: 'EQ', value: COMPLETED_STAGE }
      ]}],
      properties: [
        'subject', 'createdate', 'hs_pipeline_stage',
        'current_teacher__t_', 'new_teacher',
        'reason_of_migration__t_', 'learner_uid', 'current_course__t_'
      ],
      sorts:  [{ propertyName: 'createdate', direction: 'DESCENDING' }],
      limit:  100
    };
    var res   = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
      method: 'post', headers: headers, payload: JSON.stringify(body), muteHttpExceptions: true
    });
    var data  = JSON.parse(res.getContentText());
    var allT  = (data && data.results) ? data.results : [];

    // Filter to current month only
    var tickets = allT.filter(function(t) {
      return t.createdAt && new Date(t.createdAt).getTime() >= monthStart;
    });

    // ── 2. Build comms map from Audit Log sheet ───────────────────────────────
    // Columns: A=Timestamp B=Action C=JLID D=Learner E=OldTeacher F=NewTeacher
    //          G=Course H=Status I=Notes ...
    var commsMap = {}; // jlid → { parentWA, newTeacherEmail, oldTeacherEmail, timestamp }
    try {
      var ss        = SpreadsheetApp.openById(
                        PropertiesService.getScriptProperties().getProperty('APP_DATA_SPREADSHEET_ID'));
      var auditSheet = ss.getSheetByName('Audit Log');
      if (auditSheet && auditSheet.getLastRow() > 1) {
        var rows = auditSheet.getDataRange().getValues();
        rows.forEach(function(row) {
          var action = String(row[1] || '');
          var jlid   = String(row[2] || '').trim();
          var notes  = String(row[8] || '');
          var ts     = row[0] ? new Date(row[0]).getTime() : 0;
          if (!jlid || action.indexOf('Migration') === -1) return;
          // Only consider entries from this month
          if (ts < monthStart) return;

          if (!commsMap[jlid] || ts > commsMap[jlid].timestamp) {
            commsMap[jlid] = {
              timestamp:      ts,
              parentWA:       notes.indexOf('WATI Sent')           > -1,
              newTeacherEmail:notes.indexOf('Teacher Email Sent')  > -1,
              oldTeacherEmail:notes.indexOf('Old Teacher Email Sent') > -1,
              teacherSkipped: notes.indexOf('Teacher Email Skipped') > -1,
              waSkipped:      notes.indexOf('WhatsApp Skipped')    > -1,
              rawNotes:       notes
            };
          }
        });
      }
    } catch(ae) {
      Logger.log('[getMigrationCommsStatus] Audit log error: ' + ae.message);
    }

    // ── 3. Build per-ticket result ────────────────────────────────────────────
    var result = tickets.map(function(t) {
      var props = t.properties || {};
      var jlid  = props.learner_uid || '';
      var comms = commsMap[jlid] || { parentWA: false, newTeacherEmail: false, oldTeacherEmail: false };

      // Status logic
      var toolUsed = !!commsMap[jlid];
      var allGood  = comms.parentWA && comms.newTeacherEmail;
      var status   = !toolUsed ? 'not_sent' :
                     allGood   ? 'complete' : 'partial';

      return {
        ticketId:       t.id,
        jlid:           jlid,
        learnerName:    props.subject || jlid || 'Unknown',
        fromTeacher:    getTeacherLabel(props.current_teacher__t_) || 'Unknown',
        toTeacher:      getTeacherLabel(props.new_teacher)         || 'Not assigned',
        course:         getCourseLabel(props.current_course__t_)   || '',
        reason:         props.reason_of_migration__t_              || 'Unspecified',
        completedDate:  t.createdAt ? new Date(t.createdAt).toISOString().split('T')[0] : '',
        comms:          comms,
        status:         status,
        hubspotLink:    'https://app.hubspot.com/contacts/' + PORTAL + '/ticket/' + t.id
      };
    });

    // Sort: not_sent first, partial second, complete last
    var ORDER = { not_sent: 0, partial: 1, complete: 2 };
    result.sort(function(a, b) { return (ORDER[a.status] || 0) - (ORDER[b.status] || 0); });

    var notSentCount  = result.filter(function(r) { return r.status === 'not_sent'; }).length;
    var partialCount  = result.filter(function(r) { return r.status === 'partial';  }).length;
    var completeCount = result.filter(function(r) { return r.status === 'complete'; }).length;

    return {
      success:      true,
      tickets:      result,
      notSentCount: notSentCount,
      partialCount: partialCount,
      completeCount:completeCount,
      total:        result.length
    };
  } catch(e) {
    Logger.log('[getMigrationCommsStatus] Error: ' + e.message);
    return { success: false, message: e.message, tickets: [], notSentCount: 0, partialCount: 0, completeCount: 0, total: 0 };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Notifications Aggregator
// Collects actionable alerts across all modules for the current user.
// ─────────────────────────────────────────────────────────────────────────────
function getNotifications(username) {
  try {
    var items = [];

    // 1. Stuck migrations (>7 days in WIP)
    try {
      var stuck = getStuckMigrations(7);
      if (stuck.success && stuck.count > 0) {
        items.push({
          type:     'stuck_migration',
          icon:     'fa-hourglass-half',
          color:    '#f59e0b',
          title:    stuck.count + ' stuck migration' + (stuck.count > 1 ? 's' : ''),
          body:     'In WIP for >7 days. Escalation needed.',
          action:   'openStuckMigrations',
          priority: 1
        });
      }
    } catch(e) {}

    // 2. New red flags (last 2 days) — from alert log
    try {
      var alertData = _getAppDataCachedSheetData(CONFIG.APP_DATA_SHEETS.ALERT_LOG);
      var cutoff2   = new Date(); cutoff2.setDate(cutoff2.getDate() - 2);
      var newAlerts = 0;
      if (alertData && alertData.length > 1) {
        alertData.slice(1).forEach(function(row) {
          var ts = row[7] ? new Date(row[7]) : null;
          if (ts && ts >= cutoff2) newAlerts++;
        });
      }
      if (newAlerts > 0) {
        items.push({
          type:     'red_flag',
          icon:     'fa-flag',
          color:    '#ef4444',
          title:    newAlerts + ' new red flag' + (newAlerts > 1 ? 's' : ''),
          body:     'Raised in the last 2 days across audit sheets.',
          action:   'openAuditCenter',
          priority: 0
        });
      }
    } catch(e) {}

    // 3. Overdue tasks (due date passed, status not Done)
    try {
      var taskData = _getAppDataCachedSheetData(CONFIG.APP_DATA_SHEETS.TASKS);
      var now      = new Date();
      var overdue  = 0;
      if (taskData && taskData.length > 1) {
        var th = taskData[0].map(function(h){ return String(h||'').trim().toLowerCase(); });
        var dueCol    = th.indexOf('due date');
        var statusCol = th.indexOf('status');
        var assignCol = th.indexOf('assigned to');
        if (dueCol !== -1 && statusCol !== -1) {
          taskData.slice(1).forEach(function(row) {
            var dueDate = row[dueCol] ? new Date(row[dueCol]) : null;
            var status  = String(row[statusCol] || '').trim().toLowerCase();
            var assignee = assignCol !== -1 ? String(row[assignCol]||'').trim().toLowerCase() : '';
            var isMyTask = !assignee || assignee === username.trim().toLowerCase();
            if (dueDate && dueDate < now && status !== 'done' && status !== 'completed' && isMyTask) overdue++;
          });
        }
      }
      if (overdue > 0) {
        items.push({
          type:     'overdue_task',
          icon:     'fa-exclamation-circle',
          color:    '#dc2626',
          title:    overdue + ' overdue task' + (overdue > 1 ? 's' : ''),
          body:     'Past due date. Review your task list.',
          action:   'openTasks',
          priority: 2
        });
      }
    } catch(e) {}

    // 4. Teachers due for audit (no audit in 30+ days) — quick count
    try {
      var tpDash = getTPManagerDashboard('');
      if (tpDash && tpDash.success) {
        var dueCount = (tpDash.teachers || []).filter(function(t){ return t.dueForAudit; }).length;
        if (dueCount > 0) {
          items.push({
            type:     'due_audit',
            icon:     'fa-clipboard-check',
            color:    '#6366f1',
            title:    dueCount + ' teacher' + (dueCount > 1 ? 's' : '') + ' due for audit',
            body:     'No audit recorded in the last 30 days.',
            action:   'openAuditCenter',
            priority: 3
          });
        }
      }
    } catch(e) {}

    // 5. Kit addresses received, order not yet placed (Kit Tracking pipeline)
    try {
      var kitSheet = _getKitSheet();
      var kitLast  = kitSheet.getLastRow();
      if (kitLast > 1) {
        var kitRows = kitSheet.getRange(2, 1, kitLast - 1, KIT_LAST_COL).getValues();
        var addrPending = 0;
        var reimbPending = 0;
        kitRows.forEach(function(r) {
          var addrStatus  = String(r[KIT_COL.ADDR_STATUS - 1]  || '').trim();
          var orderPlaced = String(r[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE';
          var refunded    = String(r[KIT_COL.REFUNDED - 1]     || '').trim().toUpperCase() === 'TRUE';
          if (addrStatus === 'Received' && !orderPlaced && !refunded) addrPending++;

          var isReimb    = String(r[KIT_COL.REIMBURSEMENT - 1]        || '').trim().toUpperCase() === 'TRUE';
          var reimbStatus = String(r[KIT_COL.REIMBURSEMENT_STATUS - 1] || '').trim();
          if (isReimb && reimbStatus === 'Pending') reimbPending++;
        });
        if (addrPending > 0) {
          items.push({
            type:     'kit_addr_received',
            icon:     'fa-box-open',
            color:    '#0d9488',
            title:    addrPending + ' kit address' + (addrPending > 1 ? 'es' : '') + ' verified',
            body:     'Ready to place order — waiting on you.',
            action:   'openKitTracking',
            priority: 1
          });
        }
        if (reimbPending > 0) {
          items.push({
            type:     'kit_reimbursement_pending',
            icon:     'fa-hand-holding-usd',
            color:    '#7c3aed',
            title:    reimbPending + ' reimbursement' + (reimbPending > 1 ? 's' : '') + ' pending',
            body:     'Parent purchased kit(s) — waiting on payback.',
            action:   'openKitTracking',
            priority: 2
          });
        }
      }
    } catch(e) { Logger.log('[getNotifications] kit addr error: ' + e.message); }

    items.sort(function(a, b) { return a.priority - b.priority; });

    return { success: true, count: items.length, items: items };
  } catch(e) {
    Logger.log('[getNotifications] Error: ' + e.message);
    return { success: false, count: 0, items: [] };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// TASK QUEUE
// Fetches open HubSpot tasks for Sourav (owner 61546090), enriches with
// associated deal JLID + learner name, and categorises for 1-click execution.
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Resolves the HubSpot owner ID for a given email via the Owners API.
 * Result cached in ScriptProperties for 12 hours to avoid repeated lookups.
 * Returns null if not found.
 */
function _resolveHubSpotOwnerIdByEmail(email, token) {
  var cacheKey = 'hs_owner_id_' + email.replace(/[^a-z0-9]/gi, '_');
  var cached = PropertiesService.getScriptProperties().getProperty(cacheKey);
  if (cached) { Logger.log('[_resolveOwner] cached id=' + cached); return cached; }

  try {
    var url = 'https://api.hubapi.com/crm/v3/owners?email=' + encodeURIComponent(email) + '&limit=1';
    var res = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) {
      var data = JSON.parse(res.getContentText());
      var owner = data.results && data.results[0];
      if (owner && owner.id) {
        PropertiesService.getScriptProperties().setProperty(cacheKey, String(owner.id));
        Logger.log('[_resolveOwner] resolved ' + email + ' → id=' + owner.id);
        return String(owner.id);
      }
    }
  } catch(e) { Logger.log('[_resolveOwner] err: ' + e.message); }
  return null;
}

/**
 * Returns all open HubSpot tasks assigned to the current user (looked up by email),
 * enriched with JLID + learner name from associated deals.
 */
function getMyHubSpotTasks() {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) return { success: false, error: 'No HubSpot API key' };

    var ownerId = '594932888'; // Sourav Pal — CRM owner ID (confirmed)

    // 1. Search open tasks for this owner
    var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tasks/search';
    var filters = [
      { propertyName: 'hs_task_status',      operator: 'NEQ', value: 'COMPLETED' },
      { propertyName: 'hubspot_owner_id',    operator: 'EQ',  value: ownerId }
    ];

    var body = {
      filterGroups: [{ filters: filters }],
      properties: [
        'hs_task_subject', 'hs_task_status', 'hs_task_type',
        'hs_timestamp', 'hs_task_body', 'hubspot_owner_id'
      ],
      sorts: [{ propertyName: 'hs_timestamp', direction: 'DESCENDING' }],
      limit: 100
    };

    var res = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });

    if (res.getResponseCode() !== 200) {
      return { success: false, error: 'HubSpot API error ' + res.getResponseCode() };
    }

    var data    = JSON.parse(res.getContentText());
    var results = data.results || [];
    Logger.log('[getMyHubSpotTasks] task count=' + results.length);

    // 2a. Batch-fetch deal associations for all task IDs
    var taskDealMap   = {}; // taskId -> dealId
    var taskTicketMap = {}; // taskId -> ticketId
    if (results.length) {
      var taskInputs = results.map(function(t) { return { id: t.id }; });

      // Deal associations
      try {
        var assocRes = monitoredFetch('https://api.hubapi.com/crm/v4/associations/tasks/deals/batch/read', {
          method: 'post',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: JSON.stringify({ inputs: taskInputs }),
          muteHttpExceptions: true
        });
        if (assocRes.getResponseCode() === 200) {
          (JSON.parse(assocRes.getContentText()).results || []).forEach(function(r) {
            if (r.from && r.to && r.to.length) taskDealMap[r.from.id] = String(r.to[0].toObjectId || r.to[0].id);
          });
        }
        Logger.log('[getMyHubSpotTasks] task->deal map size=' + Object.keys(taskDealMap).length);
      } catch(ae) { Logger.log('[getMyHubSpotTasks] deal assoc err: ' + ae.message); }

      // 2b. Ticket associations
      try {
        var tickAssocRes = monitoredFetch('https://api.hubapi.com/crm/v4/associations/tasks/tickets/batch/read', {
          method: 'post',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: JSON.stringify({ inputs: taskInputs }),
          muteHttpExceptions: true
        });
        if (tickAssocRes.getResponseCode() === 200) {
          (JSON.parse(tickAssocRes.getContentText()).results || []).forEach(function(r) {
            if (r.from && r.to && r.to.length) taskTicketMap[r.from.id] = String(r.to[0].toObjectId || r.to[0].id);
          });
        }
        Logger.log('[getMyHubSpotTasks] task->ticket map size=' + Object.keys(taskTicketMap).length);
      } catch(te) { Logger.log('[getMyHubSpotTasks] ticket assoc err: ' + te.message); }
    }

    // 3. Batch-fetch deals to get JLID + learner name
    var dealMap = {};
    var dealIdSet = {};
    Object.keys(taskDealMap).forEach(function(k) { dealIdSet[taskDealMap[k]] = true; });
    var dealIds = Object.keys(dealIdSet);

    if (dealIds.length) {
      try {
        var batchRes = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/batch/read', {
          method: 'post',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: JSON.stringify({ inputs: dealIds.map(function(id) { return { id: id }; }), properties: ['jetlearner_id', 'dealname'] }),
          muteHttpExceptions: true
        });
        if (batchRes.getResponseCode() === 200) {
          (JSON.parse(batchRes.getContentText()).results || []).forEach(function(d) {
            dealMap[d.id] = { jlid: d.properties.jetlearner_id || '', learnerName: d.properties.dealname || '' };
          });
        }
      } catch(be) { Logger.log('[getMyHubSpotTasks] deal batch err: ' + be.message); }
    }

    // 3b. Batch-fetch tickets to get subject/name
    var ticketMap = {};
    var ticketIdSet = {};
    Object.keys(taskTicketMap).forEach(function(k) { ticketIdSet[taskTicketMap[k]] = true; });
    var ticketIds = Object.keys(ticketIdSet);

    if (ticketIds.length) {
      try {
        var tBatchRes = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/batch/read', {
          method: 'post',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: JSON.stringify({ inputs: ticketIds.map(function(id) { return { id: id }; }), properties: ['subject', 'hs_ticket_id'] }),
          muteHttpExceptions: true
        });
        if (tBatchRes.getResponseCode() === 200) {
          (JSON.parse(tBatchRes.getContentText()).results || []).forEach(function(tk) {
            ticketMap[tk.id] = { subject: tk.properties.subject || ('Ticket #' + tk.id), ticketId: tk.id };
          });
        }
      } catch(tbe) { Logger.log('[getMyHubSpotTasks] ticket batch err: ' + tbe.message); }
    }

    // 4. Build enriched task list
    var now   = new Date();
    var tasks = results.map(function(t) {
      var props    = t.properties || {};
      var subject  = (props.hs_task_subject || '').trim();
      var dueRaw   = props.hs_timestamp || '';
      var dueDate  = dueRaw ? new Date(dueRaw) : null;
      var overdue  = dueDate && dueDate < now;
      var isToday  = dueDate && dueDate.toDateString() === now.toDateString();

      var jlid = '', learnerName = '', dealName = '';
      var dealId = taskDealMap[t.id];
      if (dealId && dealMap[dealId]) {
        jlid        = dealMap[dealId].jlid;
        learnerName = dealMap[dealId].learnerName;
        dealName    = dealMap[dealId].learnerName; // dealname IS learner name in this CRM
      }

      var ticketId = '', ticketName = '';
      var tId = taskTicketMap[t.id];
      if (tId && ticketMap[tId]) {
        ticketId   = ticketMap[tId].ticketId;
        ticketName = ticketMap[tId].subject;
      }

      return {
        taskId:      t.id,
        subject:     subject,
        status:      props.hs_task_status || '',
        type:        props.hs_task_type   || 'TODO',
        dueDate:     dueRaw,
        dueDateFmt:  dueDate ? _fmtTaskDate(dueDate) : '—',
        overdue:     overdue && !isToday,
        dueToday:    isToday,
        jlid:        jlid,
        learnerName: learnerName,
        dealId:      dealId    || '',
        dealName:    dealName,
        ticketId:    ticketId,
        ticketName:  ticketName,
        category:    _categoriseTask(subject)
      };
    });

    // Sort: overdue first, then today, then future
    tasks.sort(function(a, b) {
      var wa = a.overdue ? 0 : (a.dueToday ? 1 : 2);
      var wb = b.overdue ? 0 : (b.dueToday ? 1 : 2);
      if (wa !== wb) return wa - wb;
      return (a.dueDate || '').localeCompare(b.dueDate || '');
    });

    return { success: true, tasks: tasks, total: tasks.length };

  } catch(e) {
    Logger.log('[getMyHubSpotTasks] Error: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Mark a HubSpot task as COMPLETED.
 */
function completeHubSpotTask(taskId) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var res = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks/' + taskId, {
      method: 'patch',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { hs_task_status: 'COMPLETED' } }),
      muteHttpExceptions: true
    });
    return { success: res.getResponseCode() === 200 };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

/**
 * Full task detail: properties + associated notes (comments).
 */
function getTaskDetails(taskId) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var base  = 'https://api.hubapi.com';

    // 1. Task properties
    var taskRes = UrlFetchApp.fetch(
      base + '/crm/v3/objects/tasks/' + taskId +
      '?properties=hs_task_subject,hs_task_status,hs_task_type,hs_timestamp,hs_task_body,hubspot_owner_id,hs_task_priority,hs_queue_membership_ids',
      { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (taskRes.getResponseCode() !== 200) return { success: false, error: 'Task fetch failed ' + taskRes.getResponseCode() };
    var task = JSON.parse(taskRes.getContentText());
    var props = task.properties || {};

    // 2. Associated notes (comments)
    var comments = [];
    try {
      var assocRes = UrlFetchApp.fetch(
        base + '/crm/v4/objects/tasks/' + taskId + '/associations/notes',
        { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
      );
      if (assocRes.getResponseCode() === 200) {
        var noteIds = (JSON.parse(assocRes.getContentText()).results || []).map(function(r) { return r.toObjectId || r.id; });
        if (noteIds.length) {
          var noteBatch = UrlFetchApp.fetch(base + '/crm/v3/objects/notes/batch/read', {
            method: 'post',
            headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
            payload: JSON.stringify({ inputs: noteIds.map(function(id){ return {id:id}; }), properties: ['hs_note_body','hs_createdate','hubspot_owner_id'] }),
            muteHttpExceptions: true
          });
          if (noteBatch.getResponseCode() === 200) {
            comments = (JSON.parse(noteBatch.getContentText()).results || [])
              .sort(function(a,b){ return (a.properties.hs_createdate||'').localeCompare(b.properties.hs_createdate||''); })
              .map(function(n) {
                return {
                  noteId:    n.id,
                  body:      (n.properties.hs_note_body || '').replace(/<[^>]+>/g,' ').trim(),
                  createdAt: n.properties.hs_createdate || ''
                };
              });
          }
        }
      }
    } catch(ce) { Logger.log('[getTaskDetails] notes err: ' + ce.message); }

    return {
      success:   true,
      taskId:    taskId,
      subject:   props.hs_task_subject  || '',
      body:      (props.hs_task_body    || '').replace(/<[^>]+>/g,' ').trim(),
      status:    props.hs_task_status   || '',
      type:      props.hs_task_type     || 'TODO',
      priority:  props.hs_task_priority || 'NONE',
      dueDate:   props.hs_timestamp     || '',
      comments:  comments
    };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

/**
 * Add a comment (note) to a task.
 */
function addTaskComment(taskId, commentText) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var base  = 'https://api.hubapi.com';

    // 1. Create note
    var noteRes = UrlFetchApp.fetch(base + '/crm/v3/objects/notes', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: {
        hs_note_body:  commentText,
        hs_timestamp:  String(Date.now()),
        hubspot_owner_id: '594932888'
      }}),
      muteHttpExceptions: true
    });
    if (noteRes.getResponseCode() !== 201) return { success: false, error: 'Note create failed ' + noteRes.getResponseCode() };
    var noteId = JSON.parse(noteRes.getContentText()).id;

    // 2. Associate note → task
    UrlFetchApp.fetch(base + '/crm/v4/associations/notes/tasks/batch/create', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ inputs: [{ from: { id: noteId }, to: { id: taskId } }] }),
      muteHttpExceptions: true
    });

    return { success: true, noteId: noteId, createdAt: new Date().toISOString(), body: commentText };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

/**
 * Update task properties (due date, notes body, etc.)
 */
function updateTaskProperties(taskId, propsToUpdate) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var res = UrlFetchApp.fetch('https://api.hubapi.com/crm/v3/objects/tasks/' + taskId, {
      method: 'patch',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: propsToUpdate }),
      muteHttpExceptions: true
    });
    return { success: res.getResponseCode() === 200 };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

/** Classify task by subject line pattern → drives action button in UI */
function _categoriseTask(subject) {
  var s = subject.toLowerCase();
  if (s.indexOf('installation email') !== -1 || s.indexOf('install email') !== -1) return 'installation_email';
  if (s.indexOf('material requirement') !== -1)  return 'material_email';
  if (s.indexOf('credentials') !== -1)            return 'credentials';
  if (s.indexOf('certificate') !== -1)            return 'certificate';
  if (s.indexOf('afa') !== -1)                    return 'afa';
  if (s.indexOf('send kit') !== -1)               return 'kit';
  if (s.indexOf('execute the migration') !== -1 ||
      s.indexOf('execute migration') !== -1)      return 'migration';
  return 'manual';
}

function _fmtTaskDate(d) {
  var months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  return d.getDate() + ' ' + months[d.getMonth()] + ' ' + d.getFullYear();
}



// ── Teacher Portal: fetch CCTC migrations for a given teacher ────────────────
function getTeacherCctcMigrations(teacherName) {
  if (!teacherName) return { success: false, message: 'Teacher name required', tickets: [] };
  var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';

  var STAGE_LABELS = {
    '128913747': 'Migration Triggered',
    '128913748': 'In Progress',
    '128913750': 'TP Approval Pending',
    '128913752': 'CLS Approval Pending',
    '1030980247': 'Rejected by CLS',
    '133755411': 'Approved by CLS',
    '1065336836': 'Execution Pending',
    '128913749': 'Parent Approval Pending',
    '128913753': 'Migration Completed'
  };

  var STAGE_STATUS = {
    '128913747': 'pending', '128913748': 'active',
    '128913750': 'waiting', '128913752': 'waiting',
    '1030980247': 'rejected', '133755411': 'approved',
    '1065336836': 'executing', '128913749': 'waiting',
    '128913753': 'completed'
  };

  // Resolve teacher name to HubSpot internal ID (may be null if not in sheet)
  var hsId = (typeof getTeacherHsId === 'function') ? getTeacherHsId(teacherName) : null;

  // Build filter: search by internal ID if available, else by display name.
  // Use two filterGroups (OR) to catch tickets stored either way.
  var filterGroups = [];
  if (hsId) {
    filterGroups.push({ filters: [
      { propertyName: 'hs_pipeline',       operator: 'EQ',     value: '66161281' },
      { propertyName: 'new_teacher',        operator: 'EQ',     value: hsId },
      { propertyName: 'hs_pipeline_stage', operator: 'NOT_IN', values: ['133821818','153457301'] }
    ]});
  }
  // Always add display-name filter group as fallback
  filterGroups.push({ filters: [
    { propertyName: 'hs_pipeline',       operator: 'EQ',     value: '66161281' },
    { propertyName: 'new_teacher',        operator: 'EQ',     value: teacherName },
    { propertyName: 'hs_pipeline_stage', operator: 'NOT_IN', values: ['133821818','153457301'] }
  ]});

  var requestBody = {
    filterGroups: filterGroups,
    properties: ['subject','learner_uid','reason_of_migration__t_','hs_pipeline_stage','createdate','learner_full_name'],
    sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }],
    limit: 100
  };

  try {
    var resp = monitoredFetch(searchUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return { success: false, message: 'HubSpot error', tickets: [] };
    var data    = JSON.parse(resp.getContentText());
    var results = (data.results || []);

    // Filter CCTC client-side (reason contains "course change")
    var cctc = results.filter(function(t) {
      var r = (t.properties.reason_of_migration__t_ || '').toLowerCase();
      return r.indexOf('course change') !== -1 || r.indexOf('cctc') !== -1;
    });

    var now = new Date().getTime();
    var tickets = cctc.map(function(t) {
      var p     = t.properties || {};
      var stage = p.hs_pipeline_stage || '';
      var created = t.createdAt ? new Date(t.createdAt).getTime() : 0;
      var daysAgo = created ? Math.floor((now - created) / 86400000) : null;
      var learner = p.learner_full_name || p.subject || 'Unknown Learner';
      return {
        id:          t.id,
        learner:     learner,
        jlid:        p.learner_uid || '',
        stage:       stage,
        stageLabel:  STAGE_LABELS[stage] || 'Unknown Stage',
        stageStatus: STAGE_STATUS[stage] || 'pending',
        daysAgo:     daysAgo,
        isCompleted: stage === '128913753'
      };
    });

    return { success: true, teacherName: teacherName, tickets: tickets };
  } catch(e) {
    Logger.log('[getTeacherCctcMigrations] Error: ' + e.message);
    return { success: false, message: e.message, tickets: [] };
  }
}

// ── Teacher Portal: resolve JetLearn email → teacher identity ────────────────
// Looks up the Email Address column in the Teacher Data sheet (MIGRATION_SHEET_ID).
// Column layout: Teacher ID | Teacher Name | Gender | Status | ... | Email Address (col I = idx 8) | ...
function resolveTeacherByEmail(email) {
  try {
    if (!email) return { success: false, message: 'Email required' };
    var lower = email.toLowerCase().trim();
    if (!lower) return { success: false, message: 'Email required' };

    var ss    = SpreadsheetApp.openById(CONFIG.MIGRATION_SHEET_ID);
    var sheet = ss.getSheetByName(CONFIG.SHEETS.TEACHER_DATA);
    if (!sheet) return { success: false, message: 'Teacher Data sheet not found' };

    // Sheet starts at row 2 per CONFIG.RANGES (A2:L), but getDataRange includes row 1 (header)
    var data = sheet.getDataRange().getValues();
    if (!data || data.length < 2) return { success: false, message: 'No teacher data' };

    // Detect column indices from header row
    var hdr       = data[0].map(function(h) { return String(h).trim().toLowerCase(); });
    var idxEmail  = hdr.indexOf('email address');
    var idxName   = hdr.indexOf('teacher name');
    var idxStatus = hdr.indexOf('status');
    var idxId     = hdr.indexOf('teacher id');

    if (idxEmail < 0) return { success: false, message: 'Email Address column not found in Teacher Data' };
    if (idxName  < 0) return { success: false, message: 'Teacher Name column not found in Teacher Data' };

    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][idxEmail] || '').trim().toLowerCase();
      if (!rowEmail || rowEmail !== lower) continue;

      var name    = String(data[i][idxName]   || '').trim();
      var status  = idxStatus >= 0 ? String(data[i][idxStatus] || '').trim() : '';
      var tid     = idxId     >= 0 ? String(data[i][idxId]     || '').trim() : '';
      var isActive = status.toLowerCase() === 'active';

      if (!isActive) {
        return { success: false, message: 'Your account is not active. Contact your manager.' };
      }

      return { success: true, name: name, teacherId: tid, isActive: true };
    }

    return { success: false, message: 'Email not recognized as an active JetLearn teacher' };
  } catch(e) {
    Logger.log('[resolveTeacherByEmail] ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Teacher Portal: full dashboard — active learners + CCTC migration status ─
function getTeacherDashboard(teacherName) {
  if (!teacherName) return { success: false, message: 'Teacher name required', learners: [] };
  try {
    var token      = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var searchUrl  = 'https://api.hubapi.com/crm/v3/objects/deals/search';
    var hsId       = (typeof getTeacherHsId === 'function') ? getTeacherHsId(teacherName) : null;
    var ACTIVE_STATUSES = ['Active Learner', 'Friendly Learner', 'VIP', 'Break & Return'];

    // Build teacher filter — try internal ID first, fall back to display name
    var teacherFilters = [];
    if (hsId) teacherFilters.push({ propertyName: 'current_teacher', operator: 'EQ', value: hsId });
    teacherFilters.push({ propertyName: 'current_teacher', operator: 'EQ', value: teacherName });

    var allDeals = [];
    var after    = undefined;
    var maxPages = 10;
    for (var page = 0; page < maxPages; page++) {
      var body = {
        filterGroups: teacherFilters.map(function(f) {
          return { filters: [f, { propertyName: 'learner_status', operator: 'IN', values: ACTIVE_STATUSES }] };
        }),
        properties: [
          'dealname','jetlearner_id','current_course','learner_status',
          'current_teacher','class_timings','regular_class_day','frequency_of_classes',
          'classes_completed','total_classes_committed_through_learner_s_journey',
          'module_start_date','module_end_date'
        ],
        sorts: [{ propertyName: 'dealname', direction: 'ASCENDING' }],
        limit: 100
      };
      if (after) body.after = after;

      var resp = monitoredFetch(searchUrl, {
        method: 'post',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(body),
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) break;
      var parsed = JSON.parse(resp.getContentText());
      var results = parsed.results || [];
      allDeals = allDeals.concat(results);
      if (parsed.paging && parsed.paging.next && parsed.paging.next.after) {
        after = parsed.paging.next.after;
      } else {
        break;
      }
    }

    // Deduplicate by deal ID (two filterGroups can return same deal twice)
    var seen = {};
    allDeals = allDeals.filter(function(d) {
      if (seen[d.id]) return false;
      seen[d.id] = true;
      return true;
    });

    // Fetch CCTC tickets for this teacher (active only)
    var cctcResult = getTeacherCctcMigrations(teacherName);
    var cctcByJlid = {};
    if (cctcResult.success) {
      cctcResult.tickets.forEach(function(t) {
        if (t.jlid && !t.isCompleted) cctcByJlid[t.jlid] = t;
      });
    }

    var learners = allDeals.map(function(deal) {
      var p    = deal.properties || {};
      var jlid = p.jetlearner_id || '';

      // Class progress
      var done  = parseInt(p.classes_completed || '0', 10) || 0;
      var total = parseInt(p.total_classes_committed_through_learner_s_journey || '0', 10) || 0;

      // Course label
      var course = p.current_course ? (getCourseLabel(p.current_course) || p.current_course) : '';

      // CCTC migration if any
      var migration = cctcByJlid[jlid] || null;

      return {
        name:     (p.dealname || 'Unknown').trim(),
        jlid:     jlid,
        status:   p.learner_status || '',
        course:   course,
        schedule: [p.regular_class_day, p.class_timings].filter(Boolean).join(' · '),
        classesDone:  done,
        classesTotal: total,
        migration: migration ? {
          ticketId:    migration.id,
          stage:       migration.stage,
          stageLabel:  migration.stageLabel,
          stageStatus: migration.stageStatus,
          daysAgo:     migration.daysAgo
        } : null
      };
    });

    return { success: true, teacherName: teacherName, learners: learners };
  } catch(e) {
    Logger.log('[getTeacherDashboard] ' + e.message);
    return { success: false, message: e.message, learners: [] };
  }
}

// ── Admin Portal: all active CCTC migrations across all teachers ──────────────
function getAdminMigrationDashboard() {
  try {
    var token     = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var searchUrl = 'https://api.hubapi.com/crm/v3/objects/tickets/search';

    var STAGE_LABELS = {
      '128913747': 'Migration Triggered', '128913748': 'In Progress',
      '128913750': 'TP Approval Pending', '128913752': 'CLS Approval Pending',
      '1030980247': 'Rejected by CLS',   '133755411': 'Approved by CLS',
      '1065336836': 'Execution Pending',  '128913749': 'Parent Approval Pending',
      '128913753': 'Migration Completed'
    };
    var STAGE_STATUS = {
      '128913747': 'pending', '128913748': 'active',
      '128913750': 'waiting', '128913752': 'waiting',
      '1030980247': 'rejected', '133755411': 'approved',
      '1065336836': 'executing', '128913749': 'waiting',
      '128913753': 'completed'
    };
    var CANCELLED = ['133821818', '153457301'];

    var allTickets = [];
    var after = undefined;
    for (var page = 0; page < 10; page++) {
      var body = {
        filterGroups: [{ filters: [
          { propertyName: 'hs_pipeline',       operator: 'EQ',     value: '66161281' },
          { propertyName: 'hs_pipeline_stage', operator: 'NOT_IN', values: CANCELLED }
        ]}],
        properties: ['subject','learner_uid','learner_full_name','reason_of_migration__t_',
                     'hs_pipeline_stage','createdate','new_teacher','current_teacher__t_'],
        sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }],
        limit: 100
      };
      if (after) body.after = after;

      var resp = monitoredFetch(searchUrl, {
        method: 'post',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(body), muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) break;
      var parsed  = JSON.parse(resp.getContentText());
      allTickets  = allTickets.concat(parsed.results || []);
      if (parsed.paging && parsed.paging.next && parsed.paging.next.after) {
        after = parsed.paging.next.after;
      } else { break; }
    }

    // Filter CCTC client-side
    var now   = new Date().getTime();
    var cctc  = allTickets.filter(function(t) {
      var r = (t.properties.reason_of_migration__t_ || '').toLowerCase();
      return r.indexOf('course change') !== -1 || r.indexOf('cctc') !== -1;
    });

    // Stage counts
    var stageCounts = {};
    Object.keys(STAGE_LABELS).forEach(function(k) { stageCounts[k] = 0; });

    var tickets = cctc.map(function(t) {
      var p       = t.properties || {};
      var stage   = p.hs_pipeline_stage || '';
      var created = t.createdAt ? new Date(t.createdAt).getTime() : 0;
      var daysAgo = created ? Math.floor((now - created) / 86400000) : null;
      stageCounts[stage] = (stageCounts[stage] || 0) + 1;

      var newTeacher = p.new_teacher ? (getTeacherLabel(p.new_teacher) || p.new_teacher) : '';
      var oldTeacher = p.current_teacher__t_ ? (getTeacherLabel(p.current_teacher__t_) || p.current_teacher__t_) : '';
      var learner    = p.learner_full_name || p.subject || 'Unknown';

      return {
        id:          t.id,
        learner:     learner,
        jlid:        p.learner_uid || '',
        stage:       stage,
        stageLabel:  STAGE_LABELS[stage] || 'Unknown',
        stageStatus: STAGE_STATUS[stage] || 'pending',
        daysAgo:     daysAgo,
        isCompleted: stage === '128913753',
        newTeacher:  newTeacher,
        oldTeacher:  oldTeacher,
        reason:      p.reason_of_migration__t_ || ''
      };
    });

    // Stats
    var active    = tickets.filter(function(t) { return !t.isCompleted; });
    var completed = tickets.filter(function(t) { return t.isCompleted; });

    return {
      success: true,
      stats: {
        total:         tickets.length,
        active:        active.length,
        completed:     completed.length,
        execPending:   stageCounts['1065336836'] || 0,
        clsPending:    stageCounts['128913752']  || 0,
        clsApproved:   stageCounts['133755411']  || 0
      },
      stageCounts:   stageCounts,
      stageLabels:   STAGE_LABELS,
      stageStatuses: STAGE_STATUS,
      tickets:       tickets
    };
  } catch(e) {
    Logger.log('[getAdminMigrationDashboard] ' + e.message);
    return { success: false, message: e.message };
  }
}


// ── Move migration ticket to a target stage from TIC page ────────────────────
function moveTicketStageForJlid(jlid, targetStage, teacherName) {
  if (!jlid || !targetStage) return { success: false, message: 'JLID and target stage required.' };
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var ticketResult = fetchLatestMigrationTicket(jlid);
  if (!ticketResult.found || !ticketResult.ticketId) {
    return { success: false, message: 'No open migration ticket found for ' + jlid + '.' };
  }
  var ticketId = ticketResult.ticketId;
  var props = { hs_pipeline_stage: targetStage };
  teacherName = String(teacherName || '').trim();
  if (teacherName) {
    var teacherId = getTeacherHsId(teacherName);
    if (!teacherId) return { success: false, message: teacherName + ' has no HubSpot ID in the teacher sheet, so the ticket was not changed. Add the ID, or set the teacher on the ticket by hand.' };
    props.new_teacher = teacherId;
  }
  var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/' + ticketId, {
    method: 'PATCH',
    headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
    payload: JSON.stringify({ properties: props }),
    muteHttpExceptions: true
  });
  var code = resp.getResponseCode();
  if (code !== 200 && code !== 204) {
    return { success: false, message: 'HubSpot error ' + code + ': ' + resp.getContentText().substring(0, 200) };
  }
  Logger.log('[moveTicketStageForJlid] Ticket ' + ticketId + ' → stage ' + targetStage);
  return { success: true, ticketId: ticketId, teacherName: teacherName };
}
