# JetLearn Platform — Changelog

---
## [2026-12-15] — Create a JetGuide task on demand (V10.80)
- `JetGuideTaskService.js` (new): `createJetGuideTask({jlid, jetGuide, subject, body, dueDays, priority, performedBy})` creates a HubSpot task (owner from the JetGuide sheet, then the HubSpot user sheet), linked to the deal (association 216), logs it; refuses without a deal or title; unknown JetGuide = created unassigned and says so. `JavaScript.html` `migCreateTask` dialog (pre-filled from the form and the leave check), `Index.html` Create task button.

---
## [2026-12-14] — WhatsApp make-up offer with buttons (V10.79)
- `TeacherLeaveService.js`: `sendLeaveNotice` picks one of four WATI templates: `class_cancelled_leave_3slots` (quick replies Slot 1 | Slot 2 | Slot 3), `_2slots` (Slot 1 | Slot 2), `_1slot` (Slot 1) and `_nomakeup` (no buttons); texts in `JL_LEAVE_TEMPLATES_TEXT`. Slots are offered only when one class is cancelled and the teacher has open slots (up to 3); otherwise, or when "No make-up from our side" is chosen on the form (`leaveMode`: slots / none), the parent is only informed. Nothing asks the parent for preferences. The email says the same.
- `LeaveOfferService.js` (new, sheet "Leave Offers"): remembers each offer per number; `handleLeaveButtonReply` (called from the WATI webhook in `Code.js`; matches "Slot 1".."Slot 3" ignoring capitals and spaces) records the tap on the JetGuide's task and the deal and thanks the parent. Cheap guard `LEAVE_OFFERS_LAST` so ordinary WhatsApp messages never read the sheet. Auto migration offers slots when found, else just informs (no JetGuide task then).

---
## [2026-12-13] — Teacher leave check + parent leave notice (V10.78)
- `TeacherLeaveService.js` (new): `checkTeacherLeave(teacher, sessions, startISO, iana, {classes: 4})` checks the first 4 classes (not 4 weeks), adds `recommendChange` (2+ of the first 4 on leave, or no clear start within 4 weeks), and reads events with "leave" in the title on the teacher's own calendar and on the class-schedule calendar (teacher as guest), full-day (Europe/Paris days) or timed; numbers the next 4 weeks of classes (weekly / 2w / 4w / monthly / custom) and reports first-class vs later-class impact, the first clear start date, and `noticeLabels`; `sendLeaveNotice(ctx)` sends WATI template `class_cancelled_planned_leave` (variables parent_name, learner_name, teacher, dates, makeup; text in `JL_LEAVE_TEMPLATE_TEXT`) and an email to the parent contacts; `findMakeupSlots` offers up to 2 open slots per cancelled class from the teacher's availability events minus busy/leave/learner clashes (family hours only); `findMakeupSlots` returns `reason` (`no-availability` / `no-free-slot`) and keeps the groups empty so a person can type a slot; `createMakeupTask` (with `noAvailability`) makes a HubSpot task for the JetGuide (owner from the JetGuide sheet, linked to the deal). `EmailService.js` sends it as a step after the parent messages and records each recipient in the delivery report. `MigrationAutomationService.js` `_guard`: first class on leave, or a recommended change of teacher = soft hold (re-checked every ~20 min; `_leaveHoldTrack` adds one ticket note after 3 days on hold), one later class = notice + ticket note, unreadable calendar = note only. Form: `#migLeaveCheck` panel, `migDelayStart`, `leaveNotices` in the submit.

---
## [2026-12-12] — Close the migration ticket by hand (V10.77)
- `MigrationAutomationService.js`: `closeInfo` / `closeTicket` inside `MIG_AUTO` (public `previewMigrationTicketClose`, `closeMigrationTicket`): fills `migration_slot_status__t_` / `migration_execution_status` only when empty, moves to Completed (128913753), sets `migration_completed_date` if HubSpot did not, re-reads the ticket to verify, writes a ticket note and an audit row. Readiness checks use the Delivery Log and the Class Booking Log. `JavaScript.html` `migCloseTicket` dialog, `Index.html` Close ticket button.

---
## [2026-12-11] — Calendar copies, Google-style custom repeat, attrition +2 classes, open deal/ticket (V10.76)
- `ReserveSlot.js`: `_customRRule` (interval, unit day/week/month/year, weekdays, monthly date/weekday, ends never/until/count), `_recurrenceRule(every,count,occDate,repeat)`, `_repeatText`, `_isAttritionReason`, `_classPlan` (pending + `ATTRITION_EXTRA_CLASSES`=2 with the four summary lines). `MigrationAutomationService.js` `_bookClasses` books `_classPlan(...).toBook` and puts the lines on the ticket note / result (`classPlan`). `JavaScript.html`: Custom recurrence dialog (`openRepeatModal`), `_migRenderClassPlan` (never overwrites a hand-typed number), `migOpenHubspot` / `openOnboardingDeal`; `HubSpotService.js` hybrid fetch returns `ticketId`.
- `OldTeacherClassService.js`: `_otcIsCopy` (event on a non-master calendar whose organizer is another calendar) -> never edited, reported under `copies` / `pendingCopies`, shown in the review as not tickable; `_otcFriendlyError` turns Forbidden/403 into a plain explanation (names the account the app runs as). Same handling in the auto path.

---
## [2026-12-10] — Chat-link check made accurate (V10.75)
- `ContactCheckService.js`: `_ccWatiLookup` (contact by number -> contact list filtered by number -> messages), `_ccLinkOwner` (WATI v3 contact by id), `_ccCompare(numbers, dealPhone, chatLink, linkPhone)` with levels ok / info / warn / bad; `bad` only when the link's owner is positively known (or every number resolved to another chat). Result carries each lookup's answer (`via`, `linkLookup`) shown under "How WATI answered". Auto migration still holds only on `bad`.

---
## [2026-12-09] — Cancel old teacher's future classes, remembered contact skips (V10.74)
- `OldTeacherClassService.js` (new): works from the CALENDAR, not the teacher sheet. `reviewLearnerCalendar(jlid, newTeacher, oldTeacher, extraCalendarId)` lists this learner's future events with guests and roles; `applyLearnerCalendarCleanup(...)` cancels ticked classes and removes ticked guests, re-validating everything server-side (new teacher's classes can't be cancelled; new teacher, organizer, creator, parents can't be removed). `cancelOldTeacherFutureClasses` (auto migration, after booking) handles the obvious case: exact `(<JLID>)` + a teacher code in the title that is not the new teacher's, and reports other guests to check. Only classes starting strictly after now; a series with past classes gets `UNTIL`, guest edits are per future occurrence; `sendUpdates: none`; verifies nothing is left and the last 90 days of past classes still exist; limits 200 / 300.
- `ContactExclusionService.js` (new, sheet "Contact Exclusions"): unticked contacts are remembered per learner; `getWatiContactsForJlid` returns `excluded` / `excludedEmails`; auto migration filters them (`noPhoneFallback` stops `sendMigrationEmail` falling back to the deal's best number); the delivery report says "Skipped: you unticked this contact".

---
## [2026-12-08] — Delivery report, verified practice-doc update, Practice Doc tab (V10.73)
- `PracticeDocFinder.js` (new): `practiceDocFindOrCreate(jlid, {createIfMissing, shareWithParent})`, `practiceDocFixAccess(jlid)`, `_pdInspect`. Operations page: new "Practice Doc" tab (`Index.html`, `pdFindOrCreate` / `pdFixAccess` in `JavaScript.html`).
- `DeliveryLogService.js` (new): `_dlAddNotSent`, `_formatDeliveryNote`, `_logDeliveries` (sheet "Delivery Log" in the audit spreadsheet), `getDeliveryReport(jlid)` (latest run, or all problems of the last 7 days).
- `EmailService.js` `sendMigrationEmail`: per-recipient `deliveries` (WhatsApp per number, parent emails per address, new/old teacher emails, plus every other contact on the deal as `not-sent` with the reason) returned to the caller, written to the audit notes and the Delivery Log; `sendMigrationParentFallbackEmail` returns `sentTo`.
- `PracticeDocService.js` `_updateExistingPracticeDocTeacher`: adds the new teacher first, removes old teachers (editor/commenter/viewer), re-reads the sharing and only reports `success` when the new teacher has access and no old teacher does. `sendMigrationEmail` timeline/notes use `practiceDoc.status` (`success` / `skipped` (no link) / `failed`).
- `MigrationAutomationService.js`: delivery + practice-doc lines on the HubSpot ticket note; result carries `deliveries`/`practiceDoc`. `JavaScript.html`: `showDeliveryReport`, `migOpenDeliveryReport`, all contacts ticked by default; `Index.html`: Delivery report button.

---
## [2026-12-07] — AI class repeat for auto and manual migration (shipped with V10.73)
- `MigrationAutomationService.js`: class `every` is kept through `_slotInTz` and used by booking; `content` added to ticket properties; frequency note added to the completion note and the AI safety plan.
- `ScheduleAIService.js` (new): `aiReadSchedule(facts, days)` (Gemini + plain-language fallback `_freqFromRegex`, non-weekly only with quoted evidence), `aiAnalyseMigrationSchedule(jlid, days)` for the form. `JavaScript.html`: `_migAiReadSchedule` / `_migApplyAiSchedule` pre-fill repeat boxes (never over a hand-set box).

---
## [2026-12-06] — Auto migration parity (V10.72)
- `MigrationAutomationService.js`: `newTeacherPrefix` / `oldTeacherPrefix` from `getTeacherData()` (Mr. / Ms. by gender), `migrationIntervenedBy: ['CLS Intervention']` for CLS-gated reasons, `_guard` soft-holds when `checkContactConsistency` level is `bad`.

---
## [2026-12-05] — Auto start date, auto migration type, repeat options, all contacts, chat-link check (V10.71)
- `JavaScript.html`: `_nextClassDateISO` / `_autoStartDate` (start date follows class days until edited by hand), `_syncMigrationType` (course-change reasons -> New Assignment unless picked by hand), repeat select per class row (`weekly|2w|4w|monthly`), `migAddContactNumber/Email`, `_migCheckContacts` panel. Class sessions now carry `every`.
- `ReserveSlot.js` `_recurrenceRule`/`_everyLabel` used by `bookClassesWithNewTeacher` (INTERVAL=2/4, MONTHLY BYDAY=nTH). `WatiService.js`: parent weekday text says "(every 2 weeks)" when not weekly.
- `MigrationAutomationService.js`: `watiPhoneTargets` = every phone on the deal's contacts + deal phone, de-duplicated by last 10 digits.
- `ContactCheckService.js` (new): `checkContactConsistency(jlid)` compares the deal's `timelines_chat_link` WATI contact id with the WATI contact of every number on the deal. Read-only.

---
## [2026-12-04] — Parent onboarding email polish (V10.70)
- `EmailService.js` `_parentOnboardingView` (tidy values + ready-made link cells), `ParentOnboardingTemplate.html` app section (real first class on the phone card, no nav/caption, Join Class linked), Teacher row, footer year, dark-mode safe colour classes.

---
## [2026-12-03] — Out of Operation fix, clean parent email, JetLearn App onboarding (V10.69)
- `TeacherService.js`: events titled 'Out of Operation...' no longer block availability slots (3 places; CAL_CACHE_VER v8).
- `EmailService.js` `_waTextToHtml`: parent fallback email strips U+FFFD, restores icons, linkifies URLs, paragraphs. Onboarding email attaches the App Guide PDF.
- `AppGuidePdf.js` (embedded PDF + `getAppGuidePdfBlob`), `firebase-hosting/public/app-guide/` (hosted copy), `ParentOnboardingTemplate.html` App section, `WatiService.js` onboarding Msg 3 `jetlearn_app_onboarding_guide` + `JL_APP_TEMPLATE_TEXT`.

---
## [2026-12-02] — Stop a migration + reopen upskilling check (V10.68)
- `EmailService.js`: `cancelMigrationRun(runId)` sets cache flag `MIG_CANCEL_<runId>` (30 min); `_migStopIfCancelled` checkpoints in `sendMigrationEmail` before practice doc, teacher emails, old-teacher email, WATI, parent email, upskill note, deal update and certificate. Returns `{cancelled:true}`, audit status `Cancelled`.
- `JavaScript.html`: `showLoading(msg, steps, {stop})`, `bgStopTask`, closing a running migration card confirms + stops; `window.migReopenIntel`. `Index.html`: Upskilling button in the summary panel and link by New Teacher.

---
## [2026-12-01] — One email sender for the whole app (V10.67)
- `EmailService.js` `sendAppMail(msg)` (MailApp-shaped: to, cc, bcc, subject, htmlBody | body, name, replyTo, attachments, inlineImages; a caller's `from` is ignored) sends with `GmailApp` using `_emailSenderOptions()`. `sendTrackedEmail` and every former `MailApp.sendEmail({...})` (EmailQueueService, EmailService test mail, HubSpotService audit mails, KitTrackingService call-parent + escalation, ParentWillBuyService escalation + free-text alert, ReportService x2, UserService password reset) plus the two TP alert mails (`LearnerProgressionService`, `TeacherService`) now call it. Certificate emails already sent as hello@ with `GmailApp` and are unchanged.

---
## [2026-11-30] — App emails can go out as hello@ (V10.66)
- `EmailService.js`: `_emailSenderOptions()` ({ from, replyTo } - `from` only when `CONFIG.EMAIL.FROM` is the running account or a verified Gmail alias; checked once per 6 h via `GmailApp.getAliases()`), `checkEmailSender()` (editor diagnostic, sends nothing). `sendTrackedEmail` now sends with `GmailApp.sendEmail` (MailApp has no `from` option, so every tracked email left the deploying account) with `from` when usable and `replyTo` hello@. `KitTeacherNotifyService.js` `_ktSend` uses the same options for thread replies.

---
## [2026-11-29] — View-as / sign-in chooser lists active TP managers only (V10.65)
- `TPWorkspaceService.js` `_tpwActiveManagerNames()` (team sheet: Team = TP and Status = Active; falls back to all known names only if the sheet cannot be read) feeds `managers` in `tpwBootstrap`; `managersAll` keeps every name for the TP Workspace request filter.

---
## [2026-11-28] — Sign-in loading card visible again (V10.64)
- `JavaScript.html`: `showLoading` reveals `#bgDock` when it is still hidden (the dock is only un-hidden by `loginSuccess`, so "Signing in…" was invisible on the sign-in screen); `hideLoading` hides it again 3.8 s later if nobody is signed in. `tpwApplyRoleUI` no longer hides `#bgDock` for TP managers (only the bell).

---
## [2026-11-27] — Team (TP & CLS) read from the "TP/CLS Data" sheet (V10.63)
- `TPWorkspaceService.js`: the old "TP Managers" sheet (App Data) is replaced by the team's own tab "TP/CLS Data" (found in the Migration / App Data / Persona / Audit spreadsheets; columns found by header: name = column A, Email, Status, HS ID, Team; the app appends `Slack ID` (blank, for later Slack DMs), `Invited At`, `First Login`, `Last Login` on the right). `_tpwReadDirectory` / `_tpwReadManagers` (Team = TP) / `_tpwReadClsTeam`; sign-in gate `_tpwFindManagerByEmail` = Team TP + Status Active; HubSpot owner id for tasks from `HS ID`; `tpwListManagers` returns TP + CLS + sheet link + manager names found on teachers but missing from the sheet. The old built-in manager list (`getTPManagers`) no longer feeds the picker.
- Settings → "Team (TP & CLS)" (`tpwLoadManagers`) is read-only (edit the sheet); actions kept: View teachers, Send invite, automation, coverage check.

---
## [2026-11-26] — TP managers: Learner History, Teachers, Courses (V10.62)
- TP Home (`#tpHomePage`, menu item `tpHome` shown only to TP managers / view-as, first under Overview; they land here after login): KPIs from `tpwGetRequests`, `tpwTPManagerDashboard`, `tpwTeacherDetailsScoped`; new `tpwRecentMoves(token, days, viewAs)` reads the Audit Log Migration rows where the learner left / joined one of the manager's teachers (`_tpwScopeHas` handles name spellings).
- Teacher Intelligence for TP managers: AI Dashboard + TP Dashboard tabs shown again (`tpwApplyRoleUI`); AI tab loads `tpwTeacherDetailsScoped` and ignores the shared cache for them (`Index.html` `loadTabData`); TP Dashboard select locked to their own manager and served by `tpwTPManagerDashboard(token, name, from, to, viewAs)` (server forces the caller's own name); Persona & Replacement Engine tab uses the full `getTeacherDetailsForTable` again and Find Replacement is visible.
- `JavaScript.html`: `switchPage` allows `historyPage`, `teachersPage`, `coursesPage`, `teacherProfilePage` for TP managers / "view as"; `tpwApplyRoleUI` keeps the `history`, `teachers`, `courses` menu items and the "Data" section label. `loadTeachersPage` uses `tpwTeacherDetailsScoped` (own teachers only); the Edit button, Add Teacher and Add Course buttons are hidden for them (imported data).

---
## [2026-11-25] — Re-ask the parent when a reply is not an address (V10.61)
- `KitTrackingService.js` `handleKitAddressReply`: for a reply that fails `_kitLooksLikeAddress`, `sendKitAddressLinkWhatsApp` re-sends the address link (throttled to once per 12 h per learner via ScriptProperties `KIT_NOTADDR_REASK_<jlid>`); the single deal note now says whether the parent was asked again.

---
## [2026-11-24] — Stop repeated "[Kit Address] Parent replied…" notes (V10.60)
- `Code.js` doPost (WATI webhook): handles each `whatsappMessageId` / `id` once (CacheService, 6 h) so a redelivered webhook is ignored.
- `KitTrackingService.js` `handleKitAddressReply`: the "not saved as an address" deal note is written once per learner + reply text (ScriptProperties `KIT_NOTADDR_<hash>`, 3 days; case / spacing ignored); repeats return without a HubSpot call.

---
## [2026-11-23] — No teacher emails for sales-pitch kits (V10.59)
- `KitTeacherNotifyService.js`: `_ktIsSalesPitch(reason)` (`/sales\s*pitch/i` on the row's Reason column). `kitTeacherNotify` returns `{ skipped: true, salesPitch: true }` before anything is composed or sent, so every event (ordered, delayed, late, check_cls, delivered, reorder, cancelled, and the manual Message Parent "tell the teacher" tick) is skipped; `kitTeacherFollowups` skips those rows up front.

---
## [2026-11-22] — Manager cards + faster Load Dashboard (V10.58)
- Kit Tracking icon buttons: `ktIconifyActions` (MutationObserver on `#kitTrackingPage`) turns every `tbody td` button / link that has an icon into a 30px icon button with the old label as tooltip (`Styles.html` `.kt-ic`); `ktHsCell(row)` replaces the two "HS Deal" button blocks with a direct link (deal id, else HubSpot search for the JLID) upgraded in place by `ktBackfillHsDeals` -> `ktBackfillDealIds()` (`KitTrackingService.js`: bulk `jetlearner_id IN [...]` deal search, 100 per request, max 300 JLIDs per call, writes `HS_DEAL_ID`).
- `TeacherService.js`: `getTeacherSpecificLoad(teacher, lite)` - `lite` skips `_buildAllTeacherStatsMap()` (pages every active learner deal in HubSpot, up to 30 requests, uncached across calls) and the per-course stats merge; used by the Load Dashboard, `checkNewTeacherForLearner`, `checkAndWriteUpskillNote`, migration email upskill check, TP Workspace snapshot. `_lookupTeacherManagers` (Teacher Data G/H/J/K) fills blank manager names / emails and is also returned when the teacher is not in Teacher Courses.
- `JavaScript.html` `loadTeacherSpecificDetails` fills the manager cards from that response (`_setManagerCards`); `Index.html` `_fillManagerFromCache` no longer overwrites them with "Loading…" when the details cache is empty (it is not loaded by the light teacher box since V10.57).

---
## [2026-11-21] — Teacher Intelligence teacher box always loads (V10.57)
- Replacement History date range: `getTeacherReplacementHistory(teacher, fromDate, toDate)` adds `createdate` GTE / LTE filters to both HubSpot ticket searches (range is part of the cache key; `truncated` when 100 are returned); `Index.html` From / To inputs + presets, `JavaScript.html` `repHistPreset` / `reloadReplacementHistory`, default last 30 days.
- Removed the Teaching Hours Distribution panel (Index.html `#teachingHoursSection`, and `_resetCalHoursPanel` / `_loadCalendarHours` / `reloadCalendarHours` / `_renderCalHours` in JavaScript.html): it called `getTeacherCalendarHours` (CalendarApp scan) on every teacher selection. The server function is left in `TeacherService.js`, unused.
- `TPWorkspaceService.js` `tpwTeacherNames(token, viewAs)`: names only from the Teacher Data directory (all for admin, scoped for TP / view-as) - no HubSpot, no per-teacher audit-log scan. `JavaScript.html` `loadTeacherLoadPage` uses it (instant render from cache, light refresh, load-failure message shown in the list) and assigns focus/input handlers once instead of stacking them on every visit.
- `loadTeacherSpecificDetails`: when `getTeacherSpecificLoad` says the teacher is not in the Teacher Courses sheet, the results panel still opens (status "-", "no course progress yet") so calendar hours / replacement history / attrition pool load, instead of a blank page with only a toast.

---
## [2026-11-20] — Teacher Persona page for TP managers (V10.56)
- "View as" now applies the TP restrictions (`tpwApplyRoleUI` treats `tpw.viewAs` like a TP login): menu limited, admin controls / banner hidden, floating `tpwRenderViewAsBar` pill with "Back to admin view" on every page.
- `JavaScript.html`: `switchPage` allows `personaPage` for the TP Manager role, `tpwApplyRoleUI` keeps the `persona` menu item; `tpwPrimePersonaData` loads the shared teacher / course / time zone lists (`getCommunicationPageData`) the page's pickers read. The persona tool itself is unchanged and unscoped (full matching). Calendar booking buttons still follow the per-user `book_classes_calendar` feature toggle.

---
## [2026-11-19] — Track My Kit page loads faster (V10.55)
- `KitTrackingService.js`: `getKitTrackLink(jlid, learnerName)` appends `?name=<first name>` (all 3 callers pass the name; `sendKitTrackingLinkWhatsApp` takes `learnerName`; the `kit_tracking_link_btn_v1` button variant has a fixed base URL and is unchanged). `getKitTrackContext` scans only the JLID column and reads just that learner's rows; `getKitTrackContextCached` (2 min CacheService) used by the `trackContext` API in `Code.js`.
- `firebase-hosting/public/track/index.html`: reads `?name=`, shows the learner chip + "<Name>'s kit" + "Fetching your kit status…" immediately, fills in when the backend answers. Needs `firebase deploy --only hosting:kitlinks`.

---
## [2026-11-18] — Ask for Address: confirm / request / place order, one row per JLID (V10.54)
- `KitTrackingService.js`: `_findKitRowForReuse` (newest row for the JLID, preferring the same kit) replaces "open row or create"; `requestKitDeliveryAddress(..., mode)` - `confirm` re-confirms the address on file, `request` asks fresh (old address archived); a finished cycle (ordered / delivered / refunded) is archived to the `Kit Row History` sheet (whole row JSON) and reset on the same row (`_kitResetRowForNewCycle`, `KIT_CYCLE_RESET`). `getKitAddressOnFile(jlid)`, `prepareKitRowForNewOrder(jlid, kit)` (Place order: row to "Received", copies the address if the kit's row has none).
- Address change badge: new Kit Tracking columns `Previous Address` (BL) / `Address Outcome` (BM) written when the parent is asked (`_kitEnsureAddrCols`); "Yes, Same Address" sets outcome `confirmed`; `_kitAddrChange` compares the received address with the previous one (case / punctuation ignored) -> `addrChange` on each row; `ktAddrChangeBadge` in both tables.
- `Index.html` / `JavaScript.html`: `#aaChoice` three-option chooser (`aaRenderChoice`, `aaSetMode`), `aaSend` handles `order` (opens `ktOpenMarkOrderPlaced`) and passes the mode.

---
## [2026-11-17] — TP Workspace: My teachers tab (V10.53)
- `Index.html` tab + `#tpwTeachersView`; `JavaScript.html` `tpwLoadTeachers` / `tpwRenderTeachers` / `tpwToggleHide`. Uses `tpwTeacherDetailsScoped` (server-scoped to the manager, or all for admin / "view as") and `tpwSetVisibilityScoped`; profile via the existing `openTeacherProfileModal`. Open-upskilling counts come from the loaded requests (test requests excluded). Also fills `allTeacherDetailsCache` so Teacher Intelligence opens instantly.

---
## [2026-11-14] — Reserved slots ignored when fetching classes; no duplicate certificates (V10.52)
- `ReserveSlot.js` `_isReservedCalendarEvent` (title starts "Reserved :" or note has "Reserved via Teacher Intelligence Center"); applied in `getExistingEventDescription`, `CredentialsService.js` (2 class fetches), `HubSpotService.js` calendar verification, `LearnerProgressionService.js` `getLearnerCalendarSchedule`. Teacher availability checks still see them.
- `tpwManagerTeachers` / `tpwCoverage` (read-only): per-manager teacher list with source sheet; teachers with no manager, under a manager not in the system, and Persona vs Teacher Data conflicts. Directory entries now carry `personaMgr` / `dataMgr` / `source`.
- Usage report: `UserService.js` `getUsageReport` / `_usageIndex` (User Activity Log "Successful Login" rows + User Profiles; first / last login, total and 30-day logins, state). Settings tabs Usage and TP Managers (`Index.html`, `JavaScript.html` `loadUsageReport`, `tpwLoadManagers(boxId)`).
- TP Managers sheet gets `HubSpot Owner ID` and `First Login` columns; `tpwListManagers` adds logins, HubSpot id (sheet value, else looked up by name) and lists every known manager name not yet in the sheet (`getTPManagers()` + Teacher Data + Persona); the 14-day HubSpot task uses the sheet's HubSpot id first.
- `CertificateService.js` `_certAlreadySent` (Certificate Log, Status Sent, JLID + course, spelling-tolerant): `sendCourseCertificateEmail` returns `skipped` instead of sending; `sendBulkCertificates` drops already-sent courses (`force` overrides); `getCertificatesForJlid` shows one certificate per course. `EmailService.js` records "Certificate Skipped" and writes no second HubSpot note.

---
## [2026-11-14] — TP Workspace: TP managers see and act on upskilling (V10.51)
- `TPWorkspaceService.js` (new): requests live in the existing `Upskill Tracker` sheet (A-K kept; L-AB new; only rows with Version = v2 count, so old gaps are ignored). One row per teacher + course; statuses Requested / Started / Verifying / Verified / Rejected / Not Possible / Cancelled. Activity log sheet `Upskill Activity`; TP list sheet `TP Managers` (Name, Email, Active, Invited At, ...).
- Access: new role `TP Manager` (`Code.js` ROLES / PERMISSIONS: `tp_workspace`; admins get `tp_workspace_admin`). Every TP call takes the session token and is scoped server-side to the manager's teachers (Persona sheet Manager column, else Teacher Data; or Teacher Data TP email). `UserService.js` sign-in: an active TP manager may sign in with any address; profile role set to TP Manager.
- Verification: `tpwVerifyJob` (every 4 h) - 75%+ on Teacher Courses = Verified; marked done 48 h ago and still below = Rejected + email. `tpwDailyJob` (9 am, not Sundays) - HubSpot task after 14 days without a start, reminder email every 2 days (6 rotating messages). `setupTPWorkspaceTriggers()` / the Turn automation on button installs both.
- Admin "view as": `_tpwCtx(token, viewAs)`; every `tpw*` call takes an optional viewAs; login chooser `tpwLoginChooser`. Test requests (Source = Test) never email, never create HubSpot tasks, never merge into real requests; `tpwDeleteTests`, `tpwSendSamples`.
- `HubSpotService.js`: `checkAndWriteUpskillNote` creates requests (`tpwCreateRequestsFromGaps`) instead of the old one-row-per-ticket log.
- UI: `Index.html` TP Workspace page + menu item, `JavaScript.html` `tpw*` functions; TP managers' menu is limited to TP Workspace + Teacher Intelligence (teacher lists via `tpwTeacherDetailsScoped`, hide/unhide via `tpwSetVisibilityScoped`, Find Replacement hidden).

---
## [2026-11-14] — Upskilling bands + percentages (V10.50)
- `HubSpotService.js` `_upskillPct` (range = midpoint) / `_upskillTier` (75+ full, 50-75 fast, <50 upskill); note lists % + band, Fast track / Upskilling required lines; `checkNewTeacherForLearner` futureCourses carry tier/pctText, teacherUpskilledCourses now filled (override fix). `JavaScript.html` `mipTierStyle` badges, current-teacher badge bands.

---
## [2026-11-14] — Upskilling note follows the ticket (V10.49)
- `HubSpotService.js` `_upskillTicketCourses` reads future_course_1..3 from the ticket; `checkAndWriteUpskillNote` uses them (form-sent courses only as fallback when the ticket is unreadable). All NA -> current course only + "Next courses: none on the ticket (NA)."

---
## [2026-11-14] — Upskilling check: tolerant teacher lookup (V10.48)
- `TeacherService.js` `_findTeacherCoursesRow` (exact -> alias list both directions -> one unique name within edit distance 2 and the same first word); `getTeacherSpecificLoad` uses it and matches the Persona / Teacher Data manager rows by either spelling. Cause: `resolveTeacherName` turns the sheet spelling "Kim Jeoffrey Cuevas" into the HubSpot one "Kim Jeoffrey Cuevass", and the exact lookup then missed the Teacher Courses row.
- `HubSpotService.js` `checkAndWriteUpskillNote`: teacher not found -> a "could not run" ticket note instead of marking every course as a gap.

---
## [2026-11-13] — Order-placed notice to all parent numbers, messaging config check (V10.47)
- `KitTrackingService.js` `markKitOrderPlaced`: `kit_order_placed_notice_v2` and the tracking link go to the union of the row's "Phone Sent To", the deal primary and all deal phones; `waStatus` / `waTrackStatus` become `partial: sent to N of M numbers (..last4: error)` when some fail.
- `MessagingConfigCheck.js` (new): `checkMessagingConfig()` lists WATI templates (getMessageTemplates) against the 18 the code uses; OK / MISSING / status.

---
## [2026-11-13] — Waiting list: issued cards in their own section (V10.46)
- `JavaScript.html` `gcRenderRequests`: main table = Waiting / Details received only; Issued rows (7 days) in a `<details>` "Recently issued (n)"; empty state "Nobody is waiting for a reply right now."

---
## [2026-11-13] — Bell placement, gift card ask window, update banner (V10.45)
- `JavaScript.html` `bgPlaceBell()`: `#bgBellWrap` is moved into the visible page's `.header` / `.page-header` and centred on the right-most button (fixed top-right fallback when a page has no header); icon `fa-list-check`. Checked on 25 pages (24 aligned, no overlap).
- `gcAskSent`: closes the gift card window when the ask is tracked, toast + scroll + 8 s row highlight; stays open with a warning when not tracked.
- `Index.html`: `checkVersion` every 3 min and on tab focus.

---
## [2026-11-13] — Kit Tracking: one action per tab, bell gutter (V10.44)
- `Index.html` / `JavaScript.html`: `#ktPrimaryBtn` driven by `ktUpdatePrimaryButton(tab)` / `ktPrimaryAction()` (jl -> `openAddKitModal('jl')`, askaddr -> `openAskAddrModal`, pwb -> `openAddKitModal('pwb')`, gc -> `gcOpenAddModal`, pivot -> hidden). `openAddKitModal(mode)` shows only that form (toggle `#ktModeToggle` hidden). New `#askAddrModal` (`aaFetch`, `aaSend`) calls `requestKitDeliveryAddress(jlid, kit, 0, useHs, force)`; a blocked country asks before forcing.
- `Styles.html`: `.main-content .page-content .header { padding-right: 76px }` so the fixed Background Tasks bell (`#bgBellWrap`) never covers header buttons.

---
## [2026-11-10] — Late Form Log, gift card currency check (V10.43)
- `LateFormLog.js` (new): `_lflEvaluate` (outcome per CCTC ticket), `logLateForms(tickets, done)` upserts rows into tab "Late Form Log" of sheet 1iNrejNX3HA01UqYEch94HuKLQCffSPofB8KbD4D9sI4 (Exception / Exception Note columns are never overwritten), `lateFormRefreshSummary` builds "Late Form Summary" (live COUNTIF formulas), `lateFormBackfill` (tickets since 2026-08-01, runs once on the first hourly check, script property LATE_FORM_LOG_BACKFILLED; run again by hand any time).
- `LateMigrationFormService.js` `scanLateMigrationForms`: calls the logger after the alerts; alert behaviour unchanged.
- `JavaScript.html` / `Index.html`: gift card form `gcAutoCurrency` (currency from the Amazon site, only when empty) and `gcCurrencyWarning` confirmation before saving.

---
## [2026-11-10] — Gift card reply capture (V10.42)
- `WatiService.js`: `_watiIsIncoming` — incoming = type 0, owner false, or status Received/incoming (was type 0 only). `getWatiChatData` returns `http`.
- `GiftCardService.js` `gcGetAmazonDetails` returns `diag` (email messages, WhatsApp read / incoming / with details, errors).
- `GiftCardRequests.js`: new column 19 "Check Note" (added automatically to an existing sheet), shown under "No reply yet"; re-check throttle 10 min -> 2 min.

---
## [2026-11-09] — Find teachers on the Teacher Intelligence engine, nearby times, AI-busy handling (V10.41)
- `TicketTriageService.js`: `_triFromEngine` calls `searchMatchingTeachers` with CET date + "hh:mm AM - hh:mm PM" slots; the old calendar check stays as backup (`engineOk` false). `_triNearby` parses the engine `alternateSlots` ("Fri, 13 Nov · 01:00 PM - 02:00 PM") into slots within 120 min of a requested slot. New recommendation action `nearby`. `_triCourseFocus`: reason containing "course change" -> next course primary, otherwise current course primary; the other course is passed as `futureCourse1`. `_triSimpleNote` reads short plain notes with `_triFallbackParse` (no AI); `_triFallbackParse` is also the backup when the AI fails.
- `AIService.js`: HTTP 429/500/503 retry once after 2 s, then the next ranked model (`AI_AUTO_MODELS`); discovery ranks gemini-N-flash and flash-lite.
- `JavaScript.html`: nearby section, both courses and per-teacher readiness on both.

---
## [2026-11-09] — Gemini model auto-selection, Find teachers list fix (V10.40)
- `AIService.js`: `_resolveGeminiModel` / `_discoverGeminiModel`. Retired names (gemini-2.5-flash, 2.0-flash, 1.5-*) are replaced by the newest plain `gemini-N-flash` that supports generateContent for the key (ListModels), stored in Script Property `AI_AUTO_MODEL`. `_callGemini` retries once with a rediscovered model on HTTP 404. A model chosen on purpose in the AI page is kept. Audit/Report services use `GOOGLE_GENERATIVE_AI_KEY` with their own hard-coded model names and are unchanged.
- `JavaScript.html` `migShowView`: `#triCard` hidden on the form view and `triLoad(true)` on every return to the list.

---
## [2026-11-09] — Find teachers: 28 time zones (V10.39)
- `TicketTriageService.js` `TRI_TZ` expanded: UK/Ireland, Europe, India, Australia, NZ, US/Canada, Africa, Gulf/Asia words (abbreviations and city/country names) -> IANA zones. CST = US Central, bare "Africa" = Johannesburg, bare "Canada" = Toronto. Unknown word still assumes CET with a warning.

---
## [2026-11-09] — Live migration progress + Find teachers, suggest-only (V10.38)

### `Utils.js`
- `_progBegin / _progEnd / _progWrite` + `getMigrationProgress(jlid)`: steps of a long run are stored in the script cache (`migprog_<jlid>`, 30 min) and polled by the page every 1.5 s. `_timelineStep` reports automatically while `__PROG_KEY` is set. Never breaks a run.
### `MigrationAutomationService.js`
- `runForJlid` wrapper records progress around `_runForJlidCore` (checks, class booking, ticket completion; email/WhatsApp steps come through `_timelineStep`).
### `TicketTriageService.js` (new)
- `getTriageTickets()`, `triageSuggest(jlid)`, `triagePostNote(ticketId, text)`. Reads `notes___additional_comments` (existing property, no new properties), Gemini turns the note into slots / windows / classes per week / human steps / confirm-with-parent, converts timezones, finds ready teachers (Teacher Courses >= 71%, not hidden, not the current teacher), checks real calendars (teacher personal + class calendar), ranks by audit score. Suggest only: never moves a ticket or assigns a teacher.
### `Index.html` / `JavaScript.html`
- "Find teachers" card (`#triCard`, `tri*` functions); live "What has run" list in the Ready to migrate detail panel (`rtmPoll`, `rtmProgressHtml`); status pill shows the current step.

---
## [2026-11-07] — Onboarding brain, installment auto-fill, review log (V10.37)

### `JavaScript.html`
- `_onboardingApplyDealBrain(d)`: structured classes (`number_of_classes_offered`) / plan classes-per-month -> tenure; complementary classes -> Free Classes; (structured + free) / classes per week -> End Date; discount = plan list price - deal amount (so invoice total = deal amount). Writes a "Deal check" panel (`#onboardingParentBrain`). Runs on the Onboarding Email fetch.
- `_invoiceApplyDealInstallments(d, formPrefix)`: Installment type / terms / months fill the installment block on Invoice and Onboarding Email. Explicit "Upfront" payment type wins over terms.
- `_onbBrainSnapshot` / `_onbBrainReview` attach `brainReview` to the onboarding send.
### `OnboardingBrainLog.js` (new)
- `logOnboardingBrain(formData, result)`, called from `sendParentOnboardingWithInvoice` (finally). Review sheet 1iNrejNX3HA01UqYEch94HuKLQCffSPofB8KbD4D9sI4: main tab gid 330124279 (headers auto-written if empty) + tab "Onboarding Brain Changes" (auto-created). Failures never block onboarding.
### `HubSpotService.js`
- Fetch returns `installmentType`, `installmentMonths`, `installmentReceivedMonths`, `paymentTypeRaw`, `classesOffered`, `complementaryClasses`.
### `WatiService.js`
- Welcome template: `current_teacher` variable now `*Teacher* (*Course*)`.
### Versioning
- From this release APP_VERSION = deployment number / 100.

---
## [2026-11-07] — Onboarding WhatsApp shows the course (V9.128)
- `WatiService.js` `sendOnboardingWhatsAppSequence`: the `current_teacher` variable of template `onboarding_link` is now `*Teacher* (*Course*)`. Template unchanged. Blank / N/A course leaves the old text.

---
## [2026-11-07] — Gift card requests moved to GiftCardRequests.js (V9.127)
- `gcGetRequests` was "not a function" from the page in v9.126 (code existed in the deployed version). Tracker code (`gcRecordRequest`, `gcGetRequests`, `gcCloseRequest`, `_gcMarkRequestIssued`, `GC_REQ*`) moved out of `GiftCardService.js` into `GiftCardRequests.js`.

---
## [2026-11-07] — Gift cards: occasions + request tracker (V9.126)

### `GiftCardService.js`
- `GC_OCCASIONS` (referral, same_day, early_bird, seasonal, sales_offer, renewal) drive subject, hero, top label and body wording of both emails. `gcSendAskEmail(jlid, occasionId, offerName, who)` / `gcSendIssuedEmail(rowIndex, jlid, gcType, occasionId, offerName)`; occasion derived from the sheet Reason/Type when not given (unknown → referral). HubSpot notes name the occasion.
- Reply search now matches subject "two quick details" (all ask subjects contain it) as well as "Amazon details" + JLID.
- New sheet tab "Gift Card Requests": `gcRecordRequest`, `gcGetRequests(recheck)`, `gcCloseRequest`, `_gcMarkRequestIssued`. Waiting rows re-checked via `gcGetAmazonDetails` (<=12 per call, >=10 min apart). Issued rows shown 7 days.
### `GiftCardAskTemplate.html` / `GiftCardIssuedTemplate.html`
- Use `data.occ.*` instead of hard-coded referral / isSales text.
### `Index.html` / `JavaScript.html`
- Gift Cards tab: "Waiting for Amazon details" panel; ask window has an occasion select + offer-name box and an inline sent notice.

---
## [2026-11-07] — Delayed entry: skip forms filed by CLS / TP / ops (V9.125)

### `LateMigrationFormService.js`
- The migration form attaches the submitter as the ticket's contact (`hs_all_associated_contact_emails`; `form_filled_by_` / `filled_by` are empty on these tickets). Teachers use `name.jetlearn@gmail.com`; staff use `@jet-learn.com`. `_lfFilledByStaff()` skips the delayed-entry email when any attached address ends in `@jet-learn.com` or equals the teacher's CLS / TP email. If no contact is attached yet the ticket is retried on the next run (within the 3-day lookback).

---
## [2026-11-07] — Triggers for the teacher kit checks (V9.124)

### `LateMigrationFormService.js`
- `setupTeacherKitTriggers()` (run once): hourly `lateFormScanTrigger` and daily ~8am `kitTeacherDailyTrigger` (`runKitFormReminders` + `kitTeacherFollowups`). `listTeacherKitTriggers()` shows which jobs are installed; `runTeacherKitChecksNow()` runs both checks on demand. The same checks also run inside `runMigrationAutomation` and `sendKitFollowUps`; they are idempotent.

---
## [2026-11-07] — Late migration form email + teacher guide page (V9.123)

### `LateMigrationFormService.js` (new), `MigrationAutomationService.js`, `KitTrackingService.js`, `firebase-hosting/public/teacher-guide/index.html` (new)
- `runKitFormReminders()` (daily, from `sendKitFollowUps`): learners from the course planner (`getLearnerProgressions`) whose next course needs a kit, who attended in the last 35 days, and who have no migration ticket in the last 90 days (cancelled ones ignored). Weeks left (`projectedWeeks`) <= needed weeks -> "now", <= needed + 1 -> "soon" (falls back to 4 / 5 classes when no pace is known). Needed weeks = 4 for 1 class a week, 6 for 2 or more (`_lfRequiredDays`; 28 / 42 days). One digest email per teacher, CLS + TP copied; each learner once per step per course (Script Property `KIT_FORM_REMINDERS`); the 'soon' step is skipped once 'now' was sent; nobody is emailed if the HubSpot ticket check fails.
- Delayed entry check now uses the ticket's `regular_class_day__t_` (number of days = classes a week) for the 28 / 42 day requirement.
- `scanLateMigrationForms()`: tickets (any stage, so Migration Triggered and "11. Lr Migration Form Filled - No Migration Required" 153457301 are both covered) created on or after 2026-11-07 (`LATE_FORM_STARTS_ON`) in the last 3 days in the migration pipeline whose reason contains "course change", whose next course (`future_course_1`) maps to a kit (`_lfKitForCourse`: known map, then Microbit/Makey/CoSpaces/VR/Arduino keywords, because HubSpot course labels differ from the sheet names), and where `pre_migration_last_class_conducted_date__t_` minus `createdate` is under 28 days. Emails the current teacher (CLS + TP copied) using `KitTeacherTemplate.html`, adds a ticket note, and remembers the ticket id (Script Property `LATE_FORM_NOTIFIED`, last 400) so it is never emailed twice.
- Runs at the end of `MIG_AUTO.run()` (10-minute trigger) and of `sendKitFollowUps()` (daily trigger).
- Teacher guide page (4-week rule, kit steps, kit courses, challenges, FAQ) is static; publish with `firebase deploy --only hosting:kitlinks` from `firebase-hosting`.

---
## [2026-11-07] — Kits sent by us: teacher thread (V9.122)

### `KitTeacherNotifyService.js`, `KitTeacherTemplate.html` (new), `KitTrackingService.js`, `KitLogisticsMessages.js`, `JavaScript.html`
- One Gmail thread per kit with the learner's current teacher (To) and CLS + TP managers (Cc). First email via `sendTrackedEmail`, later updates via `GmailApp` `replyAll` on the stored thread id (falls back to a fresh "Re:" email).
- Events: ordered / ordered_again / delayed / late / reminder / check_cls / delivered / reorder / cancelled. Hooks: `markKitOrderPlaced`, `updateKitRow` (Kit Received, ETA edit), `handleKitReply` (parent taps Kit Received), `markKitAsRefunded` (reorder or cancelled), the kit escalation pass (`parent_silent`), and a daily `kitTeacherFollowups()` that runs at the end of `sendKitFollowUps`.
- Rules: late after `remindAfterDays` (2), "check with CLS" after `escalateAfterDays` (7) or when the kit is needed within `neededWithinDays` (7); reminders at most every `reminderEveryDays` (3). Override with Script Property `KIT_TEACHER_NOTIFY_CFG`. Only kits already in a teacher thread get follow-ups.
- Gemini only tidies a free-text reason into one sentence (rejected if it contains digits).
- New Kits sheet columns 59-63 (`TEACHER_THREAD`, `TEACHER_NOTIFIED_AT`, `TEACHER_TOLD_ETA`, `TEACHER_STAGE`, `TEACHER_REMINDED_AT`), added automatically on first use.
- Edit modal: Expected delivery (ETA) field; `updateKitRow({eta})`. Message Parent window: "Also tell the teacher" + reason for delay/late/address presets (`teacherEvent` on each preset).

---
## [2026-11-06] — TIC: ticket stage buttons with results, Reserve Slot moves the ticket (V9.121)

### `JavaScript.html`, `Index.html`
- `#ticResultsStrip` (sticky, in the AI Ranked Recommendations block) mirrors the Move Ticket buttons and shows the current stage; driven by `_renderTicActionStrip()` for stages Migration Triggered / TP Pending / CLS Pending / Execution Pending.
- `_personaReserveSlot` and `_personaReserveSlotDirect`: confirm window gets a "Then move the ticket to" choice (`_reserveStageChoiceHtml`), applied after `reserveCalendarSlot` succeeds (`_reserveMoveTicketAfter` -> `moveTicketStageForJlid`). Default Execution Pending; CLS Approval when the reason is in `CLS_REQUIRED_REASONS`; no choice when the ticket is already past approval.

---
## [2026-11-06] — Auto migration: parent time, class link, parity, pre-run check (V9.120)

### `MigrationAutomationService.js`, `JavaScript.html`
- Class slot converted from CET (ticket/deal) to the parent's IANA timezone for a real date (DST-safe) and used for messages, deal sync, teacher email and booking (`classSessions`, `classBookingIana`). Unknown parent timezone blocks the run.
- Class link only accepts live.jetlearn.com/join, Zoom, Meet, Teams; otherwise `https://live.jetlearn.com/join/<jlid>` (event-notes URLs such as scratch.mit.edu were being picked up).
- Execution data now carries what the manual form sends: `clsManager`, `jetGuide`, `startDate`, `migrationType` (Mid-Course; New Assignment for course change), `completedCourseForCert`, `sendEmailToParentAlso` + `parentEmailTargets`.
- `_guard` pre-run check: hard (parent timezone, link) and soft (unusual hour, teacher already booked, Gemini review via `_callGemini`) findings; automatic run waits on any, a person can accept soft ones. `verifyAutoMigrate(jlid)` previews the plan; `runAutoMigrateForJlid(jlid, teacher, acceptWarnings)`.

---
## [2026-11-06] — Migration + kit logistics (V9.112–V9.119)

### `MigrationAutomationService.js`, `HubSpotService.js`, `EmailService.js`
- Auto migration rewritten: writes ticket props (`migration_execution_status`, `migration_slot_status__t_`) before Completed, books the classes, stays in Execution Pending with the reason (`mig_auto_error`) when anything is missing or fails. Notes attach with the default association.
- Upskilling note: future courses passed as `{courseLabel}` objects and the note goes on the ticket being migrated (`checkAndWriteUpskillNote(..., forcedTicketId)`).
- Reserved slots (`Reserved : ...` booking-log rows) are cancelled after the real classes are booked; the note lists what was removed.

### `JavaScript.html`, `Index.html`, `Styles.html`
- Learner Migration page: list view first, JLID lookup, fetched-learner form view with header and live summary panel (`migShowView`, `migSummaryRender`).
- Ready to migrate command center (`rtm*`): tiles, list, detail panel, bulk run, "Migrated this session" registry (`_rtmDone`, sessionStorage).
- Auto Migrate / Submit from the form record the learner as done, clear the form, return to the list.

### `KitLogisticsMessages.js`, `KitLogisticsTemplate.html`, `KitTrackingService.js`
- Message Parent: 15 presets, WATI template `outbound_msg` (parent, text, text1) plus branded email; delivery-date changes and refunds require an explicit send or logged skip.
- Refund asks for a reason; reorder reasons reopen the row at Address received (address kept) and log the cancelled order on the deal.

---
## [2026-10-27] — Kit address reject + country block (V9.107–V9.111)

### `KitTrackingService.js`, `LearnerAddressFormService.js`, `ParentWillBuyService.js`, `GiftCardService.js`
- Reject address with reason and optional re-ask; junk-address validation; unshippable countries notify the CLS manager instead of asking the parent.
- Parent Will Buy: one note per learner (terminal statuses and case-insensitive TRUE fixed).
- Gift card HubSpot update fixed (per-property PATCH, `;` joined months).

---
## [2026-10-26] — Referral reward emails, special needs, DST (V9.97–V9.106)

### `GiftCardService.js`, `WatiService.js`, `TeacherService.js`, `HubSpotService.js`
- Referral reward ask and issued emails with parent Amazon website and email read from email and WhatsApp replies.
- WATI template `migration_special_needs`; `_cetOffsetForDate` month fix; migration fetch fires once; ticket course, day and time synced to the deal; attrition note independent of PATCH result.

---
## [2026-09-21] — v9.39: Fix login canvas animation (V9.39)

### `Code.js`
- Canvas `offsetWidth` was 0 before layout flushed — deferred init via `requestAnimationFrame` until element has real size before starting animation.

---

## [2026-09-21] — Mark Order Placed fixes (V9.38)

### `Code.js`, `JavaScript.html`
- Added validation for Price, ETA, Store, Reason, Subscription, Roadmap before submit.
- Kit status now set to `Sent` (was `Ordered`) to match `addKitEntry` direct flow.
- Added subscription PATCH to HubSpot on order placed.

---

## [2026-09-21] — Fix attrition note body format (V9.37)

### `Code.js`
- Fixed attrition note format to: `2 Classes Reason Attrition "Old Teacher"`.

---

## [2026-09-20] — Expandable migration timeline steps (V9.35–9.36)

### `JavaScript.html`
- Each step in the migration progress popup now has a clickable chevron that expands to show structured metadata: practice doc link, teacher email + tracking IDs, WhatsApp phones + template, deal properties updated, audit log details, comp class info.

---

## [2026-09-20] — Attrition note fixes (V9.32–9.35)

### `Code.js`, `HubSpotService.js`
- Restored attrition deal note (was lost when `addAttritionComplimentaryClasses` was removed) — now written directly in `sendMigrationEmail` for attrition reasons.
- Removed duplicate `fetchHubspotByJlid` for attrition note — reuse `dealId` already fetched in `updateMigrationDealProperties`.
- Fixed 403 on comp-class line item PATCH (missing `crm.objects.line_items.write` scope) — deal note now always written regardless; includes warning when PATCH fails.

---

## [2026-09-19] — Teacher Courses GAS cache (V9.27)

### `Code.js`, `HubSpotService.js`
- `_getCachedSheetData` now checks GAS `CacheService` (10-min TTL) before hitting the sheet for `TEACHER_COURSES` — eliminates cold-start slowness on upskill checks.
- `fetchHubspotByJlid` calls `warmTeacherCoursesCache()` on JLID load so cache is hot by the time user picks a teacher.

---

## [2026-09-18] — Version update banner + HubSpot Notes API fixes (V9.18–9.24)

### `Index.html`, `HubSpotService.js`
- **Version update banner**: polls `getAppVersion()` every 2.5 min; shows a purple reload prompt when a new GAS deployment is detected.
- **HubSpot deal notes**: switched from deprecated `v1 /engagements` to `v3 Notes + v4 association` API. Fixed 415 error by adding `Content-Type` header. Fixed wrong `typeId 214` — now uses `/default/` association endpoint.
- **`getTeacherHsId` fuzzy match**: two-pass lookup — exact normalized match first, then first+last word match for teachers with middle name variations. Better logging when no match found.

---

## [2026-09-15] — Installation Email course filter + version bump (V9.06)

### `JavaScript.html`
- Course dropdowns in the Installation Email tab now filter to Minecraft-only and Roblox-only courses respectively instead of showing all courses.

---

## [2026-09-14] — Admin dashboard for teacher portal (V9.05)

### `HubSpotService.js`, `Code.js`, `firebase-hosting/public/teacher/index.html`
- `getAdminMigrationDashboard()` — fetches all CCTC tickets across all teachers with stage counts and stats.
- `adminDashboard` and `adminByEmail` doGet routes added.
- Teacher portal detects `@jet-learn.com` accounts as admin role — shows stats strip + filterable migration pipeline table with sort.

---

## [2026-09-13] — Firebase teacher portal (V9.04)

### `Code.js`, `HubSpotService.js`, `firebase-hosting/`
- Standalone Firebase-hosted teacher portal (`/teacher/`) — teachers check their CCTC migration status and read training FAQ via Google Sign-In.
- `activeTeachers` API endpoint reads `TEACHER_HS_DATA` and returns sorted list of active teacher names.
- `getTeacherCctcMigrations` server function added.
- `doGet` routes for `teacherPortal` page and `teacherMigrations` API.

---

## [2026-09-12] — Migration automation engine (V9.03)

### `MigrationAutomationService.js`, `Code.js`
- Background GAS time-trigger (every 10 min) polls HubSpot migration pipeline, picks up Execution Pending tickets and auto-executes full migration: emails, WhatsApp, deal update, practice doc, ticket stage move to Completed.
- CLS-gated reasons wait for CLS Approved stage before executing.
- CCTC blocked if pre-migration last class date is in the future.
- `mig_auto_attempted` flag prevents double-processing.
- Failures logged as ticket notes; stage left unchanged for retry.
- Run `setupMigrationAutomationTrigger()` once in GAS editor to install trigger.

---

## [2026-09-11] — Fix TEACHER_HS_DATA spreadsheet ID (V9.02)

### `Code.js`, `HubSpotService.js`, `TeacherService.js`
- All `_getCachedSheetData(TEACHER_HS_DATA)` calls were defaulting to `MIGRATION_SHEET_ID` but the sheet lives in `APP_DATA_SHEET_ID` — caused `getTeacherHsId` / `_getTeacherInternalId` to always return null, sending display name to HubSpot enum fields → 400 errors.

---

## [2026-09-09] — Course name normalization + current_teacher fix (V9.01)

### `HubSpotService.js`, `EmailService.js`, `Code.js`
- **Course name normalization**: Added `normalizeCourseNameForMatch()` — maps "Game development and AI with Scratch" → "Game Dev and AI with Scratch" and handles case-insensitive "Python Edublocks"/"Python EduBlocks" matching. Applied everywhere teacher upskill status is checked: `checkNewTeacherForLearner`, `checkAndWriteUpskillNote`, `findAlternativeTeachers`, and `sendMigrationEmail`. Teachers upskilled on Game Dev/EduBlocks no longer get false TP upskill tasks.
- **`current_teacher` deal update**: `updateMigrationDealProperties` now tries `resolveTeacherName()` first before `getTeacherHsId()` lookup, so teachers whose display name has minor formatting differences are still matched to their HubSpot enum ID and the `current_teacher` field is updated correctly on the deal.

---

## [2026-08-17] — Proper Multi-Task Background Engine + Bell/History (V8.59)

### `Index.html`, `Styles.html`, `JavaScript.html`
- Follow-up to V8.58's single-slot background tray — user wanted real concurrent multi-tasking: start something, do something else, know it finished, and see history.
- Replaced the single `#loadingModal` with a proper task engine: `#bgDock` (bottom-right) now stacks one card per concurrently-running task, and a new global bell icon (top-right, visible on every page) shows a live running-count badge plus a dropdown history panel of the last 40 tasks (running + finished), each with duration and relative time, with a one-click Clear for finished entries.
- **Every existing call site works unchanged** — `showLoading(message, steps)`, `hideLoading()`, `renderLoadingTimeline(steps)`, `finalizeLoadingTimeline(result, fallbackSteps)` keep their exact original signatures; they now operate on a `_bgTasks` array + per-task DOM cards instead of one shared modal. `showLoading()` additionally returns a task id a call site can optionally pass to `hideLoading(id)` for exact matching.
- **Known limitation, called out rather than hidden**: legacy call sites invoke `hideLoading()`/`renderLoadingTimeline()`/`finalizeLoadingTimeline()` with no task id (they predate multi-tasking), so those resolve against the top of a LIFO stack of "active" tasks. This is correct for the realistic case (a short task started while a longer one is running finishes first, so it's naturally on top) but could misattribute in the rarer case of an older task finishing after a newer nested one starts. Any call site can sidestep this entirely by capturing `showLoading()`'s return value and passing it to `hideLoading(id)`.

---

## [2026-08-17] — Manual "Follow-up" Reminder + Non-Blocking Background Task Tray (V8.58)

### Manual address follow-up button (`KitTrackingService.js`, `EmailService.js`, `KitAddressReminderTemplate.html`, `JavaScript.html`)
- User wanted a way to chase a specific parent right now instead of waiting on the automated daily nudge cadence. New "Follow-up" button on every row still waiting on an address, next to Add Address / Not Required.
- `sendKitAddressManualReminder(rowIndex)` sends both channels every click: WhatsApp via the already-approved `kit_address_request_link_v2` template (reused, not invented — a new WATI template needs manual dashboard approval, which code can't do), and our own branded email, alternating tone every other send via a new `MANUAL_REMINDER_COUNT`/`MANUAL_REMINDER_LAST_AT` column pair — odd sends use the normal "Action needed" copy, even sends switch to a visibly more urgent red "Still waiting — please confirm today" variant with a stronger subject line. Stateful per-row, not random.
- **Flagging, not guessing this time**: no new WhatsApp template was created for the urgent tone — only the email escalates. If a genuinely different urgent WhatsApp template is wanted, it needs to be built and approved in the WATI dashboard first.

### Background task tray — actions no longer block the whole app (`Styles.html`)
- User asked for a modern "run in background" pattern across every page — start a migration/certificate/search, keep working elsewhere, get notified on completion — without a page-by-page rewrite.
- Nearly every long-running action in the app already funnels through the shared `showLoading()`/`hideLoading()` pair, which rendered as a full-screen blocking `.modal-overlay`. Restyled `#loadingModal` (ID-scoped override, no other modal touched) from a centered blocking dialog into a small non-blocking corner card (bottom-right, transparent backdrop with `pointer-events:none`, only the card itself clickable) — so every existing action that already calls `showLoading`/`hideLoading` gets background-capable "keep working while it runs" behavior for free, with zero per-call-site changes.
- **Scope of this pass**: single global tray (one action's progress shown at a time, matching how `showLoading`/`hideLoading` already work as a singleton) — genuinely concurrent multi-task tracking with a persistent notification history is a bigger follow-up if wanted.

---

## [2026-08-16] — Real Bug: WATI "Kit Received" Reply Was Sweeping Up Unrelated Sibling Kits (V8.57)

### `handleKitReply()` (`KitTrackingService.js`) — false auto-deliveries
- User found real cases (e.g. row for Deborah Akanni, JLID JL15909557795C) where a kit got marked delivered the SAME DAY it was ordered, days before its ETA — parent hadn't actually confirmed it.
- Root cause: the WATI "Kit Received" button-reply webhook matched **every** Kit Tracking row sharing that parent's phone number with an empty Delivery Date — no check that a delivery-confirmation prompt had actually been sent for that specific kit. A reply meant for an older sibling kit got applied to a brand-new kit ordered the same day, marking it delivered before it could possibly have arrived.
- Fixed: matching now also requires `FOLLOWUP_SENT='TRUE'` on the row — i.e. only kits that were genuinely sent a "did you receive it?" prompt can be marked received by a reply. A fresh same-day order with no follow-up sent yet is no longer eligible.
- **Not yet fixed**: the row(s) already wrongly marked need manual correction (clear Delivery Date / Time Taken / Parent Response on the affected row) — this only stops it from happening again, it doesn't retroactively repair past rows.

---

## [2026-08-10] — Mark Order Placed Auto-Fill Now Uses the Same Line-Item-Count Logic as Add Kit Entry (V8.56)

### `JavaScript.html`
- User asked directly: are we using the line-item-count signal (1 item = New Learner, 2+ = Renewed) the same way Add Kit Entry does? We weren't — Mark Order Placed's auto-fetch was guessing Reason off `learner_status` free text (unreliable field) and matching Subscription by exact string instead of the shared mapper.
- Switched it to call `fetchKitLearnerDetails()` (same server function Add Kit Entry's fetch uses) and reuse its `isRenewedLearner` (derived from `_countDealLineItems` — >1 line item on the deal = renewed) and the shared `_mapHsSubscriptionToKitOption()` regex mapper for Subscription. Both flows now derive these two fields identically.

---

## [2026-08-10] — Add Kit Entry: Sent By Now Defaults to Logged-In User (V8.55)

### Root cause of "Sent by us not updating on HS" found (`JavaScript.html`)
- Investigated the screenshot the user flagged — turned out to be the pre-existing **Add Kit Entry** modal (`ktFetchByJlid`), not the newer Mark Order Placed one. Checked against a real JLID: Reason and Subscription auto-fill correctly from HubSpot already (confirmed via screenshot — "Renewed Learner…", "2 Yearly"). Roadmap has no HubSpot source at all (it's an ops-only classification), so it staying blank is expected, not a bug.
- The real gap: **Sent By** is an optional field that was never defaulted, so whenever ops left it blank, `addKitEntry()`'s HubSpot note (`KitTrackingService.js:2732-2748`, already writing "Sent by: " + name) silently wrote an empty name — looked like the note wasn't updating, but the note itself was working the whole time. `openAddKitModal()` now defaults it to the logged-in user automatically (still editable) so the note line is never blank going forward.

---

## [2026-08-10] — Asking Address: Manual Address Entry + "Not Required" (V8.54)

### Two new row actions for kits still waiting on the parent (`KitTrackingService.js`, `JavaScript.html`)
- User pointed at the "Call parent" / "Requested" rows and asked for more than just the WhatsApp nudge button: a way to enter an address ops already has (phone call, email, WhatsApp reply outside the automated flow), and a way to close out a kit that's no longer needed (learner paused, roadmap changed).
- **"Add Address"** — new modal, paste the address as one line; `ktParseManualAddress()` best-effort splits it into Address/City/State/Postcode/Country (postcode found by scanning for a short digit-bearing segment, country assumed last, then state/city working backward) and shows every field editable so ops corrects any misparse before saving, never trusts the guess blindly. Saves via new `markKitAddressReceivedManual(rowIndex, rawLine, parts)` — sets `DELIVERY_ADDRESS`/`ADDR_STATUS='Received'` on the Kits sheet AND logs the structured parts to Learner Address Submissions, so Order Details' structured fields and the public page's prefill-on-reopen both work exactly as if the parent had submitted the form themselves.
- **"Not Required"** — new `ktMarkNotRequired()`, reuses the existing `markKitAsRefunded()` (same refund flag every other view already filters on) so the row drops out of the address pipeline and monthly totals in one click, with a confirm dialog explaining what it does.

---

## [2026-08-10] — Address Page: Actually Instant + Smooth Fades; Mark Order Placed Auto-Fetch + New Note Format (V8.53)

### Public address page no longer touches HubSpot at all on load (`LearnerAddressFormService.js`, `KitTrackingService.js`, `Code.js`)
- User asked the real question: "we collect address on sheet, why check on deal?" — correct catch. `getAddressFormContext()` was calling HubSpot (deal search + contact lookup) just to re-display data we'd already collected ourselves. Rewrote it to read purely from our own sheets: learner name from the Kits sheet (`_findOpenKitRowByJlid`), last submitted address/email from "Learner Address Submissions" (`_getStructuredAddressForJlid`, now also returns email). HubSpot is only ever touched at submit time (to patch the contact) — never on page load. Falls back to a HubSpot lookup only if the JLID somehow isn't in the Kits sheet at all.
- The V8.52 3-minute cache stays as a second layer but is no longer the load-bearing fix — sheet reads are fast enough that it barely matters now.
- Added smooth cross-fade (`fadeUp` keyframe) between loading → form/error/success states on the Firebase page (`firebase-hosting/public/kit/index.html`) instead of a hard display-toggle pop-in. Redeployed via `firebase deploy --only hosting:kitlinks`.

### Mark Order Placed — new HubSpot note format + auto-fetch (`KitTrackingService.js`, `JavaScript.html`)
- User gave the exact note layout they want, replacing the old single-line sentence:
  ```
  Kit Order Entry

  Ordered: 2026-07-30
  Kit: Microbit — €31
  ETA: 2026-08-02
  Reason: New Learner - Next course requires the Kit
  Sent by: Sourav
  Order No: 114-7880164-8877005
  https://www.amazon.com/your-orders/order-details?orderID=...
  ```
  `markKitOrderPlaced()`'s `_addNoteToDeal` call rebuilt line-by-line to match, using the actual order date entered (not "today") and the tracking URL on its own line.
- Opening Mark Order Placed now auto-fetches the learner's HubSpot deal in the background and pre-fills **Reason** (guessed New vs Renewed from `learner_status`) and **Subscription** (matched from the deal's `subscription` property) — same auto-fetch pattern used everywhere else in the app. Silent on failure; fields stay manually editable either way. Roadmap has no HubSpot source (it's an ops-only classification), so it's still manual.

---

## [2026-08-09] — Mark Order Placed from Order Details + Faster/Nicer Public Address Page (V8.52)

### Order Details modal now has its own "Mark Order Placed" button (`JavaScript.html`)
- User was in the Order Details popup and wanted to mark the order placed right there instead of closing it and hunting for the row button — added a button in the modal footer (`ktMarkOrderPlacedFromDetails`) that closes Order Details and opens Mark Order Placed pre-filled with the same JLID/learner/kit, using data already returned by `getKitOrderDetails()` — no extra fetch.
- Tracking fields (Store, Carrier, Tracking Number, Tracking URL with carrier-based auto-fill) were already present in the Mark Order Placed modal from earlier work — confirmed still there, nothing missing.

### Public kit-address page (`jetlearn-kit-links.web.app/kit/{JLID}`) — real speed fix + nicer loading state
- User reported it "loading from sheet" felt slow — it's actually not a sheet read, it's `getAddressFormContext()` chaining a HubSpot deal search + associations/contact-batch lookup on every single page open, including reopens/back-button/link-preview crawler refetches.
- Added a 3-minute `CacheService` cache in `doGet`'s `addressFormContext` branch (`Code.js`), keyed by JLID — a repeat open within that window skips both HubSpot round trips entirely. Cache is explicitly invalidated on submit (`submitLearnerAddressForm`, `LearnerAddressFormService.js`) so a reopened link never shows stale just-submitted data.
- Replaced the bare spinner with a skeleton that mirrors the real form layout (chip, heading, labeled fields, button, side panel) — same shimmer treatment already used elsewhere in the app — so the page reads as "already here" instead of a blank pause. Deployed via `firebase deploy --only hosting:kitlinks`.

---

## [2026-08-07] — Book Classes — Phase 2: Real Week-Grid, Live Timezone, Edit/Cancel from the Grid (V8.51)

### Book Classes rebuilt into the Google-Calendar-style grid that was actually workshopped (`Index.html`, `JavaScript.html`, `ReserveSlot.js`)
- User flagged that the shipped Phase 1 page (JLID → dropdowns → book) didn't match the agreed Google-Calendar mockup and re-confirmed scope: search a teacher, see their real week, click an open slot to book at any time, click a booked slot to edit/cancel.
- New backend `getTeacherWeekGrid(teacherNames, weekStartDate)` (`ReserveSlot.js`) — reads each selected teacher's REAL personal calendar via `Calendar.Events.list` for the picked Mon–Sun week; "Availability Hour" events become open slots, everything else is a booked class. Booked events are best-effort matched against the Class Booking Log (Active rows, same teacher + event title) so the UI gets a real `rowIndex`/`jlid`/`learnerName` for Edit/Cancel — no calendar enumeration existed before this.
- New page UI: sidebar with searchable-select timezone (full IANA `bookingTimezones` list already used elsewhere in the app), teacher search + multi-select with color dots, and week Prev/Next/Today nav. Main pane renders an hourly grid — open slots green, booked slots grey with the learner's name.
- **Live timezone conversion is real**, not a static label swap: the grid is fetched/stored in UTC and every hour label + event time is computed per-cell via `Intl.DateTimeFormat` in the picked IANA zone, so switching timezone genuinely reflows which hour row each class lands on (handles DST and day-boundary shifts correctly, unlike a fixed-offset hack).
- Clicking an **open** slot opens a booking drawer: JLID fetch (reusing `fetchHubspotByJlid`), 1:1/1:2 toggle (1:2 asks for a second JLID + which learner's class link to use, invites both), start date, total classes — confirms via the existing `checkBookingConflicts()` → `bookClassesWithNewTeacher()` pair, no new booking logic.
- Clicking a **booked** slot opens Manage Booking: shows learner/teacher/course/slot, and now supports the merged Edit flow the user asked for — pick a new teacher and/or new day/time, Save cancels the old series (`cancelBookedClasses`) and books fresh (`bookClassesWithNewTeacher`) in one step — plus a separate explicit Cancel confirmation for removing remaining sessions outright.
- Old Phase 1 dropdown-based booking form and its `bkc*` DOM (JLID field, session-group builder, bookings list) are fully replaced by the grid; the `'bookClasses'` branch in the shared `createClassSessionGroup()`/`_updateSessionGroupCET()` helpers is now unused dead code (left in place — additive, harmless, shared with Migration/Onboarding which still use it).
- **Not yet built**: mini month-calendar date picker (using a plain date input + Prev/Next for now), drag-to-resize, and a full month/day view toggle — deferred, not requested.

---

## [2026-08-02] — New Standalone "Book Classes" Page — Phase 1 (V8.50)

### Class booking no longer requires going through Migration (`Index.html`, `JavaScript.html`)
- User asked for classes bookable independently, matching a Google-Calendar-style mockup workshopped in chat (full timezone list, JLID fetch confirming course, 1:2 support, subscription dates, inline edit/cancel).
- **Phase 1 shipped now**: a new sidebar page ("Book Classes") with JLID fetch, teacher/course selects, the same weekly-session builder used in Migration (extended to a new `bookClasses` prefix in the shared `createClassSessionGroup()`/`_updateSessionGroupCET()` functions — additive only, Migration/Onboarding untouched), a searchable global timezone field, start date, total-classes count, and an "Existing Bookings for this Learner" list with per-row Cancel.
- **Deliberately reuses the exact same backend** the Migration form's "Book Classes with New Teacher" widget already calls — `checkBookingConflicts()`, `bookClassesWithNewTeacher()`, `getBookingLogForJlid()`, `cancelBookedClasses()` — no new server-side booking logic, so this inherits the same conflict-checking and calendar-write behavior that's already been in production.
- Caught a real ID collision before shipping: `bc*` was already used by the existing Bulk Certificates page (`bcJlid`, `bcLearnerName`) — renamed the whole new feature to `bkc*` throughout, verified via a script (not by eye) that every new element ID and function name is unique, and that DOM nesting balances.
- **Not yet built** (Phase 2+, separate work): the actual visual week-grid showing real per-hour open/booked slots (needs a new backend function to enumerate a teacher's calendar — doesn't exist yet), live timezone-converted display, the 1:2 second-JLID flow, and inline Edit/Reschedule on an already-booked event. This page currently books the same way the Migration widget always has — pick day/time from dropdowns, not a visual calendar.

---

## [2026-08-02] — Revert V8.46: Footer Belongs Pinned to the Bottom (V8.49)

### Misdiagnosed the original complaint (`Styles.html`)
- V8.46 removed `.page-content { flex: 1 }` and `.app-footer { margin-top: auto }`, assuming the gap above the footer on short pages was a bug. It wasn't — that's normal sticky-footer behavior. Removing it left the footer floating right after short content instead, with a large dead zone below it down to the actual window edge on every page — visibly worse, confirmed by the user across New Communication, Kit Tracking's Pivot Report, and Asking Address tabs.
- Reverted both properties to their original values. The real fix for the login-page white-strip issue (V8.47, pinning `html`/`body` to `height: 100%`) is unrelated and stays in place.

---

## [2026-08-02] — Order Details Modal: Faster + Smoother Loading (V8.48)

### Same class of bug as the address page (V8.35), found in a different call site (`KitTrackingService.js`, `JavaScript.html`)
- User: Order Details modal takes 2-3s to open. Two real costs found:
  1. `getKitOrderDetails()` called `fetchHubspotByJlid(jlid)` without `skipChurnCheck` — every open paid for an unused HubSpot ticket search (churn-risk data this panel never displays), same wasted call fixed on the public address page in V8.35 but missed here.
  2. `_getStructuredAddressForJlid()` read all 9 columns for every row in the (append-only, ever-growing) Learner Address Submissions log just to match one JLID — now reads only the JLID column first, then a small 5-column read for just the matching row.
- Can't measure this one directly (it's a `google.script.run` call, not a public HTTP endpoint like the address page was) — fixed on the same evidence-based reasoning as V8.35, not verified with a before/after number this time.
- Loading state also replaced: bare spinner → shimmering skeleton rows (reusing `.kt-skeleton-line` from V8.43) with a fade-in on the real content, so the wait (however long it ends up being) reads as active loading rather than a dead pause.

---

## [2026-08-02] — Fix Blank Strip Below Login Screen Too (V8.47)

### V8.46 only covered the post-login app shell — login page uses a separate container (`Styles.html`)
- User: gap still visible, this time on the login screen itself. `.login-container` (the login page's own root, separate from `.main-content` fixed in V8.46) already had `height:100vh; overflow:hidden`, so in principle it should clip exactly to the viewport — but `body` itself had no explicit height, so if body's natural height ended up taller than the container by even a little, its own light-grey background (`--light: #f4f5f7`) would show through below as a blank strip.
- `html`/`body` now pinned to `height: 100%` with `overflow-y: hidden` on body — neither can ever be taller than the viewport, so no container's background can show through beneath it. Verified safe first: the other full-page views (Kit Tracking, Course Planner, Migration Center, Operations, Persona, Bulk Certificates) are properly nested inside `.main-content`, which has its own independent `overflow-y: auto` — they don't rely on body-level scroll, so hiding overflow on body doesn't break them.

---

## [2026-08-02] — Fix Empty Gap Before Footer on Short Pages (V8.46)

### `.page-content` was force-stretched to fill the viewport regardless of content (`Styles.html`)
- User: large blank space appearing before the footer bar when scrolling, on both the New Communication form and the Recent Activities feed.
- Root cause: `.page-content { flex: 1; }` inside the `.main-content` flex column always stretched the active page to fill 100% of the remaining viewport height, and `.app-footer { margin-top: auto; }` pinned the footer to the very bottom of that stretched space — regardless of how much actual content there was. This became more visible after the form redesigns (V8.41/42) made several pages noticeably shorter than before.
- Removed both: `.page-content` now sizes to its own content (`flex: 0 0 auto`), and the footer just follows the content naturally instead of being pinned to the viewport bottom. Pages long enough to fill the viewport still end up with the footer at the bottom naturally; short pages no longer leave a dead gap above it.

---

## [2026-08-02] — Custom Currency Totals Weren't Actually Converting (V8.45)

### The real bug behind "why is DKK showing 1788 instead of ~13366" (`InvoiceService.js`, `JavaScript.html`)
- The V8.44 fix made the conversion *rate* display correctly, but the pricing calculation had a separate, deliberate gate: `calculateInvoicePricing()` (server, used by both Invoice Generator and Onboarding+Invoice) and its client-side preview twin only ever multiplied the total by the conversion rate for **INR/PKR/BDT** — every other currency, including anything picked via Custom Currency, displayed the raw EUR number with a different currency symbol swapped on. That's why 1788 (the EUR total) stayed 1788 with a "kr" prefix instead of becoming ~13366 DKK.
- Fixed in 3 duplicated spots (2 server: `calculateInvoicePricing()` + its validation twin in `InvoiceService.js`; 1 client: `calculateInvoicePricingClient()` in `JavaScript.html`) — conversion now applies whenever `currency === 'CUSTOM'`, regardless of which code is picked, not just when the resolved code happens to be INR/PKR/BDT. Direct dropdown picks of GBP/USD/etc. (not via Custom Currency) are intentionally left unconverted — that policy wasn't part of what was asked to change.
- Added `_getRawConversionRate()` — an ungated version of the existing `getConversionRate()` for this purpose specifically; left `getConversionRate()` itself untouched since HubSpotService.js relies on its INR/PKR/BDT-only gate for unrelated discount/churn analytics, and widening it there would have silently changed that too.

---

## [2026-08-02] — Custom Currency Conversion Rate Was Never Wired Up (V8.44)

### Fixed missing conversion value for DKK and every other custom currency (`Index.html`, `JavaScript.html`)
- User: selecting DKK via "Custom Currency" showed no conversion value at all. Root cause: `handleCurrencyChange()` only auto-fills a live rate for the 3 hardcoded direct-converted currencies (INR/PKR/BDT) — the actual custom-currency **code** dropdown (where DKK gets picked, revealed only after choosing "Custom" in the main currency select) had no `onchange` handler at all, on either the Onboarding or Invoice Generator form. Selecting any custom currency left the rate blank by design, not just for DKK.
- New `handleCustomCurrencyCodeChange(prefix)` — fires on the custom-currency-code select, auto-fills the rate input via the same `getConversionRateClient('EUR', code)` helper already used for INR/PKR/BDT, and shows "Live rate: 1 EUR = 7.4500 DKK" under the field. Works for every currency in the fallback table, not just DKK.
- Invoice Generator's rate-info element was also misnamed (`customCurrencyRateInfo` instead of `invoiceCustomCurrencyRateInfo`, inconsistent with every other field on that form) — renamed for consistency; confirmed nothing else referenced the old id.

---

## [2026-08-02] — Instant WhatsApp Chat Open + Smoother Kit Fetch (V8.43)

### Fixed a real popup-blocker risk, not just a feel issue (`JavaScript.html`, `Styles.html`)
- User: "hs whatsapp links needs to popup and open instantly not load." Root cause found in `pwbOpenChat()` — it called `window.open()` only *after* a `google.script.run` round trip resolved. Browsers block `window.open()` calls that aren't a direct synchronous result of the click, so this wasn't just slow — it could silently fail to open at all, not just feel laggy.
- Fixed: opens a blank tab **synchronously** inside the click handler (shows "Opening WhatsApp chat…"), then redirects that same tab to the real WATI/wa.me link once it resolves. Feels instant and can no longer be popup-blocked.
- Kit Tracking's JLID fetch (`ktFetchByJlid`) — the abrupt hidden→spinner→result swap replaced with a shimmering skeleton placeholder (new `.kt-skeleton-line`, reusing the existing shimmer animation from elsewhere in the app) and a fade-in (`.fade-in`, already existed) on the result, matching the smoother feel of the New Communication redesign instead of content just popping in.

---

## [2026-08-02] — Concept C Rolled Out to Remaining 4 Forms (V8.42)

### Migration, Invoice Generator, Minecraft, Roblox all restructured (`Index.html`)
- Same reusable rail + icon-badge-section pattern from V8.41 (Onboarding) applied to the rest, per explicit request to redesign all forms.
- **Migration** (~15 fields, the most custom-styled form — WhatsApp contact picker, booking/slot-suggester blocks): 5 sections — Learner & Contact, Teacher & Booking, Course & Reason, Class & Schedule, Communication.
- **Onboarding Email & Invoice Generator** (~30 fields, the heaviest form): 5 sections — Core Information, Schedule & Links, Financial & Invoice, Attachments, Send Options — reusing the form's own pre-existing `<h3>` section boundaries rather than inventing new groupings.
- **Minecraft / Roblox** (4 fields each): 2 sections each — Learner & Recipient, Attachments & Notes. Kept the rail for consistency even though these are short enough not to need scrolling.
- Field order was preserved exactly within each section — no field was moved relative to its neighbors, only wrapped into section/rail markup, to avoid any risk to JS behavior that might depend on DOM structure.
- Caught and fixed two off-by-one div-nesting mistakes during this pass (Migration's Schedule→Communication transition, Invoice Generator's Core→Schedule transition) via a repeatable div-balance script, not by eyeballing — every tab re-verified individually plus the whole `communicationPage` end to end (final depth 0), and every field `id` re-confirmed present exactly once (two `data-form-id`/`data-container-id` substring matches were false positives, not real duplicates).

---

## [2026-08-02] — Onboarding Form → Concept C: Anchor Rail + Icon-Badge Sections (V8.41)

### Reusable "concept C" pattern established (`Index.html`, `JavaScript.html`, `Styles.html`)
- User picked concept C from the 7 form-layout mockups. Onboarding form rebuilt as the reference implementation: sticky left rail (Learner / Class & Schedule / Internal Assignment) + each section as its own card, headed by a colored icon badge matching the New Communication launcher cards.
- New reusable classes (`.formc-shell`, `.formc-rail`, `.form-section`, `.sec-icon` + color variants `c-pink`/`c-teal`/`c-amber`/`c-blue`) — built generic so the same pattern drops onto Migration, Invoice Generator, Minecraft, and Roblox without new CSS.
- `initFormRailScrollspy()` — clicking a rail link smooth-scrolls to that section; an `IntersectionObserver` highlights whichever section is currently in view as you scroll, without a page reload. Runs automatically whenever `commOpenPanel()` opens a tab with a rail; harmless no-op for tabs without one.
- Every field's `id`/`name`/`class` unchanged from V8.40 — only the wrapper structure changed. Div-balance and per-field-ID checks re-verified clean.
- Migration, Invoice Generator, Minecraft, Roblox still pending — same pattern to be applied next.

---

## [2026-08-02] — Redesign New Learner Onboarding into Grouped Sections (V8.40, preview)

### First of 6 forms restyled — preview before rolling out to the rest (`Index.html`, `Styles.html`)
- User explicitly asked for the forms themselves to be redesigned too, not just the New Communication container (V8.38/39). Confirmed direction: grouped sections with headers, one form first to approve before doing all 6.
- Onboarding form (11 fields) restructured into 3 labeled sections — Learner, Class & Schedule, Internal Assignment — each its own `.form-grid`, under a new `.form-section-title` header style.
- Every field's `id`, `name`, and `class` is byte-for-byte unchanged — only reordered/regrouped and wrapped in new section divs. Verified no `id` was duplicated or dropped, and DOM div nesting still balances.
- `.form-container-wide` (960px, up from the shared 800px cap) applied only to this form via a second class, not a change to the global `.form-container` rule other pages rely on.
- Migration, Invoice Generator, Minecraft, Roblox, and Scheduled are unchanged pending approval of this direction.

---

## [2026-08-02] — New Communication: Full-Page Takeover, Bigger Cards (V8.39)

### Follow-up to V8.38 based on first look (`Index.html`, `JavaScript.html`, `Styles.html`)
- User feedback: the right-edge slide-over drawer felt "distracting," and the launcher cards were small and bunched in the top-left, leaving the page looking mostly empty.
- Removed the slide-over/backdrop entirely — clicking a card now replaces the grid in place with the form, full page width (`#commPanelsWrapper` is a normal in-flow block, no `position: fixed`, no drawer animation, no width variants needed since it's always full width). "← New Communication" button at the top returns to the grid.
- Launcher cards enlarged (280px+ tiles, 60px icons, more padding) and given a per-card accent color, so the grid reads as a real landing page instead of a sparse row in the corner. 3-column layout kicks in above 1400px so it fills wide screens too.

---

## [2026-08-02] — New Communication Redesign: Launcher Grid + Slide-Over (V8.38)

### Replaced the static horizontal tab bar with concept B from the design review (`Index.html`, `JavaScript.html`, `Styles.html`)
- User picked "B — launcher grid" from 6 mocked-up concepts and asked to implement it, on condition every existing form field is preserved.
- Landing view is now a card grid (`#commLauncherGrid`) — one card per send type (Onboarding, Migration, Invoice Generator, Minecraft, Roblox, Scheduled). Clicking a card opens that form as a slide-over panel (`#commPanelsWrapper`) instead of switching a horizontal tab.
- **No form fields were touched or moved** — every existing `.tab-content` div (`onboardingTab`, `migrationTab`, `onboardingParentTab`, `minecraftTab`, `robloxTab`, `scheduledTab`) keeps its exact original markup/IDs, just wrapped in the new slide-over shell. All existing dropdown-population, validation, and submit logic is untouched.
- Migration and Invoice Generator (the two field-heavy forms — ~15 and ~30 fields respectively) get a wide panel (900px, `.comm-wide`); the lighter forms (Onboarding ~9 fields, Minecraft/Roblox ~4 each) use a compact 460px slide-over — flagged as a real sizing constraint during the design review rather than forcing one width on everything.
- `switchCommunicationTab()` (the existing tab-switch function, called from ~7 places across the app including cross-page "jump to migration" shortcuts) now also opens the panel automatically — every existing caller gets the new slide-over behavior for free, no other call sites needed changes.
- Old `.page-tabs` bar kept in the DOM (hidden) rather than deleted, in case of a rollback.

---

## [2026-07-30] — "Parent Purchased (Reimburse)" Flow (V8.37)

### New action for address-issue/out-of-stock cases where the parent buys the kit themselves (`KitTrackingService.js`, `HubSpotService.js`, `JavaScript.html`, `Index.html`)
- User's workflow: sometimes JetLearn asks the parent to buy the kit locally (address issue or regional out-of-stock) and reimburses once they share the invoice — this had no tracking anywhere.
- New "Parent Purchased" button next to "Mark Order Placed" (both the main table and Asking Address sub-tab) opens a modal for Reason (Address/Delivery Issue, Out of Stock in Region, Other), Purchase Date, Amount Paid, Invoice/Proof Link, Sent By.
- `markKitReimbursement()` writes the amount into the **same** `PRICE`/`SITE`/`SENT_BY` columns the normal Sent-By-Us flow uses (per explicit instruction — must show up in existing expense views unchanged), plus 7 new dedicated columns (`REIMBURSEMENT`, `REIMBURSEMENT_AMOUNT`, `REIMBURSEMENT_INVOICE_LINK`, `REIMBURSEMENT_REASON`, `REIMBURSEMENT_STATUS`, `REIMBURSEMENT_REQUESTED_AT`, `REIMBURSEMENT_PAID_AT`) for invoice/status tracking on top. Accumulates `learning_kit_cost` on the deal same as normal orders. No parent-facing WhatsApp (they already have the kit).
- `markKitReimbursementPaid()` — "Mark Reimbursed" button closes out a pending entry once ops actually pays the parent back.
- New sidebar badge (`kitReimbursementBadge`, purple) + notification-bell entry, following the same live-refresh pattern as the address-received badge.

---

## [2026-07-30] — Mark Order Placed: Fill Price/Reason/Subscription/Roadmap/Sent By (V8.36)

### Rows created via the address-first pipeline were missing 6 columns (`KitTrackingService.js`, `JavaScript.html`)
- User reported "JetLearn Sends" rows placed via Mark Order Placed had Price/Country/Site/Reason/Subscription/Roadmap/Sent By all blank. Root cause: `_createBareKitRow()` (used when an address request starts the pipeline before an order exists) only ever writes Learner/Kit/JLID — the older "Add Kit Entry" flow is the only place that ever asked for the other 6 fields, and `markKitOrderPlaced()` never collected or wrote them.
- Added named `KIT_COL` constants for `COUNTRY`(4)/`PRICE`(5)/`SITE`(6)/`REASON`(12)/`SUBSCRIPTION`(13)/`ROADMAP`(14)/`SENT_BY`(15) — previously only used as raw column-number literals inside `addKitEntry()`.
- "Mark Order Placed" modal now also asks for Price, Reason to Send, Current Subscription, Roadmap, and Sent By (same dropdown options as Add Kit Entry). **Country and Site are auto-filled** (from the HubSpot deal's country and the selected store, respectively) rather than asked again — ops already gave the address, no need to re-ask.
- If a price is entered, `learning_kit_cost` is accumulated on the HubSpot deal the same way `addKitEntry()` already does, so address-first orders show up in kit-cost totals too. Deal note also now includes price/reason/sent-by.

---

## [2026-07-30] — Address Page Load: ~15s → ~6s, Measured (V8.35)

### Real profiling, not guesses (`Code.js`, `KitTrackingService.js`, `HubSpotService.js`, `LearnerAddressFormService.js`)
- Two earlier attempts today (V8.33 contact-call dedup, V8.34 lock-timeout cut) did NOT move the measured load time at all (15.3s → 14.9s, noise-level) — flagged honestly rather than claimed as fixed. Added temporary server-side timing instrumentation to the `addressFormContext` API response instead of guessing further.
- Real breakdown found: `recordKitAddressLinkOpen()` — pure open-count analytics tracking — was costing **~6.4s** of the ~15s load, and `fetchHubspotByJlid()` (used for the actual page data) another **~4s**.
- **`_findOpenKitRowByJlid()`**: was reading **all 41 columns for every row** in the Kits sheet just to match one JLID column (~3.7s alone). Now reads only the JLID column to find candidate rows, then a tiny 2-field read only for actual matches.
- **`recordKitAddressLinkOpen()`**: batched 3 contiguous columns (LINK_OPEN_COUNT/LINK_FIRST_OPENED_AT/LINK_LAST_OPENED_AT) into one read + one write instead of ~5 separate `getRange().getValue()/setValue()` round trips.
- **`fetchHubspotByJlid()`**: was unconditionally running a churn-risk ticket search (HubSpot tickets/search, limit 100, sorted) that the address page never uses. Added an optional `skipChurnCheck` param (default off — every other caller unaffected), used by `getAddressFormContext()`.
- Measured end-to-end: **~15s → ~6s** server-side (verified by hitting the live endpoint directly before/after each change, not assumed). Remaining ~6s is legitimate HubSpot API round trips (deals/search + contact lookup) and the JLID row-scan, which now reads far less data than before but is still an O(n) linear scan over the Kits sheet — a next-step optimization would be an indexed JLID→row cache if this needs to go faster still.

---

## [2026-07-30] — Faster Address Page: 5 HubSpot Calls Down to 3 (V8.33, `HubSpotService.js`, `LearnerAddressFormService.js`)

- User asked why the public "confirm your address" page felt slow, then asked to lower it.
- Root cause: `getAddressFormContext()` was making its own associations lookup + contact GET to fetch address/city/state/email — duplicating work `fetchHubspotByJlid()` had *already* done one line earlier via `getBestPhoneNumberForDeal()` (which does its own associations + contacts/batch/read to get the phone number). Same contact, fetched twice.
- `getBestPhoneNumberForDeal()` now requests `email`/`address`/`city`/`state`/`zip`/`country` in the same contacts/batch/read call (free — same request, more fields) and caches the full contact record per dealId (`_contactRecordByDealIdCache`). `getAddressFormContext()` reuses that cached record instead of re-fetching, falling back to the original 2-call path only if the cache is somehow empty.
- Address-page load chain: deals/search → contact associations → contacts/batch/read (3 calls), down from 5. Should meaningfully cut the "waiting for form to load" delay parents see.

---

## [2026-07-30] — Fix False-Positive Address-Received Spam (V8.32)

### Root cause: two competing address-collection systems (`KitTrackingService.js`)
- User reported parents getting duplicate "we've received your address" WhatsApp messages minutes after (and again hours after) an address request, without ever touching the new public portal.
- Root cause: the legacy 1-minute poll (`pollPendingKitAddresses` → `checkKitAddressReply` → `_fetchContactAddress`) checked HubSpot's **contact-level** `address`/`city`/`state` properties. Those persist across every kit a family has ever ordered — so once *any* parent had *ever* had an address saved (from a prior kit, any time in the past), every future "Ask for Address" request for a *different* kit self-confirmed off that stale leftover value on the very next poll cycle, regardless of whether the parent submitted anything new. Re-asking later re-triggered the same false positive.
- `pollPendingKitAddresses()` gutted to a no-op — the reliable signal is now exclusively `_bridgeAddressToKitTracking()` (fires once, on an actual public-form submission) or an explicit "Yes, Same Address" WhatsApp reply (`handleKitAddressReconfirmReply`).
- The manual "Check Reply" button (`checkKitAddressReply`, Add Kit modal) had the identical flaw — rewritten to read this row's own `ADDR_STATUS`/`DELIVERY_ADDRESS` (only ever set by the two legitimate paths above) instead of polling HubSpot contact fields, and no longer re-sends a confirmation (the bridge/reconfirm path already sent it once).

---

## [2026-07-30] — Send Proper Tracking-Link Template on Order Placed (V8.31)

### `markKitOrderPlaced()` now fires `kit_tracking_link_v1` (`KitTrackingService.js`, `JavaScript.html`)
- User correctly flagged that the order-placed flow was cramming the Track My Kit link into the `address` variable of `kit_order_placed_notice_v2` as a workaround, instead of using the dedicated, already-approved `kit_tracking_link_v1` template (which has its own `track_link` variable) — the same one the "Send Tracking Link" button already uses via `sendKitTrackingLinkWhatsApp()`.
- Now sends both templates independently on order placement: the order notice (good news + delivery address) and the tracking-link message, each tracked separately (`waStatus`/`waTrackStatus`) so a failure in one doesn't mask the other or block the sheet write.
- Frontend toast updated to report both sends' status individually instead of one combined WhatsApp status.

---

## [2026-07-30] — Mark Order Placed: HubSpot Note/Status + Visible WATI Gaps (V8.30)

### `markKitOrderPlaced()` no longer only touches the sheet (`KitTrackingService.js`)
- User feedback: after using "Mark Order Placed," neither the HubSpot deal note nor the kit-status property was updated, and the parent never got a WhatsApp message — but the UI still said "Parent has been notified via WhatsApp" regardless.
- Now adds a `[Kit Order Placed]` note to the deal (store/ETA/tracking) via the existing `_addNoteToDeal`, and attempts a `kit_status` property patch (`'Ordered'`) via the existing `_updateHubspotKitStatus` — both best-effort, logged, never block the sheet write.
- The WATI send success/failure is no longer swallowed — `markKitOrderPlaced()` returns `hsNoteStatus`/`hsStatusStatus`/`waStatus`, and the frontend toast now says exactly what happened ("Order Placed — with gaps: WhatsApp not sent (failed: ...)") instead of always claiming success.
- Likely root cause of the WhatsApp gap: `kit_order_placed_notice_v2` may not be an approved WATI template yet (flagged as a standing risk when the address/order pipeline was built — new templates need manual creation + Meta approval in the WATI dashboard). The new gap-reporting will make that visible per-order instead of silent.

---

## [2026-07-30] — Fix Off-By-One Date Bug in Mark Order Placed (V8.29)

### Order Date defaulted to yesterday (`JavaScript.html`)
- `ktOpenMarkOrderPlaced()` and `openAddKitModal()` built today's default date via `new Date().toISOString().split('T')[0]` — `toISOString()` converts to UTC first, so in timezones ahead of UTC (e.g. IST) the date field silently defaulted to the previous day while other timestamps written by the same action (`ORDER_PLACED_AT`, `NUDGE_STAGE_AT`) used the correct local day. Root cause of the reported "Mark Order Placed filled wrong date" — 29/7 shown for Date of Order against 30/7 everywhere else.
- Fixed both to build the date string from local `getFullYear()/getMonth()/getDate()` instead, matching the pattern already used elsewhere in the file (`_taskDateKey`).

---

## [2026-07-30] — Live "Address Verified" Notification (V8.28)

### Sidebar badge + toast instead of relying on the notification bell (`HubSpotService.js`, `KitTrackingService.js`, `JavaScript.html`)
- User feedback: bell dropdown is easy to forget to check. Kit Tracking already had a `kitAddrReceivedBadge` on the sidebar menu item, but it only refreshed when the Kit Tracking page itself was opened.
- `getKitBadgeStats()` — thin wrapper around `getKitTrackingData()` returning just `stats`, cheap enough to poll in the background.
- Frontend `refreshKitBadgesInBackground()` — runs on login and every 2 minutes, updates the sidebar badges live (no need to open Kit Tracking), and fires a toast ("N kit address(es) ready to order") the moment the addr-received count increases.
- Also added a `kit_addr_received` entry to the existing `getNotifications()` bell aggregator, so it shows there too for anyone who does use it.

---

## [2026-07-30] — Structured Address Fields in Order Details (V8.27)

### Order Details panel now shows Address/City/State/Postcode separately (`KitTrackingService.js`, `JavaScript.html`)
- `_getStructuredAddressForJlid(jlid)` — new helper, reads the latest matching row from the "Learner Address Submissions" sheet (newest-first, handles resubmits), returns structured `address/city/state/postalCode/country`.
- `getKitOrderDetails()` now merges these into its response (`addressLine`, `city`, `state`, `postalCode`), falling back to the flattened `deliveryAddress` string when a JLID never came through the public form (e.g. address typed manually in Add Kit Entry).
- `ktOpenOrderDetails()` renders separate labeled rows (Address Line 1 / Town-City / State-County / Postal Code) each with its own copy button, matching Amazon's own "Add an address" form order, instead of one combined block — per explicit user feedback that a single copy-paste block can't feed multiple separate form fields.

---

## [2026-07-27] — Switch Certificate Template to New Canva Designs (V8.16–V8.17)

### New certificate backgrounds sourced from Canva, hosted on GitHub (`CertificateService.js`)
- The old template's 3 slides were hand-built from individual Slides shapes/icons on an 11x8.5in Letter page. New designs came from Canva (cloned, sample text stripped, exported as clean 2048x1447px PNGs, hosted at `github.com/legitshocky/Jet-learn-Images` via jsDelivr — same CDN pattern already used for the JetLearn logo).
- `applyCanvaCertBackgrounds()` — one-time function: strips the old hand-built shapes/icons off each of the 3 slides (keeping only the `{{learnerName}}`/`{{courseName}}`/`{{year}}` text boxes), inserts the new images as full-bleed backgrounds.
- **Discovered Slides has no API to resize an existing presentation's page dimensions** — only settable at creation time. So `applyCanvaCertBackgrounds()` alone left the new 2048x1447 (1.415 ratio) artwork stretched into the old 792x612pt (1.294 ratio) page.
- `rebuildCertTemplateAtCorrectSize()` — creates a brand-new presentation at the artwork's true 1536x1085.25pt size (via the newly-enabled Advanced Slides Service, `appsscript.json`), copies the 3 background-swapped slides in, rescales every element — undistorted, true full-bleed.
- `CERT_TEMPLATE_ID` now points at the new file (`1Z_UivNYiPNlJGEqsvvQs5Q1DH4ZXgkf9l7OgaNJCHDk`); the original template ID is noted in the file header as fallback/history. No other code changed — `sendCourseCertificateEmail`/`sendBulkCertificates` were already agnostic to what's actually in the template file.

---

## [2026-07-27] — Button-Variant Tracking Link Fallback (V8.15)

### `sendKitTrackingLinkWhatsApp()` now tries two templates (`KitTrackingService.js`)
- Meta sometimes rejects a bare URL sitting in template body text but allows the same URL as a CTA button. Now tries `kit_tracking_link_v1` (body variable `{{track_link}}`) first; if that fails, falls back to `kit_tracking_link_btn_v1` (dynamic-URL button, `{{1}}` = JLID only, base URL fixed on the button in WATI). Only one needs to exist/be approved in WATI for tracking links to send — neither exists yet, both need manual creation + Meta approval.

---

## [2026-07-27] — Track Button + Send Tracking Link, Email + WhatsApp (V8.14)

### Kits table: "Track" + "Send Tracking Link" buttons (`JavaScript.html`)
- **Track** — opens `jetlearn-kit-links.web.app/track/{JLID}` in a new tab for any row with a JLID, any pipeline stage, so ops can preview exactly what the parent sees.
- **Send Tracking Link** — visible once `ORDER_PLACED` is true; sends the tracking link on demand via both WhatsApp and email in one click (`ktSendTrackingLink()` → `sendKitTrackingLink(rowIndex)`).

### New branded tracking email (`KitTrackingLinkTemplate.html`, `EmailService.js`)
- `getKitTrackingLinkEmailHTML()` / `sendKitTrackingLinkEmail()` — same visual language and multi-recipient handling as the existing address-reminder email, subject `"Track {Learner}'s kit delivery"`.

### New WhatsApp send (`KitTrackingService.js`)
- `sendKitTrackingLinkWhatsApp()` sends template `kit_tracking_link_v1` (named params `ParentName`/`kit_name`/`track_link`) — **this template does not exist in WATI yet**; it needs to be created and Meta-approved in the WATI dashboard before this send will actually go through (same as every other template this project uses). Until then it fails silently, same as the rest of this file's WATI sends.
- `sendKitTrackingLink(rowIndex)` ties it together: looks up the deal via `fetchHubspotByJlid`, sends WhatsApp to the primary contact and email to the primary address (fetchHubspotByJlid doesn't expose the same multi-contact fan-out `sendKitAddressVerifyRequest` uses), returns which channel(s) succeeded.

---

## [2026-07-27] — Carrier Tracking URL Auto-Builder (V8.13)

### Mark Order Placed modal (`JavaScript.html`)
- Amazon has no public API/URL for tracking an individual consumer order (SP-API is seller-side only, and scraping a personal Amazon account would mean handling credentials — off the table). Once Amazon hands off to an actual carrier, though, most of those DO have real public tracking pages.
- Added a **Carrier** dropdown (Blue Dart, Delhivery, DTDC, Ecom Express, XpressBees, FedEx, DHL, UPS, India Post, or manual/Other) next to Tracking Number — picking a carrier + typing the number auto-fills the Tracking URL field (`ktUpdateTrackingUrl()`), still editable by hand. This is what finally makes the "Track →" link on the parent-facing Track My Kit page actually work in practice, instead of sitting dark for lack of a URL.

---

## [2026-07-27] — Order History + Actually Send the Track Link (V8.11)

### `getKitTrackContext()` now returns every kit for a JLID, not just the latest (`KitTrackingService.js`)
- Returns a `kits[]` array (newest first) instead of a single kit — a learner with multiple kit purchases now sees all of them, each with its own timeline. The "Track My Kit" page renders the current one expanded and older ones as a compact "Order history" list below it.

### The tracking link was never sent to parents anywhere — now it rides along in the order-placed WhatsApp (`KitTrackingService.js`, `markKitOrderPlaced()`)
- Nothing previously gave a parent the `jetlearn-kit-links.web.app/track/{JLID}` URL. The `kit_order_placed_notice_v2` template has no spare variable for a link, so it's appended to the existing `address` variable's value (`getKitTrackLink(jlid)`) — no new WATI template/approval needed.

---

## [2026-07-27] — Track My Kit Page + Reconfirm-Reply Diagnostics (V8.09–V8.10)

### New parent-facing "Track My Kit" page (`firebase-hosting/public/track/`, `Code.js`, `KitTrackingService.js`)
- Live at `jetlearn-kit-links.web.app/track/{JLID}` — no Amazon API involved (no public API exists for tracking an individual consumer order); instead shows a friendly timeline (Address requested → Confirmed → Ordered → Delivered) built from what's already in the Kits sheet, plus the tracking number/carrier link entered via "Mark Order Placed" when available.
- New `getKitTrackContext(jlid)` picks the latest row for a JLID regardless of status (unlike the address flow's `_findOpenKitRowByJlid`, which deliberately refuses ambiguous/closed matches) — a delivered or refunded kit still needs to show correctly.
- New `doGet` branch `?api=trackContext` serves this as JSON, same pattern as `addressFormContext`.

### Diagnostics for the reconfirm "No" reply (`KitTrackingService.js`)
- `handleKitAddressReconfirmReply()` previously failed silently if no row matched (wrong `ADDR_STATUS` or phone not in `PHONE_SENT_TO`) — now logs exactly why, including near-misses where the phone matched but the row had already moved off `Requested`.

---

## [2026-07-27] — Fix kit_order_placed_notice_v2 Address Variable (V8.08)

### `address` param was wired to the wrong value (`KitTrackingService.js`)
- `markKitOrderPlaced()`'s WhatsApp notice sent `payload.trackingUrl` (a tracking link, usually blank) as the `address` variable instead of the kit's actual delivery address.
- Now reads `DELIVERY_ADDRESS` directly from the row and sends that — the parent's "your kit is on its way" message will now correctly show the real address it's shipping to.

---

## [2026-07-27] — Real Root Cause Found: Param Name Must Match Template Variable Type (V8.07)

### The actual cause of every WATI rejection this session (`KitTrackingService.js`)
- Isolated testing (`Dummy.js` → `debugTestKitTemplatesNewNumber`) against a fresh phone number showed `kit_address_reconfirm_v2` (named placeholders) succeeded while `kit_address_request_link` and `kit_order_placed_notice` (numbered placeholders, `{{1}}`/`{{2}}`/`{{3}}`) still failed — even sent in isolation, with no sheet/HubSpot involved.
- Root cause: **WATI requires the parameter `name` field to match however the template defines its variables** — literal `"1"`/`"2"`/`"3"` for numbered-placeholder templates, or the exact variable name for named-placeholder templates. Our code was sending descriptive labels (`Parent`/`Kit_name`/`Link`) for both, which only happens to work for named templates. `kit_address_request_link` and `kit_order_placed_notice` use numbered placeholders, so their descriptive labels were silently rejected the entire time — explaining every "cannot have typos or blank text" error this session, across every template that used numbered placeholders (including the original, since-replaced `kit_address_reconfirm`).
- Fixed both `sendKitAddressLinkWhatsApp()` and the `kit_order_placed_notice` send in `markKitOrderPlaced()` to use `"1"`/`"2"`/`"3"` as the parameter names — no template recreation needed for these two, just the send-side fix.
- `kit_address_received_confirmation` (used elsewhere, unaffected) already used `1`/`2` correctly, which is why that one always worked.

---

## [2026-07-27] — Switch to kit_address_reconfirm_v2 (V8.05)

### Root cause found and fixed (`KitTrackingService.js`, WATI dashboard)
- `kit_address_reconfirm` was silently broken — modified after initial approval (unlike its sibling templates, which were never edited post-creation and worked fine), likely a WATI/Meta approval-sync mismatch specific to post-approval edits.
- Fixed by recreating the template fresh as `kit_address_reconfirm_v2` (distinct name, avoids any stale-record collision) with **named** placeholders (`{{Parent}}`, `{{kit_name}}`, `{{address}}`) instead of numbered ones.
- `sendKitAddressReconfirmWhatsApp()` updated to send `kit_address_reconfirm_v2` with parameter names matching the new placeholders exactly (case-sensitive: `kit_name`/`address` lowercase) — named-variable templates require this, unlike numbered templates where WATI maps by array position regardless of the `name` label.

---

## [2026-07-27] — Fix Multi-Contact Reply Matching (V8.01)

### A reply from any guardian on the deal now matches back correctly (`KitTrackingService.js`)
- `requestKitDeliveryAddress()` fans the address ask out to every contact's phone, but `PHONE_SENT_TO` only ever stored one (the primary) — so a reply from a second guardian's number couldn't match anything and was silently ignored.
- `PHONE_SENT_TO` now stores every phone the request/reconfirm went to, comma-joined. `handleKitAddressReconfirmReply()` splits and normalises each number individually before matching (normalising the raw comma-joined string first would have merged all numbers into one unmatchable blob — checked for this specifically).
- `sendKitAddressVerifyRequest()` ("Verify Address" button) now also fans out to every contact on the deal, for the same reason and consistency with the main request flow.

---

## [2026-07-27] — Full Audit: Fix Reconfirm Feature Silently Broken by Dead HubSpot Fetch (V8.00)

Did a full audit of the whole address/order pipeline after a string of reactive fixes — found one serious bug, fixed it, plus three smaller consistency gaps.

### Critical: the yes/no reconfirm feature never actually worked (`KitTrackingService.js`)
- `requestKitDeliveryAddress()`'s "does an address already exist?" check called `_fetchContactAddress()` — the HubSpot contact GET that's been permanently blank since the sensitive-scope discovery (V7.90/91). Since that always returned empty, `existingAddrStr` was always empty too, meaning the `kit_address_reconfirm` yes/no template could **never** actually trigger from a normal request — every request silently fell through to the plain link-ask instead.
- Worse: if the reconfirm somehow did fire and a parent tapped "Yes, Same Address," `handleKitAddressReconfirmReply()` also called the same dead HubSpot fetch and would have written an **empty address** while marking `ADDR_STATUS = 'Received'` — silent data loss.
- Fixed: the existing-address check now reads from our own sheet's `DELIVERY_ADDRESS` (which we already know is accurate) instead of HubSpot. The sheet's address is now preserved (not blanked) specifically when the reconfirm path is used, so "Yes" can just flip the status without needing to re-fetch or rewrite anything.

### Timeline consistency (`KitTrackingService.js`)
- Three older address-capture paths (`handleKitAddressReply`, `pollPendingKitAddresses`, `_handleKitAddressFormWebhook` — all still legitimately used for the "HubSpot Form" link option) never stamped `ADDR_SUBMITTED_AT`, so the row-detail timeline would show no "Submitted" time even though the address was correctly received via those paths. Now all four address-capture paths stamp it consistently.

### Audit method
- Full syntax check across every touched `.js`/`.html` file, cross-referenced every `KIT_COL` write against the derived status logic, traced every `_fetchContactAddress()` call site to confirm which are legitimately still needed (polling for the native HubSpot Form flow) vs. dead, and diffed JS `getElementById` targets against Index.html to catch ID mismatches (none found beyond expected dynamically-created modals).

---

## [2026-07-27] — Fix Stale "Verify Address" Button (V7.99)

### Verify Address button stayed visible pointing at a now-blank address (`JavaScript.html`)
- `requestKitDeliveryAddress()` clears the sheet's `DELIVERY_ADDRESS` when a fresh request goes out (since it's about to be reconfirmed), but `ktRequestAddress()`'s success handler never hid the "Verify Address" button — so clicking it afterward failed with "No address on file," even though the textarea still showed the old (now-stale) address client-side. Now hides the button and clears the textarea display in that same success handler, so the UI matches what's actually in the sheet.

---

## [2026-07-27] — Fix kit_address_request_link WATI Rejection (V7.98)

### Removed `?name=...` query param from the WhatsApp-sent link (`LearnerAddressFormService.js`)
- Live test showed `kit_address_request_link` getting rejected by WATI ("cannot have typos or blank text") whenever the link included `?name=Ahaan%20Padia%20Test%20Deal` — the fallback (`migration_address_template`, which has the old `share.hsforms.com` link hardcoded directly in its static body, unrelated to the new link-choice feature) then fired instead.
- `getAddressFormLink()` no longer appends the `?name=` query string to the short link — it was a purely cosmetic instant-display hint (the page's own API call resolves the real name a moment later regardless) and isn't worth risking template rejection over.

---

## [2026-07-27] — Kit Tracking: Choice of Link (My Page vs HubSpot Form) (V7.97)

### New "Send Link Via" selector (`Index.html`, `JavaScript.html`, `KitTrackingService.js`, `LearnerAddressFormService.js`)
- New dropdown in the Add Kit Entry address section — **My Page** (`jetlearn-kit-links.web.app`, default) or **HubSpot Form** (the older native `share.hsforms.com` link) — applies to both "Request via WhatsApp" and "Copy Address Link."
- `getAddressFormLink(jlid, learnerName, useHsForm)` returns the HubSpot form's static share URL when `useHsForm` is true, reusing the same already-approved `kit_address_request_link` WATI template either way (just swaps which URL fills `{{3}}`).
- `requestKitDeliveryAddress(jlid, kitName, rowIndex, useHsForm)`: when the HubSpot Form option is chosen, always sends the plain link-ask and skips the yes/no reconfirm (that flow's tied specifically to our own page's experience).

---

## [2026-07-27] — Kit Tracking: Fix Legacy-Row Bug, Copy Link, Verify Address (V7.95–V7.96)

### Critical fix: legacy rows wrongly flooding the Asking Address tab (`KitTrackingService.js`)
- The "Asking Address" tab (V7.93) filtered on any non-blank `ADDR_STATUS` + no `ORDER_PLACED` — but old rows created via the legacy Add Kit Entry form set `ADDR_STATUS='Verified'` just from typing an address in at creation time, and never have `ORDER_PLACED` set (that column didn't exist yet). Every already-delivered/ordered legacy kit was getting misclassified as "still asking," and JetLearn Sends was hiding all of them, showing 0 for entire months.
- New `inAddressPipeline` flag requires `ADDR_REQUESTED_AT` to actually be stamped (only happens via the new `requestKitDeliveryAddress()`/`sendKitAddressVerifyRequest()` pipeline) — legacy rows are correctly excluded regardless of their old `ADDR_STATUS` value.

### Address-received date shown in Add Kit Entry (`KitTrackingService.js`, `JavaScript.html`)
- `fetchKitLearnerDetails()` now returns `addressReceivedAt` (from `ADDR_SUBMITTED_AT`), shown under the "Previous address on file" warning so it's clear how stale it is.

### Fixed "Copy Address Link" (`JavaScript.html`)
- `navigator.clipboard.writeText()` was called inside the `google.script.run` async callback — by then the browser's user-gesture flag from the click had expired, so it silently fell back to a jarring native `prompt()`. Replaced with a small modal showing the link in a selectable field with its own "Copy" button — copying now happens on a fresh, direct click, which works reliably.

### New "Verify Address" action (`KitTrackingService.js`, `Index.html`, `JavaScript.html`)
- New `sendKitAddressVerifyRequest(jlid, rowIndex)` sends the yes/no `kit_address_reconfirm` template using the address **already on file in our own sheet** — no HubSpot round-trip (which is blocked anyway). Faster than a full new address request when you already trust the address on file and just want a quick parent confirmation. New "Verify Address" button appears in the Add Kit Entry modal whenever an address is already on file.

---

## [2026-07-26] — Kit Tracking: New "Asking Address" Sub-Tab (V7.93–V7.94)

### Separate tab for the address-request pipeline (`Index.html`, `JavaScript.html`)
- New **"Asking Address"** tab (with a live sidebar-style badge count) sits alongside JetLearn Sends / Parent Will Buy / Pivot Report, showing only rows still waiting on an address — not yet order-placed. Own KPI strip (Total Asking, Awaiting Reply, Address Received, Needs Your Call), own filter bar (stage: Requested / Received / Needs Call, plus search), own table with Address Status, Follow-up Stage (WhatsApp sent / Email nudge sent / Call needed), Link Opened count+timestamp, Requested date, and inline "Mark Order Placed" once received.
- **JetLearn Sends now excludes these rows** (`row.addrStatus && !row.orderPlaced`) — it only shows kits that have actually moved to being ordered, so the two tabs cleanly answer two different questions: "how many are we still waiting on an address for" vs "how many have we actually sent."
- Backend: `getKitTrackingData()` now also returns `nudgeStage`/`nudgeTier` per row and `addressAwaitingReply`/`askingAddressTotal` in `stats`, needed to drive this tab.

---

## [2026-07-26] — Kit Tracking: Check Sheet Not HubSpot, Stop Legacy Trigger (V7.92)

### Check the Kit Tracking sheet before HubSpot for address data (`KitTrackingService.js`)
- `fetchKitLearnerDetails()` (backs the "Fetch" button in Add Kit Entry) now checks the Kit Tracking sheet's `DELIVERY_ADDRESS`/`ADDR_STATUS` first — instant, no HTTP round-trip — since HubSpot's contact address fields are permanently unreachable via this token (confirmed V7.90/91). Falls back to a HubSpot contact GET only if the sheet has nothing (covers an address entered manually in HubSpot's own UI, which doesn't go through our token's scopes). `addressPending` now also prefers the sheet's real `ADDR_STATUS` over the older cache-based guess.

### Stopped triggering the legacy hsforms.com automation (`KitTrackingService.js`)
- `requestKitDeliveryAddress()` no longer PATCHes the deal's kit-status property to `"Asked for address"` — that property change was re-triggering a pre-existing external automation (the native "Kit Address Form", `share.hsforms.com` link) that predates this whole pipeline and produced a confusing duplicate message with old wording. We now own the entire address-request flow through our own WATI templates, so this step was redundant and actively conflicting.

---

## [2026-07-26] — Kit Address Form: Confirmed Scope Ceiling, Simplified to Note-Only (V7.90–V7.91)

### Confirmed: no direct-write path to HubSpot is available with the current token
- `diagFindKitAddressForm()` showed both Forms APIs are also blocked — v2 needs `forms-access`/`form-submissions`/`forms-read`, v3 needs `forms` — neither granted. Combined with the earlier-confirmed sensitive-property block (which also covers plain `email`, not just address), every direct-write path to HubSpot (property PATCH, Forms API submission) is closed off with this token, and none of the missing scopes are obtainable.

### Simplified `submitLearnerAddressForm()` to the one thing that actually works (`LearnerAddressFormService.js`)
- Removed the doomed email-PATCH and Forms-API-submission attempts (both always fail — no point spending API calls confirming that every time). The address is now recorded as a HubSpot deal **Note** only (via `_addNoteToDeal`, unaffected by either scope restriction) — visible directly on the deal in HubSpot. The Kit Tracking sheet remains the actual system of record, as it already was.

---

## [2026-07-26] — Kit Address Form: Submit via HubSpot Forms API (V7.89)

### Bypass the sensitive-property scope via a real Forms submission (`LearnerAddressFormService.js`)
- Forms Submission API writes aren't gated by `crm.objects.contacts.sensitive.write.v2` — only direct CRM property PATCHes are. New `_submitKitAddressHSForm(payload, portalId)` submits the address through HubSpot's native "Kit Address Form" (same form the old hsforms.com link pointed at) via `POST /submissions/v3/integration/submit/{portalId}/{guid}`, same pattern already used for the migration form in `LearnerProgressionService.js`.
- New `_findKitAddressFormGuid()` resolves the form's GUID by scraping it from the share URL's embedded HTML (works without Forms API scope), falling back to a Forms v2 API name search, mirroring `_findMigrationFormGuid()`.
- `submitLearnerAddressForm()` now tries this as the primary write path — if it succeeds, real values land in the actual contact `address`/`city`/`state`/`zip`/`country` fields despite the sensitive-scope block. The email-only PATCH and deal-Note fallback both stay in place regardless, since neither costs anything extra.
- Result is appended to the "HubSpot PATCH Status" audit column for visibility.

---

## [2026-07-26] — Kit Address Form: Root Cause Found + HubSpot Sensitive-Scope Workaround (V7.87–V7.88)

### Root cause found: HubSpot 403, missing sensitive-data scope
- Diagnostics traced the address never appearing on the HubSpot contact to a genuine `403` from HubSpot: `address`/`city`/`state`/`zip`/`country` are classified as **sensitive** contact properties in this portal, and the API token lacks `crm.objects.contacts.sensitive.write.v2` — a scope that isn't available to grant here.
- Added "HubSpot PATCH Status" column to the "Learner Address Submissions" audit sheet (`LearnerAddressFormService.js`) so this kind of failure is visible directly in the sheet going forward — Cloud Logs proved unreliable for capturing `doPost` web-app executions during this investigation.

### Workaround: address goes on a deal Note instead (`LearnerAddressFormService.js`)
- `submitLearnerAddressForm()` now PATCHes only `email` on the contact (not sensitive, still works) and adds the actual delivery address as a HubSpot **Note** on the deal via the existing `_addNoteToDeal()` helper — notes aren't subject to the sensitive-property scope, so the address is still visible directly in HubSpot, just as a note rather than a contact field.
- The Kit Tracking sheet remains the real system of record for the address either way (unaffected by this — that bridge was already working correctly).

---

## [2026-07-26] — Kit Address Form: Fixes + Instant Submit (V7.85–V7.86)

### Fixed: stale "waiting for parent" state after a real submission (`LearnerAddressFormService.js`)
- `_bridgeAddressToKitTracking()` never cleared the `KIT_ADDR_REQ_<phone>` pending-request cache/queue after a successful public-form submission — so `fetchKitLearnerDetails()` kept reporting "waiting for parent" in the Add Kit Entry modal even after the address had already come in. Now clears both on a successful bridge.

### Fixed: silent HubSpot contact PATCH failures (`LearnerAddressFormService.js`)
- The contact-property PATCH in `submitLearnerAddressForm()` used `muteHttpExceptions: true` but never checked the response code — a rejected write (bad property, permissions, etc.) would fail completely silently with no log at all. Now logs the HTTP status and response body on both success and failure.
- Added read-only diagnostic `diagCheckAddressPatchTarget(jlid)` — shows every contact associated with a deal, which one the PATCH actually targets, and that contact's live HubSpot properties, to debug cases where the write doesn't appear to take effect.

### Instant submit — no more waiting on the network (`AddressForm.html`, `firebase-hosting/public/kit/index.html`)
- Both the parent-facing address form and its legacy GAS-hosted twin now show the "Thank you" success screen the instant client-side field validation passes, instead of waiting on the full backend chain (HubSpot lookup → contact PATCH → Kit Tracking bridge → WATI confirmation) to finish first. The backend call still fires and completes in the background; failures are logged to the console for ops rather than shown to the parent, since by that point they've already been told it worked and the JLID was already confirmed valid when the page loaded.

---

## [2026-07-26] — Kit Tracking: Fix Address-First Rows Invisible in Table (V7.84)

### Fixed: bare address-first rows never appeared in the dashboard (`KitTrackingService.js`)
- `_createBareKitRow()` (V7.79) creates a row with no `DATE_OF_ORDER`, but `getKitTrackingData()` silently skips any row without a valid, parseable order date (`if (!orderDate || orderDate < cutoff) return;`) — so address-first rows were being fetched from the sheet but then filtered out of every response, making them permanently invisible in the UI (no "Mark Order Placed" button ever appeared, no way to tell the request even worked).
- Added an exception: rows with `ADDR_STATUS` set, no order date, and no order placed yet are never filtered out, regardless of order date.
- Note: these rows have no `orderMonth` (nothing to derive it from until an order is placed), so they only show under the **"All Months"** filter, not a specific month — expected, since they aren't tied to an order month yet.

---

## [2026-07-26] — Kit Tracking: Yes/No Address Reconfirm (V7.80)

### Quick-reply reconfirm instead of always re-asking from scratch (`KitTrackingService.js`, `Code.js`)
- `requestKitDeliveryAddress()` now checks HubSpot for an existing address before messaging. If one exists, sends the new `kit_address_reconfirm` quick-reply template (buttons: "Yes, Same Address" / "No, Need To Update") instead of the plain address-link ask — still always messages the parent to reconfirm (never auto-trusts a stale address), just faster when nothing's changed.
- New `handleKitAddressReconfirmReply(waId, buttonText)` handles the tap: "Yes" flips `ADDR_STATUS` to `Received` immediately using the address already on file (unlocking "Mark Order Placed"); "No" sends the normal `kit_address_request_link` short link to collect a fresh one.
- Routed via a new `KIT_ADDR_RECONFIRM_BTNS` exact-match list in `doPost`'s WATI webhook handling (`Code.js`), checked *before* the fuzzy free-text matcher — otherwise "Yes"/"No" would get misread as delivery-confirmation replies ("yes" is in the fuzzy "Kit Received" word list).
- **Manual step required**: new WATI template `kit_address_reconfirm` needs creating + approval in the WATI dashboard, with buttons labeled exactly `Yes, Same Address` and `No, Need To Update` (must match verbatim — the code routes on exact button text).

---

## [2026-07-26] — Kit Tracking: Address Request Works Before a Kit Row Exists (V7.79)

### Fixed: requesting an address before placing an order silently skipped all tracking (`KitTrackingService.js`)
- The "Request via WhatsApp" button in the Add Kit Entry modal calls `requestKitDeliveryAddress(jlid, kitName, 0)` — `rowIndex=0` because no row is saved yet. All of the new pipeline stamping (`ADDR_REQUESTED_AT`, `NUDGE_TIER`, `NUDGE_STAGE`) only ran when `rowIndex > 0`, so requesting an address before saving a full order entry sent the WhatsApp/email but left the Address column, timeline, and nudge system completely blind to it.
- `requestKitDeliveryAddress()` now: reuses an existing open row for the JLID if one exists, otherwise calls new `_createBareKitRow(jlid, learnerName, kitName)` to create a minimal row (Learner + Kit + JLID only, no order details, no HubSpot kit-status change) — so address-first workflows now get full tracking from the very first click. Order/store details get filled in later via "Mark Order Placed", which already requires `ADDR_STATUS === 'Received'` first.

---

## [2026-07-26] — Kit Tracking: Always-Visible Address Column (V7.78)

### New "Address" table column (`Index.html`, `JavaScript.html`)
- Previously, address progress (`addr_received_pending_order`) only appeared in the `Status` column, and only when a row wasn't already Delivered/Awaiting/Overdue — so most rows showed nothing about their address state at all.
- Added a dedicated **Address** column between Parent Response and Status, visible on every row regardless of delivery status: Not asked / Requested / Received / Verified / From HubSpot, plus "Order placed" and "👁 opened N×" sub-lines when relevant.
- Added `addr_received_pending_order` to the Status filter dropdown.

---

## [2026-07-26] — Multi-Contact Kit Address Requests + Certificate Emails (V7.77)

### WhatsApp + email fired together, to every contact on the deal (`KitTrackingService.js`)
- `requestKitDeliveryAddress()` now uses the already-existing `getPhoneNumbersForDeal(dealId)`/`getEmailsForDeal(dealId)` (HubSpotService.js) to reach **every** associated contact (both parents/guardians), not just the primary one — de-duped, primary contact first.
- The branded reminder email now fires **at the same time** as the WhatsApp send (not just as a later no-reply nudge) — both channels go out together at Day 0.
- `sendKitAddressReminderEmail()` (`EmailService.js`) now accepts either a single email or an array — sends one email to all valid, de-duped recipients via a comma-joined `to`. The nudge-stage email (`checkKitAddressNudges`) also now pulls all deal emails instead of just the primary contact's.

### Certificates now email every contact on the deal (`CertificateService.js`)
- New `_resolveAllCertEmails(jlid, fallbackEmail)` looks up the deal via `fetchHubspotByJlid` + `getEmailsForDeal`, merges with whatever email the UI passed in, de-dupes, and returns a comma-joined recipient list.
- Wired into all three certificate send paths: `sendCourseCertificateEmail`, `resendCertificate`, `sendBulkCertificates` (which `resendFailedCertificates` already delegates to) — certificates now reach every parent/guardian contact on the deal, not just one email.

---

## [2026-07-26] — Kit Tracking: Address Link Open/Submit Timeline (V7.76)

### Link-open + submission tracking (`Code.js`, `KitTrackingService.js`, `LearnerAddressFormService.js`)
- New columns on the Kits sheet: `LINK_OPEN_COUNT`, `LINK_FIRST_OPENED_AT`, `LINK_LAST_OPENED_AT`, `ADDR_SUBMITTED_AT`.
- `doGet`'s `?api=addressFormContext` branch (hit every time the public Firebase page loads/reloads) now calls new `recordKitAddressLinkOpen(jlid)` — best-effort, silent, never affects what the parent sees.
- `_bridgeAddressToKitTracking` now stamps `ADDR_SUBMITTED_AT` alongside the existing `ADDR_STATUS`/`DELIVERY_ADDRESS` writes; both it and the open-tracker share a new `_findOpenKitRowByJlid(jlid)` helper (replacing duplicated row-matching logic).
- Row detail expansion in Kit Tracking (`JavaScript.html`) now shows a timeline: 🔗 Link Sent → 👁 Opened (count + first/last time) → ✅ Submitted, so you can see exactly where a parent is in the process.

---

## [2026-07-26] — Kit Tracking: End-to-End Address → Order → Delivery Pipeline (V7.75)

### Bridged the public address form into Kit Tracking (`LearnerAddressFormService.js`, `KitTrackingService.js`)
- `submitLearnerAddressForm()` now calls new `_bridgeAddressToKitTracking(jlid, addressText, hsData)` — matches the learner's latest open (non-refunded, non-delivered) Kit Tracking row and flips `ADDR_STATUS` → `Received`, fills `DELIVERY_ADDRESS`, sends the existing `kit_address_received_confirmation` WATI regardless of which channel the parent used. Ambiguous/no-match cases are logged (`Kit Bridge Status` column on the submission log sheet) rather than guessed.
- The short link (`jetlearn-kit-links.web.app/kit/{JLID}`) is now the real front door for address collection — submitting it drives the whole pipeline below.

### Urgency-tiered nudges for silent address requests (`KitTrackingService.js`)
- New columns on the Kits sheet: `ADDR_REQUESTED_AT`, `MODULE_START_DATE`, `NUDGE_TIER`, `NUDGE_STAGE`, `NUDGE_STAGE_AT`, `ORDER_PLACED(_AT)`, `ORDER_STORE`, `ORDER_TRACKING_NO/URL`.
- `requestKitDeliveryAddress()` now sends via new `sendKitAddressLinkWhatsApp()` (new WATI template `kit_address_request_link` carrying the short link, falls back to `migration_address_template` until the new template is approved in the WATI dashboard) and stamps a frozen urgency tier from HubSpot `module_start_date`: **urgent** (≤7 days to course start) → email nudge same day, call-me nudge next day; **medium** (8–21 days) → email day 3, call-me day 7; **default** (>21 days / unknown) → email day 7, call-me day 14.
- New daily trigger `checkKitAddressNudges()` (run `setupKitAddressNudgeTrigger()` once from the Apps Script editor) — timezone-safe day-math, idempotent via `NUDGE_STAGE` so re-runs never double-send. Email nudge uses a new branded template `KitAddressReminderTemplate.html` (`getKitAddressReminderEmailHTML`/`sendKitAddressReminderEmail` in `EmailService.js`). Call-me nudge emails `hello@jet-learn.com` to prompt a direct call to the parent.

### "Mark Order Placed" action (manual purchase, in-app tracking)
- New server function `markKitOrderPlaced(rowIndex, payload)` — writes `DATE_OF_ORDER`/`ETA` (existing columns, so `sendKitFollowUps()` needs no changes) plus the new order-placed audit trail, and sends a new WATI template `kit_order_placed_notice` ("your kit is on the way") to the parent.
- New UI: "Mark Order Placed" button + modal on rows where the address is Received but the order isn't placed yet, in `Index.html`/`JavaScript.html`.

### UI visibility
- New status chip "📬 Address Received" (`addr_received_pending_order`) and a "📞 Call Parent" flag chip (`needsCall`).
- Two new sidebar counters next to Kit Tracking: address-received-pending-order count (teal) and needs-your-call count (red).

**Manual step required**: two new WATI templates (`kit_address_request_link`, `kit_order_placed_notice`) need to be created and approved in the WATI/Meta dashboard — code falls back to the older template until then. Also run `setupKitAddressNudgeTrigger()` once from the Apps Script editor.

---

## [2026-07-26] — Address Form: Fully Self-Hosted Page, Not a Redirect (V7.73–V7.74)

### Real Static Page Instead of a Redirect (`firebase-hosting/public/kit/index.html`, `Code.js`, `LearnerAddressFormService.js`)
- `jetlearn-kit-links.web.app/kit/{JLID}` now serves the **actual page** directly from Firebase Hosting — no 302 to `script.google.com`, so the address bar never changes
- The static page fetches learner data and submits the form via plain `fetch()` calls against a small JSON API on the GAS backend, instead of `google.script.run` (which only works when Apps Script itself serves the HTML)
- Added `doGet` branch `?api=addressFormContext&jlid=...` (GET, returns JSON, relies on Apps Script's default `Access-Control-Allow-Origin: *` for cross-origin reads) and `doPost` branch `?api=addressFormSubmit` (form-urlencoded body so the browser treats it as a "simple request" and skips CORS preflight, which Apps Script can't answer)
- `firebase-hosting/firebase.json` switched from a `redirects` rule to a `rewrites` rule (`/kit/** → /kit/index.html`) so Firebase serves the file in place rather than forwarding

---

## [2026-07-26] — Address Form: Branded Short Links, Real Logo, Faster Load (V7.71–V7.72)

### Branded Short Links (`LearnerAddressFormService.js`)
- `getAddressFormLink()` now returns `https://jetlearn-kit-links.web.app/kit/{JLID}` — a real WhatsApp-safe short link on JetLearn's own Firebase Hosting site (under the existing `gen-lang-client-0051643037` project, as a separate hosting site so it doesn't touch the other app already using that project)
- Firebase Hosting 302-redirects `/kit/:jlid` straight to the live GAS exec URL (`firebase-hosting/firebase.json`) — no server code, no external shortener API call per link, replaces the earlier is.gd dependency

### Real Logo + Faster Load (`AddressForm.html`)
- Replaced the CSS-simulated yellow "JET learn" badge with the actual JetLearn logo image (already hosted at `cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/Logo.png`, same asset used in `ParentOnboardingTemplate.html`)
- Wrapped the form in an elevated white panel card, refined input/stat-card/spacing polish
- Removed the `window.load` wait (was blocking on fonts/Font Awesome CDN) — script now runs immediately on parse so the form appears instantly instead of flashing a loading spinner first

---

## [2026-07-26] — Address Form: Matched Real JetLearn Branding (V7.63)

### Redesigned to Match Actual Site (`AddressForm.html`)
- Replaced the guessed dark-navy theme (from an inaccurate brand fetch) with the real JetLearn look, based on the actual referral/trial-class page screenshots: warm off-white background, yellow circular "JET learn" logo badge, bold headline with yellow highlighter-marker effect, purple pill CTA, stats row (learners count + Google rating)
- Two-column layout: form on the left, a "what happens next" checklist panel on the right with soft gradient blob decoration

---

## [2026-07-26] — Address Form: Fixed JLID Bug, Landing-Page Redesign (V7.62)

### Fixed: JLID Arriving With Embedded Quote Characters (`AddressForm.html`, `LearnerAddressFormService.js`)
- The form's `<?= JSON.stringify(jlid) ?>` GAS template tag HTML-escapes its output — corrupting the quote characters from `JSON.stringify()` so the JLID landed in the JS variable wrapped in literal `"..."` characters, causing every HubSpot lookup to fail ("No learner found")
- Fixed by switching to the raw/unescaped GAS tag `<?!= ... ?>` (the documented pattern for injecting JSON into inline scripts), plus defensive quote-stripping server-side as a backstop
- Confirmed via char-code logging: the corrupted value had ASCII 34 (`"`) at both ends before the fix

### Landing-Page Redesign (`AddressForm.html`)
- Rebuilt to match JetLearn's actual site branding (checked live): dark navy hero with blue/purple gradient glow, bold "Let's get [Child]'s kit moving" headline auto-filled with the learner's first name, trust row (★4.8 · 12k+ learners · 60+ countries), white floating form card, rounded pill CTA button
- Learner name now shown instantly from the link itself (new `name` URL param) while the server confirms + fetches existing HubSpot data in the background

### Shorter Link Params (`Code.js`, `LearnerAddressFormService.js`, `JavaScript.html`)
- Link shape changed from `?page=addressForm&jlid=X` to `?page=addressForm&r=X&name=Y` (old `jlid=` param still accepted for compatibility)
- "Copy Address Link" now also passes the learner's name from the Kit Tracking form

---

## [2026-07-21] — Public Per-Learner Address Confirmation Form (V7.59)

### New Public Address Form — No Login Required (`Code.js`, new `AddressForm.html`, new `LearnerAddressFormService.js`)
- New unique-link form: `<exec-url>?page=addressForm&jlid=JLxxxx` — opens a standalone page (no app login) showing the learner's name/JLID read-only, and lets the parent fill in only Email, Address, City, State/Region, Postal Code, Country
- Existing HubSpot contact address/email (if any) pre-fills the fields so the parent reviews/corrects instead of retyping from scratch
- On submit: patches the HubSpot contact's `email`/`address`/`city`/`state`/`zip`/`country` properties directly, and logs every submission to a new "Learner Address Submissions" sheet in the Audit spreadsheet for ops visibility
- New "Copy Address Link" button next to the JLID field in Kit Tracking's Add Entry form — builds the link for the loaded JLID and copies it to clipboard, ready to paste into a WATI message or email
- **Action needed**: confirm the web app deployment's "Who has access" is set to allow the parent (not signed into a JetLearn Google account) to open the link without a login prompt — this can't be verified from the deploy CLI, please test with a real JLID and check Apps Script deployment settings if it prompts for sign-in

---

## [2026-07-21] — WATI Template Rename, Updated Cancellation Policy (V7.58)

### Onboarding WATI Template Renamed (`OnboardingChecklistService.js`)
- `OBC_TEMPLATE` changed from `welcome_ob_u` to `onboarding_welcome_policy` — used by the Operations Onboarding checklist's "Send Welcome" step

### Cancellation Policy Link Updated (`ParentOnboardingTemplate.html`)
- Footer "Cancellation Policy" link in the parent onboarding welcome email now points to the new policy document

---

## [2026-07-20] — Learner Ops: Both AI-Coding and Maths Pipelines (V7.57)

### Dynamic Pipeline-Stage Resolution (`LearnerOpsService.js`)
- Pause & Retention previously only covered the AI-Coding Pipeline's hardcoded stage IDs — Maths Pipeline has its own separate stage IDs for the equivalent steps (confirmed via HubSpot: e.g. Maths "15.1 Urge on Pause" = `208671578`, vs AI-Coding's `50954839`)
- Replaced the hand-maintained ID list with a live fetch from HubSpot's canonical `/crm/v3/pipelines/deals` endpoint (cached 30 min), auto-matching pause-flow stages (13., 15.1–15.4) by label across **every** pipeline — no more manually tracking IDs per pipeline, and Maths is now fully covered
- New `clearLearnerOpsPipelineCache()` utility to force a re-fetch if HubSpot pipeline stages ever change

### Subject Column — Coding vs Maths (`Index.html`, `JavaScript.html`)
- Both the New Learner Onboarding and Pause & Retention tables now show a Subject badge per row
- Pause & Retention's stage-count cards combine both pipelines' equivalent stages into one number per step (e.g. "15.1 Urge on Pause" count = AI-Coding + Maths combined) so the summary reads as one retention pipeline, while the table still shows which subject each learner is in

---

## [2026-07-20] — Learner Ops Page: Onboarding, Migration, Pause & Retention (V7.56)

### Repurposed "Teacher Onboarding Tracker" → "Learner Ops" (`Index.html`, `JavaScript.html`, new `LearnerOpsService.js`)
- The old page tracked new-teacher milestones and had never been used (0 teachers, ever) — replaced entirely with a three-tab learner-lifecycle visibility page, sidebar entry renamed "Learner Ops"
- **New Learner Onboarding** — every deal whose payment-trigger date falls in the last 30 days, any stage, showing teacher/course/current stage/welcome-sent/doc-linked/payment date. KPIs: total, payment received, onboarded, welcome sent, missing welcome
- **Migration Activity** — last 30 days of migration tickets (reusing the existing `getMigrationRegistry()`), with from→to teacher, reason, stage, days-in-stage (flagged red at 7+ days stuck), created date
- **Pause & Retention** — live view of the AI-Coding Pipeline's pause stages (15.1 Urge on Pause → 15.2 WIP → 15.3 Pause Save → 13. Retained & Save, or 15.4 Pause Follow-up if not saved), with exact HubSpot stage IDs, per-stage counts, and days-in-current-stage per learner (flagged red at 3+ days in 15.1/15.2 — the stages needing active retention work)
- Old dead teacher-onboarding UI code (cards, add-teacher modal, milestone toggles) removed entirely — nothing referenced it outside this page

---

## [2026-07-20] — Operations Onboarding Checklist Upgrades (V7.55)

### No Longer Requires Visiting New Communication First (`JavaScript.html`)
- The Onboarding Checklist (Operations → Onboarding tab) only populated its Teacher/Course dropdowns if `globalTeachers`/`globalCourses` were already loaded — which only happened after visiting New Communication
- Now lazily backfills them itself before rendering cards, same fix pattern applied earlier to the Teacher Persona page
- Also fixed a dead `data-current` attribute that was set but never applied — Teacher/Course fields now actually start pre-filled with the deal's current value

### Fetch from Notes (`OnboardingChecklistService.js`, `JavaScript.html`)
- New "Fetch from Notes" button per card — pulls teacher, course, classes offered, timezone, amount received, and payment type out of the deal's HubSpot sales/onboarding note (reusing the existing `parseSalesNote` parser) and pre-fills the fields
- Nothing is written back automatically — operator reviews and corrects before clicking Run, per request

### Multiple Classes Per Week (`JavaScript.html`)
- Class Day & Time is now a repeatable row ("Add another class day") instead of a single pair — supports learners with 2+ classes/week
- Existing `class_timings` values are parsed back into rows when a card loads; on Run, all rows are joined into one comma-separated string (e.g. "Monday 10:00 AM, Wednesday 06:00 PM") — no backend changes needed since the note text already accepted free-form strings

### Location-Searchable Timezone (`JavaScript.html`)
- Timezone field is now a searchable dropdown — type a city or country (e.g. "Sri Lanka", "Colombo") instead of needing to know the abbreviation code
- Expanded the code list from 23 to 31 zones (added Nepal, Thailand/Vietnam, Indonesia, Philippines, Brazil, Argentina, Nigeria, Turkey) with location names baked into each option's searchable label
- Custom text override field kept alongside for anything not in the list

---

## [2026-07-20] — Searchable Teacher/Course Dropdowns on Teacher Persona (V7.54)

### Type-Ahead Search for Name & Course Fields (`JavaScript.html`)
- Current Teacher, Direct Reserve teacher, and all four course fields (Current/Future 1/2/3) on the Teacher Persona page now use the same searchable dropdown widget as Migration/Onboarding — type to filter instead of scrolling a long plain `<select>`
- Reuses the existing `makeSearchableSelect` widget, which already syncs automatically when these fields are populated by Smart Context Fetch or Direct Reserve's lazy teacher load — no other code needed to change

---

## [2026-07-20] — Direct Reserve Fixes: Timezone Error, Teacher Dropdown (V7.53)

### Fixed "Missing time zone definition for start time" (`ReserveSlot.js`)
- `reserveCalendarSlot`'s `Calendar.Events.insert` calls used a bare UTC ISO string for `start`/`end` with no `timeZone` field — Google's API rejects that for recurring (weekly) events since it can't resolve DST across the recurrence without an explicit zone
- Added `timeZone` to both the master and teacher calendar event bodies (master + teacher calendar), matching the pattern already used in `bookClassesWithNewTeacher`

### Teacher Dropdown Now Populates Without Visiting New Communication (`JavaScript.html`)
- The Direct Reserve teacher list was only wired into the loader that runs when opening New Communication — but the Persona page already lazily loads teachers/courses itself the first time "Fetch & Analyze" runs, and that path never populated the new dropdown
- Now populates in both places — Direct Reserve works standalone on the Persona page

---

## [2026-07-20] — Direct Reserve: Any Learner, Any Teacher, Multi-Day (V7.52)

### Direct Reserve Slot (`Index.html`, `JavaScript.html`, `ReserveSlot.js`)
- New "Or Reserve Directly — Any Teacher" section on the Teacher Persona page — skip Smart Slot Match entirely, pick any teacher from a dropdown, and reserve for the currently loaded learner
- Reuses the existing multi-day slot rows ("Add Session Row"), timezone, and Total Classes to Reserve fields — already supports multiple different days per reservation (the earlier even-split fix applies here too)
- `reserveCalendarSlot()` now resolves the teacher's calendar ID/email/HubSpot ID by name server-side when the caller doesn't supply them, so this path doesn't need a persona search result to work

---

## [2026-07-20] — Kit HubSpot Escalation, TIC→Migration Handoff, Country Timezone Fallback (V7.51)

### Kit Escalation Now Updates HubSpot Status (`KitTrackingService.js`)
- The 2nd-reminder escalation pass already sent an email and created a HubSpot task, but never updated the kit's HubSpot status enum — it just sat there
- Now patches the kit status property to "Escalated to CLS" (VR Headset, Microbit, Makey Makey — Arduino's property has no such option, so it's skipped for that kit)

### TIC → Migration Form Handoff (`JavaScript.html`)
- New "→ Migration Form" button on persona match cards — pre-fills the Migration form (teacher, course, timezone, weekly class schedule converted from the requested slot dates, total sessions) directly from the TIC search inputs, no HubSpot migration ticket required
- Complements the existing "Migrate →" button, which only works when an open migration ticket already exists

### Booking Timezone — Fixed & Country Fallback (`Code.js`, `HubSpotService.js`, `JavaScript.html`)
- Found and fixed a dead code path: the client-side GMT-label→IANA matching in `fetchMigrationSpecificData` referenced `TIMEZONE_IANA_MAP`, a variable that only ever existed server-side — the lookup silently did nothing
- Timezone resolution moved server-side (`_resolveIanaFromTimezoneOrCountry`) and now returns a ready-to-use IANA zone directly
- New country → IANA fallback map (~50 common markets) — when a deal has no explicit timezone set, the learner's HubSpot `country` property is used instead (e.g. Sri Lanka → Asia/Colombo)
- Applied to both the Migration form's auto-fetch and TIC's Reserve Slot timezone dropdown

---

## [2026-07-20] — Reserve Slot Cleanup on Booking Confirm (V7.50)

### Auto-Detect Existing Reserve Slot When Finalizing a Booking (`JavaScript.html`, `ReserveSlot.js`)
- When clicking "Book Classes with New Teacher" in Migration, the confirm popup now checks the Class Booking Log for an active Reserve Slot (from a TIC persona match) on this JLID
- If found, shows a checked-by-default checkbox: "Delete reserved slot with [Teacher] (...) so it isn't double-booked"
- On confirm, the new booking is created first; only after it succeeds does it delete the old reserved slot's calendar events (master + teacher calendar) — a booking failure never touches the existing reservation
- Saves the extra manual trip to Manage Bookings when a Reserve Slot gets converted into a real booking with the same (or a different) teacher

---

## [2026-07-20] — Remaining Classes Now From Live HubSpot Data (V7.49)

### Fetch Remaining — HubSpot Subscription Data as Primary Source (`HubSpotService.js`, `LearnerProgressionService.js`)
- `getRemainingClassesForJlid()` now reads **"Current Subscription - Total Classes Offered"** minus **"Current Subscription Taken Classes Till Date"** directly off the deal — accurate to the current subscription, not dependent on the Athena PRMS/CPRS sheet being freshly uploaded
- Falls back to the PRMS/CPRS-derived estimate only if those HubSpot properties are blank on the deal
- Fetch Remaining status text now shows which source was used ("from HubSpot subscription data" vs "from PRMS/CPRS estimate")

---

## [2026-07-20] — Total-Class Split, Remaining Classes, Booking Cancellation (V7.48)

### "No. of Sessions" → "Total Classes to Book/Reserve" — Even Split (`ReserveSlot.js`)
- Previously the number entered booked THAT MANY occurrences of EVERY weekly session (e.g. 12 entered with Mon+Thu selected booked 24 classes total, not 12)
- Now the number is the TOTAL classes to book, split evenly across all configured weekly sessions/slots (remainder goes to the earliest ones) — e.g. 24 total with Mon+Thu → 12 + 12
- Applies to both Migration "Book Classes with New Teacher" and TIC "Reserve Slot" (which previously only ever booked the first slot row even when multiple were added — now books all of them)
- A live split preview shows the breakdown as you type (e.g. "12 × Monday + 12 × Thursday = 24 total")
- Removed the max="52" cap on both inputs

### Fetch Remaining Classes (`LearnerProgressionService.js`, `Index.html`, `JavaScript.html`)
- New "Fetch Remaining" button next to the sessions field in both Migration and TIC — pulls the live remaining-class count from PRMS/CPRS data (same calculation used by the Course Planner) and pre-fills the field
- New `getRemainingClassesForJlid(jlid)` reuses the existing 10-min cached progression batch, so repeat lookups are cheap

### Manage / Cancel Bookings (`ReserveSlot.js`, `Index.html`, `JavaScript.html`)
- New "Manage / Cancel Bookings" button (Migration + TIC) opens a modal listing this learner's bookings from the Class Booking Log, each with a Cancel button
- Cancelling deletes the actual calendar event series (master class calendar + teacher's calendar) via the Calendar API and marks the row Cancelled — for when a booking should have been removed after a migration/roadmap change but wasn't
- Booking log now stores the master + teacher calendar event IDs per booking (JSON) to make this possible; **bookings made before this update won't have stored event IDs**, so cancelling those will mark the row Cancelled without being able to auto-delete the calendar events (delete manually from the calendar in that case)

---

## [2026-07-19] — Kit HubSpot Fix, PWB AI Brain, Booking Fixes (V7.47)

### Kit Entry — HubSpot Update Fix (`KitTrackingService.js`)
- Kit status ("Sent by Us"), cost accumulation, and subscription were sent in a single PATCH; an invalid subscription enum value silently failed the whole call, so price/status never updated
- Subscription now maps to HubSpot's exact enum (`Yearly`→`Annual`, `2 Yearly`→`2 Years`, etc.) and PATCHes separately — status/cost can no longer be blocked by a bad subscription value

### Kit Delivery Follow-up — Trigger Was Never Installed (`KitTrackingService.js`)
- `sendKitFollowUps()` existed but no trigger ever called it — added `setupKitFollowUpTrigger()` (run once from the editor) to install a daily 9 AM trigger

### Refunded Kits No Longer Show as Overdue (`KitTrackingService.js`)
- Refunded rows now get their own `refunded` status — excluded from Overdue count/badge and skipped by the follow-up sender

### Parent Will Buy — AI Reply Classification (`ParentWillBuyService.js`)
- Free-text WhatsApp replies are now classified by Gemini into BOUGHT / WILL_BUY / WONT_BUY / UNCLEAR
- WILL_BUY extracts a promised date, pauses reminders/escalation until it passes (+1 day grace), then auto-escalates as "Parent didn't buy - Roadmap changed" if still unbought
- Fixed the roadmap-changed HubSpot enum value, which differs per kit property (no space vs. space before the hyphen) — was silently failing for 2 of 3 kits
- New guard: before any escalation, checks whether the deal's course has changed and no longer needs this kit — closes the row quietly with a note instead of escalating to CLS

### Kit Purchase Links — Auto-fill by Country (`ParentWillBuyService.js`)
- New "Kit Links" sheet (seed via `setupKitLinksSheet()`) maps each kit to all 22 Amazon marketplaces + an "Other" fallback per kit for non-Amazon countries
- PWB auto-fills the purchase link by learner country when not already set — no more manually finding and pasting Amazon links

### Monthly KPIs — Avg Time to Deliver / Avg Response Time (`JavaScript.html`, `Index.html`)
- Kit Tracking tab: new "⏱ Avg Time to Deliver" KPI (order → delivery), respects month/kit/search filters
- Parent Will Buy tab: new "⏱ Avg Response Time" KPI (first message → parent reply); also fixed PWB KPIs never recalculating on month change
- New "Response At" column tracks first-reply timestamp going forward

### TIC "Clear All" Fix (`JavaScript.html`)
- Clear All button now properly resets the Smart Context Fetch summary bar, trait chips, JLID field, and slot rows

### Double-Booking Guard — False Positives on "Availability Hour" (`ReserveSlot.js`, `HubSpotService.js`)
- "Teacher's Availability Hour" calendar markers (open slots, not bookings) were being flagged as conflicts in both the migration booking guard and the TIC slot check — both now correctly ignore them

---

## [2026-07-18] — Popup Fix, Double-Booking Guard, Booking Log (V7.43)

### All Popups Fixed — Missing `</div>` (`Index.html`)
- `#documentationOverlay` was never closed, so the browser auto-nested **every modal** (changelog, email details, teacher profile, etc.) inside the hidden overlay — popups opened but were invisible
- One closing `</div>` added; version popup, Email Activity View Details, and TIC View Profile all work again

### Double-Booking Guard (`ReserveSlot.js` + `JavaScript.html`)
- New `checkBookingConflicts()` — before booking, checks the teacher's personal calendar **and** master class calendar for events overlapping each session's first occurrence
- Conflicts shown as a red warning inside the booking confirm popup; operator can still book anyway or cancel
- Unverifiable calendars flagged instead of silently passing

### CET Preview — Day Rollover Fix (`JavaScript.html`)
- Conversions crossing midnight (e.g. 11 PM India, late-evening US) were off by ±24h; diff now normalized to ±12h
- Preview shows Day + 12-hour time (e.g. `⌚ Wed 1:00 AM CET`), always visible with "select time above" placeholder
- Handles `(GMT)` zero-offset labels and both IANA and GMT display-string timezones

### TIC View Profile → Popup (`JavaScript.html`)
- Persona cards and replacement table View Profile buttons now open the profile popup modal instead of navigating to the profile page

### Class Booking Log (`ReserveSlot.js`)
- Every successful booking appends a row to the "Class Booking Log" sheet in the Audit spreadsheet (auto-created): Timestamp, JLID, Learner, Teacher, Course, Sessions, Weeks, Start Date, Timezone, Performed By, Class Link, Event Title

### Login Page — Light Redesign (`Styles.html`)
- Lavender-white gradient, white feature cards, indigo accents; white sign-in panel — replaces the previous dark theme via `#loginPage` override block (structure and animations untouched)

---

## [2026-07-14] — CET Preview, GCSE Tag, Migration Fixes (V7.35)

### CET Time Preview — Migration & Onboarding Parent Forms (`JavaScript.html`)
- Purple `⌚ Day H:MM AM/PM CET` badge now appears below every Class Schedule row in Migration and Onboarding Parent forms
- Shows **"⌚ CET: select time above"** by default (always visible), updates live when Day / Hr / Min / AM-PM change
- Handles both IANA timezone strings (Booking Timezone) and GMT display strings like `(GMT -5:00) Eastern Time...` via offset parsing
- Fixed sign bug in UTC conversion (`- diff` → `+ diff`) that was producing wrong CET times
- Uses selected weekday's actual date for accurate day-rollover (e.g. Tue 7 PM Eastern → Wed 1:00 AM CET)

### GCSE Event Tag (`ReserveSlot.js`)
- Courses containing "gcse" (GCSE Premium CS Pro, GCSE NC, GCSE Custom Revision) now produce calendar event title: `Learner (JLID) : JetLearn GCSE Lesson (TJL...)`

### Migration Tag — First Session Only (`ReserveSlot.js`)
- When booking multiple sessions, `Migration :` prefix is now applied only to the **first session's** first occurrence, not all sessions

### App Version (`Code.js`)
- `APP_VERSION` updated to `"7.35"`

---

## [2026-07-06] — Certificate Improvements (V6.18)

### Certificate — Slide Selected from Course Name Sheet (`CertificateService.js`)
- Certificate template slide (Foundation / Math / Pro+Advanced) now driven by **col C (Tagging)** of the Course Name sheet — no more hardcoded keyword list
- `_buildCertCategoryCache()` reads sheet once per execution and caches; bulk sends hit the sheet only once
- Fallback to math-keyword regex if course not found in sheet

### Certificate — Course Dropdown Loads from Sheet (`JavaScript.html`)
- `_bcCourseList` was hardcoded in frontend; now fetched live from Course Name sheet via `getCourseNames()` on page load
- Any course added/renamed in the sheet appears in the dropdown automatically

### Certificate — Sent from hello@jet-learn.com (`CertificateService.js`)
- All certificate emails now explicitly send from `hello@jet-learn.com` (script owner account)

### Certificate — Re-send Button in Log (`JavaScript.html`)
- Every row in the certificate log now has a **Re-send** button
- Calls `resendCertificate()` — re-uses existing Drive file if available, falls back to regenerating
- Reloads log on success; shows toast on failure

### Certificate — Drive Link in HubSpot Notes (`CertificateService.js` + `Code.js`)
- Certificate PDF saved to Google Drive with public shareable link
- HubSpot deal note includes `🔗 View/Download Certificate: <drive_url>` so team can view/share without opening email

### Course Name Sheet — Category Tagging (`CertificateService.js`)
- Added `updateCourseCategories()` — run once from Apps Script editor to populate col C with Foundation / Math / Advanced / Pro labels based on course name

---

## [2026-07-05] — Kit Dashboard & PWB Fixes (V6.17)

### Kit Dashboard — Kit Status HubSpot Fix (`KitTrackingService.js`)
- `microbit_kit_status`, `makey_makey_kit_status`, `vr_headset__oculus_status`, `arduino_kit_status` now correctly updated to `Sent` in HubSpot when a kit entry is added
- Split into two separate HubSpot PATCHes: one for kit status, one for `learning_kit_cost` + subscription — a bad enum on one no longer blocks the other
- Full HubSpot error body now logged when PATCH fails (up to 500 chars) for easier debugging

### Kit Dashboard — HubSpot Enum Check (`KitTrackingService.js` + `Index.html` + `JavaScript.html`)
- New `getKitStatusEnums()` server function fetches valid enum options for all 4 kit status properties from HubSpot Properties API
- "Check Valid Values" button in Pivot Report tab calls this and renders a table of `Label → internal value` — no need to open GAS editor

### Parent Will Buy — Column Order Fix (`JavaScript.html`)
- Learner and Date columns were swapped in the rendered table rows (Date appeared under Learner header and vice versa)
- Fixed: Learner + JLID now renders in column 2, Date in column 3, matching the table headers

### Parent Will Buy — Month Filter Format Fix (`KitTrackingService.js`)
- `entryMonth` (sheet col C) was storing Date objects in older rows, which serialised to `"Mon Jun 01 2026 00:00:00 GMT+0530 (India Standard Time)"` in the dropdown
- Added `fmtMonth()` helper: reformats Date objects and date strings to `"MMMM yyyy"` (e.g. `"June 2026"`)

### Parent Will Buy — Month Filter Sort Fix (`JavaScript.html`)
- Month dropdown was sorting alphabetically (`April → July → June → May`)
- Now sorts chronologically by year then month index (`May 2026 → June 2026 → July 2026`)

---

## [2026-06-19] — Book Classes with New Teacher Overhaul

### Booking Timezone — IANA Google Calendar Timezones (`Code.js` + `Index.html` + `JavaScript.html` + `ReserveSlot.js`)
- Replaced HubSpot-style GMT offset labels with proper IANA timezone list (`bookingTimezones`) — 65 entries covering all major regions
- Added dedicated **Booking Timezone** search field (fixed-position dropdown appended to `document.body`, no clipping) separate from the main migration form timezone
- Auto-fills booking timezone from learner's stored timezone on JLID load (maps GMT label → IANA via `TIMEZONE_IANA_MAP`)
- Booking timezone pre-populates `bookingTimezoneSearch` with friendly label; hidden input holds IANA id

### Calendar Events — Correct Timezone Stamping (`ReserveSlot.js`)
- Switched from `CalendarApp.createEventSeries` (always stamped in calendar's CET timezone) to `Calendar.Events.insert` (Advanced Calendar API) with explicit `start.timeZone` / `end.timeZone` set to the selected IANA timezone
- Events now show correct local time for any timezone (UK, IST, etc.) — not forced to CET
- Added `reminders`: popup 10 min before + email 5 hours before on all new bookings
- Added `responseRequested: true` for RSVP invites

### Guest List Privacy (`ReserveSlot.js`)
- `guestsCanSeeOtherGuests: false` + `guestsCanInviteOthers: false` set directly on event body at creation
- `_hideGuestList` patch called after creation for belt-and-suspenders enforcement
- Added `patchAllEventsHideGuests()` one-time utility to retroactively hide guest lists on all existing calendar events (±1 year window, paginated)

### JetGuide Invites (`ReserveSlot.js`)
- JetGuide selected in migration form is now invited to all booked class events
- `_JETGUIDE_EMAILS` map: Abhishek Nayak, Anamika Parmar, Sana Rais, Satyam Mehra
- Salima Chhatriwala and Aishwarya Jain excluded by design (not in map)

### Event Notes / Description (`ReserveSlot.js` + `Index.html` + `JavaScript.html`)
- **Fetch from existing event** button: calls `getExistingEventDescription(jlid)` — uses `Calendar.Events.list` with `q: JLID` title search (single API call, `maxResults: 3`, ±30 days window)
- Strips HTML tags server-side (`<br>` → newline, entity decode) before returning clean plain text
- Editable textarea pre-filled with fetched notes; carried into all new event descriptions alongside Zoom link
- Description format: `Join Zoom Meeting: <link>\n\n<notes>`

### Layout Fixes (`Index.html`)
- Booking section extracted from New Teacher `form-group` cell into its own `full-width` card — fixes grid asymmetry and right-side clipping
- Booking card row: Timezone search | No. of Sessions | Book Classes button (flex, wraps on narrow screens)

### Permissions
- `book_classes_calendar` permission restricted to Super Admin only

---

## [2026-06-03] — Teacher Persona Enhancement, Practice Doc Deduplication & Bug Fixes

### Teacher Persona — Inline Stats on Cards (`TeacherService.js` + `HubSpotService.js` + `JavaScript.html` + `Index.html`)
- **Active learner count per course**: how many learners each teacher currently has on a given course, pulled from HubSpot in a single paginated call (`_buildAllTeacherStatsMap`) cached per execution
- **Age range**: min–max age of active learners (e.g. `8–12 yrs`) shown on every teacher card
- **Teaching since**: month/year of the oldest active deal for that teacher × course
- **`⭐ IDEAL MATCH` indicator**: awarded when proficiency ≥ 90% + ≥ 2 active learners on course + learner age fits range (±2 yr buffer)
- **Age fit badge**: `🎂 Ages 8–12 — good fit` (green) or `— age gap` (amber) on alternative teacher cards; learner age read from migration form and passed to `findUpskillAlternatives` as 4th param
- **Upskilling history**: reads optional `Teacher Upskill History` sheet (cols: Teacher Name · Course · Status Before · Status After · Changed Date · Notes); shown as `Course: 90% → Not onboarded (Jan 2025)` badge on cards
- **"Previously Taught (Removed)" section** in teacher profile modal for courses that appear in history but are no longer in Teacher Courses sheet

**Card updates:**
- *Alternative teacher cards* (migration): ideal ribbon (top-right), proficiency badges, stats row (learner count / age range / since), history + upskill history badges; sorted ideal → 100% → most learners
- *Teacher profile modal*: 5 columns (Course · Proficiency · Learners · Ages · Since); ideal badge inline; history tooltip (📋); removed-courses section at bottom
- *Course panel teacher cards*: age range badge + ideal badge in header; individual learner age tag (`8y`) in expanded learner list

**New helpers (`TeacherService.js`):** `_ageRangeStr`, `_getTeacherUpskillHistory`, `_buildAllTeacherStatsMap`, `_mergeStatsIntoCourses`

---

### Practice Document — Deduplication & Teacher Update (`PracticeDocService.js` + `OnboardingChecklistService.js`)
- **Root cause**: both the onboarding email flow (`createPracticeDocAndPostNote`) and checklist run flow (`runOnboardingChecklist`) independently called `makeCopy` — two separate docs were created and shared with the parent causing confusion
- **Fix**: before creating a new doc, both flows now check HubSpot `learner_practice_document_link` for an existing URL
  - If found → update teacher permissions on the existing doc (no new doc created)
  - If not found → create new doc as normal
- **`_updateExistingPracticeDocTeacher(docUrl, newTeacherName)`** — scans current editors, cross-references Teacher Data sheet to identify teacher emails, removes any previous teacher, adds new teacher; `support@jet-learn.com` and parent commenter always preserved
- **`_pdFetchExistingDocUrl(dealId)`** — lightweight HubSpot GET to check for existing link before any Drive operation
- `createPracticeDocAndPostNote` now strips `TJL1280 - ` prefix before passing teacher name to `_pdTeacherEmail`
- `runOnboardingChecklist` `else if (existingDocLink)` branch now calls `_updateExistingPracticeDocTeacher` instead of silently re-patching

---

### WATI Chat Link — Fix (`OnboardingChecklistService.js`)
- **Root cause**: `_obcGetWatiChatLink` used `/api/v1/contact/{phone}` and saved `contact.id` — but WATI teamInbox URLs require `conversationId` not contact ID
- **Fix**: replaced with `fetchWatiDirectLink(phone)` (already in `WatiService.js`) which calls `/api/v1/getMessages` to get the actual `conversationId`, falls back to `contactId` if no message history

---

### Practice Document — HubSpot Property Save (`PracticeDocService.js`)
- `createPracticeDocAndPostNote` now calls `_obcPatchDeal(dealId, { learner_practice_document_link: url })` immediately after doc creation — property was never saved to HubSpot via the onboarding email path before this fix

---

### Practice Document — Naming Format (`PracticeDocService.js`)
- Subject labels corrected: `AI-Coding` → `Ai- Coding`, `FinLit` adds ` : ` separator before learner name
- Formats: `JetLearn Ai- Coding Practice Doc {Name} ({JLID})` · `JetLearn Maths Practice Doc {Name} ({JLID})` · `JetLearn FinLit Practice Doc : {Name} ({JLID})`

---

### PWB Table — Raw HTML Tags Rendering Fix (`JavaScript.html`)
- `<\\/td>` double-backslash sequences in the `renderPWBTable` row builder were being output as literal `<\/td>` text in the DOM
- Root cause: `\\` in JS source → `\` in string → browser HTML parser treats `<\` as invalid tag open → emits literally
- Fix: global replace `<\\/` → `<\/` throughout `JavaScript.html` (single `\/` = `/` in JS, valid HTML closing tag)
- Same fix applied to migration report and audit sections that had the same pattern

---

### Kit Tracking — Address Flow & Poll (`KitTrackingService.js`)
- `learning_kit_cost` PATCH now sends as number (not string) — HubSpot was silently ignoring string values
- ScriptProperties queue (`KIT_ADDR_QUEUE`) persists pending address requests even when no sheet row exists yet
- Poll trigger reduced from 30 min to 1 min via `setupKitAddressPollTrigger()`
- `kit_address_received_confirmation` WATI template uses positional params `{{1}}` / `{{2}}` (name: `'1'`, `'2'`) not named params
- HubSpot form webhook handler `_handleKitAddressFormWebhook` added for instant detection (pending HubSpot forms access)

---

## [2026-05-14b] — Migration Center: Communication Tracker

### Migration Comms Tracker (`HubSpotService.js` + `Index.html` + `JavaScript.html`)
- New panel at bottom of Migration Center: **"Communication Tracker — This Month"**
- Shows all `Migration Completed` tickets from current month with per-ticket comms status
- **Server**: `getMigrationCommsStatus()` — fetches completed tickets from HubSpot pipeline `66161281` stage `128913753`, cross-references Audit Log sheet to detect which comms were sent via tool
  - Checks: Parent WhatsApp (`WATI Sent`), New Teacher Email (`Teacher Email Sent`), Old Teacher Email (`Old Teacher Email Sent`)
  - Also detects deliberately skipped comms (`Teacher Email Skipped`, `WhatsApp Skipped`)
- **Status logic**: `complete` (WA + new teacher sent) / `partial` (some sent) / `not_sent` (no tool usage logged)
- **UI**: flat table with ✓ / ✗ / — per comm channel, colour-coded rows (red = not sent, amber = partial, white = complete)
- KPI pills: Not Sent · Partial · Complete counts
- Alert badge appears on section header when any ticket needs attention
- **Send** button on non-complete rows → jumps to Communication page
- Auto-loads on `loadLearnerMigrationPage()` in parallel with registry
- Deployed @619

---

## [2026-05-14] — Email Scheduling, Kit Entry Unification & Task Queue Table View

### Email Queue System (`EmailQueueService.js` — new)
- Schedule any email to fire automatically at 8am on a chosen date
- `scheduleEmail(payload)` — appends row to **Email Queue** sheet (Status = Pending)
- `processEmailQueue()` — daily 8am trigger; sends all Pending rows where Scheduled Date ≤ today
- `cancelQueuedEmail(queueId)` — marks row Cancelled
- `getEmailQueue()` — returns all rows for the Scheduled Emails tab UI
- `setupEmailQueueTrigger()` — registers the 8am GAS time trigger (run once manually)
- Sheet: `Email Queue` in Kit Tracking spreadsheet
- Columns: `Queue ID · Scheduled Date · Email Type · JLID · Recipient Email · Learner Name · Form Data (JSON) · Status · Created At · Created By · Sent At · Error`

### Send Email — "Send Now / Schedule?" Modal
- Removed inline schedule checkbox from all 3 email forms (Onboarding Parent, Minecraft, Roblox)
- Clicking **Send Email** now validates form first, then pops a small modal with two choices:
  - **Send Now** — fires email immediately (no preview step)
  - **Schedule for later** — date picker expands inline → queues to Email Queue sheet at 8am on chosen date
- Cancel button dismisses without action
- Form errors surface before modal opens (no wasted click)

### Kit Entry — Unified `addKitEntry` (KitTrackingService.js)
- Single function handles all kit order actions in one call:
  1. Writes row to Kit Tracking sheet
  2. PATCHes HubSpot deal (kit status + `learning_kit_cost`)
  3. Sends WATI WhatsApp message with full delivery address
  4. Adds HubSpot deal note
- `_fetchContactAddress(dealId)` moved from deleted `KitOrderService.js` — fetches real street/city/state/country from HubSpot contact association
- Fixed SR No sequence (scans col A for max + 1, was using wrong row index)
- Removed stray `£` symbol on EUR-priced kits
- Returns `{ success, srNo, watiSent, noteSaved }`

### KitOrderService.js — Deleted
- Was duplicate/dead code after `_fetchContactAddress` moved to `KitTrackingService.js`
- No functionality lost

### Email Attachments — Minecraft / Roblox (EmailService.js)
- Fixed Minecraft and Roblox install emails sending without attachments
- Root cause: Drive folders were empty
- Added `testDriveFolderAttachments()` diagnostic function (run from GAS editor to verify folder contents)
- All 3 Drive folders now verified ✅

### Email Preview Modal — Visibility Fix
- Fixed modal invisible when opened from Communication page
- Root cause: `#emailPreviewModal` was a child of `#documentationOverlay` (display:none) — all descendants hidden
- Fix: `document.body.appendChild(modal)` in `_showEmailModal` before showing — escapes the hidden parent

### Operations — Task Queue: HubSpot-Style Flat Table
- Replaced grouped card view with flat table matching HubSpot layout
- Columns: ○ (status circle) · Title · Associated Deal · Associated Ticket · Task Type · Due Date · Assigned To · Actions
- Row tints: overdue = red, today = yellow, upcoming = white
- Status circle: hover to preview checkmark, click to mark Done in HubSpot
- Filter tabs (All / Overdue / Today / Upcoming) and stats strip unchanged
- `getMyHubSpotTasks()` updated:
  - Now batch-fetches ticket associations (`/crm/v4/associations/tasks/tickets/batch/read`)
  - Batch-fetches ticket subjects
  - Returns `dealName`, `ticketId`, `ticketName` per task (was always empty before)

---

## [2026-05-13] — Operations Page, Credentials Automation & Task Queue

### New Page — Operations (`⚡ Operations` sidebar)
- New dedicated page for daily execution work: Kit Orders, Credentials, Task Queue
- Tab-based layout: **Kit Order** · **Credentials** · **Task Queue**
- Sidebar entry with badge showing overdue task count

### Kit Order Flow (`KitOrderService.js` — new)
- `logKitOrder(data)` — single call after Amazon order placed:
  1. Fetches learner name + parent phone from HubSpot deal
  2. Fetches delivery address from associated HubSpot contact (`address`, `city`, `state`, `zip`, `country`)
  3. Sends WATI template `migration_kit_sent_by_us_parent_information` with `{name,value}` params: Parent · Kit_name · Delivery_date · Address
  4. Writes HubSpot deal note matching existing format (Order Details / Order No. / Dispatch to / Arriving / Amazon link)
  5. Appends row to Kit Tracking sheet via `logKitOrderToSheet()` in `KitTrackingService.js`
- `getKitOrderData(jlid)` — prefills form: learner name, parent name, phone, full address
- `_fetchContactAddress(dealId)` — fetches address via deal→contact association chain
- Sheet logging: `logKitOrderToSheet()` added to `KitTrackingService.js` — uses correct `KIT_COL` map (G=OrderDate, I=ETA, D=Country, E=Price, P=JLID); replaces broken separate implementation
- Bug fixed: original `_appendKitTrackingRow` was writing order date to col F (Site) — now correctly writes to col G (Date of Order)

### Scratch Credentials Automation (`CredentialsService.js` — new)
- `generateScratchCredentials(jlid, learnerName)`:
  1. Reads Scratch Credentials sheet → finds highest `SHJLK` number → increments
  2. Appends row: username · `jetlearn` · learner name · JLID · timestamp
  3. Searches Google Calendar 180 days ahead for events containing JLID in title
  4. Updates event description: appends `Scratch = SHJLKxx\npass = jetlearn`; removes any stale Scratch block first
- `peekNextScratchUsername()` — preview next username without committing (shown in UI before generate)
- Credentials spreadsheet: `1KsyxldnHpm7gEyTcmmQFkz-uaqTM_FMhNTxh7OXBCTk`
- Calendar matching: strips trailing `C` from JLID for safer partial match (`JL55030989090C` → searches `JL55030989090`)
- After generation: "Register on Scratch" link shown pointing to `scratch.mit.edu/join`
- Code.org tab: placeholder shown (coming soon — PDF attach flow)

### HubSpot Task Queue (`HubSpotService.js`)
- `getMyHubSpotTasks()` — fetches all open HubSpot tasks for owner `61546090` (Sourav):
  - Filters: `hs_task_status ≠ COMPLETED` + `hubspot_owner_id = 61546090`
  - Includes deal + ticket associations in single search call
  - Batch-fetches associated deals to get JLID + learner name per task
  - Returns tasks sorted: 🔴 Overdue → 🟡 Today → 🟢 Upcoming
- `completeHubSpotTask(taskId)` — PATCHes task status to COMPLETED
- `_categoriseTask(subject)` — classifies by title pattern: `installation_email` · `material_email` · `credentials` · `certificate` · `afa` · `kit` · `migration` · `manual`
- Task Queue UI: colour-coded rows with left border per category, JLID chip, due date, action button + ✓ Done
- Action buttons route to correct page/tab: Installation Email → Communication · Credentials → Credentials tab pre-filled · Certificate → Bulk Certificates · Kit → Kit Order tab · Migration → Migration form · AFA → toast reminder
- ✓ Done: marks complete in HubSpot, fades row instantly, updates overdue count

### Auth — Auto-Login Removed
- Removed auto-`triggerGoogleSignIn()` call from `DOMContentLoaded` entirely
- Previously: GAS injects Workspace email into page → on every reload, auto-signed in even after logout
- Now: user must click Sign In button manually; session restore (reload while logged in) still works
- `handleLogout` sets `sessionStorage.manualLogout = '1'`; `loginSuccess` clears it (retained as safety fallback)

---

## [2026-05-12] — Performance, Auth & UX Overhaul

### Performance — Page Load Speed (5–12s saved)
- Removed `getLiveCurrencyRates()` from `doGet` — was a blocking `UrlFetchApp` call on every page load
- Page now serves instantly with hardcoded fallback rates; live rates load async via `_refreshLiveCurrencyRatesAsync()` after DOMContentLoaded
- New `getCachedCurrencyRates()` server function — wraps API call with `CacheService` (6-hour TTL); only 1 real API call per 6h across all users

### Authentication — Google Workspace Login
- Replaced username/password login with Google Workspace native auth (`Session.getActiveUser().getEmail()`)
- Access restricted to `@jet-learn.com` domain — any other email sees a clear error
- `sourav.pal@jet-learn.com` auto-assigned Super Admin role; all other `@jet-learn.com` users auto-created as User role on first login
- `authenticateByEmail(email)` — new server function; no token verification needed (Workspace handles it)
- `authenticateWithGoogle(idToken)` — backup Google tokeninfo verifier
- `_createGoogleUser()` / `_updateGoogleUserLastLogin()` — auto-manages user profiles without manual setup
- `verifyUserSession` updated to match by email OR username for backwards compatibility

### Login Page — Premium Redesign
- Replaced plain HTML form with glassmorphism sign-in card
- Custom Google button with inline SVG — no GIS library dependency
- Trust badges: `@jet-learn.com only` · `OAuth 2.0 secured` · `Role-based access`
- Google avatar shown in app header after login (falls back to initials if no picture)
- Auto sign-in on page load: if GAS detects Workspace email and no active session, triggers sign-in after 600ms delay

### Session — Timeout Extended
- Session timeout extended from 45 minutes to 8 hours (`SESSION_TIMEOUT_MS = 8 * 60 * 60 * 1000`)

### Audit Log — Column Rename
- Column M header renamed: `Intervened By` → `Actioned By`

### Invoice / Onboarding — Custom Installment Amounts
- New "Custom installment amounts" checkbox in both Invoice Generator and Onboarding Email forms
- When checked: renders N input rows matching installment count — each amount editable independently
- Token/deposit tracked separately via `Partial Payment Received` — all custom installments shown as Pending on invoice
- Server-side `calculateInvoicePricing` Case C added for custom amount arrays
- Client-side `calculateInvoicePricingClient` mirrors Case C logic

### Invoice — Currency Fix (EUR → GBP)
- Fixed: GBP invoices were showing EUR base price (was always reading `Base Price EUR` then multiplying by rate=1.0)
- Now reads native `Base Price GBP` / `Base Price USD` columns; conversion only applied for non-native currencies

### Invoice — Token Box on Invoice
- Green token receipt box now appears above the orange installment plan when a partial payment exists
- Shows: `✅ Token Amount Received — £X paid`

### Invoice / Onboarding — Auto-Preview Disabled
- Removed auto-preview-on-keystroke behaviour on Invoice Generator and Onboarding Email pages
- Preview now only fires on explicit button click — prevents unnecessary server calls while typing

### Invoice — Preview Reliability
- Fixed failure handler in `getAndRenderEmailPreview` — was silently swallowing errors
- Now shows actual error message inside preview frame + toast notification

---

## [2026-04-30] — Parent Will Buy Kit Automation (V53–V55)

### Parent Will Buy — Full WhatsApp Follow-Up System (V53)
- New `ParentWillBuyService.js` — complete automation for kits parents procure themselves
- Initial WhatsApp message fires the moment entry is added via UI (no waiting for 9am trigger)
- Adaptive interval system: >21d=7d, 15–21d=5d, 8–14d=3d, 4–7d=2d, ≤3d=1d between FUPs
- Always runs full sequence (Initial → FUP1 → FUP2 → Final) — never skips steps
- Rows with ≤7 days to course start marked `In Progress - URGENT 🔴`
- CLS notified (email + HubSpot note) when course is 2 days away with no confirmation
- Full escalation (HubSpot task + email to learner's CLS manager) when course has started
- CLS email resolved per-learner from HubSpot `cls_manager` deal property via `findClsEmailByManagerName()`
- New `Parent_will_buy` sheet tab + `getPWBEntries()` / `addPWBEntry()` server functions
- Kit Tracking page: JetLearn Sends / Parent Will Buy tab toggle with separate KPI strips

### Parent Will Buy — Dashboard & Entry Improvements (V54)
- Entry By dropdown (Sourav / Shubham / Ankita) — mandatory field on Add Entry modal
- Date (B) and Month (C) auto-filled on row creation for monthly reporting
- Interval locked into sheet col T at initial send — immune to course date drift
- Next FUP countdown in dashboard: 🟢 in Xd / 🟡 tomorrow / 🔴 overdue
- `renderPWBTable` updated with all new columns

### Parent Will Buy — Reply Handling & HubSpot Sync (V55)
- Kit-specific HubSpot property updates at every stage:
  - VR Headset → `vr_headset__oculus_status`
  - Microbit → `microbit_kit_status`
  - Makey-Makey → `makey_makey_kit_status`
  - Arduino → `arduino_kit_status`
- Status values: Reminder 1 sent → Reminder 2 sent → Final reminder sent → Parent bought it → Escalated to CLS
- Free text reply capture: unmatched messages logged to sheet + HubSpot note + CLS email
- PWB fuzzy matching: "Order Placed, delivery on 2nd May" → `Order Placed`; "told by JetLearn" → `Yet to place an order`
- Bug fix: reply handler matches from first message (not just after final FUP)
- Bug fix: sibling phone conflict — picks most-recently-active row when two learners share phone
- `discoverPWBHubspotProperty()` utility added for future property discovery

---

## [2026-04-28] — Kit Tracking Automation + Certificate Reliability

### Kit Tracking — WATI Webhook Fix
- Fixed webhook constantly failing — was using `/a/macros/jet-learn.com/` domain URL; updated to standard `/macros/s/` URL accessible by WATI
- `doPost` now returns HTTP 200 to WATI **immediately** — queues kit reply to `CacheService`, fires `_processWatiKitReply` trigger 5s later to avoid WATI timeout failures
- Added `_processWatiKitReply()` background function that processes queued webhook data async

### Kit Tracking — Auto-Reply Messages
- Parent taps **Kit Received** → bot replies: "✅ Thank you for confirming! We've updated our records..."
- Parent taps **Not Received yet** → bot replies: "😟 We're checking with logistics right away. We'll update you shortly."
- Parent taps **Need To Check** → bot replies: "👍 No problem! We'll follow up in 12-24 hours."
- Replies use WATI session messages (free-text, no template required) — works within 24hr window after parent replies
- Fuzzy-matched free-text replies also trigger auto-reply

### Kit Tracking — HubSpot JLID Normalisation
- Fixed HubSpot kit status not updating when JLID has trailing stray characters (e.g. `JL39611449152C2` → normalised to `JL39611449152C`)
- Logs JLID normalisation: `JLID normalised: "JL39611449152C2" → "JL39611449152C"`

### Kit Tracking — Escalation System (2nd Reminder)
- Daily trigger now runs a second pass: rows with 1st follow-up sent + no response + 2 days elapsed → auto-sends 2nd WATI reminder
- New sheet columns: T (FOLLOWUP2_SENT), U (FOLLOWUP2_SENT_AT)
- Status `escalated` = 2nd reminder sent, still no reply
- Dashboard: red KPI card, "Needs Attention" banner with learner chips showing 2nd-sent date
- Table rows with `escalated` status: red left border, `🔴 Escalated` badge, "Re-send Urgent" button
- Banner "View Escalated" button programmatically sets status filter dropdown

### Kit Tracking — Add Entry Fix
- New entries now write to actual last data row (scans col A from bottom) — previously appended at row 10972 due to empty formatted rows
- Col H (Timestamp Month — formulated) is now skipped when writing new entries
- Mandatory fields enforced on Add Entry form: Learner Name, Kit, Country, Price (EUR), Site, Date of Order, ETA, Reason, Subscription, Roadmap, Name (Sent By)
- Error message shows exactly which fields are missing

---

## [2026-04-27] — Certificate Bulk Sending Reliability

### Certificate Center — Pool Architecture
- Replaced per-certificate `makeCopy` (N calls) with pool architecture (3 calls total — one per slide type: Foundation / Maths / Pro)
- Pool copies reused: fill → export → reset → next cert — eliminates Drive API rate limiting
- Font sizes read from template upfront and restored after each cert reset
- Switched PDF export from `UrlFetchApp` to `DriveApp.getAs('application/pdf')` — eliminates bandwidth quota errors
- `makeCopy` retried up to 4 times with 3s sleep on transient Drive errors

### Certificate Center — Resend Failed
- Failed cert log rows now show checkboxes
- Resend toolbar appears on selection showing count of selected
- "Resend Selected" groups by learner+email and re-runs `sendBulkCertificates`

---

## [2026-04-26] — Kit Tracking Dashboard

### Kit Tracking — Dashboard
- New Kit Tracking page with KPI strip: Total / Delivered / Awaiting / Not Received / Overdue / Escalated
- Table with month/status/kit filters, search, row expand for details
- Inline Edit button on every row — set Delivery Date, response, JLID manually
- Manual "Delivered" edit auto-updates HubSpot kit status + Time Taken
- Send Follow-up button per row (with JLID auto-lookup fallback prompt)

### Kit Tracking — WATI Automation
- Daily 8am trigger: sends WATI template `migration_kit_fup_sent_by_us` to parents of overdue kits
- WATI webhook → `handleKitReply`: Kit Received → fill Delivery Date + PATCH HubSpot; Not Received / Need To Check → HubSpot deal note
- Fuzzy + predictive text matching for free-text parent replies ("received it", "haven't got it", "let me check", etc.)
- HubSpot kit property map: VR Headset → `vr_headset_oculus_status`, Microbit → `microbit_kit_status`, Makey-Makey → `makey_makey_kit_status__t_`, Arduino → `arduino_kit_status`
- Status value on confirmation: `Received by the Parents`

---

## [2026-04-25] — Learner Course Progression (Course Planner)

### Course Planner — New Page
- New "Course Planner" sidebar page for predicting learner course completions
- Ingests Athena CPRS + PRMS CSV data (paste into sheets)
- Computes: sessions done, frequency (last 28 days), classes left, projected completion date
- Alert levels: 🔴 Critical (≤4 weeks + migration needed), 🟡 Warning (≤6 weeks), 🟢 OK
- Sidebar badge shows critical alert count on every page load
- CCTC flag: teacher upskill < 71% on next course = migration needed

### Course Planner — Smart Migration Trigger
- "Trigger Migration" button: searches matching teachers, pre-fills top 3 matches
- Creates HubSpot ticket on migration pipeline with learner + teacher + reason
- Critical learners: "⚠ CLS Approval Required" warning on confirmation modal

### Course Planner — HubSpot Course History
- `_buildHealthMap()` fetches `propertiesWithHistory: ['current_course__t_']`
- Full course journey pulled from HubSpot (Fundamentals → Edublocks → Game Dev → Python 2.0)
- `courseNumberWithTeacher` now accurate (was showing "1st course" for 3rd/4th course learners)
- CCTC badge fires correctly for all learners regardless of CPRS window

---

## Earlier Releases

### Authentication & Security
- Force password reset flow with secure token
- Session timeout + re-authentication
- Hardened input handling across all forms

### Migration Tracker
- Full migration pipeline: CLS approval via Slack buttons
- Teacher matching by course, slot, persona
- HubSpot ticket auto-creation with deal properties

### Certificate Center (Initial)
- Bulk certificate generation from Google Slides template
- PDF export + email to parent
- HubSpot deal note with Drive links

### Teacher Persona & Upskill
- Teacher persona mapping (traits, age groups, availability)
- Course upskill progress tracking per teacher
- Smart teacher search with slot + course matching
