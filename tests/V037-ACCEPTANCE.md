# V0.3.7 acceptance gates

Run node --test tests/v037.test.cjs from the repository root using Node 20 or later. Tests cover pure validation, fictional aggregation, recovery of the profile and HTML script ordering. They do not prove browser behaviour or Access runtime compatibility.

## Browser acceptance (not yet signed off)

Use an isolated test profile with fictional learner details. Do not clear real learner storage. Keep original backups.

1. Restore a profile backup with 2/8 evidence items, then a backup with 3/8. Verify the live count and exact eight statuses in student HTML, lecturer HTML, PDF and XLSX exports from the same tab. Restore the pre-restore recovery backup and repeat. Verify the historical receipt is clearly identified and the current saved count agrees with exports.
2. Change an evidence item in another tab of the same origin, check that the displayed checklist updates, then close the other tab before restoring. Test invalid JSON and invalid evidence values; verify no change to saved records.
3. Verify the remaining legacy backup keys, student designs, test histories and accessibility preferences. Partial backups intentionally leave omitted records unchanged.
4. Open Part B Advanced practice in guided and independent modes. Exercise each module, keyboard-only navigation, screen reader labels and feedback, high contrast, large text and plain English. Ensure the optional module is hidden in exam practice and while the timer runs.
5. Verify both authorised resource links with a student account. Execute supplied VBA and SQL in desktop Access using a working copy of the authorised database and verify actual results. Worked solutions remain in restricted college storage, not in this public repository.
6. Test Excel native numbers, PDF pagination, and all existing Part A and Part B navigation. Test on a second device using a downloaded backup.

Do not merge until these gates are signed off. Part B advanced practice attempts are session-only; download the practice log before leaving. No simulated work is authentic assessment evidence. The historical mismatch has not been independently reproduced; cross-tab synchronisation and explicit current versus historical checklist counts are defensive improvements, not a proven root-cause fix.
