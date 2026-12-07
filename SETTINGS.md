# Follow-up settings

Open **Follow-up settings** from an Outlook compose task pane. Save reusable timing and messages with **Save my defaults**, or choose **Save for this estimate** for a single draft. Each sender chooses a color scheme separately. To try a sample in a browser, open `settings.html?preview=1` from a local HTTP server.

## Sender integration

This branch prepares the editor and calendar logic for the existing reminder worker. The next integration step needs the original worker and the add-in manifest from the pilot project. The Exchange administrator handoff contains installation instructions and a permissions script.

- The editor stores mailbox defaults in `pesterDefaultsV1` and an estimate’s saved settings in its `pesterSequenceV1` draft property. Marking a normal estimate snapshots the sender’s saved defaults if the draft has no override. Existing tracking and one-minute pilot markers continue to use the existing tracking code.
- Wire the actual worker’s enrollment step to a validated snapshot. Confirm that the pilot's actual Outlook client and worker can retrieve the saved plan across the draft-to-sent transition. If that property is unavailable after sending, capture the snapshot in the worker’s private store before sending and associate it with the estimate using an opaque ID. Keep message templates out of internet headers.
- Use the actual sent date in the sender’s time zone. Pass `sentOn`, `asOf`, the number of successfully sent reminders, the last successful send date, and the reply state to `nextReminder` in `sequence.mjs`. It returns the next date and selected message. A null result ends the sequence. A future date is a wait. End dates are inclusive and durations count calendar days. **Skip weekends** counts weekdays for the intervals.
- Immediately before a due send, use the worker’s existing reply and recipient checks. Keep its delivery and retry records keyed by estimate and reminder number. A delayed run can send one due reminder and then waits the configured interval from that actual send. Preserve body line breaks and use the worker’s existing reply subject when the saved subject is empty.
- Exercise both the original one-minute self-test and a settings-enabled sequence with a test clock. Verify a reply, an elapsed end date, and a restarted worker before enabling settings-based delivery in Outlook.

Run the regression checks with `node --test test/*.test.mjs`.
