# Follow-up settings

Open **Follow-up settings** from a Pester compose pane. **Save my defaults** stores a personal message set in the sender’s Outlook mailbox. **Save for this estimate** overrides one draft. The schedule starts at the actual estimate send time in the sender’s time zone.

The default interval is three business days and the window is 60 business days, inclusive. An uninterrupted sequence has 20 reminder slots. The estimate date is day zero. Select **Business days** to skip weekends and entered office closures or **Every day** to include them. The 30-, 60-, and 90-day cutoffs use the selected day count. A custom business or calendar duration or a fixed end date can be set independently.

Set one to ten subjects and messages. The default cycles through them in order. Repeat-last and stop-after-last are available. A blank subject uses the estimate subject. A matched human reply ends the sequence. Earlier saved calendar-day plans retain their original meaning.

## Connecting the work PC

The Windows pilot sender is in the private Pester work-PC repository. The stock schedule is built in. Saving a custom plan in Outlook also requests a JSON download. The sender imports matching files from the current user’s Downloads or its local plans folder. If Outlook suppresses downloads, select **Download sender copy**. Move that file to the sender PC when editing on a different device. Only a plan fingerprint travels on the estimate. The worker waits for a matching file before sending.

The original one-minute pilot uses its own tracking marker. Open **Pester** in Outlook for the saved follow-up schedule. To move an unsent draft from the one-minute pilot to the new sender, open it in **Pester**, select **Remove tracking**, then select **Track estimate** again.

**Request read receipts for reminders** sends a standard optional receipt request. A matching positive read receipt can appear in the Windows status view. Outlook also displays returned receipts in the mailbox. Link clicks are outside this release. A browser-only sample is available at `settings.html?preview=1`.

Run `node --test test/*.test.mjs` for the calendar and Outlook settings checks.
