# Lease execution review (Apps Script 2.7.3)

The AppFolio bridge supplies the Out for Signing and Ready to Countersign lists, not an exact-document execution event. A missing lease is **Needs execution review**, not **Signed**. It remains visible and stops receiving automated tenant-signature reminders while its state is unknown. Existing document rows labeled Signed without proof are moved to review on the next successful bridge sync; previously recorded dates are retained but are not verification.

## Review a renewal

1. The sheet owner installs the working view via **AppFolio Tools > Set up lease working list**. This does not send email. Keep working data and history in **Lease Tracker**; **Lease Working List** is a read-only formula view, not a separate data source.
2. Open the exact AppFolio lease ID. Verify every required tenant signature and the management countersignature. If still pending, leave the row visible. If it was canceled, use the existing Cancelled status; do not record it as executed.
3. In the original Lease Tracker, choose the row and **AppFolio Tools > Verify execution for selected lease**. Paste the exact AppFolio document link or the Drive URL for that fully executed PDF. The review records the evidence link, exact lease ID, and review time, not an inferred signing date. The working view omits the row; the tracker retains it.
4. If the bridge reports the same lease pending again, it restores the pending state, records the previous evidence in Notes, and clears the prior verification from the working-view condition.

## Release checks

- Deploy a new version of the existing Apps Script web app rather than replacing the URL. Do not repoint the PC bridge, run a send, or change any reminder settings to verify this update.
- In an isolated sheet, check a partial signature, a countersign-pending lease, an old inferred Signed row, wrong-document evidence and one known executed lease. Confirm the installed formula renders and affects only the working view. Do not certify existing rows from the Signed label alone.
- Local regression commands: `node tests/apps_script.test.mjs`, `node tests/renewal_review.test.mjs`, and `python -m unittest discover -s tests -t .`.

