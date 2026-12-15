# Display dialog from a command button

This sample adds a **Test displayDialog** button to every general-purpose Outlook
item command surface listed below. It uses the
[Office dialog API](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
to show a test message and an **OK** button.

## Manifest and prerequisites

- [Manifest](../manifests/displayDialogFromCommandButton.xml).
- An Outlook test mailbox with custom add-in installation enabled.
- An Outlook client supporting Mailbox 1.4 and ribbon commands. No-item-context
  activation and mobile message read support use the nested VersionOverrides 1.1
  definition, which requires Mailbox 1.13.
- `ReadItem` permission, used to display item error notifications.
- The sample pages and its own [icons](./assets) deployed to an HTTPS host.
  The command and dialog pages must have the same origin.

This is a static sample with no build step or Node.js dependency. For cloning,
deployment, custom hosting, and sideloading instructions, see the
[repository README](../README.md). If hosting elsewhere, update the manifest's
page and icon URLs before installing it.

## Command availability

| Context | Manifest command surface |
| --- | --- |
| Reading a message | `MessageReadCommandSurface` |
| No message selected or Reading Pane disabled (supported desktop clients, Mailbox 1.13) | `MessageReadCommandSurface` with `SupportsNoItemContext` |
| Composing, replying to, or forwarding a message | `MessageComposeCommandSurface` |
| Creating or editing a meeting as organizer | `AppointmentOrganizerCommandSurface` |
| Viewing a meeting as attendee | `AppointmentAttendeeCommandSurface` |
| Reading a message in Outlook on Android or iOS | `MobileMessageReadCommandSurface` |

The four desktop/web surfaces appear in both manifest override versions so that
Mailbox 1.4 clients retain item-context support. With Mailbox 1.13, the message-read
button opens a small task pane that launches the dialog automatically. Outlook
only supports `SupportsNoItemContext` with a `ShowTaskpane` action, not an
`ExecuteFunction` action. All other surfaces continue to invoke the function command.
Desktop/web commands use the **Dialog sample** ribbon group or Apps menu;
mobile message-read commands appear in the message's add-in actions.

There is no general-purpose Outlook `PrimaryCommandSurface` or `ContextMenu`;
those extension points in the
[command documentation](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/create-addin-commands)
apply to other Office applications. The sample does not add a separate classic
Outlook navigation module or repurpose specialized spam-reporting, mobile
online-meeting, or mobile appointment-logging surfaces. Event and contextual
activation points are not ribbon buttons. The sample does not declare commands
for mobile message compose or general mobile calendar views.

[No-item-context activation](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/contextless)
requires a supporting desktop client. Outlook on the web and new Outlook on
Windows still require a message selection, even with Mailbox 1.13. Enabling this
feature also automatically enables message multi-select and task pane pinning.

## Test steps

1. Deploy the files and sideload the manifest using the repository instructions.
2. Open an existing message in Outlook.
3. Select **Test displayDialog** from the appropriate command location above.
   Allow the dialog if prompted.
4. Verify the dialog displays: **This is a test message from the Office dialog
   API.**
5. Select **OK**. Verify the dialog closes.
6. Run the command again, then use the dialog's window close button. Verify it
   closes and the command can be run again.
7. Repeat for a new message, a reply/forward, a meeting you organize, and a
   meeting where you are an attendee.
8. In Outlook on Android or iOS, open a message and repeat using its add-in
   actions. Verify **OK** and the client's dialog dismissal control complete
   the command.
9. In a desktop client supporting no-item-context activation, deselect all
   messages or disable the Reading Pane. Verify **Test displayDialog** remains
   enabled and opens the task pane and dialog without an active item.
10. Close the dialog with **OK**, then select **Open dialog again** in the pane.
    Repeat using the dialog's window close button. Verify both allow reopening.
11. With no item selected, block the dialog or simulate a dialog API failure.
    Verify the error appears in the pane and **Open dialog again** is enabled.
    Repeat with an active item to verify item error notifications still work.

After deploying this update, reinstall the updated manifest to register the new
command action and no-item-context support. Test on each target client; declaring a surface does not
override client, account, or administrator restrictions.

Errors opening or running the dialog are logged in the command runtime and shown
as an Outlook item notification when an item is available. The message-read task
pane also displays errors, including when no item is selected. If a browser
blocks the dialog, run the command again (or use **Open dialog again**) and allow
it when prompted.

### Automated checks

With Node.js installed, run the focused command tests from the repository root:

```powershell
node --test .\displayDialogFromCommandButton\commands.test.js
```

These tests mock Office.js to cover no-item dialog launch, both close paths,
error reporting and retry, and existing function-command error notifications.
They do not replace the client activation tests above.

## How it works

- [commands.html](./commands.html) loads Office.js and the command script.
- [taskpane.html](./taskpane.html) loads the same script for no-item-context
  activation, with a retry button and an error status.
- [commands.js](./commands.js) registers `testDisplayDialog` and calls
  `Office.context.ui.displayDialogAsync`.
- [dialog.html](./dialog.html) displays the message and **OK** button.
- [dialog.js](./dialog.js) sends a `close` message using
  `Office.context.ui.messageParent` when **OK** is selected.

The command runtime receives the message, closes the dialog, and calls
`event.completed()` for function commands. Closing the dialog through its window
close button also completes the command. In the task pane, either close path
re-enables **Open dialog again** instead; no command event is required.

The purple dialog-window icon belongs to this add-in. Its PNGs include the
desktop sizes and mobile sizes at 1x, 2x, and 3x scale, all under [assets](./assets).
