# Display dialog from a command button

This sample adds a **Test displayDialog** button to every general-purpose Outlook
item command surface listed below. It uses the
[Office dialog API](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
to show a test message and an **OK** button.

## Manifest and prerequisites

- [Manifest](../manifests/displayDialogFromCommandButton.xml).
- An Outlook test mailbox with custom add-in installation enabled.
- An Outlook client supporting Mailbox 1.4 and ribbon commands. Mobile message
  read support uses the nested VersionOverrides 1.1 definition and Mailbox 1.5.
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
| Composing, replying to, or forwarding a message | `MessageComposeCommandSurface` |
| Creating or editing a meeting as organizer | `AppointmentOrganizerCommandSurface` |
| Viewing a meeting as attendee | `AppointmentAttendeeCommandSurface` |
| Reading a message in Outlook on Android or iOS | `MobileMessageReadCommandSurface` |

The four desktop/web surfaces appear in both manifest override versions so that
Mailbox 1.4 clients retain support. Every surface uses an `ExecuteFunction` action
to launch the dialog directly; no task pane is opened.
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
is only supported for `ShowTaskpane` actions in Message Read mode, not for
`ExecuteFunction` commands. This sample intentionally uses a direct dialog
command, so Outlook requires an active item and may disable the button when no
item is active. There is no supported manifest setting that enables this direct
dialog command without an item. Outlook on the web and new Outlook on Windows
also require a selected message even for no-item-context task panes.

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
9. Verify each supported item context opens only the dialog, not a task pane.
10. Block the dialog or simulate a dialog API failure. Verify an item error
    notification is displayed and the command can be run again.

After deploying this update, reinstall the updated manifest to register the new
function-command action. If Outlook still opens a task pane, remove and sideload
the updated manifest (version 1.0.3.0), then restart Outlook to discard the old
command registration. Test on each target client; declaring a surface does not
override client, account, or administrator restrictions.

Errors opening or running the dialog are logged in the command runtime and shown
as an Outlook item notification when an item is available. If no item is
available when an error occurs, it is logged and the command still completes.
If a browser blocks the dialog, run the command again and allow it when prompted.

## How it works

- [commands.html](./commands.html) loads Office.js and the command script.
- [commands.js](./commands.js) registers `testDisplayDialog` and calls
  `Office.context.ui.displayDialogAsync`.
- [dialog.html](./dialog.html) displays the message and **OK** button.
- [dialog.js](./dialog.js) sends a `close` message using
  `Office.context.ui.messageParent` when **OK** is selected.

The command runtime receives the message, closes the dialog, and calls
`event.completed()`. Closing the dialog through its window close button also
completes the command.

The purple dialog-window icon belongs to this add-in. Its PNGs include the
desktop sizes and mobile sizes at 1x, 2x, and 3x scale, all under [assets](./assets).
