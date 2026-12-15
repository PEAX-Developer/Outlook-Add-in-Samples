# Display dialog from a command button

This sample adds one **Test displayDialog** ribbon button when composing a
message in Outlook. It uses the
[Office dialog API](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
to show a test message and an **OK** button.

## Manifest and prerequisites

- [Manifest](../manifests/displayDialogFromCommandButton.xml).
- An Outlook test mailbox with custom add-in installation enabled.
- An Outlook client supporting Mailbox 1.4 and ribbon commands.
- `ReadItem` permission, used to display item error notifications.
- The sample pages and [shared icons](../sharedassets) deployed to an HTTPS host.
  The command and dialog pages must have the same origin.

This is a static sample with no build step or Node.js dependency. For cloning,
deployment, custom hosting, and sideloading instructions, see the
[repository README](../README.md). If hosting elsewhere, update the manifest's
page and shared-asset URLs before installing it.

## Test steps

1. Deploy the files and sideload the manifest using the repository instructions.
2. Create a new message in Outlook.
3. Select **Test displayDialog** in the **Dialog sample** ribbon group or Apps
   menu. Allow the dialog if prompted.
4. Verify the dialog displays: **This is a test message from the Office dialog
   API.**
5. Select **OK**. Verify the dialog closes.
6. Run the command again, then use the dialog's window close button. Verify it
   closes and the command can be run again.

Errors opening or running the dialog are logged in the command runtime and shown
as an Outlook item notification. If a browser blocks the dialog, run the command
again and allow it when prompted.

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
