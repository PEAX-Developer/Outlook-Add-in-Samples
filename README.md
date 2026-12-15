# Outlook-Add-in-Samples
Outlook Add-in Samples (hosted in Azure)

Shared assets belong in [sharedassets](./sharedassets). Each add-in should
reference only its own files or shared assets, never another add-in's folder.

## Display dialog from a command button

The [displayDialogFromCommandButton](./displayDialogFromCommandButton) sample adds
one **Test displayDialog** ribbon button when composing a message in Outlook.
It uses the [Office dialog API](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
to show a test message. Select **OK** to send a message to the command runtime,
which closes the dialog and completes the command. Closing the dialog with its
window close button also completes the command.

After these files are deployed to the existing Azure Static Web Apps site,
sideload [the manifest](./manifests/displayDialogFromCommandButton.xml) in Outlook.
Create a new message, select **Test displayDialog** in the **Dialog sample** group
(or the Apps menu), and allow the dialog if prompted. Verify the test message is
displayed and **OK** closes it. Run the command again and verify the window close
button also works. Errors opening or running the dialog are logged and shown as
an Outlook notification.

This is a static sample with no build step or Node.js dependency. The command and
dialog pages must be hosted on the same HTTPS origin. If hosting elsewhere,
update the URLs in the manifest, including the icons from
[sharedassets](./sharedassets).
