# On message send

This sample uses the Smart Alerts `OnMessageSend` event to prepend an HTML banner
containing a remote image to a message body before sending. It is a minimal
reproduction scenario for investigating send failures when replying in new
Outlook on Windows, not a production message-validation solution.

## Manifest and prerequisites

- [Manifest](../manifests/onMessageSend.xml).
- An Outlook test mailbox with custom add-in installation enabled.
- A client and account supporting Smart Alerts and Mailbox 1.12. Use new Outlook
  on Windows to investigate the reply/send failure scenario.
- `ReadWriteMailbox` permission as declared in the manifest.
- The sample files and its own [icons](./assets) deployed over HTTPS.
- Network access to the external banner image URL in
  [launchevent.js](./launchevent.js).

Use only test messages and recipients. Sending modifies the message body and
adds a reference to an externally hosted image, which the recipient's client
may download or block.

For repository setup, deployment, custom hosting, and manifest sideloading, see
the [repository README](../README.md). The hosted sample does not require a local
Node.js installation.

## Test steps

1. Deploy the files and sideload the manifest using the repository instructions.
2. In new Outlook on Windows, open a test message and select **Reply**.
3. Enter a short test response and send it to a test recipient.
4. Observe whether sending succeeds or Outlook reports a send failure. Record
   the Outlook version, any displayed error, and whether the message remains in
   Drafts. The reported reproduction scenario is a send failure after the body
   is updated; it may depend on the client version and environment.
5. If delivery succeeds, inspect the received message's HTML body for the
   prepended banner. The remote image may be blocked even when its HTML is
   present.
6. Compare the result with a newly composed test message, then repeat the reply
   test with this add-in removed to determine whether the failure depends on
   the sample.

Each invocation prepends another banner; repeated send attempts can therefore
add multiple banners. Start with a fresh reply for each isolated test.

## How it works

[commands.html](./commands.html) loads the event handler in
[launchevent.js](./launchevent.js). The manifest also registers the script for the
JavaScript event runtime on clients that use it.

The handler reads the HTML body, prepends a banner containing a remote `<img>`,
writes the updated HTML body, and completes the event with `allowEvent: true`.
If reading or writing fails, it completes with `allowEvent: false` and an error
message. The manifest uses `SendMode="PromptUser"`, so Outlook may offer the user
a choice to send anyway when a check fails.

The **Open task pane** ribbon command opens
[taskpane.html](./taskpane.html), which currently contains placeholder
informational text. It is not required to trigger the send handler.

This add-in's original icons are stored in [assets](./assets), not in the
repository's shared assets folder. Reinstall the updated manifest after
deployment to pick up the relocated icon URLs.
