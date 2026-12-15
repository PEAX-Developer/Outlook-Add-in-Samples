Office.onReady(() => {
  const openButton = document.getElementById("openDialogButton");
  if (openButton) {
    openButton.addEventListener("click", () => testDisplayDialog());
    testDisplayDialog();
  } else {
    Office.actions.associate("testDisplayDialog", testDisplayDialog);
  }
});

function testDisplayDialog(event) {
  let completed = false;
  const openButton = document.getElementById("openDialogButton");
  const status = document.getElementById("dialogStatus");

  if (openButton) {
    openButton.disabled = true;
    status.textContent = "";
  }

  function complete() {
    if (!completed) {
      completed = true;
      if (openButton) {
        openButton.disabled = false;
      }
      if (event) {
        event.completed();
      }
    }
  }

  function reportError(message) {
    console.error(message);
    if (status) {
      status.textContent = message;
    }

    const item = Office.context.mailbox.item;
    if (!item) {
      complete();
      return;
    }

    item.notificationMessages.replaceAsync(
      "displayDialogError",
      {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message: message.slice(0, 150)
      },
      result => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.error("Could not display the error notification.", result.error);
        }
        complete();
      }
    );
  }

  const dialogUrl = new URL("dialog.html", window.location.href).href;
  Office.context.ui.displayDialogAsync(
    dialogUrl,
    { height: 30, width: 30 },
    result => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reportError(`Could not open the dialog (${result.error.code}): ${result.error.message}`);
        return;
      }

      const dialog = result.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, args => {
        if (args.message === "close") {
          dialog.close();
          complete();
        }
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, args => {
        if (args.error === 12006) {
          complete();
        } else {
          reportError(`The dialog encountered an error (${args.error}).`);
        }
      });
    }
  );
}
