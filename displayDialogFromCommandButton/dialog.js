Office.onReady(() => {
  const okButton = document.getElementById("okButton");
  okButton.addEventListener("click", () => {
    Office.context.ui.messageParent("close");
  });
  okButton.disabled = false;
  okButton.focus();
});
