// Tie the manifest's <FunctionName> to our JS function.
Office.onReady(() => {
  // Map action id "highlightYellow" (from manifest) to the function below.
  Office.actions.associate("highlightYellow", highlightYellow);
});

function highlightYellow(event) {
  try {
    const item = Office.context.mailbox.item;

    item.body.getTypeAsync((typeRes) => {
      if (typeRes.status !== Office.AsyncResultStatus.Succeeded) {
        event.completed();
        return;
      }

      const isHtml = typeRes.value === Office.CoercionType.Html;

      if (isHtml) {
        // Read current selection as HTML and wrap it with a yellow span.
        item.body.getSelectedDataAsync(Office.CoercionType.Html, (sel) => {
          const html = (sel.value || "").toString();
          const wrapped =
            `<span style="background-color:yellow">${html}</span>`;
          item.body.setSelectedDataAsync(
            wrapped,
            { coercionType: Office.CoercionType.Html },
            () => event.completed()
          );
        });
      } else {
        // Fallback: keep plain text as-is (can't add HTML in text bodies).
        item.body.getSelectedDataAsync(Office.CoercionType.Text, (sel) => {
          const text = (sel.value || "").toString();
          item.body.setSelectedDataAsync(
            text,
            { coercionType: Office.CoercionType.Text },
            () => event.completed()
          );
        });
      }
    });
  } catch (e) {
    // Always complete the event to avoid spinner hang.
    event.completed();
  }
}
