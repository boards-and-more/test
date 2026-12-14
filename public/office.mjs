export function officeHost(office) {
  const mailbox = office.context.mailbox;
  const succeeded = result => result?.status === office.AsyncResultStatus.Succeeded;
  return {
    current() {
      const item = mailbox.item;
      return item?.itemType === office.MailboxEnums.ItemType.Message &&
        typeof item.itemId === 'string' && item.itemId &&
        typeof item.body?.getAsync === 'function' && typeof item.displayReplyFormAsync === 'function' ? item : null;
    },
    readText(item) {
      return new Promise((resolve, reject) => {
        item.body.getAsync(office.CoercionType.Text, result => {
          if (succeeded(result) && typeof result.value === 'string') resolve(result.value);
          else reject(new Error('Nachrichtentext konnte nicht gelesen werden.'));
        });
      });
    },
    displayReply(item, html) {
      return new Promise((resolve, reject) => {
        item.displayReplyFormAsync(html, result => {
          if (succeeded(result)) resolve();
          else reject(new Error('Outlook konnte die Antwort nicht öffnen.'));
        });
      });
    },
    onItemChanged(handler) {
      // Not pinned: the live item ID is the primary guard; this event is extra invalidation where emitted.
      try { mailbox.addHandlerAsync(office.EventType.ItemChanged, handler, () => {}); } catch { /* optional */ }
    },
  };
}
