export class ReplyError extends Error {
  constructor(message, { unconfirmed = false } = {}) {
    super(message);
    this.unconfirmed = unconfirmed;
  }
}

const officeMessage = error => {
  const text = typeof error?.message === 'string' ? error.message.trim() : '';
  return text ? text.slice(0, 200) : '';
};

// Outlook may report the same message ID in EWS (+ /) or REST (_ -) form.
export const sameItemId = (a, b) => typeof a === 'string' && typeof b === 'string' &&
  a.replace(/_/gu, '+').replace(/-/gu, '/') === b.replace(/_/gu, '+').replace(/-/gu, '/');

export function officeHost(office, { confirmTimeoutMs = 15000 } = {}) {
  const mailbox = office.context.mailbox;
  const succeeded = result => result?.status === office.AsyncResultStatus.Succeeded;
  return {
    current() {
      const item = mailbox.item;
      return item?.itemType === office.MailboxEnums.ItemType.Message &&
        typeof item.body?.getAsync === 'function' &&
        (typeof item.displayReplyFormAsync === 'function' || typeof item.displayReplyForm === 'function') ? item : null;
    },
    readText(item) {
      return new Promise((resolve, reject) => {
        item.body.getAsync(office.CoercionType.Text, result => {
          if (succeeded(result) && typeof result.value === 'string') resolve(result.value);
          else reject(new Error(officeMessage(result?.error) || 'Could not read the email text.'));
        });
      });
    },
    // Opens a normal, editable reply (never reply-all, never sent or saved by the add-in).
    // Must be called synchronously from the click handler so Outlook keeps the user gesture.
    displayReply(item, html) {
      return new Promise((resolve, reject) => {
        let settled = false;
        let timer = null;
        const finish = (fn, value) => {
          if (settled) return;
          settled = true;
          clearTimeout(timer);
          fn(value);
        };
        const sync = asyncProblem => {
          if (typeof item.displayReplyForm !== 'function') {
            return finish(reject, new ReplyError(asyncProblem || 'This Outlook version cannot open reply drafts from add-ins.'));
          }
          try {
            item.displayReplyForm(html);
            finish(resolve, 'sync');
          } catch (error) {
            finish(reject, new ReplyError(officeMessage(error) || asyncProblem || 'Outlook did not open the reply draft.'));
          }
        };
        if (typeof item.displayReplyFormAsync !== 'function') return sync('');
        try {
          item.displayReplyFormAsync(html, result => {
            if (settled) return;
            if (succeeded(result)) finish(resolve, 'async');
            else sync(officeMessage(result?.error));
          });
        } catch (error) {
          return sync(officeMessage(error));
        }
        // Some Outlook versions open the draft but never call back; don't hang forever.
        if (!settled) {
          timer = setTimeout(() => finish(reject, new ReplyError('Outlook did not confirm the reply draft.', { unconfirmed: true })),
            confirmTimeoutMs);
        }
      });
    },
    onItemChanged(handler) {
      try { mailbox.addHandlerAsync(office.EventType.ItemChanged, handler, () => {}); } catch { /* optional */ }
    },
  };
}
