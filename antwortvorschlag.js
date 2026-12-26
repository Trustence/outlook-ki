/* global Office */
// Outlook startet diese Datei, sobald eine E-Mail geschrieben wird. Bei Antworten zeigt sie einen Hinweis über dem Text.
// Sie liest keine E-Mail und sendet nichts. Erst ein Klick auf den Hinweis öffnet den KI-Assistenten, der dann schreibt.
// Das klassische Outlook führt sie ohne Browser aus: kein import, kein localStorage, nur altes JavaScript.
function onNewMessageCompose(event) {
  var item = Office.context.mailbox.item;
  item.getComposeTypeAsync(function (result) {
    if (result.status !== Office.AsyncResultStatus.Succeeded || result.value.composeType !== Office.MailboxEnums.ComposeType.Reply) {
      event.completed();
      return;
    }
    item.notificationMessages.addAsync('antwortvorschlag', {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: 'Soll der KI-Assistent diese Antwort schreiben?',
      icon: 'icon16',
      actions: [{
        actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
        actionText: 'Antwort mit KI schreiben',
        commandId: 'composeButton',
        contextData: JSON.stringify({ antwortStarten: String(new Date().getTime()) })
      }]
    }, function () {
      event.completed();
    });
  });
}

Office.actions.associate('onNewMessageCompose', onNewMessageCompose);
