(function () {
  function log(message) {
    console.info('[Zignero:event-probe] ' + message);
  }

  function onNewMessageComposeHandler(event) {
    log('Compose event received');
    try {
      Office.context.mailbox.item.notificationMessages.addAsync(
        'zignero-event-probe',
        {
          type: 'informationalMessage',
          message: 'Zignero event diagnostic fired.'
        },
        function (result) {
          log('Notification status: ' + result.status);
          try {
            event.completed();
            log('Event completed');
          } catch (error) {
            log('Event completion failed');
          }
        }
      );
    } catch (error) {
      log('Notification failed');
      try {
        event.completed();
        log('Event completed');
      } catch (completionError) {
        log('Event completion failed');
      }
    }
  }

  log('Script loaded');
  log('Office.js available: ' + (typeof Office !== 'undefined'));
  if (typeof Office !== 'undefined' && Office.actions && typeof Office.actions.associate === 'function') {
    Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
    log('Event handler registered: onNewMessageComposeHandler');
    if (typeof Office.onReady === 'function') {
      log('Office.onReady called');
      Office.onReady().then(function () {
        log('Office.onReady completed');
      }, function () {
        log('Office.onReady failed');
      });
    } else {
      log('Office.onReady unavailable');
    }
  } else {
    log('Office actions unavailable');
  }
}());
