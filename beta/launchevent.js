// Runs when the person presses Send. Asks once if the message goes outside the company with no encryption set.
// Written in ES5, in one file, with no page: classic Outlook runs it without a browser.
// No "a ? b : c" either: older classic Outlook then refuses to load the file.
// If anything here fails, the message is sent as normal. It must never hold up mail.
function onMessageSendHandler(event) {
    'use strict';
    var item = Office.context.mailbox.item;
    var finished = false;
    // Outlook complains to the person after 5 seconds, so give up before that.
    var timer = setTimeout(allow, 4000);

    function allow() { finish({ allowEvent: true }); }
    function finish(answer) {
        if (finished) { return; }
        finished = true;
        clearTimeout(timer);
        event.completed(answer);
    }
    function safely(step) {
        return function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) { allow(); return; }
            try { step(result.value); } catch (e) { allow(); }
        };
    }
    function domain(address) { return String(address || '').split('@').pop().toLowerCase(); }

    function outsiders(recipients) {
        var own = domain(Office.context.mailbox.userProfile.emailAddress);
        var found = [], i, r;
        for (i = 0; i < recipients.length; i++) {
            r = recipients[i];
            // 'user' and 'distributionList' are people and lists in the sender's own organization.
            if (domain(r.emailAddress) !== own && r.recipientType !== 'user' && r.recipientType !== 'distributionList') {
                found.push(r.emailAddress || r.displayName);
            }
        }
        return found;
    }

    function ask(found) {
        var shown = found.slice(0, 2).join(', ').substring(0, 200);
        var more = '';
        if (found.length > 2) { more = ' and ' + (found.length - 2) + ' more'; }
        finish({
            allowEvent: false,
            errorMessage: 'Do you want to encrypt this message? It is going outside your company to ' + shown + more +
                ', and encryption is not turned on in the add-in.',
            cancelLabel: 'Choose encryption',
            commandId: 'msgComposeOpenPaneButton'
        });
    }

    try {
        if (Office.context.roamingSettings.get('sendPrompt') === 'off') { allow(); return; }
        item.internetHeaders.getAsync(['x-encryptmethod'], safely(function (headers) {
            var name;
            for (name in headers) { if (headers[name]) { allow(); return; } }
            item.to.getAsync(safely(function (to) {
                item.cc.getAsync(safely(function (cc) {
                    item.bcc.getAsync(safely(function (bcc) {
                        var found = outsiders(to.concat(cc, bcc));
                        if (found.length) { ask(found); } else { allow(); }
                    }));
                }));
            }));
        }));
    } catch (e) {
        allow();
    }
}

Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
