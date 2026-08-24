(function () {
    "use strict";

    var INTERNAL_DOMAIN_REGEX = /@(\w+\.)?riksbank\.se$/i;
    var TEXT_SV = "En eller flera mottagare är externa.";
    var TEXT_OTHER = "One or more recipients are external.";
    var KEY = "externalWarningKey";

    function getWarningText() {
        var lang = (Office.context.displayLanguage || "en").toLowerCase();
        return lang.indexOf("sv") === 0 ? TEXT_SV : TEXT_OTHER;
    }

    function isInternal(r) {
        var addr = (r.emailAddress || "").trim();
        if (!addr) { return true; }
        if (addr.indexOf("@") === -1) { return true; }
        return INTERNAL_DOMAIN_REGEX.test(addr);
    }

    function countExternal(list) {
        var c = 0;
        for (var i = 0; i < list.length; i++) {
            if (!isInternal(list[i])) { c++; }
        }
        return c;
    }

    function evaluate() {
        var item = Office.context.mailbox.item;
        var fields = [];
        if (item.to) { fields.push(item.to); }
        if (item.cc) { fields.push(item.cc); }
        if (item.bcc) { fields.push(item.bcc); }

        var pending = fields.length;
        var external = 0;
        if (pending === 0) { setNotification(0); return; }

        fields.forEach(function (f) {
            f.getAsync(function (res) {
                if (res.status === Office.AsyncResultStatus.Succeeded) {
                    external += countExternal(res.value);
                }
                if (--pending === 0) { setNotification(external); }
            });
        });
    }

    function setNotification(external) {
        var nm = Office.context.mailbox.item.notificationMessages;
        if (external > 0) {
            nm.replaceAsync(KEY, {
                type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
                message: getWarningText(),
                icon: "icon16",
                persistent: true
            }, function (r) {
                if (r.status !== Office.AsyncResultStatus.Succeeded) {
                    // Om raden inte fanns, lägg till i stället
                    nm.addAsync(KEY, {
                        type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
                        message: getWarningText(),
                        icon: "icon16",
                        persistent: true
                    });
                }
            });
        } else {
            nm.removeAsync(KEY);
        }
    }

    function onCompose(event) {
        try {
            var item = Office.context.mailbox.item;
            if (item.addHandlerAsync) {
                item.addHandlerAsync(Office.EventType.RecipientsChanged, function () {
                    evaluate();
                });
            }
            evaluate();
        } catch (e) { /* ignore */ }
        event.completed();
    }

    // Registrera event-funktioner
    if (typeof Office !== "undefined") {
        Office.onReady(function () {
            Office.actions.associate("onComposeHandler", onCompose);
        });
    }
    window.onComposeHandler = onCompose;
})();
