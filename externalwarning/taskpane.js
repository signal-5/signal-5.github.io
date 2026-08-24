(function () {
    "use strict";

    // Fångar name@riksbank.se och name@sub.riksbank.se
    var INTERNAL_DOMAIN_REGEX = /@(\w+\.)?riksbank\.se$/i;

    var NOTE_KEY = "externalWarningNote";

    var TEXT_SV = "En eller flera mottagare är externa.";
    var TEXT_OTHER = "One or more recipients are external.";

    function getWarningText() {
        var lang = (Office.context.displayLanguage || navigator.language || "en").toLowerCase();
        return lang.indexOf("sv") === 0 ? TEXT_SV : TEXT_OTHER;
    }

    // En mottagare är intern om den saknar @ (lokalt användarnamn)
    // eller om domänen matchar riksbank-regexp.
    function isInternal(recipient) {
        var addr = (recipient.emailAddress || "").trim();
        if (!addr) {
            return true;
        }
        if (addr.indexOf("@") === -1) {
            return true; // lokalt användarnamn utan domän
        }
        return INTERNAL_DOMAIN_REGEX.test(addr);
    }

    function countExternal(recipients) {
        var count = 0;
        for (var i = 0; i < recipients.length; i++) {
            if (!isInternal(recipients[i])) {
                count++;
            }
        }
        return count;
    }

    function collectAndEvaluate() {
        var item = Office.context.mailbox.item;
        var fields = [];

        if (item.to) { fields.push(item.to); }
        if (item.cc) { fields.push(item.cc); }
        if (item.bcc) { fields.push(item.bcc); }

        var pending = fields.length;
        if (pending === 0) {
            updateUI(0);
            return;
        }

        var externalCount = 0;

        fields.forEach(function (field) {
            field.getAsync(function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    externalCount += countExternal(result.value);
                }
                pending--;
                if (pending === 0) {
                    updateUI(externalCount);
                }
            });
        });
    }

    function updateUI(externalCount) {
        var warning = document.getElementById("warning");
        var warningText = document.getElementById("warning-text");
        var ok = document.getElementById("ok");

        if (externalCount > 0) {
            warningText.textContent = getWarningText();
            warning.classList.remove("hidden");
        } else {
            warning.classList.add("hidden");
        }
        ok.classList.add("hidden");

        setNotification(externalCount);
    }

    function setNotification(externalCount) {
        try {
            var item = Office.context.mailbox.item;
            if (!item || !item.notificationMessages) {
                return;
            }
            var nm = item.notificationMessages;

            if (externalCount > 0) {
                nm.replaceAsync(NOTE_KEY, {
                    type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
                    message: getWarningText(),
                    icon: "icon16",
                    persistent: true
                }, function (r) {
                    if (r.status !== Office.AsyncResultStatus.Succeeded) {
                        nm.addAsync(NOTE_KEY, {
                            type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
                            message: getWarningText(),
                            icon: "icon16",
                            persistent: true
                        });
                    }
                });
            } else {
                nm.removeAsync(NOTE_KEY);
            }
        } catch (e) {
            // notificationMessages kanske saknas i äldre klient – ignorera tyst
        }
    }

    function showError(msg) {
        var ok = document.getElementById("ok");
        var okText = document.getElementById("ok-text");
        var warning = document.getElementById("warning");
        warning.classList.add("hidden");
        ok.classList.remove("hidden");
        okText.textContent = "Fel: " + msg;
    }

    function registerRecipientHandlers() {
        var item = Office.context.mailbox.item;

        var handler = function () { collectAndEvaluate(); };

        // Lyssna på ändringar i mottagarfälten
        if (item.addHandlerAsync) {
            try {
                item.addHandlerAsync(Office.EventType.RecipientsChanged, handler);
            } catch (e) {
                // Äldre versioner kan sakna eventet; vi faller tillbaka på polling
            }
        }
    }

    Office.onReady(function (info) {
        try {
            if (info.host === Office.HostType.Outlook) {
                registerRecipientHandlers();
                collectAndEvaluate();
                setInterval(collectAndEvaluate, 3000);
            } else {
                showError("Ej Outlook-värd (" + info.host + ").");
            }
        } catch (e) {
            showError(e && e.message ? e.message : String(e));
        }
    });
})();