(function () {
    "use strict";

    function onMessageSendHandler(event) {
        // Varningen visas endast i task pane och skickas aldrig med i meddelandet.
        // Vi tillåter alltid utskick.
        event.completed({ allowEvent: true });
    }

    // Registrera funktionen så att manifestet hittar den
    if (typeof Office !== "undefined") {
        Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
    }

    // Exponera globalt som fallback
    window.onMessageSendHandler = onMessageSendHandler;
})();