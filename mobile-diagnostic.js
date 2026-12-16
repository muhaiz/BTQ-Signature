Office.onReady(function () {});

function onNewMessageComposeHandler(event) {
    try {
        var html =
            "<p>Kind Regards,</p>" +
            "<p><b>BTQ Mobile Signature Test</b></p>" +
            "<p>Mobile event activation successful.</p>";

        Office.context.mailbox.item.body.setSignatureAsync(
            html,
            { coercionType: Office.CoercionType.Html },
            function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    console.log("BTQ MOBILE TEST: SUCCESS");
                } else {
                    console.error("BTQ MOBILE TEST: FAILED", result.error);
                }

                event.completed();
            }
        );
    } catch (error) {
        console.error("BTQ MOBILE TEST:", error);
        event.completed();
    }
}

Office.actions.associate(
    "onNewMessageComposeHandler",
    onNewMessageComposeHandler
);
