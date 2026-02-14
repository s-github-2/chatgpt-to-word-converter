chrome.runtime.onInstalled.addListener(() => {
    chrome.contextMenus.create({
        id: "convert-to-word",
        title: "Convert to Word",
        contexts: ["all"]
    });
});

chrome.contextMenus.onClicked.addListener((info, tab) => {
    if (info.menuItemId === "convert-to-word") {
        const url = tab.url;
        if (!url.includes("chatgpt.com/share/")) {
            chrome.scripting.executeScript({
                target: { tabId: tab.id },
                func: () => alert("This does not look like a ChatGPT Shared Link.\nPlease ensure the URL starts with 'https://chatgpt.com/share/'")
            });
            return;
        }

        console.log("Sending URL to native host:", url);

        chrome.runtime.sendNativeMessage(
            'com.sjsha.chatgpt_converter',
            { url: url },
            (response) => {
                if (chrome.runtime.lastError) {
                    console.error("Native host error:", chrome.runtime.lastError.message);
                    chrome.scripting.executeScript({
                        target: { tabId: tab.id },
                        func: (msg) => alert("Error communicating with native host:\n" + msg),
                        args: [chrome.runtime.lastError.message]
                    });
                } else {
                    console.log("Native host response:", response);
                    chrome.scripting.executeScript({
                        target: { tabId: tab.id },
                        func: (resp) => alert(resp.message || "Conversion started!"),
                        args: [response || {}]
                    });
                }
            }
        );
    }
});
