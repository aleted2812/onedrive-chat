// Configurazione Microsoft Graph
const msalConfig = {
    auth: {
        clientId: "IL_TUO_CLIENT_ID_DI_AZURE", // Sostituisci con il tuo Client ID
        authority: "https://login.microsoftonline.com/common",
        redirectUri: window.location.origin
    }
};

const msalInstance = new msal.PublicClientApplication(msalConfig);
let accessToken = "";
// Percorso del file su OneDrive (es. nella cartella radice o in una sottocartella)
const FILE_PATH = "root:/chat/messages.json"; 

async function login() {
    try {
        const loginResponse = await msalInstance.loginPopup({
            scopes: ["Files.ReadWrite", "User.Read"]
        });
        accessToken = loginResponse.accessToken;
        
        document.getElementById("login-container").style.display = "none";
        document.getElementById("chat-container").style.display = "block";
        
        // Avvia il loop per scaricare i messaggi ogni 3 secondi
        setInterval(loadMessages, 3000);
        loadMessages();
    } catch (error) {
        console.error("Errore di login:", error);
    }
}

async function loadMessages() {
    if (!accessToken) return;
    try {
        const response = await fetch(`https://graph.microsoft.com/v1.0/me/drive/${FILE_PATH}:/content`, {
            headers: { 'Authorization': `Bearer ${accessToken}` }
        });
        if (response.ok) {
            const messages = await response.json();
            renderMessages(messages);
        }
    } catch (error) {
        console.error("Errore nel caricamento dei messaggi:", error);
    }
}

function renderMessages(messages) {
    const chatBox = document.getElementById("chat-box");
    chatBox.innerHTML = "";
    messages.forEach(msg => {
        chatBox.innerHTML += `<div class="msg">
            <span class="user">${msg.user}:</span> ${msg.text}
            <span class="time">${msg.time}</span>
        </div>`;
    });
}

async function sendMessage() {
    const user = document.getElementById("username").value;
    const text = document.getElementById("message").value;
    if (!text.trim() || !accessToken) return;

    try {
        // 1. Scarica i messaggi correnti
        const response = await fetch(`https://graph.microsoft.com/v1.0/me/drive/${FILE_PATH}:/content`, {
            headers: { 'Authorization': `Bearer ${accessToken}` }
        });
        let messages = [];
        if (response.ok) messages = await response.json();

        // 2. Aggiungi il nuovo messaggio
        const now = new Date();
        messages.push({
            user: user,
            text: text,
            time: now.toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'})
        });

        // 3. Carica il file aggiornato su OneDrive (sovrascrittura)
        await fetch(`https://graph.microsoft.com/v1.0/me/drive/${FILE_PATH}:/content`, {
            method: 'PUT',
            headers: {
                'Authorization': `Bearer ${accessToken}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(messages, null, 2)
        });

        document.getElementById("message").value = "";
        renderMessages(messages);
    } catch (error) {
        console.error("Errore nell'invio:", error);
    }
}