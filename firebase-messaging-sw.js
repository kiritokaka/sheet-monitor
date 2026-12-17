importScripts('./push-config.js');
importScripts('https://www.gstatic.com/firebasejs/12.6.0/firebase-app-compat.js','https://www.gstatic.com/firebasejs/12.6.0/firebase-messaging-compat.js');
firebase.initializeApp(PUSH_CONFIG.firebase);
firebase.messaging();
// FCM displays notification payloads automatically while the app is hidden.
