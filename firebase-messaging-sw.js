importScripts('https://www.gstatic.com/firebasejs/10.14.1/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/10.14.1/firebase-messaging-compat.js');

firebase.initializeApp({
  apiKey: "AIzaSyCTUic4kL6DDF4yFuhyxL1XXbrWNyoerlA",
  authDomain: "jobboard-notification.firebaseapp.com",
  projectId: "jobboard-notification",
  storageBucket: "jobboard-notification.firebasestorage.app",
  messagingSenderId: "325606700825",
  appId: "1:325606700825:web:9beb1f5575cdadcd73b788"
});

const messaging = firebase.messaging();

messaging.onBackgroundMessage((payload) => {
  const title = payload.notification?.title || '새로운 채용공고';
  const options = {
    body: payload.notification?.body || '새로운 채용공고가 등록되었습니다.',
    icon: './icon-192.png'
  };

  self.registration.showNotification(title, options);
});
