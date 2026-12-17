# Firebase Firestore Emulator untuk benchmark 12S3102 (Kelompok 5)
# Node.js (Firebase CLI) + Java 21 (dibutuhkan Firestore Emulator)
FROM node:22-bookworm-slim

COPY --from=eclipse-temurin:21-jre /opt/java/openjdk /opt/java/openjdk
ENV JAVA_HOME=/opt/java/openjdk
ENV PATH="${JAVA_HOME}/bin:${PATH}"

# Versi Firebase CLI dikunci supaya hasil dapat direproduksi
RUN npm install -g firebase-tools@14 \
    && firebase setup:emulators:firestore \
    && firebase setup:emulators:ui

WORKDIR /firebase
COPY firebase.json /firebase/firebase.json

# 8085 = Firestore, 4000 = Emulator UI, 4400 = Hub, 4500 = Logging, 9150 = Firestore WebSocket
EXPOSE 8085 4000 4400 4500 9150

CMD ["firebase", "emulators:start", "--only", "firestore", "--project", "demo-bdl-kelompok5"]
