#include <SPI.h>
#include <MFRC522.h>
#include <string.h>

#define SS_PIN 10
#define RST_PIN 9
#define SERIAL_BAUD 9600

// Timing parameters for reliable card detection and double-read verification
#define CARD_SETTLE_MS 40UL          // Wait after detection so card stabilizes in RF field
#define READ_RETRY_COUNT 3           // Retries if an edge-of-field read fails
#define READ_RETRY_DELAY_MS 20UL     // Delay between retry attempts
#define CONFIRM_READ_DELAY_MS 45UL   // Wait before second confirmation read
#define SCAN_COOLDOWN_MS 1200UL      // Cooldown before re-sending the same UID while held
#define HEALTH_CHECK_INTERVAL_MS 5000UL

MFRC522 rfid(SS_PIN, RST_PIN);

byte lastSentUid[10];
byte lastSentSize = 0;
unsigned long lastSentTimeMs = 0;
bool hasLastSent = false;
unsigned long lastHealthCheckMs = 0;
bool readerHealthy = false;

// CRC-16/CCITT-FALSE (poly 0x1021, init 0xFFFF) to detect UART bit flips
uint16_t computeCRC16(const char *data, size_t len) {
  uint16_t crc = 0xFFFF;
  for (size_t i = 0; i < len; i++) {
    crc ^= ((uint16_t)(uint8_t)data[i]) << 8;
    for (byte bit = 0; bit < 8; bit++) {
      if (crc & 0x8000) {
        crc = (crc << 1) ^ 0x1021;
      } else {
        crc <<= 1;
      }
    }
  }
  return crc;
}

bool isValidUID(const byte *uidBytes, byte uidSize) {
  if (uidSize != 4 && uidSize != 7 && uidSize != 10) {
    return false;
  }

  bool allZero = true;
  bool allFF = true;
  for (byte i = 0; i < uidSize; i++) {
    if (uidBytes[i] != 0x00) {
      allZero = false;
    }
    if (uidBytes[i] != 0xFF) {
      allFF = false;
    }
  }

  return !allZero && !allFF;
}

bool initReader() {
  rfid.PCD_Init();
  delay(80);

  byte version = rfid.PCD_ReadRegister(MFRC522::VersionReg);
  if (version == 0x00 || version == 0xFF) {
    delay(150);
    rfid.PCD_Init();
    delay(80);
    version = rfid.PCD_ReadRegister(MFRC522::VersionReg);
  }

  readerHealthy = (version != 0x00 && version != 0xFF);
  return readerHealthy;
}

bool readUIDWithRetry(byte *outUid, byte *outSize) {
  for (byte attempt = 0; attempt < READ_RETRY_COUNT; attempt++) {
    if (attempt > 0) {
      delay(READ_RETRY_DELAY_MS);
      rfid.PICC_IsNewCardPresent();
    }

    if (rfid.PICC_ReadCardSerial()) {
      byte sz = rfid.uid.size;
      if (isValidUID(rfid.uid.uidByte, sz)) {
        *outSize = sz;
        memcpy(outUid, rfid.uid.uidByte, sz);
        return true;
      }
    }
  }
  return false;
}

bool confirmUIDAfterWakeup(byte *outUid, byte *outSize) {
  for (byte attempt = 0; attempt < READ_RETRY_COUNT; attempt++) {
    if (attempt > 0) {
      delay(READ_RETRY_DELAY_MS);
    }

    byte atqa[2];
    byte atqaSize = sizeof(atqa);
    MFRC522::StatusCode status = rfid.PICC_WakeupA(atqa, &atqaSize);
    if (status != MFRC522::STATUS_OK) {
      continue;
    }

    if (rfid.PICC_ReadCardSerial()) {
      byte sz = rfid.uid.size;
      if (isValidUID(rfid.uid.uidByte, sz)) {
        *outSize = sz;
        memcpy(outUid, rfid.uid.uidByte, sz);
        return true;
      }
    }
  }
  return false;
}

// Bit-1-safe nibble alphabet: every character has bit 1 (0x02) set to 1
static const char SAFE_HEX[] = "2367BCFGJKNORSVW";

void sendLineLF(const char *msg) {
  Serial.print(msg);
  Serial.write('\n');
  Serial.flush();
}

void sendVerifiedUID(const byte *uidBytes, byte uidSize) {
  char payload[32];
  size_t pos = 0;

  payload[pos++] = 'R';
  payload[pos++] = 'F';
  payload[pos++] = ':';
  payload[pos++] = SAFE_HEX[(uidSize >> 4) & 0x0F];
  payload[pos++] = SAFE_HEX[uidSize & 0x0F];

  for (byte i = 0; i < uidSize; i++) {
    byte b = uidBytes[i];
    payload[pos++] = SAFE_HEX[(b >> 4) & 0x0F];
    payload[pos++] = SAFE_HEX[b & 0x0F];
  }

  uint16_t crc = computeCRC16(payload, pos);

  char message[40];
  memcpy(message, payload, pos);
  message[pos++] = ':';
  message[pos++] = SAFE_HEX[(crc >> 12) & 0x0F];
  message[pos++] = SAFE_HEX[(crc >> 8) & 0x0F];
  message[pos++] = SAFE_HEX[(crc >> 4) & 0x0F];
  message[pos++] = SAFE_HEX[crc & 0x0F];
  message[pos] = '\0';

  // Allow SPI/RF current to settle before UART transmission
  delay(10);
  sendLineLF(message);
  delay(30);
  sendLineLF(message);
}

void checkReaderHealth() {
  unsigned long nowMs = millis();
  if ((nowMs - lastHealthCheckMs) < HEALTH_CHECK_INTERVAL_MS) {
    return;
  }
  lastHealthCheckMs = nowMs;

  byte version = rfid.PCD_ReadRegister(MFRC522::VersionReg);
  if (version == 0x00 || version == 0xFF) {
    bool wasHealthy = readerHealthy;
    if (initReader()) {
      sendLineLF("RF_RCV");
    } else if (wasHealthy) {
      sendLineLF("RF_NO");
    }
  } else if (!readerHealthy) {
    if (initReader()) {
      sendLineLF("RF_OK");
    }
  }
}

void setup() {
  Serial.begin(SERIAL_BAUD);
  while (!Serial) {
    ;
  }

  pinMode(SS_PIN, OUTPUT);
  digitalWrite(SS_PIN, HIGH);

  SPI.begin();
  initReader();
  lastHealthCheckMs = millis();

  // Start on a clean LF line (bit-1-safe) after reset/bootloader noise
  Serial.write('\n');
  if (!readerHealthy) {
    sendLineLF("RF_NO");
  } else {
    sendLineLF("RF_OK");
  }
}

void loop() {
  if (!rfid.PICC_IsNewCardPresent()) {
    checkReaderHealth();
    return;
  }

  // Wait briefly after initial detection so the card stabilizes in the RF field
  delay(CARD_SETTLE_MS);

  byte uid1[10];
  byte size1 = 0;
  if (!readUIDWithRetry(uid1, &size1)) {
    rfid.PICC_HaltA();
    rfid.PCD_StopCrypto1();
    return;
  }

  // Halt and re-read after a short interval to confirm the exact same UID
  rfid.PICC_HaltA();
  rfid.PCD_StopCrypto1();
  delay(CONFIRM_READ_DELAY_MS);

  byte uid2[10];
  byte size2 = 0;
  bool confirmed = confirmUIDAfterWakeup(uid2, &size2);

  rfid.PICC_HaltA();
  rfid.PCD_StopCrypto1();

  if (!confirmed || size1 != size2 || memcmp(uid1, uid2, size1) != 0) {
    delay(60);
    return;
  }

  unsigned long nowMs = millis();
  if (hasLastSent && size1 == lastSentSize &&
      memcmp(uid1, lastSentUid, size1) == 0 &&
      (nowMs - lastSentTimeMs) < SCAN_COOLDOWN_MS) {
    return;
  }

  memcpy(lastSentUid, uid1, size1);
  lastSentSize = size1;
  lastSentTimeMs = nowMs;
  hasLastSent = true;

  sendVerifiedUID(uid1, size1);
}
