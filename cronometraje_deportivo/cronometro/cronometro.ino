// ============================================
// SISTEMA DE CRONOMETRAJE DEPORTIVO - ARDUINO
// ============================================

const int trig1 = 9;  // Sensor de inicio (salida)
const int echo1 = 8;

const int trig2 = 7;  // Sensor de llegada (meta)
const int echo2 = 6;

// LEDs del semáforo (opcional - conectar si deseas semáforo físico)
const int LED_ROJO = 13;
const int LED_AMARILLO = 12;
const int LED_VERDE = 11;

bool armado = false;
bool inicioDetectado = false;

unsigned long tiempoInicio;
unsigned long tiempoFin;

long medirDistancia(int trigPin, int echoPin) {
  digitalWrite(trigPin, LOW);
  delayMicroseconds(2);

  digitalWrite(trigPin, HIGH);
  delayMicroseconds(10);
  digitalWrite(trigPin, LOW);

  long duracion = pulseIn(echoPin, HIGH, 30000); // timeout de 30ms
  long distancia = duracion * 0.034 / 2;

  return distancia;
}

void apagarSemaforo() {
  digitalWrite(LED_ROJO, LOW);
  digitalWrite(LED_AMARILLO, LOW);
  digitalWrite(LED_VERDE, LOW);
}

void setup() {
  Serial.begin(9600);

  // Sensores ultrasónicos
  pinMode(trig1, OUTPUT);
  pinMode(echo1, INPUT);
  pinMode(trig2, OUTPUT);
  pinMode(echo2, INPUT);

  // LEDs del semáforo (opcional)
  pinMode(LED_ROJO, OUTPUT);
  pinMode(LED_AMARILLO, OUTPUT);
  pinMode(LED_VERDE, OUTPUT);

  apagarSemaforo();

  Serial.println("SISTEMA_LISTO");
}

void loop() {
  // Escuchar comandos desde Python
  if (Serial.available() > 0) {
    String comando = Serial.readStringUntil('\n');
    comando.trim();

    if (comando == "ARMAR") {
      armado = true;
      inicioDetectado = false;
      Serial.println("ARMADO");
    }
    else if (comando == "ROJO") {
      apagarSemaforo();
      digitalWrite(LED_ROJO, HIGH);
      Serial.println("LED_ROJO_OK");
    }
    else if (comando == "AMARILLO") {
      apagarSemaforo();
      digitalWrite(LED_AMARILLO, HIGH);
      Serial.println("LED_AMARILLO_OK");
    }
    else if (comando == "VERDE") {
      apagarSemaforo();
      digitalWrite(LED_VERDE, HIGH);
      Serial.println("LED_VERDE_OK");
    }
    else if (comando == "APAGAR") {
      apagarSemaforo();
      Serial.println("LED_APAGADO_OK");
    }
  }

  if (armado) {
    long d1 = medirDistancia(trig1, echo1);
    long d2 = medirDistancia(trig2, echo2);

    // Detección de inicio (sensor 1)
    if (!inicioDetectado && d1 > 0 && d1 < 50) {
      tiempoInicio = millis();
      inicioDetectado = true;
      Serial.println("INICIO");
      delay(200);
    }

    // Detección de llegada (sensor 2)
    if (inicioDetectado && d2 > 0 && d2 < 50) {
      tiempoFin = millis();
      float tiempo = (tiempoFin - tiempoInicio) / 1000.0;

      Serial.print("TIEMPO:");
      Serial.println(tiempo, 3);  // 3 decimales de precisión

      armado = false;
      inicioDetectado = false;
      apagarSemaforo();

      delay(500);
    }
  }
}
