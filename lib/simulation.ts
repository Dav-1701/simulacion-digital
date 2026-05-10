export interface SimulationParams {
  muArrival: number;    // media tiempo entre llegadas (ms)
  muProcess: number;    // media tiempo de procesamiento (ms)
  sigmaProcess: number; // desviación tiempo de procesamiento (ms)
  packetMin: number;    // tamaño mínimo paquete (KB)
  packetMax: number;    // tamaño máximo paquete (KB)
}

export interface RandomVars {
  uArrival: number;     // U para exponencial
  xArrival: number;     // tiempo entre llegadas
  u1Process: number;    // R1 para Box-Muller
  u2Process: number;    // R2 para Box-Muller
  z1Process: number;    // Z1 de Box-Muller
  z2Process: number;    // Z2 de Box-Muller
  x1Process: number;    // tiempo de procesamiento (de Z1)
  x2Process: number;    // segunda variable normal (de Z2)
  uPacket: number;      // U para uniforme
  xPacket: number;      // tamaño del paquete
}

export interface PetitionResult {
  petition: number;
  arrivalTime: number;      // tiempo entre llegadas (ms)
  absoluteArrival: number;  // tiempo absoluto de llegada desde t=0 (ms)
  processTime: number;       // tiempo de procesamiento (ms)
  packetSize: number;        // tamaño del paquete (KB)
  totalTime: number;         // llegada + procesamiento (pregunta original)
  serviceStart: number;      // momento en que inicia procesamiento (ms)
  serviceEnd: number;        // momento en que termina (ms)
  waitTime: number;          // tiempo esperando en cola (ms)
  systemTime: number;        // tiempo real en el sistema = fin - llegada absoluta (ms)
  randomVars: RandomVars;
}

export interface SimulationResult {
  petitions: PetitionResult[];
  metrics: {
    // Pregunta 1
    countFastArrivalSlowProcess: number;
    // Pregunta 2
    sumTop3ProcessPacketSize: number;
    top3Indices: number[];
    // Pregunta 3: tiempo real en el sistema (incluye cola)
    avgSystemTime: number;
    avgWaitTime: number;
  };
}

// Semilla para reproducibilidad (simple LCG)
let seed = Date.now();
export function setSeed(s: number) {
  seed = s;
}

export function random(): number {
  seed = (seed * 1664525 + 1013904223) % 4294967296;
  return seed / 4294967296;
}

// 1. Transformada Inversa Exponencial: X = -μ · ln(R)
export function exponentialMean(mu: number): { u: number; x: number } {
  const u = random();
  const x = -mu * Math.log(u);
  return { u, x };
}

// 2. Normal - Box-Muller
export function normalBoxMuller(mu: number, sigma: number): { u1: number; u2: number; z1: number; z2: number; x1: number; x2: number } {
  const u1 = random();
  const u2 = random();
  const z1 = Math.sqrt(-2 * Math.log(u1)) * Math.cos(2 * Math.PI * u2);
  const z2 = Math.sqrt(-2 * Math.log(u1)) * Math.sin(2 * Math.PI * u2);
  const x1 = mu + sigma * z1;
  const x2 = mu + sigma * z2;
  return { u1, u2, z1, z2, x1, x2 };
}

// 3. Transformada Inversa Uniforme
export function uniform(a: number, b: number): { u: number; x: number } {
  const u = random();
  const x = a + (b - a) * u;
  return { u, x };
}

export function runSimulation(params: SimulationParams, newSeed?: number): SimulationResult {
  setSeed(newSeed ?? Date.now());

  const petitions: PetitionResult[] = [];
  let prevServiceEnd = 0; // momento en que termina la petición anterior
  let cumulativeArrival = 0; // tiempo absoluto acumulado de llegada

  for (let i = 1; i <= 20; i++) {
    const arrival = exponentialMean(params.muArrival);
    const process = normalBoxMuller(params.muProcess, params.sigmaProcess);
    const packet = uniform(params.packetMin, params.packetMax);

    const arrivalTime = Number(arrival.x.toFixed(4));
    const processTime = Math.max(0, Number(process.x1.toFixed(4)));
    const packetSize = Number(packet.x.toFixed(2));
    const totalTime = Number((arrivalTime + processTime).toFixed(4));

    // Tiempo absoluto de llegada desde t=0
    cumulativeArrival += arrivalTime;
    const absoluteArrival = Number(cumulativeArrival.toFixed(4));

    // Inicio de servicio: si llega antes de que termine la anterior, espera
    const serviceStart = Number(Math.max(absoluteArrival, prevServiceEnd).toFixed(4));
    const serviceEnd = Number((serviceStart + processTime).toFixed(4));
    const waitTime = Number((serviceStart - absoluteArrival).toFixed(4));
    const systemTime = Number((serviceEnd - absoluteArrival).toFixed(4));

    prevServiceEnd = serviceEnd;

    petitions.push({
      petition: i,
      arrivalTime,
      absoluteArrival,
      processTime,
      packetSize,
      totalTime,
      serviceStart,
      serviceEnd,
      waitTime,
      systemTime,
      randomVars: {
        uArrival: Number(arrival.u.toFixed(6)),
        xArrival: arrivalTime,
        u1Process: Number(process.u1.toFixed(6)),
        u2Process: Number(process.u2.toFixed(6)),
        z1Process: Number(process.z1.toFixed(4)),
        z2Process: Number(process.z2.toFixed(4)),
        x1Process: processTime,
        x2Process: Number(process.x2.toFixed(4)),
        uPacket: Number(packet.u.toFixed(6)),
        xPacket: packetSize,
      },
    });
  }

  // Pregunta 1: llegada < 8 ms Y procesamiento > 40 ms
  const countFastArrivalSlowProcess = petitions.filter(
    (p) => p.arrivalTime < 8 && p.processTime > 40
  ).length;

  // Pregunta 2: suma de tamaños de las 3 peticiones con mayor tiempo de procesamiento
  const sortedByProcess = [...petitions].sort((a, b) => b.processTime - a.processTime);
  const top3 = sortedByProcess.slice(0, 3);
  const sumTop3ProcessPacketSize = Number(top3.reduce((sum, p) => sum + p.packetSize, 0).toFixed(2));
  const top3Indices = top3.map((p) => p.petition);

  // Pregunta 3: promedio de tiempo REAL en el sistema (incluye espera en cola)
  const avgSystemTime = Number((petitions.reduce((sum, p) => sum + p.systemTime, 0) / petitions.length).toFixed(4));
  const avgWaitTime = Number((petitions.reduce((sum, p) => sum + p.waitTime, 0) / petitions.length).toFixed(4));

  return {
    petitions,
    metrics: {
      countFastArrivalSlowProcess,
      sumTop3ProcessPacketSize,
      top3Indices,
      avgSystemTime,
      avgWaitTime,
    },
  };
}
