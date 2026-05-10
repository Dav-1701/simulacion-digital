"use client";

import { useState, useMemo } from "react";
import * as XLSX from "xlsx";
import {
  SimulationParams,
  SimulationResult,
  runSimulation,
} from "@/lib/simulation";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Slider } from "@/components/ui/slider";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
  LineChart,
  Line,
  Area,
  AreaChart,
} from "recharts";

function defaultParams(): SimulationParams {
  return {
    muArrival: 12,
    muProcess: 35,
    sigmaProcess: 6,
    packetMin: 200,
    packetMax: 900,
  };
}

function ParamInput({
  symbol,
  description,
  value,
  onChange,
  min,
  max,
  step = 1,
  unit,
}: {
  symbol: string;
  description: string;
  value: number;
  onChange: (v: number) => void;
  min: number;
  max: number;
  step?: number;
  unit?: string;
}) {
  return (
    <div className="space-y-2 rounded-lg bg-white p-3 shadow-sm">
      <div className="flex items-center justify-between">
        <div>
          <div className="flex items-baseline gap-1.5">
            <span className="text-base font-bold text-slate-900">{symbol}</span>
            <span className="text-xs text-slate-500">{description}</span>
          </div>
        </div>
        <div className="flex items-center gap-1">
          <Input
            type="number"
            value={value}
            onChange={(e) => onChange(Number(e.target.value))}
            className="h-7 w-20 text-right text-sm font-mono"
            step={step}
          />
          {unit && <span className="text-xs text-slate-400 w-8">{unit}</span>}
        </div>
      </div>
      <Slider
        value={[value]}
        min={min}
        max={max}
        step={step}
        onValueChange={(v) => onChange(v[0])}
      />
    </div>
  );
}

function AnswerCard({
  question,
  label,
  value,
  unit,
  color = "blue",
  detail,
}: {
  question: number;
  label: string;
  value: string | number;
  unit?: string;
  color?: "blue" | "rose" | "emerald" | "violet" | "amber";
  detail?: string;
}) {
  const colorMap = {
    blue: "bg-blue-50 text-blue-800 border-blue-200",
    rose: "bg-rose-50 text-rose-800 border-rose-200",
    emerald: "bg-emerald-50 text-emerald-800 border-emerald-200",
    violet: "bg-violet-50 text-violet-800 border-violet-200",
    amber: "bg-amber-50 text-amber-800 border-amber-200",
  };
  const badgeMap = {
    blue: "bg-blue-100 text-blue-700",
    rose: "bg-rose-100 text-rose-700",
    emerald: "bg-emerald-100 text-emerald-700",
    violet: "bg-violet-100 text-violet-700",
    amber: "bg-amber-100 text-amber-700",
  };
  return (
    <div className={`rounded-lg border p-3 ${colorMap[color]}`}>
      <p className={`text-xs font-semibold uppercase tracking-wider ${badgeMap[color]} inline-block rounded px-1.5 py-0.5`}>
        Pregunta {question}
      </p>
      <p className="mt-1 text-sm font-medium text-slate-700">{label}</p>
      {detail && <p className="mt-0.5 text-xs text-slate-500">{detail}</p>}
      <p className="mt-1 text-2xl font-bold tabular-nums">
        {value} {unit && <span className="text-sm font-normal opacity-70">{unit}</span>}
      </p>
    </div>
  );
}

export default function Home() {
  const [params, setParams] = useState<SimulationParams>(defaultParams());
  const [result, setResult] = useState<SimulationResult | null>(null);
  const [isAnimating, setIsAnimating] = useState(false);
  const [showOnboard, setShowOnboard] = useState(true);

  const dismissOnboard = () => {
    setShowOnboard(false);
  };

  const handleRun = () => {
    setIsAnimating(true);
    setTimeout(() => {
      const res = runSimulation(params);
      setResult(res);
      setIsAnimating(false);
    }, 400);
  };

  const exportToExcel = () => {
    if (!result) return;

    const timestamp = new Date().toLocaleString("es-ES");
    const filename = `simulacion_nube_${new Date().toISOString().slice(0, 10)}.xlsx`;
    const wb = XLSX.utils.book_new();
    wb.Props = {
      Title: "Simulación Digital - Servicios en la Nube",
      Subject: "20 Peticiones",
      Author: "Simulación Digital",
      CreatedDate: new Date(),
    };

    // === HOJA 1: PARÁMETROS ===
    const paramData: (string | number)[][] = [
      ["SIMULACIÓN DIGITAL - SERVICIOS EN LA NUBE"],
      ["20 Peticiones - Arquitectura de Alta Disponibilidad"],
      ["Fecha de exportación:", timestamp],
      [],
      ["PARÁMETROS"],
      ["Parámetro", "Valor", "Unidad"],
      ["Media llegada (μ)", params.muArrival, "ms"],
      ["Media procesamiento (μ)", params.muProcess, "ms"],
      ["Desv. procesamiento (σ)", params.sigmaProcess, "ms"],
      ["Min paquete", params.packetMin, "KB"],
      ["Max paquete", params.packetMax, "KB"],
    ];
    const wsParam = XLSX.utils.aoa_to_sheet(paramData);
    XLSX.utils.book_append_sheet(wb, wsParam, "Parámetros");

    // === HOJA 2: RESPUESTAS ===
    const respData: (string | number)[][] = [
      ["RESPUESTAS DEL EJERCICIO"],
      [],
      ["Pregunta", "Respuesta", "Detalle"],
      [
        "1. Peticiones con llegada < 8 ms y proceso > 40 ms",
        result.metrics.countFastArrivalSlowProcess,
        "peticiones",
      ],
      [
        "2. Suma tamaños top 3 procesamiento",
        result.metrics.sumTop3ProcessPacketSize,
        "KB (peticiones " + result.metrics.top3Indices.join(", ") + ")",
      ],
      [
        "3. Promedio tiempo REAL en el sistema",
        result.metrics.avgSystemTime,
        "ms (espera en cola: " + result.metrics.avgWaitTime + " ms + procesamiento)",
      ],
    ];
    const wsResp = XLSX.utils.aoa_to_sheet(respData);
    XLSX.utils.book_append_sheet(wb, wsResp, "Respuestas");

    // === HOJA 3: ALEATORIOS ===
    const aleatHeaders = [
      "P.", "Ri_llegada", "T_llegada", "R1_proceso", "R2_proceso",
      "Z1_proceso", "Z2_proceso", "T_proc1", "T_proc2", "Ri_paquete", "T_paquete",
    ];
    const aleatData: (string | number)[][] = [aleatHeaders];
    result.petitions.forEach((p) => {
      aleatData.push([
        p.petition,
        p.randomVars.uArrival,
        p.randomVars.xArrival,
        p.randomVars.u1Process,
        p.randomVars.u2Process,
        p.randomVars.z1Process,
        p.randomVars.z2Process,
        p.randomVars.x1Process,
        p.randomVars.x2Process,
        p.randomVars.uPacket,
        p.randomVars.xPacket,
      ]);
    });
    const wsAleat = XLSX.utils.aoa_to_sheet(aleatData);
    XLSX.utils.book_append_sheet(wb, wsAleat, "Aleatorios");

    // === HOJA 4: RESULTADOS DEL SISTEMA ===
    const resHeaders = [
      "P.", "Hora_llegada", "Hora_inicio", "Proceso_ms", "Paquete_KB",
      "Hora_salida", "Tiempo_espera", "Tiempo_sistema",
    ];
    const resData: (string | number)[][] = [resHeaders];
    result.petitions.forEach((p) => {
      resData.push([
        p.petition,
        p.absoluteArrival,
        p.serviceStart,
        p.processTime,
        p.packetSize,
        p.serviceEnd,
        p.waitTime,
        p.systemTime,
      ]);
    });
    const wsRes = XLSX.utils.aoa_to_sheet(resData);
    XLSX.utils.book_append_sheet(wb, wsRes, "Resultados");

    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbout], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const updateParam = (key: keyof SimulationParams, value: number) => {
    setParams((prev) => ({ ...prev, [key]: value }));
  };

  const chartData = useMemo(() => {
    if (!result) return [];
    return result.petitions.map((p) => ({
      petition: p.petition,
      arrival: p.arrivalTime,
      process: p.processTime,
      packet: p.packetSize,
      total: p.totalTime,
      systemTime: p.systemTime,
      waitTime: p.waitTime,
    }));
  }, [result]);

  const processHistogram = useMemo(() => {
    if (!result) return [];
    const buckets = new Map<number, number>();
    result.petitions.forEach((p) => {
      const bucket = Math.floor(p.processTime / 5) * 5;
      buckets.set(bucket, (buckets.get(bucket) || 0) + 1);
    });
    return Array.from(buckets.entries())
      .map(([range, count]) => ({ range: `${range}-${range + 4}`, count }))
      .sort((a, b) => parseInt(a.range) - parseInt(b.range));
  }, [result]);

  return (
    <div className="min-h-screen bg-slate-50">
      {/* Onboarding Modal */}
      {showOnboard && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-sm px-4">
          <div className="w-full max-w-lg rounded-2xl bg-white p-8 shadow-2xl">
            <div className="text-center">
              <h2 className="text-3xl font-extrabold tracking-tight text-slate-900">
                Simulación Digital
              </h2>
              <p className="mt-1 text-sm font-medium text-slate-500 uppercase tracking-wider">
                Servicios en la Nube
              </p>
            </div>

            <div className="mt-6 space-y-4">
              <div className="rounded-xl bg-gradient-to-r from-blue-50 to-emerald-50 p-5 text-center">
                <p className="text-xs font-bold uppercase tracking-wider text-slate-500 mb-3">
                  Autores
                </p>
                <div className="flex flex-col gap-2">
                  <p className="text-xl font-bold text-slate-800">David Sanabria</p>
                  <p className="text-xl font-bold text-slate-800">Julio Rodriguez</p>
                  <p className="text-xl font-bold text-slate-800">Jose Rapalino</p>
                </div>
              </div>

              <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-4">
                <p className="text-sm leading-relaxed text-slate-700">
                  Este ejercicio simula <strong className="text-slate-900">20 peticiones</strong> que llegan a un servidor en la nube. Se generan números aleatorios con distribuciones <strong className="text-slate-900">Exponencial</strong> (tiempo entre llegadas), <strong className="text-slate-900">Normal</strong> (tiempo de procesamiento vía Box-Muller) y <strong className="text-slate-900">Uniforme</strong> (tamaño del paquete). El sistema simula una cola real: si el servidor está ocupado, la petición espera hasta ser atendida.
                </p>
              </div>
            </div>

            <div className="mt-6">
              <Button
                onClick={dismissOnboard}
                className="w-full bg-slate-900 text-white hover:bg-slate-800 text-base py-3 h-auto"
              >
                Comenzar
              </Button>
            </div>
          </div>
        </div>
      )}

      {/* Header */}
      <header className="border-b border-slate-200 bg-white">
        <div className="mx-auto max-w-7xl px-6 py-8">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-lg bg-slate-900 text-white">
              <svg
                xmlns="http://www.w3.org/2000/svg"
                width="20"
                height="20"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="2"
                strokeLinecap="round"
                strokeLinejoin="round"
              >
                <path d="M3 3v18h18" />
                <path d="m19 9-5 5-4-4-3 3" />
              </svg>
            </div>
            <div>
              <h1 className="text-2xl font-bold tracking-tight text-slate-900">
                Simulación Digital
              </h1>
              <p className="text-sm text-slate-500">
                Servicios en la Nube - 20 Peticiones
              </p>
            </div>
          </div>
        </div>
      </header>

      {/* Enunciado */}
      <div className="border-b border-slate-200 bg-slate-100">
        <div className="mx-auto max-w-7xl px-6 py-5">
          <div className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
            <div className="flex items-start gap-3">
              <div className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-blue-100 text-blue-700">
                <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z" /><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z" /></svg>
              </div>
              <div className="flex-1">
                <h2 className="text-sm font-bold uppercase tracking-wider text-slate-800">Enunciado del Ejercicio</h2>
                <p className="mt-1 text-sm leading-relaxed text-slate-600">
                  Una empresa de servicios en la nube evalúa el rendimiento de una nueva arquitectura de alta disponibilidad. Se simulan las primeras <strong className="text-slate-800">20 peticiones</strong> que ingresan al sistema.
                </p>
                <div className="mt-3 grid grid-cols-1 gap-3 md:grid-cols-3">
                  <div className="rounded-lg border border-blue-200 bg-blue-50/60 p-3">
                    <p className="text-xs font-bold uppercase tracking-wider text-blue-800">1. Tiempo entre llegadas</p>
                    <p className="mt-0.5 text-xs text-blue-700">Transformada Inversa Exponencial</p>
                    <div className="mt-2 space-y-1 text-xs text-slate-700">
                      <p>Media: <span className="rounded bg-white px-1.5 py-0.5 font-mono font-bold text-blue-800">μ = {params.muArrival}</span> ms</p>
                      <p className="text-slate-500">Variable: tiempo entre llegadas de peticiones al balanceador</p>
                    </div>
                  </div>
                  <div className="rounded-lg border border-emerald-200 bg-emerald-50/60 p-3">
                    <p className="text-xs font-bold uppercase tracking-wider text-emerald-800">2. Tiempo de procesamiento</p>
                    <p className="mt-0.5 text-xs text-emerald-700">Normal — Box-Muller</p>
                    <div className="mt-2 space-y-1 text-xs text-slate-700">
                      <p>Media: <span className="rounded bg-white px-1.5 py-0.5 font-mono font-bold text-emerald-800">μ = {params.muProcess}</span> ms</p>
                      <p>Desv.: <span className="rounded bg-white px-1.5 py-0.5 font-mono font-bold text-emerald-800">σ = {params.sigmaProcess}</span> ms</p>
                      <p className="text-slate-500">Variable: tiempo de procesamiento y validación de la petición</p>
                    </div>
                  </div>
                  <div className="rounded-lg border border-violet-200 bg-violet-50/60 p-3">
                    <p className="text-xs font-bold uppercase tracking-wider text-violet-800">3. Tamaño del paquete</p>
                    <p className="mt-0.5 text-xs text-violet-700">Transformada Inversa Uniforme</p>
                    <div className="mt-2 space-y-1 text-xs text-slate-700">
                      <p>Mín: <span className="rounded bg-white px-1.5 py-0.5 font-mono font-bold text-violet-800">a = {params.packetMin}</span> KB</p>
                      <p>Máx: <span className="rounded bg-white px-1.5 py-0.5 font-mono font-bold text-violet-800">b = {params.packetMax}</span> KB</p>
                      <p className="text-slate-500">Variable: tamaño del paquete de datos transferido</p>
                    </div>
                  </div>
                </div>

                <div className="mt-4 rounded-lg border border-slate-200 bg-slate-50/80 p-3">
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-700">Preguntas a responder</p>
                  <div className="mt-2 space-y-2">
                    <div className="flex items-start gap-2 rounded bg-white px-2 py-1.5 text-xs text-slate-700 shadow-sm">
                      <span className="mt-0.5 flex h-4 w-4 shrink-0 items-center justify-center rounded-full bg-blue-100 text-[10px] font-bold text-blue-700">1</span>
                      <span>¿Cuántas peticiones registraron un tiempo entre llegadas menor a 8 ms y, al mismo tiempo, requirieron un tiempo de procesamiento superior a 40 ms?</span>
                    </div>
                    <div className="flex items-start gap-2 rounded bg-white px-2 py-1.5 text-xs text-slate-700 shadow-sm">
                      <span className="mt-0.5 flex h-4 w-4 shrink-0 items-center justify-center rounded-full bg-rose-100 text-[10px] font-bold text-rose-700">2</span>
                      <span>¿Cuál es la suma total del tamaño (en KB) de las 3 peticiones que más tiempo tardaron en ser procesadas por el servidor?</span>
                    </div>
                    <div className="flex items-start gap-2 rounded bg-white px-2 py-1.5 text-xs text-slate-700 shadow-sm">
                      <span className="mt-0.5 flex h-4 w-4 shrink-0 items-center justify-center rounded-full bg-emerald-100 text-[10px] font-bold text-emerald-700">3</span>
                      <span>¿Cuál es el promedio de tiempo total que una petición "ocupa" en el sistema? Considera: llegada al servidor, tiempo de espera en cola si el servidor está ocupado, y tiempo de procesamiento.</span>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <main className="mx-auto max-w-7xl px-6 py-8">
        <div className="grid grid-cols-1 gap-8 lg:grid-cols-12">
          {/* Panel de Parámetros */}
          <div className="lg:col-span-3">
            <Card className="sticky top-6 border-slate-200 shadow-sm">
              <CardHeader className="border-b border-slate-100 bg-slate-50/50">
                <CardTitle className="flex items-center gap-2 text-base">
                  <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className="text-slate-500"><path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z" /><circle cx="12" cy="12" r="3" /></svg>
                  Parámetros
                </CardTitle>
              </CardHeader>
              <CardContent className="space-y-6 p-5">
                <Button onClick={handleRun} className="w-full bg-slate-900 text-white hover:bg-slate-800" disabled={isAnimating}>
                  {isAnimating ? (
                    <span className="flex items-center gap-2">
                      <svg className="h-4 w-4 animate-spin" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"/><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"/></svg>
                      Simulando...
                    </span>
                  ) : (
                    <span className="flex items-center gap-2">
                      <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M5 12h14"/><path d="m12 5 7 7-7 7"/></svg>
                      Generar Simulación
                    </span>
                  )}
                </Button>

                <div className="space-y-4">
                  <h3 className="flex items-center gap-2 text-xs font-bold uppercase tracking-widest text-slate-400"><span className="h-1.5 w-1.5 rounded-full bg-blue-500"/>Distribuciones</h3>
                  <ParamInput symbol="μ" description="Media llegada (Exponencial)" value={params.muArrival} onChange={(v) => updateParam("muArrival", v)} min={1} max={50} step={1} unit="ms"/>
                  <ParamInput symbol="μ" description="Media procesamiento (Normal)" value={params.muProcess} onChange={(v) => updateParam("muProcess", v)} min={5} max={100} step={1} unit="ms"/>
                  <ParamInput symbol="σ" description="Desv. procesamiento (Normal)" value={params.sigmaProcess} onChange={(v) => updateParam("sigmaProcess", v)} min={1} max={30} step={1} unit="ms"/>
                  <ParamInput symbol="a" description="Mín. paquete (Uniforme)" value={params.packetMin} onChange={(v) => updateParam("packetMin", v)} min={50} max={500} step={10} unit="KB"/>
                  <ParamInput symbol="b" description="Máx. paquete (Uniforme)" value={params.packetMax} onChange={(v) => updateParam("packetMax", v)} min={200} max={1500} step={10} unit="KB"/>
                </div>
              </CardContent>
            </Card>
          </div>

          {/* Resultados */}
          <div className="space-y-6 lg:col-span-6">
            {result ? (
              <div className={`space-y-6 transition-opacity duration-500 ${isAnimating ? "opacity-50" : "opacity-100"}`}>
                {/* Métricas */}
                <div>
                  <h2 className="mb-3 text-sm font-bold uppercase tracking-widest text-slate-400">Métricas de Rendimiento</h2>
                  <div className="grid grid-cols-2 gap-3">
                    <div className="rounded-lg border border-blue-200 bg-blue-50 p-4">
                      <p className="text-xs font-semibold uppercase tracking-wider text-blue-700 opacity-70">Prom. Llegada</p>
                      <p className="mt-1 text-2xl font-bold tabular-nums text-blue-800">{Number((result.petitions.reduce((s,p)=>s+p.arrivalTime,0)/20).toFixed(2))} <span className="text-sm font-normal">ms</span></p>
                    </div>
                    <div className="rounded-lg border border-emerald-200 bg-emerald-50 p-4">
                      <p className="text-xs font-semibold uppercase tracking-wider text-emerald-700 opacity-70">Prom. Proceso</p>
                      <p className="mt-1 text-2xl font-bold tabular-nums text-emerald-800">{Number((result.petitions.reduce((s,p)=>s+p.processTime,0)/20).toFixed(2))} <span className="text-sm font-normal">ms</span></p>
                    </div>
                    <div className="rounded-lg border border-violet-200 bg-violet-50 p-4">
                      <p className="text-xs font-semibold uppercase tracking-wider text-violet-700 opacity-70">Prom. Paquete</p>
                      <p className="mt-1 text-2xl font-bold tabular-nums text-violet-800">{Number((result.petitions.reduce((s,p)=>s+p.packetSize,0)/20).toFixed(2))} <span className="text-sm font-normal">KB</span></p>
                    </div>
                    <div className="rounded-lg border border-amber-200 bg-amber-50 p-4">
                      <p className="text-xs font-semibold uppercase tracking-wider text-amber-700 opacity-70">Prom. Tiempo Real</p>
                      <p className="mt-1 text-2xl font-bold tabular-nums text-amber-800">{result.metrics.avgSystemTime} <span className="text-sm font-normal">ms</span></p>
                      <p className="mt-0.5 text-[10px] text-amber-600">Espera: {result.metrics.avgWaitTime} ms</p>
                    </div>
                  </div>
                </div>

                {/* Gráficos */}
                <div className="flex items-center justify-between">
                  <h2 className="text-sm font-bold uppercase tracking-widest text-slate-400">Visualización</h2>
                  <Button variant="outline" size="sm" onClick={exportToExcel} className="gap-1.5 text-xs border-slate-300 hover:bg-slate-100">
                    <svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5z"/><polyline points="14 2 14 8 20 8"/><path d="M8 13h2v6H8z"/><path d="M12 13h2v6h-2z"/><path d="M16 13h2v6h-2z"/></svg>
                    Exportar Excel
                  </Button>
                </div>
                <div>
                  <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                    <Card className="border-slate-200 shadow-sm">
                      <CardHeader className="pb-2"><CardTitle className="text-sm font-semibold text-slate-700">Tiempos por Petición</CardTitle></CardHeader>
                      <CardContent>
                        <ResponsiveContainer width="100%" height={280}>
                          <AreaChart data={chartData}>
                            <defs><linearGradient id="arrivalGrad" x1="0" y1="0" x2="0" y2="1"><stop offset="5%" stopColor="#3b82f6" stopOpacity={0.3}/><stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/></linearGradient></defs>
                            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/>
                            <XAxis dataKey="petition" tick={{fontSize:12}} stroke="#94a3b8"/>
                            <YAxis tick={{fontSize:12}} stroke="#94a3b8"/>
                            <Tooltip contentStyle={{borderRadius:8,border:"1px solid #e2e8f0",fontSize:13}}/>
                            <Legend wrapperStyle={{fontSize:12}}/>
                            <Area type="monotone" dataKey="arrival" stroke="#3b82f6" fill="url(#arrivalGrad)" strokeWidth={2} name="Llegada (ms)"/>
                            <Line type="monotone" dataKey="process" stroke="#10b981" strokeWidth={2} dot={false} name="Proceso (ms)"/>
                          </AreaChart>
                        </ResponsiveContainer>
                      </CardContent>
                    </Card>
                    <Card className="border-slate-200 shadow-sm">
                      <CardHeader className="pb-2"><CardTitle className="text-sm font-semibold text-slate-700">Histograma de Procesamiento</CardTitle></CardHeader>
                      <CardContent>
                        <ResponsiveContainer width="100%" height={280}>
                          <BarChart data={processHistogram}>
                            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false}/>
                            <XAxis dataKey="range" tick={{fontSize:11}} stroke="#94a3b8"/>
                            <YAxis tick={{fontSize:12}} stroke="#94a3b8"/>
                            <Tooltip contentStyle={{borderRadius:8,border:"1px solid #e2e8f0",fontSize:13}}/>
                            <Bar dataKey="count" fill="#6366f1" radius={[4,4,0,0]} name="Frecuencia"/>
                          </BarChart>
                        </ResponsiveContainer>
                      </CardContent>
                    </Card>
                  </div>
                </div>

                {/* Variables Aleatorias */}
                <div>
                  <h2 className="mb-3 text-sm font-bold uppercase tracking-widest text-slate-400">Números Aleatorios Generados</h2>
                  <Card className="border-slate-200 shadow-sm">
                    <CardContent className="p-0">
                      <div className="max-h-[24rem] overflow-auto">
                        <Table>
                          <TableHeader className="sticky top-0 bg-slate-50">
                            <TableRow className="border-slate-200 hover:bg-slate-50">
                              <TableHead className="w-10 text-xs font-bold uppercase text-slate-500">P.</TableHead>
                              <TableHead className="text-center text-xs font-bold uppercase text-blue-600" colSpan={2}>Llegada (Exp.)</TableHead>
                              <TableHead className="text-center text-xs font-bold uppercase text-emerald-600" colSpan={6}>Proceso (Box-Muller)</TableHead>
                              <TableHead className="text-center text-xs font-bold uppercase text-violet-600" colSpan={2}>Paquete (Unif.)</TableHead>
                            </TableRow>
                            <TableRow className="border-slate-200 hover:bg-slate-50">
                              <TableHead className="text-xs font-bold uppercase text-slate-500"></TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">R</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">T-llegada</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">R₁</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">R₂</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">Z₁</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">Z₂</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">T-proc₁</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">T-proc₂</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">R</TableHead>
                              <TableHead className="text-xs font-bold text-slate-500">T-paquete</TableHead>
                            </TableRow>
                          </TableHeader>
                          <TableBody>
                            {result.petitions.map((p, i) => (
                              <TableRow key={p.petition} className={`border-slate-100 ${i % 2 === 0 ? "bg-white" : "bg-slate-50/50"} transition-colors hover:bg-slate-100`}>
                                <TableCell className="py-1.5 text-sm font-semibold text-slate-700">{p.petition}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-blue-700 font-mono">{p.randomVars.uArrival}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-blue-700 font-mono">{p.randomVars.xArrival}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.u1Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.u2Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.z1Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.z2Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.x1Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-emerald-700 font-mono">{p.randomVars.x2Process}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-violet-700 font-mono">{p.randomVars.uPacket}</TableCell>
                                <TableCell className="py-1.5 text-xs tabular-nums text-violet-700 font-mono">{p.randomVars.xPacket}</TableCell>
                              </TableRow>
                            ))}
                          </TableBody>
                        </Table>
                      </div>
                    </CardContent>
                  </Card>
                </div>

                {/* Tabla */}
                <Card className="border-slate-200 shadow-sm">
                  <CardHeader className="border-b border-slate-100 pb-3"><CardTitle className="text-sm font-semibold text-slate-700">Resultados Petición por Petición</CardTitle></CardHeader>
                  <CardContent className="p-0">
                    <div className="max-h-[28rem] overflow-auto">
                      <Table>
                        <TableHeader className="sticky top-0 bg-slate-50">
                          <TableRow className="border-slate-200 hover:bg-slate-50">
                            <TableHead className="w-12 text-xs font-bold uppercase text-slate-500">P.</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Llegada (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Llegada Abs. (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Proceso (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Paquete (KB)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Inicio (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Fin (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Espera (ms)</TableHead>
                            <TableHead className="text-xs font-bold uppercase text-slate-500">Tiempo Real (ms)</TableHead>
                          </TableRow>
                        </TableHeader>
                        <TableBody>
                          {result.petitions.map((p, i) => (
                            <TableRow key={p.petition} className={`border-slate-100 ${i % 2 === 0 ? "bg-white" : "bg-slate-50/50"} ${p.arrivalTime < 8 && p.processTime > 40 ? "bg-blue-50/60" : ""} ${result.metrics.top3Indices.includes(p.petition) ? "bg-amber-50/60" : ""} transition-colors hover:bg-slate-100`}>
                              <TableCell className="py-2 text-sm font-semibold text-slate-700">{p.petition}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-600">{p.arrivalTime}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-500">{p.absoluteArrival}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-600">{p.processTime}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-600">{p.packetSize}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-500">{p.serviceStart}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums text-slate-500">{p.serviceEnd}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums font-medium text-rose-600">{p.waitTime}</TableCell>
                              <TableCell className="py-2 text-sm tabular-nums font-bold text-amber-700">{p.systemTime}</TableCell>
                            </TableRow>
                          ))}
                        </TableBody>
                      </Table>
                    </div>
                    <div className="flex gap-4 px-4 py-2 text-xs text-slate-500 border-t border-slate-100">
                      <span className="flex items-center gap-1"><span className="h-2 w-2 rounded-full bg-blue-300"/> Llegada &lt; 8 ms y Proceso &gt; 40 ms</span>
                      <span className="flex items-center gap-1"><span className="h-2 w-2 rounded-full bg-amber-300"/> Top 3 mayor procesamiento</span>
                    </div>
                  </CardContent>
                </Card>
              </div>
            ) : (
              <div className="flex h-[32rem] flex-col items-center justify-center rounded-2xl border-2 border-dashed border-slate-200 bg-slate-100/50">
                <div className="mb-4 flex h-16 w-16 items-center justify-center rounded-2xl bg-slate-200">
                  <svg xmlns="http://www.w3.org/2000/svg" width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" className="text-slate-400"><path d="M3 3v18h18"/><path d="m19 9-5 5-4-4-3 3"/></svg>
                </div>
                <p className="text-lg font-semibold text-slate-600">Sin simulación generada</p>
                <p className="mt-1 text-sm text-slate-500">Ajusta los parámetros y presiona <span className="font-semibold text-slate-700">Generar Simulación</span></p>
              </div>
            )}
          </div>

          {/* Panel de Respuestas */}
          <div className="lg:col-span-3">
            <div className="sticky top-6 space-y-4">
              <Card className="border-slate-200 shadow-sm">
                <CardHeader className="border-b border-slate-100 bg-slate-50/50">
                  <CardTitle className="flex items-center gap-2 text-base">
                    <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className="text-slate-500"><path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/><polyline points="14 2 14 8 20 8"/></svg>
                    Respuestas del Ejercicio
                  </CardTitle>
                </CardHeader>
                <CardContent className="space-y-4 p-4">
                  {result ? (
                    <>
                      <AnswerCard question={1} label="Peticiones con llegada < 8 ms y proceso > 40 ms" value={result.metrics.countFastArrivalSlowProcess} unit="peticiones" color="blue" detail="Cumplen ambas condiciones simultáneamente"/>
                      <AnswerCard question={2} label={`Suma tamaños top 3 procesamiento (peticiones ${result.metrics.top3Indices.join(", ")})`} value={result.metrics.sumTop3ProcessPacketSize} unit="KB" color="amber" detail="Las 3 peticiones con mayor tiempo de procesamiento"/>
                      <AnswerCard question={3} label="Promedio tiempo REAL en el sistema" value={result.metrics.avgSystemTime} unit="ms" color="emerald" detail={`Espera en cola: ${result.metrics.avgWaitTime} ms + Procesamiento`}/>
                    </>
                  ) : (
                    <div className="flex flex-col items-center justify-center rounded-lg bg-slate-50 py-8 text-center">
                      <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className="mb-2 text-slate-400"><circle cx="12" cy="12" r="10"/><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"/><line x1="12" x2="12.01" y1="17" y2="17"/></svg>
                      <p className="text-sm text-slate-500">Genera la simulación para ver las respuestas</p>
                    </div>
                  )}
                </CardContent>
              </Card>

              <Card className="border-slate-200 shadow-sm">
                <CardHeader className="border-b border-slate-100 pb-2"><CardTitle className="text-xs font-semibold text-slate-600">Fórmulas aplicadas</CardTitle></CardHeader>
                <CardContent className="space-y-2 p-3">
                  <div className="rounded bg-blue-50 px-2 py-1.5 text-xs text-blue-800"><span className="font-bold">Exp. Inversa:</span> X = -μ·ln(R)</div>
                  <div className="rounded bg-emerald-50 px-2 py-1.5 text-xs text-emerald-800"><span className="font-bold">Box-Muller:</span> Z₁ = √(-2·lnR₁)·cos(2πR₂), Z₂ = √(-2·lnR₁)·sin(2πR₂); X = μ+Z·σ</div>
                  <div className="rounded bg-violet-50 px-2 py-1.5 text-xs text-violet-800"><span className="font-bold">Unif. Inversa:</span> x = a + (b-a)·u</div>
                </CardContent>
              </Card>
            </div>
          </div>
        </div>
      </main>

      {/* Footer */}
      <footer className="border-t border-slate-200 bg-white">
        <div className="mx-auto max-w-7xl px-6 py-6">
          <div className="flex flex-col items-center justify-between gap-3 md:flex-row">
            <p className="text-sm text-slate-500">
              Simulación Digital - Servicios en la Nube
            </p>
            <p className="text-sm font-medium text-slate-700">
              David Sanabria · Julio Rodriguez · Jose Rapalino
            </p>
          </div>
        </div>
      </footer>
    </div>
  );
}
