// Visor 3D con el motor Fragments de That Open Company.
// Los modelos se cargan una vez; los filtros solo cambian qué se ve y con qué color.
import { useEffect, useRef, useState } from "react";
import * as THREE from "three";
import { OrbitControls } from "three/examples/jsm/controls/OrbitControls.js";
import { FragmentsModels, LodMode } from "@thatopen/fragments";
import workerUrl from "@thatopen/fragments/worker?url";
import { url } from "./api.js";

const PENDING = new THREE.Color("#aab4c0");
const EXECUTED = new THREE.Color("#00a0e3");

function createEngine(container) {
  const renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true });
  renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
  container.appendChild(renderer.domElement);
  const scene = new THREE.Scene();
  const camera = new THREE.PerspectiveCamera(50, 1, 0.1, 5000);
  camera.position.set(40, 30, 40);
  scene.add(new THREE.AmbientLight(0xffffff, 1.4));
  const sun = new THREE.DirectionalLight(0xffffff, 1.6);
  sun.position.set(30, 80, 50);
  scene.add(sun);
  const controls = new OrbitControls(camera, renderer.domElement);
  const fragments = new FragmentsModels(workerUrl);
  controls.addEventListener("change", () => fragments.update());
  controls.addEventListener("end", () => fragments.update(true));

  const resize = () => {
    const { clientWidth: w, clientHeight: h } = container;
    renderer.setSize(w, h);
    camera.aspect = w / h;
    camera.updateProjectionMatrix();
  };
  const observer = new ResizeObserver(resize);
  observer.observe(container);
  resize();
  renderer.setAnimationLoop(() => {
    controls.update();
    renderer.render(scene, camera);
  });

  const engine = { renderer, scene, camera, controls, fragments, models: new Map(), shown: new Map(), queue: Promise.resolve(), closed: false };
  engine.dispose = () => {
    engine.closed = true;
    observer.disconnect();
    renderer.setAnimationLoop(null);
    controls.dispose();
    engine.queue.finally(async () => {
      await fragments.dispose();
      renderer.dispose();
      renderer.domElement.remove();
    });
  };
  return engine;
}

// Encuadra los elementos que se están mostrando.
async function fit(engine) {
  const box = new THREE.Box3();
  for (const [name, ids] of engine.shown) box.union(await engine.models.get(name).getMergedBox(ids));
  if (box.isEmpty()) return;
  const center = box.getCenter(new THREE.Vector3());
  const size = box.getSize(new THREE.Vector3()).length();
  engine.camera.position.copy(center).add(new THREE.Vector3(0.45, 0.45, 0.45).multiplyScalar(size));
  engine.controls.target.copy(center);
  engine.controls.update();
}

async function show(engine, frente, state, onProgress) {
  const wanted = new Map(state.models.map((m) => [m.name, m]));
  for (const [name, model] of engine.models) model.object.visible = wanted.has(name);
  let done = 0;
  engine.shown.clear();
  for (const [name, item] of wanted) {
    if (engine.closed) return;
    let model = engine.models.get(name);
    if (!model) {
      onProgress(`Cargando modelo ${++done} de ${wanted.size}: ${name}`);
      const response = await fetch(url("/api/ifc/fragment", { frente, name }));
      if (!response.ok) throw new Error((await response.json().catch(() => ({}))).detail || `Error ${response.status}`);
      model = await engine.fragments.load(await response.arrayBuffer(), { modelId: name, camera: engine.camera });
      await model.setLodMode(LodMode.ALL_GEOMETRY);
      engine.scene.add(model.object);
      engine.models.set(name, model);
    } else {
      done++;
    }
    await model.setVisible(undefined, false);
    const ids = [...item.pending, ...item.executed];
    engine.shown.set(name, ids);
    await model.setVisible(ids, true);
    await model.resetColor(undefined);
    if (item.pending.length) await model.setColor(item.pending, PENDING);
    if (item.executed.length) await model.setColor(item.executed, EXECUTED);
    await engine.fragments.update(true);
    if (done === 1) await fit(engine);
  }
  await fit(engine);
  await engine.fragments.update(true);
}

export default function IfcViewer({ frente, state }) {
  const container = useRef(null);
  const engine = useRef(null);
  const latest = useRef(state);
  latest.current = state;
  const [status, setStatus] = useState("");
  const [picked, setPicked] = useState("");
  const [warning, setWarning] = useState("");

  useEffect(() => {
    engine.current = createEngine(container.current);
    return () => engine.current.dispose();
  }, []);

  useEffect(() => {
    const current = engine.current;
    setPicked("");
    setWarning(state.missing_geometry_warning || "");
    current.queue = current.queue
      .then(() => show(current, frente, state, setStatus))
      .then(() => setStatus(state.models.length ? "" : "No hay elementos visibles para estos filtros."))
      .catch((error) => setStatus(`No fue posible visualizar los modelos IFC: ${error.message}`));
  }, [frente, state]);

  const start = useRef(null);
  const pick = async (event) => {
    const moved = start.current && Math.hypot(event.clientX - start.current.x, event.clientY - start.current.y) > 4;
    if (moved) return;
    const current = engine.current;
    const mouse = new THREE.Vector2(event.clientX, event.clientY);
    let best = null;
    for (const [name, model] of current.models) {
      if (!model.object.visible) continue;
      const hit = await model.raycast({ camera: current.camera, mouse, dom: current.renderer.domElement });
      if (hit && (!best || hit.distance < best.distance)) best = { ...hit, name };
    }
    const item = best && latest.current.models.find((m) => m.name === best.name);
    const index = item?.info[best.localId];
    setPicked(index === undefined ? "" : `${best.name}\n${latest.current.texts[index]}`);
  };

  return (
    <div>
      <div className="mb-2 flex flex-wrap items-center gap-4 text-xs">
        <span className="flex items-center gap-1.5"><i className="h-3 w-3 rounded-sm" style={{ background: "#00a0e3" }} />Ejecutado</span>
        <span className="flex items-center gap-1.5"><i className="h-3 w-3 rounded-sm" style={{ background: "#aab4c0" }} />Pendiente / sin ejecutar</span>
        <span className="text-muted">Arrastra para rotar, rueda para acercar, clic en un elemento para ver su detalle.</span>
        <button className="btn ml-auto" onClick={() => fit(engine.current).then(() => engine.current.fragments.update(true))}>Centrar</button>
      </div>
      <div className="relative overflow-hidden rounded-lg border border-line bg-gradient-to-b from-slate-50 to-slate-200">
        <div ref={container} className="h-[36rem] w-full touch-none [&>canvas]:block"
          onPointerDown={(e) => { start.current = { x: e.clientX, y: e.clientY }; }} onPointerUp={pick} />
        {status && <div className="absolute left-3 top-3 rounded-lg bg-white/90 px-3 py-2 text-sm shadow" role="status">{status}</div>}
        {warning && <div className="absolute left-3 top-16 rounded-lg bg-yellow-50/95 border border-yellow-200 px-3 py-2 text-xs text-yellow-800 shadow" role="alert">{warning}</div>}
        {picked && <div className="absolute bottom-3 left-3 max-w-[90%] whitespace-pre-line rounded-lg bg-ink/90 px-3 py-2 text-xs text-white">{picked}</div>}
      </div>
    </div>
  );
}
