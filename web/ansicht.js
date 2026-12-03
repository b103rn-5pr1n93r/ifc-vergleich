// 3D-Ansicht für den IFC-Vergleich (three.js). Die Geometrie kommt fertig trianguliert vom
// Programm auf diesem Rechner (IfcOpenShell), je Element mit GlobalId. Nichts wird aus dem Internet geladen.
import * as THREE from 'three';
import { OrbitControls } from '/web/OrbitControls.js';

const FARBE = { A: 0xcf222e, B: 0x1a7f37, wahl: 0xf2b705 };
const KLASSENFARBE = { IfcPlate: 0x9fbfd6, IfcWindow: 0x9fbfd6, IfcMember: 0x8a9099, IfcDoor: 0xb39b7a };
const GRUNDFARBE = 0xb8bcc2;
const KANTEN_BIS = 15000;   // bis zu so vielen Elementen werden Kanten gezeichnet

export function erstelle(behaelter, beiKlick) {
  const renderer = new THREE.WebGLRenderer({ antialias: true });
  renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 2));
  behaelter.prepend(renderer.domElement);
  const szene = new THREE.Scene();
  szene.background = new THREE.Color(0xf2f3f5);
  const kamera = new THREE.PerspectiveCamera(45, 1, 0.05, 10000);
  kamera.up.set(0, 0, 1);   // IFC: Z zeigt nach oben
  szene.add(kamera);
  szene.add(new THREE.HemisphereLight(0xffffff, 0x9096a0, 2.0));
  const licht = new THREE.DirectionalLight(0xffffff, 1.6);
  licht.position.set(0.4, 0.6, 1);
  kamera.add(licht);
  const steuerung = new OrbitControls(kamera, renderer.domElement);
  steuerung.screenSpacePanning = true;

  let wartet = false;
  const zeichne = () => {
    if (wartet) return;
    wartet = true;
    requestAnimationFrame(() => { wartet = false; renderer.render(szene, kamera); });
  };
  steuerung.addEventListener('change', zeichne);
  new ResizeObserver(() => {
    const w = behaelter.clientWidth, h = behaelter.clientHeight;
    if (!w || !h) return;
    renderer.setSize(w, h);
    kamera.aspect = w / h;
    kamera.updateProjectionMatrix();
    zeichne();
  }).observe(behaelter);

  // Materialien werden geteilt: je Farbe eines deckend, eines halbtransparent.
  const materialien = new Map();
  function material(farbe, art) {
    const s = farbe + art;
    if (!materialien.has(s)) {
      const m = new THREE.MeshLambertMaterial({ color: farbe, side: THREE.DoubleSide });
      if (art === 'blass') Object.assign(m, { transparent: true, opacity: 0.13, depthWrite: false });
      if (art === 'mark') Object.assign(m, { polygonOffset: true, polygonOffsetFactor: -1, polygonOffsetUnits: -1 });
      materialien.set(s, m);
    }
    return materialien.get(s);
  }
  const kanteDeutlich = new THREE.LineBasicMaterial({ color: 0x3d434b, transparent: true, opacity: 0.55 });
  const kanteBlass = new THREE.LineBasicMaterial({ color: 0x3d434b, transparent: true, opacity: 0.07, depthWrite: false });

  let staende = {}, gruppen = {}, modus = 'AB', zeile = null, gepickt = null, ersteAnsicht = true;

  function leeren() {
    for (const s of Object.values(staende)) {
      szene.remove(s.gruppe);
      s.gruppe.traverse(o => { if (o.geometry) o.geometry.dispose(); });
    }
    staende = {};
  }

  function setze(daten) {
    leeren();
    gruppen = daten.gruppen || {};
    zeile = null; gepickt = null;
    const bezug = (daten.A || daten.B).kopf.versatz;
    for (const stand of ['A', 'B']) {
      const d = daten[stand];
      if (!d) continue;
      const { kopf, puffer } = d;
      const gruppe = new THREE.Group();
      gruppe.position.set(...kopf.versatz.map((v, i) => v - bezug[i]));
      const netze = new Map();
      const mitKanten = kopf.elemente.length <= KANTEN_BIS;
      const indexStart = kopf.punkte * 12;
      for (const el of kopf.elemente) {
        const g = new THREE.BufferGeometry();
        g.setAttribute('position', new THREE.BufferAttribute(new Float32Array(puffer, el.p[0] * 12, el.p[1] * 3), 3));
        g.setIndex(new THREE.BufferAttribute(new Uint32Array(puffer, indexStart + el.d[0] * 4, el.d[1]), 1));
        const flach = g.toNonIndexed();   // flache Schattierung: jede Fläche eigene Normale
        flach.computeVertexNormals();
        const netz = new THREE.Mesh(flach, material(KLASSENFARBE[el.k] || GRUNDFARBE, 'voll'));
        netz.userData = { stand, el };
        if (mitKanten) {
          const k = new THREE.LineSegments(new THREE.EdgesGeometry(g, 30), kanteDeutlich);
          k.raycast = () => {};
          netz.add(k);
          netz.userData.kante = k;
        }
        g.dispose();
        gruppe.add(netz);
        netze.set(el.g, netz);
      }
      szene.add(gruppe);
      gruppe.updateMatrixWorld(true);
      staende[stand] = { gruppe, netze };
    }
    aktualisiere();
    if (ersteAnsicht) { zoome(false); ersteAnsicht = false; }
  }

  // Welche GlobalIds eines Stands sind markiert? Ohne gewählte Zeile alle Änderungen:
  // weggefallene Elemente aus A (rot), zugefügte aus B (grün). Mit gewählter Zeile deren Elemente;
  // überlagert nur aus dem Stand, in dem die Zeile mehr Elemente hat.
  function markiert(stand) {
    const set = new Set();
    const nimm = (z, mitRichtung) => {
      if (mitRichtung && !(stand === 'A' ? z.diff < 0 : z.diff > 0)) return;
      for (const g of z[stand]) set.add(g);
    };
    if (zeile !== null && gruppen[zeile]) {
      nimm(gruppen[zeile], modus === 'AB');
    } else {
      for (const z of Object.values(gruppen)) nimm(z, true);
    }
    return set;
  }

  function aktualisiere() {
    const marken = {};
    let irgendwas = false;
    for (const stand of Object.keys(staende)) {
      const sichtbar = modus === 'AB' || modus === stand;
      marken[stand] = sichtbar ? markiert(stand) : new Set();
      if (marken[stand].size) irgendwas = true;
    }
    for (const [stand, s] of Object.entries(staende)) {
      s.gruppe.visible = modus === 'AB' || modus === stand;
      for (const [gid, netz] of s.netze) {
        const m = marken[stand].has(gid);
        const farbe = KLASSENFARBE[netz.userData.el.k] || GRUNDFARBE;
        netz.userData.markiert = m;
        // Überlagert: aus A nur die markierten Elemente, B bildet den Hintergrund
        netz.visible = !(modus === 'AB' && stand === 'A' && !m);
        if (netz === gepickt) netz.material = material(FARBE.wahl, 'mark');
        else if (m) netz.material = material(FARBE[stand], 'mark');
        else netz.material = material(farbe, irgendwas ? 'blass' : 'voll');
        netz.renderOrder = m || netz === gepickt ? 1 : 0;
        if (netz.userData.kante) netz.userData.kante.material = (m || !irgendwas) ? kanteDeutlich : kanteBlass;
      }
    }
    zeichne();
  }

  function sichtbareNetze(nurMarkierte) {
    const liste = [];
    for (const s of Object.values(staende)) {
      if (!s.gruppe.visible) continue;
      for (const netz of s.netze.values()) {
        if (netz.visible && (!nurMarkierte || netz.userData.markiert || netz === gepickt)) liste.push(netz);
      }
    }
    return liste;
  }

  // Kamera auf die markierten (sonst alle sichtbaren) Elemente richten, Blickrichtung beibehalten.
  function zoome(aufAuswahl) {
    let liste = aufAuswahl ? sichtbareNetze(true) : [];
    if (!liste.length) liste = sichtbareNetze(false);
    if (!liste.length) { zeichne(); return; }
    const box = new THREE.Box3();
    for (const n of liste) box.expandByObject(n);
    const kugel = box.getBoundingSphere(new THREE.Sphere());
    const r = Math.max(kugel.radius, 0.3);
    let richtung = kamera.position.clone().sub(steuerung.target);
    if (ersteAnsicht || richtung.lengthSq() < 1e-9) {
      // Waagerecht quer zur längeren Seite (bei einer Fassade frontal), leicht schräg und von oben
      const g = box.getSize(new THREE.Vector3());
      richtung = g.x >= g.y ? new THREE.Vector3(-0.35, -1, 0.45) : new THREE.Vector3(-1, 0.35, 0.45);
    }
    richtung.normalize();
    const abstand = r / Math.sin(THREE.MathUtils.degToRad(kamera.fov / 2)) * 1.05;
    steuerung.target.copy(kugel.center);
    kamera.position.copy(kugel.center).addScaledVector(richtung, abstand);
    kamera.near = Math.max(abstand / 2000, 0.01);
    kamera.far = abstand + r * 50;
    kamera.updateProjectionMatrix();
    steuerung.update();
    zeichne();
  }

  // Klick (ohne Ziehen) wählt ein Element
  const strahl = new THREE.Raycaster();
  let unten = null;
  renderer.domElement.addEventListener('pointerdown', e => { unten = [e.clientX, e.clientY]; });
  renderer.domElement.addEventListener('pointerup', e => {
    if (!unten || Math.hypot(e.clientX - unten[0], e.clientY - unten[1]) > 4) return;
    const r = renderer.domElement.getBoundingClientRect();
    strahl.setFromCamera(new THREE.Vector2((e.clientX - r.left) / r.width * 2 - 1, -(e.clientY - r.top) / r.height * 2 + 1), kamera);
    const treffer = strahl.intersectObjects(sichtbareNetze(false), false);
    // Deckend markierte Elemente haben Vorrang vor halbtransparenten davor
    const t = treffer.find(h => h.object.userData.markiert) || treffer[0];
    gepickt = t ? t.object : null;
    aktualisiere();
    if (!gepickt) { beiKlick(null); return; }
    const { stand, el } = gepickt.userData;
    const zeilen = Object.entries(gruppen).filter(([, z]) => z[stand].includes(el.g)).map(([nr]) => +nr);
    beiKlick({ stand, ...el, zeilen });
  });

  return {
    setze,
    modus(m) { modus = m; gepickt = null; beiKlick(null); aktualisiere(); },
    zeile(nr) { zeile = nr; gepickt = null; beiKlick(null); aktualisiere(); zoome(true); },
    zoomeAuswahl: () => zoome(true),
    zoomeAlles: () => zoome(false),
  };
}
