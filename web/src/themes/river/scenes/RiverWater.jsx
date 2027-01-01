// The river's own water. It is painted on a canvas and then bent by ripples,
// so a touch moves the water itself (edges and foam), not a layer above it.
import { useEffect, useRef } from 'react';
import { useTheme } from '../../index.js';

const DROPS = 12;
const LIFE = 1.5; // seconds a ripple lasts

const VERTEX = `attribute vec2 a; varying vec2 v;
void main() { v = vec2(a.x * 0.5 + 0.5, 0.5 - a.y * 0.5); gl_Position = vec4(a, 0.0, 1.0); }`;

const FRAGMENT = `precision mediump float;
varying vec2 v;
uniform sampler2D water;
uniform vec2 size;
uniform vec4 drops[${DROPS}]; // x, y, age, strength
void main() {
  vec2 p = v * size;
  vec2 shift = vec2(0.0);
  float light = 0.0;
  for (int i = 0; i < ${DROPS}; i++) {
    vec4 d = drops[i];
    if (d.w <= 0.0) continue;
    vec2 away = p - d.xy;
    float dist = length(away) + 0.001;
    float band = dist - d.z * 55.0;
    float wave = sin(band * 0.34) * exp(-band * band / 450.0) * exp(-d.z * 2.6) * d.w;
    shift += away / dist * wave * 2.5;
    light += wave;
  }
  vec4 c = texture2D(water, (p + shift) / size);
  c.rgb += vec3(0.45, 0.65, 0.95) * clamp(light, 0.0, 1.0) * 0.22 * c.a;
  c.rgb *= 1.0 - clamp(-light, 0.0, 1.0) * 0.08;
  gl_FragColor = c;
}`;

function setUpGl(canvas) {
  const gl = canvas.getContext('webgl', { premultipliedAlpha: true });
  if (!gl) return null;
  const program = gl.createProgram();
  [[gl.VERTEX_SHADER, VERTEX], [gl.FRAGMENT_SHADER, FRAGMENT]].forEach(([type, source]) => {
    const shader = gl.createShader(type);
    gl.shaderSource(shader, source);
    gl.compileShader(shader);
    gl.attachShader(program, shader);
  });
  gl.linkProgram(program);
  if (!gl.getProgramParameter(program, gl.LINK_STATUS)) return null;
  gl.useProgram(program);
  gl.bindBuffer(gl.ARRAY_BUFFER, gl.createBuffer());
  gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1, -1, 3, -1, -1, 3]), gl.STATIC_DRAW);
  const a = gl.getAttribLocation(program, 'a');
  gl.enableVertexAttribArray(a);
  gl.vertexAttribPointer(a, 2, gl.FLOAT, false, 0, 0);
  gl.bindTexture(gl.TEXTURE_2D, gl.createTexture());
  [gl.TEXTURE_WRAP_S, gl.TEXTURE_WRAP_T].forEach((k) => gl.texParameteri(gl.TEXTURE_2D, k, gl.CLAMP_TO_EDGE));
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
  gl.pixelStorei(gl.UNPACK_PREMULTIPLY_ALPHA_WEBGL, true);
  return { gl, size: gl.getUniformLocation(program, 'size'), drops: gl.getUniformLocation(program, 'drops') };
}

function lengthOf(d) {
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', d);
  return path.getTotalLength();
}

/**
 * rivers: [{d, width}] strokes (with `delay` to flow in) or [{d, fill: true}] shapes.
 * foam: [{d, width, seconds, dx, reverse}] moving dashes. foamTop/foamBottom limit where they show.
 * lake: height of the lake's surface, painted as part of the same water, so ripples cross into it.
 */
export default function RiverWater({ width = 390, height, rivers, foam, foamTop = 0, foamBottom = height, lake }) {
  const { water: WATER, foam: FOAM, shore: SAND } = useTheme().colours;
  const ref = useRef(null);
  const level = useRef(lake);
  const redraw = useRef(null);
  useEffect(() => {
    level.current = lake;
    redraw.current?.();
  }, [lake]);

  useEffect(() => {
    const canvas = ref.current;
    // sharp at the size it is shown, without painting more than about 2 million pixels
    const shown = canvas.getBoundingClientRect().width / width || 1;
    const scale = Math.min((window.devicePixelRatio || 1) * shown, 2, Math.sqrt(2000000 / (width * height)));
    canvas.width = width * scale;
    canvas.height = height * scale;
    const still = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

    const webgl = setUpGl(canvas);
    // without WebGL the same water is painted straight onto the canvas, with no ripples
    const paintOn = webgl ? Object.assign(document.createElement('canvas'), { width: canvas.width, height: canvas.height }) : canvas;
    const ctx = paintOn.getContext('2d');

    const shapes = rivers.map((r) => ({ ...r, path: new Path2D(r.d), length: r.delay === undefined ? 0 : lengthOf(r.d) }));
    const lines = foam.map((f) => ({ ...f, path: new Path2D(f.d) }));

    let surface = still ? level.current : height; // the lake fills as the river flows in

    function lakePath(t, down) {
      const path = new Path2D();
      for (let x = -12; x <= width + 12; x += 12) {
        const y = surface + down + 3 * Math.sin(x / 42 + t * 1.1) + 1.5 * Math.sin(x / 19 - t * 0.7);
        if (x === -12) path.moveTo(x, y);
        else path.lineTo(x, y);
      }
      return path;
    }

    function paint(t) {
      ctx.setTransform(scale, 0, 0, scale, 0, 0);
      ctx.clearRect(0, 0, width, height);
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      if (level.current !== undefined) {
        surface = still ? level.current : surface + (level.current - surface) * 0.06;
        const shore = lakePath(t, 0);
        ctx.setLineDash([]);
        ctx.strokeStyle = SAND;
        ctx.lineWidth = 10;
        ctx.stroke(shore);
        shore.lineTo(width + 12, height + 12);
        shore.lineTo(-12, height + 12);
        ctx.fillStyle = WATER;
        ctx.fill(shore);
      }
      // the rivers are painted over the lake's shore, so they run straight into it
      ctx.strokeStyle = WATER;
      shapes.forEach((s) => {
        ctx.fillStyle = s.shore ? SAND : WATER;
        if (s.fill) return ctx.fill(s.path);
        const done = still || s.delay === undefined ? 1 : Math.max(0, Math.min(1, (t - s.delay) / 2));
        if (!done) return undefined;
        ctx.lineWidth = s.width;
        ctx.setLineDash(done < 1 ? [s.length, s.length] : []);
        ctx.lineDashOffset = s.length * (1 - done) ** 2;
        return ctx.stroke(s.path);
      });
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, foamTop, width, foamBottom - foamTop);
      ctx.clip();
      ctx.strokeStyle = FOAM;
      ctx.setLineDash([16, 44]);
      lines.forEach((f) => {
        ctx.save();
        ctx.translate(f.dx || 0, 0);
        ctx.lineWidth = f.width;
        ctx.lineDashOffset = ((t / f.seconds) % 1) * (f.reverse ? 60 : -60);
        ctx.stroke(f.path);
        ctx.restore();
      });
      ctx.restore();
      if (level.current !== undefined) {
        ctx.strokeStyle = FOAM;
        ctx.lineWidth = 2.5;
        ctx.setLineDash([16, 44]);
        ctx.lineDashOffset = -((t / 3) % 1) * 60;
        ctx.stroke(lakePath(t, 16));
      }
    }

    const drops = [];
    const uniforms = new Float32Array(DROPS * 4);
    const started = performance.now();
    let frame = 0, request = 0, visible = true;

    function draw(now) {
      const t = (now - started) / 1000;
      while (drops.length && (now - drops[0].at) / 1000 > LIFE) drops.shift();
      frame += 1;
      // the foam moves slowly, so it is repainted every other frame
      const repaint = frame === 1 || frame % 2 === 0;
      if (repaint) paint(t);
      if (webgl) {
        const { gl } = webgl;
        if (repaint) gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, paintOn);
        uniforms.fill(0);
        drops.forEach((d, i) => uniforms.set([d.x, d.y, (now - d.at) / 1000, d.strength], i * 4));
        gl.viewport(0, 0, canvas.width, canvas.height);
        gl.uniform2f(webgl.size, width, height);
        gl.uniform4fv(webgl.drops, uniforms);
        gl.drawArrays(gl.TRIANGLES, 0, 3);
      }
    }
    const loop = (now) => {
      if (visible) draw(now);
      request = requestAnimationFrame(loop);
    };
    draw(performance.now());
    if (still) redraw.current = () => { frame = 0; draw(performance.now()); };
    if (!still) request = requestAnimationFrame(loop);

    // Ripples follow a finger or the mouse.
    let last = { x: -99, y: -99 };
    function ripple(clientX, clientY, strength) {
      const box = canvas.getBoundingClientRect();
      const x = ((clientX - box.left) / box.width) * width;
      const y = ((clientY - box.top) / box.height) * height;
      if (x < -20 || y < -20 || x > width + 20 || y > height + 20) return;
      if (strength < 0.5 && Math.hypot(x - last.x, y - last.y) < 44) return;
      last = { x, y };
      drops.push({ x, y, strength, at: performance.now() });
      if (drops.length > DROPS) drops.shift();
    }
    const down = (e) => ripple(e.clientX, e.clientY, 0.8);
    const move = (e) => { if (e.pointerType !== 'touch') ripple(e.clientX, e.clientY, 0.3); };
    const touch = (e) => ripple(e.touches[0].clientX, e.touches[0].clientY, 0.3);
    window.addEventListener('pointerdown', down, { passive: true });
    window.addEventListener('pointermove', move, { passive: true });
    window.addEventListener('touchmove', touch, { passive: true });
    const seen = new IntersectionObserver(([entry]) => { visible = entry.isIntersecting; });
    seen.observe(canvas);

    return () => {
      cancelAnimationFrame(request);
      seen.disconnect();
      window.removeEventListener('pointerdown', down);
      window.removeEventListener('pointermove', move);
      window.removeEventListener('touchmove', touch);
      // the context is left to the browser: React may run this effect again on the same canvas
    };
  }, [width, height, rivers, foam, foamTop, foamBottom, WATER, FOAM, SAND]);

  return <canvas ref={ref} aria-hidden="true" style={{ position: 'absolute', left: 0, top: 0, width, height, pointerEvents: 'none' }} />;
}
