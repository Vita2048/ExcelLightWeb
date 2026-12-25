import {
  drawing3dLightRigSpecs,
  drawing3dMaterialSpecs,
  resolveEffective3d,
  type Drawing3dLightDirection,
} from '../../core/drawing-3d';
import type { PictureEffects } from '../../core/drawing';
import {
  buildCameraMatrices,
  buildExtruded3dMesh,
  compute3dRenderPadding,
  svgPathToPolygons,
  type Extruded3dMesh,
  type Vec2,
} from './drawing-3d-mesh';

export interface Drawing3dRenderInput {
  readonly width: number;
  readonly height: number;
  readonly svgPaths: readonly string[];
  readonly effects: PictureEffects;
  readonly baseColorRgb?: string;
  readonly outlineColorRgb?: string;
  readonly outlineWidthPx?: number;
  readonly opacity?: number;
  readonly frontImage?: HTMLImageElement | HTMLCanvasElement | undefined;
  readonly dpr?: number;
  readonly preferFallback?: boolean;
}

export interface Drawing3dRenderResult {
  readonly pad: number;
  readonly backend: 'webgl2' | 'canvas2d';
}

function parseRgbFloat(hex: string | undefined, fallback: readonly [number, number, number]): [number, number, number] {
  if (!hex) return [fallback[0], fallback[1], fallback[2]];
  const clean = hex.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/u.test(clean)) return [fallback[0], fallback[1], fallback[2]];
  return [
    Number.parseInt(clean.slice(0, 2), 16) / 255,
    Number.parseInt(clean.slice(2, 4), 16) / 255,
    Number.parseInt(clean.slice(4, 6), 16) / 255,
  ];
}

function lightDirAngleOffset(dir: Drawing3dLightDirection, extraDeg: number): number {
  const baseDeg = dir === 'r' ? 0
    : dir === 'tr' ? 45
    : dir === 't' ? 90
    : dir === 'tl' ? 135
    : dir === 'l' ? 180
    : dir === 'bl' ? 225
    : dir === 'b' ? 270
    : 315;
  return ((baseDeg - 90 + extraDeg) * Math.PI) / 180;
}

function rotateLightVec(v: readonly [number, number, number], rad: number): [number, number, number] {
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  const x = v[0] * c - v[1] * s;
  const y = v[0] * s + v[1] * c;
  const len = Math.hypot(x, y, v[2]) || 1;
  return [x / len, y / len, v[2] / len];
}

function shadeColor(
  base: readonly [number, number, number],
  normal: readonly [number, number, number],
  viewDir: readonly [number, number, number],
  ambient: readonly [number, number, number],
  lights: readonly { readonly dir: readonly [number, number, number]; readonly color: readonly [number, number, number]; readonly intensity: number }[],
  mat: (typeof drawing3dMaterialSpecs)[keyof typeof drawing3dMaterialSpecs],
  group = 0,
): [number, number, number] {
  let r = base[0] * ambient[0] * mat.ambient * 2.65;
  let g = base[1] * ambient[1] * mat.ambient * 2.65;
  let b = base[2] * ambient[2] * mat.ambient * 2.65;
  const nl = Math.hypot(normal[0], normal[1], normal[2]) || 1;
  const nx = normal[0] / nl;
  const ny = normal[1] / nl;
  const nz = normal[2] / nl;

  const isFront = group < 0.5;
  const isBevel = group >= 0.5 && group < 1.5;

  for (const light of lights) {
    let ndotl = Math.max(0, nx * light.dir[0] + ny * light.dir[1] + nz * light.dir[2]);
    if (isFront) ndotl = 0.75 + 0.25 * ndotl;
    const diff = ndotl * mat.diffuse * light.intensity * 1.18;
    r += base[0] * light.color[0] * diff;
    g += base[1] * light.color[1] * diff;
    b += base[2] * light.color[2] * diff;

    if (!mat.flatShaded && ndotl > 0 && mat.specular > 0) {
      const hx = light.dir[0] + viewDir[0];
      const hy = light.dir[1] + viewDir[1];
      const hz = light.dir[2] + viewDir[2];
      const hl = Math.hypot(hx, hy, hz) || 1;
      const specScale = isBevel ? 0.45 : 1.0;
      const spec = Math.pow(Math.max(0, (nx * hx + ny * hy + nz * hz) / hl), mat.shininess) * mat.specular * light.intensity * specScale;
      const specMixR = base[0] * mat.metallic + (1 - mat.metallic);
      const specMixG = base[1] * mat.metallic + (1 - mat.metallic);
      const specMixB = base[2] * mat.metallic + (1 - mat.metallic);
      r += light.color[0] * spec * specMixR;
      g += light.color[1] * spec * specMixG;
      b += light.color[2] * spec * specMixB;
    }
  }

  const ndotv = Math.max(0, Math.abs(nx * viewDir[0] + ny * viewDir[1] + nz * viewDir[2]));
  const rim = Math.pow(1 - ndotv, 2.5) * mat.rimBoost;
  r += rim;
  g += rim;
  b += rim;

  return [
    Math.max(0, Math.min(1, r)),
    Math.max(0, Math.min(1, g)),
    Math.max(0, Math.min(1, b)),
  ];
}

function collectPolygons(svgPaths: readonly string[], width: number, height: number): Vec2[][] {
  const polys: Vec2[][] = [];
  for (const d of svgPaths) {
    polys.push(...svgPathToPolygons(d, 24));
  }
  if (polys.length === 0) {
    polys.push([{ x: 0, y: 0 }, { x: width, y: 0 }, { x: width, y: height }, { x: 0, y: height }]);
  }
  return polys;
}

const vsSource = `#version 300 es
precision highp float;
layout(location = 0) in vec3 aPosition;
layout(location = 1) in vec3 aNormal;
layout(location = 2) in vec2 aUv;
layout(location = 3) in float aGroup;

uniform mat4 uModelView;
uniform mat4 uProjection;
uniform mat3 uNormalMatrix;

out vec3 vNormal;
out vec3 vViewPos;
out vec2 vUv;
flat out float vGroup;

void main() {
  vec4 mvPos = uModelView * vec4(aPosition, 1.0);
  vViewPos = mvPos.xyz;
  vNormal = normalize(uNormalMatrix * aNormal);
  vUv = aUv;
  vGroup = aGroup;
  gl_Position = uProjection * mvPos;
}
`;

const fsSource = `#version 300 es
precision highp float;
in vec3 vNormal;
in vec3 vViewPos;
in vec2 vUv;
flat in float vGroup;

uniform vec3 uBaseColor;
uniform vec3 uExtrusionColor;
uniform vec3 uContourColor;
uniform float uOpacity;
uniform float uUseTex;
uniform sampler2D uTex;

uniform vec3 uAmbient;
uniform vec3 uLightDir[3];
uniform vec3 uLightColor[3];
uniform float uLightIntensity[3];
uniform int uLightCount;

uniform float uMatAmbient;
uniform float uMatDiffuse;
uniform float uMatSpecular;
uniform float uMatShininess;
uniform float uMatMetallic;
uniform float uMatOpacity;
uniform float uMatRimBoost;
uniform float uMatFlat;

out vec4 fragColor;

void main() {
  vec3 albedo = uBaseColor;
  float texAlpha = 1.0;
  if (vGroup < 0.5 && uUseTex > 0.5) {
    vec4 t = texture(uTex, vUv);
    albedo = t.rgb;
    texAlpha = t.a;
  } else if (vGroup > 1.5 && vGroup < 3.5) {
    albedo = uExtrusionColor;
  } else if (vGroup > 3.5) {
    albedo = uContourColor;
  }

  vec3 n = normalize(vNormal);
  if (!gl_FrontFacing) n = -n;
  vec3 v = normalize(-vViewPos);

  vec3 color = albedo * uAmbient * uMatAmbient * 2.65;
  float isFront = step(vGroup, 0.5);
  float isBevel = step(0.5, vGroup) * step(vGroup, 1.5);
  for (int i = 0; i < 3; i++) {
    if (i >= uLightCount) break;
    vec3 l = normalize(uLightDir[i]);
    float ndotl = max(dot(n, l), 0.0);
    if (isFront > 0.5) ndotl = mix(0.75, 1.0, ndotl);
    color += albedo * uLightColor[i] * (ndotl * uMatDiffuse * uLightIntensity[i] * 1.18);
    if (uMatFlat < 0.5 && ndotl > 0.0 && uMatSpecular > 0.0) {
      vec3 h = normalize(l + v);
      float specScale = isBevel > 0.5 ? 0.45 : 1.0;
      float spec = pow(max(dot(n, h), 0.0), uMatShininess) * uMatSpecular * uLightIntensity[i] * specScale;
      vec3 specTint = mix(vec3(1.0), albedo, uMatMetallic);
      color += uLightColor[i] * specTint * spec;
    }
  }
  float rim = pow(1.0 - max(abs(dot(n, v)), 0.0), 2.5) * uMatRimBoost;
  color += vec3(rim);
  float alpha = clamp(uOpacity * uMatOpacity * texAlpha, 0.0, 1.0);
  fragColor = vec4(clamp(color, 0.0, 1.0), alpha);
}
`;

interface SharedWebGL2State {
  readonly canvas: HTMLCanvasElement;
  readonly gl: WebGL2RenderingContext;
  readonly program: WebGLProgram;
  readonly uniforms: Readonly<Record<string, WebGLUniformLocation | null>>;
  lost: boolean;
}

let sharedGl: SharedWebGL2State | null = null;
let webglUnavailable = false;

function compileShader(gl: WebGL2RenderingContext, type: number, source: string): WebGLShader | null {
  const shader = gl.createShader(type);
  if (!shader) return null;
  gl.shaderSource(shader, source);
  gl.compileShader(shader);
  if (!gl.getShaderParameter(shader, gl.COMPILE_STATUS)) {
    gl.deleteShader(shader);
    return null;
  }
  return shader;
}

function getSharedWebGL2(): SharedWebGL2State | null {
  if (webglUnavailable || typeof document === 'undefined') return null;
  if (sharedGl && !sharedGl.lost) return sharedGl;

  const canvas = document.createElement('canvas');
  let gl: WebGL2RenderingContext | null = null;
  try {
    gl = canvas.getContext('webgl2', {
      alpha: true,
      antialias: true,
      premultipliedAlpha: false,
      preserveDrawingBuffer: true,
    });
  } catch {
    webglUnavailable = true;
    return null;
  }
  if (!gl) {
    webglUnavailable = true;
    return null;
  }

  const vs = compileShader(gl, gl.VERTEX_SHADER, vsSource);
  const fs = compileShader(gl, gl.FRAGMENT_SHADER, fsSource);
  if (!vs || !fs) {
    if (vs) gl.deleteShader(vs);
    if (fs) gl.deleteShader(fs);
    webglUnavailable = true;
    return null;
  }
  const program = gl.createProgram();
  if (!program) {
    gl.deleteShader(vs);
    gl.deleteShader(fs);
    webglUnavailable = true;
    return null;
  }
  gl.attachShader(program, vs);
  gl.attachShader(program, fs);
  gl.linkProgram(program);
  gl.deleteShader(vs);
  gl.deleteShader(fs);
  if (!gl.getProgramParameter(program, gl.LINK_STATUS)) {
    gl.deleteProgram(program);
    webglUnavailable = true;
    return null;
  }

  const names = [
    'uModelView', 'uProjection', 'uNormalMatrix',
    'uBaseColor', 'uExtrusionColor', 'uContourColor', 'uOpacity', 'uUseTex', 'uTex',
    'uAmbient', 'uLightDir', 'uLightColor', 'uLightIntensity', 'uLightCount',
    'uMatAmbient', 'uMatDiffuse', 'uMatSpecular', 'uMatShininess',
    'uMatMetallic', 'uMatOpacity', 'uMatRimBoost', 'uMatFlat',
  ];
  const uniforms: Record<string, WebGLUniformLocation | null> = {};
  for (const name of names) {
    uniforms[name] = gl.getUniformLocation(program, name);
  }

  const state: SharedWebGL2State = { canvas, gl, program, uniforms, lost: false };
  canvas.addEventListener('webglcontextlost', e => {
    e.preventDefault();
    state.lost = true;
    sharedGl = null;
  });
  sharedGl = state;
  return state;
}

function renderMeshWebGL2(
  state: SharedWebGL2State,
  targetCanvas: HTMLCanvasElement,
  mesh: Extruded3dMesh,
  logicalW: number,
  logicalH: number,
  dpr: number,
  input: Drawing3dRenderInput,
): boolean {
  const { gl, program, uniforms, canvas: glCanvas } = state;
  const pxW = Math.max(1, Math.round(logicalW * dpr));
  const pxH = Math.max(1, Math.round(logicalH * dpr));
  if (glCanvas.width !== pxW) glCanvas.width = pxW;
  if (glCanvas.height !== pxH) glCanvas.height = pxH;
  if (targetCanvas.width !== pxW) targetCanvas.width = pxW;
  if (targetCanvas.height !== pxH) targetCanvas.height = pxH;

  const resolved = resolveEffective3d(input.effects);
  const mats = buildCameraMatrices(logicalW, logicalH, resolved, mesh.boundingRadius);
  const mat = drawing3dMaterialSpecs[resolved.material];
  const rig = drawing3dLightRigSpecs[resolved.lightRig];
  const rotRad = lightDirAngleOffset(resolved.lightDir, resolved.lightAngle);

  const baseColor = parseRgbFloat(input.baseColorRgb, [0.267, 0.447, 0.769]);
  const extColor = parseRgbFloat(resolved.extrusionColorRgb ?? input.baseColorRgb, [
    baseColor[0] * 0.72,
    baseColor[1] * 0.72,
    baseColor[2] * 0.72,
  ]);
  const contourColor = parseRgbFloat(resolved.contourColorRgb, [0.12, 0.16, 0.24]);

  gl.viewport(0, 0, pxW, pxH);
  gl.clearColor(0, 0, 0, 0);
  gl.clear(gl.COLOR_BUFFER_BIT | gl.DEPTH_BUFFER_BIT);
  gl.enable(gl.DEPTH_TEST);
  gl.enable(gl.BLEND);
  gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
  gl.disable(gl.CULL_FACE);

  gl.useProgram(program);

  const vao = gl.createVertexArray();
  const vboPos = gl.createBuffer();
  const vboNorm = gl.createBuffer();
  const vboUv = gl.createBuffer();
  const vboGrp = gl.createBuffer();
  const ebo = gl.createBuffer();
  if (!vao || !vboPos || !vboNorm || !vboUv || !vboGrp || !ebo) return false;

  gl.bindVertexArray(vao);
  gl.bindBuffer(gl.ARRAY_BUFFER, vboPos);
  gl.bufferData(gl.ARRAY_BUFFER, mesh.positions, gl.STATIC_DRAW);
  gl.enableVertexAttribArray(0);
  gl.vertexAttribPointer(0, 3, gl.FLOAT, false, 0, 0);

  gl.bindBuffer(gl.ARRAY_BUFFER, vboNorm);
  gl.bufferData(gl.ARRAY_BUFFER, mesh.normals, gl.STATIC_DRAW);
  gl.enableVertexAttribArray(1);
  gl.vertexAttribPointer(1, 3, gl.FLOAT, false, 0, 0);

  gl.bindBuffer(gl.ARRAY_BUFFER, vboUv);
  gl.bufferData(gl.ARRAY_BUFFER, mesh.uvs, gl.STATIC_DRAW);
  gl.enableVertexAttribArray(2);
  gl.vertexAttribPointer(2, 2, gl.FLOAT, false, 0, 0);

  const groupFloats = new Float32Array(mesh.faceGroups.length);
  for (let i = 0; i < mesh.faceGroups.length; i++) groupFloats[i] = mesh.faceGroups[i]!;
  gl.bindBuffer(gl.ARRAY_BUFFER, vboGrp);
  gl.bufferData(gl.ARRAY_BUFFER, groupFloats, gl.STATIC_DRAW);
  gl.enableVertexAttribArray(3);
  gl.vertexAttribPointer(3, 1, gl.FLOAT, false, 0, 0);

  gl.bindBuffer(gl.ELEMENT_ARRAY_BUFFER, ebo);
  gl.bufferData(gl.ELEMENT_ARRAY_BUFFER, mesh.indices, gl.STATIC_DRAW);

  let tex: WebGLTexture | null = null;
  let useTex = 0;
  if (input.frontImage) {
    try {
      tex = gl.createTexture();
      if (tex) {
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, tex);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
        gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, input.frontImage);
        useTex = 1;
        gl.uniform1i(uniforms.uTex ?? null, 0);
      }
    } catch {
      useTex = 0;
    }
  }

  gl.uniformMatrix4fv(uniforms.uModelView ?? null, false, mats.modelView);
  gl.uniformMatrix4fv(uniforms.uProjection ?? null, false, mats.projection);
  gl.uniformMatrix3fv(uniforms.uNormalMatrix ?? null, false, mats.normalMatrix);
  gl.uniform3fv(uniforms.uBaseColor ?? null, baseColor);
  gl.uniform3fv(uniforms.uExtrusionColor ?? null, extColor);
  gl.uniform3fv(uniforms.uContourColor ?? null, contourColor);
  gl.uniform1f(uniforms.uOpacity ?? null, input.opacity ?? 1);
  gl.uniform1f(uniforms.uUseTex ?? null, useTex);

  gl.uniform3fv(uniforms.uAmbient ?? null, rig.ambient);
  const lightDirs = new Float32Array(9);
  const lightColors = new Float32Array(9);
  const lightIntensities = new Float32Array(3);
  const count = Math.min(3, rig.lights.length);
  for (let i = 0; i < count; i++) {
    const l = rig.lights[i]!;
    const rd = rotateLightVec(l.dir, rotRad);
    lightDirs[i * 3] = rd[0];
    lightDirs[i * 3 + 1] = rd[1];
    lightDirs[i * 3 + 2] = rd[2];
    lightColors[i * 3] = l.color[0];
    lightColors[i * 3 + 1] = l.color[1];
    lightColors[i * 3 + 2] = l.color[2];
    lightIntensities[i] = l.intensity;
  }
  gl.uniform3fv(uniforms.uLightDir ?? null, lightDirs);
  gl.uniform3fv(uniforms.uLightColor ?? null, lightColors);
  gl.uniform1fv(uniforms.uLightIntensity ?? null, lightIntensities);
  gl.uniform1i(uniforms.uLightCount ?? null, count);

  gl.uniform1f(uniforms.uMatAmbient ?? null, mat.ambient);
  gl.uniform1f(uniforms.uMatDiffuse ?? null, mat.diffuse);
  gl.uniform1f(uniforms.uMatSpecular ?? null, mat.specular);
  gl.uniform1f(uniforms.uMatShininess ?? null, mat.shininess);
  gl.uniform1f(uniforms.uMatMetallic ?? null, mat.metallic);
  gl.uniform1f(uniforms.uMatOpacity ?? null, mat.opacity);
  gl.uniform1f(uniforms.uMatRimBoost ?? null, mat.rimBoost);
  gl.uniform1f(uniforms.uMatFlat ?? null, mat.flatShaded ? 1 : 0);

  gl.drawElements(gl.TRIANGLES, mesh.indices.length, gl.UNSIGNED_INT, 0);

  if (tex) gl.deleteTexture(tex);
  gl.deleteVertexArray(vao);
  gl.deleteBuffer(vboPos);
  gl.deleteBuffer(vboNorm);
  gl.deleteBuffer(vboUv);
  gl.deleteBuffer(vboGrp);
  gl.deleteBuffer(ebo);

  const ctx2d = targetCanvas.getContext('2d');
  if (!ctx2d) return false;
  ctx2d.setTransform(1, 0, 0, 1, 0, 0);
  ctx2d.clearRect(0, 0, pxW, pxH);
  ctx2d.drawImage(glCanvas, 0, 0);
  return true;
}

/**
 * Deterministic Canvas 2D painter's-algorithm software fallback using the same mesh and camera math.
 */
export function renderMeshCanvas2dFallback(
  ctx: CanvasRenderingContext2D,
  mesh: Extruded3dMesh,
  logicalW: number,
  logicalH: number,
  dpr: number,
  input: Drawing3dRenderInput,
): void {
  const resolved = resolveEffective3d(input.effects);
  const mats = buildCameraMatrices(logicalW, logicalH, resolved, mesh.boundingRadius);
  const mat = drawing3dMaterialSpecs[resolved.material];
  const rig = drawing3dLightRigSpecs[resolved.lightRig];
  const rotRad = lightDirAngleOffset(resolved.lightDir, resolved.lightAngle);
  const rotatedLights = rig.lights.map(l => ({
    dir: rotateLightVec(l.dir, rotRad),
    color: l.color,
    intensity: l.intensity,
  }));

  const baseColor = parseRgbFloat(input.baseColorRgb, [0.267, 0.447, 0.769]);
  const extColor = parseRgbFloat(resolved.extrusionColorRgb ?? input.baseColorRgb, [
    baseColor[0] * 0.72,
    baseColor[1] * 0.72,
    baseColor[2] * 0.72,
  ]);
  const contourColor = parseRgbFloat(resolved.contourColorRgb, [0.12, 0.16, 0.24]);
  const alpha = Math.max(0, Math.min(1, (input.opacity ?? 1) * mat.opacity));

  const mv = mats.modelView;
  const pr = mats.projection;
  const nm = mats.normalMatrix;

  const projectVertex = (idx: number): { readonly sx: number; readonly sy: number; readonly z: number } => {
    const x = mesh.positions[idx * 3]!;
    const y = mesh.positions[idx * 3 + 1]!;
    const z = mesh.positions[idx * 3 + 2]!;
    const vx = mv[0]! * x + mv[4]! * y + mv[8]! * z + mv[12]!;
    const vy = mv[1]! * x + mv[5]! * y + mv[9]! * z + mv[13]!;
    const vz = mv[2]! * x + mv[6]! * y + mv[10]! * z + mv[14]!;
    const cx = pr[0]! * vx + pr[4]! * vy + pr[8]! * vz + pr[12]!;
    const cy = pr[1]! * vx + pr[5]! * vy + pr[9]! * vz + pr[13]!;
    const cw = pr[3]! * vx + pr[7]! * vy + pr[11]! * vz + pr[15]!;
    const invW = Math.abs(cw) > 1e-6 ? 1 / cw : 1;
    return {
      sx: (cx * invW * 0.5 + 0.5) * logicalW,
      sy: (0.5 - cy * invW * 0.5) * logicalH,
      z: vz,
    };
  };

  interface ProjectedTri {
    readonly p0: { readonly sx: number; readonly sy: number; readonly z: number };
    readonly p1: { readonly sx: number; readonly sy: number; readonly z: number };
    readonly p2: { readonly sx: number; readonly sy: number; readonly z: number };
    readonly avgZ: number;
    readonly fill: string;
  }

  const tris: ProjectedTri[] = [];
  for (let i = 0; i < mesh.indices.length; i += 3) {
    const i0 = mesh.indices[i]!;
    const i1 = mesh.indices[i + 1]!;
    const i2 = mesh.indices[i + 2]!;
    const p0 = projectVertex(i0);
    const p1 = projectVertex(i1);
    const p2 = projectVertex(i2);
    const nx0 = mesh.normals[i0 * 3]!;
    const ny0 = mesh.normals[i0 * 3 + 1]!;
    const nz0 = mesh.normals[i0 * 3 + 2]!;
    const nx = nm[0]! * nx0 + nm[3]! * ny0 + nm[6]! * nz0;
    const ny = nm[1]! * nx0 + nm[4]! * ny0 + nm[7]! * nz0;
    const nz = nm[2]! * nx0 + nm[5]! * ny0 + nm[8]! * nz0;
    const group = mesh.faceGroups[i0] ?? 0;
    const albedo = group >= 4 ? contourColor : group >= 2 ? extColor : baseColor;
    const rgb = shadeColor(albedo, [nx, ny, nz], [0, 0, 1], rig.ambient, rotatedLights, mat, group);
    const fill = `rgba(${Math.round(rgb[0] * 255)},${Math.round(rgb[1] * 255)},${Math.round(rgb[2] * 255)},${alpha.toFixed(3)})`;
    tris.push({ p0, p1, p2, avgZ: (p0.z + p1.z + p2.z) / 3, fill });
  }

  // Painter's algorithm: draw farthest (most negative view-space Z) first
  tris.sort((a, b) => a.avgZ - b.avgZ);

  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, logicalW, logicalH);
  for (const t of tris) {
    ctx.beginPath();
    ctx.moveTo(t.p0.sx, t.p0.sy);
    ctx.lineTo(t.p1.sx, t.p1.sy);
    ctx.lineTo(t.p2.sx, t.p2.sy);
    ctx.closePath();
    ctx.fillStyle = t.fill;
    ctx.fill();
  }
}

export function renderDrawing3dToCanvas(
  canvas: HTMLCanvasElement,
  input: Drawing3dRenderInput,
): Drawing3dRenderResult {
  const resolvedBase = resolveEffective3d(input.effects);
  const resolved = (resolvedBase.contourW === 0 && input.outlineColorRgb && (input.outlineWidthPx ?? 0) > 0)
    ? {
        ...resolvedBase,
        contourW: Math.min(1.2, (input.outlineWidthPx ?? 1) * (72 / 96)),
        contourColorRgb: input.outlineColorRgb,
      }
    : resolvedBase;
  const polygons = collectPolygons(input.svgPaths, input.width, input.height);
  let extraOut = 0;
  for (const poly of polygons) {
    for (const pt of poly) {
      if (pt.x < 0) extraOut = Math.max(extraOut, -pt.x);
      if (pt.y < 0) extraOut = Math.max(extraOut, -pt.y);
      if (pt.x > input.width) extraOut = Math.max(extraOut, pt.x - input.width);
      if (pt.y > input.height) extraOut = Math.max(extraOut, pt.y - input.height);
    }
  }
  const pad = Math.min(320, compute3dRenderPadding(input.width, input.height, resolved) + Math.ceil(extraOut));
  const logicalW = Math.max(1, Math.round(input.width + pad * 2));
  const logicalH = Math.max(1, Math.round(input.height + pad * 2));
  const dpr = Math.max(1, Math.min(2, input.dpr ?? (typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1)));

  const mesh = buildExtruded3dMesh(polygons, input.width, input.height, resolved);

  if (!input.preferFallback) {
    const glState = getSharedWebGL2();
    if (glState && renderMeshWebGL2(glState, canvas, mesh, logicalW, logicalH, dpr, input)) {
      return { pad, backend: 'webgl2' };
    }
  }

  const pxW = Math.max(1, Math.round(logicalW * dpr));
  const pxH = Math.max(1, Math.round(logicalH * dpr));
  if (canvas.width !== pxW) canvas.width = pxW;
  if (canvas.height !== pxH) canvas.height = pxH;
  const ctx = canvas.getContext('2d');
  if (ctx) {
    renderMeshCanvas2dFallback(ctx, mesh, logicalW, logicalH, dpr, input);
  }
  return { pad, backend: 'canvas2d' };
}

export function renderDrawing3dToDataUrl(
  input: Drawing3dRenderInput,
): { readonly dataUrl: string; readonly pad: number; readonly backend: 'webgl2' | 'canvas2d' } | undefined {
  if (typeof document === 'undefined') return undefined;
  const canvas = document.createElement('canvas');
  const { pad, backend } = renderDrawing3dToCanvas(canvas, input);
  try {
    return { dataUrl: canvas.toDataURL('image/png'), pad, backend };
  } catch {
    return undefined;
  }
}
