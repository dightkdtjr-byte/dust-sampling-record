/* global __APP_VERSION__ */
import { useEffect, useState } from 'react';

// 새 버전 알림 (설치형 프로그램의 첫 창에서만).
// 켤 때 인터넷이 되면 깃허브에서 가장 최근에 성공한 빌드를 물어보고, 지금 버전보다 새것이면 오른쪽 아래에 알려 준다.
// 인터넷이 안 되거나 물어보기에 실패하면 아무 말 없이 넘어간다.
//  - 개인용: 회사 자료가 들어 있어 공개 주소가 없다 → 그 빌드의 받는 곳(깃허브 로그인 필요)을 브라우저로 연다
//  - 배포용: 공개 주소의 exe 를 바로 받는다
const REPO = 'dightkdtjr-byte/dust-sampling-record';
const API = `https://api.github.com/repos/${REPO}`;
const IS_DISTRIBUTION = import.meta.env.VITE_DESKTOP_BUILD === '1';
// 버전은 커밋 수를 자릿수로 끊은 것 (552번째 → 5.5.2)
const buildNumberOf = (version) => {
  const [a, b, c] = String(version).split('.').map((part) => Number(part) || 0);
  return a * 100 + b * 10 + c;
};
const versionOf = (count) => `${Math.floor(count / 100)}.${Math.floor(count / 10) % 10}.${count % 10}`;

const fetchJson = async (url) => {
  const response = await fetch(url, { headers: { Accept: 'application/vnd.github+json' } });
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  return response;
};

// 가장 최근에 성공한 main 빌드의 버전과 받는 주소. 지금 버전보다 새것이 아니면 null
const findNewerBuild = async (currentVersion, distribution = IS_DISTRIBUTION) => {
  const runs = await (await fetchJson(`${API}/actions/workflows/build-windows.yml/runs?branch=main&status=success&per_page=1`)).json();
  const run = runs?.workflow_runs?.[0];
  if (!run?.head_sha) return null;
  // 커밋 수 세기: 한 쪽에 1개씩 달라고 하면 마지막 쪽 번호가 곧 커밋 수다
  const link = (await fetchJson(`${API}/commits?sha=${run.head_sha}&per_page=1`)).headers.get('Link') || '';
  const count = Number((link.match(/[?&]page=(\d+)>;\s*rel="last"/) || [])[1]) || 0;
  if (count <= buildNumberOf(currentVersion)) return null;
  const version = versionOf(count);
  if (distribution) return { version, url: `https://github.com/${REPO}/releases/download/latest-build/StackPilot.exe`, needsLogin: false };
  const artifacts = await (await fetchJson(`${API}/actions/runs/${run.id}/artifacts`)).json();
  const personal = (artifacts?.artifacts || []).find((item) => item.name === 'StackPilot-Personal' && !item.expired);
  if (!personal) return null;
  return { version, url: `https://github.com/${REPO}/actions/runs/${run.id}/artifacts/${personal.id}`, needsLogin: true };
};

export default function UpdateNotice() {
  const [update, setUpdate] = useState(null);
  useEffect(() => {
    if (typeof window === 'undefined') return undefined;
    const forced = import.meta.env.VITE_E2E === '1' && /[?&]updatecheck=/.test(window.location.search);
    // 설치형 프로그램의 첫 창에서만 (기록부 창마다 뜨지 않게)
    if (!forced && (!window.stackpilotDesktop || /sheet=/.test(window.location.hash))) return undefined;
    const current = forced ? (new URLSearchParams(window.location.search).get('updatecheck') || __APP_VERSION__) : __APP_VERSION__;
    let alive = true;
    findNewerBuild(current).then((found) => { if (alive && found) setUpdate(found); }).catch(() => {});
    return () => { alive = false; };
  }, []);
  if (!update) return null;
  return (
    <div data-update-notice className="fixed bottom-4 right-4 z-[9999] max-w-sm rounded-xl border border-emerald-300 bg-white p-4 shadow-xl">
      <p className="text-sm font-black text-slate-900">새 버전({update.version})이 나왔습니다</p>
      <p className="mt-1 text-xs text-slate-600">지금 버전은 {__APP_VERSION__}입니다.{update.needsLogin ? ' 받기를 누르면 브라우저가 열립니다 (깃허브 로그인 필요). 받은 zip 안의 exe로 바꿔 쓰면 됩니다.' : ' 받기를 누르면 새 exe를 내려받습니다.'}</p>
      <div className="mt-3 flex justify-end gap-2">
        <button type="button" onClick={() => setUpdate(null)} className="px-3 py-1.5 text-xs font-bold rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50">나중에</button>
        <button type="button" onClick={() => { window.open(update.url, '_blank', 'noopener'); }} className="px-3 py-1.5 text-xs font-bold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700">받기</button>
      </div>
    </div>
  );
}
