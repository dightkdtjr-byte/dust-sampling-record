/* global __APP_VERSION__ */
import { useEffect, useState } from 'react';

// 새 버전 알림 (설치형 프로그램의 첫 창에서만).
// 켤 때 인터넷이 되면 깃허브에서 가장 최근에 성공한 빌드를 물어보고, 지금 버전보다 새것이면 오른쪽 아래에 알려 준다.
// 인터넷이 안 되거나 물어보기에 실패하면 아무 말 없이 넘어간다.
// "지금 업데이트"를 누르면 프로그램이 새 exe를 직접 받아 자기 자신과 바꾸고 다시 켜진다 (electron/main.cjs).
//  - 배포용: 공개 주소의 exe 를 바로 받는다
//  - 개인용: 회사 자료가 들어 있어 공개 주소가 없다 → 깃허브 토큰이 한 번 필요하다 (클라우드 백업에 넣은 토큰이 있으면 그것을 쓴다).
//    토큰이 없거나 자동으로 바꿀 수 없는 환경이면 예전처럼 받는 곳을 브라우저로 연다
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
  return { version, url: `https://github.com/${REPO}/actions/runs/${run.id}/artifacts/${personal.id}`, needsLogin: true, zipUrl: `${API}/actions/artifacts/${personal.id}/zip` };
};

// 개인용을 받을 때 쓸 깃허브 토큰: 업데이트 창에 넣어 둔 것, 없으면 클라우드 백업에 넣어 둔 것
const UPDATE_TOKEN_KEY = 'stackpilot:updateToken';
const findSavedToken = () => {
  try {
    const own = localStorage.getItem(UPDATE_TOKEN_KEY);
    if (own) return own;
    for (let i = 0; i < localStorage.length; i += 1) {
      const key = localStorage.key(i);
      if (!key || !key.startsWith('dust-sampling.cloud-sync.v1.')) continue;
      const token = String(JSON.parse(localStorage.getItem(key) || '{}')?.token || '').trim();
      if (token) return token;
    }
  } catch { /* 없으면 물어본다 */ }
  return '';
};

export default function UpdateNotice() {
  const [update, setUpdate] = useState(null);
  const [canSelfUpdate, setCanSelfUpdate] = useState(false);
  const [stage, setStage] = useState('idle'); // idle | working | restarting
  const [progress, setProgress] = useState(null);
  const [problem, setProblem] = useState('');
  const [askToken, setAskToken] = useState(false);
  const [tokenText, setTokenText] = useState('');
  useEffect(() => {
    if (typeof window === 'undefined') return undefined;
    const forced = import.meta.env.VITE_E2E === '1' && /[?&]updatecheck=/.test(window.location.search);
    // 설치형 프로그램의 첫 창에서만 (기록부 창마다 뜨지 않게)
    if (!forced && (!window.stackpilotDesktop || /sheet=/.test(window.location.hash))) return undefined;
    const current = forced ? (new URLSearchParams(window.location.search).get('updatecheck') || __APP_VERSION__) : __APP_VERSION__;
    let alive = true;
    findNewerBuild(current).then((found) => { if (alive && found) setUpdate(found); }).catch(() => {});
    const desktop = window.stackpilotDesktop;
    if (desktop?.canSelfUpdate) Promise.resolve(desktop.canSelfUpdate()).then((can) => { if (alive) setCanSelfUpdate(Boolean(can)); }).catch(() => {});
    const stop = desktop?.onSelfUpdateProgress ? desktop.onSelfUpdateProgress((value) => { if (alive) setProgress(value); }) : null;
    return () => { alive = false; if (typeof stop === 'function') stop(); };
  }, []);
  if (!update) return null;

  const openInBrowser = () => { window.open(update.url, '_blank', 'noopener'); };
  const runUpdate = async (typedToken = '') => {
    const token = update.needsLogin ? (typedToken.trim() || findSavedToken()) : '';
    if (update.needsLogin && !token) { setAskToken(true); return; }
    setProblem('');
    setProgress(null);
    setStage('working');
    let result = null;
    try {
      result = await window.stackpilotDesktop.selfUpdate(update.needsLogin ? { url: update.zipUrl, zip: true, token } : { url: update.url });
    } catch (error) {
      result = { ok: false, reason: 'failed', message: String(error?.message || error) };
    }
    if (result?.ok) {
      if (typedToken.trim()) { try { localStorage.setItem(UPDATE_TOKEN_KEY, typedToken.trim()); } catch { /* 다음에 다시 묻는다 */ } }
      setStage('restarting');
      return;
    }
    setStage('idle');
    if (result?.reason === 'windows-open') setProblem('열려 있는 기록부 창을 모두 닫은 뒤 다시 눌러 주세요.');
    else if (result?.reason === 'auth') { setAskToken(true); setProblem('이 토큰으로는 받을 수 없습니다. 토큰을 다시 넣거나 "브라우저로 받기"를 눌러 주세요.'); }
    else if (result?.reason === 'unsupported') setProblem('이 환경에서는 자동으로 바꿀 수 없습니다. "브라우저로 받기"를 눌러 주세요.');
    else setProblem(`업데이트하지 못했습니다${result?.message ? ` (${result.message})` : ''}. 지금 버전은 그대로입니다.`);
  };
  const percent = progress?.total ? Math.min(100, Math.round((progress.got / progress.total) * 100)) : null;
  const megabytes = progress ? Math.round(progress.got / 1048576) : 0;
  const working = stage !== 'idle';

  return (
    <div data-update-notice className="fixed bottom-4 right-4 z-[9999] max-w-sm rounded-xl border border-emerald-300 bg-white p-4 shadow-xl">
      <p className="text-sm font-black text-slate-900">새 버전({update.version})이 나왔습니다</p>
      {stage === 'restarting' ? (
        <p className="mt-1 text-xs text-slate-600" data-update-stage="restarting">새 버전으로 바꾸는 중입니다. 프로그램이 잠시 꺼졌다가 다시 켜집니다.</p>
      ) : stage === 'working' ? (
        <div className="mt-2" data-update-stage="working">
          <p className="text-xs text-slate-600">새 버전을 받는 중입니다{percent !== null ? ` · ${percent}%` : megabytes ? ` · ${megabytes}MB` : ''}. 프로그램을 끄지 마세요.</p>
          <div className="mt-2 h-1.5 overflow-hidden rounded bg-slate-200"><div className="h-full bg-emerald-600" style={{ width: `${percent ?? 5}%` }} /></div>
        </div>
      ) : (
        <p className="mt-1 text-xs text-slate-600">
          지금 버전은 {__APP_VERSION__}입니다.
          {canSelfUpdate
            ? ' "지금 업데이트"를 누르면 새 버전을 받아 바꾼 뒤 프로그램이 다시 켜집니다. 저장한 기록은 그대로입니다.'
            : update.needsLogin ? ' 받기를 누르면 브라우저가 열립니다 (깃허브 로그인 필요). 받은 zip 안의 exe로 바꿔 쓰면 됩니다.' : ' 받기를 누르면 새 exe를 내려받습니다.'}
        </p>
      )}
      {problem && !working && <p className="mt-2 text-xs font-bold text-red-600" data-update-problem>{problem}</p>}
      {askToken && !working && (
        <div className="mt-2">
          <p className="text-[11px] text-slate-600">개인용은 깃허브 토큰이 한 번 필요합니다. 넣어 두면 다음부터는 묻지 않습니다.</p>
          <input type="password" name="update-token" value={tokenText} onChange={(event) => setTokenText(event.target.value)} placeholder="GitHub 토큰" className="mt-1 w-full rounded border border-slate-300 px-2 py-1.5 text-xs" />
        </div>
      )}
      {!working && (
        <div className="mt-3 flex flex-wrap justify-end gap-2">
          <button type="button" onClick={() => setUpdate(null)} className="px-3 py-1.5 text-xs font-bold rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50">나중에</button>
          {canSelfUpdate ? (
            <>
              {(askToken || problem) && <button type="button" onClick={openInBrowser} className="px-3 py-1.5 text-xs font-bold rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50">브라우저로 받기</button>}
              <button type="button" onClick={() => runUpdate(tokenText)} className="px-3 py-1.5 text-xs font-bold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700">지금 업데이트</button>
            </>
          ) : (
            <button type="button" onClick={openInBrowser} className="px-3 py-1.5 text-xs font-bold rounded-lg bg-emerald-600 text-white hover:bg-emerald-700">받기</button>
          )}
        </div>
      )}
    </div>
  );
}
