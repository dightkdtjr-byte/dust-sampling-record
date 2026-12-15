import html
I={ 'home':'<path d="M4 11l8-7 8 7v8a1 1 0 0 1-1 1h-4v-6H9v6H5a1 1 0 0 1-1-1z"/>','plus':'<path d="M12 5v14M5 12h14"/>',
'folder':'<path d="M3 7a1 1 0 0 1 1-1h5l2 2h8a1 1 0 0 1 1 1v9a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"/>','doc':'<path d="M7 3h7l4 4v13a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1zM14 3v4h4"/>',
'table':'<path d="M4 5h16v14H4zM4 10h16M10 5v14"/>','gear':'<path d="M4 7h10M18 7h2M4 17h4M12 17h8"/><circle cx="16" cy="7" r="2"/><circle cx="10" cy="17" r="2"/>',
'up':'<path d="M12 16V5M7.5 9.5 12 5l4.5 4.5M5 19h14"/>','check':'<path d="M5 12.5l4.5 4.5L19 7.5"/>','pen':'<path d="M4 20l1-4L16 5l3 3L8 19zM14 7l3 3"/>',
'clip':'<path d="M19 11.5l-7.2 7.2a4.2 4.2 0 0 1-6-6L13 5.500a2.800 2.800 0 0 1 4 4L9.800 16.700a1.400 1.400 0 0 1-2-2L14 8.500"/>','x':'<path d="M6 6l12 12M18 6L6 18"/>',
'eye':'<path d="M2.500 12S6 5.500 12 5.500 21.500 12 21.500 12 18 18.500 12 18.500 2.500 12 2.500 12z"/><circle cx="12" cy="12" r="2.700"/>','down':'<path d="M12 4v11M7.500 10.500 12 15l4.500-4.500M5 19h14"/>',
'grid':'<path d="M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z"/>','list':'<path d="M4 6h16M4 12h16M4 18h16"/>','cols':'<path d="M4 4h16v16H4zM9.300 4v16M14.700 4v16"/>','chev':'<path d="M9 5l7 7-7 7"/>','print':'<path d="M7 8V4h10v4M7 17H5a1 1 0 0 1-1-1v-6a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1h-2M7 14h10v6H7z"/>'}
def i(n,c=''): return f'<svg class="i {c}" viewBox="0 0 24 24">{I[n]}</svg>'
def stage(state,label,val,act=''):
    node={'done':f'<span class="nd done">{i("check")}</span>','now':'<span class="nd now"></span>','wait':'<span class="nd"></span>'}[state]
    return f'<div class="stg {state}">{node}<div class="sl">{label}</div><div class="sv">{val}</div>{("<div class=sa>"+act+"</div>") if act else ""}</div>'
def row(name,res,unit,lim,src,sub=''):
    if res is None:
        r='<span class="emp">미입력</span>'; a='<button class="b tint">입력</button><button class="b tint">파일 첨부</button>'; cls='r todo'
    else:
        r=f'<b>{res}</b>'+(f' <span class="u">{unit}</span>' if unit else ''); a=f'<button class="ib" title="수정">{i("pen")}</button><button class="ib" title="파일 첨부">{i("clip")}</button>'; cls='r'
    s=''
    for k in src:
        s+={'x':f'<span class="src">{i("doc")}엑셀 파일</span>','h':'<span class="src plain">직접 입력</span>','raw':'<span class="src raw">로우데이터</span>'}[k]
    nm=name+(f'<span class="nsub">{sub}</span>' if sub else '')
    return f'<div class="{cls}"><div class="c1">{nm}</div><div class="c2">{r}</div><div class="c3">{lim}</div><div class="c4">{s}</div><div class="c5">{a}</div></div>'
HEAD='<div class="r hd"><div class="c1">항목</div><div class="c2">결과</div><div class="c3">허가배출기준</div><div class="c4">근거</div><div class="c5"></div></div>'
def drop(n,big):
    if big: return f'<div class="dz big">{i("up")}<div><b>{n} 파일을 여기에 끌어 놓으세요</b><span>시료채취기록부, 시험기록부, 로우데이터를 한꺼번에 놓으면 항목별로 자동 분류됩니다</span></div><button class="b">파일 선택</button></div>'
    return f'<div class="dz">{i("up")}<span>파일을 끌어 놓아 추가</span><button class="b ghost">파일 선택</button></div>'
def outlet(n,cls,items,who,rail,rows,big):
    return f'''<section class="o {cls}" data-n="{n}"><div class="oc">
<div class="oh"><span class="onum">{n}</span><span class="oi">{items}</span><span class="who">{who}</span></div>
<div class="rail">{rail}</div><div class="tb">{HEAD}{rows}</div>{drop(n,big)}</div></section>'''
o1=outlet('#1','done','먼지, 염화수소, 황화수소, 암모니아','분석실 PC에서 07:20에 수정',
 stage('done','시료채취기록부','파일 3개')+stage('done','시험기록부','4건 모두 완료')+stage('done','성적서','작성 완료',f'<button class="b pri" data-open>{i("eye")}보기</button><button class="b">{i("down")}엑셀</button>'),
 row('먼지','5.1','mg/Sm³','30(12)',['x'])+row('염화수소','1.2','ppm','10',['h','raw'])+row('황화수소','불검출','','2',['x'])+row('암모니아','0.4','ppm','20',['h']),False)
o2=outlet('#2','now','먼지, 암모니아','현장 노트북에서 06:58에 등록',
 stage('done','시료채취기록부','파일 1개')+stage('now','시험기록부','2건 중 1건 완료')+stage('wait','성적서','암모니아 입력 후 완료','<button class="b" data-open>미리보기</button>'),
 row('먼지','3.8','mg/Sm³','30(12)',['x'])+row('암모니아',None,'','20',[]),True)
o3=outlet('#3','','먼지, 금속화합물','',
 stage('now','시료채취기록부','등록 전')+stage('wait','시험기록부','2건')+stage('wait','성적서','대기'),
 row('먼지',None,'','30(12)',[])+row('금속화합물',None,'','항목별',[], '납, 크롬, 니켈'),True)
CSS=open('style.css',encoding='utf-8').read()
page=f'''<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>LABVAULT 통합 화면 구상</title><style>{CSS}</style></head><body>
<aside class="side"><div class="brand">LABVAULT</div><div class="conn"><i></i>서버 연결됨</div>
<button class="nav">{i("home")}홈</button><button class="nav">{i("plus")}새 측정</button><button class="nav" data-f="1">{i("folder")}폴더</button>
<div class="cap">진행 중</div>
<button class="nav on"><span class="nt">가람산업(주)<small>12월 15일</small></span><span class="seg3"><i class="g"></i><i class="b"></i><i></i></span></button>
<button class="nav"><span class="nt">(주)가나다<small>12월 11일</small></span><span class="seg3"><i class="g"></i><i class="g"></i></span></button>
<button class="nav"><span class="nt">견본산업(주)<small>12월 9일</small></span><span class="seg3"><i class="b"></i><i></i><i></i><i></i></span></button>
<div class="sp"></div><button class="nav">{i("doc")}발급한 성적서</button><button class="nav">{i("table")}항목표</button><button class="nav">{i("gear")}설정</button></aside>
<div class="main"><header class="top"><span class="bc">가람산업(주)<em>{i("chev")}</em><b>2026년 12월 15일 측정</b></span>
<span class="pres"><span class="av a">분</span><span class="av c">현</span><span>PC 2대가 함께 보는 중</span><span class="saved">{i("check")}서버에 자동 저장</span></span></header>
<div class="body"><div class="wrap" id="v1">
<div class="hd1"><div><h1>가람산업(주)</h1><p>2026년 12월 15일 측정</p></div><div class="prog"><div class="pbar"><i class="g"></i><i class="b"></i><i></i></div><span>성적서 3건 중 1건 작성 완료</span></div></div>
<div class="permit"><span class="pdf">PDF</span><div><b>허가증_가람산업.pdf</b><span>배출구 5곳을 인식했습니다. 이번에 측정할 배출구를 선택하세요.</span></div>
<div class="pick"><button class="on">{i("check")}#1</button><button class="on">{i("check")}#2</button><button class="on">{i("check")}#3</button><button>#4</button><button>#5</button></div><button class="b ghost">다시 스캔</button></div>
{o1}{o2}{o3}</div>
<div class="wrap" id="v0"><div class="hd1"><div><h1>새 측정</h1><p>허가증을 등록하면 배출구와 항목, 허가배출기준이 자동으로 채워집니다</p></div></div>
<div class="hero">{i("up")}<b>허가증을 여기에 끌어 놓으세요</b><span>PDF나 사진 모두 됩니다</span><div><button class="b pri">파일 선택</button><button class="b">서버에 있는 허가증 선택</button></div></div>
<ol class="next"><li><b>측정할 배출구 선택</b><span>허가증에서 인식한 배출구 중 이번에 측정할 곳을 고릅니다</span></li><li><b>시료채취기록부와 시험기록부 등록</b><span>파일을 끌어 놓거나 값을 직접 입력하면 바로 계산됩니다</span></li><li><b>성적서 자동 작성</b><span>결과가 모두 입력되면 같은 화면에서 확인하고 내려받습니다</span></li></ol></div>
</div></div>
<aside class="pane"><div class="ph"><div><b>성적서</b><span>가람산업(주) #1</span></div><span class="tag ok">작성 완료</span><button class="ib" data-close>{i("x")}</button></div>
<div class="pf"><label>발급번호<input value="T-2026-0412"></label><label>의뢰문서<input value="대기총량과-1234"></label></div>
<div class="pv"><div class="paper"><h2>시험성적서</h2>
<table><tr><th>발급번호</th><td>T-2026-0412</td><th>의뢰문서</th><td>대기총량과-1234</td></tr><tr><th>시료채취일</th><td>2026.12.15.</td><th>분석기간</th><td>2026.12.15. ~ 12.19.</td></tr><tr><th>의뢰기관</th><td>견본기관</td><th>굴뚝명칭</th><td>가람산업(주) #1</td></tr></table>
<table><tr><th>배출가스 유량<br>(산소보정 전)</th><th>배출가스 유량<br>(산소보정 후)</th><th>실측산소농도</th><th>표준산소농도</th></tr><tr><td>413.3 Sm³/min</td><td>509.7 Sm³/min</td><td>9.9 %</td><td>12 %</td></tr></table>
<table><tr><th>측정항목</th><th>단위</th><th>검출한계</th><th>허가배출기준</th><th>측정결과</th><th>측정분석방법</th></tr><tr><td>먼지</td><td>mg/Sm³</td><td>-</td><td>30(12)</td><td>5.1</td><td>ES 01301.1</td></tr><tr><td>염화수소</td><td>ppm</td><td>0.1</td><td>10</td><td>1.2</td><td>ES 01304.1</td></tr><tr><td>황화수소</td><td>ppm</td><td>0.02</td><td>2</td><td>불검출</td><td>ES 01309.1</td></tr><tr><td>암모니아</td><td>ppm</td><td>0.1</td><td>20</td><td>0.4</td><td>ES 01303.1</td></tr><tr><td colspan="6">- 이하여백 -</td></tr></table></div></div>
<div class="pa"><button class="b pri">{i("down")}엑셀 내려받기</button><button class="b">{i("print")}인쇄</button><button class="b">발급 완료 처리</button></div></aside>
<div id="fv"><div class="wt" id="wt"><b>폴더</b><span class="path">LABVAULT 서버<em>{i("chev")}</em>가람산업(주)<em>{i("chev")}</em>2026-12-15 측정<em>{i("chev")}</em>#1<em>{i("chev")}</em>시험기록부</span>
<span class="vs"><button title="아이콘">{i("grid")}</button><button title="목록">{i("list")}</button><button class="on" title="칸">{i("cols")}</button></span><label class="sz">작게<input type="range" min="12" max="18" value="14" id="sz">크게</label><button class="ib" data-f="0">{i("x")}</button></div>
<div class="frow"><div class="col">{''.join(f'<div class="it{" par" if k==1 else ""}">{i("folder","fo")}{n}</div>' for k,n in enumerate(["견본산업(주)","가람산업(주)","(주)가나다"]))}</div>
<div class="col"><div class="it f">{i("doc","pd")}허가증_가람산업.pdf</div>{''.join(f'<div class="it{" par" if k==0 else ""}">{i("folder","fo")}{n}</div>' for k,n in enumerate(["2026-12-15 측정","2026-09-03 측정","2026-06-11 측정"]))}</div>
<div class="col s">{''.join(f'<div class="it{" par" if k==0 else ""}">{i("folder","fo")}{n}</div>' for k,n in enumerate(["#1","#2","#3"]))}</div>
<div class="col">{''.join(f'<div class="it{" par" if k==1 else ""}">{i("folder","fo")}{n}</div>' for k,n in enumerate(["시료채취기록부","시험기록부","성적서"]))}</div>
<div class="col">{''.join(f'<div class="it f{" on" if k==1 else ""}">{i("doc","xl")}{n}.xlsx</div>' for k,n in enumerate(["먼지","염화수소","황화수소","암모니아"]))}</div>
<div class="prev"><div class="thumb"><b>시험기록부</b><i></i><i></i><i style="width:60%"></i><i></i><i style="width:80%"></i><i></i><i style="width:40%"></i></div><h3>염화수소.xlsx</h3><p>가람산업(주) #1, 2026년 12월 15일</p>
<dl><dt>결과</dt><dd>1.2 ppm<span> 허가배출기준 10</span></dd><dt>근거</dt><dd>직접 입력, 로우데이터 등록</dd><dt>최근 수정</dt><dd>분석실 PC, 07:20</dd></dl>
<div class="pb"><button class="b pri">열기</button><button class="b">엑셀 내려받기</button></div></div></div>
<div class="fb">파일을 폴더에 끌어 놓으면 서버에 등록됩니다</div></div>
<div class="sw"><button data-v="v0">처음 화면</button><button data-v="v1" class="on">진행 중 화면</button></div>
<script>
const $=q=>document.querySelectorAll(q),B=document.body;
addEventListener('click',e=>{{const t=e.target;if(t.closest('[data-open]'))B.classList.add('open');if(t.closest('[data-close]'))B.classList.remove('open');
const f=t.closest('[data-f]');if(f)B.classList.toggle('fv',f.dataset.f==='1');
const v=t.closest('[data-v]');if(v){{B.classList.toggle('v0',v.dataset.v==='v0');B.classList.remove('open');$('[data-v]').forEach(x=>x.classList.toggle('on',x===v))}}
const p=t.closest('.pick button');if(p)p.classList.toggle('on')}});
document.getElementById('sz').addEventListener('input',e=>document.getElementById('fv').style.setProperty('--fz',e.target.value+'px'));
(()=>{{const w=document.getElementById('fv'),t=document.getElementById('wt');let d=null;t.addEventListener('mousedown',e=>{{if(e.target.closest('button,input'))return;d=[e.clientX-w.offsetLeft,e.clientY-w.offsetTop]}});addEventListener('mousemove',e=>{{if(d){{w.style.left=e.clientX-d[0]+'px';w.style.top=Math.max(0,e.clientY-d[1])+'px'}}}});addEventListener('mouseup',()=>d=null)}})();
const clr=()=>$('.o.over').forEach(x=>x.classList.remove('over'));
addEventListener('dragover',e=>{{e.preventDefault();clr();const o=e.target.closest&&e.target.closest('.o');if(o)o.classList.add('over')}});addEventListener('drop',e=>{{e.preventDefault();clr()}});addEventListener('dragleave',e=>{{if(!e.relatedTarget)clr()}});
</script></body></html>'''
open('구상_통합화면.html','w',encoding='utf-8').write(page)
