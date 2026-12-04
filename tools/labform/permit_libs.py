# 허가증 인식에 쓰는 부품을 성적서 프로그램(HTML 한 파일)에서 꺼내 시험기록부에 따로 넣는다.
#   시험기록부는 성적서 자료를 읽지 않고, 허가증 PDF·사진을 스스로 읽는다 (같은 인식 코드를 복사해 씀)
#   꺼내는 것: pdf.js(+worker), tesseract.js(+core·worker·한글/영문 학습 자료), 성적서 핵심 모듈(SGS: 허가서 PDF 파서·물질 마스터),
#             성적서 화면 코드의 OCR 도우미(// ---- OCR … 부터 parsePermitFiles 앞까지)
import re, sys

NEED_IDS = ['sgs-ocr-core', 'sgs-ocr-worker', 'sgs-ocr-kor', 'sgs-ocr-eng']


def blocks(html):
    for m in re.finditer(r'<script([^>]*)>', html):
        j = html.find('</script>', m.end())
        yield m.group(1), html[m.end():j]


# 허가증 31종 대조에서 나온 인식 오류 고침 (시험기록부 사본에만)
PATCHES = [
    # 배출구 묶음 「#A-6∼29」(∼ U+223C)·「#A1～3」·「#A-4 ~ #A-11」: 물결표가 ~ 만 되어 뒤 번호가 잘림
    (r"const m = t.match(/#\s*[A-Za-z]?[\-\s]?\d+(?:\s*~\s*\d+)?/);",
     r"const m = t.match(/#\s*[A-Za-z]?[\-\s]?\d+(?:\s*[~∼～〜]\s*(?:#\s*[A-Za-z]?[\-\s]?)?\d+)?/);",
     '배출구 묶음 물결표'),
]


def extract(path):
    html = open(path, encoding='utf8').read()
    out, plain = [], {}
    pdf = worker = tess = sgs = app = None
    for attr, body in blocks(html):
        idm = re.search(r'id="([^"]+)"', attr)
        if idm and idm.group(1) in NEED_IDS:
            plain[idm.group(1)] = body
        elif '"pdfjs-dist/build/pdf.worker"' in body[:4000] or ('pdfjs-dist/build/pdf.worker' in body and worker is None and 'webpackUniversalModuleDefinition' in body[:2000] and '"pdfjs-dist/build/pdf"' not in body[:4000]):
            worker = body
        elif '"pdfjs-dist/build/pdf"' in body[:4000]:
            pdf = body
        elif body.lstrip().startswith('/*! For license information please see tesseract.min.js'):
            tess = body
        elif body.lstrip().startswith('/* 성적서 관리 핵심 모듈'):
            sgs = body
        elif "// ---- OCR (이미지/스캔 PDF) ----" in body:
            a = body.index("// ---- OCR (이미지/스캔 PDF) ----"); b = body.index('async function parsePermitFiles', a)
            app = body[a:b]
    miss = [n for n, v in [('pdf.js', pdf), ('pdf.worker', worker), ('tesseract', tess), ('SGS', sgs), ('OCR 도우미', app)] if not v] + [i for i in NEED_IDS if i not in plain]
    if miss:
        raise SystemExit(f'permit_libs: 성적서 프로그램에서 못 찾음 {miss}')
    for nm in ('parsePermitPdf', 'parsePermitFromOcr', 'DEFAULT_MASTER', 'matchMaster', 'pickPeriodIndex'):
        if nm not in sgs:
            raise SystemExit(f'permit_libs: SGS 모듈에 {nm} 없음')
    # 시험기록부에 넣는 사본에만 고침 (성적서 파일은 그대로). 못 찾으면 알리기만 하고 그대로 둠
    for old, new, why in PATCHES:
        if old in sgs:
            sgs = sgs.replace(old, new)
        else:
            print(f'permit_libs: 고침 못 함 (원본 코드가 바뀜): {why}')
    js = lambda t: t.replace('</script', '<\\/script')
    out.append('<script>window.SGS_HTML_OCR=true;</script>')
    for b in (pdf, worker, tess, sgs):
        out.append(f'<script>{js(b)}</script>')
    for i in NEED_IDS:
        out.append(f'<script type="text/plain" id="{i}">{plain[i]}</script>')
    # 도우미는 성적서 화면 코드 안의 함수들: 따로 묶어 전역 하나(PermitOCR)로만 내놓는다
    out.append('<script>window.PermitOCR=(function(){\n' + js(app) + '\nreturn { ocrCanvas, renderPdfPage, imageToCanvas };\n})();</script>')
    return '\n'.join(out)


if __name__ == '__main__':
    t = extract(sys.argv[1]); print(f'{len(t) / 1e6:.1f} MB')
