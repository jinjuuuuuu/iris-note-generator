# -*- coding: utf-8 -*-
"""
회의록 -> IRIS 전자연구노트 초안(.docx) 생성기

사용법(명령줄):
  python make_notes.py 회의록1.hwp 회의록2.pdf ... [--out 출력폴더] [--project 과제ID 또는 과제명]
사용법(화면): python app.py

- 입력: .hwp(설치된 한글로 자동 변환), .hwpx, .docx, .pdf, .txt
- 회의록 한 건 = 연구노트 한 건(.docx)
- 과제는 projects.json에 과제명과 과제 참여연구자(모두 TTA) 이름만 저장합니다.
  과제번호·기관·기간·확인자는 IRIS에서 과제를 고르면 자동으로 채워지므로 저장하지 않습니다.
- 회의록마다 과제명·키워드 단어와 참석한 참여연구자를 비교해 가장 가까운 과제를 고릅니다.
  근거가 약하거나 두 과제가 비슷하면 "확인 필요"로 표시합니다.
- 참석자 중 그 과제의 참여연구자는 "과제 참여연구자", 나머지는 모두 "과제 비참여연구자"(소속, 이름)로 적습니다.
- 회의록 원문은 바꾸지 않습니다. "(이하 여백)" 표시만 제거합니다.
- 원문에 없는 항목은 추론하지 않고 "미정"으로 둡니다.
"""
import math
import argparse
import csv
import json
import re
import subprocess
import sys
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

UNSET = "미정"
HWP_TIMEOUT = 90  # 초. 한글 대화상자 등으로 멈추면 이 시간 뒤 중단한다.
BASE = Path(__file__).resolve().parent
CONFIG_PATH = BASE / "config.json"
PROJECTS_PATH = BASE / "projects.json"

# 과제와 무관한 공통 설정(화면 하단 "공통 설정")
DEFAULT_CONFIG = {
    "노트구분": UNSET,        # 과제노트 / 개인노트 (과제를 선택하면 과제노트로 본다)
    "구성정보": "회의록",     # IRIS 구성정보 드롭다운 (확인된 값: 연구내용, 연구데이터, 회의록)
    "키워드": UNSET,
    "첨부파일": UNSET,
}

# "(일시) ..." 형식과 "2. 일    시: ..." 형식을 모두 읽는다
HEADER_LABELS = {
    "목적": r"(?:\d+\.\s*)?(?:\(\s*목\s*적\s*\)|목\s*적\s*[:：])\s*",
    "일시": r"(?:\d+\.\s*)?(?:\(\s*일\s*시\s*\)|일\s*시\s*[:：])\s*",
    "장소": r"(?:\d+\.\s*)?(?:\(\s*장\s*소\s*\)|장\s*소\s*[:：])\s*",
    "참석자": r"(?:\d+\.\s*)?(?:\(\s*참\s*석\s*자\s*\)|참\s*석\s*자\s*[:：])\s*",
}

TTA_KEYS = ["TTA", "한국정보통신기술협회"]
TITLES = [
    "책임연구원", "선임연구원", "수석연구원", "연구원", "수석", "책임", "선임", "전임", "주임", "사원",
    "팀장", "실장", "본부장", "센터장", "부장", "차장", "과장", "대리", "원장", "이사", "상무", "전무",
    "박사", "교수", "PM", "매니저", "프로", "책임매니저",
    "의장", "대표", "부대표", "대표이사", "소장", "사장", "부사장", "회장", "부회장", "CTO", "CEO", "CIO",
    "위원", "위원장", "연구위원", "선임연구위원", "단장", "국장", "처장", "총장", "고문", "연구교수", "부교수",
    "조교수", "사무관", "서기관", "주무관", "변호사", "변리사", "그룹장", "파트장", "PL",
]
NAME_RE = re.compile(r"[가-힣ㄱ-ㅎㅏ-ㅣA-Za-z]{2,4}")
END_MARK_RE = re.compile(r"\(\s*이하\s*여백\s*\)")


# ---------- 설정과 과제 저장소 ----------

def load_config(path: Path = CONFIG_PATH):
    if not path.exists():
        path.write_text(json.dumps(DEFAULT_CONFIG, ensure_ascii=False, indent=2), encoding="utf-8")
    cfg = dict(DEFAULT_CONFIG)
    cfg.update(json.loads(path.read_text(encoding="utf-8")))
    return cfg


def _dedupe(seq):
    seen, out = set(), []
    for x in seq:
        if x and x not in seen:
            seen.add(x)
            out.append(x)
    return out


def parse_members(text):
    """과제 참여연구자 이름. 줄바꿈이나 쉼표로 구분한다. '홍길동 책임'처럼 직위를 붙여도 이름만 쓴다.
    영문 이름은 'John Smith 책임'처럼 적으면 'John Smith'를 이름으로 쓴다."""
    names = []
    for chunk in re.split(r"[\n,，、/]", text or ""):
        toks = chunk.split()
        if not toks:
            continue
        if LATIN_WORD.fullmatch(toks[0]):
            latin = []
            for t in toks:
                if LATIN_WORD.fullmatch(t) and t not in TITLES:
                    latin.append(t)
                else:
                    break
            names.append(" ".join(latin) or toks[0])
        else:
            names.append(toks[0])
    return _dedupe(names)


def _normalize_project(p):
    """이전 버전(연구개발과제명/participants 등) 항목도 과제명 + 참여연구자 이름으로 읽는다."""
    name = (p.get("name") or p.get("연구개발과제명") or p.get("과제명") or "").strip()
    members = p.get("members")
    if members is None:
        members = [m.get("name", "") for m in p.get("participants", []) if isinstance(m, dict)]
    return {
        "id": p.get("id") or new_project_id(),
        "name": name if name and name != UNSET else "(과제명 없음)",
        "members": _dedupe(m.strip() for m in members if m and m.strip()),
        "keywords": (p.get("keywords") or "").strip(),
    }


def load_projects():
    """과제 목록. 반환: {"items": [{id, name, members, keywords}]}"""
    if not PROJECTS_PATH.exists():
        return {"items": []}
    data = json.loads(PROJECTS_PATH.read_text(encoding="utf-8"))
    return {"items": [_normalize_project(p) for p in data.get("items", [])]}


def save_projects(data):
    items = [_normalize_project(p) for p in data.get("items", [])]
    PROJECTS_PATH.write_text(json.dumps({"items": items}, ensure_ascii=False, indent=2), encoding="utf-8")


def new_project_id():
    return "p" + uuid.uuid4().hex[:8]


def find_project(data, key):
    """과제 ID 또는 과제명으로 찾는다."""
    for p in data["items"]:
        if key in (p["id"], p["name"]):
            return p
    return None


# ---------- 회의록 -> 과제 판정 ----------

# 과제명에 흔히 들어가 과제를 가르지 못하는 단어
GENERIC_TERMS = {
    "기술", "개발", "기반", "핵심", "연구", "방안", "구축", "실증", "서비스", "솔루션", "시스템",
    "관련", "논의", "회의", "과제", "분야", "지원", "사업", "위한", "통한", "고도화", "활용", "및",
    "기술개발", "연구개발", "검토", "협의", "추진",
}
# 과제명에 있어도 여러 회의에 두루 나오는 단어: 근거로는 약하게만 친다
WEAK_TERMS = {"플랫폼", "네트워크", "인프라", "도시", "데이터", "표준", "시험", "지능형", "통합", "스마트", "인공지능",
              "모델", "검증", "국제", "학습", "오픈", "툴", "개방형", "기반"}
WEAK_WEIGHT = 0.3
KEYWORD_WEIGHT = 1.2  # 사용자가 직접 적은 키워드
TERM_STRENGTH = 0.6   # 과제를 가리키는 단어 하나가 제목에 있을 때의 근거 크기
BODY_FACTOR = 0.35    # 제목·목적이 아니라 본문에만 나온 단어는 덜 친다
MATCH_MIN = 0.40      # 이보다 낮으면 근거 부족 -> 과제를 정하지 않고 확인 필요
                      # (제목 단어 하나면 넘고, 본문에만 있는 단어로는 넘지 않는 값)
MATCH_RATIO = 0.70    # 2위 점수가 1위의 70% 이상이면 확인 필요
JOSA_RE = re.compile(r"(을|를|의|에|과|와|으로|로)$")


def _squash(text):
    return re.sub(r"\s+", "", text or "").lower()


def project_terms(p):
    """과제를 가리키는 단어: 과제명의 단어 + 사용자가 적은 키워드(쉼표 구분)."""
    terms = {}
    for w in re.findall(r"[가-힣]+|[A-Za-z][A-Za-z0-9\-]*", p["name"]):
        if re.fullmatch(r"[가-힣]{3,}", w):
            w = JOSA_RE.sub("", w)  # '학습을' -> '학습'
        lw = w.lower()
        if w in GENERIC_TERMS:
            continue
        if re.fullmatch(r"[가-힣]+", w) and len(w) < 2:
            continue
        if not re.fullmatch(r"[가-힣]+", w) and len(w) < 3:
            continue  # AI, IoT 같은 짧은 영어는 거의 모든 회의록에 나와 과제를 가르지 못한다
        terms[lw] = WEAK_WEIGHT if w in WEAK_TERMS else 1.0
    # '도시'처럼 다른 단어('지능도시') 안에 들어 있는 단어는 두 번 세지 않는다
    terms = {k: v for k, v in terms.items() if not any(k != o and k in o for o in terms)}
    for k in re.split(r"[,，\n]", p.get("keywords", "")):
        k = _squash(k)
        if k:
            terms[k] = KEYWORD_WEIGHT  # 사용자가 직접 적은 키워드는 더 무겁게 본다
    return terms


def match_projects(projects, title, head, lines, people):
    """회의록이 어느 과제와 가까운지 점수를 매긴다.
    단어 점수: 과제를 가리키는 단어가 나올 때마다 근거를 쌓는다(1 - Π(1 - 근거)).
      과제를 가리키는 단어 하나가 회의록 제목에 있으면 그것만으로 과제를 정할 수 있고(약 0.6),
      본문에만 있거나 여러 과제에 공통인 단어, 흔한 단어는 근거가 작다.
    점수 = 단어 점수 x (0.75 + 0.25 x 참여연구자 참석 비율)  (0~1)
    같은 TTA 직원이 여러 과제 회의에 두루 참석하므로, 이름만으로는 과제를 정하지 않는다.
    이름은 단어 근거가 있을 때 과제끼리 가르는 데만 쓴다.
    반환: {status: 자동|확인 필요|과제 없음, project, reason, candidates}"""
    if not projects:
        return {"status": "과제 없음", "project": None,
                "reason": "과제 관리 탭에 저장된 과제가 없습니다.", "candidates": []}

    head_text = _squash(title + " " + head.get("목적", ""))
    body_text = _squash(" ".join(lines))
    terms = {p["id"]: project_terms(p) for p in projects}
    df = {}
    for t in terms.values():
        for k in t:
            df[k] = df.get(k, 0) + 1
    att = {name_key(x["name"]) for x in people if x["tta"] or not x["org"]}  # TTA이거나 소속이 안 적힌 사람
    cands = []
    for p in projects:
        t = terms[p["id"]]
        hits = {}
        for k, base in t.items():
            if k in head_text:
                hits[k] = base
            elif k in body_text:
                hits[k] = base * BODY_FACTOR
        # '피지컬'과 '피지컬ai'처럼 겹치는 단어는 긴 쪽만 센다
        found = [k for k in hits if not any(k != o and k in o for o in hits)]
        miss = 1.0
        for k in found:
            c = min(0.9, TERM_STRENGTH * hits[k] / df[k])  # 여러 과제에 같이 있는 단어는 덜 친다
            miss *= 1 - c
        text_score = 1 - miss
        if _squash(p["name"]) and _squash(p["name"]) in body_text:
            text_score = 1.0  # 회의록에 과제명이 그대로 적혀 있음
        names = [m for m in p["members"] if name_key(m) in att]
        name_score = min(1.0, len(names) / max(len(att), 1)) if att else 0.0
        score = round(text_score * (0.75 + 0.25 * name_score), 3)
        cands.append({"id": p["id"], "name": p["name"], "score": score,
                      "terms": found, "names": names})
    cands.sort(key=lambda c: c["score"], reverse=True)

    best = cands[0]
    second = cands[1]["score"] if len(cands) > 1 else 0.0
    why = []
    if best["terms"]:
        why.append("단어 일치: " + ", ".join(best["terms"]))
    if best["names"]:
        why.append("참석한 참여연구자: " + ", ".join(best["names"]))
    why = " / ".join(why) or "일치하는 단어나 참여연구자가 없음"
    project = next(p for p in projects if p["id"] == best["id"])
    if best["score"] < MATCH_MIN:
        return {"status": "확인 필요", "project": None, "candidates": cands,
                "reason": f"근거가 약해 과제를 정하지 않았습니다 (가장 가까운 과제: {best['name']}, 점수 {best['score']:.2f}; {why})"}
    if second >= best["score"] * MATCH_RATIO:
        return {"status": "확인 필요", "project": project, "candidates": cands,
                "reason": f"두 과제 점수가 비슷합니다 ({cands[0]['name']} {best['score']:.2f} / "
                          f"{cands[1]['name']} {second:.2f}; {why})"}
    return {"status": "자동", "project": project, "candidates": cands,
            "reason": f"점수 {best['score']:.2f}; {why}"}


def manual_match(project, projects=None):
    """화면에서 사용자가 과제를 직접 고른 경우."""
    if project is None:
        return {"status": "과제 없음", "project": None, "reason": "사용자가 '과제 없음'을 골랐습니다.", "candidates": []}
    return {"status": "직접 선택", "project": project, "reason": "사용자가 직접 골랐습니다.", "candidates": []}



# ---------- .hwp 변환 (설치된 한글 COM 사용) ----------

def _hwp_object():
    """한글 COM 객체. gencache(EnsureDispatch)는 캐시가 깨지면 'CLSIDToClassMap' 오류로 실패하므로
    캐시를 쓰지 않는 동적 연결을 쓴다."""
    from win32com.client import dynamic
    return dynamic.Dispatch("HWPFrame.HwpObject")


def _hwp_convert_worker(src, dst):
    """별도 프로세스에서 실행된다. 한글로 열어 hwpx로 저장한다."""
    hwp = _hwp_object()
    try:
        try:
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModuleExample")
        except Exception:
            pass  # 보안 모듈 등록 실패 시에도 열기는 시도
        hwp.XHwpWindows.Item(0).Visible = False
        if not hwp.Open(src, "HWP", "forceopen:true"):
            raise RuntimeError("한글에서 파일을 열지 못했습니다.")
        if not hwp.SaveAs(dst, "HWPX", ""):
            raise RuntimeError("한글에서 hwpx로 저장하지 못했습니다.")
    finally:
        try:
            hwp.Quit()
        except Exception:
            pass


def _windowless_hwp_pids():
    """화면에 창이 없는 한글(Hwp.exe) 프로세스 번호. 사용자가 열어 둔 한글 창은 창이 있으므로 들어가지 않는다."""
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-Process Hwp -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | "
             "ForEach-Object { $_.Id }"],
            capture_output=True, text=True, timeout=20)
        return {int(x) for x in out.stdout.split() if x.strip().isdigit()}
    except Exception:
        return set()


def _run_hwp_worker(args, before):
    """한글 작업을 별도 프로세스로 돌린다. 시간이 넘으면 이번 작업이 띄운 숨은 한글만 닫는다
    (남겨 두면 다음 변환이 계속 멈춘다)."""
    try:
        return subprocess.run(
            [sys.executable, str(Path(__file__).resolve())] + args,
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=HWP_TIMEOUT,
        )
    except subprocess.TimeoutExpired:
        for pid in _windowless_hwp_pids() - before:
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
        raise


def read_hwp_lines(path: Path):
    tmp = Path(tempfile.mkdtemp(prefix="hwp2hwpx_"))
    dst = tmp / (path.stem + ".hwpx")
    before = _windowless_hwp_pids()
    try:
        try:
            proc = _run_hwp_worker(["--hwp2hwpx", str(path.resolve()), str(dst)], before)
        except subprocess.TimeoutExpired:
            raise ValueError(
                f"한글 변환이 {HWP_TIMEOUT}초 안에 끝나지 않았습니다. "
                "열려 있는 한글 대화상자를 닫거나 한글을 다시 실행한 뒤 재시도하세요."
            )
        if proc.returncode != 0 or not dst.exists():
            detail = proc.stderr.strip() or "한글 설치 여부를 확인하세요."
            raise ValueError(f".hwp 변환 실패: {detail}")
        return read_lines(dst)
    finally:
        for f in tmp.glob("*"):
            f.unlink(missing_ok=True)
        tmp.rmdir()


# ---------- 파일 읽기 ----------

def _localname(tag):
    return tag.split("}")[-1]


def _para_text(p):
    out = []

    def rec(e):
        for c in e:
            name = _localname(c.tag)
            if name == "p":
                continue  # 중첩 문단은 따로 처리
            if name == "t" and c.text:
                out.append(c.text)
            rec(c)

    rec(p)
    return "".join(out).strip()


def _xml_lines(data: bytes):
    root = ET.fromstring(data)
    for el in root.iter():
        if _localname(el.tag) == "p":
            t = _para_text(el)
            if t:
                yield t


def _natural_key(name):
    m = re.search(r"(\d+)", name)
    return int(m.group(1)) if m else 0


def read_lines(path: Path):
    ext = path.suffix.lower()
    lines = []
    if ext == ".hwpx":
        with zipfile.ZipFile(path) as z:
            sections = sorted(
                (n for n in z.namelist() if re.match(r"Contents/section\d+\.xml$", n)),
                key=_natural_key,
            )
            for s in sections:
                lines += list(_xml_lines(z.read(s)))
    elif ext == ".docx":
        with zipfile.ZipFile(path) as z:
            lines = list(_xml_lines(z.read("word/document.xml")))
    elif ext == ".pdf":
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        for page in reader.pages:
            for l in (page.extract_text() or "").splitlines():
                lines.append(l.strip())
    elif ext == ".txt":
        lines = path.read_text(encoding="utf-8").splitlines()
    elif ext == ".hwp":
        lines = read_hwp_lines(path)
    else:
        raise ValueError(f"지원하지 않는 형식: {ext}")
    cleaned = []
    for l in lines:
        l = END_MARK_RE.sub("", l).strip()  # "(이하 여백)" 제거
        if l:
            cleaned.append(l)
    return cleaned


# ---------- 회의록 해석 (추론 없이 라벨만 찾기) ----------

def pick_title(lines, path: Path):
    for l in lines:
        if "회의록" in l and len(l) <= 80:
            return l
    return path.stem


def extract_header(lines):
    found = {}
    for key, pat in HEADER_LABELS.items():
        value = UNSET
        for i, l in enumerate(lines):
            m = re.match(pat, l)
            if not m:
                continue
            rest = l[m.end():].strip()
            if rest:
                value = rest
            elif i + 1 < len(lines):
                value = lines[i + 1].strip()
            break
        found[key] = value
    return found


def find_attendee_text(lines):
    """(참석자) 라벨 아래의 텍스트를 모은다. 다음 항목 머리글을 만나면 멈춘다."""
    stop = re.compile(r"^(\(|□|\[|※|ㅇ|-|•|\d+\.|[가-하]\.)")
    for i, l in enumerate(lines):
        m = re.match(r"(?:\d+\.\s*)?\(?\s*참\s*석\s*자\s*\)?\s*[:：]?\s*(.*)$", l)
        if not m:
            continue
        parts = [m.group(1).strip()] if m.group(1).strip() else []
        for nxt in lines[i + 1:i + 8]:
            if stop.match(nxt):
                break
            parts.append(nxt)
        return "\n".join(p for p in parts if p)
    return ""


LATIN_WORD = re.compile(r"[A-Za-z][A-Za-z.'\-]*")


def _bracket_person(raw):
    """<소속> 묶음 안의 한 사람. 반환: (이름, 직위) 또는 None.
    - 한글: 첫 단어(2~4자)가 이름, 나머지는 모두 직위  예) 홍길동 기술총괄 CEO
    - 영문: 직위 단어가 나오기 전까지의 영문 단어들이 이름  예) John Michael Smith / Jane Doe 박사"""
    toks = raw.split()
    if not toks:
        return None
    if re.fullmatch(r"[가-힣]{2,4}", toks[0]) and toks[0] not in TITLES:
        return toks[0], " ".join(toks[1:])
    name = []
    for t in toks:
        if LATIN_WORD.fullmatch(t) and t not in TITLES:
            name.append(t)
        else:
            break
    rest = toks[len(name):]
    if any(re.fullmatch(r"[가-힣]{2,4}", t) and t not in TITLES for t in rest):
        return None  # 'KETI 김철수'처럼 영문이 소속인 경우는 기존 방식으로 읽는다
    if name:
        return " ".join(name), " ".join(rest)
    return None


def name_key(name):
    """이름 비교용: 띄어쓰기와 영문 대소문자를 무시한다."""
    return re.sub(r"\s+", "", name or "").lower()


def parse_attendees(text):
    """참석자 목록을 읽는다. 두 가지 형식을 지원한다.
    1) <소속> 이름 직위, 이름 직위   (소속 묶음)
    2) 소속 이름 직위, 이름 직위     (소속을 한 번 적으면 뒤 사람에게 이어진다)
    반환: (사람 목록, 명단이 줄여져 있는지)."""
    incomplete = bool(re.search(r"외\s*\d+\s*명", text))
    people = []
    group_org = ""
    last_org = ""
    for line in text.splitlines():
        line = re.sub(r"(외|총)\s*\d+\s*명", "", line).strip(" -:")
        if not line:
            continue
        m = re.match(r"^<([^>]+)>\s*(.*)$", line)
        bracket = bool(m)
        if m:
            group_org = m.group(1).strip()
            last_org = group_org
            line = m.group(2)
        for raw in re.split(r"[,，、·]", line):
            if bracket:
                bp = _bracket_person(raw)
                if bp:
                    org = group_org
                    is_tta = any(k.lower() in org.lower() for k in TTA_KEYS)
                    people.append({"org": org, "name": bp[0], "title": bp[1], "tta": is_tta,
                                   "inherited": False})
                    continue
            toks = raw.split()
            if not toks or len(toks) > 6:
                continue
            title = ""
            if toks[-1] in TITLES or (bracket and len(toks) == 2):
                title = toks.pop()  # <소속> 묶음 안의 두 단어는 항상 '이름 직위'
            if not toks:
                continue
            name = toks.pop()
            if not NAME_RE.fullmatch(name):
                continue
            org = " ".join(toks)
            inherited = False
            if not org:
                if bracket:
                    org = group_org
                elif last_org:
                    org = last_org  # 소속은 앞 항목에서만 이어받는다(사용자 확인 규칙)
                    inherited = True
            else:
                last_org = org
            is_tta = any(k.lower() in org.lower() for k in TTA_KEYS)
            people.append({"org": org, "name": name, "title": title, "tta": is_tta, "inherited": inherited})
    return people, incomplete


def safe_name(text, limit=60):
    return re.sub(r'[\\/:*?"<>|]', "_", text)[:limit].strip() or "노트"


# ---------- 연구노트 데이터 조립 ----------

def load_supplement(path):
    """보완 자료 파일을 읽는다. 한 줄에 '항목 | 내용 | 출처'. 반환: [{항목, 내용, 출처}]."""
    if not path:
        return []
    return parse_supplement_text(Path(path).read_text(encoding="utf-8"))


def parse_supplement_text(text):
    """화면에서 입력한 보완 정보도 같은 형식으로 읽는다."""
    items = []
    for raw in (text or "").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split("|")]
        if len(parts) < 2:
            continue
        items.append({
            "항목": parts[0],
            "내용": parts[1],
            "출처": parts[2] if len(parts) > 2 else "출처 미기재",
        })
    return items


def read_attendees(lines):
    """회의록의 참석자 목록. 반환: (사람 목록(이름 중복 제거), 명단이 줄여져 있는지, 원문 표시용 문자열, 인원 확인 메모)"""
    att_text = find_attendee_text(lines)
    people, incomplete = parse_attendees(att_text)
    uniq, seen = [], set()
    for p in people:
        if name_key(p["name"]) not in seen:
            seen.add(name_key(p["name"]))
            uniq.append(p)
    count_note = ""
    m_total = re.search(r"총\s*(\d+)\s*명", att_text)
    if m_total and not incomplete and int(m_total.group(1)) != len(uniq):
        count_note = (f"회의록에는 '총 {m_total.group(1)}명'으로 적혀 있고, 이름을 읽은 사람은 {len(uniq)}명입니다. "
                      "참석자 명단을 확인하세요.")
    return uniq, incomplete, " / ".join(att_text.splitlines()), count_note


def split_attendees(people, project):
    """참석자를 과제 참여연구자와 비참여연구자로 나눈다.
    과제에 저장된 이름(모두 TTA)과 같은 사람이 참여연구자다. 단, 회의록에 TTA가 아닌 소속이 적혀 있으면
    동명이인으로 보고 비참여연구자로 둔다. 나머지는 모두 비참여연구자(소속, 이름)."""
    member_names = {name_key(m) for m in project["members"]} if project else set()
    members, nonmembers = [], []
    for p in people:
        if name_key(p["name"]) in member_names and (p["tta"] or not p["org"]):
            members.append({"name": p["name"], "org": "TTA", "title": p["title"]})
        else:
            nonmembers.append({"name": p["name"], "org": p["org"] or UNSET, "title": p["title"],
                               "tta": p["tta"]})
    return members, nonmembers


def collect_note(title, head, lines, cfg, match=None, supplement=None):
    """연구노트 한 건의 모든 항목을 모은다. 미리보기와 docx 작성에 같이 쓴다.
    match: match_projects() 또는 manual_match() 결과."""
    match = match or {"status": "과제 없음", "project": None, "reason": "", "candidates": []}
    project = match["project"]
    people, incomplete, att_display, count_note = read_attendees(lines)
    members, nonmembers = split_attendees(people, project)

    kind = cfg["노트구분"] if cfg["노트구분"] != UNSET else ("과제노트" if project else UNSET)
    field = {"노트구분": kind, "구성정보": cfg["구성정보"], "키워드": cfg["키워드"], "첨부파일": cfg["첨부파일"]}

    idx = next((i for i, l in enumerate(lines) if "주요 회의 내용" in l), None)
    body = lines[idx + 1:] if idx is not None else lines

    unset = sum(1 for v in field.values() if v == UNSET)
    unset += sum(1 for v in head.values() if v == UNSET)
    unset += sum(1 for p in nonmembers if p["org"] == UNSET)
    if not project:
        unset += 1

    return {
        "title": title,
        "head": head,
        "field": field,
        "project": project,
        "match": match,
        "members": members,
        "nonmembers": nonmembers,
        "people_count": len(people),
        "incomplete": incomplete,
        "att_display": att_display or head["참석자"],
        "count_note": count_note,
        "body": body,
        "supplement": list(supplement or []),
        "unset": unset,
    }


def _kind_text(kind):
    if kind == "과제노트":
        return "■ 과제노트   □ 개인노트"
    if kind == "개인노트":
        return "□ 과제노트   ■ 개인노트"
    return UNSET


def project_line(d):
    m = d["match"]
    if d["project"]:
        tag = "" if m["status"] in ("자동", "직접 선택") else " [확인 필요]"
        return d["project"]["name"] + tag
    return UNSET + " [확인 필요]"


def attendee_notes(d):
    """참여자 표 아래에 붙일 확인 메모."""
    notes = []
    if not d["project"]:
        notes.append("과제가 정해지지 않아 참석자를 모두 비참여연구자로 적었습니다. 과제를 고르면 다시 나눕니다.")
    tta_non = [p["name"] for p in d["nonmembers"] if p.get("tta")]
    if d["project"] and tta_non:
        notes.append("TTA 소속이지만 이 과제의 참여연구자 목록에 없는 사람: " + ", ".join(tta_non))
    if d["people_count"] == 0:
        notes.append("회의록에서 참석자 명단을 읽지 못했습니다. 회의 정보의 참석자 원문을 확인하세요.")
    if d["incomplete"]:
        notes.append("참석자 명단이 '외 N명'으로 줄여져 있어 전체 명단이 아닙니다.")
    if d["count_note"]:
        notes.append("참석자 수 확인: " + d["count_note"])
    return notes


def preview_text(d):
    """화면 미리보기용 평문. Word 파일과 같은 순서다."""
    f = d["field"]
    members = "\n".join(f"- {m['name']} {m['title']}".rstrip() + " (TTA)" for m in d["members"]) or "- 없음"
    nonm = "\n".join(f"- {p['org']} {p['name']} {p['title']}".rstrip() for p in d["nonmembers"]) or "- 없음"
    notes = "\n".join("※ " + n for n in attendee_notes(d))
    sup = "\n".join(f"- {s['항목']}: {s['내용']} (출처: {s['출처']})" for s in d["supplement"]) or "- 없음"
    return f"""[과제]
연구개발과제명: {project_line(d)}
판정: {d['match']['status']} - {d['match']['reason']}
(과제번호·연구개발기관·기간·확인자는 IRIS에서 과제를 고르면 자동으로 채워집니다)

[연구노트 정보]
연구노트구분: {_kind_text(f['노트구분'])}
연구노트명: {d['title']}

[연구노트 참여자]
과제 참여연구자 (IRIS '과제참여연구자검색'에서 선택)
{members}
과제 비참여연구자 (소속 / 이름)
{nonm}
{notes}

[연구노트 내용]
제목: {d['title']}
구성정보: {f['구성정보']}
키워드: {f['키워드']}
첨부파일: {f['첨부파일']}

[회의 정보]
회의일시: {d['head']['일시']}
장소: {d['head']['장소']}
목적: {d['head']['목적']}
참석자: {d['att_display']}

[보완 정보]
{sup}

[주요 회의 내용]
""" + "\n".join(d["body"])


def build_docx(out_path: Path, d):
    """IRIS에 옮겨 적을 항목만 담는다. IRIS가 자동으로 채우는 칸(과제번호·기관·기간·확인자)은 뺐다."""
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2.0)
        s.top_margin = s.bottom_margin = Cm(1.8)
    normal = doc.styles["Normal"]
    normal.font.name = "맑은 고딕"
    normal.font.size = Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")

    def para(text, size=10, bold=False, align=None, indent=0.0, space_after=3):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.left_indent = Cm(indent)
        if align is not None:
            p.alignment = align
        return p

    def section(title):
        para(title, size=11, bold=True, space_after=4).paragraph_format.space_before = Pt(10)

    def kv_table(rows):
        t = doc.add_table(rows=0, cols=2)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for k, v in rows:
            cells = t.add_row().cells
            cells[0].width = Cm(4.2)
            cells[1].width = Cm(12.8)
            cells[0].text = ""
            cells[1].text = ""
            r0 = cells[0].paragraphs[0].add_run(k)
            r0.bold = True
            r0.font.size = Pt(9.5)
            cells[1].paragraphs[0].add_run(v).font.size = Pt(9.5)
        return t

    def grid_table(headers, rows):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        for c, h in zip(t.rows[0].cells, headers):
            c.text = ""
            r = c.paragraphs[0].add_run(h)
            r.bold = True
            r.font.size = Pt(9.5)
        for row in rows:
            cells = t.add_row().cells
            for c, v in zip(cells, row):
                c.text = ""
                c.paragraphs[0].add_run(v).font.size = Pt(9.5)
        return t

    f = d["field"]
    para("연구노트", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    para("IRIS 전자연구노트 입력 초안", size=9, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    section("1. 과제")
    kv_table([
        ("연구개발과제명", project_line(d)),
        ("과제 판정", f"{d['match']['status']} - {d['match']['reason']}"),
    ])
    para("※ 연구개발과제번호·연구개발기관·연구개발기간·확인자는 IRIS에서 과제를 고르면 자동으로 채워집니다.",
         size=9, space_after=1)

    section("2. 연구노트 정보")
    kv_table([
        ("연구노트구분", _kind_text(f["노트구분"])),
        ("연구노트명", d["title"]),
    ])

    section("3. 연구노트 참여자")
    para("과제 참여연구자 (IRIS '과제참여연구자검색'에서 선택)", size=10, bold=True, space_after=2)
    rows = [[str(i), m["org"], m["name"], m["title"] or "-"] for i, m in enumerate(d["members"], 1)]
    grid_table(["순번", "소속", "연구자명", "직위(회의록)"], rows or [["-", "-", "없음", "-"]])
    para("과제 비참여연구자", size=10, bold=True, space_after=2).paragraph_format.space_before = Pt(6)
    rows = [[str(i), p["org"], p["name"], p["title"] or "-"] for i, p in enumerate(d["nonmembers"], 1)]
    grid_table(["순번", "소속", "연구자명", "직위(회의록)"], rows or [["-", "-", "없음", "-"]])
    for n in attendee_notes(d):
        para("※ " + n, size=9, space_after=1)

    section("4. 연구노트 내용")
    kv_table([
        ("제목", d["title"]),
        ("구성정보", f["구성정보"]),
        ("키워드", f["키워드"]),
        ("첨부파일", f["첨부파일"]),
    ])

    para("회의 정보 (회의록 원문에서 추출)", size=10, bold=True, space_after=2).paragraph_format.space_before = Pt(8)
    kv_table([
        ("회의일시", d["head"]["일시"]),
        ("장소", d["head"]["장소"]),
        ("목적", d["head"]["목적"]),
        ("참석자", d["att_display"]),
    ])

    if d["supplement"]:
        para("보완 정보 (회의록 외 출처 자료)", size=10, bold=True, space_after=2).paragraph_format.space_before = Pt(8)
        grid_table(["항목", "내용", "출처"],
                   [[s["항목"], s["내용"], s["출처"]] for s in d["supplement"]])

    section("주요 회의 내용 (회의록 원문)")
    for l in d["body"]:
        if l.startswith("□"):
            para(l, size=11, bold=True, space_after=4).paragraph_format.space_before = Pt(8)
        elif l.startswith("ㅇ"):
            para(l, size=10.5, bold=True, indent=0.2, space_after=3).paragraph_format.space_before = Pt(4)
        elif l.startswith("-") or l.startswith("·"):
            para(l, size=10.5, indent=0.8, space_after=2)
        else:
            para(l, size=10.5, indent=0.4, space_after=2)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


def _docx2pdf_worker(src, dst):
    hwp = _hwp_object()
    try:
        try:
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModuleExample")
        except Exception:
            pass
        hwp.XHwpWindows.Item(0).Visible = False
        if not hwp.Open(src, "", "forceopen:true"):
            raise RuntimeError("한글에서 Word 파일을 열지 못했습니다.")
        if not hwp.SaveAs(dst, "PDF", ""):
            raise RuntimeError("한글에서 PDF로 저장하지 못했습니다.")
    finally:
        try:
            hwp.Quit()
        except Exception:
            pass


def docx_to_pdf(docx_path: Path) -> Path:
    """Word 파일을 PDF로 저장한다(IRIS 첨부용). 한글 COM을 별도 프로세스에서 시간 제한으로 실행한다."""
    dst = docx_path.with_suffix(".pdf")
    before = _windowless_hwp_pids()
    try:
        proc = _run_hwp_worker(["--docx2pdf", str(docx_path.resolve()), str(dst.resolve())], before)
    except subprocess.TimeoutExpired:
        raise ValueError("PDF 변환이 제한 시간 안에 끝나지 않았습니다. 한글 대화상자를 닫고 다시 시도하세요.")
    if proc.returncode != 0 or not dst.exists():
        raise ValueError("PDF 변환 실패: " + (proc.stderr.strip() or "한글 설치 여부를 확인하세요."))
    return dst


def make_note(title, head, lines, cfg, projects, choice="auto", supplement=None):
    """choice: "auto"(자동 판정) / "none"(과제 없음) / 과제 ID(직접 선택)."""
    if choice == "none":
        match = manual_match(None)
    elif choice and choice != "auto":
        p = next((x for x in projects if x["id"] == choice), None)
        if p is None:
            choice = "auto"  # 지워진 과제를 골라 두었던 경우 자동 판정으로 돌아간다
        else:
            match = manual_match(p)
    if choice == "auto":
        people, _, _, _ = read_attendees(lines)
        match = match_projects(projects, title, head, lines, people)
    return collect_note(title, head, lines, cfg, match, supplement)


def process_file(path: Path, cfg, projects, choice="auto", supplement=None):
    lines = read_lines(path)
    if not lines:
        raise ValueError("본문을 읽지 못했습니다(빈 파일이거나 이미지 기반 PDF).")
    title = pick_title(lines, path)
    head = extract_header(lines)
    return make_note(title, head, lines, cfg, projects, choice, supplement)


INDEX_HEADER = ["번호", "원본파일", "노트제목", "회의일시", "과제", "과제 판정", "판정 근거",
                "참여연구자", "비참여연구자", "미정항목수", "출력파일", "비고"]


def index_row(i, src_name, d, out_name, note=""):
    return [i, src_name, d["title"], d["head"]["일시"],
            d["project"]["name"] if d["project"] else UNSET, d["match"]["status"], d["match"]["reason"],
            ", ".join(m["name"] for m in d["members"]),
            ", ".join(f"{p['org']} {p['name']}" for p in d["nonmembers"]),
            d["unset"], out_name, note]


def main(argv=None):
    ap = argparse.ArgumentParser(description="회의록 -> 연구노트 초안(.docx)")
    ap.add_argument("files", nargs="+", help="회의록 파일들")
    ap.add_argument("--out", default="연구노트_출력", help="출력 폴더")
    ap.add_argument("--project", default="", help="과제 ID 또는 과제명 (비우면 회의록마다 자동 판정)")
    ap.add_argument("--supplement", default="", help="보완 자료 파일 (항목 | 내용 | 출처)")
    ap.add_argument("--pdf", action="store_true", help="IRIS 첨부용 PDF도 함께 만든다(한글 필요)")
    args = ap.parse_args(argv)

    cfg = load_config()
    data = load_projects()
    choice = "auto"
    if args.project:
        p = find_project(data, args.project)
        if p is None:
            sys.exit(f"과제를 찾지 못했습니다: {args.project}")
        choice = p["id"]
    supplement = load_supplement(args.supplement)

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    rows = []
    for i, f in enumerate(args.files, 1):
        path = Path(f)
        try:
            d = process_file(path, cfg, data["items"], choice, supplement)
            name = f"{i:02d}_{safe_name(d['title'])}.docx"
            build_docx(out / name, d)
            if args.pdf:
                docx_to_pdf(out / name)
            rows.append(index_row(i, path.name, d, name))
            print(f"[{i:02d}] OK  {path.name} -> {name} (과제: {project_line(d)}, 미정 {d['unset']}개)")
        except Exception as e:
            rows.append([i, path.name] + [""] * (len(INDEX_HEADER) - 3) + [f"실패: {e}"])
            print(f"[{i:02d}] 실패 {path.name}: {e}", file=sys.stderr)

    with open(out / "index.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(INDEX_HEADER)
        w.writerows(rows)
    print(f"완료: {out.resolve()}")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--hwp2hwpx":
        sys.stderr.reconfigure(encoding="utf-8")
        try:
            _hwp_convert_worker(sys.argv[2], sys.argv[3])
        except Exception as e:
            print(str(e), file=sys.stderr)
            sys.exit(1)
        sys.exit(0)
    if len(sys.argv) > 1 and sys.argv[1] == "--docx2pdf":
        sys.stderr.reconfigure(encoding="utf-8")
        try:
            _docx2pdf_worker(sys.argv[2], sys.argv[3])
        except Exception as e:
            print(str(e), file=sys.stderr)
            sys.exit(1)
        sys.exit(0)
    main()
