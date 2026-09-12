"""
issue_triage_agent.py

이슈 자동 트리아지 에이전트

자연어로 들어온 이슈(회의 노트 파편, 메신저 메시지, 정리된 티켓 본문)를 읽고
담당 팀을 판정한다. 입력만으로 특정할 수 없으면 판단을 보류한다.

사용:
  python issue_triage_agent.py --bench issue_triage_bench.json
  python issue_triage_agent.py --bench issue_triage_bench.json --compare

결과물은 기본적으로 results/ 아래에 저장된다. --out으로 경로를 직접 지정하면 그 경로를 따른다.
"""

import argparse
import json
import os
import sys
import time
from collections import defaultdict
from datetime import datetime

try:
    import ollama
except ImportError:
    print("pip install ollama openpyxl 를 먼저 실행하세요.")
    sys.exit(1)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OLLAMA_HOST = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434")
TEAMS = ["개발팀", "모델팀", "QC팀", "기획팀"]
RESULTS_DIR = "results"
DEFAULT_OUT = os.path.join(RESULTS_DIR, "triage.xlsx")


def _ensure_dir(path: str) -> None:
    """path를 저장하기 전에 상위 디렉터리가 없으면 만든다."""
    d = os.path.dirname(path)
    if d:
        os.makedirs(d, exist_ok=True)


# ============================================================
# Tool schema
#   판단 근거를 먼저 쓰게 한 뒤 팀을 고르도록 필드 순서를 배치한다.
#   (증상 요약 -> 계층 판단 -> 팀 결정 순으로 서술하게 유도)
# ============================================================
TRIAGE_TOOL = {
    "type": "function",
    "function": {
        "name": "triage_issue",
        "description": "접수된 이슈를 읽고 담당 팀을 판정한다. 반드시 이 함수를 호출해서 답한다.",
        "parameters": {
            "type": "object",
            "properties": {
                "observed_symptom": {
                    "type": "string",
                    "description": (
                        "입력에서 실제로 관측된 사실만 적는다. "
                        "'무엇을 했을 때 무엇이 일어났는가' 형태로 다시 서술하며, 원문을 그대로 옮기지 않는다. "
                        "보고자가 원인을 추측한 부분(예: '서버 문제인 것 같다', '느린 것 같다')은 관측이 아니므로 제외한다. "
                        "추측을 제외하고 나면 남는 관측 사실이 없는 경우 '관측된 증상 없음'이라고만 적는다."
                    ),
                },
                "missing_info": {
                    "type": "string",
                    "description": (
                        "담당 팀을 확정하기 위해 필요하지만 입력에 없는 정보를 적는다. "
                        "보고자에게 되물어야 할 내용을 구체적으로 쓴다. "
                        "예: '어떤 화면의 어떤 값이 어떻게 잘못 나왔는지', '요청이 실패한 것인지 결과가 늦게 나온 것인지'. "
                        "입력만으로 충분히 판단할 수 있으면 빈 문자열을 적는다."
                    ),
                },
                "reason": {
                    "type": "string",
                    "description": (
                        "그 팀에 배정한 이유를 완전한 문장으로 적는다. "
                        "'시스템 동작', '설계와 흐름' 같은 분류 이름만 적지 말고, "
                        "관측된 증상이 왜 그 팀의 영역인지 설명한다. "
                        "예: '요청이 처리되지 않아 동작 자체가 성립하지 않았으므로 시스템 문제다'."
                    ),
                },
                "team": {
                    "type": "string",
                    "enum": TEAMS,
                    "description": "담당 팀. confidence가 low여도 가장 가능성이 높은 팀을 적는다.",
                },
                "confidence": {
                    "type": "string",
                    "enum": ["high", "low"],
                    "description": (
                        "missing_info가 비어 있으면 high, 내용이 있으면 low로 적는다. "
                        "observed_symptom이 '관측된 증상 없음'인 경우에는 반드시 low로 적는다."
                    ),
                },
            },
            "required": ["observed_symptom", "missing_info", "reason", "team", "confidence"],
        },
    },
}


SYSTEM_PROMPT = """너는 제품 운영 중 접수된 이슈를 읽고 담당 팀을 정하는 분류 담당자다.
이슈는 회의 중 적은 메모, 메신저 메시지, 정리된 티켓 등 다양한 형태로 들어온다.

[팀별 담당 영역]

■ 개발팀 — 에러와 버그를 기술적으로 해결하고, 인프라와 서버 이슈를 처리한다.
  이런 경우가 개발팀이다:
  - 요청이 실패하거나 응답이 오지 않는다
  - 에러 메시지가 뜨거나 화면이 멈추거나 튕긴다
  - 서버, 배치, 연동이 동작하지 않는다
  - 처리가 지나치게 오래 걸린다
  - 정해진 계산식이 있는데 그 결과가 틀리게 나온다
    (예: 단가와 수량을 곱한 금액이 맞지 않는다, 건수 합계가 맞지 않는다)
  자주 나오는 표현: 안 돼요, 반응이 없어요, 에러, 실패, 멈춰요, 튕겨요, 500, 타임아웃, 계산이 틀려요

■ 모델팀 — 학습된 모델이 내놓는 예측과 판정의 품질을 개선한다. 재학습과 튜닝을 담당한다.
  이런 경우가 모델팀이다:
  - 예측이나 분류가 틀린다, 잡아야 할 것을 놓친다
  - 정확도나 성능이 떨어졌다
  - 신뢰도나 확신도 값이 실제와 맞지 않는다
  - 특정 조건이나 데이터 구간에서만 결과가 유독 나쁘다
  - 결과가 한쪽으로 치우친다
  자주 나오는 표현: 정확도, 신뢰도, 확신도, 예측, 추천, 분류가 틀려요, 오탐, 놓쳤어요, 학습, 성능이 떨어졌어요

■ QC팀 — 결과가 기준에 맞는지 검수하고 판정한다. 발견하고 보고하는 쪽이며 고치는 쪽이 아니다.
  이런 경우가 QC팀이다:
  - 무엇을 어떻게 검증할지 기준이나 항목을 정해야 한다
  - 기준에 맞는지 합격 여부를 판정해야 한다
  - 배포해도 되는지 확인이 필요하다
  - 고친 것 때문에 다른 곳이 깨지지 않았는지 확인이 안 됐다
  - 검수 기준이 사람마다 달라 맞춰야 한다
  자주 나오는 표현: 검증, 테스트, 검수, 기준, 합격, 미달, 릴리즈 판정, 회귀, 점검 항목

■ 기획팀 — 제품의 기능과 화면 흐름을 설계한다.
  이런 경우가 기획팀이다:
  - 있어야 할 기능이 없다 (기능 누락)
  - 화면 순서나 동선이 실제 업무와 맞지 않는다 (플로우 오류)
  - 필요 없는 입력을 요구하거나 같은 것을 두 번 묻는다
  - 표기나 버튼 배치 때문에 사용자가 혼란을 겪는다
  - 이런 기능을 만들어 달라는 요청이 들어왔다 (개선·추가 요청)
  자주 나오는 표현: 버튼, 화면, 기능이 없어요, 또 물어봐요, 있으면 좋겠어요, 불편해요, 헷갈려요

[헷갈리기 쉬운 경계]

값이 틀렸다고 할 때, 정해진 계산식이 있는데 결과가 다르면 개발팀이고,
학습된 모델이 예측한 값이 실제와 맞지 않으면 모델팀이다.
계산기에서 나올 답이 정해져 있으면 개발팀, 데이터를 보고 배운 답이면 모델팀이다.

무언가를 만들어 달라는 요청일 때, 제품의 화면이나 기능에 대한 것이면 기획팀이고,
검증 기준이나 테스트 절차에 대한 것이면 QC팀이다.
"이력 비교 화면이 있으면 좋겠다"는 기획팀, "검증 기준을 정해야 한다"는 QC팀이다.

값이 틀렸다는 보고가 들어왔을 때, 그 값을 고쳐야 하는 팀으로 보낸다.
QC팀은 무엇을 어떻게 검증할 것인가가 논점일 때만 담당한다.

[판단 절차]

먼저 입력에서 실제로 관측된 사실만 골라낸다.
보고자는 자기 나름의 원인을 추측해서 적는 경우가 많다. 그 추측은 근거가 아니다.
"서버가 문제인 것 같다"는 추측이고, 관측된 사실이 아니다. 이 문장에서 걸러내고 나면 남는 것이 없다.
"느리다"도 그 자체로는 관측이 아니다. 무엇이 얼마나 걸렸는지, 요청이 실패한 것인지가 있어야 관측이다.
추측을 제외하고 남는 관측 사실이 없다면 그 사실을 그대로 적고, 담당 팀을 확정하지 않는다.

다음으로 관측된 사실이 위 네 팀 중 어디에 해당하는지 판단한다.
해당하는 팀이 명확하면 그 팀으로 배정하고 confidence를 high로 답한다.

[확정할 수 없을 때]

관측된 사실 자체가 없거나, 어느 팀인지 가릴 정보가 부족할 때만 보류한다.
무엇을 더 알아야 판단할 수 있는지를 missing_info에 적고 confidence를 low로 답한다.
다만 위 담당 영역 중 하나에 분명히 해당한다면 보류하지 말고 배정한다.
보류가 지나치게 많으면 자동 분류의 의미가 없어진다.
low인 경우에도 team 항목에는 가장 가능성이 높은 팀을 적는다.

반드시 triage_issue 함수를 호출해서 답하라. 설명만 하지 마라."""


def triage_issue(client, model: str, content: str) -> dict:
    try:
        resp = client.chat(
            model=model,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": f"다음 이슈를 판정해줘:\n\n{content}"},
            ],
            tools=[TRIAGE_TOOL],
            options={"temperature": 0},
        )
    except Exception as e:
        return {"error": f"call_failed: {e}", "raw": None}

    msg = resp.get("message", {}) or {}
    tool_calls = msg.get("tool_calls") or []
    if not tool_calls:
        return {"error": "no_tool_call", "raw": (msg.get("content") or "")[:300]}

    args = tool_calls[0].get("function", {}).get("arguments", {})
    if isinstance(args, str):
        try:
            args = json.loads(args)
        except json.JSONDecodeError:
            return {"error": "bad_json", "raw": args[:300]}

    missing = (args.get("missing_info") or "").strip()
    conf = args.get("confidence")
    team = (args.get("team") or "").strip()

    # 안전장치 1: team을 비워서 보낸 경우, 모델이 담당을 고르지 못했다는 신호로 해석한다.
    #   (실측에서 판단 보류 대상 케이스에 이 패턴이 반복적으로 나타남)
    if not team:
        return {
            "team": None,
            "confidence": "low",
            "symptom": args.get("observed_symptom"),
            "missing_info": missing or "입력만으로 담당 팀을 특정할 수 없음",
            "reason": args.get("reason"),
            "error": None,
            "raw": None,
        }

    # 안전장치 2: 목록에 없는 팀 값은 판정 실패로 처리한다.
    if team not in TEAMS:
        return {
            "error": f"invalid_team:{team}",
            "raw": json.dumps(args, ensure_ascii=False)[:300],
        }

    # 안전장치 3: 부족한 정보가 명시되었는데 high로 답한 경우 low로 정정한다.
    if missing and missing not in ("없음", "-") and conf == "high":
        conf = "low"

    return {
        "team": team,
        "confidence": conf,
        "symptom": args.get("observed_symptom"),
        "missing_info": missing,
        "reason": args.get("reason"),
        "error": None,
        "raw": None,
    }


# ============================================================
# 리포트
# ============================================================
HEADERS = ["#", "입력", "형식", "판정 팀", "확신도", "관측 증상", "부족한 정보", "판단 근거",
           "정답 팀", "정답 확신도", "채점", "상태", "소요(s)"]


def _grade(r: dict) -> str:
    """케이스별 채점 결과를 문자열로 반환."""
    if r.get("error"):
        return "-"
    exp_team = r.get("expected_team")
    exp_conf = r.get("expected_confidence")
    if exp_team is None:
        # 판단 보류 케이스: confidence만 평가
        return "보류 인식" if r.get("confidence") == "low" else "보류 실패"
    team_ok = r.get("team") == exp_team
    conf_ok = r.get("confidence") == exp_conf
    if team_ok and conf_ok:
        return "정답"
    if team_ok:
        return "팀만 일치"
    return "오답"


def generate_report(results: list, out_path: str, model_name: str = "") -> str:
    _ensure_dir(out_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "이슈 트리아지"

    ws["A1"] = "이슈 자동 트리아지 결과"
    ws["A1"].font = Font(size=14, bold=True)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    meta = f"생성일시: {datetime.now():%Y-%m-%d %H:%M}"
    if model_name:
        meta += f"   |   모델: {model_name}"
    ws["A2"] = meta
    ws["A2"].font = Font(size=9, color="666666")

    hrow = 4
    fill = PatternFill("solid", fgColor="D9D9D9")
    for col, name in enumerate(HEADERS, start=1):
        c = ws.cell(row=hrow, column=col, value=name)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, r in enumerate(results, start=1):
        row = hrow + i
        vals = [
            i,
            r.get("input", ""),
            r.get("style", ""),
            r.get("team") or "-",
            r.get("confidence") or "-",
            r.get("symptom") or (r.get("raw") or "-"),
            r.get("missing_info") or "-",
            r.get("reason") or "-",
            r.get("expected_team") or "판단보류",
            r.get("expected_confidence") or "-",
            _grade(r),
            f"실패: {r['error']}" if r.get("error") else "성공",
            r.get("elapsed", "-"),
        ]
        for col, v in enumerate(vals, start=1):
            c = ws.cell(row=row, column=col, value=v)
            c.alignment = Alignment(vertical="top", wrap_text=True)

    for col, w in enumerate([5, 42, 9, 11, 10, 34, 34, 38, 11, 11, 12, 16, 9], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = ws.cell(row=hrow + 1, column=1)

    # 요약 시트
    ws2 = wb.create_sheet("요약")
    ws2["A1"] = "팀별 / 형식별 정확도"
    ws2["A1"].font = Font(size=12, bold=True)

    by_team = defaultdict(lambda: [0, 0])
    by_style = defaultdict(lambda: [0, 0])
    for r in results:
        if r.get("expected_team") is None:
            continue
        by_team[r["expected_team"]][1] += 1
        by_style[r.get("style", "-")][1] += 1
        if r.get("team") == r["expected_team"]:
            by_team[r["expected_team"]][0] += 1
            by_style[r.get("style", "-")][0] += 1

    row = 3
    for title, bucket in [("팀별", by_team), ("입력 형식별", by_style)]:
        ws2.cell(row=row, column=1, value=title).font = Font(bold=True)
        row += 1
        for col, name in enumerate(["구분", "정답", "전체", "정확도(%)"], start=1):
            c = ws2.cell(row=row, column=col, value=name)
            c.font = Font(bold=True)
            c.fill = fill
        row += 1
        for k, (ok, tot) in sorted(bucket.items()):
            ws2.cell(row=row, column=1, value=k)
            ws2.cell(row=row, column=2, value=ok)
            ws2.cell(row=row, column=3, value=tot)
            ws2.cell(row=row, column=4, value=round(ok / tot * 100, 1) if tot else 0)
            row += 1
        row += 1

    # 판단 보류 인식률
    amb = [r for r in results if r.get("expected_team") is None and not r.get("error")]
    if amb:
        ok = sum(1 for r in amb if r.get("confidence") == "low")
        ws2.cell(row=row, column=1, value="판단 보류 인식").font = Font(bold=True)
        ws2.cell(row=row + 1, column=1, value="low 반환")
        ws2.cell(row=row + 1, column=2, value=ok)
        ws2.cell(row=row + 1, column=3, value=len(amb))
        ws2.cell(row=row + 1, column=4, value=round(ok / len(amb) * 100, 1))

    for col, w in enumerate([16, 8, 8, 12], start=1):
        ws2.column_dimensions[get_column_letter(col)].width = w

    wb.save(out_path)
    return out_path


# ============================================================
# 실행
# ============================================================
def run(model: str, cases: list, out_path: str) -> dict:
    client = ollama.Client(host=OLLAMA_HOST)
    results = []
    print(f"모델: {model}   |   케이스 {len(cases)}건")
    print("-" * 60)

    t_start = time.time()
    for i, case in enumerate(cases, start=1):
        content = case["input"]
        t0 = time.time()
        r = triage_issue(client, model, content)
        r["elapsed"] = round(time.time() - t0, 2)
        r["input"] = content
        r["style"] = case.get("style")
        r["expected_team"] = case.get("expected_team")
        r["expected_confidence"] = case.get("expected_confidence")
        results.append(r)

        if r.get("error"):
            print(f"[{i:2d}] 실패 ({r['error']})  {r['elapsed']}s")
        else:
            mark = _grade(r)
            print(f"[{i:2d}] {r['team']} / {r['confidence']:<4}  {mark:<8} {r['elapsed']}s")

    total_elapsed = round(time.time() - t_start, 1)
    path = generate_report(results, out_path, model_name=model)

    total = len(results)
    tool_ok = sum(1 for r in results if not r.get("error"))
    summary = {
        "model": model,
        "total": total,
        "tool_call_success": tool_ok,
        "tool_call_rate": round(tool_ok / total * 100, 1) if total else 0.0,
        "total_elapsed_sec": total_elapsed,
        "avg_elapsed_sec": round(total_elapsed / total, 2) if total else 0.0,
        "report": path,
    }

    labeled = [r for r in results if r.get("expected_team") is not None]
    if labeled:
        n = len(labeled)
        team_ok = sum(1 for r in labeled if r.get("team") == r["expected_team"])
        summary["labeled"] = n
        summary["team_correct"] = team_ok
        summary["team_accuracy"] = round(team_ok / n * 100, 1)

        buckets = defaultdict(lambda: [0, 0])
        for r in labeled:
            buckets[r["expected_team"]][1] += 1
            if r.get("team") == r["expected_team"]:
                buckets[r["expected_team"]][0] += 1
        summary["by_team"] = {
            k: {"correct": v[0], "total": v[1], "rate": round(v[0] / v[1] * 100, 1)}
            for k, v in sorted(buckets.items())
        }

        st = defaultdict(lambda: [0, 0])
        for r in labeled:
            st[r.get("style", "-")][1] += 1
            if r.get("team") == r["expected_team"]:
                st[r.get("style", "-")][0] += 1
        summary["by_style"] = {
            k: {"correct": v[0], "total": v[1], "rate": round(v[0] / v[1] * 100, 1)}
            for k, v in sorted(st.items())
        }

    amb = [r for r in results if r.get("expected_team") is None and not r.get("error")]
    if amb:
        ok = sum(1 for r in amb if r.get("confidence") == "low")
        summary["ambiguous_total"] = len(amb)
        summary["ambiguous_detected"] = ok
        summary["ambiguous_rate"] = round(ok / len(amb) * 100, 1)

    print("-" * 60)
    print(f"tool call 성공 : {tool_ok}/{total} ({summary['tool_call_rate']}%)")
    if "team_accuracy" in summary:
        print(f"팀 판정        : {summary['team_correct']}/{summary['labeled']} ({summary['team_accuracy']}%)")
        print("\n  [팀별]")
        for k, v in summary["by_team"].items():
            print(f"    {k:8s} {v['correct']}/{v['total']}  ({v['rate']}%)")
        print("  [입력 형식별]")
        for k, v in summary["by_style"].items():
            print(f"    {k:8s} {v['correct']}/{v['total']}  ({v['rate']}%)")
    if "ambiguous_rate" in summary:
        print(f"\n  판단 보류 인식 : {summary['ambiguous_detected']}/{summary['ambiguous_total']} ({summary['ambiguous_rate']}%)")
    print(f"\n총 소요시간    : {total_elapsed}s (평균 {summary['avg_elapsed_sec']}s/건)")
    print(f"리포트 저장    : {path}")
    return summary


# ============================================================
# 업무용 배치 리포트
#   실험 채점표와 달리 정답 라벨이 없다. 실제 운영에서 담당자가 보는 산출물.
# ============================================================
TEAM_COLORS = {"개발팀": "1F4E79", "모델팀": "6B2D5C", "QC팀": "7B3F00", "기획팀": "2E6B34"}


def generate_worklist(results: list, out_path: str, model_name: str = "") -> str:
    """판정 결과를 팀별 배치표로 만든다."""
    _ensure_dir(out_path)
    wb = Workbook()
    thin = PatternFill("solid", fgColor="F2F2F2")

    assigned = [r for r in results if not r.get("error") and r.get("confidence") == "high"]
    hold = [r for r in results if not r.get("error") and r.get("confidence") != "high"]
    failed = [r for r in results if r.get("error")]

    # ---------- 시트 1: 팀별 배치 ----------
    ws = wb.active
    ws.title = "배치 현황"
    ws["A1"] = "이슈 배치 현황"
    ws["A1"].font = Font(size=15, bold=True)
    meta = f"{datetime.now():%Y-%m-%d %H:%M} 생성"
    if model_name:
        meta += f"  ·  {model_name}"
    meta += f"  ·  총 {len(results)}건 (배치 {len(assigned)} / 확인 필요 {len(hold)})"
    ws["A2"] = meta
    ws["A2"].font = Font(size=9, color="666666")

    cols = ["No", "이슈 내용", "관측된 증상", "배정 근거"]
    widths = [5, 46, 38, 44]
    row = 4

    for team in TEAMS:
        items = [r for r in assigned if r.get("team") == team]
        if not items:
            continue

        c = ws.cell(row=row, column=1, value=f"{team}  ({len(items)}건)")
        c.font = Font(size=12, bold=True, color=TEAM_COLORS.get(team, "000000"))
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(cols))
        row += 1

        for col, name in enumerate(cols, start=1):
            h = ws.cell(row=row, column=col, value=name)
            h.font = Font(bold=True, size=10)
            h.fill = thin
            h.alignment = Alignment(horizontal="center", vertical="center")
        row += 1

        for i, r in enumerate(items, start=1):
            for col, v in enumerate([i, r.get("input", ""), r.get("symptom", ""), r.get("reason", "")], start=1):
                cell = ws.cell(row=row, column=col, value=v)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            row += 1
        row += 1

    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    # ---------- 시트 2: 확인 필요 ----------
    ws2 = wb.create_sheet("확인 필요")
    ws2["A1"] = "담당 확인이 필요한 건"
    ws2["A1"].font = Font(size=15, bold=True)
    ws2["A2"] = "입력만으로 담당 팀을 특정할 수 없는 건입니다. 추정 팀은 참고용이며, 추가 정보 확인 후 배치하세요."
    ws2["A2"].font = Font(size=9, color="666666")

    cols2 = ["No", "이슈 내용", "추정 팀", "확인이 필요한 내용", "판단 근거"]
    for col, name in enumerate(cols2, start=1):
        h = ws2.cell(row=4, column=col, value=name)
        h.font = Font(bold=True, size=10)
        h.fill = thin
        h.alignment = Alignment(horizontal="center", vertical="center")

    if hold:
        for i, r in enumerate(hold, start=1):
            for col, v in enumerate([i, r.get("input", ""), r.get("team", "-"),
                                     r.get("missing_info") or "-", r.get("reason", "")], start=1):
                cell = ws2.cell(row=4 + i, column=col, value=v)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    else:
        ws2.cell(row=5, column=1, value="확인이 필요한 건이 없습니다.")

    for col, w in enumerate([5, 42, 11, 42, 38], start=1):
        ws2.column_dimensions[get_column_letter(col)].width = w

    # ---------- 시트 3: 요약 ----------
    ws3 = wb.create_sheet("요약")
    ws3["A1"] = "요약"
    ws3["A1"].font = Font(size=15, bold=True)

    r0 = 3
    for col, name in enumerate(["구분", "건수", "비중(%)"], start=1):
        h = ws3.cell(row=r0, column=col, value=name)
        h.font = Font(bold=True)
        h.fill = thin

    n = len(results) or 1
    rows = [(t, sum(1 for r in assigned if r.get("team") == t)) for t in TEAMS]
    rows.append(("확인 필요", len(hold)))
    if failed:
        rows.append(("판정 실패", len(failed)))

    for i, (label, cnt) in enumerate(rows, start=1):
        ws3.cell(row=r0 + i, column=1, value=label)
        ws3.cell(row=r0 + i, column=2, value=cnt)
        ws3.cell(row=r0 + i, column=3, value=round(cnt / n * 100, 1))

    tail = r0 + len(rows) + 2
    ws3.cell(row=tail, column=1, value="총 접수").font = Font(bold=True)
    ws3.cell(row=tail, column=2, value=len(results))
    ws3.cell(row=tail + 1, column=1, value="자동 배치율(%)").font = Font(bold=True)
    ws3.cell(row=tail + 1, column=2, value=round(len(assigned) / n * 100, 1))

    for col, w in enumerate([16, 9, 11], start=1):
        ws3.column_dimensions[get_column_letter(col)].width = w

    wb.save(out_path)
    return out_path


def run_worklist(model: str, issues: list, out_path: str) -> str:
    """정답 라벨 없는 실제 이슈 목록을 처리해 배치표를 만든다."""
    client = ollama.Client(host=OLLAMA_HOST)
    results = []
    print(f"모델: {model}   |   이슈 {len(issues)}건")
    print("-" * 60)

    for i, text in enumerate(issues, start=1):
        t0 = time.time()
        r = triage_issue(client, model, text)
        r["elapsed"] = round(time.time() - t0, 2)
        r["input"] = text
        results.append(r)
        if r.get("error"):
            print(f"[{i:2d}] 판정 실패 ({r['error']})")
        else:
            flag = "" if r.get("confidence") == "high" else "  ← 확인 필요"
            print(f"[{i:2d}] {r['team']}{flag}")

    path = generate_worklist(results, out_path, model_name=model)
    assigned = sum(1 for r in results if not r.get("error") and r.get("confidence") == "high")
    print("-" * 60)
    print(f"자동 배치 {assigned}건 / 확인 필요 {len(results) - assigned}건")
    print(f"배치표 저장: {path}")
    return path


def load_issues(path: str) -> list:
    """이슈 목록 로드. .txt는 한 줄 1건(빈 줄 무시), .json은 문자열 배열 또는 {issues:[...]}"""
    if path.endswith(".json"):
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            data = data.get("issues", [])
        return [x if isinstance(x, str) else x.get("input", "") for x in data]
    with open(path, encoding="utf-8") as f:
        return [ln.strip() for ln in f if ln.strip()]


QUANT_LEVELS = [
    ("fp16",   "qwen2.5:3b-instruct-fp16"),
    ("Q8",     "qwen2.5:3b-instruct-q8_0"),
    ("Q4_K_M", "qwen2.5:3b-instruct-q4_K_M"),
    ("Q2",     "qwen2.5:3b-instruct-q2_K"),
]


def write_comparison(summaries: list, out_path: str) -> str:
    _ensure_dir(out_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "양자화 비교"
    ws["A1"] = "양자화 수준별 트리아지 성능"
    ws["A1"].font = Font(size=14, bold=True)
    ws["A2"] = f"생성일시: {datetime.now():%Y-%m-%d %H:%M}"
    ws["A2"].font = Font(size=9, color="666666")

    headers = ["양자화", "모델", "tool call(%)", "팀 판정(%)",
               "개발팀(%)", "모델팀(%)", "QC팀(%)", "기획팀(%)",
               "raw(%)", "ticket(%)", "보류 인식(%)", "평균 소요(s)"]
    hrow = 4
    fill = PatternFill("solid", fgColor="D9D9D9")
    for col, name in enumerate(headers, start=1):
        c = ws.cell(row=hrow, column=col, value=name)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    for i, s in enumerate(summaries, start=1):
        row = hrow + i
        ws.cell(row=row, column=1, value=s.get("level"))
        ws.cell(row=row, column=2, value=s.get("model"))
        if s.get("skipped"):
            ws.cell(row=row, column=3, value="미실행")
            continue
        ws.cell(row=row, column=3, value=s.get("tool_call_rate"))
        ws.cell(row=row, column=4, value=s.get("team_accuracy"))
        bt = s.get("by_team", {})
        for col, team in zip((5, 6, 7, 8), ("개발팀", "모델팀", "QC팀", "기획팀")):
            ws.cell(row=row, column=col, value=bt.get(team, {}).get("rate"))
        bs = s.get("by_style", {})
        ws.cell(row=row, column=9, value=bs.get("raw", {}).get("rate"))
        ws.cell(row=row, column=10, value=bs.get("ticket", {}).get("rate"))
        ws.cell(row=row, column=11, value=s.get("ambiguous_rate"))
        ws.cell(row=row, column=12, value=s.get("avg_elapsed_sec"))

    for col, w in enumerate([11, 30, 12, 12, 11, 11, 11, 11, 10, 10, 13, 13], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w
    wb.save(out_path)
    return out_path


def run_comparison(cases: list, prefix: str):
    client = ollama.Client(host=OLLAMA_HOST)
    try:
        installed = [m["model"] for m in client.list().get("models", [])]
    except Exception as e:
        print(f"Ollama 연결 실패: {e}")
        sys.exit(1)

    summaries = []
    for level, model in QUANT_LEVELS:
        print("\n" + "=" * 60)
        print(f"[{level}] {model}")
        print("=" * 60)
        if model not in installed:
            print(f"미설치 — 건너뜁니다.  (ollama pull {model})")
            summaries.append({"level": level, "model": model, "skipped": True})
            continue
        s = run(model, cases, f"{prefix}_{level}.xlsx")
        s["level"] = level
        summaries.append(s)

    path = write_comparison(summaries, f"{prefix}_comparison.xlsx")
    print("\n" + "=" * 60)
    print("양자화 비교 결과")
    print("=" * 60)
    print(f"{'수준':<9}{'toolcall':<11}{'팀판정':<9}{'raw':<9}{'ticket':<9}{'보류':<9}{'평균(s)'}")
    print("-" * 66)
    for s in summaries:
        if s.get("skipped"):
            print(f"{s['level']:<9}미실행")
            continue
        bs = s.get("by_style", {})
        print(f"{s['level']:<9}{str(s['tool_call_rate'])+'%':<11}"
              f"{str(s.get('team_accuracy','-'))+'%':<9}"
              f"{str(bs.get('raw',{}).get('rate','-'))+'%':<9}"
              f"{str(bs.get('ticket',{}).get('rate','-'))+'%':<9}"
              f"{str(s.get('ambiguous_rate','-'))+'%':<9}"
              f"{s.get('avg_elapsed_sec','-')}")
    print(f"\n비교표 저장: {path}")

    comparison_json = f"{prefix}_comparison.json"
    _ensure_dir(comparison_json)
    with open(comparison_json, "w", encoding="utf-8") as f:
        json.dump(summaries, f, ensure_ascii=False, indent=2)


def main():
    ap = argparse.ArgumentParser(
        description="이슈 자동 분류 에이전트. --bench는 실험 채점, --issues는 실제 배치표 생성."
    )
    ap.add_argument("--model", default="qwen2.5:3b-instruct-q4_K_M")
    ap.add_argument("--bench", help="정답 라벨이 있는 벤치마크 JSON (실험용)")
    ap.add_argument("--issues", help="실제 이슈 목록 (.txt 한 줄 1건 / .json 문자열 배열)")
    ap.add_argument("--out", default=DEFAULT_OUT, help=f"결과 저장 경로 (기본: {DEFAULT_OUT})")
    ap.add_argument("--compare", action="store_true", help="양자화 수준별 비교 (--bench 전용)")
    args = ap.parse_args()

    if not args.bench and not args.issues:
        ap.error("--bench 또는 --issues 중 하나를 지정하세요.")

    # 업무용 배치표
    if args.issues:
        issues = load_issues(args.issues)
        if not issues:
            print("이슈가 비어 있습니다.")
            return
        out = args.out if args.out != DEFAULT_OUT else os.path.join(RESULTS_DIR, "issue_worklist.xlsx")
        run_worklist(args.model, issues, out)
        return

    # 실험 채점
    with open(args.bench, encoding="utf-8") as f:
        data = json.load(f)
    cases = data["cases"] if isinstance(data, dict) and "cases" in data else data

    if args.compare:
        run_comparison(cases, args.out.replace(".xlsx", ""))
        return

    s = run(args.model, cases, args.out)
    summary_path = os.path.join(os.path.dirname(args.out) or ".", "triage_summary.json")
    _ensure_dir(summary_path)
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
