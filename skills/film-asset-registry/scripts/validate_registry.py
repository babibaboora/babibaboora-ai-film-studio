"""Read-only Excel/JSON structural validator."""
import argparse
import json
import re
from pathlib import Path

def validate(path):
    schema = {}
    for line in (Path(__file__).resolve().parents[1]/"references/schema.md").read_text(encoding="utf-8").splitlines():
        if re.match(r"^- [0-9]{2} ", line):
            name, fields = line[2:].split("：", 1)
            schema[name] = fields.split("、")
    names = list(schema)
    errors = []
    data = {}
    if path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet in wb:
                lines = iter(sheet.values)
                headers = list(next(lines, ()))
                data[sheet.title] = (headers, [dict(zip(headers, row)) for row in lines if any(v is not None for v in row)])
        finally:
            wb.close()
    elif path.suffix.lower() == ".json":
        for name, rows in json.loads(path.read_text(encoding="utf-8-sig")).items():
            if name not in schema:
                continue
            if not isinstance(rows, list) or any(not isinstance(r, dict) for r in rows):
                errors.append(f"{name}: 应为对象数组")
                continue
            data[name] = (set().union(*(r.keys() for r in rows)) if rows else schema[name], rows)
    else:
        raise ValueError("仅支持 xlsx 或 json")
    def rows(name):
        return data.get(name, ([], []))[1]
    for name, fields in schema.items():
        if name not in data:
            errors.append(f"缺少工作表 {name}")
        else:
            missing = set(fields)-set(data[name][0])
            if missing:
                errors.append(f"{name}: 缺少字段 {sorted(missing)}")
    versions, scenes, states, views = set(), set(), set(), set()
    for name, prefix in zip(names[1:6], ("CH","GR","SC","PR","VO")):
        for r in rows(name):
            root, vid = str(r.get("资产编号") or ""), str(r.get("完整版本编号") or "")
            suffix = r"-V[0-9]{2,}(?:-C[0-9]{2,})?" if prefix=="CH" else r"-V[0-9]{2,}"
            if not re.fullmatch(prefix+r"[0-9]{3,}", root) or not re.fullmatch(re.escape(root)+suffix, vid):
                errors.append(f"无效编号 {root}/{vid}")
            if vid in versions:
                errors.append(f"重复版本 {vid}")
            versions.add(vid)
            if prefix=="SC":
                scenes.add(vid)
    for r in rows(names[12]):
        st, sc = str(r.get("人物站位状态编号") or ""), str(r.get("场景完整版本编号") or "")
        if sc not in scenes or not re.fullmatch(re.escape(sc)+r"-ST[0-9]{2,}", st) or st in states:
            errors.append(f"无效或重复站位 {st}")
        states.add(st)
    for r in rows(names[13]):
        st, vid = r.get("人物站位状态编号"), r.get("人物或群体完整版本编号")
        if st not in states or vid not in versions or not str(vid).startswith(("CH","GR")):
            errors.append(f"无效站位明细 {st}/{vid}")
    for r in rows(names[14]):
        st, view, sc = str(r.get("人物站位状态编号") or ""), str(r.get("视角编号") or ""), str(r.get("场景完整版本编号") or "")
        if st not in states or sc not in scenes or not st.startswith(sc+"-ST") or not re.fullmatch(re.escape(st)+r"-A[0-9]{2,}", view) or view in views:
            errors.append(f"无效或重复视角 {view}")
        views.add(view)
    for r in rows(names[6])+rows(names[7]):
        vid, st, view = r.get("完整资产版本编号"), r.get("人物站位状态编号"), r.get("视角编号")
        if vid not in versions or (st and (st not in states or not str(st).startswith(str(vid)+"-ST"))):
            errors.append(f"无效素材关联 {vid}/{st}")
        if view and (view not in views if st else not re.fullmatch(re.escape(str(vid))+r"-A[0-9]{2,}", str(view))):
            errors.append(f"无效素材视角 {view}")
        if r.get("制作状态") not in ("待制作","已生成","已确认","生成失败"):
            errors.append(f"无效素材状态 {vid}")
    overview = rows(names[0])
    if len(overview)!=1 or not overview[0].get("项目唯一编号") or not re.fullmatch(r"R[0-9]{3,}", str(overview[0].get("注册表修订号") or "")):
        errors.append("项目总览须有一行有效项目及修订号")
    return errors

if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("file", type=Path)
    args = p.parse_args()
    try:
        problems = validate(args.file)
    except Exception as exc:
        p.exit(2, f"读取失败: {exc}\n")
    print("\n".join(problems) if problems else "结构与基本关联校验通过；仍需语义及图片核验。")
    raise SystemExit(bool(problems))

