"""渲染与像素回归：默认走 PowerPoint，LibreOffice 只能显式选择。

用法：
  python render_qa.py --deck deck.pptx --out build/qa
  python render_qa.py --deck deck.pptx --out build/qa --baseline build/qa_before
  python render_qa.py --deck deck.pptx --out build/qa --engine libreoffice

约定（见 REPAIR_CONTRACT.md §4、§5）：

- 渲染链不自动切换：``--engine`` 默认 ``powerpoint``，失败即失败（退出码 1），
  不再静默改用 LibreOffice（F61）；
- 渲染先写 ``--out`` 下的临时目录，全部页面成功后才替换旧的 ``slide-*.png``，
  渲染失败不会破坏上一轮产物（F59）；
- 像素比对逐像素严格：任一通道任一像素不同即算差异，``--threshold`` 只控制
  「允许出现差异的像素比例」，不再写死 ``>8`` 容差（F58）；
- 两侧都没有 PNG、页数不一致、文件名错位都按 FAIL 处理，不得返回空结果 + 通过
  （F60，契约 §5.2）；
- 差异图写入 ``--out/diff/`` 子目录，每次比对前清理旧的 ``diff-*.png``，
  与 ``slide-*.png`` 的清理范围分开（F62）；
- ``main(argv)`` 返回退出码：0 = 无 FAIL，1 = 有 FAIL 或运行错误，2 = argparse 用法错误。
"""
from __future__ import annotations

import argparse
import glob
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageChops

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:  # 允许直接执行本脚本时导入同目录的 safeio / qa_common
    sys.path.insert(0, _HERE)

import qa_common  # noqa: E402
import safeio  # noqa: E402  （必须先补 sys.path）

_DEFAULT_SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.com"


def resolve_soffice():
    """解析 LibreOffice 可执行文件路径；找不到时返回 None。"""
    names = ("soffice.com", "soffice") if os.name == "nt" else ("soffice",)
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    candidates = (
        _DEFAULT_SOFFICE,
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    )
    for path in candidates:
        if os.path.isfile(path):
            return path
    return None


SOFFICE = resolve_soffice() or _DEFAULT_SOFFICE

# 差异图固定放在 --out 的子目录里：既不会被 slide-*.png 的清理误删，
# 也不会和渲染产物混在一起（F62）。
_DIFF_SUBDIR = "diff"

# 验收四态（共享 qa_common）。
PASS = qa_common.PASS
FAIL = qa_common.FAIL
INCOMPLETE = qa_common.INCOMPLETE
EXEMPT = qa_common.EXEMPT
_STATUSES = qa_common.VALID_STATUSES


class RenderQAError(RuntimeError):
    """渲染或像素比对失败；main() 会把它转成 ``[fail]`` + 退出码 1。"""


# ---------------------------------------------------------------- 验收四态


def add(name, ok, detail="", *, required=True):
    """兼容旧调用：ok=True → PASS，ok=False → FAIL。返回登记项。"""
    return add_status(name, PASS if ok else FAIL, detail, required=required)


def add_status(name, status, detail="", *, required=True, exempt_reason=None):
    """登记一个检查项；status 非法时抛 ValueError。"""
    return qa_common.make_check(
        name, status, detail, required=required, exempt_reason=exempt_reason
    )


def summarize(checks):
    """计算 failed/incomplete/exempt/requiredMissing/deliverable。"""
    return qa_common.summarize_checks(checks)


# ---------------------------------------------------------------- 渲染引擎


def _powerpoint_pdf(deck, outdir):
    """用 PowerPoint COM 导出 PDF；失败抛 RenderQAError，不切换引擎。"""
    try:
        import com_utils
    except ImportError as exc:
        raise RenderQAError(
            "PowerPoint 渲染需要 pywin32（pip install pywin32）；"
            "确实要走 LibreOffice 请显式传 --engine libreoffice") from exc

    deck = os.path.abspath(deck)
    outdir = os.path.abspath(outdir)
    pdf = os.path.join(outdir, "deck.pdf")
    try:
        with com_utils.PowerPointSession() as session:
            pres = session.open_presentation(deck, read_only=True, with_window=False)
            pres.SaveAs(pdf, 32)  # 32 = ppSaveAsPDF
            session.close_presentation(pres)
    except ImportError as exc:
        raise RenderQAError(
            "PowerPoint 渲染需要 pywin32（pip install pywin32）；"
            "确实要走 LibreOffice 请显式传 --engine libreoffice") from exc
    except Exception as exc:
        raise RenderQAError(
            f"PowerPoint COM 导出 PDF 失败：{exc}（若本机未安装桌面版 PowerPoint，可显式传 --engine libreoffice）"
        ) from exc
    if not os.path.isfile(pdf):
        raise RenderQAError(f"PowerPoint 没有生成 PDF：{pdf}")
    return pdf


def _libreoffice_pdf(deck, outdir):
    """显式 ``--engine libreoffice`` 时使用的渲染链；失败同样抛 RenderQAError。"""
    soffice = SOFFICE if SOFFICE and os.path.isfile(SOFFICE) else resolve_soffice()
    if not soffice or not os.path.isfile(soffice):
        raise RenderQAError(
            f"未找到 LibreOffice（soffice）；请安装 LibreOffice 或将 soffice 加入 PATH（默认路径：{SOFFICE}）"
        )
    profile_dir = os.path.join(outdir, ".lo-profile")
    os.makedirs(profile_dir, exist_ok=True)
    profile_uri = pathlib.Path(os.path.abspath(profile_dir)).as_uri()
    result = subprocess.run(
        [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            outdir,
            deck,
        ],
        check=False,
        capture_output=True,
        timeout=600,
    )
    if result.returncode != 0:
        stderr = (result.stderr or b"").decode("utf-8", "replace").strip()
        raise RenderQAError(
            f"LibreOffice 退出码 {result.returncode}：{stderr[-500:] or '无 stderr'}")
    raw_pdf = os.path.join(outdir, os.path.splitext(os.path.basename(deck))[0] + ".pdf")
    if not os.path.isfile(raw_pdf):
        raise RenderQAError(f"LibreOffice 没有生成 PDF：{raw_pdf}")
    norm_pdf = os.path.join(outdir, "deck.pdf")
    if os.path.abspath(raw_pdf) != os.path.abspath(norm_pdf):
        safeio._replace_with_retry(raw_pdf, norm_pdf)
    return norm_pdf


def _pdf_to_pngs(pdf, staging, dpi):
    """把 PDF 逐页渲染到 staging 目录；任何一页失败整次渲染失败。"""
    if dpi <= 0:
        raise RenderQAError(f"--dpi 必须为正数：{dpi}")
    try:
        import pymupdf
    except ImportError as exc:
        raise RenderQAError(
            "缺少 pymupdf，无法把渲染出的 PDF 转成 PNG（pip install pymupdf）") from exc

    try:
        doc = pymupdf.open(pdf)
    except Exception as exc:  # 外部库边界
        raise RenderQAError(f"无法打开渲染出的 PDF {pdf}：{exc}") from exc

    paths = []
    try:
        if doc.page_count == 0:
            raise RenderQAError(f"渲染结果没有任何页面：{pdf}")
        for index, page in enumerate(doc, 1):
            path = os.path.join(staging, f"slide-{index:02d}.png")
            try:
                page.get_pixmap(dpi=dpi).save(path)
            except Exception as exc:  # 外部库边界
                raise RenderQAError(f"第 {index} 页转 PNG 失败：{exc}") from exc
            paths.append(path)
    finally:
        doc.close()
    return paths


def _publish(staging, outdir, png_paths, pdf):
    """把 staging 里的成品发布到 outdir。

    先覆盖同名 PNG（``safeio._replace_with_retry`` 原子替换），再删除本轮没有覆盖到的旧
    ``slide-*.png``；这样任何时刻目录里都保留一套完整的页面图。
    """
    published = []
    new_names = set()
    for path in png_paths:
        name = os.path.basename(path)
        target = os.path.join(outdir, name)
        safeio._replace_with_retry(path, target)
        published.append(target)
        new_names.add(name)
    for old in glob.glob(os.path.join(outdir, "slide-*.png")):
        if os.path.basename(old) not in new_names:
            os.remove(old)
    safeio._replace_with_retry(pdf, os.path.join(outdir, os.path.basename(pdf)))
    # 上一轮的差异图对应当前 deck 的旧版本，发布新图时一并清掉（F62）。
    for old in glob.glob(os.path.join(outdir, _DIFF_SUBDIR, "diff-*.png")):
        os.remove(old)
    return published


def render(deck, outdir, dpi=150, engine="powerpoint"):
    """渲染 deck 为 ``slide-NN.png``；返回 ``(png 路径列表, 引擎名)``。

    渲染先落到 ``--out`` 下的临时目录，成功后统一发布；失败时旧产物原样保留。
    """
    if engine not in ("powerpoint", "libreoffice"):
        raise RenderQAError(f"未知渲染引擎：{engine}（可选 powerpoint / libreoffice）")
    deck = os.path.abspath(deck)
    outdir = os.path.abspath(outdir)
    if not os.path.isfile(deck):
        raise RenderQAError(f"deck 不存在或不是文件：{deck}")
    if os.path.exists(outdir) and not os.path.isdir(outdir):
        raise RenderQAError(f"--out 不是目录：{outdir}")
    try:
        os.makedirs(outdir, exist_ok=True)
    except OSError as exc:
        raise RenderQAError(f"无法创建 --out 目录 {outdir}：{exc}") from exc

    engine_fn = _powerpoint_pdf if engine == "powerpoint" else _libreoffice_pdf
    with tempfile.TemporaryDirectory(prefix=".render-", dir=outdir) as staging:
        try:
            pdf = engine_fn(deck, staging)
        except RenderQAError:
            raise
        except Exception as exc:  # 外部工具边界：带上下文重新抛出
            raise RenderQAError(f"{engine} 渲染失败：{exc}") from exc
        if not os.path.isfile(pdf):
            raise RenderQAError(f"{engine} 没有生成 PDF：{pdf}")

        png_paths = _pdf_to_pngs(pdf, staging, dpi)
        targets = [os.path.join(outdir, os.path.basename(p)) for p in png_paths]
        targets.append(os.path.join(outdir, os.path.basename(pdf)))
        # 发布前确认不会覆盖输入 deck（§2 路径身份）。
        safeio.require_distinct([(deck, target) for target in targets],
                                context="render_qa --deck/--out")
        try:
            published = _publish(staging, outdir, png_paths, pdf)
        except OSError as exc:
            raise RenderQAError(f"发布渲染结果到 {outdir} 失败：{exc}") from exc

    print(f"[ok] {engine}: {len(published)} 页 -> {outdir}")
    return published, engine


# ---------------------------------------------------------------- 像素比对


def _changed_mask(diff):
    """把 RGB 差异图折叠成「任一通道非零即差异」的 0/255 掩膜。

    不能先用 ``convert("L")``：PIL 的灰度换算会把 B 通道 1/255 的差值抹成 0，
    浅色差因此被误判为相同（F58）。
    """
    bands = diff.split()
    mask = bands[0]
    for band in bands[1:]:
        mask = ImageChops.lighter(mask, band)
    return mask.point(lambda value: 255 if value > 0 else 0)


def _slide_sort_key(path: str) -> tuple[int, str]:
    name = os.path.basename(path)
    m = re.search(r"slide-(\d+)\.png$", name, re.IGNORECASE)
    return (int(m.group(1)) if m else 10**9, name)


def compare(baseline_dir, after_dir, threshold=0.001, outdir=None):
    """逐页比对两个渲染目录，返回 ``(results, ok)``。

    ``threshold`` 是允许出现差异的像素比例（0 表示逐像素严格比对）。
    两侧都缺 PNG、页数不一致、页文件名错位等结构性问题抛 ``RenderQAError``，
    不得返回空结果并判通过（F60，契约 §5.2）。
    ``outdir`` 给出时，差异图写到 ``outdir/diff/diff-*.png``（F62）。
    """
    base = sorted(glob.glob(os.path.join(baseline_dir, "slide-*.png")), key=_slide_sort_key)
    after = sorted(glob.glob(os.path.join(after_dir, "slide-*.png")), key=_slide_sort_key)
    if not base and not after:
        raise RenderQAError(
            f"baseline 与 after 都没有 slide-*.png，无法比对：{baseline_dir} / {after_dir}")
    if not base:
        raise RenderQAError(f"baseline 目录没有 slide-*.png：{baseline_dir}")
    if not after:
        raise RenderQAError(f"after 目录没有 slide-*.png：{after_dir}")
    if threshold < 0:
        raise RenderQAError(f"threshold 必须 >= 0：{threshold}")

    base_names = [os.path.basename(path) for path in base]
    after_names = [os.path.basename(path) for path in after]
    if len(base) != len(after):
        raise RenderQAError(f"页数不一致：baseline={len(base)} after={len(after)}")
    if base_names != after_names:
        missing = sorted(set(base_names) - set(after_names))
        extra = sorted(set(after_names) - set(base_names))
        raise RenderQAError(f"页文件名不一致：缺={missing} 多={extra}")

    diffdir = None
    if outdir:
        diffdir = os.path.join(os.path.abspath(outdir), _DIFF_SUBDIR)
        try:
            os.makedirs(diffdir, exist_ok=True)
            for old in glob.glob(os.path.join(diffdir, "diff-*.png")):
                os.remove(old)
        except OSError as exc:
            raise RenderQAError(f"无法准备差异图目录 {diffdir}：{exc}") from exc

    results = []
    ok = True
    for base_path, after_path in zip(base, after):
        name = os.path.basename(base_path)
        try:
            with Image.open(base_path) as image_a, Image.open(after_path) as image_b:
                a = image_a.convert("RGB")
                b = image_b.convert("RGB")
        except Exception as exc:  # 图片解码边界
            raise RenderQAError(f"{name} 无法读取：{exc}") from exc

        diff_image = None
        if a.size != b.size:
            ratio = 1.0
            over = True
            note = f"size {a.size} vs {b.size}"
        else:
            diff_image = ImageChops.difference(a, b)
            if diff_image.getbbox() is None:
                ratio = 0.0
            else:
                mask = _changed_mask(diff_image)
                total = a.size[0] * a.size[1]
                ratio = mask.histogram()[255] / float(total)
            over = ratio > threshold
            note = ""

        ok = ok and not over
        item = {"page": name, "ratio": round(ratio, 6), "over": over, "note": note}
        results.append(item)
        print(f"{'DIFF' if over else 'same'} {name} {ratio * 100:.3f}% {note}".rstrip())

        if over and diff_image is not None and diffdir:
            diff_path = os.path.join(diffdir, "diff-" + name)
            try:
                diff_image.save(diff_path)
            except OSError as exc:
                raise RenderQAError(f"{name} 的差异图写入失败：{exc}") from exc
            item["diff"] = diff_path

    return results, ok


# ---------------------------------------------------------------- CLI


def _parse_args(argv):
    ap = argparse.ArgumentParser(description="渲染并做像素回归")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--baseline", help="基线目录；给出时做逐页差异")
    ap.add_argument("--dpi", type=int, default=150)
    ap.add_argument("--threshold", type=float, default=0.001,
                    help="允许出现差异的像素比例（0 = 逐像素严格比对）")
    ap.add_argument("--engine", choices=("powerpoint", "libreoffice"),
                    default="powerpoint",
                    help="渲染引擎；默认 powerpoint，失败即失败，不自动切换")
    ap.add_argument("--json", help="把四态报告写成 JSON")
    args = ap.parse_args(argv)
    if args.dpi <= 0:
        ap.error("--dpi 必须为正整数")
    if not 0.0 <= args.threshold <= 1.0:
        ap.error("--threshold 是差异像素比例，必须在 [0, 1] 之间")
    return args


def _finish(args, checks, *, engine=None, pages=0, results=None):
    """汇总四态、按需写 JSON，返回退出码。"""
    report = {
        "deck": os.path.abspath(args.deck),
        "out": os.path.abspath(args.out),
        "baseline": os.path.abspath(args.baseline) if args.baseline else None,
        "engine": engine,
        "dpi": args.dpi,
        "threshold": args.threshold,
        "pages": pages,
        "results": results or [],
        "checks": checks,
        **summarize(checks),
        "skipped": [],
    }
    if args.json:
        try:
            safeio.atomic_write_json(args.json, report, backup_suffix=".pre-renderqa")
        except (safeio.SafeIOError, OSError) as exc:
            print(f"[fail] 写报告 {args.json} 失败：{exc}")
            return 1
    return 1 if report["failed"] else 0


def main(argv=None):
    """CLI 入口；返回进程退出码（0 = 无 FAIL，1 = 有 FAIL 或运行错误）。"""
    args = _parse_args(argv)
    checks = []

    if args.json:
        try:
            safeio.require_distinct([(args.deck, args.json)], context="render_qa --deck/--json")
        except safeio.SafeIOError as exc:
            print(f"[fail] {exc}")
            checks.append(add_status("json_distinct", FAIL, str(exc)))
            return 1

    # baseline 与 out 是同一目录时，渲染会先覆盖基线，比对必然「相同」；同时先校验基线存在且非空，避免白渲染。
    if args.baseline:
        try:
            conflict = safeio.same_path(args.baseline, args.out)
            detail = "--baseline 与 --out 指向同一目录，渲染产物会覆盖基线"
        except OSError as exc:
            conflict = True
            detail = f"无法确认 --baseline 与 --out 是否同一目录：{exc}"
        if conflict:
            print(f"[fail] {detail}")
            checks.append(add_status("baseline_distinct", FAIL, detail))
            return _finish(args, checks)
        if not os.path.isdir(args.baseline) or not glob.glob(os.path.join(args.baseline, "slide-*.png")):
            detail = f"--baseline 目录不存在或不含 slide-*.png：{args.baseline}"
            print(f"[fail] {detail}")
            checks.append(add_status("baseline_valid", FAIL, detail))
            return _finish(args, checks)

    try:
        paths, engine = render(args.deck, args.out, args.dpi, engine=args.engine)
    except (RenderQAError, safeio.SafeIOError, OSError) as exc:
        print(f"[fail] {exc}")
        checks.append(add_status("render", FAIL, str(exc)))
        return _finish(args, checks, engine=args.engine)

    checks.append(add("render", True, f"engine={engine} pages={len(paths)}"))

    if not args.baseline:
        return _finish(args, checks, engine=engine, pages=len(paths))

    try:
        results, ok = compare(args.baseline, args.out, args.threshold, args.out)
    except RenderQAError as exc:
        print(f"[fail] {exc}")
        print("SUMMARY pages=0 pass=False")
        checks.append(add_status("pixel_compare", FAIL, str(exc)))
        return _finish(args, checks, engine=engine, pages=len(paths))

    for item in results:
        detail = f"ratio={item['ratio']} threshold={args.threshold}"
        if item.get("note"):
            detail += f" {item['note']}"
        checks.append(add(item["page"], not item["over"], detail))

    print(f"SUMMARY pages={len(results)} pass={ok}")
    return _finish(args, checks, engine=engine, pages=len(results), results=results)


if __name__ == "__main__":
    sys.exit(main())
