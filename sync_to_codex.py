#!/usr/bin/env python
"""Sync the self-contained skill into the Codex skills dir.

Canonical source = THIS repo (where Claude develops).
Target = ~/.codex/skills/ultimate-consulting-pack  (the Codex copy).

Mirrors the library dirs + the root python modules so new/changed files are copied and files
deleted in the repo are removed from the Codex copy. Large/regenerable build artifacts (renders,
_assets, .pptx) are skipped. Run after extending the pack:
    python sync_to_codex.py            # apply
    python sync_to_codex.py --dry-run  # preview only
    python sync_to_codex.py --reverse  # pull Codex edits back (rare)
"""
import argparse, filecmp, os, shutil, sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

REPO = os.path.dirname(os.path.abspath(__file__))
CODEX = os.path.expanduser("~/.codex/skills/ultimate-consulting-pack")
DIRS = ["components", "reference", "scripts", "themes", "build", "agents", "commands", ".claude-plugin"]
ROOT_FILES = ["theme_engine.py", "firm_furniture.py", "SKILL.md", "README.md", "requirements.txt"]
SKIP_DIRS = {"__pycache__", ".ipynb_checkpoints", "_assets", "render", "render_200",
             "_test_render", "_test_furniture", "_louser"}
SKIP_EXT = {".pyc", ".pyo", ".pptx", ".pdf"}
SKIP_PNG_UNDER = {"build"}  # don't ship rendered PNGs; keep PNGs elsewhere (none currently)


def rel_files(root, ship_png=True):
    out = set()
    if not os.path.isdir(root):
        return out
    for dp, dns, fns in os.walk(root):
        dns[:] = [d for d in dns if d not in SKIP_DIRS]
        for fn in fns:
            ext = os.path.splitext(fn)[1]
            if ext in SKIP_EXT:
                continue
            if not ship_png and ext.lower() == ".png":
                continue
            out.add(os.path.relpath(os.path.join(dp, fn), root))
    return out


def mirror_dir(sub, src_root, dst_root, dry):
    s_root, d_root = os.path.join(src_root, sub), os.path.join(dst_root, sub)
    ship_png = sub not in SKIP_PNG_UNDER
    src, dst = rel_files(s_root, ship_png), rel_files(d_root, ship_png)
    copied = removed = same = 0
    for rel in sorted(src):
        s, d = os.path.join(s_root, rel), os.path.join(d_root, rel)
        if os.path.exists(d) and filecmp.cmp(s, d, shallow=False):
            same += 1; continue
        if not dry:
            os.makedirs(os.path.dirname(d), exist_ok=True)
            shutil.copy2(s, d)
        copied += 1
    for rel in sorted(dst - src):
        if not dry:
            os.remove(os.path.join(d_root, rel))
        removed += 1
    return copied, removed, same


def mirror_files(names, src_root, dst_root, dry):
    c = s = 0
    for fn in names:
        src = os.path.join(src_root, fn)
        if not os.path.exists(src):
            continue
        dst = os.path.join(dst_root, fn)
        if os.path.exists(dst) and filecmp.cmp(src, dst, shallow=False):
            s += 1; continue
        if not dry:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        c += 1
    return c, s


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--reverse", action="store_true")
    a = ap.parse_args()
    src, dst = (CODEX, REPO) if a.reverse else (REPO, CODEX)
    os.makedirs(dst, exist_ok=True)
    print(f"source : {src}")
    print(f"target : {dst}")
    print("--- DRY RUN ---\n" if a.dry_run else "")
    tot = [0, 0, 0]
    for sub in DIRS:
        c, r, s = mirror_dir(sub, src, dst, a.dry_run)
        flag = "  <-- changes" if (c or r) else ""
        print(f"  {sub:14s} copied {c:3d}  removed {r:3d}  unchanged {s:3d}{flag}")
        tot[0] += c; tot[1] += r; tot[2] += s
    c, s = mirror_files(ROOT_FILES, src, dst, a.dry_run)
    print(f"  {'(root files)':14s} copied {c:3d}  unchanged {s:3d}")
    tot[0] += c; tot[2] += s
    if not a.dry_run:
        for dp, dns, _ in os.walk(dst):
            for d in list(dns):
                if d in SKIP_DIRS:
                    shutil.rmtree(os.path.join(dp, d), ignore_errors=True)
                    dns.remove(d)
    print(f"\nTotal: copied {tot[0]}, removed {tot[1]}, unchanged {tot[2]}")
    print("Dry run — re-run without --dry-run to apply." if a.dry_run
          else "Sync complete. The Codex skill now matches the repo.")


if __name__ == "__main__":
    main()
