#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Excel 批量重命名工具 —— 从参考列批量重命名文件"""
import pandas as pd, os, argparse, sys
from pathlib import Path

def batch_rename_from_excel(excel_file, sheet_name=None, name_col=None,
                            old_name_col=None, target_dir=None, dry_run=True):
    """
    从 Excel 表格批量重命名文件

    参数：
    - excel_file: Excel 文件路径
    - sheet_name: 工作表名（默认第一个）
    - name_col: 新名称列名（必需）
    - old_name_col: 旧名称列名（可选，用于匹配）
    - target_dir: 目标目录（默认 Excel 所在目录）
    - dry_run: 是否只预览（默认 True）

    返回：成功重命名数量
    """
    df = pd.read_excel(excel_file, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]

    if name_col not in df.columns:
        raise ValueError(f"新名称列 '{name_col}' 不存在，可用列：{list(df.columns)}")
    if old_name_col and old_name_col not in df.columns:
        raise ValueError(f"旧名称列 '{old_name_col}' 不存在，可用列：{list(df.columns)}")

    target_dir = target_dir or str(Path(excel_file).parent)
    target_dir = Path(target_dir)
    if not target_dir.exists():
        target_dir.mkdir(parents=True, exist_ok=True)

    success = 0
    errors = []
    files = {}

    # 先扫描目标目录中的文件
    for f in target_dir.iterdir():
        if f.is_file():
            files[f.name.lower()] = f

    # 逐行处理
    for i, row in df.iterrows():
        new_name = str(row[name_col]).strip()
        if not new_name or new_name == "nan":
            continue

        if old_name_col:
            old_name = str(row[old_name_col]).strip()
            if not old_name or old_name == "nan":
                continue
            old_path = files.get(old_name.lower())
            if not old_path:
                errors.append(f"找不到文件: {old_name}")
                continue
        else:
            # 尝试匹配新名称的旧版（假设只是后缀/扩展名不同）
            base = os.path.splitext(new_name)[0]
            candidates = [f for name, f in files.items() if name.startswith(base)]
            if not candidates:
                errors.append(f"无法匹配文件: {new_name}")
                continue
            old_path = candidates[0]

        new_path = target_dir / new_name
        if old_path == new_path:
            continue

        if dry_run:
            print(f"[预览] {old_path.name} → {new_name}")
            success += 1
        else:
            try:
                old_path.rename(new_path)
                print(f"[成功] {old_path.name} → {new_name}")
                success += 1
            except Exception as e:
                errors.append(f"重命名失败: {old_path.name} → {new_name} ({e})")

    if errors:
        print("\n错误：")
        for e in errors:
            print(f"  • {e}")

    return success

def main():
    parser = argparse.ArgumentParser(description="从 Excel 批量重命名文件")
    parser.add_argument("excel", help="Excel 文件路径")
    parser.add_argument("--sheet", help="工作表名（默认第一个）")
    parser.add_argument("--name-col", required=True, help="新名称列名（必需）")
    parser.add_argument("--old-col", help="旧名称列名（可选，用于匹配）")
    parser.add_argument("--dir", help="目标目录（默认 Excel 所在目录）")
    parser.add_argument("--run", action="store_true", help="真正执行（默认只预览）")
    args = parser.parse_args()

    dry_run = not args.run
    print("模式：", "预览" if dry_run else "执行")

    try:
        n = batch_rename_from_excel(
            args.excel,
            sheet_name=args.sheet,
            name_col=args.name_col,
            old_name_col=args.old_col,
            target_dir=args.dir,
            dry_run=dry_run,
        )
        print(f"\n{'预览' if dry_run else '执行'}完成，共 {n} 个文件")
    except Exception as e:
        print(f"错误: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()