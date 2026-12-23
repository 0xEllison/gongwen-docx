#!/usr/bin/env python3
"""列出公文字体匹配结果，仅为使用 Fontconfig 的渲染进程创建临时配置。"""
import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path, help="工作区中待创建的临时 .conf 文件")
    args = parser.parse_args()
    if not shutil.which("fc-list"):
        sys.exit("未找到 fc-list，请直接检查本机字体或查看软件的字体替换提示。")
    listing = subprocess.check_output(
        ["fc-list", "-f", "%{family}\\t%{file}\\n", ":lang=zh"], encoding="utf-8"
    )
    families = {}
    for line in listing.splitlines():
        names, sep, file = line.partition("\t")
        if sep and Path(file).is_file():
            for name in names.split(","):
                families[name.strip()] = Path(file).parent
    serif = ("Noto Serif CJK SC", "Source Han Serif SC", "Songti SC", "SimSun")
    sans = ("Noto Sans CJK SC", "Source Han Sans SC", "PingFang SC", "WenQuanYi Micro Hei")
    choices = {
        "方正小标宋_GBK": ("方正小标宋GBK", *serif),
        "仿宋_GB2312": ("仿宋GB2312", "FangSong_GB2312", "STFangsong", "FangSong", *serif),
        "黑体": ("SimHei", "STHeiti", "Heiti SC", *sans),
        "楷体_GB2312": ("楷体GB2312", "KaiTi_GB2312", "STKaiti", "Kaiti SC", "KaiTi", *serif),
    }
    config = ET.Element("fontconfig")
    dirs = set()
    for original, options in choices.items():
        found = next((x for x in (original, *options) if x in families), None)
        if found is None:
            sys.exit(f"未找到可用于 {original} 的中文字体，请检查渲染环境。")
        dirs.add(families[found])
        if original == found:
            print(f"{original} 已匹配")
        else:
            alias = ET.SubElement(config, "alias", binding="strong")
            ET.SubElement(alias, "family").text = original
            ET.SubElement(ET.SubElement(alias, "prefer"), "family").text = found
            print(f"{original} 未同名匹配，仅预览时选用 {found}")
    for directory in sorted(dirs):
        ET.SubElement(config, "dir").text = str(directory)
    target = args.config.resolve()
    ET.SubElement(config, "cachedir").text = str(target.parent / "font-cache")
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        sys.exit("配置文件已存在，请改用新的文件名。")
    with target.open("xb") as out:
        ET.ElementTree(config).write(out, encoding="utf-8", xml_declaration=True)
    print(f"预览配置已写入 {target}，未更改系统设置或文档。")


if __name__ == "__main__":
    main()
