# 上游来源

slide_text.py 取自 [Anthropic skills](https://github.com/anthropics/skills/blob/719bc4d770751e89b8937629f83a2f87bcdef070/skills/pptx/scripts/slide_text.py)，上游原件 SHA-256 为 0deab09d4ae494411ee893f9c69fffc19fe264a6053990a2f066334c0d88d422。上游 LICENSE.txt 随附为 [LICENSE.md](LICENSE.md)。运行依赖 python-pptx，不随包安装。

本地兼容调整仅增加 from __future__ import annotations，避免 Python 3.8 在导入时求值 list[str]。
