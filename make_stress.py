# -*- coding: utf-8 -*-
"""换数据复测：把“支付 80%”改写成“支付八成”，看规则失效后 LLM 能否接住。"""
import os
import shutil

SRC, DST = "资料", "资料_压力测试"
if os.path.isdir(DST):
    shutil.rmtree(DST)
shutil.copytree(SRC, DST)
shutil.rmtree(os.path.join(DST, "__pycache__"), ignore_errors=True)

p = os.path.join(DST, "03_电话及会议纪要.md")
txt = open(p, encoding="utf-8").read()
txt += """
## MTG-03 与园区方电话确认

- **时间**　2026 年 11 月 26 日 16:40
- **参与人**　林岚（甲方采购）、赵凯（园区对接人）
- **付款**　赵凯答复：首付按八成走，其余按验收节点付。
- **报修**　夜间故障两小时内必须到场，这条他们认。
- **主体**　乙方签约名称叫资阳园区综合服务有限公司。
"""
open(p, "w", encoding="utf-8").write(txt)
print("已生成", DST)
