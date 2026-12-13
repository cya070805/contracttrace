# -*- coding: utf-8 -*-
"""构造一次“新材料进来”的变更场景：在 03_电话及会议纪要.md 末尾追加 MTG-02。"""
import os, shutil

SRC, DST = "资料", "资料_变更"
if os.path.isdir(DST):
    shutil.rmtree(DST)
shutil.copytree(SRC, DST)

addition = """
## MTG-02 补充确认（乙方回函盖章）

- **时间**　2026 年 11 月 26 日 15:20
- **参与人**　林岚（甲方采购）、赵凯（园区对接人）
- **签约主体**　乙方全称：资阳园区综合服务有限公司；住所：资阳市雁江区兴业路 18 号；开票资料随签署件一并提供。
- **付款**　双方确认首付款按签署后五个工作日内支付 80% 执行，甲方财务已确认并完成审批。
- **报修**　乙方书面确认紧急报修 2 小时内到场，夜间联系人由园区值班经理担任。
- **附件一**　乙方确认附件一《服务内容及验收标准》已签章，作为签署件一并交换。
"""

p = os.path.join(DST, "03_电话及会议纪要.md")
txt = open(p, encoding="utf-8").read().rstrip() + "\n" + addition
open(p, "w", encoding="utf-8").write(txt)
print("已生成变更材料目录:", DST)
print("追加段落: MTG-02（4 项事实）")
