"""Build a self-contained 60FPS interactive HTML Resume Screening Funnel + Excel-ready CSV."""
import argparse
import csv
import json
import random
import sys
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = ROOT / "templates" / "funnel_template.html"

DOUBAO_HINT = """
====================================================================
  ResumeFunnelAI · 电脑版豆包「工作」模式专属技能
--------------------------------------------------------------------
  未检测到由豆包工作生成的 results.json 打分文件。
  请打开电脑版豆包 -> 切换顶部「工作」模式 -> 拖入简历文件夹调用本技能。
  （如需先预览可视化漏斗示例效果，可追加 --demo 参数。）
====================================================================
""".strip()

TOP_19 = [
    ("林知夏", 94, "前大厂 · AI工作流", "复旦硕士", "5年", "上海",
     {"match": 96, "exp": 95, "edu": 94, "potential": 92},
     ["主导从0到1的企业级AI数据分析平台，年ARR突破3200万", "精通SQL/Python与漏斗归因，推动核心付费转化提升41%"],
     "需进一步确认跨研发与商业化团队的直接管理幅度",
     "复盘一个你主导推进、但中途研发资源被砍半的关键项目，如何做取舍？"),
    ("周明远", 92, "B端SaaS · 增长PM", "浙大本科", "6年", "杭州",
     {"match": 93, "exp": 94, "edu": 91, "potential": 90},
     ["负责CRM核心模块重构，客户续约率由81%提升至94%", "有完整百万级大客户售前方案与交付闭环经验"],
     "AI原生产品实操周期相对较短（约1年）",
     "面对大客户个性化定制诉求与标准产品路线冲突时，你的判断框架是什么？"),
    ("陈思琪", 91, "智能办公 · 资深PM", "上交硕士", "4年", "上海",
     {"match": 92, "exp": 90, "edu": 95, "potential": 92},
     ["打造协作文档智能助手，月活达180万，留存+28%", "具备极强的需求拆解与原型审美能力"],
     "商业化变现定价直接操盘经验较少",
     "如果让你给AI办公新功能设计首期免费与付费切分点，你会怎么定？"),
    ("顾承泽", 90, "数据中台 · 负责人", "南大硕士", "7年", "南京",
     {"match": 90, "exp": 93, "edu": 90, "potential": 87},
     ["带队8人完成零售集团BI看板全链路搭建", "擅长复杂多源数据建模与指标体系治理"],
     "薪资预期可能接近岗位预算上限",
     "带8人团队期间，你是如何平衡自己做一线原型与辅导下属的？"),
    ("苏晚晴", 89, "AI Agent · 产品", "武大本科", "4年", "深圳",
     {"match": 91, "exp": 87, "edu": 88, "potential": 93},
     ["独立设计多智能体自动化工作流，客户单次耗时降低72%", "对大模型提示词评测与幻觉治理有落地方法论"],
     "传统大型政企客户打单经验偏少",
     "如何量化评估一个AI工作流技能的真实可用率与ROI？"),
    ("陆景行", 88, "电商SaaS · 策略", "中科大", "5年", "合肥",
     {"match": 88, "exp": 89, "edu": 92, "potential": 86},
     ["搭建智能选品与动态定价引擎，GMV同比+34%", "A/B实验体系扎实，数据敏感度突出"],
     "需核实从策略转向偏交互型工具产品的适应意愿",
     "分享一次A/B实验指标显著为正，但最终你决定不予全量上线的案例。"),
    ("许安然", 87, "HR SaaS · 资深", "人大硕士", "5年", "北京",
     {"match": 89, "exp": 88, "edu": 90, "potential": 84},
     ["深耕招聘ATS与人才评估系统，极懂HR真实痛点", "服务过40+家千人规模企业客户，口碑极佳"],
     "偏向垂直业务，通用AI平台视野需进一步考察",
     "在招聘初筛场景中，HR最担心AI漏掉哪类候选人？产品上怎么兜底？"),
    ("谢宇轩", 86, "云协作 · B端PM", "北航本科", "4年", "北京",
     {"match": 86, "exp": 86, "edu": 89, "potential": 86},
     ["负责审批流与自动化触发器，日均执行量破千万次", "技术背景出身，与研发沟通效率极高"],
     "C端增长和品牌传播视角相对偏弱",
     "如何设计低门槛的自动化配置界面，让完全不懂代码的业务人员1分钟上手？"),
    ("沈佳宜", 85, "商业化 · 增长", "中山硕士", "4年", "广州",
     {"match": 85, "exp": 86, "edu": 86, "potential": 85},
     ["操盘会员订阅漏斗优化，年化增收1400万元", "擅长用户分层与私域激活转化"],
     "偏商业化，底层产品架构设计经历较少",
     "如果一款工具产品下载量高但次日留存低，你前一周会重点排查什么？"),
    ("唐子墨", 84, "低代码 · 产品", "华科本科", "5年", "武汉",
     {"match": 84, "exp": 85, "edu": 86, "potential": 83},
     ["主导表单引擎与可视化图表组件库升级", "跨端桌面客户端（Electron）迭代经验丰富"],
     "近年主要维护成熟产品，从0到1爆发案例偏少",
     "你认为桌面端AI客户端相比纯网页端，最大的体验护城河是什么？"),
    ("叶清欢", 83, "AIGC工具 · PM", "同济本科", "3年", "上海",
     {"match": 84, "exp": 80, "edu": 88, "potential": 89},
     ["负责AI生图与模板广场，单月自然裂变增长22%", "审美在线，对爆款内容与社交传播有直觉"],
     "工作年限刚满3年，复杂B端权限体系经验略浅",
     "你觉得什么样的AI产出物最容易让用户主动转发给同事或朋友？"),
    ("傅斯年", 82, "金融科技 · PM", "央财硕士", "4年", "北京",
     {"match": 81, "exp": 84, "edu": 87, "potential": 80},
     ["主导财务自动对账与风控报表系统上线", "逻辑严谨，对数据准确率与合规边界把控极强"],
     "金融节奏偏稳，需确认对互联网高速迭代的适应度",
     "面对高准确率要求的财务/业务数据，AI介入时应该设置哪几道校验关卡？"),
    ("姜若琳", 81, "教育SaaS · PM", "北师大", "4年", "北京",
     {"match": 82, "exp": 81, "edu": 84, "potential": 81},
     ["搭建教研素材库与智能排课调度系统", "擅长把复杂规则转化为直观易懂的向导界面"],
     "跨行业迁移需一定业务熟悉周期",
     "举例说明你如何通过一次用户访谈推翻了自己原本的产品假设。"),
    ("程逸飞", 80, "供应链 · 数据PM", "川大本科", "5年", "成都",
     {"match": 79, "exp": 82, "edu": 81, "potential": 79},
     ["负责库存预警与智能补货看板，损耗降低16%", "推动力强，能深入一线门店调研痛点"],
     "文档沉淀与抽象复用能力可进一步核实",
     "一线员工抗拒使用新数字化工具时，你从产品层面做过哪些破冰设计？"),
    ("温书瑶", 79, "内容平台 · 策略", "厦大本科", "3年", "厦门",
     {"match": 80, "exp": 77, "edu": 83, "potential": 84},
     ["参与推荐冷启动与标签体系建设，CTR+12%", "学习能力强，业余独立开发过多款开源小工具"],
     "B端SaaS完整商业闭环经验尚需补齐",
     "聊聊你业余做过的最满意的一个小工具，用户反馈最好和最差的点是什么？"),
    ("韩叙白", 78, "企服中台 · PM", "西交本科", "4年", "西安",
     {"match": 78, "exp": 79, "edu": 84, "potential": 76},
     ["负责权限中心、审计日志与开放API平台", "稳定性与异常处理思维非常扎实"],
     "创新型前台交互亮点相对不多",
     "在设计面向外部开发者的开放技能接口时，最容易踩的3个坑是什么？"),
    ("秦慕言", 77, "零售数字 · PM", "东南本科", "4年", "南京",
     {"match": 77, "exp": 78, "edu": 82, "potential": 76},
     ["负责连锁门店POS与日报自动推送系统", "交付口碑好，客户满意度连续4季度超95%"],
     "AI相关项目目前仍停留在POC验证阶段",
     "如果要把门店日报升级成AI自动经营诊断，你会先做哪3个核心洞察？"),
    ("白露微", 76, "CRM增长 · PM", "山大硕士", "3年", "济南",
     {"match": 77, "exp": 75, "edu": 80, "potential": 81},
     ["优化销售线索评分与跟进提醒，成交周期-18%", "数据分析扎实，熟练使用Tableau与Python"],
     "独立主导大型跨部门项目的经验较少",
     "销售团队觉得你的线索打分不准时，你会如何用数据和案例说服他们？"),
    ("宋知行", 75, "工具应用 · PM", "天大本科", "3年", "天津",
     {"match": 75, "exp": 75, "edu": 81, "potential": 79},
     ["负责跨平台效率插件与快捷指令系统", "对用户操作路径极度敏感，擅长减少冗余点击"],
     "刚好踩在75分及格线，需重点核实深度思考能力",
     "拆解一款你日常使用频率最高的效率软件，指出它目前最该删掉的功能。"),
]

SURNAMES = list("王李张刘陈杨黄赵周吴徐孙马朱胡林郭何高罗郑梁谢宋唐许邓冯韩曹曾彭萧蔡潘田董袁于余叶蒋杜苏魏程吕丁沈任姚卢傅钟姜崔谭廖范汪陆金石戴贾韦夏邱方侯邹熊孟秦白江阎薛尹段雷黎史龙陶贺顾毛郝龚邵万钱严赖武戴莫孔")
GIVENS = [
    "伟", "芳", "娜", "敏", "静", "强", "磊", "洋", "勇", "艳", "杰", "涛", "明", "超", "秀", "霞", "平", "刚",
    "宇", "浩", "博", "文", "涵", "欣", "悦", "晨", "阳", "轩", "睿", "嘉", "怡", "然", "琪", "琳", "帆", "宁",
    "子豪", "浩宇", "雨桐", "梓萱", "一诺", "欣怡", "思远", "俊杰", "博文", "诗涵", "明哲", "宇航", "可馨", "佳宁",
    "志强", "建国", "晓峰", "婷婷", "倩倩", "佳伟", "海涛", "瑞雪", "飞扬", "天宇", "晨曦", "文静", "志明", "晓梅",
]
REJECT_ROLES = [
    ("餐饮店长", "大专", "4年", "行业背景与B端软件差异较大，缺少互联网产品经历"),
    ("新媒体编辑", "本科", "2年", "偏内容撰写与排版，缺少产品规划与数据分析经验"),
    ("行政专员", "大专", "3年", "主要负责日常事务与考勤，与产品经理JD不匹配"),
    ("电话销售", "大专", "2年", "缺少软件需求拆解、原型设计及项目管理经历"),
    ("平面设计", "本科", "3年", "具备视觉功底，但无独立负责产品迭代与指标经验"),
    ("客服主管", "大专", "5年", "熟悉售后流程，但缺少技术协作与SQL数据能力"),
    ("仓储物流", "大专", "3年", "偏线下履约执行，与数字化/AI产品岗位匹配度低"),
    ("应届实习", "本科", "0年", "缺少完整上线项目与3年以上核心岗位经验"),
    ("前台接待", "大专", "2年", "工作内容与目标岗位核心能力要求偏差较大"),
    ("房产经纪", "大专", "3年", "偏线下撮合销售，未体现产品设计或SaaS经验"),
    ("门店导购", "大专", "2年", "缺少互联网工具及数据分析相关项目背书"),
    ("初级测试", "本科", "1年", "偏功能点检，缺少商业目标拆解与需求定义经验"),
    ("电商美工", "大专", "3年", "以详情页制作为主，无产品全生命周期操盘经历"),
    ("短视频剪辑", "本科", "2年", "偏后期制作，未展示B端业务理解与数据驱动能力"),
    ("会展执行", "本科", "2年", "偏线下活动落地，缺少软件产品化思维与工具技能"),
    ("人事助理", "本科", "1年", "年限不足且偏基础事务，未达到高级PM要求"),
    ("市场地推", "大专", "3年", "偏渠道推广，缺少原型交互与系统架构经验"),
    ("社群运营", "本科", "1年", "工作年限较短，未独立主导过复杂功能模块"),
]
CITIES = ["上海", "北京", "深圳", "杭州", "广州", "成都", "南京", "武汉", "苏州", "西安", "重庆", "长沙"]


def build_demo_data():
    rng = random.Random(20261216)
    items = []
    # 19 standout candidates
    for tup in TOP_19:
        name, score, tag, edu, exp, city, dims, hi, risk, q = tup
        items.append({
            "name": name, "file": f"{name}_简历.pdf", "score": score,
            "tag": tag, "edu": edu, "exp": exp, "city": city,
            "dims": dims, "highlights": hi, "risks": risk, "question": q,
        })
    # 181 realistic <75 candidates
    used = {x["name"] for x in items}
    while len(items) < 200:
        nm = rng.choice(SURNAMES) + rng.choice(GIVENS)
        if nm in used:
            continue
        used.add(nm)
        role, edu, exp, reason = rng.choice(REJECT_ROLES)
        sc = rng.randint(28, 72)
        items.append({
            "name": nm, "file": f"{nm}_简历.pdf", "score": sc,
            "tag": f"{exp} · {role}", "edu": edu, "exp": exp, "city": rng.choice(CITIES),
            "dims": {
                "match": max(20, sc + rng.randint(-10, 6)),
                "exp": max(20, sc + rng.randint(-8, 10)),
                "edu": rng.randint(50, 78) if edu == "本科" else rng.randint(38, 60),
                "potential": max(25, sc + rng.randint(-6, 12)),
            },
            "highlights": ["基础简历信息完整，具备一定职场沟通与执行配合度"],
            "risks": reason,
            "question": "如转岗方向确有强烈意愿，可重点考察其自学产品作品集与项目复盘。",
        })
    # Deterministic engaging order: sprinkle top candidates naturally so first 15 cards immediately show BOTH pass & eject!
    passed = items[:19]
    rejected = items[19:]
    rng.shuffle(rejected)
    # Place passed candidates at visually pleasing indices across 0..197 (first one at index 1, second at 4, last at 195)
    pass_slots = [1, 4, 8, 13, 19, 27, 36, 48, 60, 73, 88, 102, 117, 132, 146, 160, 174, 186, 195]
    ordered = [None] * 200
    for slot, cand in zip(pass_slots, passed):
        ordered[slot] = cand
    ri = 0
    for i in range(200):
        if ordered[i] is None:
            ordered[i] = rejected[ri]
            ri += 1
        ordered[i]["id"] = i + 1

    return {
        "job_title": "高级产品经理（AI / B端SaaS）",
        "threshold": 75,
        "is_demo": True,
        "candidates": ordered,
    }


def export_csv(data: dict, csv_path: Path):
    th = int(data.get("threshold", 75))
    cands = sorted(data.get("candidates", []), key=lambda c: (-int(c.get("score", 0)), int(c.get("id", 0))))
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["序号", "编号", "姓名", "综合评分", "筛选结论", "标签/背景", "学历", "经验", "城市", "核心亮点", "风险提示", "建议面试题", "原文件名"])
        for rank, c in enumerate(cands, 1):
            sc = int(c.get("score", 0))
            status = "通过·建议进面" if sc >= th else "淘汰"
            w.writerow([
                rank, f"#{int(c.get('id', 0)):03d}", c.get("name", ""), sc, status,
                c.get("tag", ""), c.get("edu", ""), c.get("exp", ""), c.get("city", ""),
                "；".join(c.get("highlights") or []), c.get("risks", ""), c.get("question", ""), c.get("file", ""),
            ])


def main():
    parser = argparse.ArgumentParser(description="Build interactive HTML funnel report and Excel CSV.")
    parser.add_argument("--input", "-i", help="Path to results.json produced by Doubao Work.")
    parser.add_argument("--output-dir", "-o", default=".", help="Directory for output HTML & CSV.")
    parser.add_argument("--demo", action="store_true", help="Build clearly-labeled 200-resume sample preview.")
    parser.add_argument("--open", action="store_true", help="Open generated HTML report in browser.")
    args = parser.parse_args()

    if args.demo:
        data = build_demo_data()
    elif args.input and Path(args.input).exists():
        data = json.loads(Path(args.input).read_text(encoding="utf-8"))
    else:
        print(DOUBAO_HINT)
        sys.exit(1)

    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    html_path = out_dir / "简历筛选漏斗报告.html"
    csv_path = out_dir / "面试推荐名单.csv"

    tpl = TEMPLATE_PATH.read_text(encoding="utf-8")
    payload_json = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    html_out = tpl.replace("__RESUME_DATA_JSON__", payload_json)
    html_path.write_text(html_out, encoding="utf-8")
    export_csv(data, csv_path)

    th = int(data.get("threshold", 75))
    cands = data.get("candidates", [])
    n_pass = sum(1 for c in cands if int(c.get("score", 0)) >= th)
    print(f"REPORT_OK: total={len(cands)} | pass(>={th})={n_pass} | reject={len(cands)-n_pass}")
    print(f"  HTML: {html_path}")
    print(f"  CSV : {csv_path}")

    if args.open:
        webbrowser.open(html_path.resolve().as_uri())


if __name__ == "__main__":
    main()
