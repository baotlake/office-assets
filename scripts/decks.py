"""Six decks, each with its own colours, cover and card style, on the layouts of slides.py."""
from common import pick
from slides import A1, A2, A3, A4, CENTER, DEEP, GREY, INK, LINE, M, MIDDLE, RIGHT, SOFT, WHITE, Deck


def theme(ink, deep, soft, *accents, paper="FFFFFF"):
    keys = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
    return dict(zip(keys, (ink, paper, deep, soft, *accents, accents[0], accents[4])))


def work_report(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Deck(lang, "work-report", p("Quarterly Work Report", "季度工作汇报"),
             theme("27303F", "0B2E6B", "F1F5FC", "1F5FD6", "0E8FA8", "5A55C8", "C2571A", "6B7688", "CBD5E6"), "bar", "top")
    s = d.slide(p("Quarterly\nWork Report", "季度工作汇报"), (.9, 2.3, 7.2, 2.0), 50, WHITE, DEEP)
    for size, color, alpha in ((7.4, A1, 45), (5.4, A1, 75), (3.4, A2, 100), (1.5, WHITE, 100)):
        d.shape(s, 11.2 - size / 2, 4.3 - size / 2, size, size, color, M.OVAL, alpha)
    d.shape(s, .9, 1.95, .9, .08, A2)
    d.text(s, .9, 4.45, 7, .5, p("Results, lessons and next steps", "成果、复盘与下一步计划"), 20, LINE)
    d.text(s, .9, 6.5, 7, .4, p("Department   |   Your Name   |   Q1 2027", "部门名称   |   汇报人   |   2027 年第一季度"), 13, LINE)
    d.agenda(p("Agenda", "目录"), p(["Key results", "Progress on goals", "What went well, what did not", "Plan for next quarter", "Support we need"],
                                 ["核心成果", "目标完成情况", "亮点与不足", "下季度计划", "需要的支持"]))
    d.stats(p("We beat three of four targets this quarter", "本季度四项指标，三项超额完成"), p(
        [("Revenue", "$1.24M", "+24% against last quarter"), ("New customers", "312", "Target was 280"), ("Satisfaction", "94%", "Up 3 points since January"), ("Delivery on time", "88%", "Target was 92%")],
        [("营业收入", "824 万", "环比增长 24%"), ("新增客户", "312 家", "目标 280 家"), ("客户满意度", "94%", "较年初提升 3 个百分点"), ("按期交付率", "88%", "目标 92%，尚有差距")]), p("Replace the figures with your own", "请替换为您的实际数据"))
    d.chart(p("Revenue grew every month since October", "收入自去年 10 月起逐月增长"), p(["Oct", "Nov", "Dec", "Jan", "Feb", "Mar"], [f"{i} 月" for i in (10, 11, 12, 1, 2, 3)]),
            [(p("Actual", "实际"), p((310, 335, 358, 382, 405, 453), (206, 223, 238, 254, 269, 301))), (p("Target", "目标"), p((320, 330, 345, 360, 380, 400), (213, 220, 230, 240, 253, 266)))],
            p("$ thousand", "单位：万元"), p([("+46%", "since October"), ("$453k", "best month so far"), ("5", "months above target")], [("+46%", "较去年 10 月"), ("301 万", "单月最高收入"), ("5 个月", "连续超过目标")]), "line")
    d.progress(p("Progress on our goals", "重点目标完成情况"), p(
        [("New website", 100, "Launched on 12 February"), ("Customer portal", 75, "Beta with 20 customers"), ("Partner program", 60, "Six of ten partners signed"), ("Cost review", 35, "Delayed by two weeks")],
        [("官网改版", 100, "2 月 12 日上线"), ("客户自助平台", 75, "20 家客户参与内测"), ("合作伙伴计划", 60, "已签约 6 家，共 10 家"), ("成本复盘", 35, "比计划晚两周")]))
    d.pair(p("What went well, what did not", "亮点与不足"), *p(
        (("What went well", ["Short weekly check-ins kept everyone in step", "Self-service guides cut support requests by 22%", "Two new hires were productive in three weeks"]),
         ("What to improve", ["Estimates were too optimistic for shared work", "Test data arrived late and blocked two releases", "Decisions were not always written down"])),
        (("做得好的", ["每周短会让各组进度保持同步", "自助指南让客服咨询量下降 22%", "两位新同事三周内独立上手"]),
         ("需要改进的", ["跨部门工作的工期估算过于乐观", "测试数据到位晚，影响了两次发布", "部分决定没有及时形成记录"]))))
    d.table(p("Results by team", "各小组业绩"), p(("Team", "Target", "Actual", "Completion", "Change"), ("小组", "目标", "实际", "完成率", "环比")), p(
        [("North", "$400k", "$452k", "113%", "+27%"), ("South", "$350k", "$371k", "106%", "+20%"), ("Online", "$300k", "$318k", "106%", "+31%"), ("Partners", "$110k", "$99k", "90%", "+4%")],
        [("华北区", "260 万", "294 万", "113%", "+27%"), ("华南区", "235 万", "249 万", "106%", "+20%"), ("线上渠道", "200 万", "212 万", "106%", "+31%"), ("合作伙伴", "77 万", "69 万", "90%", "+4%")]), highlight=3)
    d.timeline(p("Plan for next quarter", "下季度工作计划"), p(
        [("April", "Portal launch", "Open the customer portal to everyone"), ("May", "Partner week", "Train and certify ten partners"), ("June", "Cost review", "Agree savings for the second half"), ("End of June", "Half-year report", "Share results and reset targets")],
        [("4 月", "平台上线", "客户自助平台向全部客户开放"), ("5 月", "伙伴培训", "完成 10 家合作伙伴培训与认证"), ("6 月", "成本复盘", "确定下半年降本方案"), ("6 月底", "半年总结", "汇报成果，调整下半年目标")]))
    d.cards(p("Support we need", "需要的支持"), p(
        [("One more tester", "Release testing now waits three days on average."), ("Shared data owner", "A single contact for test data across teams."), ("Budget for training", "$8,000 for the partner week in May.")],
        [("增加一名测试", "目前每次发布平均要等三天。"), ("明确数据负责人", "跨部门测试数据由一人统一对接。"), ("培训预算", "5 月伙伴培训预计需要 5 万元。")]))
    s = d.slide(p("Thank you", "谢谢"), (.9, 2.6, 11.5, 1.3), 54, WHITE, DEEP)
    d.text(s, .9, 4.0, 11, .5, p("Questions and comments are welcome", "欢迎提问与指正"), 20, LINE)
    d.save()


def marketing_plan(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Deck(lang, "marketing-plan", p("Marketing Plan", "市场营销方案"),
             theme("2B2530", "3A1548", "FFF4EA", "D9376E", "7A3FC4", "D2601A", "1D7F86", "7B7280", "E8DCE0"), "rule", "round")
    s = d.slide(p("Marketing\nPlan", "市场营销方案"), (.9, 1.9, 6.6, 2.4), 60 if lang == "en" else 52, DEEP, SOFT)
    d.shape(s, 8.0, 0, 5.34, 7.5, A1)
    d.shape(s, 6.55, 1.3, 2.9, 2.9, A3, M.OVAL)
    d.shape(s, 9.45, 4.2, 3.9, 3.3, DEEP)
    d.shape(s, 9.45, 2.55, 3.3, 3.3, SOFT, M.OVAL)
    d.shape(s, 10.3, 3.4, 1.6, 1.6, A1, M.OVAL)
    d.text(s, .9, 4.5, 5.6, .9, p("Campaign plan for spring 2027", "2027 年春季推广计划"), 20, A1, True)
    d.text(s, .9, 6.5, 6, .4, p("Your Brand   |   Marketing team", "品牌名称   |   市场部"), 13, GREY)
    d.cards(p("Three goals for this campaign", "本次推广的三个目标"), p(
        [("Be known", "Reach 2 million people in our target cities."), ("Be tried", "Bring 15,000 people to a first order."), ("Be kept", "Turn one in three new buyers into regulars.")],
        [("让人知道", "在目标城市触达 200 万人。"), ("让人试用", "带来 1.5 万名首单用户。"), ("让人留下", "三分之一的新用户成为回头客。")]))
    d.pair(p("Who we want to reach", "目标人群画像"), *p(
        (("Busy professionals, 25–35", ["Shop on the phone, mostly after 9 pm", "Trust reviews more than adverts", "Will pay more to save time"]), ("Young families, 30–42", ["Plan the week on Sunday", "Look for healthy and simple choices", "Share tips in local groups"])),
        (("都市白领，25–35 岁", ["晚上 9 点后用手机购物", "相信真实评价多过广告", "愿意为节省时间多付钱"]), ("年轻家庭，30–42 岁", ["习惯周日规划一周采购", "关注健康、省事的选择", "常在社区群里分享经验"]))))
    d.quad(p("Where we stand", "现状分析（SWOT）"), p(
        [("Strengths", ["High repeat rate", "Own delivery in six cities"]), ("Weaknesses", ["Little known outside the home market", "Small content team"]), ("Opportunities", ["Demand for ready meals up 24%", "Local partners want to join"]), ("Threats", ["Two funded competitors", "Advertising prices keep rising"])],
        [("优势", ["复购率高于同行", "六个城市自有配送"]), ("劣势", ["外地知名度低", "内容团队人手少"]), ("机会", ["半成品菜需求增长 24%", "本地商家合作意愿强"]), ("威胁", ["两家获得融资的竞争对手", "广告投放价格持续上涨"])]))
    d.funnel(p("From first look to loyal customer", "从看到到复购的转化目标"), p(
        [("See us", "2,000,000", "Short video, outdoor and search"), ("Visit", "180,000", "Landing page for each city"), ("First order", "15,000", "Welcome offer, free delivery"), ("Order again", "5,000", "Reminder and members' price")],
        [("曝光", "2,000,000", "短视频、户外广告、搜索"), ("访问", "180,000", "每个城市单独的落地页"), ("首单", "15,000", "新人礼与免配送费"), ("复购", "5,000", "到期提醒与会员价")]))
    d.donut(p("Budget by channel", "各渠道预算分配"), p(
        [("Short video", 38, "Creators and paid placement"), ("Search", 24, "Brand and recipe keywords"), ("Outdoor", 18, "Metro stations in two cities"), ("Events", 12, "Tasting days with partners"), ("Reserve", 8, "For what works best")],
        [("短视频", 38, "达人合作与付费投放"), ("搜索", 24, "品牌词与菜谱词"), ("户外广告", 18, "两个城市的地铁站"), ("线下活动", 12, "与商家合办试吃"), ("机动预算", 8, "追加给效果最好的渠道")]), p(("$240k", "total budget"), ("160 万", "总预算")))
    d.gantt(p("Campaign calendar", "推广排期"), p(["Mar", "Apr", "May", "Jun"], ["3 月", "4 月", "5 月", "6 月"]), p(
        [("Creative work", 0, 1, "Concept and filming"), ("Short video", .75, 2.75, "Two films a week"), ("Outdoor", 1, 1.5, "Metro posters"), ("Tasting events", 1.5, 2, "12 events"), ("Members' month", 3, 1, "Members' price")],
        [("创意制作", 0, 1, "策划与拍摄"), ("短视频投放", .75, 2.75, "每周两条"), ("户外广告", 1, 1.5, "地铁海报"), ("试吃活动", 1.5, 2, "共 12 场"), ("会员月", 3, 1, "会员专享价")]))
    d.table(p("How we measure success", "效果衡量指标"), p(("Measure", "Now", "Target", "Checked"), ("指标", "当前", "目标", "检查频率")), p(
        [("People reached", "0.6M", "2.0M", "Weekly"), ("Cost per first order", "$21", "$16", "Weekly"), ("Orders from search", "18%", "25%", "Monthly"), ("Second order in 30 days", "27%", "33%", "Monthly")],
        [("触达人数", "60 万", "200 万", "每周"), ("单个首单成本", "¥140", "¥107", "每周"), ("搜索带来的订单", "18%", "25%", "每月"), ("30 天内复购率", "27%", "33%", "每月")]), highlight=2)
    s = d.slide(p("Let's make some noise", "一起把声量做起来"), (.9, 2.5, 11.5, 1.4), 50, WHITE, A1)
    d.text(s, .9, 4.0, 11, .5, p("Next step: approve the budget by 1 March", "下一步：3 月 1 日前确认预算"), 20, WHITE)
    d.save()


def training(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Deck(lang, "training-course", p("Training Course", "培训课件"),
             theme("24332F", "0F4C3F", "EAF5F0", "17806A", "3A6EA5", "B5651D", "8A4FA0", "667A74", "C6DAD2"), "side", "left")
    s = d.slide(p("Training Course", "培训课件"), (.9, 2.3, 7.4, 1.3), 52, DEEP, SOFT)
    for i, color in enumerate((DEEP, A1, A2, A3)):
        d.shape(s, 8.3 + i * .55, 5.6 - i * 1.35, 5.1 - i * .55, 1.9 + i * 1.35, color)
    for i in range(3):
        d.shape(s, 11.6 + i * .5, .6, .22, .22, A1, M.OVAL)
    d.shape(s, .9, 2.0, .9, .08, A1)
    d.text(s, .9, 3.7, 6.8, .9, p("Giving feedback that helps people grow", "如何给出真正有用的反馈"), 22, A1, True)
    d.text(s, .9, 6.5, 7, .4, p("Trainer: Your Name   |   90 minutes", "讲师：姓名   |   时长 90 分钟"), 13, GREY)
    d.agenda(p("Today", "课程安排"), p(["Why feedback matters", "The three-step method", "Worked example", "Practice in pairs", "Quick check and summary"], ["为什么反馈很重要", "三步反馈法", "案例讲解", "两人一组练习", "小测验与总结"]))
    d.cards(p("After this course you will be able to", "学完本课，您将能够"), p(
        [("Prepare", "Choose the right moment and collect facts first."), ("Say it clearly", "Describe what you saw and why it matters."), ("Follow up", "Agree one next step and check it together.")],
        [("做好准备", "选对时机，先收集事实。"), ("说清楚", "描述看到的行为和带来的影响。"), ("跟进到位", "约定一个下一步，并一起检查。")]))
    d.section("1", p("Why feedback matters", "为什么反馈很重要"), p("People want to know how they are doing, and most hear it too late.", "每个人都想知道自己做得怎样，但大多数人听到得太晚。"))
    d.stats(p("Frequent feedback pays off", "及时反馈带来的改变"), p(
        [("Want more feedback", "65%", "of employees say they get too little"), ("Right moment", "48 h", "after the event works best"), ("Time it takes", "5 min", "is enough for most talks")],
        [("希望更多反馈", "65%", "的员工认为得到的反馈太少"), ("最佳时机", "48 小时", "事情发生后两天内效果最好"), ("所需时间", "5 分钟", "大多数谈话已经足够")]), p("Example figures. Replace with your own source", "示例数据，请替换为您自己的来源"))
    d.steps(p("The three-step method", "三步反馈法"), p(
        [("Situation", ["Say when and where", "One event only", "No \"always\" or \"never\""]), ("Behaviour", ["What you saw or heard", "Facts, not opinions", "Leave motives out"]), ("Impact", ["What it led to", "For the team or customer", "Then ask for their view"])],
        [("情境", ["说明时间和地点", "只谈一件事", "不说“总是”“从不”"]), ("行为", ["讲看到或听到的", "说事实，不下结论", "不猜测动机"]), ("影响", ["带来了什么结果", "对团队或客户的影响", "再听听对方的想法"])]))
    d.pair(p("Hear the difference", "对比一下"), *p(
        (("Hard to use", ["\"Your reports are always late.\"", "\"You need to be more professional.\"", "\"Good job!\""]), ("Easy to act on", ["\"Monday's report came at 4 pm. Sales could not plan the week.\"", "\"In the call you cut in twice. The client stopped sharing.\"", "\"Your summary slide let us decide in ten minutes.\""])),
        (("听完不知道怎么改", ["“你的报告总是迟交。”", "“你应该更专业一点。”", "“干得不错！”"]), ("听完就能行动", ["“周一的报告下午四点才到，销售没法安排一周的工作。”", "“会上你两次打断客户，后来对方就不再多说了。”", "“你那页总结，让我们十分钟就做了决定。”"]))))
    d.cards(p("Practice in pairs, 15 minutes", "两人一组练习（15 分钟）"), p(
        [("Choose", "Pick a real event from last week. Keep it small. 3 minutes."), ("Talk", "One gives feedback in three steps, one listens. 4 minutes each."), ("Reflect", "What was clear? What would you change? 4 minutes.")],
        [("选题", "选一件上周真实发生的小事。3 分钟。"), ("对话", "一人按三步给反馈，一人倾听，然后交换。每人 4 分钟。"), ("复盘", "哪里说得清楚？哪里可以改进？4 分钟。")]))
    d.quad(p("Quick check: which ones follow the method?", "小测验：哪些符合三步法？"), p(
        [("A", ["\"In today's demo you showed the price first. The buyer relaxed.\""]), ("B", ["\"You never listen to the design team.\""]), ("C", ["\"On Friday the file had no names. Maya spent an hour checking.\""]), ("D", ["\"Everyone thinks you are too quiet.\""])],
        [("A", ["“今天演示时你先讲了价格，客户明显放松下来。”"]), ("B", ["“你从来不听设计组的意见。”"]), ("C", ["“周五的文件没写负责人，王敏花了一小时核对。”"]), ("D", ["“大家都觉得你太安静了。”"])]))
    s = d.slide(p("One thing to do this week", "本周就做一件事"), (.9, 2.3, 11.5, 1.3), 46, WHITE, DEEP)
    d.text(s, .9, 3.8, 10.5, 1.0, p("Give one colleague feedback in three steps. Quiz answers: A and C.", "用三步法给一位同事一次反馈。小测验答案：A 和 C。"), 20, LINE)
    d.save()


def thesis(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Deck(lang, "thesis-defense", p("Thesis Defense", "毕业论文答辩"),
             theme("2E2A2A", "5E1224", "F7F2EA", "8C1D35", "2F5D7C", "A06A1B", "4F7048", "7A7270", "DDD2C4"), "rule", "left")
    s = d.slide(p("How Green Space Shapes\nWalking in Mid-Size Cities", "城市绿地对居民\n步行行为的影响研究"), (1.6, 2.1, 10.1, 1.9), 40, DEEP, SOFT, CENTER)
    d.shape(s, .45, .45, 12.43, 6.6, None, line=(A1, 2.25))
    d.shape(s, .6, .6, 12.13, 6.3, None, line=(A3, .75))
    d.text(s, 1.6, 1.25, 10.1, .4, p("UNIVERSITY NAME   ·   DEPARTMENT", "学校名称   ·   学院名称"), 15, A1, True, CENTER)
    d.shape(s, 6.17, 4.25, 1.0, .05, A3)
    d.text(s, 1.6, 4.55, 10.1, .5, p("Master's thesis defense", "硕士学位论文答辩"), 20, INK, align=CENTER)
    d.text(s, 1.6, 5.75, 10.1, .4, p("Student: Your Name     Supervisor: Prof. Name     June 2027", "答辩人：姓名     导师：姓名 教授     2027 年 6 月"), 15, GREY, align=CENTER)
    d.agenda(p("Outline", "目录"), p(["Background and question", "Related work", "Data and method", "Results", "Conclusions and limits"], ["研究背景与问题", "文献综述", "数据与方法", "研究结果", "结论与不足"]))
    d.cards(p("Why this question matters", "研究背景与意义"), p(
        [("Background", "Half of daily trips in mid-size cities are under 3 km, yet most are made by car."), ("Gap", "Earlier studies look at large cities and rarely measure the quality of green space."), ("Question", "Does better green space near home lead to more walking, and for whom?")],
        [("背景", "中等城市约一半的日常出行在 3 公里以内，但多数仍依赖机动车。"), ("空白", "已有研究集中于大城市，较少衡量绿地的质量。"), ("问题", "住所附近绿地质量的提升是否增加步行？对哪些人群更明显？")]))
    d.table(p("What earlier studies found", "文献综述"), p(("Study", "City size", "Method", "Main finding"), ("研究", "城市规模", "方法", "主要结论")), p(
        [("Author A (2018)", "Large", "Survey", "Distance matters most"), ("Author B (2020)", "Large", "GPS tracking", "Shade adds walking time"), ("Author C (2023)", "Mixed", "Panel data", "Effect differs by age"), ("This study", "Mid-size", "Survey and GPS", "Quality and distance")],
        [("作者 A（2018）", "大城市", "问卷调查", "距离影响最大"), ("作者 B（2020）", "大城市", "GPS 轨迹", "遮荫延长步行时间"), ("作者 C（2023）", "混合", "面板数据", "效果因年龄而异"), ("本研究", "中等城市", "问卷 + GPS", "同时考察质量与距离")]), 3.0)
    d.steps(p("Data and method", "数据与研究方法"), p(
        [("Sample", ["1,240 residents", "Three cities", "Ages 18 to 75"]), ("Measure", ["Two weeks of GPS", "Park quality score", "Questionnaire"]), ("Model", ["Multilevel regression", "Controls for income, age and density"]), ("Check", ["Two other buffers", "Results by season"])],
        [("样本", ["1,240 名居民", "三座城市", "18 至 75 岁"]), ("测量", ["两周 GPS 轨迹", "绿地质量评分", "问卷调查"]), ("模型", ["多层线性回归", "控制收入、年龄与密度"]), ("检验", ["更换缓冲区半径", "按季节分组"])]))
    d.chart(p("Better parks go with more walking", "绿地质量越高，步行时间越长"), p(["Very low", "Low", "Medium", "High", "Very high"], ["很低", "较低", "中等", "较高", "很高"]),
            [(p("Minutes", "分钟"), (14, 17, 21, 27, 31))], p("Minutes walked a day, by park quality", "按绿地质量分组的日均步行时间（分钟）"),
            p([("+17 min", "between lowest and highest"), ("p < 0.01", "after all controls"), ("R² = 0.38", "full model")], [("+17 分钟", "最高组与最低组之差"), ("p < 0.01", "加入全部控制变量后"), ("R² = 0.38", "完整模型")]))
    d.chart(p("The effect is strongest for older residents", "对老年居民的影响最明显"), p(["18–34", "35–54", "55–75"], ["18–34 岁", "35–54 岁", "55–75 岁"]),
            [(p("Low quality", "质量较低"), (18, 16, 13)), (p("High quality", "质量较高"), (25, 26, 32))], p("Minutes walked a day", "日均步行时间（分钟）"))
    d.pair(p("Conclusions and limits", "结论与不足"), *p(
        (("Conclusions", ["Quality matters as much as distance", "Older residents gain the most", "Shade and lighting are the cheapest improvements"]), ("Limits and next steps", ["Three cities in one climate zone", "Two weeks of data per person", "Next: follow residents before and after a park is renewed"])),
        (("主要结论", ["绿地质量与距离同样重要", "老年居民受益最大", "遮荫和照明是成本最低的改善方式"]), ("不足与展望", ["仅覆盖同一气候区的三座城市", "每人只有两周数据", "后续将跟踪绿地改造前后的变化"]))))
    s = d.slide(p("Thank you", "感谢各位老师"), (1.6, 2.5, 10.1, 1.3), 48, WHITE, DEEP, CENTER)
    d.shape(s, .45, .45, 12.43, 6.6, None, line=(A3, 1.5))
    d.text(s, 1.6, 3.95, 10.1, .5, p("I look forward to your questions", "恳请批评指正"), 20, LINE, align=CENTER)
    d.save()


def company_profile(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Deck(lang, "company-profile", p("Company Profile", "公司介绍"),
             theme("25313A", "073B4C", "EEF4F5", "0B7A75", "B4501E", "2C6E9B", "6A5D2E", "687780", "C9D6DA"), "band", "solid")
    s = d.slide(p("Company Profile", "公司介绍"), (.9, 1.2, 11, 1.3), 56, WHITE, DEEP)
    d.text(s, .9, 2.6, 10, .6, p("Building better workplaces since 2009", "自 2009 年起，专注打造更好的办公空间"), 22, LINE)
    heights = (1.3, 2.2, 1.7, 3.0, 2.4, 1.5, 2.7, 3.5, 2.1, 1.6, 2.8, 1.9)
    for i, h in enumerate(heights):
        w, color = 13.334 / len(heights), (A1, A3, LINE, A2)[(i * 3 + i // 4) % 4]
        d.shape(s, i * w, 7.5 - h, w, h, color)
        for r in range(int(h / .55)):
            for c in range(2):
                d.shape(s, i * w + .24 + c * .42, 7.5 - h + .28 + r * .55, .2, .24, DEEP if color == LINE else WHITE, alpha=35)
    d.text(s, .9, .6, 8, .4, p("YOUR COMPANY", "您的公司名称"), 15, WHITE, True)
    d.pair(p("About us", "关于我们"), *p(
        (("Who we are", ["A design and build company for offices", "180 people in four cities", "Independent and owned by staff"]), ("What we believe", ["Good space makes good work", "Fixed price, no surprises", "Reuse first, buy new second"])),
        (("我们是谁", ["专注办公空间的设计与施工", "四个城市，180 名员工", "独立经营，员工持股"]), ("我们相信", ["好的空间带来好的工作", "价格透明，没有额外费用", "能再利用的，就不买新的"]))))
    d.stats(p("The company in numbers", "数说公司"), p(
        [("Experience", "18", "years in business"), ("Projects", "640", "offices delivered"), ("Clients", "72%", "come back for another project"), ("On time", "97%", "handed over on the agreed day")],
        [("行业经验", "18 年", "专注办公空间"), ("交付项目", "640 个", "覆盖多个行业"), ("老客户", "72%", "再次选择我们"), ("准时交付", "97%", "按约定日期交接")]))
    d.cards(p("What we do", "业务范围"), p(
        [("Consult", "Space studies, budgets and help with choosing a building."), ("Design", "Layouts, 3D views, lighting and furniture."), ("Build", "One team for construction, IT and permits."), ("Care", "Repairs and changes after you move in.")],
        [("咨询", "空间评估、预算编制和选址建议。"), ("设计", "平面布局、三维效果、灯光与家具。"), ("施工", "一个团队负责工程、网络与报批。"), ("维护", "入驻后的维修与调整。")]))
    d.timeline(p("Our story", "发展历程"), p(
        [("2009", "Founded", "Three people and one client"), ("2014", "Second office", "First project above 5,000 m²"), ("2020", "Staff-owned", "Every employee became a shareholder"), ("2026", "Four cities", "More than 600 projects delivered")],
        [("2009", "成立", "三个人，一位客户"), ("2014", "第二家分公司", "首个 5,000 平方米以上项目"), ("2020", "员工持股", "每位员工都成为股东"), ("2026", "四个城市", "累计交付超过 600 个项目")]))
    d.steps(p("How a project runs", "项目流程"), p(
        [("Listen", "We visit, measure and talk to your teams."), ("Design", "Two layouts and a fixed price in three weeks."), ("Build", "Weekly updates and one contact person."), ("Move in", "We help on the day and check after a month.")],
        [("沟通", "上门测量，了解各团队需求。"), ("设计", "三周内给出两套方案和固定报价。"), ("施工", "每周汇报进度，专人对接。"), ("入驻", "搬迁当天协助，一个月后回访。")]))
    d.chart(p("Steady growth, year after year", "业绩稳步增长"), ["2022", "2023", "2024", "2025", "2026"], [(p("Revenue", "营业收入"), p((18, 21, 25, 29, 34), (1.2, 1.4, 1.7, 2.0, 2.3)))], p("Revenue, $ million", "营业收入（亿元）"),
            p([("17%", "average growth a year"), ("41%", "of work from new sectors"), ("0", "bank debt")], [("18%", "年均增长率"), ("41%", "收入来自新行业"), ("0", "银行负债")]), fmt=p("0", "0.0"))
    d.quote(p("They finished two days early and the price did not change once.", "他们提前两天完工，报价一分钱都没变过。"), p("Client name, operations director", "客户姓名，运营总监"))
    d.team(p("Your contacts", "您的对接团队"), p(
        [("Full Name", "Managing director", "Your contact for contracts."), ("Full Name", "Head of design", "Leads every first workshop."), ("Full Name", "Head of projects", "Keeps time and budget.")],
        [("姓名", "总经理", "负责合同与商务事宜。"), ("姓名", "设计总监", "主持每个项目的首次研讨。"), ("姓名", "项目总监", "把控进度与预算。")]))
    s = d.slide(p("Let's talk about your space", "聊聊您的空间"), (.9, 2.2, 11.5, 1.3), 46, WHITE, DEEP)
    d.text(s, .9, 3.7, 11, 1.2, ["hello@example.com", p("+1 555 010 0100   |   example.com", "021-0000 0000   |   example.com")], 20, LINE)
    d.shape(s, 0, 7.0, 13.334, .5, A1)
    d.save()


def pitch(lang):
    p = lambda en, zh: pick(lang, en, zh)
    # A dark deck: the background is the theme's deep colour and cards are its soft one
    d = Deck(lang, "pitch-deck", p("Pitch Deck", "融资路演"),
             theme("1B1830", "14112B", "241F47", "7C5CFC", "C2408F", "1E86B8", "C2622A", "A7A3C7", "4A4478"), "bar", "round", DEEP, WHITE, WHITE, SOFT)
    s = d.slide(p("Product Name", "产品名称"), (.9, 2.4, 8, 1.3), 58, WHITE, DEEP)
    for x, y, size, color, alpha in ((8.0, .6, 5.6, A1, 60), (10.2, 2.9, 4.6, A2, 60), (7.6, 4.2, 2.8, A3, 60)):
        d.shape(s, x, y, size, size, color, M.OVAL, alpha)
    d.text(s, .9, 3.8, 6.4, 1.0, p("One sentence that says what you do and for whom", "用一句话说清：为谁解决什么问题"), 22, GREY)
    d.text(s, .9, 6.5, 7, .4, p("Seed round   |   January 2027", "种子轮   |   2027 年 1 月"), 13, GREY)
    d.stats(p("Clinics lose patients to phone queues", "诊所因为电话排队流失患者"), p(
        [("Missed calls", "31%", "of calls are never answered"), ("No-shows", "1 in 6", "visits are empty slots"), ("Lost income", "$74k", "for an average clinic each year")],
        [("漏接电话", "31%", "的来电无人接听"), ("爽约", "1/6", "的预约时段被浪费"), ("损失收入", "48 万", "平均每家诊所每年")]), p("Example figures. Replace with your own source", "示例数据，请替换为您自己的来源"))
    d.cards(p("Booking that answers every patient", "让每位患者都能约上"), p(
        [("Always open", "Patients book by chat, phone or web, day and night."), ("Fills the gaps", "Cancelled slots go to the waiting list in seconds."), ("Fits right in", "Works with the calendar clinics already use.")],
        [("全天可约", "聊天、电话、网页，随时预约。"), ("自动补位", "取消的时段几秒内通知候补患者。"), ("无缝接入", "直接对接诊所现有的日程系统。")]))
    d.steps(p("How it works", "产品如何运作"), p(
        [("Connect", "Link the clinic calendar in ten minutes."), ("Answer", "The assistant replies to calls and messages."), ("Book", "The visit appears in the calendar at once."), ("Remind", "Reminders cut no-shows by half.")],
        [("连接", "十分钟接入诊所日程。"), ("应答", "智能助手接听电话、回复消息。"), ("预约", "预约立即写入日程。"), ("提醒", "自动提醒让爽约减半。")]))
    d.chart(p("Monthly revenue has tripled in six months", "月收入半年增长到原来的三倍"), p(["Aug", "Sep", "Oct", "Nov", "Dec", "Jan"], [f"{i} 月" for i in (8, 9, 10, 11, 12, 1)]), [(p("Revenue", "收入"), p((14, 18, 23, 29, 36, 44), (9, 12, 15, 19, 24, 29)))],
            p("Monthly recurring revenue, $ thousand", "月度经常性收入（万元）"), p([("126", "paying clinics"), ("1.8%", "leave each month"), ("5 mo", "to earn back sales cost")], [("126 家", "付费诊所"), ("1.8%", "月流失率"), ("5 个月", "收回获客成本")]))
    d.stats(p("A large market, entered step by step", "从细分市场切入的大市场"), p(
        [("Total market", "$12B", "Booking and front desk for all clinics"), ("Our segment", "$2.1B", "Clinics with 2 to 20 doctors"), ("First three years", "$60M", "Dental and eye clinics in four regions")],
        [("整体市场", "800 亿", "所有诊所的预约与前台服务"), ("目标市场", "140 亿", "2 至 20 名医生的诊所"), ("前三年目标", "4 亿", "四个地区的口腔与眼科诊所")]))
    d.table(p("Why we win", "我们的优势"), p(("", "Us", "Call centre", "Booking sites"), ("", "我们", "呼叫中心", "预约平台")), p(
        [("Answers in seconds", "Yes", "No", "Yes"), ("Handles phone calls", "Yes", "Yes", "No"), ("Fills cancelled slots", "Yes", "No", "No"), ("Cost per booking", "$0.40", "$4.10", "$2.50")],
        [("秒级响应", "是", "否", "是"), ("支持电话", "是", "是", "否"), ("自动补位", "是", "否", "否"), ("每单成本", "¥2.6", "¥27", "¥16")]), highlight=1)
    d.team(p("The team", "核心团队"), p(
        [("Full Name", "CEO", "Ran a group of 14 clinics."), ("Full Name", "CTO", "Built voice products for ten years."), ("Full Name", "Head of sales", "Sold software to 900 clinics.")],
        [("姓名", "首席执行官", "曾管理 14 家连锁诊所。"), ("姓名", "首席技术官", "十年语音产品研发经验。"), ("姓名", "销售负责人", "曾向 900 家诊所销售软件。")]))
    d.donut(p("We are raising $2 million for 18 months", "计划融资 1,300 万元，支持 18 个月"), p(
        [("Product", 45, "Two more languages, insurance checks"), ("Sales", 30, "Four people and partner program"), ("Customer success", 15, "Onboarding in one day"), ("Operations", 10, "Security certification")],
        [("产品研发", 45, "新增两种方言与医保核验"), ("市场销售", 30, "四名销售与渠道计划"), ("客户成功", 15, "一天内完成上线"), ("运营", 10, "信息安全认证")]), p(("$2M", "seed round"), ("1,300 万", "种子轮")))
    s = d.slide(p("Let's build it together", "期待与您同行"), (.9, 2.6, 11.5, 1.3), 50, WHITE, A1)
    d.text(s, .9, 4.0, 11, .5, "founder@example.com   |   example.com", 20, WHITE)
    d.save()


def build(lang):
    for make in (work_report, marketing_plan, training, thesis, company_profile, pitch):
        make(lang)
