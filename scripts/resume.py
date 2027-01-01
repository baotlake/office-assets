from common import MUTED, TEAL, pick
from words import Doc

TEXT = {
    "en": {
        "name": "Alex Morgan",
        "role": "Product Manager",
        "contact": "alex.morgan@example.com   |   +1 555 010 0199   |   Seattle, WA   |   linkedin.com/in/yourname",
        "summary": ("Profile", "Product manager with 8 years of experience turning complex customer problems into simple, "
                    "measurable products. Comfortable leading cross-functional teams from discovery to launch."),
        "exp": ("Experience", [
            ("Senior Product Manager", "Northwind Software", "2022 – Present", [
                "Led a team of 9 to rebuild onboarding, raising activation from 41% to 63% in two quarters.",
                "Set the roadmap for a product line used by 120,000 customers in 14 countries.",
                "Introduced weekly customer interviews that now shape every planning cycle."]),
            ("Product Manager", "Contoso Retail", "2018 – 2022", [
                "Launched a mobile checkout that cut abandoned carts by 18%.",
                "Worked with finance to redesign pricing, adding $2.4M in yearly revenue."]),
        ]),
        "edu": ("Education", [("B.Sc. Computer Science", "University of Washington", "2014 – 2018")]),
        "skills": ("Skills", [("Product", "Roadmaps, discovery, pricing, experimentation"),
                              ("Data", "SQL, dashboards, A/B testing"),
                              ("Languages", "English (native), Spanish (professional)")]),
    },
    "zh": {
        "name": "林知远",
        "role": "产品经理",
        "contact": "linzhiyuan@example.com   |   138 0000 0000   |   上海   |   个人主页：example.com",
        "summary": ("个人简介", "8 年产品经验，擅长把复杂的用户问题变成简单、可衡量的产品方案。能够带领跨职能团队完成从调研、设计到上线的完整过程。"),
        "exp": ("工作经历", [
            ("高级产品经理", "示例科技有限公司", "2022.03 – 至今", [
                "带领 9 人团队重做新用户引导，两个季度内激活率从 41% 提升到 63%。",
                "负责一条覆盖 12 万客户的产品线，制定年度规划并推动落地。",
                "建立每周用户访谈机制，成为每次需求评审的固定依据。"]),
            ("产品经理", "示例零售集团", "2018.07 – 2022.02", [
                "上线移动端结算流程，购物车放弃率下降 18%。",
                "与财务团队共同调整定价方案，年收入增加 1,600 万元。"]),
        ]),
        "edu": ("教育背景", [("计算机科学与技术  本科", "示例大学", "2014.09 – 2018.06")]),
        "skills": ("专业技能", [("产品", "需求分析、产品规划、定价、实验设计"),
                            ("数据", "SQL、数据看板、A/B 测试"),
                            ("语言", "普通话（母语）、英语（CET-6）")]),
    },
}


def build(lang: str) -> None:
    t = TEXT[lang]
    d = Doc(lang, "resume", pick(lang, "Resume", "个人简历"), TEAL)
    doc, width, heading = d.doc, d.width, d.heading

    def entry(title, place, dates):
        p = d.right_tab(doc.add_heading("", 2))
        p.add_run(title)
        for text in (f"   {place}", f"\t{dates}"):
            d.fill(p, text, 10, MUTED, False)

    doc.add_paragraph(t["name"], "Title")
    doc.add_paragraph(t["role"], "Subtitle")
    d.text(t["contact"], size=9, color=MUTED)

    heading(t["summary"][0])
    doc.add_paragraph(t["summary"][1])
    heading(t["exp"][0])
    for title, place, dates, points in t["exp"][1]:
        entry(title, place, dates)
        for point in points:
            doc.add_paragraph(point, "List Bullet")
    heading(t["edu"][0])
    for item in t["edu"][1]:
        entry(*item)
    heading(t["skills"][0])
    table = d.table(len(t["skills"][1]), (2.8, None))
    for row, (label, value) in zip(table.rows, t["skills"][1]):
        row.cells[0].paragraphs[0].add_run(label).bold = True
        row.cells[1].paragraphs[0].add_run(value)
    d.save()
