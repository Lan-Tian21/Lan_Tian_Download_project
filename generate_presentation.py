# 生成“数智塞罕坝·红韵新生态”路演 PPT（森林绿配色、仅中文、含备注）
# 依赖：python-pptx
# 安装：pip install python-pptx
# 运行：python generate_presentation.py
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.dml.color import RGBColor

def set_slide_background_color(slide, r, g, b):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(r, g, b)

def add_title_slide(prs, title, subtitle, footer=""):
    slide_layout = prs.slide_layouts[0]  # 标题页样式
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background_color(slide, 34, 85, 34)  # 森林绿背景
    title_tf = slide.shapes.title.text_frame
    title_tf.text = title
    title_tf.paragraphs[0].font.size = Pt(40)
    title_tf.paragraphs[0].font.bold = True
    title_tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)

    if slide.placeholders and len(slide.placeholders) > 1:
        subtitle_tf = slide.placeholders[1].text_frame
        subtitle_tf.text = subtitle
        subtitle_tf.paragraphs[0].font.size = Pt(18)
        subtitle_tf.paragraphs[0].font.color.rgb = RGBColor(235, 235, 235)

    if footer:
        left = Inches(0.5)
        top = Inches(6.8)
        width = Inches(9)
        height = Inches(0.5)
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.text = footer
        tf.paragraphs[0].font.size = Pt(10)
        tf.paragraphs[0].font.color.rgb = RGBColor(220, 220, 220)
    return slide

def add_content_slide(prs, title, bullets, note, bg_color=(255,255,255), emphasize_title_color=(255,255,255)):
    slide_layout = prs.slide_layouts[1]  # 标题 + 内容
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background_color(slide, *bg_color)  # 背景
    title_shape = slide.shapes.title
    title_shape.text = title
    title_shape.text_frame.paragraphs[0].font.size = Pt(28)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(*emphasize_title_color)

    body = slide.shapes.placeholders[1].text_frame
    body.clear()
    for i, b in enumerate(bullets):
        p = body.add_paragraph() if i>0 else body.paragraphs[0]
        p.text = b
        p.level = 0
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(255,255,255)

    # 添加备注
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.clear()
    notes_tf.text = note
    return slide

def main():
    prs = Presentation()
    prs.slide_height = Inches(7.5)
    prs.slide_width = Inches(13.333)

    # 1 封面
    cover = add_title_slide(prs,
                            title="数智塞罕坝·红韵新生态",
                            subtitle="红色文旅数字化融合创新项目\n参赛赛道：三创赛常规赛道  团队：电子商务/美术学/大数据/环境设计/财务管理",
                            footer="2026年X月")
    # 2 目录
    dir_slide = add_content_slide(prs,
                                  title="目录",
                                  bullets=[
                                      "1 项目概述",
                                      "2 市场分析",
                                      "3 核心创意与创新点",
                                      "4 商业模式",
                                      "5 团队与执行计划",
                                      "6 风险与应对",
                                      "7 推广策略",
                                      "8 项目价值与结语"
                                  ],
                                  note="快速导览即将呈现的内容；重点关注创新点与商业可行性。",
                                  bg_color=(34,85,34))

    # 3 项目概述
    slide3 = add_content_slide(prs,
                               title="一、项目概述",
                               bullets=[
                                   "项目定位：红色精神 + 数字技术 + 商业运营",
                                   "理念：文化铸魂、技术赋能、商业筑基、生态共生",
                                   "背景：国家与地方政策支持",
                                   "痛点：体验单一、数字化滞后、变现路径模糊",
                                   "定位：B端定制服务商 + C端数字产品供应商"
                               ],
                               note="强调政策窗口期与目标痛点，点明我们是连接红色文化与数字用户的桥梁。",
                               bg_color=(34,85,34))

    # 4 市场分析
    slide4 = add_content_slide(prs,
                               title="二、市场分析",
                               bullets=[
                                   "市场前景：政策红利、需求扩容、行业趋势向好",
                                   "市场规模（示例）：红色文旅>5万亿；数字文创>300亿",
                                   "目标用户：B端（政府、国企、学校），C端（18-35岁）",
                                   "竞争格局：传统景区、通用平台、教育机构"
                               ],
                               note="突出市场足够大且细分需求明确，说明B/C双端如何互相驱动。",
                               bg_color=(34,85,34))

    # 5 核心创意与创新点（上）
    slide5 = add_content_slide(prs,
                               title="三、核心创意与创新点（叙事与产品）",
                               bullets=[
                                   "叙事创意：以“"一棵树的数字生命史""串联史实",
                                   "产品：时光盲盒（实体+数字藏品）",
                                   "产品：AI造林交互研学（虚拟造林+现场体验）"
                               ],
                               note="举例说明盲盒如何拉动消费与社交，AI造林结合生态教育提升留存。",
                               bg_color=(34,85,34))

    # 6 核心创意与创新点（下）
    slide6 = add_content_slide(prs,
                               title="三、核心创意与创新点（体验与技术）",
                               bullets=[
                                   "OMO 体验：线上（VR云游、直播、社区）+线下（AR打卡、场景还原）",
                                   "技术：AIGC + 大数据驱动内容生产与用户画像",
                                   "优势：降低内容成本、提高个性化与复购"
                               ],
                               note="强调技术如何提高效率并举例AIGC自动生成纪念文案或脚本的场景。",
                               bg_color=(34,85,34))

    # 7 商业模式
    slide7 = add_content_slide(prs,
                               title="四、商业模式",
                               bullets=[
                                   "收入来源：B端服务（云党课、研学）、C端产品（数字藏品、盲盒）",
                                   "文旅联动：门票分成、周边销售、线下活动",
                                   "IP授权：文创、农产品、影视改编等",
                                   "成本：技术开发、内容制作、渠道推广"
                               ],
                               note="说明毛利主要来自数字产品与B端长期合约，初期需投入推广预算。",
                               bg_color=(34,85,34))

    # 8 团队与执行计划
    slide8 = add_content_slide(prs,
                               title="五、团队分工与执行计划",
                               bullets=[
                                   "跨专业团队：美术（IP与视觉）、电商（渠道）、大数据（平台）、环境设计（体验）、财务（预算）",
                                   "时间轴：研发期（1月）→测试期（2月）→推广期（3-4月）→运营期（4-7月)"
                               ],
                               note="强调跨专业协作与关键里程碑（MVP、首批B端合同、复购率目标）。",
                               bg_color=(34,85,34))

    # 9 风险评估与应对策略
    slide9 = add_content_slide(prs,
                               title="六、风险评估与应对策略",
                               bullets=[
                                   "技术风险：AIGC 内容质量与稳定性",
                                   "市场风险：用户转化低于预期",
                                   "内容风险：历史题材需严谨合规",
                                   "应对：专家顾问+试点迭代+政企合作"
                               ],
                               note="以可控与可替换的打法降低早期失败成本，强调权威背书。",
                               bg_color=(34,85,34))

    # 10 推广策略
    slide10 = add_content_slide(prs,
                                title="七、推广策略",
                                bullets=[
                                    "B端：政策联动、标杆案例、渠道深耕",
                                    "C端：短视频、直播、校园活动、社群运营",
                                    "长效：内容更新、口碑激励、数据复盘"
                                ],
                                note="示例活动：主题月+校园研学补助。列出关键KPI（预约、转化、曝光）。",
                                bg_color=(34,85,34))

    # 11 项目价值
    slide11 = add_content_slide(prs,
                                title="八、项目价值",
                                bullets=[
                                    "文化价值：创新传播红色文化，增强青年认同",
                                    "商业价值：可复制的红色文旅+数字文创闭环",
                                    "社会价值：生态教育常态化、带动就业与乡村振兴"
                                ],
                                note="建议用量化指标衡量（覆盖用户数、带动就业人数、教育触达学校数）。",
                                bg_color=(34,85,34))

    # 12 结语与联系方式
    slide12 = add_content_slide(prs,
                                title="结语与联系方式",
                                bullets=[
                                    "愿景：让塞罕坝精神在数字时代焕发新生",
                                    "使命：推动红色文旅数字化转型，助力文化自信",
                                    "联系方式：团队联系人 / 电话 / 邮箱（请在此处替换）"
                                ],
                                note="一句强有力的结尾，并提出明确下一步请求（试点合作/投资/政策支持）。",
                                bg_color=(34,85,34))

    # 保存文件
    filename = "数智塞罕坝_红韵新生态_Presentation.pptx"
    prs.save(filename)
    print(f"PPT 已生成：{filename}")

if __name__ == "__main__":
    main()