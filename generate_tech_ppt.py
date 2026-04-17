#!/usr/bin/env python3
"""
高级科技风智能居家语音控制系统PPT生成器
Smart Home Voice Control System - High-Tech Style PPT Generator
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from lxml import etree
import os

# 科技风配色方案
class TechColors:
    PRIMARY_BLUE = RGBColor(0, 120, 212)      # 主色 - 科技蓝
    DARK_BG = RGBColor(10, 15, 30)            # 深色背景
    ACCENT_CYAN = RGBColor(0, 255, 255)       # 青色高亮
    ACCENT_GREEN = RGBColor(0, 255, 136)      # 绿色高亮
    TEXT_WHITE = RGBColor(255, 255, 255)       # 白色文字
    TEXT_GRAY = RGBColor(180, 180, 180)        # 灰色文字
    GRADIENT_BLUE = RGBColor(0, 80, 160)       # 渐变蓝

class TechStylePPTGenerator:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)  # 16:9 宽屏
        self.prs.slide_height = Inches(7.5)
        
        # 图片路径
        self.img_base = "/workspace/projects/public/ppt_images"
        
    def add_background(self, slide, color=None):
        """添加深色背景"""
        if color is None:
            color = TechColors.DARK_BG
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = color
        
    def add_geometric_decoration(self, slide):
        """添加几何装饰元素"""
        # 右上角三角形装饰
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_TRIANGLE,
            Inches(11), Inches(0), Inches(2.5), Inches(2)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = TechColors.PRIMARY_BLUE
        shape.fill.fore_color.brightness = 0.3
        shape.line.fill.background()
        
        # 左下角线条装饰
        line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(6.8), Inches(3), Inches(0.05)
        )
        line.fill.solid()
        line.fill.fore_color.rgb = TechColors.ACCENT_CYAN
        line.line.fill.background()
        
    def add_title_text(self, slide, title, subtitle=None, x=0.5, y=0.5):
        """添加标题文字"""
        # 主标题
        title_box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(10), Inches(1))
        tf = title_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(44)
        p.font.bold = True
        p.font.color.rgb = TechColors.TEXT_WHITE
        p.font.name = "Microsoft YaHei"
        
        if subtitle:
            # 副标题
            sub_box = slide.shapes.add_textbox(Inches(x), Inches(y+1.1), Inches(10), Inches(0.5))
            tf = sub_box.text_frame
            p = tf.paragraphs[0]
            p.text = subtitle
            p.font.size = Pt(20)
            p.font.color.rgb = TechColors.ACCENT_CYAN
            p.font.name = "Microsoft YaHei"
            
    def add_image(self, slide, img_name, x, y, width, height):
        """添加图片"""
        img_path = os.path.join(self.img_base, img_name)
        if os.path.exists(img_path):
            slide.shapes.add_picture(img_path, Inches(x), Inches(y), Inches(width), Inches(height))
            
    def add_content_box(self, slide, title, content_list, x, y, width, height):
        """添加内容文本框"""
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
        tf = box.text_frame
        tf.word_wrap = True
        
        # 标题
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = TechColors.ACCENT_CYAN
        p.font.name = "Microsoft YaHei"
        p.space_after = Pt(12)
        
        # 内容
        for item in content_list:
            p = tf.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(18)
            p.font.color.rgb = TechColors.TEXT_WHITE
            p.font.name = "Microsoft YaHei"
            p.space_after = Pt(8)
            
    def add_page_number(self, slide, num, total):
        """添加页码"""
        page_box = slide.shapes.add_textbox(Inches(12), Inches(7), Inches(1), Inches(0.4))
        tf = page_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{num}/{total}"
        p.font.size = Pt(14)
        p.font.color.rgb = TechColors.TEXT_GRAY
        p.font.name = "Arial"
        p.alignment = PP_ALIGN.RIGHT
        
    def create_slide_1_cover(self):
        """创建封面页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # 空白布局
        self.add_background(slide)
        
        # 背景图片
        self.add_image(slide, "cover_bg.jpeg", 0, 0, 13.333, 7.5)
        
        # 暗色遮罩
        overlay = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(0), Inches(13.333), Inches(7.5)
        )
        overlay.fill.solid()
        overlay.fill.fore_color.rgb = RGBColor(10, 15, 30)
        overlay.fill.fore_color.brightness = 0.5
        overlay.line.fill.background()
        
        # 标题
        title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11), Inches(1.5))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = "智能居家语音控制系统"
        p.font.size = Pt(54)
        p.font.bold = True
        p.font.color.rgb = TechColors.TEXT_WHITE
        p.font.name = "Microsoft YaHei"
        p.alignment = PP_ALIGN.CENTER
        
        # 副标题
        sub_box = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(11), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = "Smart Home Voice Control System"
        p.font.size = Pt(24)
        p.font.color.rgb = TechColors.ACCENT_CYAN
        p.font.name = "Arial"
        p.alignment = PP_ALIGN.CENTER
        
        # 指导老师
        teacher_box = slide.shapes.add_textbox(Inches(1), Inches(5.5), Inches(11), Inches(0.5))
        tf = teacher_box.text_frame
        p = tf.paragraphs[0]
        p.text = "指导老师：黎爽"
        p.font.size = Pt(18)
        p.font.color.rgb = TechColors.TEXT_GRAY
        p.font.name = "Microsoft YaHei"
        p.alignment = PP_ALIGN.CENTER
        
        # 团队成员
        member_box = slide.shapes.add_textbox(Inches(1), Inches(6.1), Inches(11), Inches(0.5))
        tf = member_box.text_frame
        p = tf.paragraphs[0]
        p.text = "小组成员：韦浩然  赵睿  杜欣雨  赵熙"
        p.font.size = Pt(16)
        p.font.color.rgb = TechColors.TEXT_GRAY
        p.font.name = "Microsoft YaHei"
        p.alignment = PP_ALIGN.CENTER
        
        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4), Inches(4), Inches(5), Inches(0.03))
        line.fill.solid()
        line.fill.fore_color.rgb = TechColors.ACCENT_CYAN
        line.line.fill.background()
        
    def create_slide_2_toc(self):
        """创建目录页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_background(slide)
        self.add_geometric_decoration(slide)
        
        # 标题
        self.add_title_text(slide, "目录 CONTENTS", "")
        
        # 目录项
        toc_items = [
            ("01", "作品定位"),
            ("02", "作品背景"),
            ("03", "核心特色"),
            ("04", "体验指标"),
            ("05", "系统架构"),
            ("06", "实现要点"),
            ("07", "应用与验证"),
            ("08", "MCP工具链"),
        ]
        
        toc_items_2 = [
            ("09", "连接与安全"),
            ("10", "工程与生态"),
            ("11", "发展方向"),
            ("12", "创新亮点"),
            ("13", "推广与价值"),
        ]
        
        # 左列
        for i, (num, title) in enumerate(toc_items):
            y_pos = 1.8 + i * 0.65
            # 数字
            num_box = slide.shapes.add_textbox(Inches(1.5), Inches(y_pos), Inches(1), Inches(0.5))
            tf = num_box.text_frame
            p = tf.paragraphs[0]
            p.text = num
            p.font.size = Pt(28)
            p.font.bold = True
            p.font.color.rgb = TechColors.ACCENT_CYAN
            p.font.name = "Arial"
            
            # 标题
            title_box = slide.shapes.add_textbox(Inches(2.8), Inches(y_pos+0.05), Inches(3), Inches(0.5))
            tf = title_box.text_frame
            p = tf.paragraphs[0]
            p.text = title
            p.font.size = Pt(20)
            p.font.color.rgb = TechColors.TEXT_WHITE
            p.font.name = "Microsoft YaHei"
            
        # 右列
        for i, (num, title) in enumerate(toc_items_2):
            y_pos = 1.8 + i * 0.65
            num_box = slide.shapes.add_textbox(Inches(7.5), Inches(y_pos), Inches(1), Inches(0.5))
            tf = num_box.text_frame
            p = tf.paragraphs[0]
            p.text = num
            p.font.size = Pt(28)
            p.font.bold = True
            p.font.color.rgb = TechColors.ACCENT_CYAN
            p.font.name = "Arial"
            
            title_box = slide.shapes.add_textbox(Inches(8.8), Inches(y_pos+0.05), Inches(3), Inches(0.5))
            tf = title_box.text_frame
            p = tf.paragraphs[0]
            p.text = title
            p.font.size = Pt(20)
            p.font.color.rgb = TechColors.TEXT_WHITE
            p.font.name = "Microsoft YaHei"
            
        self.add_page_number(slide, 2, 20)
        
    def create_section_slide(self, num, title, img_name, description):
        """创建章节标题页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_background(slide)
        
        # 背景图片
        self.add_image(slide, img_name, 0, 0, 13.333, 7.5)
        
        # 暗色遮罩
        overlay = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(0), Inches(13.333), Inches(7.5)
        )
        overlay.fill.solid()
        overlay.fill.fore_color.rgb = RGBColor(10, 15, 30)
        overlay.fill.fore_color.brightness = 0.4
        overlay.line.fill.background()
        
        # 章节编号
        num_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(2), Inches(1.5))
        tf = num_box.text_frame
        p = tf.paragraphs[0]
        p.text = num
        p.font.size = Pt(120)
        p.font.bold = True
        p.font.color.rgb = TechColors.ACCENT_CYAN
        p.font.name = "Arial"
        
        # 标题
        title_box = slide.shapes.add_textbox(Inches(3.5), Inches(3.2), Inches(8), Inches(1))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(48)
        p.font.bold = True
        p.font.color.rgb = TechColors.TEXT_WHITE
        p.font.name = "Microsoft YaHei"
        
        # 描述
        if description:
            desc_box = slide.shapes.add_textbox(Inches(3.5), Inches(4.5), Inches(8), Inches(1))
            tf = desc_box.text_frame
            p = tf.paragraphs[0]
            p.text = description
            p.font.size = Pt(18)
            p.font.color.rgb = TechColors.TEXT_GRAY
            p.font.name = "Microsoft YaHei"
            
        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.5), Inches(4.2), Inches(2), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = TechColors.ACCENT_CYAN
        line.line.fill.background()
        
    def create_content_slide(self, num, title, content_items, img_name=None):
        """创建内容页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_background(slide)
        self.add_geometric_decoration(slide)
        
        # 标题
        self.add_title_text(slide, title, "")
        
        # 标题下划线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.2), Inches(1.5), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = TechColors.ACCENT_CYAN
        line.line.fill.background()
        
        if img_name:
            # 左侧图片
            self.add_image(slide, img_name, 0.5, 1.8, 5.5, 5)
            # 右侧内容
            self.add_content_box(slide, "", content_items, 6.5, 1.8, 6, 5)
        else:
            # 全宽内容
            self.add_content_box(slide, "", content_items, 0.5, 1.8, 12, 5)
            
        self.add_page_number(slide, num, 20)
        
    def create_thank_you_slide(self):
        """创建结束页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_background(slide)
        
        # 背景图片
        self.add_image(slide, "cover_bg.jpeg", 0, 0, 13.333, 7.5)
        
        # 暗色遮罩
        overlay = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0), Inches(0), Inches(13.333), Inches(7.5)
        )
        overlay.fill.solid()
        overlay.fill.fore_color.rgb = RGBColor(10, 15, 30)
        overlay.fill.fore_color.brightness = 0.6
        overlay.line.fill.background()
        
        # 感谢文字
        thanks_box = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(11), Inches(1.5))
        tf = thanks_box.text_frame
        p = tf.paragraphs[0]
        p.text = "感谢聆听"
        p.font.size = Pt(60)
        p.font.bold = True
        p.font.color.rgb = TechColors.TEXT_WHITE
        p.font.name = "Microsoft YaHei"
        p.alignment = PP_ALIGN.CENTER
        
        # 英文
        en_box = slide.shapes.add_textbox(Inches(1), Inches(4.3), Inches(11), Inches(0.8))
        tf = en_box.text_frame
        p = tf.paragraphs[0]
        p.text = "THANK YOU"
        p.font.size = Pt(28)
        p.font.color.rgb = TechColors.ACCENT_CYAN
        p.font.name = "Arial"
        p.alignment = PP_ALIGN.CENTER
        
        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5), Inches(5.2), Inches(3), Inches(0.03))
        line.fill.solid()
        line.fill.fore_color.rgb = TechColors.ACCENT_CYAN
        line.line.fill.background()
        
    def generate_full_ppt(self):
        """生成完整PPT"""
        # Slide 1: 封面
        self.create_slide_1_cover()
        
        # Slide 2: 目录
        self.create_slide_2_toc()
        
        # Slide 3-4: 作品定位
        self.create_section_slide("01", "作品定位", "positioning.jpeg", "精准定位智能家居市场细分领域")
        self.create_content_slide(4, "作品定位", [
            "基于大语言模型的智能家居语音交互解决方案",
            "面向追求科技体验的中高端用户群体",
            "解决传统智能家居交互繁琐、体验差的问题",
            "实现自然语言控制的智能居家环境",
            "产品定位：高端智能家居语音控制专家"
        ], "positioning.jpeg")
        
        # Slide 5-6: 作品背景
        self.create_section_slide("02", "作品背景", "background.jpeg", "智能家居行业蓬勃发展")
        self.create_content_slide(6, "作品背景", [
            "智能家居市场规模持续扩大，用户需求不断增长",
            "现有语音助手交互能力有限，难以理解复杂指令",
            "设备间互联互通存在壁垒，用户体验碎片化",
            "隐私安全与便捷性之间的平衡亟待解决",
            "边缘计算与AI大模型的结合带来新的可能性"
        ], "background.jpeg")
        
        # Slide 7-8: 核心特色
        self.create_section_slide("03", "核心特色", "features.jpeg", "技术领先，体验卓越")
        self.create_content_slide(8, "核心特色", [
            "自然语言理解：支持复杂、多轮对话交互",
            "MCP工具链：标准化设备控制协议",
            "边缘推理：本地化处理保护隐私",
            "TTS语音合成：自然流畅的语音反馈",
            "多设备协同：一句话控制全屋设备"
        ], "features.jpeg")
        
        # Slide 9-10: 体验指标
        self.create_section_slide("04", "体验指标", "metrics.jpeg", "数据驱动体验优化")
        self.create_content_slide(10, "体验指标", [
            "响应时间：< 2秒完成语音识别到设备响应",
            "识别准确率：中文语音识别准确率 > 95%",
            "设备覆盖率：支持主流品牌100+设备类型",
            "用户满意度：NPS评分 > 60分",
            "系统稳定性：7x24小时无故障运行"
        ], "metrics.jpeg")
        
        # Slide 11: 智能居家语音控制
        self.create_content_slide(11, "智能居家语音控制", [
            "【技术描述】",
            "芯片型号：ESP32-S3 支持WiFi/Bluetooth连接",
            "固件分支：基于FreeRTOS的定制固件",
            "服务端形态：Docker容器化部署",
            "唤醒词识别：本地离线唤醒 + 云端增强识别",
            "语音处理流程：唤醒 → 传输 → 推理 → 工具执行 → TTS回放"
        ], "voice_control.jpeg")
        
        # Slide 12: 系统架构
        self.create_content_slide(12, "系统架构", [
            "用户层：语音输入 + App控制界面",
            "边缘层：本地推理引擎，保护隐私",
            "云端层：大语言模型 + MCP工具服务",
            "设备层：智能家居设备控制与反馈",
            "架构优势：云边协同，兼顾性能与安全"
        ], "architecture.jpeg")
        
        # Slide 13: 实现要点
        self.create_content_slide(13, "实现要点", [
            "唤醒检测：VAD + 关键词检测双重保障",
            "语音识别：流式ASR实时转文字",
            "意图理解：大模型零样本学习用户意图",
            "工具调用：MCP协议标准化设备控制",
            "结果反馈：自然语言 + TTS语音播报"
        ], "implementation.jpeg")
        
        # Slide 14: 应用与验证
        self.create_content_slide(14, "应用与验证", [
            "实验室测试环境验证系统稳定性",
            "真实用户场景测试收集反馈数据",
            "对比实验验证语音控制优势",
            "多房间部署测试设备协同能力",
            "长期运行测试系统可靠性"
        ], "application.jpeg")
        
        # Slide 15-16: MCP工具链
        self.create_section_slide("09", "MCP工具链", "mcp_tools.jpeg", "标准化工具调用协议")
        self.create_content_slide(16, "MCP工具链", [
            "MCP（Model Context Protocol）工具调用协议",
            "定义标准化的设备控制接口规范",
            "支持设备发现、状态查询、指令下发",
            "工具注册与管理机制",
            "安全鉴权与权限控制"
        ], "mcp_tools.jpeg")
        
        # Slide 17-18: 连接与安全
        self.create_section_slide("10", "连接与安全", "security.jpeg", "安全可靠的连接方案")
        self.create_content_slide(18, "连接与安全", [
            "通信加密：TLS/SSL端到端加密传输",
            "身份认证：OAuth 2.0 + JWT Token",
            "隐私保护：敏感数据本地处理",
            "设备认证：双向证书认证机制",
            "安全审计：操作日志全程可追溯"
        ], "security.jpeg")
        
        # Slide 19-20: 工程与生态
        self.create_section_slide("11", "工程与生态", "ecosystem.jpeg", "可持续发展的技术生态")
        self.create_content_slide(20, "工程与生态", [
            "模块化设计便于功能扩展",
            "开源社区共建工具生态",
            "标准化接口对接第三方平台",
            "完善的开发文档与API",
            "持续迭代的技术演进路线"
        ], "ecosystem.jpeg")
        
        # Slide 21-22: 发展方向
        self.create_section_slide("12", "发展方向", "future.jpeg", "未来已来")
        self.create_content_slide(22, "发展方向", [
            "多模态交互：语音+视觉+手势融合",
            "情感计算：感知用户情绪提供个性化服务",
            "主动服务：AI预判用户需求主动提供服务",
            "跨平台协同：手机、手表、眼镜多端联动",
            "全屋智能：从单一房间到全屋智能覆盖"
        ], "future.jpeg")
        
        # Slide 23-24: 创新亮点
        self.create_section_slide("13", "创新亮点", "innovation.jpeg", "技术创新引领未来")
        self.create_content_slide(24, "创新亮点", [
            "端云协同架构：兼顾隐私与智能",
            "自然语言编程：用户可用自然语言定制场景",
            "MCP协议创新：开创智能家居控制新标准",
            "情感化交互：让机器更有温度",
            "可持续生态：开放共享的技术生态体系"
        ], "innovation.jpeg")
        
        # Slide 25-26: 推广与价值
        self.create_section_slide("14", "推广与价值", "value.jpeg", "商业价值与社会价值并重")
        self.create_content_slide(26, "推广与价值", [
            "商业价值：",
            "  - 降低智能家居使用门槛，扩大用户群体",
            "  - 提升产品附加值，增强市场竞争力",
            "社会价值：",
            "  - 推动智能家居普惠化发展",
            "  - 促进AI技术落地，改善生活品质"
        ], "value.jpeg")
        
        # Slide 27: 结束页
        self.create_thank_you_slide()
        
        # 保存文件
        output_path = "/workspace/projects/public/智能居家语音控制系统_高级科技风.pptx"
        self.prs.save(output_path)
        print(f"PPT已生成: {output_path}")
        return output_path

if __name__ == "__main__":
    generator = TechStylePPTGenerator()
    generator.generate_full_ppt()
