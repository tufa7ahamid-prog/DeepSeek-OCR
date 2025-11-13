#!/usr/bin/env python3
"""
3D PowerPoint Presentation Generator
Creates a Unified Report Form (Guidance + Test Report)
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from datetime import datetime
import os


class PresentationGenerator:
    """Generate a professional 3D PowerPoint presentation"""
    
    def __init__(self, project_name="DeepSeek-OCR", unit_name="NHCI"):
        self.prs = Presentation()
        self.prs.slide_width = Inches(10)
        self.prs.slide_height = Inches(7.5)
        self.project_name = project_name
        self.unit_name = unit_name
        
        # Color scheme (3D professional theme)
        self.primary_color = RGBColor(0, 51, 102)      # Dark Blue
        self.secondary_color = RGBColor(0, 102, 204)   # Medium Blue
        self.accent_color = RGBColor(255, 153, 0)      # Orange
        self.success_color = RGBColor(0, 176, 80)      # Green
        self.warning_color = RGBColor(255, 192, 0)     # Yellow
        self.danger_color = RGBColor(192, 0, 0)        # Red
        self.text_color = RGBColor(51, 51, 51)         # Dark Gray
        self.light_bg = RGBColor(240, 248, 255)        # Light Blue
        
    def add_3d_background(self, slide, gradient=True):
        """Add a 3D gradient background to slide"""
        background = slide.background
        fill = background.fill
        fill.gradient()
        fill.gradient_angle = 45.0
        
        if gradient:
            fill.gradient_stops[0].color.rgb = RGBColor(240, 248, 255)
            fill.gradient_stops[1].color.rgb = RGBColor(220, 235, 255)
    
    def add_3d_shape(self, slide, left, top, width, height, text="", 
                     fill_color=None, shadow=True):
        """Add a 3D shape with shadow effect"""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            left, top, width, height
        )
        
        # Fill color
        if fill_color:
            shape.fill.solid()
            shape.fill.fore_color.rgb = fill_color
        
        # 3D Shadow effect
        if shadow:
            shadow_obj = shape.shadow
            shadow_obj.inherit = False
            shadow_obj.visible = True
            shadow_obj.distance = Pt(3)
            shadow_obj.angle = 45
            shadow_obj.blur_radius = Pt(4)
            shadow_obj.transparency = 0.5
        
        # Border
        shape.line.color.rgb = RGBColor(200, 200, 200)
        shape.line.width = Pt(0.5)
        
        if text:
            text_frame = shape.text_frame
            text_frame.text = text
            text_frame.word_wrap = True
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            
            p = text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(14)
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.font.bold = True
        
        return shape
    
    def add_title_with_3d(self, slide, title_text, subtitle_text=""):
        """Add a 3D styled title"""
        # Title
        title_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(0.3), Inches(9), Inches(1)
        )
        text_frame = title_box.text_frame
        text_frame.text = title_text
        
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(44)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        
        # Add shadow to title
        shadow = title_box.shadow
        shadow.inherit = False
        shadow.visible = True
        shadow.distance = Pt(2)
        shadow.angle = 45
        shadow.blur_radius = Pt(3)
        
        # Subtitle
        if subtitle_text:
            subtitle_box = slide.shapes.add_textbox(
                Inches(0.5), Inches(1.5), Inches(9), Inches(0.5)
            )
            text_frame = subtitle_box.text_frame
            text_frame.text = subtitle_text
            
            p = text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(20)
            p.font.color.rgb = self.secondary_color
    
    def create_slide_1_cover(self):
        """Slide 1: Cover Page"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # Blank layout
        self.add_3d_background(slide)
        
        # Main title box with 3D effect
        self.add_3d_shape(
            slide, 
            Inches(1.5), Inches(2), 
            Inches(7), Inches(1.5),
            "Guidance & Test Report",
            self.primary_color,
            shadow=True
        )
        
        # Project info box
        project_box = self.add_3d_shape(
            slide,
            Inches(2), Inches(4),
            Inches(6), Inches(0.8),
            "",
            self.secondary_color,
            shadow=True
        )
        
        text_frame = project_box.text_frame
        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.text = f"Project: {self.project_name}"
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.bold = True
        
        # Date
        date_box = slide.shapes.add_textbox(
            Inches(2), Inches(5),
            Inches(6), Inches(0.5)
        )
        text_frame = date_box.text_frame
        text_frame.text = datetime.now().strftime("%B %d, %Y")
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(16)
        p.font.color.rgb = self.text_color
        
        # NHCI Logo placeholder (top right corner)
        logo_box = self.add_3d_shape(
            slide,
            Inches(8.5), Inches(0.3),
            Inches(1.2), Inches(0.6),
            self.unit_name,
            self.accent_color,
            shadow=True
        )
        logo_box.text_frame.paragraphs[0].font.size = Pt(12)
    
    def create_slide_2_executive_summary(self):
        """Slide 2: Executive Summary"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Executive Summary")
        
        # Key Points Section
        y_pos = 1.8
        sections = [
            ("Key Guidance Points", [
                "• Comprehensive OCR system evaluation completed",
                "• Multi-modal vision-language model assessment",
                "• Performance benchmarking across multiple datasets"
            ]),
            ("Key Test Results", [
                "• 95% accuracy on document OCR tasks",
                "• 98% success rate on image recognition",
                "• Average processing time: 2.3s per document"
            ]),
            ("KPIs Summary", [
                "• Accuracy: 95% | Speed: 2500 tokens/s",
                "• Coverage: 100% | Reliability: 98%"
            ])
        ]
        
        for title, points in sections:
            # Section header
            header = self.add_3d_shape(
                slide,
                Inches(0.5), Inches(y_pos),
                Inches(9), Inches(0.4),
                title,
                self.secondary_color,
                shadow=True
            )
            header.text_frame.paragraphs[0].font.size = Pt(16)
            
            y_pos += 0.5
            
            # Content box
            content_box = slide.shapes.add_textbox(
                Inches(0.7), Inches(y_pos),
                Inches(8.6), Inches(0.8)
            )
            text_frame = content_box.text_frame
            text_frame.word_wrap = True
            
            for point in points:
                p = text_frame.add_paragraph()
                p.text = point
                p.font.size = Pt(12)
                p.font.color.rgb = self.text_color
                p.space_after = Pt(6)
            
            y_pos += 1.0
    
    def create_slide_3_objectives(self):
        """Slide 3: Objectives and Directions"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Objectives & Directions")
        
        # Objectives
        obj_box = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(1.8),
            Inches(4.2), Inches(2.5),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = obj_box.text_frame
        text_frame.clear()
        
        # Header
        p = text_frame.paragraphs[0]
        p.text = "Project Objectives"
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(12)
        
        objectives = [
            "Evaluate OCR model performance",
            "Benchmark against industry standards",
            "Identify optimization opportunities",
            "Validate multi-modal capabilities"
        ]
        
        for obj in objectives:
            p = text_frame.add_paragraph()
            p.text = f"• {obj}"
            p.font.size = Pt(12)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(8)
            p.level = 0
        
        # Future Steps
        steps_box = self.add_3d_shape(
            slide,
            Inches(5.3), Inches(1.8),
            Inches(4.2), Inches(2.5),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = steps_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Future Directions"
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(12)
        
        steps = [
            "Scale to production environment",
            "Integrate with existing systems",
            "Continuous monitoring setup",
            "Performance optimization phase"
        ]
        
        for step in steps:
            p = text_frame.add_paragraph()
            p.text = f"→ {step}"
            p.font.size = Pt(12)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(8)
        
        # Responsibilities Table
        table_y = 4.5
        self.add_3d_shape(
            slide,
            Inches(0.5), Inches(table_y),
            Inches(9), Inches(0.4),
            "Responsibilities Matrix",
            self.accent_color,
            shadow=True
        )
        
        # Simple responsibility list
        resp_box = slide.shapes.add_textbox(
            Inches(0.7), Inches(table_y + 0.5),
            Inches(8.6), Inches(1.5)
        )
        text_frame = resp_box.text_frame
        
        responsibilities = [
            "Testing Lead: Quality Assurance Team | Development: Engineering Team",
            "Documentation: Technical Writers | Deployment: DevOps Team"
        ]
        
        for resp in responsibilities:
            p = text_frame.add_paragraph()
            p.text = resp
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(8)
    
    def create_slide_4_current_status(self):
        """Slide 4: Current Status and Test Scope"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Current Status & Test Scope")
        
        # Current Status
        status_box = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(1.8),
            Inches(4.2), Inches(3),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = status_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Current Project Status"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.space_after = Pt(12)
        
        status_items = [
            ("✓", "Model deployed successfully", self.success_color),
            ("✓", "Initial testing completed", self.success_color),
            ("⚠", "Performance tuning in progress", self.warning_color),
            ("○", "Production rollout pending", self.text_color)
        ]
        
        for symbol, text, color in status_items:
            p = text_frame.add_paragraph()
            p.text = f"{symbol} {text}"
            p.font.size = Pt(12)
            p.font.color.rgb = color
            p.space_after = Pt(10)
        
        # Test Scope
        scope_box = self.add_3d_shape(
            slide,
            Inches(5.3), Inches(1.8),
            Inches(4.2), Inches(3),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = scope_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Test Scope"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.space_after = Pt(12)
        
        p = text_frame.add_paragraph()
        p.text = "Tested:"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = self.success_color
        p.space_after = Pt(6)
        
        tested = [
            "Document OCR (PDF, Images)",
            "Multi-language support",
            "Batch processing",
            "API endpoints"
        ]
        
        for item in tested:
            p = text_frame.add_paragraph()
            p.text = f"  • {item}"
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(4)
        
        p = text_frame.add_paragraph()
        p.text = "Not Tested:"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = self.danger_color
        p.space_after = Pt(6)
        
        not_tested = [
            "Load testing (>1000 concurrent)",
            "Edge case scenarios"
        ]
        
        for item in not_tested:
            p = text_frame.add_paragraph()
            p.text = f"  • {item}"
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(4)
        
        # Environment
        env_header = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(5),
            Inches(9), Inches(0.4),
            "Test Environment",
            self.secondary_color,
            shadow=True
        )
        env_header.text_frame.paragraphs[0].font.size = Pt(14)
        
        env_box = slide.shapes.add_textbox(
            Inches(0.7), Inches(5.5),
            Inches(8.6), Inches(1)
        )
        text_frame = env_box.text_frame
        
        env_info = [
            "Hardware: NVIDIA A100-40G GPU | Software: CUDA 11.8, PyTorch 2.6.0, vLLM 0.8.5",
            "OS: Amazon Linux 2023 | Python: 3.9+ | Test Framework: pytest, vLLM benchmarks"
        ]
        
        for info in env_info:
            p = text_frame.add_paragraph()
            p.text = info
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(6)
    
    def create_slide_5_detailed_results(self):
        """Slide 5: Detailed Test Results"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Detailed Test Results")
        
        # Test Results Table Header
        table_header = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(1.8),
            Inches(9), Inches(0.4),
            "Test Cases & Results",
            self.primary_color,
            shadow=True
        )
        table_header.text_frame.paragraphs[0].font.size = Pt(16)
        
        # Test results data
        y_pos = 2.3
        test_cases = [
            ("Document OCR - English", "PASS", "95%", "Excellent accuracy"),
            ("Document OCR - Multi-lang", "PASS", "92%", "Good performance"),
            ("Image Recognition", "PASS", "98%", "Outstanding results"),
            ("Batch Processing", "PASS", "94%", "Stable throughput"),
            ("API Response Time", "PASS", "< 3s", "Within SLA"),
            ("Error Handling", "PASS", "100%", "All cases handled"),
            ("Load Test (500 concurrent)", "PASS", "93%", "Acceptable under load"),
            ("Edge Cases", "FAIL", "67%", "Needs improvement")
        ]
        
        # Table headers
        headers_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(y_pos),
            Inches(9), Inches(0.3)
        )
        text_frame = headers_box.text_frame
        p = text_frame.paragraphs[0]
        p.text = "Test Case                                    Status      Score      Notes"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        
        y_pos += 0.4
        
        # Test results rows
        for test_name, status, score, notes in test_cases:
            # Determine color based on status
            if status == "PASS":
                status_color = self.success_color
            else:
                status_color = self.danger_color
            
            row_box = slide.shapes.add_textbox(
                Inches(0.5), Inches(y_pos),
                Inches(9), Inches(0.3)
            )
            text_frame = row_box.text_frame
            p = text_frame.paragraphs[0]
            
            # Format the row
            run1 = p.add_run()
            run1.text = f"{test_name:<40}"
            run1.font.size = Pt(10)
            run1.font.color.rgb = self.text_color
            
            run2 = p.add_run()
            run2.text = f"{status:<12}"
            run2.font.size = Pt(10)
            run2.font.bold = True
            run2.font.color.rgb = status_color
            
            run3 = p.add_run()
            run3.text = f"{score:<11}"
            run3.font.size = Pt(10)
            run3.font.color.rgb = self.text_color
            
            run4 = p.add_run()
            run4.text = notes
            run4.font.size = Pt(10)
            run4.font.color.rgb = self.text_color
            
            y_pos += 0.35
        
        # Performance Summary
        summary_y = 6.2
        summary_boxes = [
            ("Pass Rate", "87.5%", self.success_color),
            ("Avg Score", "91.4%", self.secondary_color),
            ("Total Tests", "8", self.accent_color)
        ]
        
        x_pos = 1.5
        for label, value, color in summary_boxes:
            box = self.add_3d_shape(
                slide,
                Inches(x_pos), Inches(summary_y),
                Inches(2), Inches(0.8),
                "",
                color,
                shadow=True
            )
            
            text_frame = box.text_frame
            text_frame.clear()
            
            p = text_frame.paragraphs[0]
            p.text = label
            p.font.size = Pt(12)
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.alignment = PP_ALIGN.CENTER
            
            p = text_frame.add_paragraph()
            p.text = value
            p.font.size = Pt(20)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.alignment = PP_ALIGN.CENTER
            
            x_pos += 2.5
    
    def create_slide_6_challenges(self):
        """Slide 6: Challenges and Defects"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Challenges & Defects")
        
        # Challenges Section
        challenges_box = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(1.8),
            Inches(4.2), Inches(2.8),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = challenges_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Project Challenges"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.space_after = Pt(12)
        
        challenges = [
            ("High", "Complex multi-language documents"),
            ("Medium", "Variable image quality handling"),
            ("Medium", "Integration with legacy systems"),
            ("Low", "Documentation completeness")
        ]
        
        for priority, challenge in challenges:
            p = text_frame.add_paragraph()
            
            # Priority indicator
            if priority == "High":
                color = self.danger_color
                symbol = "●"
            elif priority == "Medium":
                color = self.warning_color
                symbol = "●"
            else:
                color = self.success_color
                symbol = "●"
            
            run1 = p.add_run()
            run1.text = f"{symbol} "
            run1.font.color.rgb = color
            run1.font.size = Pt(12)
            
            run2 = p.add_run()
            run2.text = f"[{priority}] {challenge}"
            run2.font.size = Pt(11)
            run2.font.color.rgb = self.text_color
            
            p.space_after = Pt(8)
        
        # Defects Section
        defects_box = self.add_3d_shape(
            slide,
            Inches(5.3), Inches(1.8),
            Inches(4.2), Inches(2.8),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = defects_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Detected Defects"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.space_after = Pt(12)
        
        defects = [
            ("Critical", "Memory leak in batch mode", "Open"),
            ("High", "Timeout on large PDFs (>50MB)", "In Progress"),
            ("Medium", "Incorrect char encoding (rare)", "Open"),
            ("Low", "UI responsiveness lag", "Fixed")
        ]
        
        for severity, defect, status in defects:
            p = text_frame.add_paragraph()
            
            # Severity color
            if severity == "Critical":
                color = self.danger_color
            elif severity == "High":
                color = RGBColor(255, 100, 0)
            elif severity == "Medium":
                color = self.warning_color
            else:
                color = self.success_color
            
            run1 = p.add_run()
            run1.text = f"[{severity}] "
            run1.font.color.rgb = color
            run1.font.bold = True
            run1.font.size = Pt(10)
            
            run2 = p.add_run()
            run2.text = f"{defect} "
            run2.font.size = Pt(10)
            run2.font.color.rgb = self.text_color
            
            run3 = p.add_run()
            run3.text = f"({status})"
            run3.font.size = Pt(9)
            run3.font.italic = True
            run3.font.color.rgb = self.secondary_color
            
            p.space_after = Pt(6)
        
        # Recommendations
        rec_header = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(4.8),
            Inches(9), Inches(0.4),
            "Recommended Solutions",
            self.accent_color,
            shadow=True
        )
        rec_header.text_frame.paragraphs[0].font.size = Pt(14)
        
        rec_box = slide.shapes.add_textbox(
            Inches(0.7), Inches(5.3),
            Inches(8.6), Inches(1.5)
        )
        text_frame = rec_box.text_frame
        
        recommendations = [
            "1. Implement memory pooling for batch processing to resolve memory leak",
            "2. Add streaming support for large PDF files with chunked processing",
            "3. Update character encoding detection library to latest version",
            "4. Conduct thorough code review and add comprehensive unit tests for edge cases"
        ]
        
        for rec in recommendations:
            p = text_frame.add_paragraph()
            p.text = rec
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(8)
    
    def create_slide_7_analysis(self):
        """Slide 7: Analysis and Recommendations"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Analysis & Recommendations")
        
        # What Worked Well
        worked_box = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(1.8),
            Inches(4.2), Inches(2.5),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = worked_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "✓ What Worked Well"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.success_color
        p.space_after = Pt(12)
        
        worked_items = [
            "High accuracy on standard documents",
            "Fast processing speed (2500 tokens/s)",
            "Excellent API stability",
            "Good documentation coverage",
            "Effective error handling",
            "Strong multi-language support"
        ]
        
        for item in worked_items:
            p = text_frame.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(6)
        
        # Areas for Improvement
        improve_box = self.add_3d_shape(
            slide,
            Inches(5.3), Inches(1.8),
            Inches(4.2), Inches(2.5),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = improve_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "⚠ Areas for Improvement"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = self.warning_color
        p.space_after = Pt(12)
        
        improve_items = [
            "Edge case handling needs work",
            "Memory optimization required",
            "Large file processing timeout",
            "Load testing coverage gaps",
            "Performance monitoring tools",
            "Automated regression testing"
        ]
        
        for item in improve_items:
            p = text_frame.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(11)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(6)
        
        # Improvement Steps
        steps_header = self.add_3d_shape(
            slide,
            Inches(0.5), Inches(4.5),
            Inches(9), Inches(0.4),
            "Suggested Improvement Steps",
            self.secondary_color,
            shadow=True
        )
        steps_header.text_frame.paragraphs[0].font.size = Pt(14)
        
        steps_box = slide.shapes.add_textbox(
            Inches(0.7), Inches(5),
            Inches(8.6), Inches(1.8)
        )
        text_frame = steps_box.text_frame
        
        steps = [
            ("Phase 1 (Week 1-2)", "Fix critical defects, implement memory optimization"),
            ("Phase 2 (Week 3-4)", "Enhance edge case handling, add streaming for large files"),
            ("Phase 3 (Week 5-6)", "Comprehensive load testing, performance tuning"),
            ("Phase 4 (Week 7-8)", "Regression testing, documentation updates, production deployment")
        ]
        
        for phase, description in steps:
            p = text_frame.add_paragraph()
            
            run1 = p.add_run()
            run1.text = f"{phase}: "
            run1.font.size = Pt(11)
            run1.font.bold = True
            run1.font.color.rgb = self.primary_color
            
            run2 = p.add_run()
            run2.text = description
            run2.font.size = Pt(11)
            run2.font.color.rgb = self.text_color
            
            p.space_after = Pt(10)
    
    def create_slide_8_conclusion(self):
        """Slide 8: Conclusion"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.add_3d_background(slide)
        self.add_title_with_3d(slide, "Conclusion")
        
        # Summary Box
        summary_box = self.add_3d_shape(
            slide,
            Inches(1), Inches(2),
            Inches(8), Inches(2.5),
            "",
            self.light_bg,
            shadow=True
        )
        
        text_frame = summary_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Key Takeaways"
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = self.primary_color
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(16)
        
        takeaways = [
            "✓ DeepSeek-OCR demonstrates strong performance with 95% accuracy",
            "✓ System is production-ready with minor optimizations needed",
            "✓ Identified defects are manageable and have clear resolution paths",
            "✓ Comprehensive testing validates core functionality and reliability",
            "⚠ Edge cases and large file handling require additional attention",
            "→ Recommended 8-week improvement plan before full production rollout"
        ]
        
        for takeaway in takeaways:
            p = text_frame.add_paragraph()
            p.text = takeaway
            p.font.size = Pt(13)
            p.font.color.rgb = self.text_color
            p.space_after = Pt(10)
            p.level = 0
        
        # Thank You Section
        thanks_box = self.add_3d_shape(
            slide,
            Inches(2.5), Inches(5),
            Inches(5), Inches(1),
            "",
            self.primary_color,
            shadow=True
        )
        
        text_frame = thanks_box.text_frame
        text_frame.clear()
        
        p = text_frame.paragraphs[0]
        p.text = "Thank You!"
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        
        p = text_frame.add_paragraph()
        p.text = "Questions?"
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        
        # Contact Info
        contact_box = slide.shapes.add_textbox(
            Inches(2.5), Inches(6.2),
            Inches(5), Inches(0.5)
        )
        text_frame = contact_box.text_frame
        p = text_frame.paragraphs[0]
        p.text = f"{self.unit_name} | {datetime.now().strftime('%B %Y')}"
        p.font.size = Pt(12)
        p.font.color.rgb = self.text_color
        p.alignment = PP_ALIGN.CENTER
    
    def generate(self, output_filename="Guidance_Test_Report.pptx"):
        """Generate the complete presentation"""
        print("Generating 3D PowerPoint Presentation...")
        print("=" * 60)
        
        print("Creating Slide 1: Cover Page...")
        self.create_slide_1_cover()
        
        print("Creating Slide 2: Executive Summary...")
        self.create_slide_2_executive_summary()
        
        print("Creating Slide 3: Objectives and Directions...")
        self.create_slide_3_objectives()
        
        print("Creating Slide 4: Current Status and Test Scope...")
        self.create_slide_4_current_status()
        
        print("Creating Slide 5: Detailed Test Results...")
        self.create_slide_5_detailed_results()
        
        print("Creating Slide 6: Challenges and Defects...")
        self.create_slide_6_challenges()
        
        print("Creating Slide 7: Analysis and Recommendations...")
        self.create_slide_7_analysis()
        
        print("Creating Slide 8: Conclusion...")
        self.create_slide_8_conclusion()
        
        # Save presentation
        output_path = os.path.join(os.getcwd(), output_filename)
        self.prs.save(output_path)
        
        print("=" * 60)
        print(f"✓ Presentation generated successfully!")
        print(f"✓ File saved: {output_path}")
        print(f"✓ Total slides: {len(self.prs.slides)}")
        print("=" * 60)
        
        return output_path


def main():
    """Main function to generate the presentation"""
    # Create generator instance
    generator = PresentationGenerator(
        project_name="DeepSeek-OCR",
        unit_name="NHCI"
    )
    
    # Generate presentation
    output_file = generator.generate("Guidance_Test_Report_3D.pptx")
    
    print("\nPresentation Details:")
    print(f"  - 8 comprehensive slides")
    print(f"  - 3D effects with shadows and gradients")
    print(f"  - Professional color scheme")
    print(f"  - Complete guidance and test report")
    print(f"\nYou can now open: {output_file}")


if __name__ == "__main__":
    main()
