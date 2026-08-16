import os
import sys
import uno
import unohelper
from com.sun.star.task import XJob
from com.sun.star.lang import XServiceInfo

IMPLEMENTATION_NAME = "org.libreoffice.extensions.AccessibilityChecker"

SERVICE_NAMES = (
    "com.sun.star.task.Job",
    "org.libreoffice.extensions.AccessibilityChecker"
)

def calculate_contrast(fg_color, bg_color):
    """Calculates WCAG contrast ratio between two UNO integer colors."""
    def get_luminance(c):
        # Default to black (-1) or white (-1 for background) if not set
        if c == -1: return 0.0 # Simplify: assume missing FG is black, missing BG is handled outside
        r = ((c >> 16) & 255) / 255.0
        g = ((c >> 8) & 255) / 255.0
        b = (c & 255) / 255.0
        
        r = r / 12.92 if r <= 0.03928 else ((r + 0.055) / 1.055) ** 2.4
        g = g / 12.92 if g <= 0.03928 else ((g + 0.055) / 1.055) ** 2.4
        b = b / 12.92 if b <= 0.03928 else ((b + 0.055) / 1.055) ** 2.4
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    # Treat -1 background as white (16777215)
    bg = 16777215 if bg_color == -1 else bg_color
    fg = 0 if fg_color == -1 else fg_color

    l1 = get_luminance(fg)
    l2 = get_luminance(bg)
    
    light = max(l1, l2)
    dark = min(l1, l2)
    return (light + 0.05) / (dark + 0.05)

class AccessibilityScanner:
    """Core engine for scanning a LibreOffice Writer document for accessibility issues."""
    
    def __init__(self, ctx, doc):
        self.ctx = ctx
        self.doc = doc
        self.issues = {"Global / Metadata": []}
        self.current_section = "Document Start"
        
    def add_issue(self, message, section=None):
        target_section = section or self.current_section
        if target_section not in self.issues:
            self.issues[target_section] = []
        self.issues[target_section].append(message)

    def run_all_checks(self):
        self.check_metadata()
        self.scan_document_structure()
        self.check_tables()
        self.check_images()
        self.report_issues()

    def check_metadata(self):
        doc_props = self.doc.getDocumentProperties()
        if not doc_props.Title:
            self.add_issue("Metadata: Document Title is missing.", "Global / Metadata")
        if not doc_props.Language:
            self.add_issue("Metadata: Document Language is not set.", "Global / Metadata")

    def check_tables(self):
        tables = self.doc.getTextTables()
        for i in range(tables.getCount()):
            table = tables.getByIndex(i)
            if not table.RepeatHeadline:
                self.add_issue(f"Tables: Table '{table.getName()}' does not have a repeating header row.", "Global / Elements")

    def check_images(self):
        graphics = self.doc.getGraphicObjects()
        for i in range(graphics.getCount()):
            graphic = graphics.getByIndex(i)
            title = getattr(graphic, "Title", "")
            desc = getattr(graphic, "Description", "")
            if not title and not desc:
                self.add_issue(f"Images: Graphic '{graphic.getName()}' is missing Alt Text (Title/Description).", "Global / Elements")

    def scan_document_structure(self):
        text = self.doc.getText()
        enum = text.createEnumeration()
        
        current_level = 0
        para_count = 0
        empty_streak = 0
        
        while enum.hasMoreElements():
            element = enum.nextElement()
            
            if element.supportsService("com.sun.star.text.Paragraph"):
                para_count += 1
                text_content = element.getString()
                level = getattr(element, "OutlineLevel", 0)
                
                # --- HEADING & SECTION TRACKING ---
                if level == 1:
                    self.current_section = f"Heading 1: {text_content.strip()}"
                
                if level > 0 and text_content.strip():
                    if current_level == 0 and level > 1:
                        self.add_issue(f"(Para {para_count}) Hierarchy: Started with Level {level} instead of Level 1.")
                    elif current_level > 0 and level > current_level + 1:
                        self.add_issue(f"(Para {para_count}) Hierarchy: Skipped from Level {current_level} to Level {level}.")
                    current_level = level

                # --- EMPTY PARAGRAPHS ---
                if not text_content.strip() and level == 0:
                    empty_streak += 1
                    if empty_streak == 3:
                        self.add_issue(f"(Para {para_count}) Spacing: 3+ consecutive empty paragraphs. Use page breaks or styles instead.")
                else:
                    empty_streak = 0
                    
                # --- LONG SENTENCES ---
                sentences = text_content.split('.')
                for s in sentences:
                    if len(s.split()) > 35:
                        self.add_issue(f"(Para {para_count}) Cognitive: Very long sentence detected (>35 words).")
                        break # Only warn once per paragraph to avoid spam

                # --- TEXT PORTION CHECKS (Fonts, Contrast, Links) ---
                portion_enum = element.createEnumeration()
                while portion_enum.hasMoreElements():
                    portion = portion_enum.nextElement()
                    if portion.supportsService("com.sun.star.text.TextPortion"):
                        
                        # Tiny Fonts
                        size = getattr(portion, "CharHeight", 12.0)
                        if size and size < 11.0 and portion.getString().strip():
                            self.add_issue(f"(Para {para_count}) Vision: Tiny font size detected ({size}pt). Minimum recommended is 11pt.")
                            
                        # Hyperlinks
                        url = getattr(portion, "HyperLinkURL", "")
                        if url:
                            link_text = portion.getString().strip().lower()
                            suspicious_texts = ["click here", "read more", "more info", "link", url.lower()]
                            if link_text in suspicious_texts:
                                self.add_issue(f"(Para {para_count}) Screen Reader: Uninformative hyperlink text used ('{link_text}').")

                        # Contrast (WCAG 4.5:1 threshold)
                        fg_color = getattr(portion, "CharColor", -1)
                        bg_color = getattr(portion, "CharBackColor", -1)
                        if fg_color != -1 and portion.getString().strip():
                            ratio = calculate_contrast(fg_color, bg_color)
                            if ratio < 4.5:
                                self.add_issue(f"(Para {para_count}) Vision: Poor text contrast ratio ({round(ratio, 2)}:1). Needs to be at least 4.5:1.")

    def report_issues(self):
        """Creates a new document to display formatted scan results."""
        desktop = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        report_doc = desktop.loadComponentFromURL("private:factory/swriter", "_blank", 0, ())
        report_text = report_doc.getText()
        cursor = report_text.createTextCursor()
        
        # Title Formatting
        report_text.insertString(cursor, "Document Accessibility Report\n", False)
        cursor.gotoStart(False)
        cursor.gotoEnd(True)
        cursor.setPropertyValue("CharWeight", 150.0) # Bold
        cursor.setPropertyValue("CharHeight", 18.0)
        cursor.collapseToEnd()
        report_text.insertString(cursor, "=" * 50 + "\n\n", False)
        
        # Calculate total issues
        total_issues = sum(len(issues) for issues in self.issues.values())
        
        if total_issues == 0:
            report_text.insertString(cursor, "Excellent work! No accessibility issues were found.\n", False)
            return

        report_text.insertString(cursor, f"Found {total_issues} potential accessibility issues. Please review the sections below:\n\n", False)
        
        # Print issues grouped by section
        for section, issues in self.issues.items():
            if not issues:
                continue
                
            # Insert Section Header
            cursor.setPropertyValue("CharWeight", 150.0)
            report_text.insertString(cursor, f"--- {section} ---\n", False)
            cursor.setPropertyValue("CharWeight", 100.0) # Reset to normal
            
            # Insert Issues
            for issue in issues:
                report_text.insertString(cursor, f"  • {issue}\n", False)
            
            report_text.insertString(cursor, "\n", False)


class AccessibilityCheckerMain(unohelper.Base, XJob, XServiceInfo):
    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, args):
        desktop = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        doc = desktop.getCurrentComponent()

        if not doc or not doc.supportsService("com.sun.star.text.TextDocument"):
            return () 

        scanner = AccessibilityScanner(self.ctx, doc)
        scanner.run_all_checks()
        return ()

    def getImplementationName(self):
        return IMPLEMENTATION_NAME

    def supportsService(self, service_name):
        return service_name in SERVICE_NAMES

    def getSupportedServiceNames(self):
        return SERVICE_NAMES

g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(
    AccessibilityCheckerMain,
    IMPLEMENTATION_NAME,
    SERVICE_NAMES,
)