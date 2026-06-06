"""
Generador de reportes PDF desde Excel.
Carga cualquier .xlsx y produce un PDF con resumen estadístico + tablas de datos.
"""

import os
import pandas as pd
from datetime import datetime

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle,
    Paragraph, Spacer, HRFlowable, PageBreak
)
from reportlab.lib.enums import TA_LEFT

# ── Paleta de colores ──────────────────────────────────────────────────────────
C_DARK    = colors.HexColor('#111111')
C_BLUE    = colors.HexColor('#2563eb')
C_LIGHT   = colors.HexColor('#f8fafc')
C_BORDER  = colors.HexColor('#e2e8f0')
C_MUTED   = colors.HexColor('#64748b')
C_WHITE   = colors.white
C_GREEN   = colors.HexColor('#16a34a')
C_RED     = colors.HexColor('#dc2626')


class ReportGenerator:
    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.filename   = os.path.basename(excel_path)
        self.output     = os.path.splitext(excel_path)[0] + '_reporte.pdf'
        self.date_str   = datetime.now().strftime('%d/%m/%Y  %H:%M')

    # ── Carga de datos ─────────────────────────────────────────────────────────
    def _load(self) -> dict[str, pd.DataFrame]:
        if self.excel_path.endswith('.csv'):
            return {'Datos': pd.read_csv(self.excel_path)}
        xl = pd.ExcelFile(self.excel_path)
        return {
            name: xl.parse(name)
            for name in xl.sheet_names
            if not xl.parse(name).empty
        }

    # ── Encabezado y pie de página ─────────────────────────────────────────────
    def _header_footer(self, canvas, doc):
        canvas.saveState()
        w, h = doc.pagesize

        # Barra superior oscura
        canvas.setFillColor(C_DARK)
        canvas.rect(0, h - 38*mm, w, 38*mm, fill=1, stroke=0)

        # Título
        canvas.setFillColor(C_WHITE)
        canvas.setFont('Helvetica-Bold', 15)
        canvas.drawString(18*mm, h - 16*mm, 'Reporte Automático')

        # Nombre del archivo
        canvas.setFont('Helvetica', 9)
        canvas.setFillColor(colors.HexColor('#94a3b8'))
        canvas.drawString(18*mm, h - 26*mm, self.filename)

        # Fecha (derecha)
        canvas.setFont('Helvetica', 9)
        canvas.drawRightString(w - 18*mm, h - 20*mm, self.date_str)

        # Pie de página
        canvas.setFillColor(C_BORDER)
        canvas.rect(0, 0, w, 12*mm, fill=1, stroke=0)
        canvas.setFillColor(C_MUTED)
        canvas.setFont('Helvetica', 7.5)
        canvas.drawString(18*mm, 4*mm, 'github.com/blu-chl/reporte-automatico')
        canvas.drawRightString(w - 18*mm, 4*mm, f'Página {doc.page}')

        canvas.restoreState()

    # ── Tabla de resumen estadístico ───────────────────────────────────────────
    def _summary_table(self, df: pd.DataFrame):
        num_cols = df.select_dtypes(include='number').columns.tolist()
        if not num_cols:
            return None

        rows = [['Columna', 'Filas', 'Total', 'Promedio', 'Mínimo', 'Máximo']]
        for col in num_cols:
            s = df[col].dropna()
            rows.append([
                col,
                str(len(s)),
                f"{s.sum():,.2f}",
                f"{s.mean():,.2f}",
                f"{s.min():,.2f}",
                f"{s.max():,.2f}",
            ])

        widths = [6.5*cm, 2*cm, 3.2*cm, 3.2*cm, 3.2*cm, 3.2*cm]
        t = Table(rows, colWidths=widths, repeatRows=1)
        t.setStyle(TableStyle([
            ('BACKGROUND',    (0, 0), (-1, 0),  C_BLUE),
            ('TEXTCOLOR',     (0, 0), (-1, 0),  C_WHITE),
            ('FONTNAME',      (0, 0), (-1, 0),  'Helvetica-Bold'),
            ('FONTSIZE',      (0, 0), (-1, 0),  8.5),
            ('ALIGN',         (0, 0), (-1, 0),  'CENTER'),
            ('TOPPADDING',    (0, 0), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
            ('LEFTPADDING',   (0, 0), (-1, -1), 8),
            ('RIGHTPADDING',  (0, 0), (-1, -1), 8),
            ('FONTNAME',      (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE',      (0, 1), (-1, -1), 8),
            ('ALIGN',         (1, 1), (-1, -1), 'RIGHT'),
            ('ALIGN',         (0, 1), (0,  -1), 'LEFT'),
            ('LINEBELOW',     (0, 0), (-1, 0),  1.2, C_BLUE),
            ('GRID',          (0, 0), (-1, -1), 0.4, C_BORDER),
            *[('BACKGROUND',  (0, i), (-1, i),  C_LIGHT) for i in range(2, len(rows), 2)],
        ]))
        return t

    # ── Tabla de datos ─────────────────────────────────────────────────────────
    def _data_table(self, df: pd.DataFrame, page_width: float):
        MAX_ROWS = 50
        display = df.head(MAX_ROWS)
        headers = list(display.columns)
        n_cols  = len(headers)

        def fmt(v):
            if pd.isna(v):          return '—'
            if isinstance(v, float): return f"{v:,.2f}"
            if isinstance(v, int):   return f"{v:,}"
            s = str(v)
            return s[:35] + '…' if len(s) > 35 else s

        body = [[fmt(v) for v in row] for row in display.itertuples(index=False)]
        data = [headers] + body

        usable = page_width - 36*mm
        col_w  = [usable / n_cols] * n_cols

        t = Table(data, colWidths=col_w, repeatRows=1)
        t.setStyle(TableStyle([
            ('BACKGROUND',    (0, 0), (-1, 0),  C_DARK),
            ('TEXTCOLOR',     (0, 0), (-1, 0),  C_WHITE),
            ('FONTNAME',      (0, 0), (-1, 0),  'Helvetica-Bold'),
            ('FONTSIZE',      (0, 0), (-1, 0),  8),
            ('ALIGN',         (0, 0), (-1, 0),  'CENTER'),
            ('TOPPADDING',    (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('LEFTPADDING',   (0, 0), (-1, -1), 5),
            ('RIGHTPADDING',  (0, 0), (-1, -1), 5),
            ('FONTNAME',      (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE',      (0, 1), (-1, -1), 7.5),
            ('LINEBELOW',     (0, 0), (-1, 0),  1,   C_DARK),
            ('GRID',          (0, 0), (-1, -1), 0.3, C_BORDER),
            *[('BACKGROUND',  (0, i), (-1, i),  C_LIGHT) for i in range(2, len(data), 2)],
        ]))
        return t

    # ── Generar PDF ────────────────────────────────────────────────────────────
    def generate(self) -> str:
        sheets = self._load()

        # Usar landscape si alguna hoja tiene muchas columnas
        max_cols   = max(len(df.columns) for df in sheets.values())
        page_size  = landscape(A4) if max_cols > 8 else A4
        page_w, _  = page_size

        doc = SimpleDocTemplate(
            self.output,
            pagesize=page_size,
            topMargin=44*mm,
            bottomMargin=18*mm,
            leftMargin=18*mm,
            rightMargin=18*mm,
        )

        styles = getSampleStyleSheet()
        sheet_style = ParagraphStyle('SheetTitle',
            parent=styles['Heading2'],
            fontSize=13, fontName='Helvetica-Bold',
            textColor=C_DARK, spaceBefore=8, spaceAfter=4)
        label_style = ParagraphStyle('Label',
            parent=styles['Normal'],
            fontSize=7.5, fontName='Helvetica',
            textColor=C_MUTED, spaceBefore=10, spaceAfter=3,
            alignment=TA_LEFT)

        story = []
        for i, (name, df) in enumerate(sheets.items()):
            if i > 0:
                story.append(PageBreak())

            story.append(Paragraph(name, sheet_style))
            story.append(HRFlowable(width='100%', thickness=0.8, color=C_BORDER))
            story.append(Spacer(1, 2*mm))

            nr, nc = df.shape
            num_c  = len(df.select_dtypes(include='number').columns)
            story.append(Paragraph(
                f"{nr} filas  ·  {nc} columnas  ·  {num_c} columnas numéricas",
                label_style))

            # Resumen
            summary = self._summary_table(df)
            if summary:
                story.append(Paragraph('RESUMEN ESTADÍSTICO', label_style))
                story.append(summary)
                story.append(Spacer(1, 5*mm))

            # Datos
            label = f"DATOS {'— primeras 50 de ' + str(nr) + ' filas' if nr > 50 else ''}"
            story.append(Paragraph(label, label_style))
            story.append(self._data_table(df, page_w))

            if nr > 50:
                story.append(Spacer(1, 2*mm))
                story.append(Paragraph(
                    f'Se muestran las primeras 50 filas de {nr} totales.',
                    label_style))

        doc.build(story,
                  onFirstPage=self._header_footer,
                  onLaterPages=self._header_footer)
        return self.output


# Necesario para el import de cm en la clase
from reportlab.lib.units import cm
