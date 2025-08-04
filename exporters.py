"""
Exporters for different output formats.
"""

import json
import csv
import logging
from typing import List, Dict, Any
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml

from models import Week, Day, Meal, NutritionFacts

logger = logging.getLogger(__name__)


class WordExporter:
    """Export meal data to Word document format."""
    
    def __init__(self):
        self.language_texts = {
            'en': {
                'title': 'Meal Plan',
                'week': 'Week',
                'day': 'Day',
                'breakfast': 'Breakfast',
                'snack': 'Snack',
                'lunch': 'Lunch',
                'dinner': 'Dinner',
                'ingredients': 'Ingredients',
                'instructions': 'Instructions',
                'nutrition_facts': 'Nutrition Facts',
                'calories': 'Calories',
                'carbs': 'Carbohydrates',
                'protein': 'Protein',
                'fat': 'Fat',
                'fiber': 'Fiber',
                'sugar': 'Sugar',
                'sodium': 'Sodium',
                'daily_summary': 'Daily Summary',
                'weekly_summary': 'Weekly Summary',
                'total': 'Total',
                'average': 'Average',
                'g': 'g',
                'mg': 'mg',
                'kcal': 'kcal'
            },
            'uk': {
                'title': 'План Харчування',
                'week': 'Тиждень',
                'day': 'День',
                'breakfast': 'Сніданок',
                'snack': 'Перекус',
                'lunch': 'Обід',
                'dinner': 'Вечеря',
                'ingredients': 'Інгредієнти',
                'instructions': 'Інструкції',
                'nutrition_facts': 'Поживна Цінність',
                'calories': 'Калорії',
                'carbs': 'Вуглеводи',
                'protein': 'Білки',
                'fat': 'Жири',
                'fiber': 'Клітковина',
                'sugar': 'Цукор',
                'sodium': 'Натрій',
                'daily_summary': 'Денний Підсумок',
                'weekly_summary': 'Тижневий Підсумок',
                'total': 'Всього',
                'average': 'Середнє',
                'g': 'г',
                'mg': 'мг',
                'kcal': 'ккал'
            }
        }
    
    def export(self, weeks: List[Week], output_file: str, language: str = 'en') -> None:
        """Export weeks data to Word document."""
        try:
            doc = Document()
            texts = self.language_texts.get(language, self.language_texts['en'])
            
            # Set up document styles
            self._setup_document_styles(doc)
            
            # Add title
            title = doc.add_heading(texts['title'], 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Add content for each week
            for week in weeks:
                self._add_week_section(doc, week, texts)
            
            # Save document
            doc.save(output_file)
            logger.info(f"Word document exported to: {output_file}")
            
        except Exception as e:
            logger.error(f"Error exporting Word document: {str(e)}")
            raise
    
    def _setup_document_styles(self, doc: Document) -> None:
        """Set up document styles and formatting."""
        # Set page margins
        sections = doc.sections
        for section in sections:
            section.top_margin = Inches(1)
            section.bottom_margin = Inches(1)
            section.left_margin = Inches(1)
            section.right_margin = Inches(1)
    
    def _add_week_section(self, doc: Document, week: Week, texts: Dict[str, str]) -> None:
        """Add a week section to the document."""
        # Add week header
        week_heading = doc.add_heading(f"{texts['week']} {week.week_number}", level=1)
        week_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add days for this week
        for day in week.days:
            self._add_day_section(doc, day, texts)
        
        # Add weekly summary
        self._add_weekly_summary(doc, week, texts)
        
        # Add page break between weeks
        doc.add_page_break()
    
    def _add_day_section(self, doc: Document, day: Day, texts: Dict[str, str]) -> None:
        """Add a day section to the document."""
        # Add day header
        day_heading = doc.add_heading(f"{texts['day']} {day.day_number}", level=2)
        
        # Create daily meal table
        self._add_daily_meal_table(doc, day, texts)
        
        # Add recipe sections
        self._add_recipe_sections(doc, day, texts)
        
        # Add daily nutrition summary
        self._add_daily_summary(doc, day, texts)
        
        # Add spacing
        doc.add_paragraph()
    
    def _add_daily_meal_table(self, doc: Document, day: Day, texts: Dict[str, str]) -> None:
        """Add daily meal overview table."""
        # Create table
        table = doc.add_table(rows=1, cols=5)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Add headers
        headers = [texts['breakfast'], texts['snack'], texts['lunch'], texts['dinner'], texts['nutrition_facts']]
        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = header
            header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add meal data
        meals = [day.breakfast, day.snack, day.lunch, day.dinner]
        row = table.add_row()
        
        for i, meal in enumerate(meals):
            cell = row.cells[i]
            if meal:
                cell.text = meal.name
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                cell.text = "-"
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add nutrition summary cell
        nutrition_cell = row.cells[4]
        total_nutrition = day.get_total_nutrition()
        nutrition_text = f"{texts['calories']}: {total_nutrition.calories:.0f} {texts['kcal']}\n"
        nutrition_text += f"{texts['protein']}: {total_nutrition.protein:.1f}{texts['g']}\n"
        nutrition_text += f"{texts['carbs']}: {total_nutrition.carbs:.1f}{texts['g']}\n"
        nutrition_text += f"{texts['fat']}: {total_nutrition.fat:.1f}{texts['g']}"
        nutrition_cell.text = nutrition_text
        nutrition_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    def _add_recipe_sections(self, doc: Document, day: Day, texts: Dict[str, str]) -> None:
        """Add detailed recipe sections for each meal."""
        meals = [
            (day.breakfast, texts['breakfast']),
            (day.snack, texts['snack']),
            (day.lunch, texts['lunch']),
            (day.dinner, texts['dinner'])
        ]
        
        for meal, meal_type in meals:
            if meal:
                self._add_meal_recipe(doc, meal, meal_type, texts)
    
    def _add_meal_recipe(self, doc: Document, meal: Meal, meal_type: str, texts: Dict[str, str]) -> None:
        """Add detailed recipe for a single meal."""
        # Add meal header
        meal_heading = doc.add_heading(f"{meal_type}: {meal.name}", level=3)
        
        # Add ingredients
        if meal.ingredients:
            doc.add_heading(texts['ingredients'], level=4)
            for ingredient in meal.ingredients:
                p = doc.add_paragraph(ingredient, style='List Bullet')
        
        # Add instructions
        if meal.instructions:
            doc.add_heading(texts['instructions'], level=4)
            for instruction in meal.instructions:
                p = doc.add_paragraph(instruction, style='List Number')
        
        # Add nutrition facts
        if meal.nutrition:
            self._add_nutrition_facts(doc, meal.nutrition, texts)
    
    def _add_nutrition_facts(self, doc: Document, nutrition: NutritionFacts, texts: Dict[str, str]) -> None:
        """Add nutrition facts table."""
        doc.add_heading(texts['nutrition_facts'], level=4)
        
        # Create nutrition table
        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        
        # Add headers
        header_cells = table.rows[0].cells
        header_cells[0].text = texts['nutrition_facts']
        header_cells[1].text = "Amount"
        
        # Add nutrition data
        nutrition_data = [
            (texts['calories'], f"{nutrition.calories:.0f} {texts['kcal']}"),
            (texts['protein'], f"{nutrition.protein:.1f} {texts['g']}"),
            (texts['carbs'], f"{nutrition.carbs:.1f} {texts['g']}"),
            (texts['fat'], f"{nutrition.fat:.1f} {texts['g']}"),
            (texts['fiber'], f"{nutrition.fiber:.1f} {texts['g']}"),
            (texts['sugar'], f"{nutrition.sugar:.1f} {texts['g']}"),
            (texts['sodium'], f"{nutrition.sodium:.0f} {texts['mg']}")
        ]
        
        for nutrient, amount in nutrition_data:
            row = table.add_row()
            row.cells[0].text = nutrient
            row.cells[1].text = amount
    
    def _add_daily_summary(self, doc: Document, day: Day, texts: Dict[str, str]) -> None:
        """Add daily nutrition summary."""
        doc.add_heading(texts['daily_summary'], level=4)
        
        total_nutrition = day.get_total_nutrition()
        
        summary_text = f"{texts['calories']}: {total_nutrition.calories:.0f} {texts['kcal']} | "
        summary_text += f"{texts['protein']}: {total_nutrition.protein:.1f}{texts['g']} | "
        summary_text += f"{texts['carbs']}: {total_nutrition.carbs:.1f}{texts['g']} | "
        summary_text += f"{texts['fat']}: {total_nutrition.fat:.1f}{texts['g']}"
        
        p = doc.add_paragraph(summary_text)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    def _add_weekly_summary(self, doc: Document, week: Week, texts: Dict[str, str]) -> None:
        """Add weekly nutrition summary."""
        doc.add_heading(texts['weekly_summary'], level=3)
        
        total_nutrition = week.get_total_nutrition()
        avg_nutrition = week.get_average_daily_nutrition()
        
        # Create summary table
        table = doc.add_table(rows=1, cols=3)
        table.style = 'Table Grid'
        
        # Add headers
        headers = [texts['nutrition_facts'], texts['total'], texts['average']]
        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = header
            header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add nutrition data
        nutrition_data = [
            (texts['calories'], total_nutrition.calories, avg_nutrition.calories),
            (texts['protein'], total_nutrition.protein, avg_nutrition.protein),
            (texts['carbs'], total_nutrition.carbs, avg_nutrition.carbs),
            (texts['fat'], total_nutrition.fat, avg_nutrition.fat),
            (texts['fiber'], total_nutrition.fiber, avg_nutrition.fiber),
            (texts['sugar'], total_nutrition.sugar, avg_nutrition.sugar),
            (texts['sodium'], total_nutrition.sodium, avg_nutrition.sodium)
        ]
        
        for nutrient, total, avg in nutrition_data:
            row = table.add_row()
            row.cells[0].text = nutrient
            row.cells[1].text = f"{total:.1f}"
            row.cells[2].text = f"{avg:.1f}"
            
            # Center align
            for cell in row.cells:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER


class JSONExporter:
    """Export meal data to JSON format."""
    
    def export(self, data: Dict[str, Any], output_file: str) -> None:
        """Export data to JSON file."""
        try:
            with open(output_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            logger.info(f"JSON data exported to: {output_file}")
        except Exception as e:
            logger.error(f"Error exporting JSON: {str(e)}")
            raise


class CSVExporter:
    """Export meal data to CSV format."""
    
    def export(self, days: List[Day], output_file: str) -> None:
        """Export days data to CSV file."""
        try:
            with open(output_file, 'w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                
                # Write header
                header = [
                    'Day', 'Meal_Type', 'Meal_Name', 'Ingredients', 'Instructions',
                    'Calories', 'Protein_g', 'Carbs_g', 'Fat_g', 'Fiber_g', 'Sugar_g', 'Sodium_mg'
                ]
                writer.writerow(header)
                
                # Write data
                for day in days:
                    for meal in day.get_meals():
                        ingredients_text = '; '.join(meal.ingredients)
                        instructions_text = '; '.join(meal.instructions)
                        
                        nutrition = meal.nutrition or NutritionFacts()
                        
                        row = [
                            day.day_number,
                            meal.meal_type,
                            meal.name,
                            ingredients_text,
                            instructions_text,
                            nutrition.calories,
                            nutrition.protein,
                            nutrition.carbs,
                            nutrition.fat,
                            nutrition.fiber,
                            nutrition.sugar,
                            nutrition.sodium
                        ]
                        writer.writerow(row)
            
            logger.info(f"CSV data exported to: {output_file}")
        except Exception as e:
            logger.error(f"Error exporting CSV: {str(e)}")
            raise 