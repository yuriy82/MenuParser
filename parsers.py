"""
Parsers for different file formats and data processing.
"""

import os
import re
import logging
from abc import ABC, abstractmethod
from typing import Dict, List, Optional, Tuple
from pathlib import Path

import pandas as pd
import numpy as np
from docx import Document
import PyPDF2
import pytesseract
from PIL import Image

from models import Meal, NutritionFacts

logger = logging.getLogger(__name__)


class BaseParser(ABC):
    """Base parser class."""
    
    @abstractmethod
    def parse(self, file_path: str) -> str:
        """Parse file and return extracted text."""
        pass


class PDFParser(BaseParser):
    """Parser for PDF files."""
    
    def parse(self, file_path: str) -> str:
        """Extract text from PDF file."""
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                text = ""
                for page in pdf_reader.pages:
                    text += page.extract_text() + "\n"
                return text.strip()
        except Exception as e:
            logger.error(f"Error parsing PDF file {file_path}: {str(e)}")
            raise


class DOCXParser(BaseParser):
    """Parser for DOCX files."""
    
    def parse(self, file_path: str) -> str:
        """Extract text from DOCX file."""
        try:
            doc = Document(file_path)
            text = ""
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            return text.strip()
        except Exception as e:
            logger.error(f"Error parsing DOCX file {file_path}: {str(e)}")
            raise


class TextParser(BaseParser):
    """Parser for plain text files."""
    
    def parse(self, file_path: str) -> str:
        """Read text from file."""
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                return file.read().strip()
        except UnicodeDecodeError:
            # Try with different encoding
            with open(file_path, 'r', encoding='latin-1') as file:
                return file.read().strip()
        except Exception as e:
            logger.error(f"Error parsing text file {file_path}: {str(e)}")
            raise


class OCRParser(BaseParser):
    """Parser for image files using OCR."""
    
    def parse(self, file_path: str) -> str:
        """Extract text from image using OCR."""
        try:
            image = Image.open(file_path)
            text = pytesseract.image_to_string(image)
            return text.strip()
        except Exception as e:
            logger.error(f"Error parsing image file {file_path}: {str(e)}")
            raise


class LanguageDetector:
    """Detect language of input text."""
    
    def __init__(self):
        # Ukrainian character patterns
        self.ukrainian_chars = re.compile(r'[а-яёіїєґ]', re.IGNORECASE)
        
        # Ukrainian words
        self.ukrainian_words = {
            'сніданок', 'перекус', 'обід', 'вечеря', 'день',
            'інгредієнти', 'інструкції', 'калорії', 'білки', 'жири'
        }
    
    def detect(self, text: str) -> str:
        """Detect language of the text."""
        # Count Ukrainian characters
        ukrainian_char_count = len(self.ukrainian_chars.findall(text))
        
        # Count Ukrainian words
        text_lower = text.lower()
        ukrainian_word_count = sum(1 for word in self.ukrainian_words if word in text_lower)
        
        # If we find Ukrainian characters or words, assume Ukrainian
        if ukrainian_char_count > 0 or ukrainian_word_count > 0:
            return 'uk'
        else:
            return 'en'


class NutritionCalculator:
    """Calculate nutrition facts for meals."""
    
    def __init__(self):
        # Default nutrition database
        self.nutrition_db = {
            # Common ingredients with nutrition per 100g
            'chicken': {'calories': 165, 'carbs': 0, 'protein': 25, 'fat': 3, 'fiber': 0, 'sugar': 0, 'sodium': 74},
            'salmon': {'calories': 208, 'carbs': 0, 'protein': 22, 'fat': 13, 'fiber': 0, 'sugar': 0, 'sodium': 59},
            'oats': {'calories': 389, 'carbs': 68, 'protein': 13, 'fat': 6, 'fiber': 10, 'sugar': 1, 'sodium': 2},
            'rice': {'calories': 130, 'carbs': 28, 'protein': 2, 'fat': 0, 'fiber': 0, 'sugar': 0, 'sodium': 1},
            'pasta': {'calories': 131, 'carbs': 25, 'protein': 5, 'fat': 1, 'fiber': 2, 'sugar': 1, 'sodium': 1},
            'bread': {'calories': 265, 'carbs': 49, 'protein': 9, 'fat': 3, 'fiber': 3, 'sugar': 3, 'sodium': 491},
            'eggs': {'calories': 155, 'carbs': 1, 'protein': 13, 'fat': 11, 'fiber': 0, 'sugar': 1, 'sodium': 124},
            'milk': {'calories': 42, 'carbs': 5, 'protein': 3, 'fat': 1, 'fiber': 0, 'sugar': 5, 'sodium': 44},
            'cheese': {'calories': 113, 'carbs': 1, 'protein': 7, 'fat': 9, 'fiber': 0, 'sugar': 1, 'sodium': 190},
            'yogurt': {'calories': 59, 'carbs': 3, 'protein': 10, 'fat': 0, 'fiber': 0, 'sugar': 3, 'sodium': 36},
            'apple': {'calories': 52, 'carbs': 14, 'protein': 0, 'fat': 0, 'fiber': 2, 'sugar': 10, 'sodium': 1},
            'banana': {'calories': 89, 'carbs': 23, 'protein': 1, 'fat': 0, 'fiber': 3, 'sugar': 12, 'sodium': 1},
            'orange': {'calories': 47, 'carbs': 12, 'protein': 1, 'fat': 0, 'fiber': 2, 'sugar': 9, 'sodium': 0},
            'broccoli': {'calories': 34, 'carbs': 7, 'protein': 2, 'fat': 0, 'fiber': 3, 'sugar': 1, 'sodium': 33},
            'carrots': {'calories': 41, 'carbs': 10, 'protein': 1, 'fat': 0, 'fiber': 3, 'sugar': 5, 'sodium': 69},
            'spinach': {'calories': 23, 'carbs': 4, 'protein': 3, 'fat': 0, 'fiber': 2, 'sugar': 1, 'sodium': 79},
            'tomatoes': {'calories': 18, 'carbs': 4, 'protein': 1, 'fat': 0, 'fiber': 1, 'sugar': 3, 'sodium': 5},
            'onions': {'calories': 40, 'carbs': 9, 'protein': 1, 'fat': 0, 'fiber': 2, 'sugar': 4, 'sodium': 4},
            'garlic': {'calories': 149, 'carbs': 33, 'protein': 6, 'fat': 0, 'fiber': 2, 'sugar': 1, 'sodium': 17},
            'olive oil': {'calories': 884, 'carbs': 0, 'protein': 0, 'fat': 100, 'fiber': 0, 'sugar': 0, 'sodium': 2},
            'butter': {'calories': 717, 'carbs': 0, 'protein': 1, 'fat': 81, 'fiber': 0, 'sugar': 0, 'sodium': 643},
            'sugar': {'calories': 387, 'carbs': 100, 'protein': 0, 'fat': 0, 'fiber': 0, 'sugar': 100, 'sodium': 0},
            'salt': {'calories': 0, 'carbs': 0, 'protein': 0, 'fat': 0, 'fiber': 0, 'sugar': 0, 'sodium': 38758},
            'pepper': {'calories': 251, 'carbs': 64, 'protein': 10, 'fat': 3, 'fiber': 25, 'sugar': 0, 'sodium': 20},
            'basil': {'calories': 22, 'carbs': 3, 'protein': 3, 'fat': 0, 'fiber': 2, 'sugar': 0, 'sodium': 4},
            'oregano': {'calories': 265, 'carbs': 69, 'protein': 9, 'fat': 4, 'fiber': 43, 'sugar': 0, 'sodium': 25},
        }
        
        # Unit conversion factors
        self.unit_conversions = {
            'g': 1.0,
            'gram': 1.0,
            'grams': 1.0,
            'kg': 1000.0,
            'kilogram': 1000.0,
            'kilograms': 1000.0,
            'ml': 1.0,  # Assuming 1ml = 1g for liquids
            'milliliter': 1.0,
            'milliliters': 1.0,
            'l': 1000.0,
            'liter': 1000.0,
            'liters': 1000.0,
            'cup': 240.0,  # 1 cup = 240g
            'cups': 240.0,
            'tbsp': 15.0,  # 1 tablespoon = 15g
            'tablespoon': 15.0,
            'tablespoons': 15.0,
            'tsp': 5.0,    # 1 teaspoon = 5g
            'teaspoon': 5.0,
            'teaspoons': 5.0,
            'piece': 100.0,  # Default piece weight
            'pieces': 100.0,
            'slice': 30.0,   # Default slice weight
            'slices': 30.0,
        }
    
    def load_database(self, csv_file: str) -> None:
        """Load nutrition database from CSV file."""
        try:
            df = pd.read_csv(csv_file)
            for _, row in df.iterrows():
                ingredient = row['ingredient'].lower().strip()
                self.nutrition_db[ingredient] = {
                    'calories': row.get('calories', 0),
                    'carbs': row.get('carbs', 0),
                    'protein': row.get('protein', 0),
                    'fat': row.get('fat', 0),
                    'fiber': row.get('fiber', 0),
                    'sugar': row.get('sugar', 0),
                    'sodium': row.get('sodium', 0)
                }
            logger.info(f"Loaded nutrition database from {csv_file}")
        except Exception as e:
            logger.error(f"Error loading nutrition database: {str(e)}")
    
    def parse_ingredient(self, ingredient_text: str) -> Tuple[str, float, str]:
        """Parse ingredient text to extract name, amount, and unit."""
        # Remove common words
        ingredient_text = ingredient_text.lower().strip()
        
        # Extract amount and unit
        amount_match = re.search(r'(\d+(?:\.\d+)?)\s*([a-zA-Z]+)?', ingredient_text)
        if amount_match:
            amount = float(amount_match.group(1))
            unit = amount_match.group(2) if amount_match.group(2) else 'piece'
        else:
            amount = 1.0
            unit = 'piece'
        
        # Extract ingredient name (remove amount and unit)
        name = re.sub(r'\d+(?:\.\d+)?\s*[a-zA-Z]*', '', ingredient_text).strip()
        name = re.sub(r'^\s*[,\s]+\s*', '', name)  # Remove leading commas/spaces
        
        return name, amount, unit
    
    def calculate_nutrition(self, meal: Meal) -> NutritionFacts:
        """Calculate nutrition facts for a meal based on ingredients."""
        total_nutrition = NutritionFacts()
        
        for ingredient_text in meal.ingredients:
            try:
                name, amount, unit = self.parse_ingredient(ingredient_text)
                
                # Convert to grams
                grams = amount * self.unit_conversions.get(unit, 100.0)
                
                # Find nutrition data for this ingredient
                nutrition_data = None
                for db_name, data in self.nutrition_db.items():
                    if db_name in name or name in db_name:
                        nutrition_data = data
                        break
                
                if nutrition_data:
                    # Calculate nutrition for this ingredient
                    factor = grams / 100.0  # Nutrition data is per 100g
                    ingredient_nutrition = NutritionFacts(
                        calories=nutrition_data['calories'] * factor,
                        carbs=nutrition_data['carbs'] * factor,
                        protein=nutrition_data['protein'] * factor,
                        fat=nutrition_data['fat'] * factor,
                        fiber=nutrition_data['fiber'] * factor,
                        sugar=nutrition_data['sugar'] * factor,
                        sodium=nutrition_data['sodium'] * factor
                    )
                    total_nutrition += ingredient_nutrition
                
            except Exception as e:
                logger.warning(f"Error calculating nutrition for ingredient '{ingredient_text}': {str(e)}")
                continue
        
        return total_nutrition 