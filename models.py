"""
Data models for the menu parser.
"""

from dataclasses import dataclass, field
from typing import List, Optional, Dict, Any
from datetime import datetime


@dataclass
class NutritionFacts:
    """Nutrition facts for a meal or day."""
    calories: float = 0.0
    carbs: float = 0.0
    protein: float = 0.0
    fat: float = 0.0
    fiber: float = 0.0
    sugar: float = 0.0
    sodium: float = 0.0
    
    def __add__(self, other: 'NutritionFacts') -> 'NutritionFacts':
        """Add nutrition facts together."""
        return NutritionFacts(
            calories=self.calories + other.calories,
            carbs=self.carbs + other.carbs,
            protein=self.protein + other.protein,
            fat=self.fat + other.fat,
            fiber=self.fiber + other.fiber,
            sugar=self.sugar + other.sugar,
            sodium=self.sodium + other.sodium
        )
    
    def to_dict(self) -> Dict[str, float]:
        """Convert to dictionary."""
        return {
            'calories': round(self.calories, 1),
            'carbs': round(self.carbs, 1),
            'protein': round(self.protein, 1),
            'fat': round(self.fat, 1),
            'fiber': round(self.fiber, 1),
            'sugar': round(self.sugar, 1),
            'sodium': round(self.sodium, 1)
        }


@dataclass
class Meal:
    """Represents a single meal."""
    name: str
    meal_type: str  # breakfast, snack, lunch, dinner
    ingredients: List[str] = field(default_factory=list)
    instructions: List[str] = field(default_factory=list)
    nutrition: Optional[NutritionFacts] = None
    
    def __post_init__(self):
        """Initialize nutrition if not provided."""
        if self.nutrition is None:
            self.nutrition = NutritionFacts()
    
    def get_total_nutrition(self) -> NutritionFacts:
        """Get total nutrition for this meal."""
        return self.nutrition or NutritionFacts()
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            'name': self.name,
            'meal_type': self.meal_type,
            'ingredients': self.ingredients,
            'instructions': self.instructions,
            'nutrition': self.nutrition.to_dict() if self.nutrition else None
        }


@dataclass
class Day:
    """Represents a single day with all meals."""
    day_number: int
    breakfast: Optional[Meal] = None
    snack: Optional[Meal] = None
    lunch: Optional[Meal] = None
    dinner: Optional[Meal] = None
    
    def get_meals(self) -> List[Meal]:
        """Get all meals for this day."""
        meals = []
        if self.breakfast:
            meals.append(self.breakfast)
        if self.snack:
            meals.append(self.snack)
        if self.lunch:
            meals.append(self.lunch)
        if self.dinner:
            meals.append(self.dinner)
        return meals
    
    def get_total_nutrition(self) -> NutritionFacts:
        """Get total nutrition for this day."""
        total = NutritionFacts()
        for meal in self.get_meals():
            if meal.nutrition:
                total += meal.nutrition
        return total
    
    def get_meal_by_type(self, meal_type: str) -> Optional[Meal]:
        """Get meal by type."""
        meal_map = {
            'breakfast': self.breakfast,
            'snack': self.snack,
            'lunch': self.lunch,
            'dinner': self.dinner
        }
        return meal_map.get(meal_type)
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            'day_number': self.day_number,
            'breakfast': self.breakfast.to_dict() if self.breakfast else None,
            'snack': self.snack.to_dict() if self.snack else None,
            'lunch': self.lunch.to_dict() if self.lunch else None,
            'dinner': self.dinner.to_dict() if self.dinner else None,
            'total_nutrition': self.get_total_nutrition().to_dict()
        }


@dataclass
class Week:
    """Represents a week with multiple days."""
    week_number: int
    days: List[Day] = field(default_factory=list)
    
    def get_total_nutrition(self) -> NutritionFacts:
        """Get total nutrition for this week."""
        total = NutritionFacts()
        for day in self.days:
            total += day.get_total_nutrition()
        return total
    
    def get_average_daily_nutrition(self) -> NutritionFacts:
        """Get average daily nutrition for this week."""
        if not self.days:
            return NutritionFacts()
        
        total = self.get_total_nutrition()
        num_days = len(self.days)
        
        return NutritionFacts(
            calories=total.calories / num_days,
            carbs=total.carbs / num_days,
            protein=total.protein / num_days,
            fat=total.fat / num_days,
            fiber=total.fiber / num_days,
            sugar=total.sugar / num_days,
            sodium=total.sodium / num_days
        )
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            'week_number': self.week_number,
            'days': [day.to_dict() for day in self.days],
            'total_nutrition': self.get_total_nutrition().to_dict(),
            'average_daily_nutrition': self.get_average_daily_nutrition().to_dict()
        }


@dataclass
class MenuPlan:
    """Complete menu plan with multiple weeks."""
    title: str
    weeks: List[Week] = field(default_factory=list)
    metadata: Dict[str, Any] = field(default_factory=dict)
    
    def get_total_days(self) -> int:
        """Get total number of days."""
        return sum(len(week.days) for week in self.weeks)
    
    def get_total_nutrition(self) -> NutritionFacts:
        """Get total nutrition for the entire plan."""
        total = NutritionFacts()
        for week in self.weeks:
            total += week.get_total_nutrition()
        return total
    
    def get_average_daily_nutrition(self) -> NutritionFacts:
        """Get average daily nutrition for the entire plan."""
        total_days = self.get_total_days()
        if total_days == 0:
            return NutritionFacts()
        
        total = self.get_total_nutrition()
        return NutritionFacts(
            calories=total.calories / total_days,
            carbs=total.carbs / total_days,
            protein=total.protein / total_days,
            fat=total.fat / total_days,
            fiber=total.fiber / total_days,
            sugar=total.sugar / total_days,
            sodium=total.sodium / total_days
        )
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            'title': self.title,
            'weeks': [week.to_dict() for week in self.weeks],
            'metadata': self.metadata,
            'total_days': self.get_total_days(),
            'total_nutrition': self.get_total_nutrition().to_dict(),
            'average_daily_nutrition': self.get_average_daily_nutrition().to_dict()
        } 