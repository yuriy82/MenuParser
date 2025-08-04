#!/usr/bin/env python3
"""
Demo script for Menu Parser tool.
This script demonstrates the basic functionality of the menu parser.
"""

import os
import sys
import tempfile
import shutil
from pathlib import Path

# Add current directory to path for imports
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from menu_parser import MenuParser, MenuParserConfig

def create_demo_menu():
    """Create a simple demo menu file."""
    demo_content = """Day 1
Breakfast: Healthy Oatmeal Bowl
Ingredients: 1 cup oats, 1/2 cup mixed berries, 1 tbsp honey, 1 cup milk
Instructions: Cook oats with milk until creamy, add berries and drizzle with honey

Snack: Apple and Almonds
Ingredients: 1 apple, 1/4 cup almonds
Instructions: Wash and slice apple, serve with almonds

Lunch: Grilled Chicken Salad
Ingredients: 200g chicken breast, mixed greens, 1 tomato, 1/4 cup olive oil, salt and pepper
Instructions: Grill chicken until cooked through, chop vegetables, assemble salad with olive oil dressing

Dinner: Baked Salmon with Vegetables
Ingredients: 150g salmon fillet, 1 cup broccoli, 1/2 cup carrots, 2 tbsp olive oil, lemon juice
Instructions: Bake salmon at 400°F for 15 minutes, steam vegetables, drizzle with olive oil and lemon

Day 2
Breakfast: Greek Yogurt Parfait
Ingredients: 1 cup Greek yogurt, 1/2 cup granola, 1 tbsp honey, fresh berries
Instructions: Layer yogurt and granola in a glass, drizzle with honey and top with berries

Snack: Orange and Cheese
Ingredients: 1 orange, 30g cheddar cheese
Instructions: Peel and segment orange, slice cheese

Lunch: Turkey and Avocado Sandwich
Ingredients: 2 slices whole grain bread, 100g turkey, 1/4 avocado, lettuce, tomato
Instructions: Toast bread, layer turkey, avocado, lettuce, and tomato

Dinner: Pasta Primavera
Ingredients: 200g whole wheat pasta, 1 cup mixed vegetables, 2 tbsp olive oil, 50g parmesan cheese
Instructions: Cook pasta al dente, sauté vegetables, combine and top with parmesan"""
    
    with open("demo_menu.txt", "w", encoding="utf-8") as f:
        f.write(demo_content)
    
    print("✓ Created demo menu file: demo_menu.txt")

def run_demo():
    """Run the demo with the created menu."""
    print("\n🚀 Menu Parser Demo")
    print("=" * 40)
    
    # Create demo menu
    create_demo_menu()
    
    # Configure parser
    config = MenuParserConfig(
        input_file="demo_menu.txt",
        output_file="demo_output.docx",
        days=2,
        nutrition_db="sample_nutrition.csv",
        export_json="demo_output.json",
        export_csv="demo_output.csv",
        verbose=True
    )
    
    # Run parser
    print("\n📊 Parsing menu and calculating nutrition...")
    parser = MenuParser(config)
    parser.run()
    
    # Show results
    print("\n✅ Demo completed successfully!")
    print("\nGenerated files:")
    print("  📄 demo_output.docx - Word document with formatted meal plan")
    print("  📊 demo_output.json - JSON data export")
    print("  📋 demo_output.csv - CSV data export")
    
    # Show file sizes
    for file in ["demo_output.docx", "demo_output.json", "demo_output.csv"]:
        if os.path.exists(file):
            size = os.path.getsize(file)
            print(f"  📏 {file}: {size:,} bytes")
    
    print("\n🎯 Next steps:")
    print("  1. Open demo_output.docx to see the formatted meal plan")
    print("  2. Check demo_output.json for structured data")
    print("  3. Open demo_output.csv in Excel for analysis")
    print("  4. Try with your own menu files!")

def cleanup():
    """Clean up demo files."""
    demo_files = [
        "demo_menu.txt",
        "demo_output.docx",
        "demo_output.json",
        "demo_output.csv"
    ]
    
    for file in demo_files:
        if os.path.exists(file):
            os.remove(file)
            print(f"🗑️  Removed {file}")

if __name__ == "__main__":
    try:
        run_demo()
        
        # Ask if user wants to clean up
        print("\n" + "=" * 40)
        response = input("Clean up demo files? (y/n): ").lower().strip()
        if response in ['y', 'yes']:
            cleanup()
            print("✓ Demo files cleaned up")
        else:
            print("ℹ️  Demo files preserved for inspection")
            
    except Exception as e:
        print(f"❌ Demo failed: {str(e)}")
        sys.exit(1) 