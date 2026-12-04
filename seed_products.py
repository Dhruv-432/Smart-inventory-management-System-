import sqlite3
from itertools import product

DB = "inventory.db"

# ============================================================
# 2000+ GROCERY PRODUCTS
# ============================================================

catalog = {
    "Rice & Grains": [
        "Rice", "Basmati Rice", "Sona Masoori Rice", "Kolam Rice",
        "Brown Rice", "Indrayani Rice", "Steam Rice", "Raw Rice",
        "Jeera Rice", "Sella Rice", "Wheat", "Wheat Flour",
        "Multigrain Flour", "Maida", "Sooji", "Dalia", "Poha",
        "Quinoa", "Barley", "Ragi", "Jowar", "Bajra", "Millet",
        "Rajgira", "Corn Flour", "Rice Flour", "Besan"
    ],

    "Dal & Pulses": [
        "Toor Dal", "Moong Dal", "Moong Dal Split", "Masoor Dal",
        "Masoor Dal Split", "Urad Dal", "Urad Dal Split",
        "Chana Dal", "Rajma", "Kabuli Chana", "Kala Chana",
        "Lobia", "Moth Dal", "Green Moong", "Black Urad",
        "Soybean", "Green Peas", "White Peas", "Horse Gram",
        "Kulith Dal", "Mixed Dal", "Dal Panchratna"
    ],

    "Cooking Oil & Ghee": [
        "Sunflower Oil", "Soybean Oil", "Groundnut Oil",
        "Mustard Oil", "Rice Bran Oil", "Olive Oil",
        "Coconut Oil", "Sesame Oil", "Palm Oil",
        "Corn Oil", "Safflower Oil", "Ghee", "Cow Ghee",
        "Buffalo Ghee", "Vanaspati", "Margarine"
    ],

    "Spices & Masala": [
        "Turmeric Powder", "Red Chilli Powder", "Coriander Powder",
        "Cumin Powder", "Garam Masala", "Kitchen King Masala",
        "Chaat Masala", "Pav Bhaji Masala", "Biryani Masala",
        "Sambar Masala", "Rasam Powder", "Pani Puri Masala",
        "Chicken Masala", "Mutton Masala", "Fish Masala",
        "Black Pepper", "Cumin Seeds", "Mustard Seeds",
        "Cardamom", "Cloves", "Cinnamon", "Bay Leaf",
        "Star Anise", "Fennel Seeds", "Fenugreek Seeds",
        "Ajwain", "Hing", "Dry Ginger Powder"
    ],

    "Tea Coffee & Beverages": [
        "Tea", "Green Tea", "Masala Tea", "Black Tea",
        "Ginger Tea", "Lemon Tea", "Herbal Tea", "Cardamom Tea",
        "Coffee", "Instant Coffee", "Filter Coffee",
        "Cold Coffee", "Mango Drink", "Orange Drink",
        "Apple Juice", "Mango Juice", "Orange Juice",
        "Mixed Fruit Juice", "Pineapple Juice", "Litchi Juice",
        "Lemon Drink", "Energy Drink", "Sports Drink",
        "Coconut Water", "Mineral Water", "Soda"
    ],

    "Biscuits & Snacks": [
        "Marie Biscuit", "Glucose Biscuit", "Cream Biscuit",
        "Salted Biscuit", "Butter Biscuit", "Coconut Biscuit",
        "Jeera Biscuit", "Chocolate Biscuit", "Bourbon Biscuit",
        "Digestive Biscuit", "Cookies", "Namkeen", "Bhujia",
        "Aloo Bhujia", "Sev", "Chivda", "Mixture",
        "Chips", "Potato Chips", "Banana Chips", "Popcorn",
        "Nachos", "Peanuts", "Roasted Peanuts", "Khakhra",
        "Mathri", "Murukku", "Farsan"
    ],

    "Breakfast & Cereals": [
        "Corn Flakes", "Choco Flakes", "Muesli", "Granola",
        "Oats", "Wheat Flakes", "Rice Flakes", "Instant Poha",
        "Instant Upma", "Porridge", "Pancake Mix", "Waffle Mix",
        "Honey", "Jam", "Mixed Fruit Jam", "Strawberry Jam",
        "Mango Jam", "Peanut Butter", "Almond Butter",
        "Chocolate Spread", "Breakfast Cereal"
    ],

    "Dairy & Chilled": [
        "Milk", "Toned Milk", "Full Cream Milk", "Double Toned Milk",
        "Curd", "Buttermilk", "Paneer", "Cheese",
        "Cheese Slices", "Cheese Cubes", "Butter", "Cream",
        "Flavoured Milk", "Lassi", "Mango Lassi", "Shrikhand",
        "Yogurt", "Greek Yogurt", "Milkshake", "Condensed Milk"
    ],

    "Bakery": [
        "White Bread", "Brown Bread", "Multigrain Bread",
        "Sandwich Bread", "Burger Buns", "Pav", "Pizza Base",
        "Rusk", "Toast", "Fruit Cake", "Chocolate Cake",
        "Cup Cake", "Muffin", "Croissant", "Donut",
        "Garlic Bread", "Cream Roll", "Khari Biscuit",
        "Breadsticks"
    ],

    "Sauces & Condiments": [
        "Tomato Ketchup", "Red Chilli Sauce", "Green Chilli Sauce",
        "Soy Sauce", "Vinegar", "Mayonnaise", "Mustard Sauce",
        "Pizza Sauce", "Pasta Sauce", "Schezwan Sauce",
        "Chilli Garlic Sauce", "Mint Chutney", "Coconut Chutney",
        "Tamarind Chutney", "Peanut Chutney", "Imli Sauce",
        "Sweet Chilli Sauce", "Barbecue Sauce", "Hot Sauce"
    ],

    "Dry Fruits & Nuts": [
        "Almonds", "Cashews", "Pistachios", "Walnuts", "Raisins",
        "Dates", "Figs", "Apricots", "Prunes", "Peanuts",
        "Roasted Almonds", "Roasted Cashews", "Mixed Nuts",
        "Makhana", "Anjeer", "Pine Nuts", "Hazelnuts",
        "Brazil Nuts", "Dried Cranberries", "Dried Blueberries"
    ],

    "Chocolates & Confectionery": [
        "Milk Chocolate", "Dark Chocolate", "White Chocolate",
        "Chocolate Bar", "Chocolate Wafer", "Chocolate Coins",
        "Toffee", "Candy", "Lollipop", "Gum", "Jelly", "Mint",
        "Eclairs", "Caramel Candy", "Fruit Candy", "Gummy Candy",
        "Peanut Candy", "Chocolate Truffle", "Wafer Stick"
    ],

    "Personal Care": [
        "Bath Soap", "Handwash", "Shampoo", "Conditioner",
        "Hair Oil", "Face Wash", "Face Cream", "Body Lotion",
        "Toothpaste", "Toothbrush", "Mouthwash", "Deodorant",
        "Talcum Powder", "Shaving Cream", "Razor",
        "Face Scrub", "Sunscreen", "Lip Balm", "Hand Cream",
        "Body Wash", "Hair Gel", "Hair Serum"
    ],

    "Household Cleaning": [
        "Detergent Powder", "Detergent Liquid", "Dishwash Liquid",
        "Dishwash Bar", "Floor Cleaner", "Toilet Cleaner",
        "Glass Cleaner", "Bathroom Cleaner", "Bleach", "Phenyl",
        "Fabric Softener", "Stain Remover", "Scrub Pad",
        "Cleaning Brush", "Garbage Bags", "Disinfectant",
        "Kitchen Cleaner", "Drain Cleaner", "Washing Bar"
    ],

    "Home & Kitchen": [
        "Aluminium Foil", "Cling Film", "Paper Towels",
        "Tissue Paper", "Napkins", "Matchbox", "Candles",
        "Storage Container", "Water Bottle", "Lunch Box",
        "Plastic Cups", "Paper Plates", "Disposable Spoons",
        "Kitchen Sponge", "Broom", "Mop", "Dustpan",
        "Garbage Bin", "Food Container", "Kitchen Gloves"
    ],

    "Baby Care": [
        "Baby Diapers", "Baby Wipes", "Baby Soap", "Baby Shampoo",
        "Baby Lotion", "Baby Powder", "Baby Oil", "Baby Cream",
        "Baby Rash Cream", "Baby Food", "Baby Cereal",
        "Feeding Bottle", "Baby Towel", "Baby Tissues",
        "Baby Bib", "Baby Toothbrush", "Baby Wash",
        "Baby Hair Oil", "Baby Laundry Detergent"
    ],

    "Frozen & Ready Food": [
        "Frozen Peas", "Frozen Corn", "Frozen Mixed Vegetables",
        "French Fries", "Frozen Samosa", "Frozen Paratha",
        "Frozen Roti", "Frozen Nuggets", "Frozen Spring Roll",
        "Frozen Momos", "Ready Poha", "Ready Upma",
        "Instant Noodles", "Instant Pasta", "Ready Soup",
        "Frozen Pizza", "Frozen Burger Patty", "Frozen Sweet Corn"
    ],

    "Pet Care": [
        "Dog Food", "Cat Food", "Puppy Food", "Kitten Food",
        "Dog Biscuits", "Cat Treats", "Pet Shampoo", "Pet Soap",
        "Pet Powder", "Pet Conditioner", "Pet Wipes", "Dog Chew",
        "Cat Litter", "Bird Food", "Fish Food", "Dog Treats",
        "Pet Toothpaste", "Pet Brush", "Pet Bowl"
    ],

    "Health & Wellness": [
        "Glucose Powder", "Electrolyte Drink", "Protein Drink",
        "Health Drink", "Vitamin Drink", "Herbal Drink",
        "Digestive Candy", "Energy Bar", "Protein Bar",
        "Fiber Drink", "Isotonic Drink", "Herbal Tea Bags",
        "Honey Wellness", "Moringa Powder", "Chia Seeds",
        "Flax Seeds", "Green Tea Wellness", "Dry Fruit Mix"
    ],

    "Instant Food & Noodles": [
        "Instant Noodles", "Masala Noodles", "Cup Noodles",
        "Instant Pasta", "Macaroni", "Vermicelli",
        "Instant Soup", "Instant Dosa Mix", "Instant Idli Mix",
        "Instant Vada Mix", "Instant Pizza Mix", "Instant Sandwich Mix",
        "Ready Curry", "Ready Dal", "Ready Rice"
    ],

    "Pickles & Preserves": [
        "Mango Pickle", "Lime Pickle", "Mixed Pickle",
        "Chilli Pickle", "Garlic Pickle", "Ginger Pickle",
        "Amla Pickle", "Sweet Mango Pickle", "Mixed Vegetable Pickle",
        "Green Chilli Pickle", "Olive Pickle", "Ginger Garlic Pickle"
    ],

    "Sugar & Sweeteners": [
        "Sugar", "Brown Sugar", "Powdered Sugar", "Jaggery",
        "Jaggery Powder", "Rock Sugar", "Honey", "Stevia",
        "Sugar Cubes", "Coconut Sugar", "Date Sugar"
    ]
}

brands = [
    "DailyFresh",
    "SmartChoice",
    "FreshMart",
    "GoldenBasket",
    "HomeNeeds",
    "NatureBest",
    "SuperValue",
    "FamilyChoice",
    "FreshChoice",
    "GoodLife"
]

sizes = [
    "50g",
    "100g",
    "200g",
    "250g",
    "500g",
    "1kg",
    "2kg",
    "5kg",
    "100ml",
    "200ml",
    "500ml",
    "1L",
    "2L"
]

# ============================================================
# CREATE 2000+ UNIQUE PRODUCTS
# ============================================================

products = []
code_no = 1001

for category, names in catalog.items():

    for name, brand, size in product(names, brands, sizes):

        products.append({
            "product_code": f"GRC{code_no}",
            "product_name": f"{name} {size} - {brand}",
            "category": category,
            "brand": brand,
            "quantity": 50,
            "min_stock": 10,
            "purchase_price": 20.00,
            "selling_price": 25.00,
            "supplier": "Local Grocery Supplier",
            "expiry_date": ""
        })

        code_no += 1

        if len(products) >= 2500:
            break

    if len(products) >= 2500:
        break


# ============================================================
# CONNECT DATABASE
# ============================================================

conn = sqlite3.connect(DB)
conn.row_factory = sqlite3.Row

# Check existing columns
columns = {
    row["name"]
    for row in conn.execute("PRAGMA table_info(products)").fetchall()
}

required_columns = {
    "product_code": "TEXT",
    "category": "TEXT",
    "brand": "TEXT",
    "quantity": "INTEGER DEFAULT 0",
    "min_stock": "INTEGER DEFAULT 10",
    "purchase_price": "REAL DEFAULT 0",
    "selling_price": "REAL DEFAULT 0",
    "supplier": "TEXT",
    "expiry_date": "TEXT"
}

for column, datatype in required_columns.items():

    if column not in columns:

        conn.execute(
            f"ALTER TABLE products ADD COLUMN {column} {datatype}"
        )


# ============================================================
# GET EXISTING PRODUCTS
# ============================================================

existing_codes = {
    row[0]
    for row in conn.execute(
        "SELECT product_code FROM products WHERE product_code IS NOT NULL"
    ).fetchall()
}


# ============================================================
# INSERT PRODUCTS
# ============================================================

added = 0

for p in products:

    if p["product_code"] in existing_codes:
        continue

    conn.execute(
        """
        INSERT INTO products
        (
            product_code,
            product_name,
            category,
            brand,
            quantity,
            min_stock,
            purchase_price,
            selling_price,
            supplier,
            expiry_date
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            p["product_code"],
            p["product_name"],
            p["category"],
            p["brand"],
            p["quantity"],
            p["min_stock"],
            p["purchase_price"],
            p["selling_price"],
            p["supplier"],
            p["expiry_date"]
        )
    )

    added += 1


# ============================================================
# SAVE
# ============================================================

conn.commit()

total = conn.execute(
    "SELECT COUNT(*) FROM products"
).fetchone()[0]

conn.close()


# ============================================================
# RESULT
# ============================================================

print()
print("=" * 60)
print("       SMART INVENTORY PRODUCT GENERATOR")
print("=" * 60)
print()
print(f"New products added : {added}")
print(f"Total products     : {total}")
print()
print("Target             : 2000+ Grocery Products")
print()
print("Categories included:")
for category in catalog:
    print(" -", category)

print()
print("=" * 60)
print("DONE! Products successfully added to inventory.db")
print("=" * 60)