"""
Generates FICTITIOUS customer service case data (requests, complaints, claims and suggestions) with the same
column structure a case management system exports, to test the dashboard.

No name, product, customer or contact detail corresponds to real people or companies.

Usage:  python data/generar_datos_demo.py            (creates data/pqrs_demo.xlsx)
        python data/generar_datos_demo.py --casos 5000 --semilla 7
"""
import argparse
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

COLUMNS = [
    "ID", "Code", "Status", "Created date", "Request type", "Requester type", "Closed date",
    "Channel", "User", "ID type", "ID number", "Preferred contact method",
    "Address", "Email", "Phone", "Mobile", "Country", "City", "Product/Service", "Failed standard",
    "Effect detail", "Subject", "Description", "Data processing consent", "Responsible process",
    "Process owner", "Case handler", "Action", "Action owner(s)", "Action cost",
    "Follow-up", "Action date", "Response", "Handling deadline", "Responded by", "Created by", "Survey",
    "Classification days", "Handling days", "Days overdue", "Expiration date", "Lot",
    "Expiration date.1", "Units", "Site",
    "How do you rate the follow-up on your complaints and claims?", "Was your complaint or claim resolved?",
    'If you answered "YES", was it resolved in an appropriate time?', "Why?",
]

# (value, weight)
STATUSES = [("01-Created", 10), ("02-Assigned", 45), ("03-In progress", 6), ("04-Closed", 35), ("06-Rejected", 3), ("07-Not applicable", 1)]
REQUEST_TYPES = [("Complaint", 46), ("Claim", 38), ("Service claim", 15), ("Request", 1)]
REQUESTERS = [("Sales promoter", 50), ("Institutional customer", 20), ("Supermarket customer", 16),
              ("End consumer", 8), ("Distributor", 4), ("Sales executive", 2)]
CHANNELS = [("Internal", 66), ("Phone", 28), ("Social media", 3), ("Email", 2), ("In person", 1)]
COUNTRIES = {"Costa Rica": ["San José", "Alajuela", "Cartago", "Heredia", "Liberia", "Puntarenas", "Limón", "Pérez Zeledón"],
             "Panama": ["Panama City", "Colón", "David", "Santiago"],
             "Nicaragua": ["Managua", "León", "Granada", "Masaya"],
             "Guatemala": ["Guatemala City", "Quetzaltenango", "Escuintla"]}
COUNTRY_WEIGHT = {"Costa Rica": 70, "Panama": 15, "Nicaragua": 10, "Guatemala": 5}
SITES = [("Main site", 75), ("North site", 25)]
PRODUCTS = ["Fresh cheese 500 g", "Fresh cheese 1 kg", "Semi-hard cheese 400 g", "Shredded mozzarella 200 g",
            "Cream cheese 250 g", "Sour cream 500 g", "Plain yogurt 1 L", "Strawberry yogurt 1 L", "Whole milk 1 L",
            "Skim milk 1 L", "Butter 250 g", "Dulce de leche 400 g", "Smoked cheese 300 g",
            "Chocolate milk drink 250 ml", "Sliced American cheese 12 ct", "Delivery service"]
# Product defects (they match the ones the dashboard groups as "product defects")
PRODUCT_DEFECTS = [("Vacuum loss", 12), ("Swelling", 8), ("Mold", 6), ("Texture", 7), ("Whey separation", 3),
                   ("Air bubbles", 3), ("Color", 2), ("Flavor", 3), ("Lumps", 2), ("Foreign object", 1),
                   ("High temperature", 2), ("Nitrogen loss", 1), ("Dirty product", 1), ("Odor", 2)]
OTHER_FAILURES = [("Packaging", 10), ("Blurred date", 9), ("Incomplete order", 8), ("Short shelf life", 6),
                  ("Late delivery", 4), ("Wrong price", 2)]
PROCESSES = {"Quality": ["Laura Méndez", "Andrés Solís"], "Production": ["Carlos Rojas", "Patricia Vega"],
             "Logistics": ["Diego Mora", "Sofía Castro"], "Sales": ["Marco Jiménez", "Elena Vargas"],
             "Warehouse": ["Javier Núñez"], "Customer Service": ["Gabriela Herrera", "Ricardo Chaves"]}
PROCESS_FOR = {"Packaging": "Production", "Blurred date": "Production", "Incomplete order": "Logistics",
               "Short shelf life": "Warehouse", "Late delivery": "Logistics", "Wrong price": "Sales"}
ACTIONS = ["Product replacement", "Credit note", "Staff training", "Packaging line adjustment",
           "Lab review of the lot", "Customer follow-up"]


def pick(rnd, pairs):
    values, weights = zip(*pairs)
    return rnd.choices(values, weights=weights, k=1)[0]


def generar(casos: int, semilla: int) -> pd.DataFrame:
    rnd = random.Random(semilla)
    today = datetime.now().replace(microsecond=0)
    start = today - timedelta(days=600)
    rows = []
    for i in range(1, casos + 1):
        created = start + timedelta(seconds=rnd.randint(0, int((today - start).total_seconds())))
        created = created.replace(hour=rnd.randint(7, 17))
        status = pick(rnd, STATUSES)
        if rnd.random() < 0.6:
            failure = pick(rnd, PRODUCT_DEFECTS)
            process = "Quality" if rnd.random() < 0.7 else "Production"
        else:
            failure = pick(rnd, OTHER_FAILURES)
            process = PROCESS_FOR[failure]
        product = "Delivery service" if failure in ("Late delivery", "Incomplete order") and rnd.random() < 0.5 \
            else rnd.choice(PRODUCTS[:-1])
        country = rnd.choices(list(COUNTRY_WEIGHT), weights=COUNTRY_WEIGHT.values())[0]
        handler = rnd.choice(PROCESSES[process])
        customer = f"Customer {i:05d}"
        classif_days = 0 if rnd.random() < 0.6 else rnd.randint(1, 12)
        deadline = created + timedelta(days=15)
        closed = status in ("04-Closed", "06-Rejected", "07-Not applicable")
        closed_on = min(created + timedelta(days=rnd.choice([0, 1, 2, 3, 5, 8, 12, 20, 35, 60])), today) if closed else None
        end = closed_on or today
        handling_days = (end - created).days
        overdue_days = (end - deadline).days if end > deadline else None
        action = rnd.choice(ACTIONS) if status in ("03-In progress", "04-Closed") else None
        made = created - timedelta(days=rnd.randint(5, 60))
        units = rnd.choice([1, 1, 2, 3, 5, 6, 10, 12, 24, 48]) if product != "Delivery service" else 0
        rows.append({
            "ID": i, "Code": f"PQRS-{created:%y}-{i:05d}", "Status": status, "Created date": created,
            "Request type": pick(rnd, REQUEST_TYPES), "Requester type": pick(rnd, REQUESTERS),
            "Closed date": closed_on, "Channel": pick(rnd, CHANNELS), "User": customer,
            "ID type": "Customer code", "ID number": f"C-{i:05d}",
            "Preferred contact method": rnd.choice(["Phone", "Email"]),
            "Address": "Sample address", "Email": f"customer{i:05d}@example.com",
            "Phone": "0000-0000", "Mobile": "0000-0000", "Country": country, "City": rnd.choice(COUNTRIES[country]),
            "Product/Service": product, "Failed standard": failure, "Effect detail": failure,
            "Subject": f"{failure} in {product.lower()}",
            "Description": f"The customer reports {failure.lower()} in {units or 'the'} {'units' if units else 'service'}.",
            "Data processing consent": "YES", "Responsible process": process,
            "Process owner": PROCESSES[process][0], "Case handler": handler,
            "Action": action, "Action owner(s)": handler if action else None,
            "Action cost": round(units * rnd.uniform(0.8, 4.5), 2) if action else None,
            "Follow-up": "Customer contacted" if action else None,
            "Action date": (created + timedelta(days=rnd.randint(0, max(handling_days, 0)))) if action else None,
            "Response": "The case was handled and the customer was informed." if closed else None,
            "Handling deadline": deadline, "Responded by": handler if closed else None,
            "Created by": rnd.choice(["Service desk 1", "Service desk 2", "Web portal", "Promoter"]),
            "Survey": None, "Classification days": classif_days, "Handling days": handling_days,
            "Days overdue": overdue_days, "Expiration date": made + timedelta(days=45),
            "Lot": f"L{made:%y%j}{rnd.randint(1, 5)}", "Expiration date.1": made + timedelta(days=45),
            "Units": units, "Site": pick(rnd, SITES),
            "How do you rate the follow-up on your complaints and claims?": rnd.choice(["Good", "Excellent", "Fair", None]) if closed else None,
            "Was your complaint or claim resolved?": rnd.choice(["YES", "YES", "NO"]) if closed else None,
            'If you answered "YES", was it resolved in an appropriate time?': rnd.choice(["YES", "NO"]) if closed else None,
            "Why?": None,
        })
    df = pd.DataFrame(rows)
    return df[COLUMNS]


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--casos", type=int, default=2400, help="number of cases")
    ap.add_argument("--semilla", type=int, default=2026, help="random seed")
    a = ap.parse_args()
    destino = Path(__file__).parent / "pqrs_demo.xlsx"
    generar(a.casos, a.semilla).to_excel(destino, index=False)
    print(f"{a.casos} fictitious cases saved to {destino}")
