import argparse
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo


FULL_OUTPUT = Path("output/GIU_Thesis_Topics.xlsx")
ILLEGAL_EXCEL_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
FOREST = "214E45"
CORAL = "E07A5F"
MINT = "E8F1ED"
GOLD = "F2CC8F"
CO_SUPERVISOR = re.compile(
    r"\(([^()]*(?:co-supervised|collaboration)[^()]*)\)",
    re.IGNORECASE,
)


def parse_topic_text(value):
    text = str(value).replace("\nDescription", "").strip()
    text = re.sub(r"^\s*\d+\s+", "", text)
    co_supervisor = "; ".join(CO_SUPERVISOR.findall(text))
    text = CO_SUPERVISOR.sub("", text).strip()
    supervisor, separator, topic = text.partition(" - ")
    if not separator:
        return "", text, co_supervisor
    return supervisor.strip(), topic.strip(), co_supervisor


CLASSIFIER_RULES = {
    "Machine Learning": {
        "machine learning": 5, "deep learning": 5, "neural network": 5,
        "reinforcement learning": 5, "supervised learning": 4,
        "unsupervised learning": 4, "classification model": 3,
        "regression model": 3, "artificial intelligence": 2,
        "ai-based": 2, "ai assistant": 3, "ai coach": 3, "generative ai": 3,
        "llm": 4, "transformer model": 4, "computer model": 1,
    },
    "Security": {
        "cybersecurity": 5, "cyber security": 5, "security": 3,
        "privacy": 3, "secure system": 3, "threat detection": 4,
        "intrusion": 4, "malware": 4, "adversarial attack": 4,
        "spoofing": 4, "vulnerability": 4,
    },
    "Computer Vision": {
        "computer vision": 5, "image analysis": 4, "image processing": 4,
        "object detection": 5, "facial recognition": 5, "video analysis": 4,
        "virtual reality": 4, "augmented reality": 4, "mixed reality": 4,
        "ar experience": 4, "social vr": 4, "desktop-vr": 4, " vr": 4,
        "vr ": 4, "visual": 1, "camera": 2, "x-ray": 3,
    },
    "Robotics": {
        "robot": 5, "robotic": 5, "autonomous robot": 5, "robot navigation": 5,
        "drone": 5, "manipulator": 4, "physical robot": 5,
    },
    "Data Science": {
        "data science": 5, "data analytics": 4, "statistical analysis": 4,
        "forecasting": 4, "time-series": 4, "data visualization": 3,
        "exploratory data analysis": 4, "feature engineering": 4,
    },
    "IoT": {
        "internet of things": 6, "iot": 6, "connected device": 5,
        "wearable": 5, "tinyml": 5, "mqtt": 5, "microcontroller": 5,
        "smart home": 5, "embedded device": 5, "sensor network": 5,
    },
}
CLASSIFIER_THRESHOLDS = {category: 3 for category in CLASSIFIER_RULES}


def classify_topics(dataframe):
    result = pd.DataFrame("No", index=dataframe.index, columns=CLASSIFIER_RULES)
    for index, row in dataframe.iterrows():
        text = " ".join(str(row.get(column, "")) for column in ["Topic", "Description"]).lower()
        for category, rules in CLASSIFIER_RULES.items():
            score = sum(weight for phrase, weight in rules.items() if phrase in text)
            result.loc[index, category] = (
                "Yes" if score >= CLASSIFIER_THRESHOLDS[category] else "No"
            )
    result["No Category"] = result.eq("No").all(axis=1).map({True: "Yes", False: "No"})
    return result


def prepare_dataframe(dataframe):
    result = dataframe.copy()
    source_topic = "raw_topic" if "raw_topic" in result.columns else None
    if source_topic is None and "Topic" in result.columns:
        has_supervisor = "Supervisor" in result.columns and result["Supervisor"].notna().any()
        source_topic = "Topic" if not has_supervisor else None
    if source_topic:
        parsed = result[source_topic].map(parse_topic_text)
        result["Supervisor"] = parsed.map(lambda item: item[0])
        result["Topic"] = parsed.map(lambda item: item[1])
        result["Co-supervisor"] = parsed.map(lambda item: item[2])
    result = result.rename(columns={"number": "#"})

    for column in ["#", "Supervisor", "Topic", "Co-supervisor", "Description"]:
        if column not in result.columns:
            result[column] = ""

    for column in [
        "Area", "Keywords", "My Interest", "Difficulty",
        "Industry Relevance", "Difficulty", "Considered", "Notes",
        *CLASSIFIER_RULES, "No Category",
    ]:
        if column not in result.columns:
            result[column] = ""

    column_order = [
        "#", "Supervisor", "Topic", "Co-supervisor", "Description",
        *CLASSIFIER_RULES, "No Category", "My Interest", "Difficulty", "Industry Relevance",
        "Considered", "Notes",
    ]
    result = result[column_order].sort_values("#").reset_index(drop=True)
    classified = classify_topics(result)
    for category in [*CLASSIFIER_RULES, "No Category"]:
        result[category] = classified[category]
    for column in result.columns:
        result[column] = result[column].map(
            lambda value: ILLEGAL_EXCEL_CHARS.sub("", value)
            if isinstance(value, str) else value
        )
    return result


def save_to_excel(dataframe, output_file=FULL_OUTPUT, page=None, page_size=25,
                  topic_numbers=None):
    excel_df = prepare_dataframe(dataframe)

    if topic_numbers:
        excel_df = excel_df[excel_df["#"].isin(topic_numbers)]
    if page is not None:
        if page < 1:
            raise ValueError("Page must be 1 or greater")
        start = (page - 1) * page_size
        excel_df = excel_df.iloc[start:start + page_size]

    output_file = Path(output_file)
    output_file.parent.mkdir(exist_ok=True)
    excel_df.to_excel(output_file, sheet_name="Thesis Topics", index=False)

    workbook = load_workbook(output_file)
    sheet = workbook["Thesis Topics"]
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = FOREST

    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor=FOREST)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if sheet.max_row > 1:
        table = Table(displayName="ThesisTopics", ref=sheet.dimensions)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium4", showRowStripes=True
        )
        sheet.add_table(table)

    widths = {
        "A": 7, "B": 30, "C": 55, "D": 30, "E": 90,
        "F": 18, "G": 12, "H": 18, "I": 12, "J": 15,
        "K": 12, "L": 14, "M": 15, "N": 15, "O": 20,
        "P": 14, "Q": 40,
    }
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    dropdowns = {
        "M": '"Low,Medium,High"',
        "N": '"Easy,Medium,Hard"',
        "O": '"Low,Medium,High"',
        "P": '"No,Yes"',
    }
    for column, values in dropdowns.items():
        validation = DataValidation(type="list", formula1=values, allow_blank=True)
        sheet.add_data_validation(validation)
        validation.add(f"{column}2:{column}{sheet.max_row}")

    workbook.save(output_file)
    print(f"Saved {len(excel_df)} topics to {output_file}")
    return output_file


def load_scraped_file(input_file):
    input_file = Path(input_file)
    if input_file.suffix.lower() == ".csv":
        return pd.read_csv(input_file)
    if input_file.suffix.lower() in [".xlsx", ".xls"]:
        return pd.read_excel(input_file, sheet_name="Thesis Topics")
    raise ValueError("Input must be a .csv or .xlsx file")


def parse_topic_numbers(value):
    return {int(item.strip()) for item in value.split(",") if item.strip()}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Select GIU topics and save them to Excel")
    parser.add_argument("--input", required=True, help="Scraped .csv or .xlsx file")
    parser.add_argument("--output", default="output/GIU_Thesis_Selected.xlsx")
    parser.add_argument("--page", type=int, help="Page to export")
    parser.add_argument("--page-size", type=int, default=25)
    parser.add_argument("--topics", help="Topic numbers, for example: 2,17,31")
    args = parser.parse_args()

    selected = parse_topic_numbers(args.topics) if args.topics else None
    save_to_excel(
        load_scraped_file(args.input),
        args.output,
        page=args.page,
        page_size=args.page_size,
        topic_numbers=selected,
    )
