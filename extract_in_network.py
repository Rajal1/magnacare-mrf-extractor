
import os
import json
import argparse
from datetime import datetime
from collections import Counter

import ijson
import xlsxwriter


HEADERS = [
    "reporting_entity_name", "reporting_entity_type",
    "last_updated_on", "file_version", "negotiation_arrangement",
    "name", "billing_code_type", "billing_code_type_version",
    "billing_code", "description", "provider_group_id",
    "npi", "tin_type", "tin_value", "negotiated_type",
    "negotiated_rate", "expiration_date", "billing_class",
    "service_code", "billing_code_modifier",
    "additional_information", "provider_mapping_status"
]

MAX_ROWS = 1_048_576


def read_metadata(path):
    fields = {
        "reporting_entity_name", "reporting_entity_type",
        "last_updated_on", "version", "negotiation_arrangement"
    }
    metadata = {}

    with open(path, "rb") as file:
        for prefix, event, value in ijson.parse(file):
            if prefix in fields and event in ("string", "number"):
                metadata[prefix] = value

            if fields.issubset(metadata):
                break

    return metadata


def read_providers(path):
    providers = {}
    rows = []

    with open(path, "rb") as file:
        for ref in ijson.items(file, "provider_references.item"):
            group_id = str(ref.get("provider_group_id", ""))
            details = []

            for group in ref.get("provider_groups", []):
                tin = group.get("tin") or {}
                npis = group.get("npi") or [None]

                for npi in npis:
                    detail = {
                        "npi": npi,
                        "tin_type": tin.get("type"),
                        "tin_value": tin.get("value")
                    }
                    details.append(detail)
                    rows.append([group_id, npi, tin.get("type"), tin.get("value")])

            providers[group_id] = details

    return providers, rows


def clean_value(value):
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def create_rows(item, metadata, providers, stats):
    common = [
        metadata.get("reporting_entity_name"),
        metadata.get("reporting_entity_type"),
        metadata.get("last_updated_on"),
        metadata.get("version"),
        item.get("negotiation_arrangement"),
        item.get("name"),
        item.get("billing_code_type"),
        item.get("billing_code_type_version"),
        item.get("billing_code"),
        item.get("description")
    ]

    rates = item.get("negotiated_rates") or []

    if not rates:
        stats["items_without_rates"] += 1
        yield common + [None] * 11
        return

    for rate in rates:
        provider_list = []

        for ref_id in rate.get("provider_references", []):
            group_id = str(ref_id)

            if group_id in providers:
                for provider in providers[group_id]:
                    provider_list.append([
                        group_id, provider["npi"],
                        provider["tin_type"], provider["tin_value"],
                        "resolved"
                    ])
            else:
                stats["unresolved"] += 1
                provider_list.append([
                    group_id, None, None, None,
                    "unresolved_reference"
                ])

        for group in rate.get("provider_groups", []):
            tin = group.get("tin") or {}

            for npi in group.get("npi") or [None]:
                provider_list.append([
                    None, npi, tin.get("type"),
                    tin.get("value"), "inline_provider_group"
                ])

        if not provider_list:
            provider_list = [[None, None, None, None, "no_provider_information"]]
            stats["no_provider"] += 1

        prices = rate.get("negotiated_prices") or [{}]

        if not rate.get("negotiated_prices"):
            stats["rates_without_prices"] += 1

        for provider in provider_list:
            for price in prices:
                yield common + provider[:4] + [
                    price.get("negotiated_type"),
                    price.get("negotiated_rate"),
                    price.get("expiration_date"),
                    price.get("billing_class"),
                    ", ".join(map(str, price.get("service_code") or [])),
                    ", ".join(map(str, price.get("billing_code_modifier") or [])),
                    clean_value(price.get("additional_information")),
                    provider[4]
                ]


def write_output_row(sheet, row_num, data, missing):
    values = []

    for header, value in zip(HEADERS, data):
        if value is None or (isinstance(value, str) and not value.strip()):
            missing[header] += 1

        if header in {
            "billing_code", "billing_code_type",
            "billing_code_type_version", "provider_group_id",
            "npi", "tin_value", "service_code",
            "billing_code_modifier"
        } and value is not None:
            value = str(value)

        values.append(clean_value(value))

    sheet.write_row(row_num, 0, values)


def write_quality(workbook, missing, total, stats):
    sheet = workbook.add_worksheet("Data_Quality")
    sheet.write_row(0, 0, ["Check", "Field", "Count", "Percentage"])

    row = 1

    for field in HEADERS:
        count = missing[field]
        percentage = count / total * 100 if total else 0

        sheet.write_row(row, 0, [
            "Missing values", field, count, f"{percentage:.2f}%"
        ])
        row += 1

    checks = [
        ("Items without negotiated rates", stats["items_without_rates"]),
        ("Rates without negotiated prices", stats["rates_without_prices"]),
        ("Unresolved provider references", stats["unresolved"]),
        ("Rates without provider information", stats["no_provider"])
    ]

    for name, count in checks:
        sheet.write_row(row, 0, ["Validation", name, count, ""])
        row += 1

    sheet.write_row(row, 0, [
        "Duplicate check", "Exact duplicate rows",
        "Not assessed", "No duplicate removal performed"
    ])

    sheet.set_column("A:B", 38)
    sheet.set_column("C:D", 25)


def write_metadata(workbook, metadata, input_file, total, provider_count, sheets):
    sheet = workbook.add_worksheet("Metadata")
    sheet.write_row(0, 0, ["Field", "Value"])

    details = {
        "Source file": os.path.basename(input_file),
        "Extraction date": datetime.now().astimezone().isoformat(),
        "Reporting entity": metadata.get("reporting_entity_name"),
        "Entity type": metadata.get("reporting_entity_type"),
        "Last updated": metadata.get("last_updated_on"),
        "File version": metadata.get("version"),
        "Negotiation arrangement": metadata.get("negotiation_arrangement"),
        "Provider groups": provider_count,
        "Output rows": total,
        "Rate sheets": sheets
    }

    for row, (key, value) in enumerate(details.items(), 1):
        sheet.write_row(row, 0, [key, value])

    sheet.set_column("A:A", 30)
    sheet.set_column("B:B", 45)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="MagnaCarePPO_In-Network.json")
    parser.add_argument("--output", default="magnacare_cleaned_output.xlsx")
    parser.add_argument("--max-rows", type=int, default=0)
    args = parser.parse_args()

    if not os.path.exists(args.input):
        raise FileNotFoundError(args.input)

    print("Reading metadata...")
    metadata = read_metadata(args.input)

    print("Reading provider references...")
    providers, provider_rows = read_providers(args.input)

    print("Creating Excel workbook...")
    workbook = xlsxwriter.Workbook(
        args.output, {"constant_memory": True}
    )

    try:
        provider_sheet = workbook.add_worksheet("Provider_Reference")
        provider_sheet.write_row(
            0, 0, ["provider_group_id", "npi", "tin_type", "tin_value"]
        )

        for row_num, row in enumerate(provider_rows, 1):
            provider_sheet.write_row(
                row_num, 0, [clean_value(v) for v in row]
            )

        missing = Counter()
        stats = Counter()
        total = 0
        sheet_number = 1
        row_num = 1
        next_progress = 10000

        def new_rate_sheet(number):
            name = "In_Network_Rates" if number == 1 else f"In_Network_Rates_{number}"
            sheet = workbook.add_worksheet(name)
            sheet.freeze_panes(1, 0)
            sheet.write_row(0, 0, HEADERS)
            sheet.autofilter(0, 0, 0, len(HEADERS) - 1)
            return sheet

        rates_sheet = new_rate_sheet(sheet_number)

        print("Extracting negotiated rates...")

        with open(args.input, "rb") as file:
            for item in ijson.items(file, "in_network.item", use_float=True):
                stats["billing_items"] += 1

                for data in create_rows(item, metadata, providers, stats):
                    if args.max_rows and total >= args.max_rows:
                        break

                    if row_num >= MAX_ROWS:
                        sheet_number += 1
                        rates_sheet = new_rate_sheet(sheet_number)
                        row_num = 1

                    write_output_row(rates_sheet, row_num, data, missing)
                    row_num += 1
                    total += 1

                    if total >= next_progress:
                        print(f"Extracted {total:,} rows...")
                        next_progress += 10000

                if args.max_rows and total >= args.max_rows:
                    break

        print("Creating quality report...")
        write_quality(workbook, missing, total, stats)

        write_metadata(
            workbook, metadata, args.input,
            total, len(providers), sheet_number
        )

    finally:
        workbook.close()

    print("\nExtraction completed!")
    print(f"Output rows: {total:,}")
    print(f"Provider groups: {len(providers):,}")
    print(f"Unresolved references: {stats['unresolved']:,}")
    print(f"Output file: {args.output}")


if __name__ == "__main__":
    main()
