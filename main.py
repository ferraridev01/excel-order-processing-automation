from pathlib import Path
import re

from openpyxl import Workbook, load_workbook


# Project configuration
INPUT_FILE = Path("orders.xlsx")
SHEET_NAME = "Orders"
OUTPUT_FOLDER = Path("reports")

# Accepted values for the status column
VALID_STATUS = ["approved", "pending", "cancelled"]


def load_worksheet(file_path: Path, sheet_name: str):
    """Load the workbook and return the selected worksheet."""
    try:
        workbook = load_workbook(file_path)

        if sheet_name not in workbook.sheetnames:
            raise KeyError

        worksheet = workbook[sheet_name]

        return workbook, worksheet

    except FileNotFoundError:
        raise FileNotFoundError("File not found")

    except KeyError:
        raise KeyError(f"The sheet '{sheet_name}' was not found")

    except PermissionError:
        raise PermissionError("The file is open in another program")


def validate_row_structure(row: tuple) -> None:
    """Ensure the row has the expected number of columns."""
    if len(row) != 6:
        raise ValueError("The row must have exactly 6 columns")


def validate_order(row: tuple) -> dict:
    """Validate order data and return a normalized dictionary."""
    order_id, customer, product, quantity, unit_price, status = row

    if order_id is None or str(order_id).strip() == "":
        raise ValueError("Order ID is empty")

    if customer is None or str(customer).strip() == "":
        raise ValueError("Customer is empty")

    if product is None or str(product).strip() == "":
        raise ValueError("Product is empty")

    if quantity is None or quantity <= 0:
        raise ValueError("Invalid quantity")

    if unit_price is None or unit_price <= 0:
        raise ValueError("Invalid unit price")

    # Normalize the status value before validating it
    status = str(status).strip().lower()

    if status not in VALID_STATUS:
        raise ValueError("Invalid status")

    # Calculate the total value of the order
    total_order = quantity * unit_price

    return {
        "order_id": order_id,
        "customer": str(customer).strip(),
        "product": str(product).strip(),
        "quantity": quantity,
        "unit_price": unit_price,
        "status": status,
        "total_order": total_order,
    }


def add_order_to_customers(customers: dict, order: dict) -> dict:
    """Group orders by customer and update summary values."""
    customer_name = order["customer"]

    # Create the customer entry if this is the first order
    if customer_name not in customers:
        customers[customer_name] = {
            "orders": [],
            "total_revenue": 0,
            "order_count": 0,
        }

    customers[customer_name]["orders"].append(
        [
            order["order_id"],
            order["product"],
            order["quantity"],
            order["unit_price"],
            order["status"],
            order["total_order"],
        ]
    )

    customers[customer_name]["order_count"] += 1

    # Only approved orders count towards revenue
    if order["status"] == "approved":
        customers[customer_name]["total_revenue"] += order["total_order"]

    return customers


def sanitize_filename(name: str) -> str:
    """Remove invalid characters before saving the report file."""
    clean_name = re.sub(r'[\\/*?:"<>|]', "_", name)
    return clean_name.strip()


def calculate_metrics(
    customers: dict,
    total_valid_orders: int,
    errors: list,
) -> dict:
    """Calculate all metrics used in the summary report."""
    top_customer = ""
    highest_revenue = 0
    total_revenue = 0

    approved_count = 0
    pending_count = 0
    cancelled_count = 0

    for customer, data in customers.items():
        total_revenue += data["total_revenue"]

        # Keep track of the customer with the highest revenue
        if data["total_revenue"] > highest_revenue:
            highest_revenue = data["total_revenue"]
            top_customer = customer

        for order in data["orders"]:
            # Status is stored at index 4 in each saved order
            status = order[4]

            if status == "approved":
                approved_count += 1

            elif status == "pending":
                pending_count += 1

            elif status == "cancelled":
                cancelled_count += 1

    return {
        "total_valid_orders": total_valid_orders,
        "error_count": len(errors),
        "total_revenue": total_revenue,
        "top_customer": top_customer,
        "approved_count": approved_count,
        "pending_count": pending_count,
        "cancelled_count": cancelled_count,
    }


def create_customer_report(
    customer: str,
    customer_data: dict,
    output_folder: Path,
) -> None:
    """Create an individual Excel report for one customer."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Customer"

    worksheet.append(
        [
            "Order ID",
            "Product",
            "Quantity",
            "Unit Price",
            "Status",
            "Order Total",
        ]
    )

    for order in customer_data["orders"]:
        worksheet.append(order)

    worksheet.append([])

    # Add the total revenue at the end of the report
    worksheet.append(
        [
            "Total Revenue",
            "",
            "",
            "",
            "",
            customer_data["total_revenue"],
        ]
    )

    filename = sanitize_filename(customer)
    output_path = output_folder / f"{filename}.xlsx"

    workbook.save(output_path)


def create_consolidated_report(valid_orders: list, output_folder: Path) -> None:
    """Create a report containing every valid order."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Consolidated"

    worksheet.append(
        [
            "Order ID",
            "Customer",
            "Product",
            "Quantity",
            "Unit Price",
            "Status",
            "Order Total",
        ]
    )

    for order in valid_orders:
        worksheet.append(
            [
                order["order_id"],
                order["customer"],
                order["product"],
                order["quantity"],
                order["unit_price"],
                order["status"],
                order["total_order"],
            ]
        )

    output_path = output_folder / "consolidated_report.xlsx"

    workbook.save(output_path)


def create_error_report(errors: list, output_folder: Path) -> None:
    """Create a report containing all invalid rows and their errors."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Errors"

    worksheet.append(["Row", "Error Description"])

    for error in errors:
        worksheet.append(error)

    output_path = output_folder / "errors.xlsx"

    workbook.save(output_path)


def create_summary_report(metrics: dict, output_folder: Path) -> None:
    """Create an Excel file with the main project metrics."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Summary"

    worksheet.append(["Metric", "Value"])
    worksheet.append(["Valid Orders", metrics["total_valid_orders"]])
    worksheet.append(["Error Count", metrics["error_count"]])
    worksheet.append(["Total Revenue", metrics["total_revenue"]])
    worksheet.append(["Top Customer", metrics["top_customer"]])
    worksheet.append(["Approved Orders", metrics["approved_count"]])
    worksheet.append(["Pending Orders", metrics["pending_count"]])
    worksheet.append(["Cancelled Orders", metrics["cancelled_count"]])

    output_path = output_folder / "summary.xlsx"

    workbook.save(output_path)


def print_summary(metrics: dict) -> None:
    """Print the main metrics in the terminal."""
    print(f"Valid orders: {metrics['total_valid_orders']}")
    print(f"Errors: {metrics['error_count']}")
    print(f"Total revenue: {metrics['total_revenue']}")
    print(f"Top customer: {metrics['top_customer']}")


def main() -> None:
    customers = {}
    errors = []
    valid_orders = []
    total_valid_orders = 0

    # Create the reports folder if it does not exist
    OUTPUT_FOLDER.mkdir(exist_ok=True)

    workbook, worksheet = load_worksheet(INPUT_FILE, SHEET_NAME)

    # Process every row after the header row
    for row_number, row in enumerate(
        worksheet.iter_rows(min_row=2, values_only=True),
        start=2,
    ):
        try:
            validate_row_structure(row)

            order = validate_order(row)

            customers = add_order_to_customers(customers, order)

            valid_orders.append(order)
            total_valid_orders += 1

        # Store validation errors without stopping the script
        except ValueError as error:
            errors.append([row_number, str(error)])

        except Exception as error:
            errors.append([row_number, f"Unexpected error: {error}"])

    # Generate one report file for each customer
    for customer, customer_data in customers.items():
        create_customer_report(
            customer,
            customer_data,
            OUTPUT_FOLDER,
        )

    create_consolidated_report(valid_orders, OUTPUT_FOLDER)
    create_error_report(errors, OUTPUT_FOLDER)

    metrics = calculate_metrics(
        customers,
        total_valid_orders,
        errors,
    )

    create_summary_report(metrics, OUTPUT_FOLDER)
    print_summary(metrics)


if __name__ == "__main__":
    main()