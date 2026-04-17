import pandas as pd #more productive sintax
import os


def get_sheet_choice(sheet_names: list) -> list:
    #Asks the user how they want to convert the sheets and then returns a list of sheet names to convert.
    
    print("\nSheets found in this file:")
    for i, name in enumerate(sheet_names):
        print(f"  [{i + 1}] {name}")

    print("\nOptions:")
    print("  [A] All sheets into one MD file")
    print("  [S] One MD file per sheet")
    print("  [C] Choose specific sheets")

    choice = input("\nEnter your option (A / S / C): ").strip().upper()

    if choice == "A":
        return sheet_names, "all"
    elif choice == "S":
        return sheet_names, "separate"
    elif choice == "C":
        selected = input("Enter sheet numbers separated by commas (e.g. 1,3): ").strip()
        indexes = [int(x.strip()) - 1 for x in selected.split(",")]
        return [sheet_names[i] for i in indexes], "separate"
    else:
        print(" Invalid option. Defaulting to all sheets in one file.")
        return sheet_names, "all"


def sheet_to_markdown(df: pd.DataFrame) -> str:
    """
    Converts a pandas DataFrame into a Markdown table string.
    """
    df = df.fillna("")
    headers = "| " + " | ".join(str(col) for col in df.columns) + " |"
    separator = "| " + " | ".join("---" for _ in df.columns) + " |"
    rows = "\n".join(
        "| " + " | ".join(str(val) for val in row) + " |"
        for row in df.itertuples(index=False)
    )
    return f"{headers}\n{separator}\n{rows}"


def convert(user_input: str):
    """
    Converts an Excel file to Markdown.
    Lets the user choose how sheets are handled at runtime.
    """

    # Search the file specified by route typed by user
    if os.path.exists(user_input) and user_input.lower().endswith((".xlsx", ".xls")):

        print(f"\n Converting: {user_input}")

        # Load all sheets
        all_sheets = pd.read_excel(user_input, sheet_name=None)
        sheet_names = list(all_sheets.keys())

        # Let the user choose at runtime
        selected_sheets, mode = get_sheet_choice(sheet_names)
        base_path = os.path.splitext(user_input)[0]

        if mode == "all":
            # All sheets into one MD file
            md_content = ""
            for name in selected_sheets:
                df = all_sheets[name]
                md_content += f"# {name}\n\n"
                md_content += sheet_to_markdown(df)
                md_content += "\n\n"

            output_path = base_path + ".md"
            with open(output_path, "w", encoding="utf-8") as f:
                f.write(md_content)

            print(f" Success! File saved at: {output_path}")
            return output_path

        else:
            # One MD file per sheet
            output_paths = []
            for name in selected_sheets:
                df = all_sheets[name]
                md_content = f"# {name}\n\n" + sheet_to_markdown(df)
                output_path = f"{base_path}_{name}.md"

                with open(output_path, "w", encoding="utf-8") as f:
                    f.write(md_content)

                output_paths.append(output_path)
                print(f" Saved: {output_path}")

            return output_paths

    else:
        # File doesn't exist or wrong format
        try:
            if not user_input.lower().endswith((".xlsx", ".xls")):
                raise ValueError(
                    f"Invalid file type: '{os.path.basename(user_input)}'\n"
                    "   > The file must be a .xlsx or .xls file."
                )
            else:
                raise ValueError(
                    f"File not found: '{user_input}'\n"
                    "   > Check that the path exists and the file name is correct."
                )

        except ValueError as e:
            print(f"\n Error: {e}")
            new_input = input("\n Please enter the correct file path: ").strip()
            return convert(new_input)  # Recursive retry


def main():
    print("============================")
    print("   Excel to Markdown Converter  ")
    print("============================")

    # Create a variable to keep user input
    user_input = input("\nEnter the full path to your Excel file: ").strip()

    result = convert(user_input)

    if result:
        print("\n Done! Your Markdown file(s) are ready.")


if __name__ == "__main__":
    main()
