import pdfplumber
from docx import Document
import os #file library


def convert(user_input: str):
    """
    Converts a PDF file to a Word (.docx) file.
    Takes the file path provided by the user and saves the output
    in the same directory as the original PDF.
    """

    # Search the file specified by route typed by user
    if os.path.exists(user_input) and user_input.lower().endswith(".pdf"): #If route exists and input ends with ".pdf" extension:

        # Procedure starts
        print(f"\n Converting: {user_input}")

        with pdfplumber.open(user_input) as pdf: #Using pdfplumer opern [file specified] as a pdf:
            doc = Document()
            doc.add_heading("Converted Document", level=1)

            for i, page in enumerate(pdf.pages):
                text = page.extract_text()

                if text:
                    doc.add_paragraph(f"--- Page {i + 1} ---")
                    doc.add_paragraph(text)
                else:
                    doc.add_paragraph(f"--- Page {i + 1}: No extractable text ---")

        # Save output in the same folder as the PDF
        output_path = user_input.replace(".pdf", ".docx").replace(".PDF", ".docx")
        doc.save(output_path)

        # Returns the main file path and ends
        print(f" Success! File saved at: {output_path}") #Specifies where I can find the file
        return output_path

    else:
        # File doesn't exist or route doesn't exist
        try: #Starts evaluating
            if not user_input.lower().endswith(".pdf"): #If the extension doesn't end with ".pdf"
                raise ValueError(
                    f"Invalid file type: '{os.path.basename(user_input)}'\n"
                    "   > The file must be a .pdf file."
                ) 
            else:
                raise ValueError( #Or the file simply doesn't exist
                    f"File not found: '{user_input}'\n"
                    "   > Check that the path exists and the file name is correct."
                )

        except ValueError as not_found: #as error
            # Specifies the main problem and allows the user to input again
            print(f"\n Error: {not_found}")
            new_input = input("\n Please enter the correct file path: ").strip()
            return convert(new_input)  # Recursive retry


def main():
    print("============================")
    print("     PDF to Word Converter  ") #UI
    print("============================")

    # Create a variable to keep user input
    user_input = input("\nEnter the full path to your PDF file: ").strip()

    result = convert(user_input)
  
    if result:
        print("\n Done! Your Word file is ready.")

#Execute
if __name__ == "__main__":
    main()