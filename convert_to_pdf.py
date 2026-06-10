import os
import win32com.client

def convert_word_to_pdf(word_filename, pdf_filename):
    # Resolve full absolute file paths (required by Windows system APIs)
    input_path = os.path.abspath(word_filename)
    output_path = os.path.abspath(pdf_filename)
    
    if not os.path.exists(input_path):
        print(f"❌ Error: Could not find the file '{word_filename}'!")
        return

    print("📄 Launching local conversion engine...")
    # Initialize the native Windows Word system component
    word_app = win32com.client.Dispatch("Word.Application")
    word_app.Visible = False  # Keep the process running silently in the background
    
    try:
        # Open the Word file
        doc = word_app.Documents.Open(input_path)
        # Format code 17 is the system standard definition for PDF output
        doc.SaveAs(output_path, FileFormat=17)
        doc.Close()
        print(f"✅ Success! Report converted and saved as a PDF: '{pdf_filename}'")
    except Exception as e:
        print(f"❌ Conversion failed: {str(e)}")
    finally:
        # Always quit the background application loop to free up system memory
        word_app.Quit()

# Execute conversion for your Movie Recommender report
convert_word_to_pdf("Neural_Movie_Recommender_Project_Report.docx", "Neural_Movie_Recommender_Project_Report.pdf")
