import os
import google.generativeai as genai # pyright: ignore[reportMissingImports]
import requests
import pandas as pd
from bs4 import BeautifulSoup
from urllib.parse import urlparse
from docx import Document
from docx.shared import Inches

# Configure the Gemini API key from the environment variable
try:
    genai.configure(api_key=os.environ["GOOGLE_API_KEY"])
except KeyError:
    print("Error: The GOOGLE_API_KEY environment variable is not set.")
    print("Please set it before running the script.")
    exit()

def get_website_text_content(url):
    """
    Fetches the content of a website and extracts the visible text.
    Returns None if the request fails or the content is empty.
    """
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/58.0.3029.110 Safari/537.3'}
        response = requests.get(url, headers=headers, timeout=10)
        response.raise_for_status()          
        soup = BeautifulSoup(response.content, 'html.parser')

        # Remove script and style tags to clean the content
        for script in soup(["script", "style"]):
            script.extract()
        
        text = soup.get_text()
        
        # Clean up whitespace and newlines
        lines = (line.strip() for line in text.splitlines())
        chunks = (phrase.strip() for line in lines for phrase in line.split("  "))
        text = '\n'.join(chunk for chunk in chunks if chunk)
        
        return text

    except requests.exceptions.RequestException as e:
        print(f"Error fetching the URL: {e}")
        return None
    except Exception as e:
        print(f"An unexpected error occurred: {e}")
        return None

def analyze_website_business(url):
    """
    Analyzes a website's business type using the Gemini model.
    """
    website_content = get_website_text_content(url)

    if not website_content:
        print("Could not get website content. Analysis is not possible.")
        return "N/A"

    # Define the prompt for the Gemini model
    prompt = f"""
    Based on the following website content, provide a comprehensive analysis of the business it represents. Write a detailed summary of approximately 500 words. Your summary should describe:
    1. The primary purpose and business model of the website.
    2. The products, services, or information it offers.
    3. Its target audience.
    4. The key features and value proposition of the business.
    5. Any other notable aspects of the business revealed by the content.
    Ensure your response is a detailed, well-structured summary.

    Website content:
    ---
    {website_content[:500]}
    ---
    """
    

    # Use the Gemini model to generate a response
    model = genai.GenerativeModel('models/gemini-1.5-flash')
    try:
        print(f"Analyzing: {url}")
        response = model.generate_content(prompt)
        return response.text
        
    except Exception as e:
        print(f"An error occurred with the Gemini API: {e}")
        return "Analysis failed due to an API error."

def process_csv_and_generate_word_file(csv_file_path, url_column_name='Website'):
    """
    Reads a CSV file, analyzes each website, and saves the results to a Word file.
    """
    try:
        df = pd.read_excel(csv_file_path, engine='openpyxl')
    except FileNotFoundError:
        print(f"Error: The file '{csv_file_path}' was not found.")
        return
    except Exception as e:
        print(f"An error occurred while reading the CSV file: {e}")
        return

    if url_column_name not in df.columns:
        print(f"Error: The column '{url_column_name}' was not found in the CSV file.")
        print("Please make sure your CSV has a column with website URLs and specify its name.")
        return

    # Create a new Word document
    doc = Document()
    doc.add_heading('Website Business Analysis Report', 0)
    
    for index, row in df.iterrows():
        website_url = row[url_column_name]
        
        # Simple validation of the URL format
        if not urlparse(website_url).scheme:
            website_url = "https://" + website_url

        summary = analyze_website_business(website_url)
        
        # Add the URL and summary to the Word document
        doc.add_heading(f"Analysis for: {website_url}", level=1)
        doc.add_paragraph(summary)
        doc.add_page_break()

    # Save the document
    output_filename = "Website_Analysis_Report.docx"
    doc.save(output_filename)
    print(f"\nAnalysis complete! The report has been saved to '{output_filename}'.")


if __name__ == "__main__":
    # Get the CSV file path from the user
    csv_file_path = input("Please enter the path to your CSV file (e.g., websites.csv): ")
    
    # You can change 'URL' to the actual name of your URL column if it's different.
    process_csv_and_generate_word_file(csv_file_path, url_column_name='Website')
