import requests
import pandas as pd
import os
import google.generativeai as genai
from bs4 import BeautifulSoup
from tabulate import tabulate
from pptx import Presentation
from pptx.util import Inches

GEMINI_API_KEY = "AIzaSyA_PKP1llc01nkZLoq-rKomwZxBUxTPhH0"



def fetch_page(url):
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/58.0.3029.110 Safari/537.36'
        }
        response = requests.get(url, headers=headers, timeout=10)
        response.raise_for_status() 
        return response.text
    
    except requests.exceptions.RequestException as e:
        print(f"Error: Failed to fetch {url}. \nDetails: {e}")
        return None

def get_user_choice(prompt, options):
    while True:
        choice = input(prompt).strip().lower()
        if choice in options:
            return choice
        print(f"Invalid choice. Please enter one of {', '.join(options)}")

def get_item_count(max_items):
    while True:
        try:
            num_str = input(f"How many items (1-{max_items})? (Press Enter for all): ")
            if not num_str:
                return max_items
                
            num_items = int(num_str)
            if 1 <= num_items <= max_items:
                return num_items
            else:
                print(f"Please enter a number between 1 and {max_items}.")
        except ValueError:
            print("Invalid input. Please enter a number.")


def scrape_hacker_news():
    print("Fetching Hacker News headlines...")
    url = "https://news.ycombinator.com/"
    html = fetch_page(url)
    
    if not html:
        return None

    soup = BeautifulSoup(html, 'html.parser')
    items = soup.find_all('tr', class_='athing')
    subtexts = soup.find_all('td', class_='subtext')
    
    data = []
    
    for i, item in enumerate(items):
        title_element = item.find('span', class_='titleline')
        if not title_element:
            continue
            
        title = title_element.find('a').get_text(strip=True)
        link = title_element.find('a')['href']
        
        score = "0 points"
        if i < len(subtexts):
            score_element = subtexts[i].find('span', class_='score')
            if score_element:
                score = score_element.get_text(strip=True)
                
        data.append({'Rank': i + 1, 'Title': title, 'Score': score, 'Link': link})
        
    return pd.DataFrame(data)

def scrape_quotes():
    print("Fetching quotes from quotes.toscrape.com...")
    url = "http://quotes.toscrape.com/"
    html = fetch_page(url)
    
    if not html:
        return None
        
    soup = BeautifulSoup(html, 'html.parser')
    quote_elements = soup.find_all('div', class_='quote')
    
    data = []
    for item in quote_elements:
        quote = item.find('span', class_='text').get_text(strip=True)
        author = item.find('small', class_='author').get_text(strip=True)
        tags = ", ".join([tag.get_text(strip=True) for tag in item.find_all('a', class_='tag')])
        
        data.append({'Quote': quote, 'Author': author, 'Tags': tags})
        
    return pd.DataFrame(data)


def display_data(df, num_items):
    df_to_display = df.head(num_items).copy()
    
    if 'Quote' in df_to_display.columns:
        df_to_display['Quote'] = df_to_display['Quote'].str.slice(0, 70) + '...'
    if 'Title' in df_to_display.columns:
        df_to_display['Title'] = df_to_display['Title'].str.slice(0, 70) + '...'
    if 'Link' in df_to_display.columns:
         df_to_display.drop(columns=['Link'], inplace=True) 
         print("(Links are hidden in console view but will be in exported files)")

    print("\n--- Scraped Data ---")
    print(tabulate(df_to_display, headers='keys', tablefmt='grid', showindex=False))
    print("--------------------\n")

def save_data(df, num_items, format_type, filename_prefix):
    output_dir = 'output'
    os.makedirs(output_dir, exist_ok=True)
    
    df_to_save = df.head(num_items)
    
    if format_type == 'csv':
        filepath = os.path.join(output_dir, f"{filename_prefix}_data.csv")
        df_to_save.to_csv(filepath, index=False)
        print(f"Successfully saved data to {filepath}")
        
    elif format_type == 'excel':
        filepath = os.path.join(output_dir, f"{filename_prefix}_data.xlsx")
        df_to_save.to_excel(filepath, index=False, engine='openpyxl')
        print(f"Successfully saved data to {filepath}")

def generate_ai_summary(df, num_items, content_type):
    if GEMINI_API_KEY == "YOUR_API_KEY_GOES_HERE":
        print("\nError: GEMINI_API_KEY is not set.")
        print("Please get an API key from Google AI Studio and add it to the top of scraper.py")
        return None, None

    print(f"\nConnecting to AI to summarize the top {num_items} {content_type}...")
    
    try:
        genai.configure(api_key=GEMINI_API_KEY)
        model = genai.GenerativeModel('gemini-1.5-flash')
        
        data_subset = df.head(num_items)
        data_string = data_subset.to_string(index=False) 

        prompt = f"""
        You are a professional presentation creator. I have scraped the following data:

        Data Type: {content_type}
        Data:
        {data_string}

        Your task is to generate a summary of this data formatted for a PowerPoint presentation.
        Please provide:
        1. A short, catchy title for the presentation.
        2. 3-5 key bullet points that summarize the most important insights or themes.

        Format your response *exactly* like this, with no other text:
        TITLE: [Your Title Here]
        BULLETS:
        - [Your first bullet point]
        - [Your second bullet point]
        - [Your third bullet point]
        """
        
        response = model.generate_content(prompt)
        
        # Parse the AI's response
        title = "AI Summary" # Default title
        bullets = []
        
        for line in response.text.split('\n'):
            if line.startswith("TITLE:"):
                title = line.replace("TITLE:", "").strip()
            elif line.startswith("-"):
                bullets.append(line.replace("-", "").strip())
        
        if not bullets: # Fallback if parsing fails
            print("Warning: AI response format was unexpected. Using raw text.")
            bullets = [point.strip() for point in response.text.split('\n') if point.strip()]
            
        print("AI summary generated successfully.")
        return title, bullets
    
    except Exception as e:
        print(f"Error during AI generation: {e}")
        return None, None

def create_presentation(title, bullets, filename_prefix):
    print("Creating PowerPoint presentation...")
    try:
        prs = Presentation()
        
        # Title Slide
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        slide.shapes.title.text = title
        slide.placeholders[1].text = "Generated by AI from Web Scraped Data"

        # Content Slide
        content_slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(content_slide_layout)
        slide.shapes.title.text = "Key Summaries & Insights"
        
        content_shape = slide.placeholders[1]
        tf = content_shape.text_frame
        
        # Add each bullet point
        for point in bullets:
            p = tf.add_paragraph()
            p.text = point
            p.level = 0 # 0 is the top-level bullet

        # Save the file
        output_dir = 'output'
        os.makedirs(output_dir, exist_ok=True)
        filepath = os.path.join(output_dir, f"{filename_prefix}_presentation.pptx")
        prs.save(filepath)
        
        print(f"Successfully saved presentation to {filepath}\n")
    
    except Exception as e:
        print(f"Error creating PowerPoint: {e}")


def handle_output(df, filename_prefix, content_type):
    if df is None or df.empty:
        print("No data was scraped.")
        return

    print(f"\nSuccessfully scraped {len(df)} items.")
    
    while True:
        prompt = (
            "\nWhat would you like to do?\n"
            "  1: Display in console\n"
            "  2: Save to CSV\n"
            "  3: Save to Excel\n"
            "  4: Generate AI Presentation (.pptx)\n"  
            "  b: Back to main menu\n"
            "Enter choice: "
        )
        # Add '4' to the list of valid options
        output_choice = get_user_choice(prompt, ['1', '2', '3', '4', 'b'])
        
        if output_choice == 'b':
            break
            
        num_items = get_item_count(len(df))
        
        if output_choice == '1':
            display_data(df, num_items)
        elif output_choice == '2':
            save_data(df, num_items, 'csv', filename_prefix)
        elif output_choice == '3':
            save_data(df, num_items, 'excel', filename_prefix)
        elif output_choice == '4':
            # --- NEW AI WORKFLOW ---
            title, bullets = generate_ai_summary(df, num_items, content_type)
            if title and bullets:
                create_presentation(title, bullets, filename_prefix)


def main():
    print("Welcome to the AI Web Scraper & PPT Generator!")
    
    while True:
        prompt = (
            "\n--- Main Menu ---\n"
            "Select a website to scrape:\n"
            "  1: Hacker News (Tech Headlines)\n"
            "  2: Quotes to Scrape (Inspirational Quotes)\n"
            "  q: Quit\n"
            "Enter choice: "
        )
        choice = get_user_choice(prompt, ['1', '2', 'q'])
        
        scraped_data = None
        filename = ""
        content_type = ""
        
        if choice == '1':
            scraped_data = scrape_hacker_news()
            filename = "hacker_news"
            content_type = "Hacker News Headlines"
        elif choice == '2':
            scraped_data = scrape_quotes()
            filename = "quotes"
            content_type = "Inspirational Quotes"
        elif choice == 'q':
            print("Goodbye!")
            break
            
        if scraped_data is not None:
            handle_output(scraped_data, filename, content_type)

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nProgram exited manually.")