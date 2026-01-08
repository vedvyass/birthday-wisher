import pandas as pd             # Using pandas because it's the best way to read Excel files
import datetime                 # Need this to check today's date vs the birthday
import smtplib                  # This is the standard library for sending emails
import os                       # To handle file paths and hide my passwords
import time                     # To make the script sleep so it doesn't crash my CPU
import requests                 # To talk to the Tenor API
import random                   # To pick a random GIF so it's not boring
from email.mime.multipart import MIMEMultipart # Helps build the email structure
from email.mime.text import MIMEText           # Helps put text/HTML inside the email
from dotenv import load_dotenv  # I'm using this to keep my passwords safe

# -------------------------------------------------------------------------
# SETTING UP
# -------------------------------------------------------------------------

# I learned that hardcoding passwords is a bad idea, so I'm loading them 
# from a hidden .env file instead.
load_dotenv()

GMAIL_ID = os.getenv("EMAIL_USER")
GMAIL_PSWD = os.getenv("EMAIL_PASS")

# I had a bug where the code couldn't find 'data.xlsx' if I ran it from a different folder.
# This line fixes that by forcing Python to look in the script's own folder.
script_location = os.path.dirname(os.path.abspath(__file__))
os.chdir(script_location)


# -------------------------------------------------------------------------
# MY CUSTOM FUNCTIONS
# -------------------------------------------------------------------------

def get_dynamic_gif(search_term):
    """
    I created this function because I didn't want to send the same generic GIF every time.
    It takes the message (like 'Happy Birthday Bro') and asks Tenor for a matching image.
    Note: I'm using Tenor's public testing key, so I don't need to sign up for an account.
    """
    try:
        # Tenor API Endpoint (LIVDSRZULELA is the public test key)
        apikey = "LIVDSRZULELA" 
        limit = 8
        
        # Constructing the URL to ask Tenor for GIFs matching the 'search_term'
        url = f"https://g.tenor.com/v1/search?q={search_term}&key={apikey}&limit={limit}"
        
        response = requests.get(url)
        data = response.json()
        
        # If Tenor finds results, I pick a random one from the top 8.
        if 'results' in data:
            random_choice = random.choice(data['results'])
            return random_choice['media'][0]['gif']['url']
        else:
            # If something goes wrong or no results found, I'll fallback to this default one.
            return "https://media.giphy.com/media/l1BgT1rs5YTOzrXkk/giphy.gif"
            
    except Exception as e:
        print(f"Oops, Tenor API failed: {e}")
        return "https://media.giphy.com/media/l1BgT1rs5YTOzrXkk/giphy.gif"


def sendEmail(to, sub, msg, custom_gif):
    """
    This function handles the actual sending part. 
    I'm using HTML format so I can embed the image directly.
    """
    print(f"Preparing email for {to}...")
    
    # Building the email container
    email_message = MIMEMultipart()
    email_message['From'] = GMAIL_ID
    email_message['To'] = to
    email_message['Subject'] = sub

    # I used simple HTML here. The <img> tag is what allows the GIF to show up.
    html_content = f"""
    <html>
      <body>
        <p style="font-size:18px; color: #2c3e50;"><b>{msg}</b></p>
        <br>
        <img src="{custom_gif}" alt="Birthday GIF" width="350">
        <br><br>
        <p style="font-size:12px; color: gray;">(Sent via my Python Automation Project 🤖)</p>
      </body>
    </html>
    """
    
    email_message.attach(MIMEText(html_content, 'html'))

    # Trying to connect to Gmail...
    try:
        s = smtplib.SMTP('smtp.gmail.com', 587)
        s.starttls()  # This encrypts the connection (Safety first!)
        s.login(GMAIL_ID, GMAIL_PSWD)
        s.sendmail(GMAIL_ID, to, email_message.as_string())
        s.quit()
        print(f" -> ✅ Done! Email sent to {to}")
        return True
    except Exception as e:
        print(f" -> ❌ Something went wrong sending to {to}: {e}")
        return False


# -------------------------------------------------------------------------
# THE MAIN LOOP
# -------------------------------------------------------------------------

if __name__ == "__main__":
    print("-------------------------------------------------")
    print("   The Birthday Bot is Running 🎂")
    print("   I'm checking the Excel file every 60 seconds.")
    print("   If you want to change excel, please Press Ctrl+C to stop me.")
    print("-------------------------------------------------")
    
    while True:
        try:
            # I read the Excel file inside the loop. This is important!
            # It means I can add a new friend to the Excel file while the script is running,
            # and it will pick up the changes immediately.
            df = pd.read_excel("data.xlsx")
            
            # Getting the current time to compare against the Excel sheet
            today_date = datetime.datetime.now().strftime("%d-%m")
            current_time = datetime.datetime.now().strftime("%H:%M")
            yearNow = datetime.datetime.now().strftime("%Y")

            writeInd = [] # This list will hold the rows I need to update later

            for index, item in df.iterrows():
                # Sometimes the date format in Excel gets messy, so I'm cleaning it up here
                try:
                    bday = pd.to_datetime(item['Birthday'], dayfirst=True).strftime("%d-%m")
                except:
                    continue 

                # Handling the time format (Excel likes to add seconds like 09:00:00, which breaks my comparison)
                excel_time = str(item['Time'])
                if len(excel_time) > 5: 
                    excel_time = excel_time[0:5]

                # My logic: Only send if it's the right Day AND right Time AND I haven't wished them yet.
                is_bday = (today_date == bday)
                is_time = (current_time == excel_time)
                not_wished = yearNow not in str(item['LastWishedYear'])

                if is_bday and is_time and not_wished:
                    print(f"It's time! Sending wish to: {item['Email']}")
                    
                    # Logic: If I put a manual GIF link in Excel, use that.
                    # If I left it empty, use my 'get_dynamic_gif' function to find one.
                    final_gif = item['Gif_Url']
                    
                    if pd.isna(final_gif):
                        print(f" -> No GIF provided, asking Tenor for something related to: '{item['Dialogue']}'...")
                        final_gif = get_dynamic_gif(item['Dialogue'])
                    
                    # Send it!
                    sent = sendEmail(item['Email'], "Happy Birthday! 🎂", item['Dialogue'], final_gif)
                    
                    # If it worked, I mark this row index so I can update the 'LastWishedYear'
                    if sent:
                        writeInd.append(index)

            # Updating the Excel file prevents sending the same email 100 times in one minute
            if len(writeInd) > 0:
                for i in writeInd:
                    oldYear = df.loc[i, 'LastWishedYear']
                    df.loc[i, 'LastWishedYear'] = str(oldYear) + ", " + str(yearNow)
                
                df.to_excel('data.xlsx', index=False)
                print(" -> Updated the Excel file so I don't double-send.")

            # Sleep for 60 seconds so I don't overload my computer
            time.sleep(60)

        except KeyboardInterrupt:
            print("\nBot is being stopped after key is being pressed")
            break
        except Exception as e:
            print(f"Ran into an error in the main loop: {e}")
            time.sleep(60)