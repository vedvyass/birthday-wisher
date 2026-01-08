# Birthday Automation Bot

Hey everyone! Hope you guys are doing awesome, This is my very first automation project using Python.

To be honest, the reason behind building this was i have just started coding and wanted tryout what else i can do and the second reason least improtant reason is, I’m terrible at remembering to wish my friends exactly at 12:00 AM or any custom time i want to send. I usually fall asleep before midnight, and I wanted a way to make sure they still got a special message on time. So, I wrote this script to do it for me!

It reads my friends' birthdays from an Excel sheet and sends them a personalized email. The cool part is that it picks a different funny GIF every time based on the message I write.

# What I Learned While Building This
This project taught me a lot more than I expected:
* **Pandas is powerful:** I learned how to use Python to open Excel files and clean up the data (dealing with date formats was actually the hardest part!).
* **Working with APIs:** I connected my code to the Tenor (Google) API. This means the bot doesn't just send the same image every year—it actually "searches" for a new GIF based on what I wrote in the message.
* **Security matters:** I learned about `.env` files. I realized I shouldn't put my password directly in the code, so I used environment variables to keep it safe.
* **Automation:** It was really cool to see the script running in the background and checking the time every minute on its own.

# How It Actually Works
1.  The script runs in a never-ending loop (it wakes up every 60 seconds).
2.  It opens my `data.xlsx` file and checks: *"Is today anyone's birthday?"* AND *"Is it the right time to wish them?"*
3.  If yes, it reads my custom message (like "Happy Birthday Bro").
4.  It sends that message to Tenor to find a matching GIF (so if I wrote "Bro", it finds a funny "Bro" GIF).
5.  It sends the email via Gmail and then updates the Excel sheet to mark that year as "Done" (so it doesn't spam them).

# Tools I Used
* **Python 3** (The main language)
* **Pandas** (To read the Excel file)
* **smtplib** (To send the actual emails)
* **Requests** (To talk to the GIF API)

# How to Try It Yourself
If you want to run this bot for your own friends, here is exactly what you need to do:

**1. Get the code**
Clone this repository to your computer.
*(Make sure to change `YOUR_USERNAME` to your actual GitHub username)*
```bash
git clone [https://github.com/YOUR_USERNAME/birthday-wisher.git](https://github.com/YOUR_USERNAME/birthday-wisher.git)