#  This is is project which scrape with the help of selenium 
#  We are using selenium cause website we are scraping is dynamic 
#  This project is only for educational purpose and testing my coading skills
#  The Website we are scraping is scrapable with the help of selenium . there are no captcha on the website curently


import os
import time
from email.message import EmailMessage
from pathlib import Path
import smtplib

import filetype
import openpyxl
from openpyxl import workbook, load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.chrome.options import Options

chrome_options = Options()
chrome_options.add_argument("--start-maximized")
chrome_options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
chrome_options.add_argument("--disable-blink-features=AutomationControlled")
chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
chrome_options.add_experimental_option('useAutomationExtension', False)

driver = webdriver.Chrome(options=chrome_options)
driver.set_page_load_timeout(60)
driver.implicitly_wait(10)

# Create Excel workbook and add headers
wb = workbook.Workbook()
ws = wb.active
ws.title = "Movies"
ws.append(["Movie Title", "Released Date", "Meta Rating"])

# there are 1231 pages

for x in range(1,1232):
    url = f'https://www.metacritic.com/browse/movie/all/all/all-time/new/?page={x}'

    driver.get(url)

    wait = WebDriverWait(driver , 15)

    try:
       movies_table = wait.until(EC.presence_of_element_located((By.CLASS_NAME, "mb-8")))
       movies = movies_table.find_elements(By.CLASS_NAME, 'mb-8')

       for movie in movies:
        try:
            movie_title = movie.find_element(By.CSS_SELECTOR, 'h3[data-testid="product-title"]').text
        except:
            movie_title = "N/A"
        
        try:
            released_on = movie.find_element(By.CSS_SELECTOR, 'span.mb-1').text
        except:
            released_on = "N/A"
        
        try:
            metarating = movie.find_element(By.CSS_SELECTOR, 'span[class*="c-siteReviewScore"]').text
        except:
            metarating = "N/A"
        
        # Append data to Excel
        ws.append([movie_title, released_on, metarating])
        print(f'Movie Title : {movie_title}')
        print(f'Released on : {released_on}')
        print(f'Metarating : {metarating}')
        print('')

    except:
      pass

# Save workbook after all scraping is complete
wb.save('Movies.xlsx')
print("✅ Data saved to Movies.xlsx")

########

EMAIL_ADDRESS = os.environ.get('EMAIL_USER')
EMAIL_PASSWORD = os.environ.get('EMAIL_PASS')

contacts = ['person1@gmail.com','person2@gmail.com','person3.com','person4@gmail.com']

msg = EmailMessage()
msg['subject'] = 'Hey look at some intresting information in forms of excel sheet '
msg['From'] = EMAIL_ADDRESS
msg['to'] = contacts
msg.set_content(f'Excelsheet \n This email is sent by python code i have sent this code to practice and test my coding skills ')

files = ['Movies.xlsx']
for file in files :
    excel_file = Path(__file__).with_name(file)
    with open (excel_file,'rb') as f :
        file_data =  f.read()
        file_name = excel_file.name
        file_type =filetype.guess(excel_file).extension

        msg.add_attachment(file_data, maintype = 'application', subtype = 'vnd.openxmlformats-officedocument.spreadsheetml.sheet', filename= file_name)


with smtplib.SMTP_SSL('smtp.gmail.com',465) as smtp :
    smtp.login(EMAIL_ADDRESS,EMAIL_PASSWORD)
    smtp.send_message(msg)

for _ in range(1,3):
    time.sleep(3)
    print('Waiting...')

driver.quit()



