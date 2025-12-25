import pandas as pd
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from Course import Course

# Web-scrapes WLU Academic Calendar pages
class PageScrape:
    # Scrapes course pages into Course objects
    @staticmethod
    def coursepage(url):
        driver = webdriver.Firefox()
        driver.get(url)
        headers = driver.find_elements(By.TAG_NAME, "h1")

        elements = headers[1].text.split("\n")
        code = str(elements[0])
        name = str(elements[1])
        value = str(elements[2])

        paragraphs = driver.find_elements(By.TAG_NAME, "p")
        description = ""
        if len(paragraphs) > 0:
            if str(paragraphs[0].text) != "":
                description = str(paragraphs[0].text)
            elif len(paragraphs) > 1 and paragraphs[1].text != "":
                description = str(paragraphs[1].text)

        p_courses = None
        e_courses = None

        paragraphs = driver.find_elements(By.TAG_NAME, "dl")
        if len(paragraphs) > 0:
            paragraph_split = paragraphs[0].text.split("\n")
            try:
                p_index = paragraph_split.index("Prerequisites")
                p_courses = paragraph_split[p_index + 1]
            except ValueError:
                pass
            try:
                e_index = paragraph_split.index("Exclusions")
                e_courses = paragraph_split[e_index + 1]
            except ValueError:
                pass

        course = Course(code, value, name, description, p_courses, e_courses)
        driver.close()
        return course

    # Scrapes program-courselist pages into Excel files
    @staticmethod
    def programpage(url, prefixes):
        courselist = []

        driver = webdriver.Firefox()
        driver.get(url)

        header = str(driver.find_elements(By.TAG_NAME, "h1")[1].text)
        header = header.replace("/", "_")

        for prefix in prefixes:
            texts = driver.find_elements(By.PARTIAL_LINK_TEXT, prefix)

            for text in texts:
                link = text.get_attribute("href")
                pretext = text.get_attribute("text")
                if link != url and (pretext[2:-1].isnumeric() or pretext[4:-1].isnumeric()):
                    course_data = PageScrape.coursepage(link)
                    courselist.append(course_data)
                    print(course_data.code + ": Complete")

        driver.close()

        final_data = {"Code": [],
                      "Name": [],
                      "Value": [],
                      "Description": [],
                      "Prerequisites": [],
                      "Exclusions": []}

        for item in courselist:
            final_data["Code"].append(item.code)
            final_data["Name"].append(item.name)
            final_data["Value"].append(item.value)
            final_data["Description"].append(item.description)
            final_data["Prerequisites"].append(item.prerequisites)
            final_data["Exclusions"].append(item.exclusions)

        df = pd.DataFrame(final_data)
        df.to_excel("Excel_Files/" + header + ".xlsx", index=False, sheet_name=header)
        print(header + ".xlsx Created" )
        return courselist

    # Scrapes a portion of the Academic Calendar's course data into Excel files
    @staticmethod
    def full_course_scrape():
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3124&s=1152&y=92",["AS"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/program.php?cal=1&d=3101&p=7050&s=1151&y=92",["AR", "HI", "RE", "PP"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3118&s=1152&y=92",["CP"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3114&s=1152&y=92", ["PC"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3155&s=1154&y=92",["BU", "ENTR"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3158&s=1154&y=92",["MB"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3159&s=1154&y=92",["COOP"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3156&s=1154&y=92",["EC"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3162&s=1155&y=92", ["MU"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3077&s=1151&y=92",["CS"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3183&s=1165&y=92",["CC"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3131&s=1152&y=92",["DATA"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3079&s=1151&y=92",["EN"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3130&s=1152&y=92",["ENVX"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3080&s=1151&y=92",["FS"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=2032&s=931&y=79",["GL"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3192&s=1165&y=92",["ISHS", "UNDC"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3127&s=1152&y=92",["HE", "HN"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3084&s=1151&y=92",["HI"])
        PageScrape.programpage("https://academic-calendar.wlu.ca/department.php?cal=1&d=3119&s=1152&y=92",["KP"])
        return

    # Merges Excel files in "Excel_Files" folder
    @staticmethod
    def file_merge():
        files = []

        for file_item in os.listdir("Excel_Files"):
            files.append("Excel_Files/" + file_item)

        writer = pd.ExcelWriter("WLU_Courses.xlsx")

        for file in files:
            df = pd.read_excel(file)
            df.to_excel(writer, sheet_name=file[12:-5], index=False)

        writer.close()

# PageScrape.full_course_scrape()
# PageScrape.file_merge()