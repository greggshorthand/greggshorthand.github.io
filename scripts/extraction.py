#!/usr/bin/env python3

from bs4 import BeautifulSoup
import os


def extract_content(filename):
    with open(filename) as f:
        soup = BeautifulSoup(f, "html.parser")

    # The content is in the middle <td> (2nd column of main table)
    # It's the td with bgcolor="#FFFFFF"
    content_td = soup.find("td", {"bgcolor": "#FFFFFF"})

    title = soup.find("title").text

    return f"<html><body><h1>{title}</h1>{content_td}</body></html>"


# Process all unit files
units = sorted([f for f in os.listdir("..") if f.startswith("anunit")])
with open("../combined.html", "w") as out:
    out.write("<html><body>")
    for unit in units:
        out.write(extract_content(unit))
    out.write("</body></html>")
