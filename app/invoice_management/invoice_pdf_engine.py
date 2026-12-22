
"""
Invoice PDF Engine

Generates one consolidated invoice per payer, with multiple revenue-head
line items. Converts Word templates to PDF, merges individual PDFs,
creates a ZIP archive, and stores invoice files in the dedicated
Invoice Management Google Drive folder.
"""

import os
import re
import copy
import shutil
import zipfile
import subprocess

from pathlib import Path
from decimal import Decimal
from datetime import date, datetime

from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

from pypdf import PdfReader, PdfWriter

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
