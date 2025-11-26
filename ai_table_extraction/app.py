from flask import Flask, request, jsonify, render_template
import pytesseract
from pytesseract import Output
import cv2
import numpy as np
import pandas as pd
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter
import logging
import time
import re

app = Flask(__name__)

logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    uploads_folder = 'uploads'
    for f in os.listdir(uploads_folder):
        os.remove(os.path.join(uploads_folder, f))

    unique_filename = f"{int(time.time())}_{file.filename}"
    filepath = os.path.join(uploads_folder, unique_filename)
    file.save(filepath)

    logging.debug(f"Processing file: {filepath}")

    try:
        # Read image
        image = cv2.imread(filepath)
        
        # Convert to grayscale
        gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
        
        # Improve contrast
        gray = cv2.convertScaleAbs(gray, alpha=1.5, beta=0)
        
        # Denoise
        gray = cv2.fastNlMeansDenoising(gray, None, 10, 7, 21)
        
        # Threshold
        gray = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]

        # Get detailed OCR data with positioning
        custom_config = r'--psm 6 --oem 3'
        ocr_data = pytesseract.image_to_data(gray, lang='kor+eng', config=custom_config, output_type=Output.DICT)
        
        # Also get full text for logging
        full_text = pytesseract.image_to_string(gray, lang='kor+eng', config=custom_config)
        logging.debug(f"=== FULL TEXT ===\n{full_text}\n================")

        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "OCR Output"

        # Parse OCR data and group by lines
        n_boxes = len(ocr_data['text'])
        
        # Create a dictionary to store lines
        line_dict = {}
        
        for i in range(n_boxes):
            text = ocr_data['text'][i].strip()
            conf = int(ocr_data['conf'][i])
            
            # Only process high-confidence text
            if conf > 30 and text:
                top = ocr_data['top'][i]
                left = ocr_data['left'][i]
                
                # Group by line (within 15 pixels vertically)
                line_key = round(top / 15)
                
                if line_key not in line_dict:
                    line_dict[line_key] = []
                
                line_dict[line_key].append({
                    'left': left,
                    'text': text
                })
        
        # Sort lines vertically
        sorted_lines = sorted(line_dict.items())
        
        # Write to Excel with proper column structure
        excel_row = 1
        
        for line_key, words in sorted_lines:
            # Sort words horizontally within the line
            words.sort(key=lambda x: x['left'])
            
            # Combine words into a single line
            line_text = ' '.join([w['text'] for w in words])
            
            # Detect if this is a potential table row (has multiple distinct columns)
            column_positions = []
            prev_left = 0
            
            for word in words:
                # If gap is large (>100px), it's likely a new column
                if word['left'] - prev_left > 100 and len(column_positions) > 0:
                    column_positions.append(word)
                elif len(column_positions) == 0:
                    column_positions.append(word)
                else:
                    # Append to last column
                    column_positions[-1]['text'] += ' ' + word['text']
                
                prev_left = word['left'] + len(word['text']) * 10
            
            # Write to Excel
            if len(column_positions) > 1:
                # Multiple columns detected
                for col_idx, col_data in enumerate(column_positions, start=1):
                    cell = ws.cell(row=excel_row, column=col_idx, value=col_data['text'])
                    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                    cell.font = Font(name='Arial', size=11)
                    cell.border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
            else:
                # Single column - check for key:value pattern
                if ':' in line_text and not line_text.startswith(':'):
                    parts = line_text.split(':', 1)
                    
                    # Key in column A
                    key_cell = ws.cell(row=excel_row, column=1, value=parts[0].strip())
                    key_cell.font = Font(name='Arial', size=11, bold=True)
                    key_cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
                    
                    # Value in column B
                    if len(parts) > 1:
                        value_cell = ws.cell(row=excel_row, column=2, value=parts[1].strip())
                        value_cell.font = Font(name='Arial', size=11)
                    
                    # Apply borders
                    for col in [1, 2]:
                        ws.cell(row=excel_row, column=col).border = Border(
                            left=Side(style='thin'),
                            right=Side(style='thin'),
                            top=Side(style='thin'),
                            bottom=Side(style='thin')
                        )
                        ws.cell(row=excel_row, column=col).alignment = Alignment(
                            horizontal='left', vertical='top', wrap_text=True
                        )
                else:
                    # Regular line spanning columns
                    cell = ws.cell(row=excel_row, column=1, value=line_text)
                    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                    cell.font = Font(name='Arial', size=11)
                    
                    # Make headers bold and gray
                    if line_text.isupper() or len(line_text) < 30:
                        cell.font = Font(name='Arial', size=11, bold=True)
                        cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
                    
                    cell.border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
            
            excel_row += 1

        # Set column widths
        for col in range(1, 10):
            ws.column_dimensions[get_column_letter(col)].width = 25

        # Auto-adjust first two columns
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 50

        # Save workbook
        output_filename = f"{os.path.splitext(unique_filename)[0]}.xlsx"
        output_path = os.path.join('outputs', output_filename)
        wb.save(output_path)

        logging.debug(f"Excel file saved to: {output_path}")

        return jsonify({
            'message': 'File processed successfully',
            'output': output_path,
            'rows_created': excel_row - 1
        }), 200

    except Exception as e:
        logging.error(f"Error processing file {filepath}: {e}")
        import traceback
        logging.error(traceback.format_exc())
        return jsonify({'error': f"An error occurred: {str(e)}"}), 500

if __name__ == '__main__':
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    if not os.path.exists('outputs'):
        os.makedirs('outputs')
    app.run(debug=True)