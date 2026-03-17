from flask import Flask, request, jsonify
from flask_cors import CORS
import pandas as pd
import os
from datetime import datetime

app = Flask(__name__)
# Enable CORS so the HTML file can send requests to this server from anywhere
CORS(app)

EXCEL_FILE = 'registrations.xlsx'

@app.route('/submit', methods=['POST'])
def submit():
    try:
        data = request.json
        
        # Mapping the received JSON properties to Excel columns
        new_row = {
            'Timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'Full Name': data.get('fullName', ''),
            'Email': data.get('email', ''),
            'Phone': data.get('phone', ''),
            'Date of Birth': data.get('dob', ''),
            'Gender': data.get('gender', ''),
            'City': data.get('city', ''),
            'Year/Level': data.get('year', ''),
            'Ministry Interest': data.get('ministry', ''),
            'Prayer Request': data.get('prayer', '')
        }
        
        df_new = pd.DataFrame([new_row])
        
        if os.path.exists(EXCEL_FILE):
            # Append if the file exists
            try:
                with pd.ExcelWriter(EXCEL_FILE, mode='a', if_sheet_exists='overlay', engine='openpyxl') as writer:
                    df_existing = pd.read_excel(EXCEL_FILE)
                    startrow = len(df_existing) + 1
                    df_new.to_excel(writer, index=False, header=False, startrow=startrow)
            except Exception as e:
                # Fallback if engine fails or file is empty
                df_existing = pd.read_excel(EXCEL_FILE)
                df_combined = pd.concat([df_existing, df_new], ignore_index=True)
                df_combined.to_excel(EXCEL_FILE, index=False)
        else:
            # Create a brand new Excel sheet if it doesn't exist yet
            columns = ['Timestamp', 'Full Name', 'Email', 'Phone', 'Date of Birth', 'Gender', 'City', 'Year/Level', 'Ministry Interest', 'Prayer Request']
            df_new.to_excel(EXCEL_FILE, index=False, columns=columns)
            
        print(f"New registration saved for: {data.get('fullName')}")
        return jsonify({"status": "success", "message": "Successfully saved to Excel!"})
        
    except Exception as e:
        print("Error saving to Excel:", e)
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == '__main__':
    print("==================================================")
    print("Hope For Life Ministry - Registration Server")
    print(f"Data will be saved to: {os.path.abspath(EXCEL_FILE)}")
    print("==================================================")
    app.run(debug=True, port=5000)
