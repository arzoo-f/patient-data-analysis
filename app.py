from flask import Flask, request, render_template, send_file, jsonify, session, after_this_request
import pandas as pd
import re
from datetime import datetime
import os
import tempfile
from werkzeug.utils import secure_filename
import time
import threading

app = Flask(__name__)
app.secret_key = 'your-secret-key-here-change-in-production'  # Change this!

# Use /tmp for Render or local temp folder
UPLOAD_FOLDER = '/tmp/uploads' if os.path.exists('/tmp') else 'temp_uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {'xlsx', 'xls'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# ============ AUTO CLEANUP ============
def cleanup_old_files():
    """Delete files older than 24 hours"""
    while True:
        try:
            now = time.time()
            cutoff = now - (24 * 60 * 60)  # 24 hours
            
            for filename in os.listdir(UPLOAD_FOLDER):
                filepath = os.path.join(UPLOAD_FOLDER, filename)
                if os.path.isfile(filepath):
                    file_age = os.path.getmtime(filepath)
                    if file_age < cutoff:
                        os.remove(filepath)
                        print(f"Deleted old file: {filename}")
        except Exception as e:
            print(f"Cleanup error: {e}")
        
        time.sleep(3600)  # Check every hour

# Start cleanup thread
cleanup_thread = threading.Thread(target=cleanup_old_files, daemon=True)
cleanup_thread.start()

# ============ YOUR DATA ANALYSIS FUNCTIONS ============

def ValidateFilePath(file_path):
    """Validate if file exists and is Excel"""
    if not os.path.exists(file_path):
        return False, "File does not exist"
    if not file_path.lower().endswith(('.xlsx', '.xls')):
        return False, "File must be an Excel file (.xlsx or .xls)"
    return True, ""

def ValidateDate(date_str):
    """Validate date format DD/MM/YYYY"""
    try:
        datetime.strptime(date_str, '%d/%m/%Y')
        return True, ""
    except ValueError:
        return False, "Invalid date format. Please use DD/MM/YYYY format."

def ParseAge(age_str):
    """Parse age string and return total months"""
    if pd.isna(age_str) or age_str == '' or str(age_str).strip() == '':
        return 0
    
    age_str = str(age_str).strip()
    
    # Try format like "4 Y, 6 M, 0 D"
    pattern = r'(\d+)\s*Y\s*,\s*(\d+)\s*M\s*,\s*(\d+)\s*D'
    match = re.search(pattern, age_str)
    if match:
        years = int(match.group(1))
        months = int(match.group(2))
        days = int(match.group(3))
        total_months = years * 12 + months + (days / 30)
        return total_months
    
    # Try format like "4Y 6M 0D" (no commas)
    pattern2 = r'(\d+)\s*Y\s*(\d+)\s*M\s*(\d+)\s*D'
    match2 = re.search(pattern2, age_str)
    if match2:
        years = int(match2.group(1))
        months = int(match2.group(2))
        days = int(match2.group(3))
        total_months = years * 12 + months + (days / 30)
        return total_months
    
    # Try just months format like "24 months"
    month_match = re.search(r'(\d+)\s*months?', age_str, re.IGNORECASE)
    if month_match:
        return int(month_match.group(1))
    
    # Try years format like "2 years"
    year_match = re.search(r'(\d+)\s*years?', age_str, re.IGNORECASE)
    if year_match:
        return int(year_match.group(1)) * 12
    
    return 0

def GetAgeGroup(age_months):
    """Determine age group based on months"""
    if age_months < 1:
        return "<1 month"
    elif age_months < 2:
        return "1-2 month"
    elif age_months < 6:
        return "3-5 month"
    elif age_months < 12:
        return "6-12 month"
    elif age_months < 60:
        return "1—4 year"
    elif age_months < 180:
        return "5—14 year"
    elif age_months < 600:
        return "15—49 year"
    else:
        return "50+ year"

def DetermineTimeCategory(visit_date_str):
    """Determine if visit is morning or evening (after 2:30 PM is evening)"""
    if pd.isna(visit_date_str) or visit_date_str == '':
        return None
    
    try:
        parts = str(visit_date_str).split(' - ')
        if len(parts) == 2:
            time_str = parts[1].strip()
            time_obj = datetime.strptime(time_str, '%I:%M %p')
            evening_time = datetime.strptime('02:30 PM', '%I:%M %p')
            if time_obj >= evening_time:
                return "Evening"
            else:
                return "Morning"
    except Exception:
        pass
    
    return None

def ExtractDateFromVisit(visit_date_str):
    """Extract just the date part from Visit Date string"""
    if pd.isna(visit_date_str) or visit_date_str == '':
        return None
    
    try:
        parts = str(visit_date_str).split(' - ')
        if len(parts) >= 1:
            date_part = parts[0].strip()
            return datetime.strptime(date_part, '%d/%b/%Y')
    except Exception:
        pass
    
    return None

def ProcessSheet(df, target_date):
    """Process a sheet and return statistics for the target date"""
    target_date_obj = datetime.strptime(target_date, '%d/%m/%Y')
    
    age_groups = ['<1 month', '1-2 month', '3-5 month', '6-12 month', '1—4 year', '5—14 year', '15—49 year', '50+ year']
    
    age_group_data = {}
    for age_group in age_groups:
        age_group_data[age_group] = {
            'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
            'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
            'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0
        }
    
    clinic_data = {}
    total_patients = male_patients = female_patients = transgender_patients = 0
    follow_up_patients = 0
    morning_male = morning_female = morning_transgender = 0
    evening_male = evening_female = evening_transgender = 0
    
    for index, row in df.iterrows():
        visit_date_str = row.get('Visit Date', '')
        if pd.isna(visit_date_str) or visit_date_str == '':
            continue
        
        visit_date = ExtractDateFromVisit(visit_date_str)
        if visit_date is None:
            continue
        
        if visit_date.date() != target_date_obj.date():
            continue
        
        gender = row.get('Gender', '').strip()
        age_str = row.get('Age', '')
        clinic = row.get('Clinic', '').strip()
        visit_number = row.get('Visit Number', 1)
        
        try:
            if pd.notna(visit_number) and int(visit_number) > 1:
                follow_up_patients += 1
        except:
            pass
        
        time_category = DetermineTimeCategory(visit_date_str)
        if time_category is None:
            continue
        
        total_patients += 1
        age_months = ParseAge(age_str)
        age_group = GetAgeGroup(age_months)
        
        # Update gender counters
        if gender == 'Male':
            male_patients += 1
            if time_category == 'Morning':
                morning_male += 1
            else:
                evening_male += 1
        elif gender == 'Female':
            female_patients += 1
            if time_category == 'Morning':
                morning_female += 1
            else:
                evening_female += 1
        else:
            transgender_patients += 1
            if time_category == 'Morning':
                morning_transgender += 1
            else:
                evening_transgender += 1
        
        # Update age group data
        if age_group in age_group_data:
            age_group_data[age_group]['total'] += 1
            if gender == 'Male':
                age_group_data[age_group]['male'] += 1
                if time_category == 'Morning':
                    age_group_data[age_group]['morning_male'] += 1
                else:
                    age_group_data[age_group]['evening_male'] += 1
            elif gender == 'Female':
                age_group_data[age_group]['female'] += 1
                if time_category == 'Morning':
                    age_group_data[age_group]['morning_female'] += 1
                else:
                    age_group_data[age_group]['evening_female'] += 1
            else:
                age_group_data[age_group]['transgender'] += 1
                if time_category == 'Morning':
                    age_group_data[age_group]['morning_transgender'] += 1
                else:
                    age_group_data[age_group]['evening_transgender'] += 1
        
        # Update clinic data
        if clinic not in clinic_data:
            clinic_data[clinic] = {
                'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
                'follow_up': 0,
                'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
                'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0,
                'age_groups': {}
            }
            for group in age_groups:
                clinic_data[clinic]['age_groups'][group] = {
                    'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
                    'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
                    'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0
                }
        
        clinic_data[clinic]['total'] += 1
        try:
            if pd.notna(visit_number) and int(visit_number) > 1:
                clinic_data[clinic]['follow_up'] += 1
        except:
            pass
        
        if gender == 'Male':
            clinic_data[clinic]['male'] += 1
            if time_category == 'Morning':
                clinic_data[clinic]['morning_male'] += 1
            else:
                clinic_data[clinic]['evening_male'] += 1
        elif gender == 'Female':
            clinic_data[clinic]['female'] += 1
            if time_category == 'Morning':
                clinic_data[clinic]['morning_female'] += 1
            else:
                clinic_data[clinic]['evening_female'] += 1
        else:
            clinic_data[clinic]['transgender'] += 1
            if time_category == 'Morning':
                clinic_data[clinic]['morning_transgender'] += 1
            else:
                clinic_data[clinic]['evening_transgender'] += 1
        
        if age_group in clinic_data[clinic]['age_groups']:
            clinic_data[clinic]['age_groups'][age_group]['total'] += 1
            if gender == 'Male':
                clinic_data[clinic]['age_groups'][age_group]['male'] += 1
                if time_category == 'Morning':
                    clinic_data[clinic]['age_groups'][age_group]['morning_male'] += 1
                else:
                    clinic_data[clinic]['age_groups'][age_group]['evening_male'] += 1
            elif gender == 'Female':
                clinic_data[clinic]['age_groups'][age_group]['female'] += 1
                if time_category == 'Morning':
                    clinic_data[clinic]['age_groups'][age_group]['morning_female'] += 1
                else:
                    clinic_data[clinic]['age_groups'][age_group]['evening_female'] += 1
            else:
                clinic_data[clinic]['age_groups'][age_group]['transgender'] += 1
                if time_category == 'Morning':
                    clinic_data[clinic]['age_groups'][age_group]['morning_transgender'] += 1
                else:
                    clinic_data[clinic]['age_groups'][age_group]['evening_transgender'] += 1
    
    return (total_patients, male_patients, female_patients, transgender_patients, follow_up_patients,
            morning_male, morning_female, morning_transgender, 
            evening_male, evening_female, evening_transgender, 
            age_group_data, clinic_data)

def CreateSummaryDataframe(total_patients, male_patients, female_patients, transgender_patients, 
                            follow_up_patients, morning_male, morning_female, morning_transgender,
                            evening_male, evening_female, evening_transgender, age_group_data):
    """Create the summary DataFrame similar to sample output"""
    age_groups = ['<1 month', '1-2 month', '3-5 month', '6-12 month', '1—4 year', '5—14 year', '15—49 year', '50+ year']
    
    data = []
    total_morning = morning_male + morning_female + morning_transgender
    total_evening = evening_male + evening_female + evening_transgender
    
    for age_group in age_groups:
        if age_group in age_group_data:
            group = age_group_data[age_group]
            row = [
                age_group,
                group['total'],
                group['male'],
                group['female'],
                group['morning_male'],
                group['morning_female'],
                group['evening_male'],
                group['evening_female'],
                group['morning_male'] + group['morning_female'] + group['morning_transgender'],
                group['evening_male'] + group['evening_female'] + group['evening_transgender']
            ]
        else:
            row = [age_group, 0, 0, 0, 0, 0, 0, 0, 0, 0]
        data.append(row)
    
    # Add Total row
    total_row = [
        'Total',
        total_patients,
        male_patients,
        female_patients,
        morning_male,
        morning_female,
        evening_male,
        evening_female,
        total_morning,
        total_evening
    ]
    data.append(total_row)
    
    columns = ['Age_Group', 'Total_Patients', 'Male_Patients', 'Female_Patients', 
               'Male_Morning_Patients', 'Female_Morning_Patients', 'Male_Evening_Patients', 
               'Female_Evening_Patients', 'Total_Morning_Patients', 'Total_Evening_Patients']
    
    df = pd.DataFrame(data, columns=columns)
    
    # Add summary table
    total_patients_incl_evening = total_patients + total_evening
    
    summary_data = [
        ['', '', '', '', '', '', '', '', '', ''],
        ['Summary Table', '', '', '', '', '', '', '', '', ''],
        ['Category', 'Value', '', '', '', '', '', '', '', ''],
        ['Total_Patients', total_patients, '', '', '', '', '', '', '', ''],
        ['Male_Patients', male_patients, '', '', '', '', '', '', '', ''],
        ['Female_Patients', female_patients, '', '', '', '', '', '', '', ''],
        ['Total_Morning_Patients', total_morning, '', '', '', '', '', '', '', ''],
        ['Total_Evening_Patients', total_evening, '', '', '', '', '', '', '', ''],
        ['Male_Morning_Patients', morning_male, '', '', '', '', '', '', '', ''],
        ['Female_Morning_Patients', morning_female, '', '', '', '', '', '', '', ''],
        ['Male_Evening_Patients', evening_male, '', '', '', '', '', '', '', ''],
        ['Female_Evening_Patients', evening_female, '', '', '', '', '', '', '', ''],
        ['Transgender_Patients', transgender_patients, '', '', '', '', '', '', '', ''],
        ['Follow_up_Patients', follow_up_patients, '', '', '', '', '', '', '', ''],
        ['Grand_Total_(incl._evening)', total_patients_incl_evening, '', '', '', '', '', '', '', '']
    ]
    
    summary_df = pd.DataFrame(summary_data)
    combined_df = pd.concat([df, summary_df], ignore_index=True)
    
    return combined_df

def ProcessExcelFile(file_path, target_date):
    """Main processing function - called from Flask route"""
    # Read all sheets
    xl = pd.ExcelFile(file_path)
    sheet_names = xl.sheet_names
    
    age_groups = ['<1 month', '1-2 month', '3-5 month', '6-12 month', '1—4 year', '5—14 year', '15—49 year', '50+ year']
    
    all_age_group_data = {}
    for age_group in age_groups:
        all_age_group_data[age_group] = {
            'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
            'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
            'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0
        }
    
    all_clinic_data = {}
    all_total_patients = all_male_patients = all_female_patients = 0
    all_transgender_patients = all_follow_up_patients = 0
    all_morning_male = all_morning_female = all_morning_transgender = 0
    all_evening_male = all_evening_female = all_evening_transgender = 0
    
    # Process each sheet
    for sheet_name in sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        if len(df.columns) < 1:
            continue
        
        (total, male, female, transgender, follow_up,
         morn_male, morn_fem, morn_trans, 
         eve_male, eve_fem, eve_trans,
         age_data, clinic_data) = ProcessSheet(df, target_date)
        
        all_total_patients += total
        all_male_patients += male
        all_female_patients += female
        all_transgender_patients += transgender
        all_follow_up_patients += follow_up
        all_morning_male += morn_male
        all_morning_female += morn_fem
        all_morning_transgender += morn_trans
        all_evening_male += eve_male
        all_evening_female += eve_fem
        all_evening_transgender += eve_trans
        
        for age_group in age_groups:
            if age_group in age_data:
                all_age_group_data[age_group]['total'] += age_data[age_group]['total']
                all_age_group_data[age_group]['male'] += age_data[age_group]['male']
                all_age_group_data[age_group]['female'] += age_data[age_group]['female']
                all_age_group_data[age_group]['transgender'] += age_data[age_group]['transgender']
                all_age_group_data[age_group]['morning_male'] += age_data[age_group]['morning_male']
                all_age_group_data[age_group]['morning_female'] += age_data[age_group]['morning_female']
                all_age_group_data[age_group]['morning_transgender'] += age_data[age_group]['morning_transgender']
                all_age_group_data[age_group]['evening_male'] += age_data[age_group]['evening_male']
                all_age_group_data[age_group]['evening_female'] += age_data[age_group]['evening_female']
                all_age_group_data[age_group]['evening_transgender'] += age_data[age_group]['evening_transgender']
        
        for clinic, data in clinic_data.items():
            if clinic not in all_clinic_data:
                all_clinic_data[clinic] = {
                    'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
                    'follow_up': 0,
                    'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
                    'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0,
                    'age_groups': {}
                }
                for age_group in age_groups:
                    all_clinic_data[clinic]['age_groups'][age_group] = {
                        'total': 0, 'male': 0, 'female': 0, 'transgender': 0,
                        'morning_male': 0, 'morning_female': 0, 'morning_transgender': 0,
                        'evening_male': 0, 'evening_female': 0, 'evening_transgender': 0
                    }
            
            all_clinic_data[clinic]['total'] += data['total']
            all_clinic_data[clinic]['male'] += data['male']
            all_clinic_data[clinic]['female'] += data['female']
            all_clinic_data[clinic]['transgender'] += data['transgender']
            all_clinic_data[clinic]['follow_up'] += data['follow_up']
            all_clinic_data[clinic]['morning_male'] += data['morning_male']
            all_clinic_data[clinic]['morning_female'] += data['morning_female']
            all_clinic_data[clinic]['morning_transgender'] += data['morning_transgender']
            all_clinic_data[clinic]['evening_male'] += data['evening_male']
            all_clinic_data[clinic]['evening_female'] += data['evening_female']
            all_clinic_data[clinic]['evening_transgender'] += data['evening_transgender']
            
            for age_group in age_groups:
                if age_group in data['age_groups']:
                    all_clinic_data[clinic]['age_groups'][age_group]['total'] += data['age_groups'][age_group]['total']
                    all_clinic_data[clinic]['age_groups'][age_group]['male'] += data['age_groups'][age_group]['male']
                    all_clinic_data[clinic]['age_groups'][age_group]['female'] += data['age_groups'][age_group]['female']
                    all_clinic_data[clinic]['age_groups'][age_group]['transgender'] += data['age_groups'][age_group]['transgender']
                    all_clinic_data[clinic]['age_groups'][age_group]['morning_male'] += data['age_groups'][age_group]['morning_male']
                    all_clinic_data[clinic]['age_groups'][age_group]['morning_female'] += data['age_groups'][age_group]['morning_female']
                    all_clinic_data[clinic]['age_groups'][age_group]['morning_transgender'] += data['age_groups'][age_group]['morning_transgender']
                    all_clinic_data[clinic]['age_groups'][age_group]['evening_male'] += data['age_groups'][age_group]['evening_male']
                    all_clinic_data[clinic]['age_groups'][age_group]['evening_female'] += data['age_groups'][age_group]['evening_female']
                    all_clinic_data[clinic]['age_groups'][age_group]['evening_transgender'] += data['age_groups'][age_group]['evening_transgender']
    
    # Create output file
    output_filename = f"analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        total_df = CreateSummaryDataframe(
            all_total_patients, all_male_patients, all_female_patients, all_transgender_patients,
            all_follow_up_patients,
            all_morning_male, all_morning_female, all_morning_transgender,
            all_evening_male, all_evening_female, all_evening_transgender,
            all_age_group_data
        )
        total_df.to_excel(writer, sheet_name='TotalData', index=False, header=True)
        
        sorted_clinics = sorted(all_clinic_data.keys())
        if 'Filter clinic' in sorted_clinics:
            sorted_clinics.remove('Filter clinic')
            sorted_clinics = ['Filter clinic'] + sorted_clinics
        
        for clinic in sorted_clinics:
            data = all_clinic_data[clinic]
            sheet_name = clinic.replace(' ', '_').replace('/', '_').replace('(', '').replace(')', '')[:31]
            
            df = CreateSummaryDataframe(
                data['total'], data['male'], data['female'], data['transgender'],
                data['follow_up'],
                data['morning_male'], data['morning_female'], data['morning_transgender'],
                data['evening_male'], data['evening_female'], data['evening_transgender'],
                data['age_groups']
            )
            df.to_excel(writer, sheet_name=sheet_name, index=False, header=True)
    
    return output_path, {
        'total_patients': all_total_patients,
        'follow_up': all_follow_up_patients,
        'transgender': all_transgender_patients,
        'clinics': sorted_clinics,
        'date': target_date
    }

# ============ FLASK ROUTES ============

@app.route('/')
def index():
    return render_template('upload.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return render_template('upload.html', error='No file uploaded')
    
    file = request.files['file']
    if file.filename == '':
        return render_template('upload.html', error='No file selected')
    
    if not allowed_file(file.filename):
        return render_template('upload.html', error='Please upload an Excel file (.xlsx or .xls)')
    
    date_str = request.form.get('date', '').strip()
    if not date_str:
        return render_template('upload.html', error='Please enter a date')
    
    valid, error_msg = ValidateDate(date_str)
    if not valid:
        return render_template('upload.html', error=error_msg)
    
    try:
        # Save uploaded file
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        unique_filename = f"{timestamp}_{filename}"
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
        file.save(file_path)
        
        # Process the file
        output_path, stats = ProcessExcelFile(file_path, date_str)
        
        # Clean up input file (optional)
        try:
            os.remove(file_path)
        except:
            pass
        
        return render_template('result.html', 
                             stats=stats,
                             download_filename=os.path.basename(output_path))
    
    except Exception as e:
        return render_template('upload.html', error=f'Error processing file: {str(e)}')

@app.route('/download/<filename>')
def download_file(filename):
    """Download the analysis result"""
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    
    if not os.path.exists(file_path):
        return jsonify({'error': 'File not found or expired'}), 404
    
    @after_this_request
    def remove_file_after_download(response):
        # Optionally delete after download (uncomment if you want immediate cleanup)
        # try:
        #     os.remove(file_path)
        # except:
        #     pass
        return response
    
    return send_file(file_path, as_attachment=True, download_name=filename)

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))