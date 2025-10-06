from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
import re
from datetime import datetime
import os
import io
from typing import Dict, List

app = Flask(__name__)

class WhatsAppSiteParser:
    def __init__(self, excel_file_path: str = "site_data.xlsx"):
        self.excel_file_path = excel_file_path
        self.initialize_excel_file()
    
    def initialize_excel_file(self):
        """Create Excel file with proper columns if it doesn't exist"""
        columns = [
            'Site ID', 'Site Name', 'Zone', 'Subcontractor', 'Office', 
            'Task Subcategory', 'Cluster', 'WFM Account', 'PM Planned Date', 
            'Perform Date', 'Quarter Planned Date', 'Autumn Prep Performed', 
            'Quarter Performed Date', 'Deviation', 'Power Configuration', 
            'Comment', 'PMI%', 'Needs to Improve PMI', 'last 100% PMI Needs', 
            'Acceptance', 'PM Snags (Quality)', 'Site comments and issues', 
            'NEC Readings', 'NEC updated(Mihad)', 'DG 1 HR', 
            'DG 1 last HR oil change', 'DG 1 HRs DEF', 'Oil Q for DG 1', 
            'Oil Filter for DG 1', 'Fuel Filter for DG 1', 'Air Filter for DG 1', 
            'DG 2 HR', 'DG 2 last HR oil change', 'DG 2 HRs DEF', 
            'Oil Q for DG 2', 'Oil Filter for DG 2', 'Fuel Filter for DG 2', 
            'Air Filter for DG 2', 'fuel', 'Team Leader', 'whatsappNo',
            'Extraction Date', 'Source'
        ]
        
        if not os.path.exists(self.excel_file_path):
            df = pd.DataFrame(columns=columns)
            df.to_excel(self.excel_file_path, index=False)
    
    def parse_message(self, message_text: str) -> List[Dict]:
        """Parse WhatsApp message and extract multiple sites"""
        sites = []
        
        # Split message by site blocks
        site_blocks = re.split(r'(?=Site Name\s*:)', message_text, flags=re.IGNORECASE)
        
        for block in site_blocks:
            block = block.strip()
            if not block or len(block) < 20:
                continue
                
            site_data = self.parse_single_site(block)
            if site_data['Site Name'] or site_data['Site ID']:
                site_data['Source'] = 'web_app'
                sites.append(site_data)
        
        return sites
    
    def parse_single_site(self, text_block: str) -> Dict:
        """Parse a single site block"""
        data = self.initialize_data_template()
        
        self.extract_basic_info(text_block, data)
        self.extract_power_info(text_block, data)
        self.extract_maintenance_info(text_block, data)
        self.extract_comments_and_pmi(text_block, data)
        self.extract_team_and_date_info(text_block, data)
        
        data['Extraction Date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        return data
    
    def initialize_data_template(self) -> Dict:
        return {key: '' for key in [
            'Site ID', 'Site Name', 'Zone', 'Subcontractor', 'Office', 
            'Task Subcategory', 'Cluster', 'WFM Account', 'PM Planned Date', 
            'Perform Date', 'Quarter Planned Date', 'Autumn Prep Performed', 
            'Quarter Performed Date', 'Deviation', 'Power Configuration', 
            'Comment', 'PMI%', 'Needs to Improve PMI', 'last 100% PMI Needs', 
            'Acceptance', 'PM Snags (Quality)', 'Site comments and issues', 
            'NEC Readings', 'NEC updated(Mihad)', 'DG 1 HR', 
            'DG 1 last HR oil change', 'DG 1 HRs DEF', 'Oil Q for DG 1', 
            'Oil Filter for DG 1', 'Fuel Filter for DG 1', 'Air Filter for DG 1', 
            'DG 2 HR', 'DG 2 last HR oil change', 'DG 2 HRs DEF', 
            'Oil Q for DG 2', 'Oil Filter for DG 2', 'Fuel Filter for DG 2', 
            'Air Filter for DG 2', 'fuel', 'Team Leader', 'whatsappNo',
            'Extraction Date', 'Source'
        ]}
    
    def extract_basic_info(self, text: str, data: Dict):
        site_name_match = re.search(r'Site Name\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if site_name_match:
            data['Site Name'] = site_name_match.group(1).strip()
        
        site_id_match = re.search(r'Site ID\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if site_id_match:
            data['Site ID'] = site_id_match.group(1).strip()
            zone_match = re.match(r'^([A-Z]{3})', data['Site ID'])
            if zone_match:
                data['Zone'] = zone_match.group(1)
        
        data['Subcontractor'] = 'OWS'
        data['Task Subcategory'] = 'PM'
    
    def extract_power_info(self, text: str, data: Dict):
        power_config_match = re.search(r'Power config\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if power_config_match:
            data['Power Configuration'] = power_config_match.group(1).strip()
    
    def extract_maintenance_info(self, text: str, data: Dict):
        dg_hr_match = re.search(r'DG HR\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if dg_hr_match:
            data['DG 1 HR'] = re.sub(r'[^0-9]', '', dg_hr_match.group(1))
        
        oil_change_match = re.search(r'Last Oil Chenge\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if not oil_change_match:
            oil_change_match = re.search(r'Last Oil Change\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if oil_change_match:
            data['DG 1 last HR oil change'] = re.sub(r'[^0-9]', '', oil_change_match.group(1))
        
        if data['DG 1 HR'] and data['DG 1 last HR oil change']:
            try:
                current_hr = int(data['DG 1 HR'])
                last_oil = int(data['DG 1 last HR oil change'])
                data['DG 1 HRs DEF'] = str(current_hr - last_oil)
            except ValueError:
                data['DG 1 HRs DEF'] = ''
        
        fuel_match = re.search(r'Fuel\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if fuel_match:
            data['fuel'] = re.sub(r'[^0-9]', '', fuel_match.group(1))
        
        nec_match = re.search(r'NEC\s*:\s*([^\n\r]*)', text, re.IGNORECASE)
        if nec_match:
            nec_value = nec_match.group(1).strip()
            data['NEC Readings'] = nec_value
            data['NEC updated(Mihad)'] = 'Yes' if nec_value and nec_value != 'NA' else 'No'
    
    def extract_comments_and_pmi(self, text: str, data: Dict):
        comments_match = re.search(r'COMMENTS\s*:\s*(.*?)(?=\s*(?:PMI|By OWS|$))', text, re.IGNORECASE | re.DOTALL)
        if not comments_match:
            comments_match = re.search(r'Comments\s*:\s*(.*?)(?=\s*(?:PMI|By OWS|$))', text, re.IGNORECASE | re.DOTALL)
        
        if comments_match:
            comments_text = comments_match.group(1).strip()
            data['Comment'] = comments_text
            data['Site comments and issues'] = comments_text
            self.analyze_comments_for_issues(comments_text, data)
        
        pmi_match = re.search(r'PMI\s*:?\s*(\d+)', text, re.IGNORECASE)
        if pmi_match:
            data['PMI%'] = pmi_match.group(1).strip()
            try:
                pmi_value = int(data['PMI%'])
                data['Needs to Improve PMI'] = 'Yes' if pmi_value < 95 else 'No'
                data['last 100% PMI Needs'] = 'Yes' if pmi_value < 100 else 'No'
                has_issues = bool(data.get('PM Snags (Quality)', ''))
                data['Acceptance'] = 'Accepted' if pmi_value >= 90 and not has_issues else 'Needs Review'
            except ValueError:
                pass
    
    def analyze_comments_for_issues(self, comments: str, data: Dict):
        issues = []
        if 'door' in comments.lower() and 'repair' in comments.lower():
            issues.append('Door Repair')
        if 'gravel' in comments.lower():
            issues.append('Need Gravel')
        if 'fence' in comments.lower() and 'civil' in comments.lower():
            issues.append('Fence Repair')
        if 'fuel sensor' in comments.lower():
            issues.append('Fuel Sensor')
        if 'ac cable' in comments.lower():
            issues.append('AC Cable')
        if 'exhaust pipe' in comments.lower():
            issues.append('Exhaust Pipe')
        if 'connection' in comments.lower() and 'howizer' in comments.lower():
            issues.append('DG Connection')
        if 'civil work' in comments.lower():
            issues.append('Civil Work')
        
        if issues:
            data['PM Snags (Quality)'] = ', '.join(issues)
    
    def extract_team_and_date_info(self, text: str, data: Dict):
        team_match = re.search(r'^([A-Za-z\s]+)Team', text, re.IGNORECASE | re.MULTILINE)
        if team_match:
            data['Team Leader'] = team_match.group(1).strip()
        
        date_match = re.search(r'Done Today\s*([0-9\s/]+)', text, re.IGNORECASE)
        if date_match:
            date_str = self.parse_date(date_match.group(1).strip())
            if date_str:
                data['Perform Date'] = date_str
                data['Quarter Performed Date'] = self.get_quarter_from_date(date_str)
        
        if not data['Perform Date']:
            current_date = datetime.now().strftime('%m/%d/%Y')
            data['Perform Date'] = current_date
            data['Quarter Performed Date'] = self.get_quarter_from_date(current_date)
    
    def parse_date(self, date_str: str) -> str:
        try:
            clean_date = re.sub(r'\s', '', date_str)
            parts = clean_date.split('/')
            if len(parts) == 3:
                month = parts[0].zfill(2)
                day = parts[1].zfill(2)
                year = '20' + parts[2] if len(parts[2]) == 2 else parts[2]
                return f"{month}/{day}/{year}"
        except:
            pass
        return date_str
    
    def get_quarter_from_date(self, date_str: str) -> str:
        try:
            if '/' in date_str:
                month = int(date_str.split('/')[0])
                if 1 <= month <= 3: return 'Q1'
                elif 4 <= month <= 6: return 'Q2'
                elif 7 <= month <= 9: return 'Q3'
                else: return 'Q4'
        except:
            return ''
    
    def save_to_excel(self, sites_data: List[Dict]):
        try:
            if os.path.exists(self.excel_file_path):
                existing_df = pd.read_excel(self.excel_file_path)
            else:
                existing_df = pd.DataFrame()
            
            new_df = pd.DataFrame(sites_data)
            
            if not existing_df.empty:
                combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            else:
                combined_df = new_df
            
            combined_df.to_excel(self.excel_file_path, index=False)
            return True, len(sites_data)
        except Exception as e:
            return False, str(e)
    
    def get_stats(self):
        try:
            df = pd.read_excel(self.excel_file_path)
            return {
                'total_sites': len(df),
                'last_update': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            }
        except:
            return {'total_sites': 0, 'last_update': 'Never'}
    
    def get_excel_data(self):
        try:
            df = pd.read_excel(self.excel_file_path)
            output = io.BytesIO()
            df.to_excel(output, index=False)
            output.seek(0)
            return output.getvalue()
        except:
            return None

# Initialize parser
parser = WhatsAppSiteParser()

# HTML Template
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>WhatsApp Site Parser</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; padding: 20px; }
        .container { max-width: 1000px; margin: 0 auto; background: white; border-radius: 15px; box-shadow: 0 20px 40px rgba(0,0,0,0.1); overflow: hidden; }
        header { background: linear-gradient(135deg, #25D366, #128C7E); color: white; padding: 30px; text-align: center; }
        header h1 { font-size: 2.5em; margin-bottom: 10px; }
        .stats { display: flex; justify-content: center; gap: 30px; padding: 20px; background: #f8f9fa; }
        .stat-card { text-align: center; padding: 15px 25px; background: white; border-radius: 10px; box-shadow: 0 5px 15px rgba(0,0,0,0.1); }
        .stat-number { font-size: 2em; font-weight: bold; color: #25D366; }
        .content { padding: 30px; }
        textarea { width: 100%; height: 300px; padding: 15px; border: 2px solid #e1e5e9; border-radius: 10px; font-family: monospace; margin: 10px 0; resize: vertical; }
        textarea:focus { outline: none; border-color: #25D366; }
        button { padding: 12px 25px; background: #25D366; color: white; border: none; border-radius: 8px; cursor: pointer; font-size: 1em; font-weight: bold; margin: 5px; }
        button:hover { background: #128C7E; }
        .download-btn { background: #4285F4; }
        .download-btn:hover { background: #3367D6; }
        .result { margin: 20px 0; padding: 15px; border-radius: 8px; }
        .success { background: #d4edda; color: #155724; border: 1px solid #c3e6cb; }
        .error { background: #f8d7da; color: #721c24; border: 1px solid #f5c6cb; }
        .instructions { background: #f8f9fa; padding: 20px; border-radius: 8px; margin: 20px 0; }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>📱 WhatsApp Site Parser</h1>
            <p>Automatically extract and organize site data from WhatsApp messages</p>
        </header>
        
        <div class="stats">
            <div class="stat-card">
                <h3>Total Sites</h3>
                <div class="stat-number" id="total-sites">0</div>
            </div>
            <div class="stat-card">
                <h3>Last Update</h3>
                <div class="stat-number" id="last-update">Never</div>
            </div>
        </div>
        
        <div class="content">
            <div class="input-section">
                <h3>Paste WhatsApp Message:</h3>
                <textarea id="message-input" placeholder="Paste your WhatsApp message here...

Example:
Site Name : KTMEB1
Site ID : RDE0048
Power config : Solar + Genset
DG HR : 5724
Last Oil Change : 5675
Fuel : 1750
COMMENTS : Site issues here...
PMI: 94%
By OWS"></textarea>
                <button onclick="processMessage()" id="process-btn">Process Message</button>
                <button onclick="downloadExcel()" class="download-btn">Download Excel</button>
            </div>
            
            <div id="result"></div>
            
            <div class="instructions">
                <h3>📋 How to Use:</h3>
                <ol>
                    <li>Paste WhatsApp messages in the text area</li>
                    <li>Click "Process Message" to extract site data</li>
                    <li>Download the Excel file with all organized data</li>
                    <li>Multiple sites in one message are automatically detected</li>
                </ol>
            </div>
        </div>
    </div>

    <script>
        async function processMessage() {
            const message = document.getElementById('message-input').value;
            const btn = document.getElementById('process-btn');
            const resultDiv = document.getElementById('result');
            
            if (!message) {
                resultDiv.innerHTML = '<div class="error">Please paste a message first</div>';
                return;
            }

            btn.disabled = true;
            btn.textContent = 'Processing...';
            resultDiv.innerHTML = 'Processing...';

            try {
                const response = await fetch('/process', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ message: message })
                });

                const data = await response.json();
                
                if (data.success) {
                    resultDiv.innerHTML = `<div class="success">
                        ✅ Successfully processed ${data.sites_processed} sites!<br>
                        Total sites in database: ${data.total_sites}
                    </div>`;
                    updateStats(data.stats);
                } else {
                    resultDiv.innerHTML = `<div class="error">❌ Error: ${data.error}</div>`;
                }
            } catch (error) {
                resultDiv.innerHTML = `<div class="error">❌ Network error: ${error}</div>`;
            } finally {
                btn.disabled = false;
                btn.textContent = 'Process Message';
            }
        }

        function downloadExcel() {
            window.open('/download', '_blank');
        }

        async function updateStats(stats) {
            document.getElementById('total-sites').textContent = stats.total_sites;
            document.getElementById('last-update').textContent = stats.last_update;
        }

        // Load stats on page load
        fetch('/stats')
            .then(response => response.json())
            .then(stats => updateStats(stats))
            .catch(error => console.error('Error loading stats:', error));
    </script>
</body>
</html>
'''

@app.route('/')
def home():
    return HTML_TEMPLATE

@app.route('/process', methods=['POST'])
def process_message():
    try:
        data = request.get_json()
        message = data.get('message', '')
        
        sites = parser.parse_message(message)
        if not sites:
            return jsonify({'success': False, 'error': 'No sites found in the message'})
        
        success, result = parser.save_to_excel(sites)
        if success:
            stats = parser.get_stats()
            return jsonify({
                'success': True,
                'sites_processed': result,
                'stats': stats
            })
        else:
            return jsonify({'success': False, 'error': f'Failed to save: {result}'})
            
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/download')
def download_excel():
    try:
        excel_data = parser.get_excel_data()
        if excel_data:
            return send_file(
                io.BytesIO(excel_data),
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                as_attachment=True,
                download_name=f'site_data_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx'
            )
        else:
            return jsonify({'success': False, 'error': 'No data available'})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/stats')
def get_stats():
    stats = parser.get_stats()
    return jsonify(stats)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=False)