
from flask import Flask, render_template, request, jsonify, session, redirect, url_for, flash, send_from_directory
import hashlib
from datetime import datetime, timedelta, timezone
from functools import wraps
import jwt
import os
import logging
import random
import string
import json
import base64
import requests
import traceback
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import urllib3
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from io import BytesIO

# Disable SSL warnings since we're using verify=False
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

app = Flask(__name__)
app.config['SECRET_KEY'] = os.getenv('JWT_SECRET_KEY', 'plskey@lamphatstudio')
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(hours=24)

# API Configuration
# API server URL
API_URL = 'https://api.thpteam.sbs'
# Default software type for updates fetched from server-cubase (since server does not tag software)
UPDATES_SERVER_SOFTWARE_DEFAULT = os.getenv('UPDATES_SERVER_SOFTWARE_DEFAULT', 'Studio One Pro')

# Thiết lập logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

def xor_decrypt(encoded, key='plskey@lamphatstudio'):
    """Giải mã dữ liệu từ API"""
    try:
        encrypted = base64.b64decode(encoded)
        key_bytes = key.encode('utf-8')
        decrypted = bytes([b ^ key_bytes[i % len(key_bytes)] for i, b in enumerate(encrypted)])
        return decrypted.decode('utf-8')
    except Exception as e:
        logger.error(f"XOR decrypt error: {e}")
        return None

def safe_decode_response(response):
    """Giải mã response từ server một cách an toàn"""
    try:
        if not response.text or not response.text.strip():
            logger.warning("Empty response from server")
            return {}
            
        response_text = response.text.strip()
        logger.debug(f"Response text length: {len(response_text)}")
        
        # Nếu response đã là JSON (có thể server trả về JSON trực tiếp trong một số trường hợp)
        if response_text.startswith('{') or response_text.startswith('['):
            try:
                return json.loads(response_text)
            except json.JSONDecodeError as e:
                logger.error(f"Failed to parse JSON directly: {e}")
                logger.error(f"Response text: {response_text[:200]}...")
                return {}
        
        # Đối với lỗi 404, thường server trả về HTML thay vì XOR encoded
        if response.status_code == 404:
            logger.warning(f"404 response, not attempting XOR decode: {response_text[:100]}...")
            return {"error": "Not found", "message": "Endpoint not found"}
        
        # Thử giải mã XOR chỉ khi status code là 200 hoặc có thể chứa dữ liệu mã hóa
        if response.status_code == 200:
            try:
                decoded_text = xor_decrypt(response_text)
                if decoded_text:
                    logger.debug(f"XOR decoded text length: {len(decoded_text)}")
                    
                    # Clean decoded text để tránh encoding issues
                    try:
                        # Remove/replace problematic characters
                        cleaned_text = decoded_text.encode('utf-8', errors='ignore').decode('utf-8')
                        
                        # Additional cleaning - remove null bytes and other problematic chars
                        cleaned_text = cleaned_text.replace('\x00', '').replace('\r', '').strip()
                        
                        # Check if cleaned text is valid JSON
                        if not cleaned_text:
                            logger.warning("Cleaned text is empty")
                            return {}
                            
                        result = json.loads(cleaned_text)
                        logger.debug(f"Successfully parsed JSON, type: {type(result)}")
                        return result
                        
                    except json.JSONDecodeError as json_err:
                        logger.error(f"JSON decode error after cleaning: {json_err}")
                        logger.error(f"Cleaned text sample: {cleaned_text[:200]}...")
                        
                        # Try to find the JSON part in the text
                        try:
                            # Look for JSON object start
                            start_idx = cleaned_text.find('{')
                            end_idx = cleaned_text.rfind('}')
                            
                            if start_idx != -1 and end_idx != -1 and end_idx > start_idx:
                                json_part = cleaned_text[start_idx:end_idx+1]
                                logger.debug(f"Trying to parse extracted JSON part: {json_part[:100]}...")
                                return json.loads(json_part)
                            else:
                                logger.error("Could not find valid JSON boundaries")
                                return {}
                                
                        except Exception as extract_err:
                            logger.error(f"Failed to extract JSON: {extract_err}")
                            return {}
                else:
                    logger.warning("XOR decrypt returned None or empty")
                    return {}
                    
            except Exception as decode_error:
                logger.error(f"XOR decode error: {decode_error}")
                logger.error(f"Response content sample: {response_text[:200]}...")
                
                # Fallback: thử parse trực tiếp với cleaning
                try:
                    cleaned_response = response_text.encode('utf-8', errors='ignore').decode('utf-8')
                    cleaned_response = cleaned_response.replace('\x00', '').replace('\r', '').strip()
                    return json.loads(cleaned_response)
                except Exception as fallback_err:
                    logger.error(f"Fallback decode error: {fallback_err}")
                    return {}
        else:
            # Với các status code khác 200, thử parse JSON trực tiếp
            try:
                return json.loads(response_text)
            except:
                return {"error": f"HTTP {response.status_code}", "message": response_text[:200] if response_text else "Unknown error"}
                
    except Exception as e:
        logger.error(f"Error decoding response: {str(e)}")
        import traceback
        logger.error(f"Traceback: {traceback.format_exc()}")
        return {}

def make_api_request(endpoint, method='GET', data=None, params=None, use_auth=True):
    """Gửi request tới API và giải mã response"""
    try:
        url = f"{API_URL}/{endpoint}"
        headers = {'Content-Type': 'application/json'}
        
        # Thêm Authorization header nếu cần
        if use_auth and 'token' in session:
            headers['Authorization'] = f'Bearer {session["token"]}'
        
        if method == 'GET':
            response = requests.get(url, params=params, headers=headers, timeout=10, verify=False)
        elif method == 'POST':
            response = requests.post(url, json=data, headers=headers, timeout=10, verify=False)
        elif method == 'PUT':
            response = requests.put(url, json=data, headers=headers, timeout=10, verify=False)
        elif method == 'DELETE':
            response = requests.delete(url, params=params, headers=headers, timeout=10, verify=False)
        else:
            raise ValueError(f"Unsupported HTTP method: {method}")
        
        logger.info(f"API Request: {method} {url} - Status: {response.status_code}")
        
        # Giải mã response cho tất cả status codes
        decoded_data = safe_decode_response(response)
        
        if response.status_code == 200:
            logger.info(f"API Response decoded successfully: {type(decoded_data)}")
            return decoded_data
        else:
            # Trả về cấu trúc rõ ràng khi 401 để view có thể logout
            if response.status_code == 401:
                return {
                    'error': 'unauthorized',
                    'status': 401,
                    'message': decoded_data.get('message') if isinstance(decoded_data, dict) else 'Unauthorized'
                }
            logger.error(f"API Error: {response.status_code} - Decoded: {decoded_data}")
            return decoded_data
            
    except Exception as e:
        logger.error(f"API Request failed: {str(e)}")
        return None

def generate_random_string(length=16):
    """Tạo chuỗi ngẫu nhiên với độ dài cho trước"""
    characters = string.ascii_uppercase + string.digits
    return ''.join(random.choice(characters) for _ in range(length))

def get_vietnam_time():
    """Lấy thời gian hiện tại theo múi giờ Việt Nam (UTC+7)"""
    utc_now = datetime.now(timezone.utc)
    vietnam_tz = timezone(timedelta(hours=7))
    return utc_now.astimezone(vietnam_tz)

def format_vietnam_time(dt=None):
    """Format thời gian theo định dạng chuẩn"""
    if dt is None:
        dt = get_vietnam_time()
    return dt.strftime("%Y-%m-%d %H:%M:%S")

def parse_datetime_any(value, tzinfo=None):
    """Parse nhiều định dạng datetime (ISO, chuẩn), trả về datetime aware hoặc None."""
    if not value:
        return None
    try:
        if isinstance(value, datetime):
            return value if value.tzinfo else (value.replace(tzinfo=tzinfo) if tzinfo else value)
        s = str(value).strip()
        # ISO 8601
        if 'T' in s:
            try:
                dt = datetime.fromisoformat(s.replace('Z', '+00:00'))
                if dt.tzinfo is None and tzinfo:
                    dt = dt.replace(tzinfo=tzinfo)
                return dt
            except Exception:
                pass
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                dt = datetime.strptime(s, fmt)
                if dt.tzinfo is None and tzinfo:
                    dt = dt.replace(tzinfo=tzinfo)
                return dt
            except ValueError:
                continue
    except Exception:
        return None
    return None

def calculate_expiration_date(duration, from_date=None):
    """Tính ngày hết hạn dựa trên thời hạn - cộng tháng đúng cách"""
    if not from_date:
        from_date = get_vietnam_time()
    elif isinstance(from_date, str):
        from_date = datetime.strptime(from_date, "%Y-%m-%d %H:%M:%S")
        vietnam_tz = timezone(timedelta(hours=7))
        from_date = from_date.replace(tzinfo=vietnam_tz)
    
    # Thử dùng relativedelta để cộng tháng đúng cách
    try:
        from dateutil.relativedelta import relativedelta
        
        if duration == "7 ngày":
            return from_date + timedelta(days=7)
        elif duration == "1 tháng":
            # Cộng 1 tháng đúng cách: 25/12 -> 25/1
            result = from_date + relativedelta(months=1)
            logging.info(f"Using relativedelta: {from_date} + 1 month = {result}")
            return result
        elif duration == "3 tháng":
            return from_date + relativedelta(months=3)
        elif duration == "6 tháng":
            return from_date + relativedelta(months=6)
        elif duration == "1 năm":
            return from_date + relativedelta(years=1)
        elif duration == "Vĩnh viễn":
            return from_date + relativedelta(years=100)
        else:
            # Fallback cho các duration khác
            duration_map = {
                "3 ngày": 3,
                "1 tháng": 30,
                "3 tháng": 90,
                "6 tháng": 180,
                "1 năm": 365,
                "Vĩnh viễn": 36500
            }
            days = duration_map.get(duration, 0)
            return from_date + timedelta(days=days)
    except ImportError:
        # Fallback nếu không có dateutil - tính thủ công
        logging.warning("dateutil not installed, using manual month calculation")
        if duration == "1 tháng":
            # Tính thủ công: cộng 1 tháng
            if from_date.month == 12:
                new_year = from_date.year + 1
                new_month = 1
            else:
                new_year = from_date.year
                new_month = from_date.month + 1
            # Giữ nguyên ngày, nhưng xử lý trường hợp ngày không hợp lệ (ví dụ: 31/1 -> 28/2)
            try:
                result = from_date.replace(year=new_year, month=new_month)
            except ValueError:
                # Nếu ngày không hợp lệ (ví dụ: 31/1 -> không có 31/2), dùng ngày cuối tháng
                from calendar import monthrange
                last_day = monthrange(new_year, new_month)[1]
                result = from_date.replace(year=new_year, month=new_month, day=min(from_date.day, last_day))
            logging.info(f"Manual calculation: {from_date} + 1 month = {result}")
            return result
        elif duration == "3 tháng":
            # Tương tự cho 3 tháng
            months_to_add = 3
            new_year = from_date.year
            new_month = from_date.month + months_to_add
            while new_month > 12:
                new_month -= 12
                new_year += 1
            try:
                result = from_date.replace(year=new_year, month=new_month)
            except ValueError:
                from calendar import monthrange
                last_day = monthrange(new_year, new_month)[1]
                result = from_date.replace(year=new_year, month=new_month, day=min(from_date.day, last_day))
            return result
        elif duration == "6 tháng":
            months_to_add = 6
            new_year = from_date.year
            new_month = from_date.month + months_to_add
            while new_month > 12:
                new_month -= 12
                new_year += 1
            try:
                result = from_date.replace(year=new_year, month=new_month)
            except ValueError:
                from calendar import monthrange
                last_day = monthrange(new_year, new_month)[1]
                result = from_date.replace(year=new_year, month=new_month, day=min(from_date.day, last_day))
            return result
        else:
            # Fallback cho các duration khác
            duration_map = {
                "7 ngày": 7,
                "3 ngày": 3,
                "1 năm": 365,
                "Vĩnh viễn": 36500
            }
            days = duration_map.get(duration, 0)
            return from_date + timedelta(days=days)

def login_required(f):
    """Decorator yêu cầu đăng nhập"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    """Decorator yêu cầu quyền admin"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        if session.get('role') != 'admin':
            flash('Bạn không có quyền truy cập chức năng này!', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated_function

@app.route('/favicon.ico')
def favicon():
    """Serve favicon to prevent 404 errors"""
    return send_from_directory(os.path.join(app.root_path, 'static'),
                              'favicon.ico', mimetype='image/vnd.microsoft.icon')

@app.route('/')
def index():
    """Trang chủ"""
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    """Trang đăng nhập"""
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        
        # Gửi password raw như desktop app
        login_data = {
            'username': username,
            'password': password
        }
        
        result = make_api_request('login', method='POST', data=login_data, use_auth=False)
        
        if result and result.get('token'):
            # API trả về token trực tiếp
            # Lưu thông tin vào session
            session.permanent = True
            session['user_id'] = username
            session['username'] = username
            session['role'] = result.get('role', 'ktv')
            session['points'] = result.get('points', 0)
            session['token'] = result.get('token')
            
            flash(f'Đăng nhập thành công! Chào mừng {username}', 'success')
            return redirect(url_for('dashboard'))
        else:
            error_msg = 'Tên đăng nhập hoặc mật khẩu không đúng!'
            if result and result.get('message'):
                error_msg = result.get('message')
            flash(error_msg, 'error')
    
    return render_template('login.html')

@app.route('/logout')
def logout():
    """Đăng xuất"""
    session.clear()
    flash('Đã đăng xuất thành công!', 'success')
    return redirect(url_for('login'))

@app.route('/dashboard')
@login_required
def dashboard():
    """Trang chủ sau khi đăng nhập"""
    try:
        username = session.get('username')
        user_role = session.get('role')
        
        # Lấy danh sách keys để tính thống kê
        # Admin cần số liệu toàn hệ thống => dùng endpoint all=true
        if user_role == 'admin':
            keys_result = make_api_request('keys?all=true', method='GET')
        else:
            keys_result = make_api_request('keys', method='GET')
        
        stats = {
            'total_keys': 0,
            'active_keys': 0,
            'expired_keys': 0,
            'inactive_keys': 0,
            'user_points': session.get('points', 0),
            # Thống kê theo tháng - khởi tạo với 0
            'current_month_keys': 0,
            'current_month_pro': 0,
            'last_month_keys': 0,
            'last_month_pro': 0,
            'month_2_keys': 0,
            'month_2_pro': 0,
            'month_3_keys': 0,
            'month_3_pro': 0,
            'month_4_keys': 0,
            'month_4_pro': 0,
            'month_5_keys': 0,
            'month_5_pro': 0,
            'monthly_total': 0,
            'monthly_pro': 0,
            'monthly_average': 0,
            'pro_percentage': 0,
            'growth_rate': 0,
            'yearly_total': 0,
            'yearly_pro': 0,
            'yearly_pro_percentage': 0,
            'peak_month': 'Tháng 8',
            'peak_month_total': 0,
            'max_pro_month': 'Tháng 8'
        }
        
        if keys_result and isinstance(keys_result, (list, dict)):
            keys_to_process = []
            
            if isinstance(keys_result, list):
                keys_to_process = keys_result
            elif isinstance(keys_result, dict):
                # Convert dict to list
                current_time = get_vietnam_time()
                for key_id, key_data in keys_result.items():
                    key_data['id'] = key_id
                    keys_to_process.append(key_data)
            
            # Lọc key theo user (giống như desktop app)
            # Admin có thể xem thống kê tất cả key, user chỉ xem key do mình tạo
            if user_role != 'admin':
                keys_to_process = [key for key in keys_to_process if key.get('created_by') == username]
                logger.info(f"Dashboard stats for user {username}: processing {len(keys_to_process)} keys")
            else:
                logger.info(f"Dashboard stats for admin {username}: processing {len(keys_to_process)} keys")
            
            stats['total_keys'] = len(keys_to_process)
            
            # Tính số key theo trạng thái
            current_time = get_vietnam_time()
            for key_data in keys_to_process:
                try:
                    _calculate_key_status(key_data, current_time, stats)
                except Exception as e:
                    logger.error(f"Error calculating key status for key {key_data.get('id', 'unknown')}: {e}")
                    stats['inactive_keys'] += 1  # Default to inactive on error
                
            # Tính thống kê theo tháng
            try:
                _calculate_monthly_stats(keys_to_process, stats, current_time)
            except Exception as e:
                logger.error(f"Error calculating monthly stats: {e}")
        
        logger.info(f"Dashboard stats for {username} ({user_role}): {stats}")
        return render_template('dashboard.html', stats=stats)
    
    except Exception as e:
        logger.error(f"Dashboard error: {e}")
        flash(f'Lỗi khi tải dashboard: {str(e)}', 'error')
        return render_template('dashboard.html', stats={
            'total_keys': 0,
            'active_keys': 0,
            'expired_keys': 0,
            'inactive_keys': 0,
            'user_points': session.get('points', 0),
            'current_month_keys': 0,
            'current_month_pro': 0,
            'last_month_keys': 0,
            'last_month_pro': 0,
            'month_2_keys': 0,
            'month_2_pro': 0,
            'month_3_keys': 0,
            'month_3_pro': 0,
            'month_4_keys': 0,
            'month_4_pro': 0,
            'month_5_keys': 0,
            'month_5_pro': 0,
            'monthly_total': 0,
            'monthly_pro': 0,
            'monthly_average': 0,
            'pro_percentage': 0,
            'growth_rate': 0,
            'yearly_total': 0,
            'yearly_pro': 0,
            'yearly_pro_percentage': 0,
            'peak_month': 'Tháng 8',
            'peak_month_total': 0,
            'max_pro_month': 'Tháng 8'
        })

def _calculate_key_status(key_data, current_time, stats):
    """Tính toán trạng thái key cho dashboard"""
    try:
        # Sử dụng hàm _get_key_status để tính trạng thái
        status = _get_key_status(key_data, current_time)
        
        # Cập nhật stats dựa trên status
        if status == 'active':
            stats['active_keys'] += 1
        elif status == 'expired':
            stats['expired_keys'] += 1
        else:  # inactive
            stats['inactive_keys'] += 1
        
        logger.debug(f"Key status: {status}")
                
    except Exception as e:
        logger.error(f"Error calculating key status: {e}")
        stats['inactive_keys'] += 1

def _get_key_status(key_data, current_time):
    """Tính trạng thái key cho view_keys (trả về string status)"""
    try:
        # Lấy thông tin key
        is_activated = key_data.get('is_activated') or key_data.get('activated')
        status_field = key_data.get('status', '').lower()
        
        # Xử lý ngày hết hạn
        exp_date_str = (key_data.get('expiry_date') or 
                       key_data.get('expiration_date') or 
                       key_data.get('expires_at') or 
                       key_data.get('expire_date') or
                       key_data.get('end_date') or key_data.get('expired_at') or
                       key_data.get('valid_to') or key_data.get('valid_until') or
                       key_data.get('expiration'))
        exp_date = parse_datetime_any(exp_date_str, current_time.tzinfo)
        
        # Xử lý Pro expiration date
        pro_expires_at = key_data.get('pro_expires_at')
        pro_exp_date = parse_datetime_any(pro_expires_at, current_time.tzinfo)
        
        # Thêm thông tin Pro status vào key_data
        is_pro = key_data.get('is_pro', False)
        pro_duration = key_data.get('pro_duration', 'Không có')
        
        # Kiểm tra xem key có thông tin Pro thực sự không
        # Loại bỏ các giá trị null, rỗng, hoặc "Không có"
        has_valid_pro_duration = (pro_duration and 
                                  pro_duration != 'Không có' and 
                                  pro_duration != '' and 
                                  pro_duration != 'null' and 
                                  pro_duration != None)
        
        has_valid_pro_expires = (pro_exp_date and 
                                 key_data.get('pro_expires_at') and
                                 key_data.get('pro_expires_at') != '' and
                                 key_data.get('pro_expires_at') != 'null' and
                                 key_data.get('pro_expires_at') != None)
        
        has_pro_info = is_pro or has_valid_pro_duration or has_valid_pro_expires
        
        # Xử lý Pro status một cách rõ ràng hơn
        if has_pro_info:
            # Key có thông tin Pro thực sự (hiện tại hoặc đã từng có)
            if pro_exp_date:
                # Có ngày hết hạn Pro cụ thể
                if pro_exp_date > current_time:
                    key_data['pro_status'] = 'active'
                else:
                    key_data['pro_status'] = 'expired'
            elif has_valid_pro_duration:
                # Có pro_duration hợp lệ nhưng không có ngày hết hạn cụ thể
                key_data['pro_status'] = 'active'
            else:
                # Key có flag is_pro nhưng không có thông tin duration/expiry hợp lệ
                key_data['pro_status'] = 'active' if is_pro else 'expired'
                
            # Đảm bảo is_pro được set đúng nếu key có thông tin Pro thực sự
            if not key_data.get('is_pro') and has_pro_info:
                key_data['is_pro'] = True
        else:
            # Key không có thông tin Pro thực sự
            key_data['pro_status'] = 'inactive'
            # Đảm bảo is_pro = False nếu không có thông tin Pro
            key_data['is_pro'] = False
        
        # Đảm bảo pro_duration hiển thị đúng
        if not has_valid_pro_duration:
            key_data['pro_duration'] = 'Không có'
            
        # Debug logging để theo dõi Pro status
        if has_pro_info or is_pro:
            logger.debug(f"Key {key_data.get('id', 'unknown')} Pro info: is_pro={is_pro}, pro_duration=[{pro_duration}], pro_expires_at={pro_expires_at}, pro_status={key_data['pro_status']}, has_pro_info={has_pro_info}")
        
        # Logic tính trạng thái key theo thứ tự ưu tiên:
        # 1. Nếu status = 'expired' -> expired
        # 2. Nếu is_activated = False -> inactive
        # 3. Nếu is_activated = True và có exp_date -> kiểm tra exp_date
        # 4. Nếu is_activated = True và không có exp_date -> active
        # 5. Nếu không có is_activated nhưng có exp_date -> kiểm tra exp_date
        # 6. Mặc định -> inactive
        
        if status_field == 'expired':
            return 'expired'
        elif is_activated == False:
            return 'inactive'
        elif is_activated == True:
            if exp_date:
                if exp_date > current_time:
                    return 'active'
                else:
                    return 'expired'
            else:
                # Activated nhưng không có ngày hết hạn -> active
                return 'active'
        elif exp_date:
            # Không có thông tin is_activated, chỉ dựa vào exp_date
            if exp_date > current_time:
                return 'active'
            else:
                return 'expired'
        else:
            # Không có thông tin gì -> inactive
            return 'inactive'
                
    except Exception as e:
        logger.error(f"Error calculating key status: {e}")
        return 'inactive'

@app.route('/generate_key', methods=['GET', 'POST'])
@login_required
def generate_key():
    """Trang tạo key"""
    if request.method == 'POST':
        try:
            software_type = request.form['software_type']
            duration = request.form['duration']
            customer_name = request.form.get('customer_name', 'Web User')
            
            # Tính năng Pro
            is_pro_value = request.form.get('is_pro')
            is_pro = is_pro_value in ['on', 'true', 'True', True]  # Handle both checkbox and boolean values
            pro_duration = request.form.get('pro_duration', 'Không có')
            pro_expires_date = request.form.get('pro_expires_date', '').strip()
            pro_expires_time = request.form.get('pro_expires_time', '23:59').strip()
            
            logger.info(f"User {session.get('username')} creating key: {software_type}, {duration}, customer: {customer_name}, Pro raw: {is_pro_value}, Pro: {is_pro}, Pro duration: {pro_duration}, Pro date: {pro_expires_date}, Pro time: {pro_expires_time}")
            
            # DEBUG: Log software_type trước khi gửi đến server
            print(f"DEBUG APP.PY: software_type = '{software_type}' (type: {type(software_type)})")
            
            # Gọi API tạo key - bao gồm thông tin Pro
            key_data = {
                'software_type': software_type,
                'duration': duration,
                'customer_name': customer_name,
                'is_pro': is_pro,
                'pro_duration': pro_duration if is_pro else 'Không có'
            }
            
            # DEBUG: Log key_data trước khi gửi
            print(f"DEBUG APP.PY: key_data = {key_data}")
            
            # Chỉ gửi pro_expires_at khi là "Tùy chỉnh", để server tự động tính cho các trường hợp khác
            if is_pro and pro_duration == 'Tùy chỉnh' and pro_expires_date:
                try:
                    # Validate date format
                    datetime.strptime(pro_expires_date, '%Y-%m-%d')
                    
                    # Combine date and time
                    pro_expires_datetime = f"{pro_expires_date} {pro_expires_time}"
                    
                    # Validate combined datetime
                    datetime.strptime(pro_expires_datetime, '%Y-%m-%d %H:%M')
                    
                    key_data['pro_expires_at'] = pro_expires_datetime + ':00'  # Add seconds
                    logger.info(f"Custom pro_expires_at: {key_data['pro_expires_at']}")
                except ValueError as ve:
                    flash(f'Định dạng ngày hết hạn Pro không hợp lệ: {ve}', 'error')
                    return render_template('generate_key.html')
            elif is_pro and pro_duration == 'Tùy chỉnh' and not pro_expires_date:
                flash('Vui lòng chọn ngày hết hạn Pro khi sử dụng tùy chỉnh!', 'error')
                return render_template('generate_key.html')
            # Đối với các lựa chọn chuẩn, để server.py tự động tính toán pro_expires_at
            
            # Chọn endpoint API: dùng generate_key_s1 cho Studio One Pro, còn lại dùng generate_key
            endpoint = 'generate_key_s1' if software_type == 'Studio One Pro' else 'generate_key'
            result = make_api_request(endpoint, method='POST', data=key_data)

            # Nếu token hết hạn hoặc không hợp lệ -> buộc đăng nhập lại
            if result and isinstance(result, dict) and result.get('status') == 401:
                flash('Phiên đăng nhập đã hết hạn hoặc không hợp lệ. Vui lòng đăng nhập lại.', 'error')
                session.clear()
                return redirect(url_for('logout'))
            
            if result and result.get('key'):
                # API trả về key trực tiếp
                key = result.get('key')
                points_deducted = result.get('points_deducted', 0)
                points_remaining = result.get('points_remaining', session.get('points', 0))
                
                # Thông tin Pro
                is_pro_result = result.get('is_pro', False)
                pro_duration_result = result.get('pro_duration', 'Không có')
                pro_expires_at = result.get('pro_expires_at')
                
                # Cập nhật points trong session
                session['points'] = points_remaining
                
                # Tạo thông báo thành công với thông tin Pro
                success_msg = f'Tạo key thành công! Key: {key}'
                if is_pro_result and pro_duration_result != 'Không có':
                    success_msg += f' (Pro: {pro_duration_result}'
                    if pro_expires_at:
                        success_msg += f' đến {pro_expires_at}'
                    success_msg += ')'
                
                flash(success_msg, 'success')
                return redirect(url_for('view_keys'))
            else:
                error_msg = result.get('message', 'Lỗi không xác định') if result else 'Không thể kết nối API'
                flash(f'Lỗi khi tạo key: {error_msg}', 'error')
            
        except Exception as e:
            logger.error(f"Generate key error: {e}")
            flash(f'Lỗi khi tạo key: {str(e)}', 'error')
    
    return render_template('generate_key.html')

@app.route('/view_keys')
@login_required
def view_keys():
    """Xem danh sách key"""
    try:
        username = session.get('username')
        user_role = session.get('role')
        logger.info(f"User {username} ({user_role}) is accessing view_keys")
        
        
        # Lấy keys Cubase + Studio One (SOPR-)
        if user_role == 'admin':
            result_main = make_api_request('keys?all=true', method='GET')
            result_s1 = make_api_request('keys_s1?all=true', method='GET')
            logger.info("Admin requested all keys (Cubase + S1)")
        else:
            result_main = make_api_request('keys', method='GET')
            result_s1 = make_api_request('keys_s1', method='GET')
            logger.info("User requested own keys (Cubase + S1)")

        def _convert_result_to_list(result, default_software):
            lst = []
            if not result:
                return lst
            if isinstance(result, list):
                for item in result:
                    if isinstance(item, dict):
                        item.setdefault('software_type', default_software)
                        lst.append(item)
                return lst
            if isinstance(result, dict):
                current_time = get_vietnam_time()
                for key_id, key_data in result.items():
                    try:
                        if not isinstance(key_data, dict):
                            continue
                        key_data['id'] = key_id
                        key_data.setdefault('software_type', default_software)
                        if not key_data.get('customer_name'):
                            key_data['customer_name'] = 'N/A'
                        machine_info = key_data.get('machine_info') or key_data.get('hardware_info', {})
                        if machine_info and isinstance(machine_info, dict):
                            key_data['machine_info'] = machine_info
                            key_data['hardware_info'] = machine_info
                        else:
                            key_data['machine_info'] = {}
                            key_data['hardware_info'] = {}
                        try:
                            key_data['status'] = _get_key_status(key_data, current_time)
                        except Exception:
                            key_data['status'] = 'inactive'
                        lst.append(key_data)
                    except Exception as e:
                        logger.error(f"Error processing key {key_id}: {e}")
                        logger.error(f"Key data that caused error: {key_data}")
                        continue
            return lst

        keys_list = _convert_result_to_list(result_main, 'Cubase')
        keys_list_s1 = _convert_result_to_list(result_s1, 'Studio One Pro')

        keys_list.extend(keys_list_s1)
        logger.info(f"User {username} ({user_role}) retrieved Cubase={len(keys_list)-len(keys_list_s1)} S1={len(keys_list_s1)} total={len(keys_list)} keys")
        
        # Sắp xếp theo ngày tạo mới nhất với error handling
        try:
            keys_list.sort(key=lambda x: x.get('created_at', x.get('created_date', '')), reverse=True)
        except Exception as e:
            logger.error(f"Error sorting keys: {e}")
            # Try alternative sorting
            try:
                keys_list.sort(key=lambda x: str(x.get('created_at', x.get('created_date', ''))), reverse=True)
            except Exception as e2:
                logger.error(f"Error in alternative sorting: {e2}")
                # Keep original order if sorting fails
        
        logger.info(f"Returning {len(keys_list)} keys to template for user {username}")
        return render_template('view_keys.html', keys=keys_list)
        
    except Exception as e:
        logger.error(f"View keys error: {e}")
        logger.error(f"Error details: {str(e)}")
        import traceback
        logger.error(f"Traceback: {traceback.format_exc()}")
        flash(f'Lỗi khi tải danh sách key: {str(e)}', 'error')
        return render_template('view_keys.html', keys=[])


@app.route('/delete_key/<key_id>')
@login_required
def delete_key(key_id):
    """Xóa key"""
    try:
        # Tìm key để xác định loại (SOPR- hay không)
        key_data = None
        user_role = session.get('role')
        
        # Thử tìm trong keys_s1 trước (Studio One Pro)
        try:
            if user_role == 'admin':
                result_s1 = make_api_request('keys_s1?all=true', method='GET')
            else:
                result_s1 = make_api_request('keys_s1', method='GET')
            
            if result_s1 and isinstance(result_s1, dict) and key_id in result_s1:
                key_data = result_s1[key_id]
                key_data['id'] = key_id
        except Exception as e:
            logger.warning(f"Failed to check keys_s1: {e}")
        
        # Nếu không tìm thấy trong keys_s1, thử tìm trong keys (Cubase)
        if not key_data:
            try:
                if user_role == 'admin':
                    result_main = make_api_request('keys?all=true', method='GET')
                else:
                    result_main = make_api_request('keys', method='GET')
                
                if result_main and isinstance(result_main, dict) and key_id in result_main:
                    key_data = result_main[key_id]
                    key_data['id'] = key_id
            except Exception as e:
                logger.warning(f"Failed to check keys: {e}")
        
        # Xác định endpoint dựa trên loại key
        if key_data:
            key_value = key_data.get('key', '')
            software_type = key_data.get('software_type', '')
            if key_value.startswith('SOPR-') or software_type == 'Studio One Pro':
                api_endpoint = f"{API_URL}/keys_s1/{key_id}"
                logger.info(f"Deleting Studio One Pro key: {api_endpoint}")
            else:
                api_endpoint = f"{API_URL}/keys/{key_id}"
                logger.info(f"Deleting Cubase key: {api_endpoint}")
        else:
            # Nếu không tìm thấy key, thử cả 2 endpoint
            api_endpoint = f"{API_URL}/keys/{key_id}"
            logger.warning(f"Key {key_id} not found in either list, trying default endpoint")
        
        # Gọi API xóa key
        response = requests.delete(
            api_endpoint,
            headers={'Authorization': f'Bearer {session.get("token")}'},
            verify=False,
            timeout=10
        )
        
        logger.info(f"Delete response status: {response.status_code}")
        
        if response.status_code == 200:
            flash('Xóa key thành công!', 'success')
        else:
            error_msg = "Lỗi không xác định"
            try:
                decoded = safe_decode_response(response)
                if isinstance(decoded, dict):
                    error_msg = decoded.get('message', 'Lỗi không xác định')
            except:
                if response.status_code == 404:
                    error_msg = "Key không tồn tại"
                elif response.status_code == 403:
                    error_msg = "Không có quyền xóa key này"
            
            flash(f'Lỗi khi xóa key: {error_msg}', 'error')
        
    except Exception as e:
        logger.error(f"Error deleting key: {e}")
        flash('Có lỗi xảy ra khi xóa key!', 'error')
    
    return redirect(url_for('view_keys'))

@app.route('/admin/delete_key/<key_id>')
@admin_required
def admin_delete_key(key_id):
    """Admin xóa key của bất kỳ user nào"""
    try:
        # Sử dụng admin endpoint để xóa key
        response = requests.delete(
            f"{API_URL}/admin/keys/{key_id}",
            headers={'Authorization': f'Bearer {session.get("token")}'},
            verify=False,
            timeout=10
        )
        
        logger.info(f"Admin delete key response status: {response.status_code}")
        
        if response.status_code == 200:
            flash('Xóa key thành công!', 'success')
        else:
            error_msg = "Lỗi không xác định"
            try:
                decoded = safe_decode_response(response)
                if isinstance(decoded, dict):
                    error_msg = decoded.get('message', 'Lỗi không xác định')
            except:
                if response.status_code == 404:
                    error_msg = "Key không tồn tại"
                elif response.status_code == 403:
                    error_msg = "Không có quyền xóa key này"
            
            flash(f'Lỗi khi xóa key: {error_msg}', 'error')
        
    except Exception as e:
        logger.error(f"Error admin deleting key: {e}")
        flash('Có lỗi xảy ra khi xóa key!', 'error')
    
    # Quay lại trang edit user nếu có referer
    referer = request.headers.get('Referer')
    if referer and 'edit_user' in referer:
        return redirect(referer)
    else:
        return redirect(url_for('view_keys'))

@app.route('/users')
@admin_required
def users():
    """Quản lý người dùng (chỉ admin)"""
    try:
        # Gọi API lấy danh sách employees giống desktop app
        result = make_api_request('admin/employees', method='GET')
        
        users_list = []
        if result:
            logger.info(f"Retrieved users from API: {len(result) if result else 0} users")
            
            if isinstance(result, list):
                # API trả về list
                users_list = result
            elif isinstance(result, dict):
                # Kiểm tra xem có key 'employees' không (format mới)
                if 'employees' in result:
                    employees_data = result['employees']
                    logger.info(f"Found 'employees' key, processing data")
                else:
                    # Format cũ: object với username làm key
                    employees_data = result
                
                # API trả về dict, convert sang list
                for user_id, user_data in employees_data.items():
                    try:
                        user_data['id'] = user_id
                        
                        # Đảm bảo các trường cần thiết tồn tại
                        if not user_data.get('username'):
                            user_data['username'] = user_id
                        if not user_data.get('role'):
                            user_data['role'] = 'user'  # Desktop app dùng 'user' thay vì 'ktv'
                        if not user_data.get('points'):
                            user_data['points'] = 0
                        if not user_data.get('created_at') and not user_data.get('created_date'):
                            user_data['created_at'] = 'N/A'
                        if not user_data.get('active'):
                            user_data['active'] = True  # Mặc định là active
                        if not user_data.get('total_keys_generated'):
                            user_data['total_keys_generated'] = 0
                        
                        users_list.append(user_data)
                        
                    except Exception as e:
                        logger.error(f"Error processing user {user_id}: {e}")
                        continue
        else:
            logger.info("API call failed or returned no data")
        
        # Sắp xếp theo username
        try:
            users_list.sort(key=lambda x: x.get('username', ''))
        except Exception as e:
            logger.error(f"Error sorting users: {e}")
        
        logger.info(f"Returning {len(users_list)} users to template")
        return render_template('users.html', users=users_list)
        
    except Exception as e:
        logger.error(f"Users error: {e}")
        flash(f'Lỗi khi tải danh sách người dùng: {str(e)}', 'error')
        return render_template('users.html', users=[])

@app.route('/add_user', methods=['GET', 'POST'])
@admin_required
def add_user():
    """Thêm người dùng mới"""
    if request.method == 'POST':
        try:
            username = request.form['username']
            password = request.form['password']
            role = request.form['role']
            points = int(request.form.get('points', 0))
            
            # Tạo user mới giống desktop app
            user_data = {
                'username': username,
                'password': password,  # Desktop app gửi password raw
                'full_name': request.form.get('full_name', username),  # Sử dụng username làm full_name nếu không có
                'role': role,
                'points': points
            }
            
            result = make_api_request('admin/employees', method='POST', data=user_data)
            
            if result and not result.get('error'):
                flash(f'Thêm người dùng {username} thành công!', 'success')
                return redirect(url_for('users'))
            else:
                error_msg = result.get('message', 'Lỗi không xác định') if result else 'Không thể kết nối API'
                flash(f'Lỗi khi thêm người dùng: {error_msg}', 'error')
                
        except Exception as e:
            logger.error(f"Add user error: {e}")
            flash(f'Lỗi khi thêm người dùng: {str(e)}', 'error')
    
    return render_template('add_user.html')

@app.route('/edit_user/<user_id>', methods=['GET', 'POST'])
@admin_required
def edit_user(user_id):
    """Chỉnh sửa người dùng"""
    try:
        # Lấy thông tin user hiện tại từ danh sách employees
        result = make_api_request('admin/employees', method='GET')
        
        user_data = None
        if result and isinstance(result, dict):
            # Kiểm tra xem có key 'employees' không (format mới)
            if 'employees' in result:
                employees_data = result['employees']
            else:
                # Format cũ: object với username làm key
                employees_data = result
            
            # Tìm user theo ID
            if user_id in employees_data:
                user_data = employees_data[user_id]
                user_data['id'] = user_id
                # Đảm bảo các trường cần thiết tồn tại
                if not user_data.get('username'):
                    user_data['username'] = user_id
        
        if not user_data:
            flash('Người dùng không tồn tại!', 'error')
            return redirect(url_for('users'))
        
        # Lấy keys của user này
        user_keys = []
        try:
            username = user_data.get('username')
            logger.info(f"Fetching keys for user: {username}")
            
            # Sử dụng endpoint admin để lấy keys của user cụ thể
            keys_result = make_api_request(f'admin/employees/{username}/keys', method='GET')
            
            if keys_result:
                current_time = get_vietnam_time()
                logger.info(f"Total keys from API for user {username}: {len(keys_result)}")
                
                if isinstance(keys_result, dict):
                    for key_id, key_data in keys_result.items():
                        logger.info(f"Processing key {key_id} for user {username}")
                        
                        key_data['id'] = key_id
                        key_data['status'] = _get_key_status(key_data, current_time)
                        user_keys.append(key_data)
                
                # Sắp xếp theo ngày tạo mới nhất
                user_keys.sort(key=lambda x: x.get('created_at', x.get('created_date', '')), reverse=True)
                logger.info(f"Found {len(user_keys)} keys for user {username}")
            else:
                logger.info(f"No keys returned from API for user {username}")
        
        except Exception as e:
            logger.error(f"Error fetching keys for user {user_data.get('username')}: {e}")
        
        
        if request.method == 'POST':
            username = request.form['username']
            role = request.form['role']
            points = int(request.form.get('points', 0))
            
            # Cập nhật thông tin user
            update_data = {
                'user_id': user_id,
                'username': username,
                'role': role,
                'points': points
            }
            
            # Cập nhật mật khẩu nếu có
            new_password = request.form.get('password')
            if new_password and new_password.strip():
                update_data['password'] = new_password  # Gửi password raw như desktop app
            
            result = make_api_request(f'admin/employees/{user_id}', method='PUT', data=update_data)
            
            if result and not result.get('error'):
                flash(f'Cập nhật người dùng {username} thành công!', 'success')
                return redirect(url_for('users'))
            else:
                error_msg = result.get('message', 'Lỗi không xác định') if result else 'Không thể kết nối API'
                flash(f'Lỗi khi cập nhật người dùng: {error_msg}', 'error')
        
        return render_template('edit_user.html', user=user_data, user_id=user_id, user_keys=user_keys)
        
    except Exception as e:
        logger.error(f"Edit user error: {e}")
        flash(f'Lỗi khi chỉnh sửa người dùng: {str(e)}', 'error')
        return redirect(url_for('users'))

@app.route('/delete_user/<user_id>')
@admin_required
def delete_user(user_id):
    """Xóa người dùng"""
    try:
        # Không cho phép xóa chính mình
        if user_id == session.get('user_id') or user_id == session.get('username'):
            flash('Không thể xóa chính mình!', 'error')
            return redirect(url_for('users'))
        
        # Gọi API xóa user giống desktop app
        response = requests.delete(
            f"{API_URL}/admin/employees/{user_id}",
            headers={'Authorization': f'Bearer {session.get("token")}'},
            verify=False,
            timeout=10
        )
        
        logger.info(f"Delete user response status: {response.status_code}")
        
        if response.status_code == 200:
            flash('Xóa người dùng thành công!', 'success')
        else:
            error_msg = "Lỗi không xác định"
            try:
                decoded = safe_decode_response(response)
                if isinstance(decoded, dict):
                    error_msg = decoded.get('message', 'Lỗi không xác định')
            except:
                if response.status_code == 404:
                    error_msg = "Người dùng không tồn tại"
                elif response.status_code == 403:
                    error_msg = "Không có quyền xóa người dùng này"
            
            flash(f'Lỗi khi xóa người dùng: {error_msg}', 'error')
        
    except Exception as e:
        logger.error(f"Error deleting user: {e}")
        flash('Có lỗi xảy ra khi xóa người dùng!', 'error')
    
    return redirect(url_for('users'))

@app.route('/profile')
@login_required
def profile():
    """Trang thông tin cá nhân"""
    return render_template('profile.html')

@app.route('/api/check_serial')
@login_required
def api_check_serial():
    """API kiểm tra serial main"""
    try:
        serial_main = request.args.get('serial_main')
        print(f"Checking serial: {serial_main}")
        
        if not serial_main:
            return jsonify({'exists': False, 'message': 'Missing serial_main parameter'})
        
        # Gọi API kiểm tra serial - sử dụng endpoint có sẵn
        result = make_api_request('check_serial', method='GET', params={'serial_main': serial_main})
        
        if result and not result.get('error'):
            exists = result.get('exists', False)
            message = result.get('message', 'Serial check completed')
            
            print(f"Serial {serial_main} exists: {exists}")
            return jsonify({'exists': exists, 'message': message})
        else:
            print(f"Serial {serial_main} check failed or not found")
            return jsonify({'exists': False, 'message': 'Serial main available'})
        
    except Exception as e:
        logger.error(f"Check serial error: {e}")
        return jsonify({'exists': False, 'message': f'Error checking serial: {str(e)}'})

@app.route('/test')
@login_required
def test():
    """Trang test debug"""
    return render_template('test.html')

@app.route('/api/test_api')
@login_required
def api_test_api():
    """API test kết nối với API ngoài"""
    try:
        # Test connection to external API
        result = make_api_request('test', method='GET')
        
        if result:
            return jsonify({
                'success': True,
                'message': 'API connection successful',
                'data': result
            })
        else:
            return jsonify({
                'success': False,
                'message': 'API connection failed',
                'data': None
            })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': str(e),
            'data': None
        })

@app.route('/api/test_firebase')
@login_required
def api_test_firebase():
    """API test Firebase connection"""
    try:
        # Test Firebase connection
        result = make_api_request('test_firebase', method='GET')
        
        if result:
            return jsonify({
                'success': True,
                'message': 'Firebase connection successful',
                'data': result
            })
        else:
            return jsonify({
                'success': False,
                'message': 'Firebase connection failed',
                'data': None
            })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': str(e),
            'data': None
        })

@app.route('/api/user_stats')
@login_required
def api_user_stats():
    """API lấy thống kê user"""
    try:
        username = session.get('username')
        
        # Get user statistics - thử sử dụng endpoint có sẵn
        result = make_api_request(f'user_stats', method='GET', params={'username': username})
        
        if result and not result.get('error'):
            return jsonify({
                'success': True,
                'data': result
            })
        else:
            # Return default stats if API fails
            return jsonify({
                'success': True,
                'data': {
                    'total_keys_generated': 0,
                    'active_keys': 0,
                    'points_used': 0,
                    'account_created': 'N/A'
                }
            })
        
    except Exception as e:
        logger.error(f"User stats error: {e}")
        return jsonify({
            'success': False,
            'message': str(e),
            'data': {
                'total_keys_generated': 0,
                'active_keys': 0,
                'points_used': 0,
                'account_created': 'N/A'
            }
        })

@app.route('/edit_key/<key_id>', methods=['GET', 'POST'])
@login_required
def edit_key(key_id):
    """Chỉnh sửa thông tin key (admin có thể sửa tất cả, user chỉ sửa key của mình)"""
    try:
        # Lấy thông tin về source page để redirect đúng sau khi save
        from_user = request.args.get('from_user')  # Username nếu đến từ edit_user page
        source = request.args.get('source', 'view_keys')  # Mặc định về view_keys
        
        logger.info(f"Edit key request - key_id: {key_id}, user: {session.get('username')}, role: {session.get('role')}")
        
        # Lấy thông tin key hiện tại - đơn giản hóa logic
        key_data = None
        user_role = session.get('role')
        
        # Đầu tiên, thử lấy key từ API keys (của user hiện tại) - Cubase
        try:
            keys_result = make_api_request('keys', method='GET')
            if keys_result and isinstance(keys_result, dict) and key_id in keys_result:
                key_data = keys_result[key_id]
                key_data['id'] = key_id
                logger.info(f"Found key {key_id} in user's own keys")
        except Exception as e:
            logger.warning(f"Failed to get key from user's keys: {e}")
        
        # Nếu chưa thấy, thử tìm trong keys_s1 (Studio One Pro) của user hiện tại
        if not key_data:
            try:
                keys_s1_result = make_api_request('keys_s1', method='GET')
                if keys_s1_result and isinstance(keys_s1_result, dict) and key_id in keys_s1_result:
                    key_data = keys_s1_result[key_id]
                    key_data['id'] = key_id
                    key_data.setdefault('software_type', 'Studio One Pro')
                    logger.info(f"Found key {key_id} in user's S1 keys")
            except Exception as e:
                logger.warning(f"Failed to get key from user's S1 keys: {e}")
        
        # Nếu admin và chưa tìm thấy key, tìm trong tất cả users
        if not key_data and user_role == 'admin':
            try:
                # Admin: tìm key trong tất cả users
                logger.info(f"Admin searching for key {key_id} in all users (Cubase + S1)")
                
                # 1) Thử keys_s1?all=true trước (nhanh hơn)
                try:
                    all_s1 = make_api_request('keys_s1?all=true', method='GET')
                    if all_s1 and isinstance(all_s1, dict) and key_id in all_s1:
                        key_data = all_s1[key_id]
                        key_data['id'] = key_id
                        key_data.setdefault('software_type', 'Studio One Pro')
                        logger.info(f"Admin found key {key_id} in all S1 keys")
                except Exception as e:
                    logger.warning(f"Failed to get keys_s1?all=true: {e}")
                
                # 2) Nếu vẫn chưa thấy, duyệt qua employees (Cubase)
                if not key_data:
                    employees_result = make_api_request('admin/employees', method='GET')
                    if employees_result and isinstance(employees_result, dict):
                        # Kiểm tra format response
                        if 'employees' in employees_result:
                            employees_data = employees_result['employees']
                        else:
                            employees_data = employees_result
                        
                        # Tìm key trong từng user
                        for username, user_info in employees_data.items():
                            if not username or username == 'employees':
                                continue
                                
                            try:
                                # Cubase keys
                                user_keys_result = make_api_request(f'admin/employees/{username}/keys', method='GET')
                                if user_keys_result and isinstance(user_keys_result, dict) and key_id in user_keys_result:
                                    key_data = user_keys_result[key_id]
                                    key_data['id'] = key_id
                                    key_data['owner_username'] = username  # Lưu info về owner
                                    logger.info(f"Admin found key {key_id} in user {username} (Cubase)")
                                    break
                                
                                # S1 keys for this user
                                if not key_data:
                                    user_keys_s1 = make_api_request(f'admin/employees/{username}/keys_s1', method='GET')
                                    if user_keys_s1 and isinstance(user_keys_s1, dict) and key_id in user_keys_s1:
                                        key_data = user_keys_s1[key_id]
                                        key_data['id'] = key_id
                                        key_data['owner_username'] = username
                                        key_data.setdefault('software_type', 'Studio One Pro')
                                        logger.info(f"Admin found key {key_id} in user {username} (S1)")
                                        break
                            except Exception as e:
                                logger.warning(f"Failed to get keys for user {username}: {e}")
                                continue
                            
            except Exception as e:
                logger.error(f"Admin failed to search for key {key_id}: {e}")
        
        if not key_data:
            logger.error(f"Key {key_id} not found")
            flash('Key không tồn tại!', 'error')
            return redirect(url_for('view_keys'))
        
        # Debug: log key_data để xem có vấn đề gì không
        logger.info(f"Retrieved key_data keys: {list(key_data.keys()) if isinstance(key_data, dict) else 'not dict'}")
        
        # Clean key_data trước khi process để tránh encoding issues
        try:
            cleaned_key_data = {}
            for k, v in key_data.items():
                if isinstance(v, str):
                    # Clean string values
                    cleaned_v = v.encode('utf-8', errors='ignore').decode('utf-8')
                    cleaned_key_data[k] = cleaned_v
                elif isinstance(v, dict):
                    # Clean dict values recursively
                    cleaned_dict = {}
                    for dk, dv in v.items():
                        if isinstance(dv, str):
                            cleaned_dict[dk] = dv.encode('utf-8', errors='ignore').decode('utf-8')
                        else:
                            cleaned_dict[dk] = dv
                    cleaned_key_data[k] = cleaned_dict
                else:
                    cleaned_key_data[k] = v
            key_data = cleaned_key_data
            logger.info(f"Key data cleaned successfully")
        except Exception as e:
            logger.error(f"Error cleaning key_data: {e}")
            # Fallback: use original data
            pass
        
        # Kiểm tra quyền sửa key
        username = session.get('username')
        created_by = key_data.get('created_by')
        owner_username = key_data.get('owner_username')  # Từ admin search
        
        # Admin có thể sửa tất cả key, user chỉ sửa key do mình tạo
        if user_role != 'admin':
            # User thường: chỉ được sửa key do mình tạo
            if created_by != username:
                flash('Bạn chỉ có thể sửa key do mình tạo!', 'error')
                return redirect(url_for('view_keys'))
        else:
            # Admin: có thể sửa tất cả key
            logger.info(f"Admin {username} editing key {key_id} of user {owner_username or created_by}")
            
        # Xử lý machine_info/hardware_info với error handling
        try:
            machine_info = key_data.get('machine_info') or key_data.get('hardware_info', {})
            if machine_info:
                key_data['machine_info'] = machine_info
                key_data['hardware_info'] = machine_info
        except Exception as e:
            logger.warning(f"Error processing machine_info: {e}")
            key_data['machine_info'] = {}
            key_data['hardware_info'] = {}
        
        # Clean up key_data để tránh encoding issues
        try:
            # Convert key_data thành clean format
            clean_key_data = {}
            for k, v in key_data.items():
                if isinstance(v, str):
                    # Clean string data để tránh encoding issues
                    clean_key_data[k] = v.encode('utf-8', errors='ignore').decode('utf-8')
                else:
                    clean_key_data[k] = v
            key_data = clean_key_data
        except Exception as e:
            logger.warning(f"Error cleaning key_data: {e}")
        
        if request.method == 'POST':
            # Debug: Log toàn bộ form data
            logger.info(f"=== FORM DATA DEBUG ===")
            logger.info(f"request.form: {dict(request.form)}")
            logger.info(f"=== END FORM DATA DEBUG ===")
            
            # Lấy dữ liệu từ form - di chuyển ra ngoài để tất cả case đều dùng được
            customer_name = request.form.get('customer_name', '').strip()
            software_type = request.form.get('software_type', '').strip()
            duration = request.form.get('duration', '').strip()
            status = request.form.get('status', 'inactive')
            expiry_date = request.form.get('expiry_date', '').strip()
            
            # Kiểm tra xem có tick "Thay đổi cài đặt Pro" không
            should_update_pro = request.form.get('should_update_pro') == 'true'
            
            # Tính năng Pro - chỉ xử lý khi tick "Thay đổi cài đặt Pro"
            is_pro = request.form.get('is_pro') == 'on'
            pro_duration = request.form.get('pro_duration', 'Không có').strip()
            pro_expires_date = request.form.get('pro_expires_date', '').strip()
            pro_expires_time = request.form.get('pro_expires_time', '23:59').strip()
            
            # Debug logging
            logger.info(f"Form data received - customer_name: {customer_name}, software_type: {software_type}, duration: {duration}, status: {status}, expiry_date: {expiry_date}")
            logger.info(f"Pro update control - should_update_pro: {should_update_pro}")
            logger.info(f"Pro data - is_pro: {is_pro}, pro_duration: {pro_duration}, pro_expires_date: {pro_expires_date}, pro_expires_time: {pro_expires_time}")
            logger.info(f"Form raw is_pro value: {request.form.get('is_pro')}")
            logger.info(f"Existing key_data pro_expires_at: {key_data.get('pro_expires_at')}")
            
            # Validate common fields
            if not customer_name:
                flash('Tên khách hàng không được để trống!', 'error')
                return render_template('edit_key.html', key=key_data, key_id=key_id)
            
            if not software_type:
                flash('Phần mềm không được để trống!', 'error')
                return render_template('edit_key.html', key=key_data, key_id=key_id)
            
            # Prepare base update data
            update_data = {
                'customer_name': customer_name,
                'software_type': software_type,
                'duration': duration,
                'status': status
            }
            
            # Chỉ cập nhật thông tin Pro nếu user tick checkbox "Thay đổi cài đặt Pro"
            if should_update_pro:
                logger.info("User requested to update Pro settings")
                update_data['is_pro'] = is_pro
                update_data['pro_duration'] = pro_duration if is_pro else 'Không có'
            else:
                logger.info("User did not request Pro update, keeping existing Pro settings")
                # Giữ nguyên các giá trị Pro hiện tại
                update_data['is_pro'] = key_data.get('is_pro', False)
                update_data['pro_duration'] = key_data.get('pro_duration', 'Không có')
                update_data['pro_expires_at'] = key_data.get('pro_expires_at')
            
            # Validate và thêm expiry_date nếu có
            if expiry_date:
                try:
                    # Validate date format
                    datetime.strptime(expiry_date, '%Y-%m-%d')
                    update_data['expiry_date'] = expiry_date
                except ValueError:
                    flash('Định dạng ngày hết hạn không hợp lệ! Vui lòng sử dụng định dạng YYYY-MM-DD', 'error')
                    return render_template('edit_key.html', key=key_data, key_id=key_id)
            
            # Thêm status activation
            if status == 'activated':
                update_data['is_activated'] = True
                update_data['activated'] = True
            else:
                update_data['is_activated'] = False
                update_data['activated'] = False
            
            # Thêm pro_expires_at nếu có Pro và user tick thay đổi
            if should_update_pro and is_pro and pro_duration != 'Không có':
                try:
                    if pro_duration == 'Tùy chỉnh':
                        # Sử dụng ngày tùy chỉnh
                        if pro_expires_date:
                            # Validate date format
                            datetime.strptime(pro_expires_date, '%Y-%m-%d')
                            
                            # Combine date and time
                            pro_expires_datetime = f"{pro_expires_date} {pro_expires_time}"
                            
                            # Validate combined datetime
                            datetime.strptime(pro_expires_datetime, '%Y-%m-%d %H:%M')
                            
                            update_data['pro_expires_at'] = pro_expires_datetime + ':00'  # Add seconds
                            logger.info(f"Custom pro_expires_at to be sent: {update_data['pro_expires_at']}")
                        else:
                            flash('Vui lòng chọn ngày hết hạn Pro khi sử dụng tùy chỉnh!', 'error')
                            return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
                    else:
                        # Tính pro_expires_at dựa trên pro_duration có sẵn
                        # Nếu key đang còn Pro chưa hết hạn, cộng dồn từ ngày Pro cũ
                        current_time = get_vietnam_time()
                        existing_pro_expires = key_data.get('pro_expires_at')
                        base_date = current_time  # Mặc định tính từ ngày hiện tại
                        
                        if existing_pro_expires:
                            try:
                                # Parse ngày Pro cũ
                                existing_pro_date = parse_datetime_any(existing_pro_expires, current_time.tzinfo)
                                logger.info(f"Parsed existing_pro_expires: {existing_pro_expires} -> {existing_pro_date}")
                                if existing_pro_date and existing_pro_date > current_time:
                                    # Pro cũ chưa hết hạn -> cộng dồn từ ngày Pro cũ
                                    base_date = existing_pro_date
                                    logger.info(f"Pro còn hiệu lực đến {existing_pro_expires}, sẽ cộng dồn thời gian từ ngày này")
                                else:
                                    logger.info(f"Pro đã hết hạn hoặc không hợp lệ, tính từ ngày hiện tại")
                            except Exception as e:
                                logger.warning(f"Không thể parse pro_expires_at cũ: {e}, tính từ ngày hiện tại")
                                import traceback
                                logger.warning(f"Traceback: {traceback.format_exc()}")
                        
                        logger.info(f"About to calculate pro_expires_at - duration: {pro_duration}, base_date: {base_date}")
                        pro_exp_date = calculate_expiration_date(pro_duration, base_date)
                        if pro_exp_date:
                            update_data['pro_expires_at'] = pro_exp_date.strftime('%Y-%m-%d %H:%M:%S')
                            logger.info(f"✅ Calculated pro_expires_at (base: {base_date}, duration: {pro_duration}): {update_data['pro_expires_at']}")
                        else:
                            logger.error(f"❌ calculate_expiration_date returned None for duration: {pro_duration}")
                except ValueError as ve:
                    flash(f'Định dạng ngày hết hạn Pro không hợp lệ: {ve}', 'error')
                    return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
                except Exception as e:
                    logger.error(f"Error processing pro expiration: {e}")
                    flash(f'Lỗi xử lý thời hạn Pro: {str(e)}', 'error')
                    return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
            elif should_update_pro and (not is_pro or pro_duration == 'Không có'):
                # Nếu user tick update nhưng không chọn Pro, xóa thông tin Pro
                update_data['pro_expires_at'] = None
                logger.info("Removing Pro settings as requested by user")
            
            # Special handling for admin editing other user's key
            if user_role == 'admin' and key_data.get('owner_username'):
                logger.info(f"Admin {username} updating key {key_id} - allowing all fields to be updated")
            logger.info(f"Updating key {key_id} with data: {update_data}")
            
            # Gọi API để cập nhật key - Admin và user đều dùng cùng API
            try:
                logger.info(f"Calling API to update key {key_id}")
                logger.info(f"Update data: {update_data}")
                
                # Xác định endpoint dựa trên loại key (SOPR- vs khác)
                key_value = key_data.get('key', '')
                if key_value.startswith('SOPR-') or software_type == 'Studio One Pro':
                    api_endpoint = f"{API_URL}/keys_s1/{key_id}"
                    logger.info(f"Using Studio One Pro endpoint: {api_endpoint}")
                else:
                    api_endpoint = f"{API_URL}/keys/{key_id}"
                    logger.info(f"Using Cubase endpoint: {api_endpoint}")
                
                # Gọi API chính để cập nhật key
                api_response = requests.put(
                    api_endpoint,
                    json=update_data,
                    headers={'Authorization': f'Bearer {session.get("token")}'},
                    verify=False,
                    timeout=10
                )
                
                logger.info(f"API response status: {api_response.status_code}")
                logger.info(f"API response content: {api_response.text[:500]}")
                
                if api_response.status_code == 200:
                    logger.info("Key updated successfully")
                    flash('Cập nhật key thành công!', 'success')
                    
                    # Redirect về trang phù hợp
                    if from_user and source == 'edit_user':
                        return redirect(url_for('edit_user', user_id=from_user))
                    else:
                        return redirect(url_for('view_keys'))
                else:
                    logger.error(f"API error: {api_response.status_code}")
                    try:
                        error_data = safe_decode_response(api_response)
                        error_msg = error_data.get('message', f'HTTP {api_response.status_code}') if error_data else f'HTTP {api_response.status_code}'
                        logger.error(f"Error message: {error_msg}")
                        flash(f'Lỗi cập nhật key: {error_msg}', 'error')
                    except Exception as decode_err:
                        logger.error(f"Failed to decode error response: {decode_err}")
                        flash(f'Lỗi cập nhật key: HTTP {api_response.status_code}', 'error')
                    
                    return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
                    
            except Exception as e:
                logger.error(f"Exception calling API: {e}")
                flash(f'Lỗi kết nối API: {str(e)}', 'error')
                return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
        
        return render_template('edit_key_clean.html', key=key_data, key_id=key_id)
        
    except Exception as e:
        logger.error(f"Edit key error: {e}")
        flash(f'Lỗi khi chỉnh sửa key: {str(e)}', 'error')
        return redirect(url_for('view_keys'))

def _calculate_monthly_stats(keys_to_process, stats, current_time):
    """Tính toán thống kê key theo tháng cho dashboard"""
    try:
        # Khởi tạo dictionary để đếm key theo tháng
        monthly_counts = {}
        monthly_pro_counts = {}
        
        current_year = current_time.year
        current_month = current_time.month
        
        logger.info(f"Calculating monthly stats for {current_year}/{current_month:02d}")
        
        # Lặp qua từng key để tính thống kê
        for key_data in keys_to_process:
            try:
                # Lấy ngày tạo key
                created_date_str = (key_data.get('created_at') or 
                                  key_data.get('created_date') or 
                                  key_data.get('date_created'))
                
                if not created_date_str:
                    continue
                    
                # Parse ngày tạo
                created_date = parse_datetime_any(created_date_str, current_time.tzinfo)
                
                if not created_date:
                    logger.warning(f"Could not parse date: {created_date_str}")
                    continue
                    
                # Chỉ tính key của năm hiện tại
                if created_date.year != current_year:
                    continue
                
                month_key = created_date.month
                logger.debug(f"Key created in month {month_key}/{created_date.year}")
                
                # Đếm tổng key theo tháng
                if month_key not in monthly_counts:
                    monthly_counts[month_key] = 0
                    monthly_pro_counts[month_key] = 0
                
                monthly_counts[month_key] += 1
                
                # Kiểm tra xem có phải key Pro không
                try:
                    is_pro = _is_key_pro(key_data)
                    if is_pro:
                        monthly_pro_counts[month_key] += 1
                except Exception as pro_err:
                    logger.error(f"Error checking pro status for key {key_data.get('id', 'unknown')}: {pro_err}")
                    
            except Exception as e:
                logger.error(f"Error processing key for monthly stats: {e}")
                continue
        
        # Gán dữ liệu vào stats - Tháng hiện tại (10/2025)
        stats['current_month_keys'] = monthly_counts.get(current_month, 0)
        stats['current_month_pro'] = monthly_pro_counts.get(current_month, 0)
        stats['monthly_total'] = stats['current_month_keys']
        stats['monthly_pro'] = stats['current_month_pro']
        
        # Tháng trước (tháng 9 nếu hiện tại là tháng 10)
        last_month = current_month - 1 if current_month > 1 else 12
        stats['last_month_keys'] = monthly_counts.get(last_month, 0)
        stats['last_month_pro'] = monthly_pro_counts.get(last_month, 0)
        
        # Các tháng trước đó (chỉ trong năm hiện tại)
        # Nếu hiện tại là tháng 10/2025:
        # month_2 = tháng 8/2025 (10-2=8)
        # month_3 = tháng 7/2025 (10-3=7) 
        # month_4 = tháng 6/2025 (10-4=6)
        # month_5 = tháng 5/2025 (10-5=5)
        for i in range(2, 6):
            month_idx = current_month - i
            if month_idx > 0:  # Chỉ lấy tháng trong năm hiện tại
                stats[f'month_{i}_keys'] = monthly_counts.get(month_idx, 0)
                stats[f'month_{i}_pro'] = monthly_pro_counts.get(month_idx, 0)
            else:
                # Nếu vượt qua đầu năm, set = 0
                stats[f'month_{i}_keys'] = 0
                stats[f'month_{i}_pro'] = 0
        
        # Tính toán thống kê tổng hợp
        total_year_keys = sum(monthly_counts.values())
        total_year_pro = sum(monthly_pro_counts.values())
        
        stats['yearly_total'] = total_year_keys
        stats['yearly_pro'] = total_year_pro
        
        # Tính tỷ lệ và trung bình
        if total_year_keys > 0:
            stats['yearly_pro_percentage'] = round((total_year_pro / total_year_keys) * 100, 1)
        
        if stats['monthly_total'] > 0:
            stats['pro_percentage'] = round((stats['monthly_pro'] / stats['monthly_total']) * 100, 1)
        
        # Tính trung bình (chỉ tính từ tháng 1 đến tháng hiện tại)
        months_passed = current_month
        if months_passed > 0:
            stats['monthly_average'] = round(total_year_keys / months_passed, 1)
        
        # Tìm tháng có nhiều key nhất
        if monthly_counts:
            peak_month_num = max(monthly_counts, key=monthly_counts.get)
            peak_month_names = ['', 'Tháng 1', 'Tháng 2', 'Tháng 3', 'Tháng 4', 'Tháng 5', 
                              'Tháng 6', 'Tháng 7', 'Tháng 8', 'Tháng 9', 'Tháng 10', 'Tháng 11', 'Tháng 12']
            stats['peak_month'] = peak_month_names[peak_month_num] if peak_month_num <= 12 else 'Tháng 8'
            stats['peak_month_total'] = monthly_counts[peak_month_num]
        
        # Tìm tháng có nhiều Pro nhất
        if monthly_pro_counts:
            max_pro_month_num = max(monthly_pro_counts, key=monthly_pro_counts.get)
            peak_month_names = ['', 'Tháng 1', 'Tháng 2', 'Tháng 3', 'Tháng 4', 'Tháng 5', 
                              'Tháng 6', 'Tháng 7', 'Tháng 8', 'Tháng 9', 'Tháng 10', 'Tháng 11', 'Tháng 12']
            stats['max_pro_month'] = peak_month_names[max_pro_month_num] if max_pro_month_num <= 12 else 'Tháng 8'
        
            # Tính tỷ lệ tăng trưởng so với tháng trước
        if stats['last_month_keys'] > 0:
            stats['growth_rate'] = round(((stats['current_month_keys'] - stats['last_month_keys']) / stats['last_month_keys']) * 100, 1)
        else:
            stats['growth_rate'] = 0 if stats['current_month_keys'] == 0 else 100
        
        # Debug log chi tiết
        logger.info(f"Monthly counts by month: {dict(monthly_counts)}")
        logger.info(f"Monthly pro counts by month: {dict(monthly_pro_counts)}")
        logger.info(f"Current month ({current_month}): {stats['current_month_keys']} keys, {stats['current_month_pro']} pro")
        logger.info(f"Last month ({last_month}): {stats['last_month_keys']} keys, {stats['last_month_pro']} pro")
        for i in range(2, 6):
            month_idx = current_month - i
            if month_idx > 0:
                logger.info(f"Month-{i} ({month_idx}): {stats[f'month_{i}_keys']} keys, {stats[f'month_{i}_pro']} pro")
            else:
                logger.info(f"Month-{i} (N/A - before year start): 0 keys, 0 pro")
        logger.info(f"Monthly stats calculated: current={stats['current_month_keys']}, last={stats['last_month_keys']}, yearly={stats['yearly_total']}")
        
    except Exception as e:
        logger.error(f"Error calculating monthly stats: {e}")
        logger.error(f"Traceback: {traceback.format_exc()}")

def _is_key_pro(key_data):
    """Kiểm tra xem key có phải là Pro không"""
    try:
        if not isinstance(key_data, dict):
            logger.warning(f"key_data is not dict: {type(key_data)}")
            return False
            
        # Kiểm tra các field có thể chỉ Pro
        is_pro_field = key_data.get('is_pro', False)
        pro_field = key_data.get('pro', False)
        pro_duration = key_data.get('pro_duration', '')
        pro_expires_at = key_data.get('pro_expires_at', '')
        
        # Nếu có field is_pro hoặc pro = True
        if is_pro_field or pro_field:
            return True
        
        # Nếu có pro_duration hợp lệ (không phải 'Không có' hoặc rỗng)
        if pro_duration and str(pro_duration).strip() and str(pro_duration).strip() != 'Không có':
            return True
            
        # Nếu có ngày hết hạn Pro
        if pro_expires_at and str(pro_expires_at).strip():
            return True
            
        # Kiểm tra trong description hoặc notes
        try:
            description = str(key_data.get('description', '')).lower()
            notes = str(key_data.get('notes', '')).lower()
            
            if 'pro' in description or 'pro' in notes:
                return True
        except Exception as desc_err:
            logger.warning(f"Error checking description/notes for pro: {desc_err}")
        
        return False
        
    except Exception as e:
        logger.error(f"Error checking if key is pro: {e}")
        logger.error(f"Key data: {key_data}")
        return False

@app.route('/api/keys_by_month')
@login_required
def api_keys_by_month():
    """API endpoint để lấy danh sách key theo tháng cho modal"""
    try:
        # Lấy tham số tháng từ query string
        month = request.args.get('month')  # Format: YYYY-MM
        key_type = request.args.get('type', 'all')  # all, pro, normal
        status_filter = request.args.get('status', 'all')  # all, active, inactive, expired
        
        if not month:
            return jsonify({'error': 'Month parameter is required'}), 400
        
        username = session.get('username')
        user_role = session.get('role')
        
        # Gọi API để lấy danh sách keys
        if user_role == 'admin':
            result = make_api_request('keys?all=true', method='GET')
        else:
            result = make_api_request('keys', method='GET')
        
        if not result:
            return jsonify({'keys': [], 'total': 0, 'message': 'Không thể lấy dữ liệu từ server'})
        
        # Xử lý và lọc keys theo tháng
        filtered_keys = []
        current_time = get_vietnam_time()
        
        # Parse month để lọc
        try:
            year, month_num = month.split('-')
            year = int(year)
            month_num = int(month_num)
        except ValueError:
            return jsonify({'error': 'Invalid month format. Use YYYY-MM'}), 400
        
        # Xử lý dữ liệu keys
        keys_data = []
        if isinstance(result, list):
            keys_data = result
        elif isinstance(result, dict):
            for key_id, key_data in result.items():
                if isinstance(key_data, dict):
                    key_data['id'] = key_id
                    keys_data.append(key_data)
        
        # Lọc keys theo tháng
        for key_data in keys_data:
            try:
                # Lấy ngày tạo key
                created_at = key_data.get('created_at') or key_data.get('created_date', '')
                if not created_at:
                    continue
                
                # Parse ngày tạo
                if isinstance(created_at, str):
                    try:
                        # Thử các format khác nhau
                        if 'T' in created_at:
                            created_date = datetime.fromisoformat(created_at.replace('Z', '+00:00'))
                        else:
                            try:
                                created_date = datetime.strptime(created_at, "%Y-%m-%d %H:%M:%S")
                            except ValueError:
                                created_date = datetime.strptime(created_at, "%Y-%m-%d")
                    except ValueError:
                        # Thử format khác
                        try:
                            created_date = datetime.strptime(created_at, "%Y-%m-%d")
                        except ValueError:
                            continue
                else:
                    created_date = created_at
                
                # Kiểm tra tháng
                if created_date.year == year and created_date.month == month_num:
                    # Chuẩn bị dữ liệu key
                    key_info = {
                        'id': key_data.get('id', ''),
                        'key': key_data.get('key', ''),
                        'customer_name': key_data.get('customer_name', 'N/A'),
                        'software_type': key_data.get('software_type', 'N/A'),
                        'duration': key_data.get('duration', 'N/A'),
                        'created_at': created_at,
                        'created_date': created_date.strftime("%d/%m/%Y %H:%M"),
                        
                        # Thêm thông tin ngày hết hạn key thường
                        'expires_at': key_data.get('expires_at', ''),
                        'expired_date': key_data.get('expired_date', ''),
                        'expiry_date': key_data.get('expiry_date', ''),
                        'expire_date': key_data.get('expire_date', ''),
                    }
                    
                    # Tính trạng thái và loại key
                    key_info['status'] = _get_key_status(key_data, current_time)
                    key_info['is_pro'] = _is_key_pro(key_data)
                    
                    # Kiểm tra trạng thái Pro chi tiết
                    pro_status = _get_pro_status(key_data, current_time)
                    key_info['pro_status'] = pro_status['status']  # 'active', 'expired', 'none'
                    key_info['pro_expired'] = pro_status['expired']
                    key_info['type'] = pro_status['display_text']  # 'Pro', 'Pro (Hết hạn)', 'Thường'
                    
                    # Thêm thông tin Pro nếu có
                    if key_info['is_pro']:
                        key_info['pro_duration'] = key_data.get('pro_duration', 'N/A')
                        
                        # Tìm ngày hết hạn Pro từ tất cả các trường có thể
                        pro_expires_at = None
                        pro_expire_fields = [
                            'pro_expires_at', 'pro_expiry_date', 'pro_expire_date', 
                            'pro_end_date', 'pro_expiration_date', 'pro_expired_at',
                            'proExpiry', 'proExpiryDate', 'pro_duration_end'
                        ]
                        
                        # Debug: In ra tất cả các trường có trong key_data
                        logger.info(f"Key {key_data.get('key', key_data.get('id'))} fields: {list(key_data.keys())}")
                        
                        for field in pro_expire_fields:
                            value = key_data.get(field)
                            if value and value != '' and value != 'null' and value is not None:
                                pro_expires_at = value
                                key_info['pro_expires_at'] = value
                                key_info['pro_expiry_date'] = value  # Backup field
                                key_info['pro_expire_date'] = value  # Backup field
                                logger.info(f"✓ Found Pro expiry in field '{field}': {value}")
                                break
                        
                        # Nếu vẫn không tìm thấy, kiểm tra thêm các pattern khác
                        if not pro_expires_at:
                            # Kiểm tra các trường có chứa 'pro' và 'expir'
                            for key_field, value in key_data.items():
                                if ('pro' in key_field.lower() and 
                                    ('expir' in key_field.lower() or 'end' in key_field.lower() or 'date' in key_field.lower()) and
                                    value and value != '' and value != 'null' and value is not None):
                                    pro_expires_at = value
                                    key_info['pro_expires_at'] = value
                                    key_info['pro_expiry_date'] = value
                                    key_info['pro_expire_date'] = value
                                    logger.info(f"✓ Found Pro expiry in dynamic field '{key_field}': {value}")
                                    break
                        
                        # Nếu vẫn không tìm thấy, set empty
                        if not pro_expires_at:
                            key_info['pro_expires_at'] = ''
                            key_info['pro_expiry_date'] = ''
                            key_info['pro_expire_date'] = ''
                            logger.warning(f"⚠ No Pro expiry date found for Pro key {key_data.get('key', key_data.get('id'))}")
                        
                        logger.info(f"Pro key final details: pro_expires_at={key_info.get('pro_expires_at')}, "
                                   f"pro_duration={key_info['pro_duration']}, pro_status={key_info['pro_status']}")
                        
                    else:
                        # Đảm bảo non-Pro keys cũng có các trường này để frontend không bị lỗi
                        key_info['pro_expires_at'] = ''
                        key_info['pro_duration'] = 'N/A'
                        key_info['pro_expiry_date'] = ''
                        key_info['pro_expire_date'] = ''
                    
                    # Debug log
                    logger.info(f"Processing key {key_info.get('key', key_info.get('id'))}: "
                               f"is_pro={key_info['is_pro']}, type={key_info['type']}, "
                               f"pro_status={key_info['pro_status']}, pro_expired={key_info['pro_expired']}, "
                               f"pro_expires_at={key_info.get('pro_expires_at')}")
                    
                    # Áp dụng bộ lọc
                    if key_type != 'all':
                        if key_type == 'pro' and not key_info['is_pro']:
                            continue
                        elif key_type == 'normal' and key_info['is_pro']:
                            continue
                    
                    if status_filter != 'all':
                        if status_filter != key_info['status']:
                            continue
                    

                    filtered_keys.append(key_info)
                    
            except Exception as e:
                logger.error(f"Error processing key for month filter: {e}")
                continue
        
        # Sắp xếp theo ngày tạo mới nhất
        filtered_keys.sort(key=lambda x: x.get('created_at', ''), reverse=True)
        
        return jsonify({
            'keys': filtered_keys,
            'total': len(filtered_keys),
            'month': month,
            'filters': {
                'type': key_type,
                'status': status_filter
            }
        })
        
    except Exception as e:
        logger.error(f"API keys by month error: {e}")
        return jsonify({'error': 'Internal server error', 'message': str(e)}), 500

@app.route('/api/export_keys_excel')
@login_required
def api_export_keys_excel():
    """API endpoint để xuất danh sách key ra file Excel với section riêng cho gia hạn Pro"""
    try:
        # Lấy tham số từ query string
        month = request.args.get('month')  # Format: YYYY-MM
        key_type = request.args.get('type', 'all')  # all, pro, normal
        status_filter = request.args.get('status', 'all')  # all, active, inactive, expired
        
        if not month:
            return jsonify({'error': 'Month parameter is required'}), 400
        
        username = session.get('username')
        user_role = session.get('role')
        
        # Gọi API để lấy danh sách keys
        if user_role == 'admin':
            result = make_api_request('keys?all=true', method='GET')
        else:
            result = make_api_request('keys', method='GET')
        
        if not result:
            return jsonify({'error': 'Không thể lấy dữ liệu từ server'}), 500
        
        # Xử lý và lọc keys theo tháng
        current_time = get_vietnam_time()
        
        # Parse month để lọc
        try:
            year, month_num = month.split('-')
            year = int(year)
            month_num = int(month_num)
        except ValueError:
            return jsonify({'error': 'Invalid month format. Use YYYY-MM'}), 400
        
        # Xử lý dữ liệu keys
        keys_data = []
        if isinstance(result, list):
            keys_data = result
        elif isinstance(result, dict):
            for key_id, key_data in result.items():
                if isinstance(key_data, dict):
                    key_data['id'] = key_id
                    keys_data.append(key_data)
        
        # Phân loại keys: Tháng hiện tại vs Gia hạn Pro từ tháng trước
        main_month_keys = []  # Key tạo trong tháng hiện tại
        pro_renewal_keys = []  # Key tạo trước đó nhưng gia hạn Pro trong tháng báo cáo
        
        prev_month = month_num - 1 if month_num > 1 else 12
        prev_year = year if month_num > 1 else year - 1

        # Khoảng thời gian của tháng báo cáo (VN timezone)
        # start: YYYY-MM-01 00:00:00, end: tháng kế tiếp 01 00:00:00
        try:
            tz = current_time.tzinfo
            report_start = datetime(year, month_num, 1, 0, 0, 0, tzinfo=tz)
            next_month = month_num + 1
            next_month_year = year + 1 if next_month == 13 else year
            next_month = 1 if next_month == 13 else next_month
            report_end = datetime(next_month_year, next_month, 1, 0, 0, 0, tzinfo=tz)
        except Exception:
            report_start = None
            report_end = None

        def _parse_dt_any(value):
            """Parse nhiều định dạng datetime, trả về aware datetime hoặc None."""
            if not value:
                return None
            try:
                if isinstance(value, datetime):
                    return value if value.tzinfo else value.replace(tzinfo=current_time.tzinfo)
                s = str(value)
                if 'T' in s:
                    return datetime.fromisoformat(s.replace('Z', '+00:00'))
                for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y"):
                    try:
                        dt = datetime.strptime(s, fmt)
                        return dt if dt.tzinfo else dt.replace(tzinfo=current_time.tzinfo)
                    except ValueError:
                        continue
            except Exception:
                return None
            return None

        def _infer_upgrade_from_expiry_and_duration(expiry_dt, duration_text):
            """Suy luận thời điểm kích hoạt Pro từ ngày hết hạn và thời hạn. Dùng xấp xỉ theo ngày.
            Trả về datetime hoặc None."""
            if not expiry_dt or not duration_text:
                return None
            # Chuẩn hóa
            duration = str(duration_text).strip().lower()
            days = None
            if '7' in duration:
                days = 7
            elif '1 tháng' in duration or duration == '1 thang' or duration == '1 tháng':
                days = 30
            elif '3 tháng' in duration or '3 thang' in duration:
                days = 90
            elif '6 tháng' in duration or '6 thang' in duration:
                days = 180
            elif '1 năm' in duration or '1 nam' in duration:
                days = 365
            elif 'vĩnh viễn' in duration or 'vinh vien' in duration:
                # Không suy luận được thời điểm bắt đầu rõ ràng
                return None
            if days is None:
                return None
            try:
                return expiry_dt - timedelta(days=days)
            except Exception:
                return None
        
        for key_data in keys_data:
            try:
                # Lấy ngày tạo key
                created_at = key_data.get('created_at') or key_data.get('created_date', '')
                if not created_at:
                    continue
                
                # Parse ngày tạo
                created_date = None
                if isinstance(created_at, str):
                    try:
                        if 'T' in created_at:
                            created_date = datetime.fromisoformat(created_at.replace('Z', '+00:00'))
                        else:
                            try:
                                created_date = datetime.strptime(created_at, "%Y-%m-%d %H:%M:%S")
                            except ValueError:
                                created_date = datetime.strptime(created_at, "%Y-%m-%d")
                    except ValueError:
                        try:
                            created_date = datetime.strptime(created_at, "%Y-%m-%d")
                        except ValueError:
                            continue
                else:
                    created_date = created_at
                
                if not created_date:
                    continue
                
                # Chuẩn bị dữ liệu key
                key_info = {
                    'id': key_data.get('id', ''),
                    'key': key_data.get('key', ''),
                    'customer_name': key_data.get('customer_name', 'N/A'),
                    'software_type': key_data.get('software_type', 'N/A'),
                    'duration': key_data.get('duration', 'N/A'),
                    'created_at': created_at,
                    'created_date': created_date.strftime("%d/%m/%Y"),
                    'created_datetime': created_date,
                }
                
                # Tính trạng thái và loại key
                key_info['status'] = _get_key_status(key_data, current_time)
                key_info['is_pro'] = _is_key_pro(key_data)
                
                # Kiểm tra trạng thái Pro chi tiết
                pro_status = _get_pro_status(key_data, current_time)
                key_info['pro_status'] = pro_status['status']  # 'active', 'expired', 'none'
                key_info['pro_expired'] = pro_status['expired']
                key_info['type'] = pro_status['display_text']  # 'Pro', 'Pro (Hết hạn)', 'Thường'
                
                # Thêm thông tin Pro
                if key_info['is_pro']:
                    key_info['pro_duration'] = key_data.get('pro_duration', 'N/A')
                    key_info['pro_expires_at'] = key_data.get('pro_expires_at', '')
                else:
                    key_info['pro_duration'] = 'N/A'
                    key_info['pro_expires_at'] = ''
                
                # Phân loại key
                is_current_month_key = (created_date.year == year and created_date.month == month_num)
                # Key được tạo TRƯỚC tháng báo cáo (bất kể tháng nào, không chỉ tháng trước)
                is_older_key = not is_current_month_key and (
                    created_date.year < year or 
                    (created_date.year == year and created_date.month < month_num)
                )
                
                # =====================================================================
                # LOGIC XÁC ĐỊNH GIA HẠN PRO - XỬ LÝ TẤT CẢ CÁC TRƯỜNG HỢP
                # =====================================================================
                # Trường hợp cần tính vào "Gia Hạn Pro":
                # 1. Key cũ + có Pro hiện tại + gia hạn trong tháng báo cáo
                # 2. Key cũ + có Pro hiện tại + KHÔNG XÁC ĐỊNH được thời điểm gia hạn
                #    (để tránh thất thoát, sẽ tính vào tháng báo cáo nếu Pro còn hiệu lực)
                # =====================================================================
                
                is_pro_renewed_this_month = False
                upgraded_at = None
                renewal_source = None  # Để debug: nguồn xác định thời điểm gia hạn
                
                if is_older_key and key_info['is_pro']:
                    try:
                        # BƯỚC 1: Ưu tiên dùng thời điểm nâng cấp Pro lưu trong dữ liệu
                        # CHÚ Ý: KHÔNG dùng last_modified vì nó có thể bị cập nhật khi sử dụng key
                        upgrade_fields = ['pro_upgraded_at', 'pro_activated_at', 'pro_enabled_at']
                        for f in upgrade_fields:
                            field_value = key_data.get(f)
                            if field_value:
                                upgraded_at = _parse_dt_any(field_value)
                                if upgraded_at:
                                    renewal_source = f"field:{f}"
                                    logger.debug(f"Key {key_info['key']}: Found upgrade date from field '{f}': {upgraded_at}")
                                    break

                        # BƯỚC 2: Suy luận từ ngày hết hạn Pro và thời hạn
                        # Chỉ suy luận nếu KHÔNG có field chính xác
                        if not upgraded_at:
                            expiry_dt = _parse_dt_any(key_data.get('pro_expires_at'))
                            duration_text = key_data.get('pro_duration')
                            
                            # KHÔNG suy luận cho Pro Vĩnh viễn (không có expiry date)
                            if expiry_dt and duration_text:
                                upgraded_at = _infer_upgrade_from_expiry_and_duration(expiry_dt, duration_text)
                                if upgraded_at:
                                    renewal_source = f"inferred:expiry-duration"
                                    logger.debug(f"Key {key_info['key']}: Inferred upgrade date: {upgraded_at}")

                        # BƯỚC 3: Kiểm tra thời điểm gia hạn có thuộc tháng báo cáo không
                        if upgraded_at and report_start and report_end:
                            if report_start <= upgraded_at < report_end:
                                is_pro_renewed_this_month = True
                                key_info['renewal_source'] = renewal_source
                                logger.info(f"Key {key_info['key']} (tạo {key_info['created_date']}): Gia hạn Pro vào {upgraded_at.strftime('%d/%m/%Y')} -> thuộc tháng {month_num}/{year} [source: {renewal_source}]")
                            else:
                                logger.debug(f"Key {key_info['key']}: Upgrade date {upgraded_at} NOT in report period")
                        
                        # BƯỚC 4: Không xác định được thời điểm gia hạn
                        # => BỎ QUA - vì mỗi tháng đã báo cáo riêng, nếu không xác định được
                        # chính xác tháng nào thì không nên tính vào tháng này để tránh trùng lặp
                        # Key này đã được báo cáo khi gia hạn đúng tháng đó rồi
                        if not upgraded_at and not is_pro_renewed_this_month:
                            logger.debug(f"Key {key_info['key']}: Không xác định được thời điểm gia hạn Pro -> bỏ qua (đã báo cáo tháng khác)")
                            
                    except Exception as e:
                        logger.warning(f"Error determining pro renewal month for key {key_info.get('key')}: {e}")
                
                # Áp dụng bộ lọc
                should_include = True
                if key_type != 'all':
                    if key_type == 'pro' and not key_info['is_pro']:
                        should_include = False
                    elif key_type == 'normal' and key_info['is_pro']:
                        should_include = False
                
                if status_filter != 'all':
                    if status_filter != key_info['status']:
                        should_include = False
                
                if not should_include:
                    continue
                
                # Phân loại vào danh sách tương ứng
                if is_current_month_key:
                    main_month_keys.append(key_info)
                elif is_older_key and is_pro_renewed_this_month:
                    # Key cũ (bất kể tháng nào) được gia hạn Pro TRONG tháng báo cáo
                    # Logic kiểm tra đã đảm bảo upgraded_at nằm trong [report_start, report_end)
                    # Nên sẽ không bị tính nhầm sang tháng khác
                    
                    # Lưu thông tin ngày gia hạn Pro để hiển thị trong Excel
                    if upgraded_at:
                        key_info['pro_renewed_at'] = upgraded_at.strftime('%d/%m/%Y %H:%M')
                    else:
                        key_info['pro_renewed_at'] = 'N/A'
                    
                    pro_renewal_keys.append(key_info)
                    
            except Exception as e:
                logger.error(f"Error processing key for Excel export: {e}")
                continue
        
        # Sắp xếp theo ngày tạo mới nhất
        main_month_keys.sort(key=lambda x: x.get('created_at', ''), reverse=True)
        pro_renewal_keys.sort(key=lambda x: x.get('created_at', ''), reverse=True)
        
        # Tạo file Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"Keys_{month}"
        
        # Định nghĩa style
        header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        section_font = Font(name="Arial", size=12, bold=True, color="FF0000")
        section_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        
        cell_font = Font(name="Arial", size=10)
        cell_alignment = Alignment(horizontal="left", vertical="center")
        center_alignment = Alignment(horizontal="center", vertical="center")
        
        border = Border(
            left=Side(border_style="thin"),
            right=Side(border_style="thin"),
            top=Side(border_style="thin"),
            bottom=Side(border_style="thin")
        )
        
        # Header row
        headers = [
            "STT", "Mã Key", "Khách hàng", "Loại phần mềm", 
            "Loại key", "Trạng thái Pro", "Thời hạn tính năng Pro", "Ngày Tạo Key", "Ngày Gia Hạn Pro"
        ]
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = border
        
        # Data rows cho key tháng hiện tại
        row_num = 2
        for idx, key_info in enumerate(main_month_keys, 1):
            _write_excel_row(ws, row_num, idx, key_info, cell_font, cell_alignment, center_alignment, border)
            row_num += 1
        
        # Section cho gia hạn Pro
        if pro_renewal_keys:
            # Dòng trống
            row_num += 1
            
            # Tiêu đề section
            cell = ws.cell(row=row_num, column=1, value="Gia Hạn Pro Cho Key Cũ (Tạo Trước Tháng Báo Cáo)")
            cell.font = section_font
            cell.fill = section_fill
            cell.alignment = center_alignment
            cell.border = border
            
            # Merge cells cho tiêu đề
            ws.merge_cells(f'A{row_num}:I{row_num}')
            row_num += 1
            
            # Data rows cho key gia hạn Pro
            for idx, key_info in enumerate(pro_renewal_keys, 1):
                _write_excel_row(ws, row_num, "", key_info, cell_font, cell_alignment, center_alignment, border)
                row_num += 1
        
        # Thống kê cuối file
        all_keys = main_month_keys + pro_renewal_keys
        if all_keys:
            _write_excel_statistics(ws, row_num, all_keys, main_month_keys, month_num, year, 
                                  cell_font, section_font, center_alignment, border,
                                  pro_renewal_count=len(pro_renewal_keys))
        
        # Tự động điều chỉnh độ rộng cột
        for col in range(1, 10):
            ws.column_dimensions[get_column_letter(col)].width = 20
        
        # Tạo response
        excel_buffer = BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        
        # Tạo filename
        month_names = {
            1: "Thang_1", 2: "Thang_2", 3: "Thang_3", 4: "Thang_4",
            5: "Thang_5", 6: "Thang_6", 7: "Thang_7", 8: "Thang_8", 
            9: "Thang_9", 10: "Thang_10", 11: "Thang_11", 12: "Thang_12"
        }
        month_name = month_names.get(month_num, f"Thang_{month_num}")
        filename = f"Danh_sach_key_{month_name}_{year}.xlsx"
        
        from flask import Response
        response = Response(
            excel_buffer.getvalue(),
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            headers={'Content-Disposition': f'attachment; filename="{filename}"'}
        )
        
        logger.info(f"Exported Excel for {username}: {len(main_month_keys)} main + {len(pro_renewal_keys)} renewal")
        return response
        
    except Exception as e:
        logger.error(f"Excel export error: {e}")
        logger.error(f"Traceback: {traceback.format_exc()}")
        return jsonify({'error': 'Export failed', 'message': str(e)}), 500

def _write_excel_row(ws, row_num, stt, key_info, cell_font, cell_alignment, center_alignment, border):
    """Helper function để viết một dòng key vào Excel"""
    # STT
    cell = ws.cell(row=row_num, column=1, value=stt)
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border
    
    # Mã Key
    cell = ws.cell(row=row_num, column=2, value=key_info['key'])
    cell.font = cell_font
    cell.alignment = cell_alignment
    cell.border = border
    
    # Khách hàng
    cell = ws.cell(row=row_num, column=3, value=key_info['customer_name'])
    cell.font = cell_font
    cell.alignment = cell_alignment
    cell.border = border
    
    # Loại phần mềm
    cell = ws.cell(row=row_num, column=4, value=key_info['software_type'])
    cell.font = cell_font
    cell.alignment = cell_alignment
    cell.border = border
    
    # Loại key
    cell = ws.cell(row=row_num, column=5, value=key_info['type'])
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border
    
    # Trạng thái Pro
    pro_status_text = "Hết hạn" if key_info['pro_expired'] else "Còn hiệu lực" if key_info['is_pro'] else "N/A"
    cell = ws.cell(row=row_num, column=6, value=pro_status_text)
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border
    
    # Thời hạn tính năng Pro
    pro_duration_text = key_info['pro_duration'] if key_info['is_pro'] else "N/A"
    cell = ws.cell(row=row_num, column=7, value=pro_duration_text)
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border
    
    # Ngày Tạo Key
    cell = ws.cell(row=row_num, column=8, value=key_info['created_date'])
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border
    
    # Ngày Gia Hạn Pro (chỉ có giá trị với key gia hạn Pro)
    pro_renewed_at = key_info.get('pro_renewed_at', '')
    cell = ws.cell(row=row_num, column=9, value=pro_renewed_at)
    cell.font = cell_font
    cell.alignment = center_alignment
    cell.border = border

def _write_excel_statistics(ws, start_row, all_keys, main_keys, month_num, year, 
                           cell_font, section_font, center_alignment, border,
                           pro_renewal_count=0):
    """Helper function để viết thống kê vào Excel"""
    row_num = start_row + 2
    
    # Tính toán thống kê
    total_keys = len(all_keys)
    main_keys_count = len(main_keys)
    pro_keys = [k for k in all_keys if k['is_pro']]
    
    # Thống kê theo thời hạn Pro
    pro_stats = {}
    durations = ['7 ngày', '1 tháng', '3 tháng', '6 tháng', '1 năm', 'Vĩnh viễn']
    
    for duration in durations:
        count = len([k for k in pro_keys if k['pro_duration'] == duration])
        pro_stats[duration] = count
    
    # Giá tiền (theo bảng giá)
    price_map = {
        '7 ngày': 500000,
        '1 tháng': 590000,
        '3 tháng': 890000,
        '6 tháng': 890000,
        '1 năm': 890000,
        'Vĩnh viễn': 890000
    }
    
    total_money = sum(pro_stats[duration] * price_map[duration] for duration in durations)
    
    # Viết thống kê
    month_names = ['', 'Tháng 1', 'Tháng 2', 'Tháng 3', 'Tháng 4', 'Tháng 5', 'Tháng 6', 
                   'Tháng 7', 'Tháng 8', 'Tháng 9', 'Tháng 10', 'Tháng 11', 'Tháng 12']
    month_name = month_names[month_num] if month_num <= 12 else f'Tháng {month_num}'
    
    # Tiêu đề thống kê
    cell = ws.cell(row=row_num, column=1, value="=== THỐNG KÊ ===")
    cell.font = section_font
    row_num += 1
    
    # Tổng số key theo mục
    cell = ws.cell(row=row_num, column=2, value=f"Key tạo trong {month_name.lower()}:")
    cell.font = cell_font
    cell = ws.cell(row=row_num, column=3, value=main_keys_count)
    cell.font = cell_font
    row_num += 1

    cell = ws.cell(row=row_num, column=2, value="Gia hạn Pro cho key cũ:")
    cell.font = cell_font
    cell = ws.cell(row=row_num, column=3, value=pro_renewal_count)
    cell.font = cell_font
    row_num += 1

    cell = ws.cell(row=row_num, column=2, value="TỔNG SỐ KEY:")
    cell.font = section_font
    cell = ws.cell(row=row_num, column=3, value=total_keys)
    cell.font = section_font
    cell = ws.cell(row=row_num, column=5, value="TỔNG TIỀN:")
    cell.font = section_font
    cell = ws.cell(row=row_num, column=6, value=f"{total_money:,}")
    cell.font = section_font
    row_num += 2
    
    # Chi tiết theo từng loại Pro
    for duration in durations:
        if pro_stats[duration] > 0:
            cell = ws.cell(row=row_num, column=2, value=f"Tổng số key {duration}:")
            cell.font = cell_font
            cell = ws.cell(row=row_num, column=3, value=pro_stats[duration])
            cell.font = cell_font
            cell = ws.cell(row=row_num, column=5, value="Tổng Tiền:")
            cell.font = cell_font
            cell = ws.cell(row=row_num, column=6, value=f"{pro_stats[duration] * price_map[duration]:,}")
            cell.font = cell_font
            row_num += 2
    
    # Tổng cộng
    row_num += 1
    cell = ws.cell(row=row_num, column=5, value="Tổng:")
    cell.font = section_font
    cell = ws.cell(row=row_num, column=6, value=f"{total_money:,}")
    cell.font = section_font
    cell = ws.cell(row=row_num, column=7, value="VND")
    cell.font = section_font

@app.errorhandler(404)
def not_found_error(error):
    """Handle 404 errors"""
    logger.warning(f"404 error for URL: {request.url}")
    return jsonify({'error': 'Resource not found', 'url': request.url}), 404

@app.errorhandler(500)
def internal_error(error):
    """Handle 500 errors"""
    logger.error(f"500 error: {error}")
    return jsonify({'error': 'Internal server error'}), 500

def _get_pro_status(key_data, current_time):
    """Kiểm tra trạng thái Pro chi tiết"""
    try:
        is_pro = _is_key_pro(key_data)
        
        if not is_pro:
            return {
                'status': 'none',
                'expired': False,
                'display_text': 'Thường'
            }
        
        # Tìm ngày hết hạn Pro - mở rộng danh sách các trường có thể
        pro_expires_at = None
        pro_expire_fields = [
            'pro_expires_at', 'pro_expiry_date', 'pro_expire_date', 
            'pro_end_date', 'pro_expiration_date', 'pro_expired_at',
            'proExpiry', 'proExpiryDate', 'pro_duration_end'
        ]
        
        for field in pro_expire_fields:
            value = key_data.get(field)
            if value and value != '' and value != 'null' and value is not None:
                try:
                    if isinstance(value, str):
                        if 'T' in value:
                            pro_expires_at = datetime.fromisoformat(value.replace('Z', '+00:00'))
                        else:
                            try:
                                pro_expires_at = datetime.strptime(value, "%Y-%m-%d %H:%M:%S")
                                # Đảm bảo có timezone như current_time
                                if pro_expires_at.tzinfo is None:
                                    pro_expires_at = pro_expires_at.replace(tzinfo=current_time.tzinfo)
                            except ValueError:
                                try:
                                    pro_expires_at = datetime.strptime(value, "%Y-%m-%d")
                                    # Đảm bảo có timezone như current_time
                                    if pro_expires_at.tzinfo is None:
                                        pro_expires_at = pro_expires_at.replace(tzinfo=current_time.tzinfo)
                                except ValueError:
                                    # Thử parse các format khác
                                    try:
                                        pro_expires_at = datetime.strptime(value, "%d/%m/%Y")
                                        # Đảm bảo có timezone như current_time
                                        if pro_expires_at.tzinfo is None:
                                            pro_expires_at = pro_expires_at.replace(tzinfo=current_time.tzinfo)
                                    except ValueError:
                                        continue
                    else:
                        pro_expires_at = value
                    logger.info(f"Successfully parsed Pro expiry from {field}: {pro_expires_at}")
                    break
                except (ValueError, TypeError) as e:
                    logger.warning(f"Failed to parse Pro expiry from {field}: {value}, error: {e}")
                    continue
        
        # Nếu vẫn không tìm thấy, kiểm tra các trường dynamic
        if not pro_expires_at:
            for key_field, value in key_data.items():
                if ('pro' in key_field.lower() and 
                    ('expir' in key_field.lower() or 'end' in key_field.lower() or 'date' in key_field.lower()) and
                    value and value != '' and value != 'null' and value is not None):
                    try:
                        if isinstance(value, str):
                            if 'T' in value:
                                pro_expires_at = datetime.fromisoformat(value.replace('Z', '+00:00'))
                            else:
                                try:
                                    pro_expires_at = datetime.strptime(value, "%Y-%m-%d %H:%M:%S")
                                    # Đảm bảo có timezone như current_time
                                    if pro_expires_at.tzinfo is None:
                                        pro_expires_at = pro_expires_at.replace(tzinfo=current_time.tzinfo)
                                except ValueError:
                                    try:
                                        pro_expires_at = datetime.strptime(value, "%Y-%m-%d")
                                        # Đảm bảo có timezone như current_time
                                        if pro_expires_at.tzinfo is None:
                                            pro_expires_at = pro_expires_at.replace(tzinfo=current_time.tzinfo)
                                    except ValueError:
                                        continue
                        else:
                            pro_expires_at = value
                        logger.info(f"Successfully parsed Pro expiry from dynamic field {key_field}: {pro_expires_at}")
                        break
                    except (ValueError, TypeError):
                        continue
        
        # Nếu không có ngày hết hạn Pro, coi như Pro vĩnh viễn
        if not pro_expires_at:
            logger.info(f"No Pro expiry found for key, treating as permanent Pro")
            return {
                'status': 'active',
                'expired': False,
                'display_text': 'Pro'
            }
        
        # So sánh với thời gian hiện tại
        if pro_expires_at > current_time:
            return {
                'status': 'active',
                'expired': False,
                'display_text': 'Pro'
            }
        else:
            return {
                'status': 'expired',
                'expired': True,
                'display_text': 'Pro (Hết hạn)'
            }
            
    except Exception as e:
        logger.error(f"Error checking pro status: {e}")
        return {
            'status': 'none',
            'expired': False,
            'display_text': 'Thường'
        }


# --- ADMIN: Khôi phục Pro cho key cũ ---
@app.route('/admin/restore_pro_keys', methods=['GET', 'POST'])
@admin_required
def admin_restore_pro_keys():
    legacy_keys = []
    if request.method == 'POST':
        selected_keys = request.form.getlist('selected_keys')
        pro_duration = request.form.get('pro_duration')
        if not selected_keys or not pro_duration:
            flash('Vui lòng chọn key và thời hạn Pro!', 'error')
        else:
            # Gửi POST tới API backend
            payload = {"keys": selected_keys, "pro_duration": pro_duration}
            result = make_api_request('admin/restore_pro_keys', method='POST', data=payload)
            if result and not result.get('error'):
                flash(f'Đã khôi phục Pro cho {len(selected_keys)} key!', 'success')
            else:
                msg = result.get('message', 'Lỗi không xác định') if result else 'Không thể kết nối API'
                flash(f'Lỗi khi khôi phục Pro: {msg}', 'error')
    # Luôn lấy danh sách key bị ảnh hưởng
    api_result = make_api_request('admin/find_legacy_keys', method='GET')
    if api_result and isinstance(api_result, dict) and 'keys' in api_result:
        legacy_keys = api_result['keys']
    elif api_result and isinstance(api_result, list):
        legacy_keys = api_result
    return render_template('admin_restore_pro_keys.html', legacy_keys=legacy_keys)

# --- TEST: Kiểm tra thống kê ---
@app.route('/test/dashboard_stats')
@admin_required  
def test_dashboard_stats():
    """Test endpoint để kiểm tra thống kê dashboard"""
    try:
        username = session.get('username')
        user_role = session.get('role')
        
        # Lấy danh sách keys để tính thống kê
        keys_result = make_api_request('keys', method='GET')
        
        stats = {
            'total_keys': 0,
            'active_keys': 0,
            'expired_keys': 0,
            'inactive_keys': 0,
            'user_points': session.get('points', 0),
            'current_month_keys': 0,
            'current_month_pro': 0,
            'monthly_total': 0,
            'monthly_pro': 0,
            'yearly_total': 0,
            'yearly_pro': 0,
        }
        
        debug_info = {
            'keys_result_type': str(type(keys_result)),
            'keys_result_len': len(keys_result) if keys_result else 0,
            'user_role': user_role,
            'username': username,
            'errors': []
        }
        
        if keys_result and isinstance(keys_result, (list, dict)):
            keys_to_process = []
            
            if isinstance(keys_result, list):
                keys_to_process = keys_result
                debug_info['processing'] = 'list'
            elif isinstance(keys_result, dict):
                debug_info['processing'] = 'dict'
                current_time = get_vietnam_time()
                for key_id, key_data in keys_result.items():
                    key_data['id'] = key_id
                    keys_to_process.append(key_data)
            
            stats['total_keys'] = len(keys_to_process)
            debug_info['keys_to_process'] = len(keys_to_process)
            
            # Test thống kê trạng thái
            current_time = get_vietnam_time()
            for i, key_data in enumerate(keys_to_process):
                try:
                    status = _get_key_status(key_data, current_time)
                    if status == 'active':
                        stats['active_keys'] += 1
                    elif status == 'expired':
                        stats['expired_keys'] += 1
                    else:
                        stats['inactive_keys'] += 1
                        
                    # Test _is_key_pro
                    is_pro = _is_key_pro(key_data)
                    debug_info[f'key_{i}_pro'] = is_pro
                    debug_info[f'key_{i}_status'] = status
                    debug_info[f'key_{i}_id'] = key_data.get('id', 'unknown')
                    
                except Exception as e:
                    error_msg = f"Error with key {i}: {str(e)}"
                    debug_info['errors'].append(error_msg)
                    stats['inactive_keys'] += 1
        
        return jsonify({
            'stats': stats,
            'debug': debug_info
        })
        
    except Exception as e:
        return jsonify({
            'error': str(e),
            'traceback': traceback.format_exc()
        }), 500

@app.route('/admin/check_key/<key_id>')
@admin_required
def admin_check_key(key_id):
    """Kiểm tra xem một key cụ thể có bị ảnh hưởng không"""
    try:
        # Lấy danh sách key bị ảnh hưởng
        api_result = make_api_request('admin/find_legacy_keys', method='GET')
        legacy_keys = []
        
        if api_result and isinstance(api_result, dict) and 'keys' in api_result:
            legacy_keys = api_result['keys']
        elif api_result and isinstance(api_result, list):
            legacy_keys = api_result
        
        # Tìm key trong danh sách
        found_key = None
        for key in legacy_keys:
            if key.get('key') == key_id or key.get('id') == key_id:
                found_key = key
                break
        
        if found_key:
            return jsonify({
                'affected': True,
                'key_info': found_key,
                'message': f'Key {key_id} bị ảnh hưởng và cần khôi phục Pro'
            })
        else:
            return jsonify({
                'affected': False,
                'key_info': None,
                'message': f'Key {key_id} không bị ảnh hưởng'
            })
    except Exception as e:
        logger.error(f"Error checking key {key_id}: {e}")
        return jsonify({'error': True, 'message': str(e)}), 500

# --- Inject helpers into templates ---
def human_size(num_bytes):
    try:
        num = float(num_bytes or 0)
        for unit in ['B','KB','MB','GB','TB']:
            if num < 1024.0:
                return f"{num:.1f} {unit}" if unit != 'B' else f"{int(num)} {unit}"
            num /= 1024.0
        return f"{num:.1f} PB"
    except Exception:
        return str(num_bytes)

@app.context_processor
def inject_helpers():
    return {
        'get_vietnam_time': get_vietnam_time,
        'human_size': human_size,
        'FIREBASE_UPDATES': FIREBASE_UPDATES,
        'FIREBASE_DB_KIND': FIREBASE_DB_KIND,
        'FIREBASE_COLLECTION': FIREBASE_COLLECTION,
        'FIREBASE_ERROR': _firebase_error,
        'USE_SERVER_UPDATES': USE_SERVER_UPDATES
    }

# --- Simple storage for Updates (JSON file) ---
UPDATES_FILE = os.path.join(os.path.dirname(__file__), 'updates.json')
# Upload settings for .7z and .exe update files
UPDATES_UPLOAD_DIR = os.path.join(os.path.dirname(__file__), 'updates_files')
ALLOWED_UPDATE_EXTENSIONS = {'.7z', '.exe'}

# Google Drive Configuration
# Auto-detect Google Drive credentials (can use same service account as Firebase)
_google_drive_creds_path = os.getenv('GOOGLE_DRIVE_CREDENTIALS')
if not _google_drive_creds_path:
    # Try to find key.json in current directory (same as Firebase)
    _key_json_path = os.path.join(os.path.dirname(__file__), 'key.json')
    if os.path.isfile(_key_json_path):
        _google_drive_creds_path = _key_json_path
        logger.info(f"Auto-detected Google Drive credentials: {_google_drive_creds_path}")

GOOGLE_DRIVE_CREDENTIALS = _google_drive_creds_path
GOOGLE_DRIVE_FOLDER_ID = os.getenv('GOOGLE_DRIVE_FOLDER_ID', '')  # optional folder ID to upload to

if GOOGLE_DRIVE_CREDENTIALS:
    logger.info(f"Google Drive upload ENABLED: Credentials={'set' if GOOGLE_DRIVE_CREDENTIALS else 'not set'}, Folder ID={'set' if GOOGLE_DRIVE_FOLDER_ID else 'not set'}")
else:
    logger.info(f"Google Drive upload DISABLED (set GOOGLE_DRIVE_CREDENTIALS to enable)")
# Optional: limit to 1 GB
app.config['MAX_CONTENT_LENGTH'] = 1024 * 1024 * 1024  # 1 GB

def _ensure_updates_dir():
    try:
        os.makedirs(UPDATES_UPLOAD_DIR, exist_ok=True)
    except Exception as e:
        logger.error(f'Cannot create updates upload dir: {e}')


# Server-cubase API loader (optional)
USE_SERVER_UPDATES = os.getenv('USE_SERVER_UPDATES', 'true').lower() in ('1','true','yes')

# Helper to detect software type from server data
def _detect_software_type_from_server_data(v):
    """Detect software type from server update data.
    Checks: software/software_type/type fields, then id/key, then file_name, then download_url.
    Returns detected software type or UPDATES_SERVER_SOFTWARE_DEFAULT."""
    if not isinstance(v, dict):
        return UPDATES_SERVER_SOFTWARE_DEFAULT
    
    # First, check explicit fields (with normalization)
    software = v.get('software') or v.get('software_type') or v.get('type') or ''
    if software and software.strip():
        software_clean = software.strip()
        # Normalize common variations
        software_lower = software_clean.lower()
        if 'cubase' in software_lower:
            if 'macos' in software_lower or 'mac' in software_lower:
                return 'Cubase MacOS'
            return 'Cubase PR'
        if 'studio' in software_lower and 'one' in software_lower:
            return 'Studio One Pro'
        return software_clean
    
    # Try to detect from id/key (for Firebase keys like "cubase_v1_2_3" or "studio_one_v1_2_3")
    item_id = str(v.get('id') or v.get('key') or v.get('uid') or '').lower()
    if item_id:
        if 'cubase' in item_id:
            if 'macos' in item_id or 'mac' in item_id:
                logger.debug(f"Detected Cubase MacOS from id: {item_id}")
                return 'Cubase MacOS'
            logger.debug(f"Detected Cubase PR from id: {item_id}")
            return 'Cubase PR'
        if 'studio' in item_id and 'one' in item_id:
            logger.debug(f"Detected Studio One Pro from id: {item_id}")
            return 'Studio One Pro'
    
    # Try to detect from file_name or file_id
    file_name = str(v.get('file_name') or v.get('fileName') or v.get('file_id') or '').lower()
    if file_name:
        if 'cubase' in file_name:
            if 'macos' in file_name or 'mac' in file_name:
                logger.debug(f"Detected Cubase MacOS from file_name/file_id: {file_name}")
                return 'Cubase MacOS'
            logger.debug(f"Detected Cubase PR from file_name/file_id: {file_name}")
            return 'Cubase PR'
        if 'studio' in file_name and 'one' in file_name:
            logger.debug(f"Detected Studio One Pro from file_name/file_id: {file_name}")
            return 'Studio One Pro'
    
    # Try to detect from download_url
    download_url = str(v.get('download_url') or v.get('url') or v.get('downloadUrl') or '').lower()
    if download_url:
        if 'cubase' in download_url:
            if 'macos' in download_url or 'mac' in download_url:
                logger.debug(f"Detected Cubase MacOS from download_url: {download_url[:100]}")
                return 'Cubase MacOS'
            logger.debug(f"Detected Cubase PR from download_url: {download_url[:100]}")
            return 'Cubase PR'
        if 'studio' in download_url and 'one' in download_url:
            logger.debug(f"Detected Studio One Pro from download_url: {download_url[:100]}")
            return 'Studio One Pro'
    
    # Try to detect from changelog/notes (less reliable but sometimes contains software name)
    changelog = str(v.get('changelog') or v.get('notes') or '').lower()
    if changelog and len(changelog) > 10:  # Only check if changelog is meaningful
        if 'cubase' in changelog:
            if 'macos' in changelog or 'mac' in changelog:
                logger.debug(f"Detected Cubase MacOS from changelog")
                return 'Cubase MacOS'
            logger.debug(f"Detected Cubase PR from changelog")
            return 'Cubase PR'
        if 'studio' in changelog and 'one' in changelog:
            logger.debug(f"Detected Studio One Pro from changelog")
            return 'Studio One Pro'
    
    # Fallback to default - log for debugging
    logger.warning(f"Could not detect software type from data, using default: {UPDATES_SERVER_SOFTWARE_DEFAULT}. "
                  f"Available keys: {list(v.keys())}, "
                  f"id={v.get('id')}, file_name={v.get('file_name')}, download_url={v.get('download_url', '')[:50]}")
    return UPDATES_SERVER_SOFTWARE_DEFAULT

# Server updates loader via server-cubase API
# Loads from multiple endpoints: updates_pc, updates_mac, updates_s1, updates_v2, updates
def _load_updates_server():
    if not USE_SERVER_UPDATES:
        return []
    try:
        all_items = []
        
        # Map of endpoints to software types
        endpoints_map = {
            'admin/updates_pc': 'Cubase PR',
            'admin/updates_mac': 'Cubase MacOS',
            'admin/updates_s1': 'Studio One Pro',
            'admin/updates_v2': None,  # Will detect from data
            'admin/updates': None,  # Will detect from data (fallback)
        }
        
        # Load from specific endpoints first (pc, mac, s1)
        for endpoint, software_type in endpoints_map.items():
            if software_type is None:
                continue  # Skip v2 and v1 for now, load them separately
            
            try:
                result = make_api_request(endpoint, method='GET')
                if result and isinstance(result, dict):
                    for key, v in result.items():
                        if isinstance(v, dict):
                            version = v.get('version') or str(key).replace('_', '.').lstrip('v')
                            file_name = v.get('file_name') or v.get('file_id') or ''
                            all_items.append({
                                'id': f"{endpoint}_{key}",
                                'software_type': software_type,
                                'version': version,
                                'download_url': v.get('download_url') or v.get('url') or '',
                                'file_name': file_name,
                                'file_size': v.get('file_size') or 0,
                                'release_date': v.get('release_date') or '',
                                'created_at': v.get('release_date') or '',
                                'changelog': v.get('changelog') or '',
                                'mandatory': True
                            })
                    logger.info(f"Loaded {len([i for i in all_items if i['software_type'] == software_type])} updates from {endpoint} ({software_type})")
            except Exception as e:
                logger.warning(f"Failed to load from {endpoint}: {e}")
                continue
        
        # Only load from v2/v1 if no specific endpoints returned data
        # This prevents loading generic updates that might be misclassified
        if not all_items:
            # Load from v2 (detect software type) - only as fallback
            try:
                result = make_api_request('admin/updates_v2', method='GET')
                if result and isinstance(result, dict):
                    for key, v in result.items():
                        if isinstance(v, dict):
                            version = v.get('version') or str(key).replace('_', '.').lstrip('v')
                            file_name = v.get('file_name') or v.get('file_id') or ''
                            v_with_meta = dict(v)
                            v_with_meta['id'] = f"updates_v2_{key}"
                            v_with_meta['file_name'] = file_name
                            detected_software = _detect_software_type_from_server_data(v_with_meta)
                            # Only add if detected software is not default (to avoid misclassification)
                            if detected_software != UPDATES_SERVER_SOFTWARE_DEFAULT:
                                all_items.append({
                                    'id': f"updates_v2_{key}",
                                    'software_type': detected_software,
                                    'version': version,
                                    'download_url': v.get('download_url') or v.get('url') or '',
                                    'file_name': file_name,
                                    'file_size': v.get('file_size') or 0,
                                    'release_date': v.get('release_date') or '',
                                    'created_at': v.get('release_date') or '',
                                    'changelog': v.get('changelog') or '',
                                    'mandatory': True
                                })
                    logger.info(f"Loaded {len([i for i in all_items if 'updates_v2' in i['id']])} updates from admin/updates_v2 (fallback)")
            except Exception as e:
                logger.warning(f"Failed to load from admin/updates_v2: {e}")
            
            # Fallback to v1 (detect software type) - only if still no items
            if not all_items:
                try:
                    result = make_api_request('admin/updates', method='GET')
                    if result and isinstance(result, dict):
                        for key, v in result.items():
                            if isinstance(v, dict):
                                version = v.get('version') or str(key).replace('_', '.').lstrip('v')
                                file_name = v.get('file_name') or v.get('file_id') or ''
                                v_with_meta = dict(v)
                                v_with_meta['id'] = f"updates_{key}"
                                v_with_meta['file_name'] = file_name
                                detected_software = _detect_software_type_from_server_data(v_with_meta)
                                # Only add if detected software is not default (to avoid misclassification)
                                if detected_software != UPDATES_SERVER_SOFTWARE_DEFAULT:
                                    all_items.append({
                                        'id': f"updates_{key}",
                                        'software_type': detected_software,
                                        'version': version,
                                        'download_url': v.get('download_url') or v.get('url') or '',
                                        'file_name': file_name,
                                        'file_size': v.get('file_size') or 0,
                                        'release_date': v.get('release_date') or '',
                                        'created_at': v.get('release_date') or '',
                                        'changelog': v.get('changelog') or '',
                                        'mandatory': True
                                    })
                        logger.info(f"Loaded {len(all_items)} updates from admin/updates (fallback)")
                except Exception as e:
                    logger.warning(f"Failed to load from admin/updates: {e}")
        
        logger.info(f"Total loaded {len(all_items)} updates from server-cubase API, software types: {set(u['software_type'] for u in all_items)}")
        return all_items
    except Exception as e:
        logger.warning(f"Server updates fetch failed: {e}")
        return []

# Local JSON loader
def _load_updates_local():
    try:
        if not os.path.exists(UPDATES_FILE):
            return []
        with open(UPDATES_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
            if isinstance(data, list):
                return data
            return []
    except Exception as e:
        logger.error(f"Failed to load updates (local): {e}")
        return []

# Firebase integration (optional)
# Auto-detect Firebase credentials if not set in env
_firebase_creds_path = os.getenv('FIREBASE_CREDENTIALS_JSON')
if not _firebase_creds_path:
    # Try to find key.json in current directory
    _key_json_path = os.path.join(os.path.dirname(__file__), 'key.json')
    if os.path.isfile(_key_json_path):
        _firebase_creds_path = _key_json_path
        logger.info(f"Auto-detected Firebase credentials: {_firebase_creds_path}")

FIREBASE_UPDATES = os.getenv('FIREBASE_UPDATES', 'true' if _firebase_creds_path else 'false').lower() in ('1','true','yes')
FIREBASE_DB_KIND = os.getenv('FIREBASE_DB', 'realtime').lower()  # 'firestore' or 'realtime'
FIREBASE_CREDENTIALS = _firebase_creds_path
FIREBASE_DB_URL = os.getenv('FIREBASE_DB_URL', 'https://pls-key-default-rtdb.asia-southeast1.firebasedatabase.app')  # for realtime db
FIREBASE_COLLECTION = os.getenv('FIREBASE_UPDATES_COLLECTION', 'updates')

# Log Firebase configuration
if FIREBASE_UPDATES:
    logger.info(f"Firebase Updates ENABLED: DB={FIREBASE_DB_KIND}, Credentials={'set' if FIREBASE_CREDENTIALS else 'not set'}, DB_URL={'set' if FIREBASE_DB_URL else 'not set'}")
else:
    logger.info(f"Firebase Updates DISABLED (set FIREBASE_UPDATES=true to enable)")

# Server-cubase integration (optional)
USE_SERVER_UPDATES = os.getenv('USE_SERVER_UPDATES', 'true').lower() in ('1','true','yes')

_firebase_initialized = False
_firebase_error = None


def _init_firebase_if_needed():
    global _firebase_initialized, _firebase_error
    if _firebase_initialized:
        return True
    if not FIREBASE_UPDATES:
        return False
    try:
        import firebase_admin
        from firebase_admin import credentials as fb_credentials
        if not firebase_admin._apps:
            if FIREBASE_CREDENTIALS and os.path.isfile(FIREBASE_CREDENTIALS):
                cred = fb_credentials.Certificate(FIREBASE_CREDENTIALS)
                if FIREBASE_DB_KIND == 'realtime' and FIREBASE_DB_URL:
                    firebase_admin.initialize_app(cred, {'databaseURL': FIREBASE_DB_URL})
                else:
                    firebase_admin.initialize_app(cred)
            else:
                # Try default app (env var GOOGLE_APPLICATION_CREDENTIALS)
                firebase_admin.initialize_app()
        _firebase_initialized = True
        return True
    except Exception as e:
        _firebase_error = str(e)
        logger.warning(f"Firebase not initialized: {e}")
        return False


def _load_updates_firebase():
    ok = _init_firebase_if_needed()
    if not ok:
        return []
    try:
        if FIREBASE_DB_KIND == 'realtime':
            from firebase_admin import db as fb_db
            all_items = []
            
            # Load from 3 different collections based on software type
            collections_map = {
                'updates_pc': 'Cubase PR',
                'updates_mac': 'Cubase MacOS',
                'updates_s1': 'Studio One Pro'
            }
            
            for collection_name, software_type in collections_map.items():
                try:
                    ref = fb_db.reference(collection_name)
                    data = ref.get() or {}
                    
                    logger.info(f"Loading from Firebase collection '{collection_name}': data keys = {list(data.keys()) if isinstance(data, dict) else 'not a dict'}")
                    
                    # Realtime DB structures we support:
                    # 1) { latest: {...}, history: { v1_2_3: {...}, ... } }
                    # 2) direct history node: { v1_2_3: {...}, ... }
                    items = []
                    if isinstance(data, dict):
                        # If data contains 'history', drill down
                        if 'history' in data and isinstance(data['history'], dict):
                            history_data = data['history']
                            logger.info(f"Found 'history' node in '{collection_name}', contains {len(history_data)} version entries: {list(history_data.keys())[:10]}")
                        else:
                            # Check if it's direct history structure (skip 'latest' key)
                            history_data = {k: v for k, v in data.items() if k != 'latest' and isinstance(v, dict)}
                            logger.info(f"No 'history' node in '{collection_name}', using direct structure with {len(history_data)} entries (excluding 'latest'): {list(history_data.keys())[:10]}")
                        
                        # Now data should be mapping of version-key -> update dict
                        for k, v in history_data.items():
                            if isinstance(v, dict):
                                # Skip if it's the 'latest' key
                                if k == 'latest':
                                    continue
                                # Set id and ensure version exists
                                v.setdefault('id', f"{collection_name}_{k}")
                                if 'version' not in v and isinstance(k, str):
                                    v['version'] = k.replace('_', '.').lstrip('v')
                                # Set software_type based on collection
                                v['software_type'] = software_type
                                # Map file_id to file_name if file_name doesn't exist
                                if 'file_name' not in v and 'file_id' in v:
                                    v['file_name'] = v.get('file_id')
                                items.append(v)
                                logger.debug(f"Added update: {collection_name}/{k} -> version={v.get('version')}, software={software_type}")
                    elif isinstance(data, list):
                        logger.info(f"Collection '{collection_name}' returned a list with {len(data)} items")
                        items = [x for x in data if isinstance(x, dict)]
                        for item in items:
                            item.setdefault('software_type', software_type)
                            if 'file_name' not in item and 'file_id' in item:
                                item['file_name'] = item.get('file_id')
                    
                    all_items.extend(items)
                    logger.info(f"Loaded {len(items)} updates from Firebase collection '{collection_name}' ({software_type})")
                except Exception as e:
                    logger.error(f"Failed to load from Firebase collection '{collection_name}': {e}", exc_info=True)
                    continue
            
            return all_items
        else:
            # Firestore - similar logic but using collections
            from firebase_admin import firestore
            client = firestore.client()
            all_items = []
            
            collections_map = {
                'updates_pc': 'Cubase PR',
                'updates_mac': 'Cubase MacOS',
                'updates_s1': 'Studio One Pro'
            }
            
            for collection_name, software_type in collections_map.items():
                try:
                    docs = client.collection(collection_name).stream()
                    for doc in docs:
                        d = doc.to_dict() or {}
                        d.setdefault('id', f"{collection_name}_{doc.id}")
                        d.setdefault('software_type', software_type)
                        if 'file_name' not in d and 'file_id' in d:
                            d['file_name'] = d.get('file_id')
                        all_items.append(d)
                except Exception as e:
                    logger.warning(f"Failed to load from Firestore collection '{collection_name}': {e}")
                    continue
            
            return all_items
    except Exception as e:
        logger.error(f"Failed to load updates (firebase): {e}")
        return []

# Unified loader: Firebase > Server-cubase API > Local JSON

def _load_updates():
    # Priority 1: Firebase if enabled - load only from Firebase
    if FIREBASE_UPDATES and _init_firebase_if_needed():
        firebase_items = _load_updates_firebase()
        # Normalize fields and provide defaults expected by UI/API
        normalized = []
        for u in firebase_items:
            # If software_type already set from collection name, use it; otherwise detect
            software_type = u.get('software_type')
            if not software_type or software_type == UPDATES_SERVER_SOFTWARE_DEFAULT:
                # Only detect if not already set or is default
                detected_software = _detect_software_type_from_server_data(u)
                software_type = detected_software
            
            normalized.append({
                'id': u.get('id') or u.get('uid') or u.get('key') or generate_random_string(12),
                'software_type': software_type,
                'version': u.get('version') or u.get('ver') or '',
                'download_url': u.get('download_url') or u.get('url') or u.get('downloadUrl') or '',
                'file_name': u.get('file_name') or u.get('fileName') or u.get('file_id') or '',
                'file_size': u.get('file_size') or u.get('fileSize') or 0,
                'release_date': u.get('release_date') or u.get('released') or u.get('date') or '',
                'created_at': u.get('created_at') or u.get('createdAt') or u.get('release_date') or '',
                'changelog': u.get('changelog') or u.get('notes') or '',
                'mandatory': True
            })
        
        logger.info(f"Loaded {len(normalized)} updates from Firebase, software types: {set(u['software_type'] for u in normalized)}")
        return normalized
    
    # Priority 2: Server-cubase API if enabled
    if USE_SERVER_UPDATES:
        server_items = _load_updates_server()
        # Always merge with local data to include newly uploaded updates
        local_items = _load_updates_local()
        
        # Merge: server items + local items (local takes precedence for same id)
        server_ids = {item.get('id') for item in server_items}
        merged = server_items.copy()
        
        # Add local items that are not in server (newly uploaded)
        for local_item in local_items:
            local_id = local_item.get('id')
            if local_id and local_id not in server_ids:
                merged.append(local_item)
                logger.debug(f"Merged local update: {local_item.get('software_type')} v{local_item.get('version')}")
        
        if merged:
            logger.info(f"Loaded {len(merged)} updates (server: {len(server_items)}, local: {len([i for i in local_items if i.get('id') not in server_ids])}), software types: {set(u.get('software_type') for u in merged)}")
            return merged
    
    # Priority 3: Fallback to local JSON
    return _load_updates_local()

def _compare_versions(v1, v2):
    """
    Compare two version strings (e.g., "1.2.3" vs "1.2.4")
    Returns: 1 if v1 > v2, -1 if v1 < v2, 0 if v1 == v2
    """
    try:
        # Remove 'v' prefix if present
        v1 = str(v1).lstrip('v').strip()
        v2 = str(v2).lstrip('v').strip()
        
        # Split by dots and convert to integers
        parts1 = [int(x) for x in v1.split('.')]
        parts2 = [int(x) for x in v2.split('.')]
        
        # Pad with zeros to make equal length
        max_len = max(len(parts1), len(parts2))
        parts1.extend([0] * (max_len - len(parts1)))
        parts2.extend([0] * (max_len - len(parts2)))
        
        # Compare
        for p1, p2 in zip(parts1, parts2):
            if p1 > p2:
                return 1
            elif p1 < p2:
                return -1
        return 0
    except Exception as e:
        logger.warning(f"Error comparing versions '{v1}' vs '{v2}': {e}")
        # Fallback: string comparison
        return 1 if v1 > v2 else (-1 if v1 < v2 else 0)

def _save_updates_firebase(item):
    """Save a single update item to Firebase (Realtime DB or Firestore)
    
    Structure saved:
    updates_s1/
      ├── latest/          ← Server đọc từ đây
      │   ├── version: "1.2.3"
      │   ├── download_url: "..."
      │   ├── changelog: "..."
      │   └── ...
      └── history/
          ├── 1_2_3/      ← Lưu lịch sử
          ├── 1_2_2/
          └── ...
    """
    logger.info(f"Attempting to save to Firebase: FIREBASE_UPDATES={FIREBASE_UPDATES}, FIREBASE_DB_KIND={FIREBASE_DB_KIND}, FIREBASE_CREDENTIALS={'set' if FIREBASE_CREDENTIALS else 'not set'}")
    ok = _init_firebase_if_needed()
    if not ok:
        logger.error("Firebase not initialized, skipping Firebase save. Check FIREBASE_CREDENTIALS_JSON and FIREBASE_DB_URL")
        return False
    
    try:
        software_type = item.get('software_type', '')
        version = item.get('version', '')
        
        if not version:
            logger.error("Version is required to save update")
            return False
        
        # Map software type to Firebase collection
        collections_map = {
            'Cubase PR': 'updates_pc',
            'Cubase MacOS': 'updates_mac',
            'Studio One Pro': 'updates_s1'
        }
        
        collection_name = collections_map.get(software_type)
        if not collection_name:
            logger.warning(f"Unknown software type '{software_type}', cannot save to Firebase")
            return False
        
        # Create version key (replace dots with underscores)
        version_key = version.replace('.', '_').lstrip('v')
        
        if FIREBASE_DB_KIND == 'realtime':
            from firebase_admin import db as fb_db
            
            # Prepare data for Firebase (exclude id field, use version_key as key)
            firebase_data = {
                'version': version,
                'file_name': item.get('file_name', ''),
                'file_id': item.get('file_name', ''),  # Also set file_id for compatibility
                'file_size': item.get('file_size', 0),
                'download_url': item.get('download_url', ''),
                'release_date': item.get('release_date', ''),
                'created_at': item.get('created_at', ''),
                'changelog': item.get('changelog', ''),
                'mandatory': item.get('mandatory', True)
            }
            
            # Step 1: Save to history (always save history)
            history_ref = fb_db.reference(f"{collection_name}/history/{version_key}")
            history_ref.set(firebase_data)
            logger.info(f"✓ Saved to history: {collection_name}/history/{version_key} ({software_type} v{version})")
            
            # Step 2: Update 'latest' node if this version is newer or latest doesn't exist
            try:
                latest_ref = fb_db.reference(f"{collection_name}/latest")
                latest_data = latest_ref.get()
                
                should_update_latest = False
                
                if not latest_data or 'version' not in latest_data:
                    # No latest exists, set this as latest
                    should_update_latest = True
                    logger.info(f"No existing 'latest' found, setting v{version} as latest")
                else:
                    current_latest_version = latest_data.get('version', '')
                    if not current_latest_version:
                        should_update_latest = True
                        logger.info(f"Latest exists but no version field, updating to v{version}")
                    else:
                        # Compare versions
                        comparison = _compare_versions(version, current_latest_version)
                        if comparison > 0:
                            should_update_latest = True
                            logger.info(f"Version {version} is newer than current latest {current_latest_version}, updating latest")
                        elif comparison == 0:
                            # Same version, update anyway (might have new download_url, changelog, etc.)
                            should_update_latest = True
                            logger.info(f"Version {version} same as latest, updating latest with new data")
                        else:
                            logger.info(f"Version {version} is older than current latest {current_latest_version}, keeping existing latest")
                
                if should_update_latest:
                    latest_ref.set(firebase_data)
                    logger.info(f"✓ Updated 'latest' node: {collection_name}/latest ({software_type} v{version})")
                else:
                    logger.info(f"✓ Kept existing latest version")
                    
            except Exception as latest_error:
                logger.error(f"Failed to update 'latest' node: {latest_error}", exc_info=True)
                # Continue anyway, history was saved successfully
            
            return True
        else:
            # Firestore
            from firebase_admin import firestore
            client = firestore.client()
            doc_ref = client.collection(collection_name).document(version_key)
            
            firestore_data = {
                'version': version,
                'file_name': item.get('file_name', ''),
                'file_id': item.get('file_name', ''),
                'file_size': item.get('file_size', 0),
                'download_url': item.get('download_url', ''),
                'release_date': item.get('release_date', ''),
                'created_at': item.get('created_at', ''),
                'changelog': item.get('changelog', ''),
                'mandatory': item.get('mandatory', True),
                'software_type': software_type
            }
            
            doc_ref.set(firestore_data)
            logger.info(f"Saved update to Firestore: {collection_name}/{version_key} ({software_type} v{version})")
            return True
    except Exception as e:
        logger.error(f"Failed to save update to Firebase: {e}", exc_info=True)
        return False

def _upload_to_google_drive(file_path, filename):
    """Upload file to Google Drive and return file ID and download URL"""
    if not GOOGLE_DRIVE_CREDENTIALS:
        logger.warning("GOOGLE_DRIVE_CREDENTIALS not configured, skipping Google Drive upload")
        return None, None
    
    if not os.path.isfile(GOOGLE_DRIVE_CREDENTIALS):
        logger.error(f"Google Drive credentials file not found: {GOOGLE_DRIVE_CREDENTIALS}")
        return None, None
    
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaFileUpload
        
        logger.info(f"Loading Google Drive credentials from: {GOOGLE_DRIVE_CREDENTIALS}")
        
        # Load credentials with Drive scope (need 'drive' scope to share files, not just 'drive.file')
        creds = service_account.Credentials.from_service_account_file(
            GOOGLE_DRIVE_CREDENTIALS,
            scopes=['https://www.googleapis.com/auth/drive']
        )
        
        # Build Drive service
        logger.info("Building Google Drive service...")
        service = build('drive', 'v3', credentials=creds)
        
        # File metadata
        file_metadata = {
            'name': filename
        }
        if GOOGLE_DRIVE_FOLDER_ID:
            file_metadata['parents'] = [GOOGLE_DRIVE_FOLDER_ID]
            logger.info(f"Uploading to Google Drive folder ID: {GOOGLE_DRIVE_FOLDER_ID}")
        else:
            logger.info(f"Uploading to Google Drive root (no folder specified)")
        
        # Upload file
        logger.info(f"Uploading file to Google Drive: {filename} ({os.path.getsize(file_path)} bytes)")
        media = MediaFileUpload(file_path, resumable=True)
        file = service.files().create(
            body=file_metadata,
            media_body=media,
            fields='id'
        ).execute()
        
        file_id = file.get('id')
        
        # Share file publicly so download link works
        try:
            permission = {
                'type': 'anyone',
                'role': 'reader'
            }
            service.permissions().create(
                fileId=file_id,
                body=permission
            ).execute()
            logger.info(f"Shared file publicly on Google Drive: {file_id}")
        except Exception as e:
            logger.warning(f"Failed to share file publicly (may still work if already shared): {e}")
        
        download_url = f"https://drive.google.com/uc?export=download&id={file_id}"
        
        logger.info(f"Successfully uploaded file to Google Drive: {filename}, file_id={file_id}, download_url={download_url}")
        return file_id, download_url
        
    except Exception as e:
        logger.error(f"Failed to upload file to Google Drive: {e}", exc_info=True)
        logger.error(f"Error details: {type(e).__name__}: {str(e)}")
        return None, None

def _delete_from_google_drive(file_id):
    """Delete file from Google Drive by file ID"""
    if not GOOGLE_DRIVE_CREDENTIALS:
        logger.warning("GOOGLE_DRIVE_CREDENTIALS not configured, skipping Google Drive delete")
        return False
    
    if not os.path.isfile(GOOGLE_DRIVE_CREDENTIALS):
        logger.error(f"Google Drive credentials file not found: {GOOGLE_DRIVE_CREDENTIALS}")
        return False
    
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        
        logger.info(f"Loading Google Drive credentials to delete file: {file_id}")
        
        # Load credentials with Drive scope
        creds = service_account.Credentials.from_service_account_file(
            GOOGLE_DRIVE_CREDENTIALS,
            scopes=['https://www.googleapis.com/auth/drive']
        )
        
        # Build Drive service
        service = build('drive', 'v3', credentials=creds)
        
        # Delete file
        logger.info(f"Deleting file from Google Drive: {file_id}")
        service.files().delete(fileId=file_id).execute()
        
        logger.info(f"Successfully deleted file from Google Drive: {file_id}")
        return True
        
    except Exception as e:
        logger.error(f"Failed to delete file from Google Drive: {e}", exc_info=True)
        return False

def _save_updates(items):
    """Save updates to local JSON file"""
    try:
        with open(UPDATES_FILE, 'w', encoding='utf-8') as f:
            json.dump(items, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        logger.error(f"Failed to save updates: {e}")
        return False

# --- Admin Updates Management ---
@app.route('/updates', methods=['GET', 'POST'])
@admin_required
def updates():
    if request.method == 'POST':
        _ensure_updates_dir()
        software_type = request.form.get('software_type', '').strip()
        version = request.form.get('version', '').strip()
        changelog = request.form.get('changelog', '').strip()
        file = request.files.get('update_file')

        # Log received form data for debugging
        logger.info(f"POST /updates - Received form data: software_type='{software_type}', version='{version}', changelog length={len(changelog)}, file={file.filename if file else None}")

        # Validate
        if not software_type or not version or not file:
            flash('Vui lòng chọn Phần mềm, nhập Version và upload tệp .7z hoặc .exe', 'error')
            items = sorted(_load_updates(), key=lambda x: x.get('created_at', ''), reverse=True)
            return render_template('updates.html', updates=items)
        
        # Ensure version is preserved exactly as entered (no normalization)
        # Version should be stored exactly as user typed it
        version_original = version  # Keep original version for logging and storage

        # Validate extension
        filename = secure_filename(file.filename or '')
        ext = os.path.splitext(filename)[1].lower()
        if ext not in ALLOWED_UPDATE_EXTENSIONS:
            flash('Chỉ cho phép tệp .7z hoặc .exe', 'error')
            items = sorted(_load_updates(), key=lambda x: x.get('created_at', ''), reverse=True)
            return render_template('updates.html', updates=items)

        # Build stored filename to avoid collision
        # Use version_original to ensure exact version is preserved in filename
        ts = datetime.now().strftime('%Y%m%d%H%M%S')
        stored_name = f"{software_type.replace(' ', '_')}_{version_original.replace(' ', '_').replace('.', '_')}_{ts}{ext}"
        stored_path = os.path.join(UPDATES_UPLOAD_DIR, stored_name)
        
        # Save file temporarily to upload to Google Drive
        try:
            file.save(stored_path)
        except Exception as e:
            logger.error(f'Failed to save uploaded file: {e}')
            flash('Không thể lưu tệp tải lên', 'error')
            items = sorted(_load_updates(), key=lambda x: x.get('created_at', ''), reverse=True)
            return render_template('updates.html', updates=items)

        file_size = os.path.getsize(stored_path)

        # Upload to Google Drive
        drive_file_id, download_url = _upload_to_google_drive(stored_path, stored_name)
        
        if drive_file_id:
            # Use Google Drive file ID as file_name
            file_name = drive_file_id
            # Delete local file after successful upload
            try:
                os.remove(stored_path)
                logger.info(f"Deleted local file after Google Drive upload: {stored_path}")
            except Exception as e:
                logger.warning(f"Failed to delete local file: {e}")
        else:
            # Fallback to local storage if Google Drive upload fails
            file_name = stored_name
            try:
                download_url = url_for('download_update_file', filename=stored_name, _external=True)
            except Exception:
                download_url = f"/updates/files/{stored_name}"
            logger.warning("Google Drive upload failed, using local storage")

        # Auto release date/time (VN time)
        created_dt = get_vietnam_time()
        release_date = created_dt.strftime('%Y-%m-%d')
        created_at = created_dt.strftime('%Y-%m-%d %H:%M:%S')

        update_id = f"{ts}-{generate_random_string(6)}"

        item = {
            'id': update_id,
            'software_type': software_type,
            'version': version_original,  # Save version exactly as entered by user (no normalization)
            'file_name': stored_name,
            'file_size': file_size,
            'download_url': download_url,
            'release_date': release_date,
            'mandatory': True,
            'created_at': created_at,
            'created_by': session.get('username', 'admin'),
            'changelog': changelog
        }
        
        # Log the item being saved to ensure version is correct
        logger.info(f"Saving update item: id={update_id}, software_type='{software_type}', version='{version_original}' (original), file_name='{stored_name}'")
        
        # Save to Firebase if enabled (Firebase is source of truth)
        firebase_saved = False
        if FIREBASE_UPDATES:
            logger.info(f"Attempting to save update to Firebase: {software_type} v{version_original}")
            firebase_saved = _save_updates_firebase(item)
            if firebase_saved:
                logger.info(f"Successfully saved to Firebase: {software_type} v{version_original}")
                flash(f'Đã đăng bản cập nhật thành công lên Firebase: {software_type} v{version_original}', 'success')
            else:
                logger.error(f"Failed to save to Firebase: {software_type} v{version_original}")
                flash(f'Lỗi khi lưu bản cập nhật lên Firebase: {software_type} v{version_original}', 'error')
        else:
            # Only save to local JSON if Firebase is not enabled
            logger.info(f"FIREBASE_UPDATES is False, saving to local JSON only")
            items = _load_updates()
            items.append(item)
            local_saved = _save_updates(items)
            if local_saved:
                logger.info(f"Successfully saved update to local: version='{version_original}' (exact as entered), software_type='{software_type}'")
                flash(f'Đã đăng bản cập nhật thành công: {software_type} v{version_original}', 'success')
            else:
                logger.error(f"Failed to save update to local: version='{version_original}', software_type='{software_type}'")
                flash('Lỗi khi lưu bản cập nhật', 'error')
        
        return redirect(url_for('updates'))

    # GET
    items = _load_updates()
    # Optional filter by software for admin UI
    selected_software = request.args.get('software', '').strip()
    if selected_software:
        try:
            from re import sub
            def _norm(n):
                return sub(r'[^a-z0-9]+', '', (n or '').lower())
            q = _norm(selected_software)
            items = [u for u in items if _norm(u.get('software_type')) in (q,) or q in _norm(u.get('software_type'))]
        except Exception:
            items = [u for u in items if u.get('software_type') == selected_software]
    # Sort newest first
    items = sorted(items, key=lambda x: (x.get('release_date',''), x.get('created_at','')), reverse=True)

    # Build counts per software for UI (normalized)
    all_items = _load_updates()
    def _cnt(target):
        tq = _normalize_software_name(target)
        c = 0
        for u in all_items:
            s = _normalize_software_name(u.get('software_type'))
            if s == tq or tq in s or s in tq:
                c += 1
        return c
    counts = {
        'Cubase PR': _cnt('Cubase PR'),
        'Cubase MacOS': _cnt('Cubase MacOS'),
        'Studio One Pro': _cnt('Studio One Pro'),
        'All': len(all_items)
    }

    return render_template('updates.html', updates=items, selected_software=selected_software, counts=counts)

def _delete_update_firebase(item):
    """Delete an update item from Firebase (Realtime DB or Firestore) and update/delete latest if needed"""
    ok = _init_firebase_if_needed()
    if not ok:
        logger.warning("Firebase not initialized, skipping Firebase delete")
        return False
    
    try:
        software_type = item.get('software_type', '')
        version = item.get('version', '')
        
        # Map software type to Firebase collection
        collections_map = {
            'Cubase PR': 'updates_pc',
            'Cubase MacOS': 'updates_mac',
            'Studio One Pro': 'updates_s1'
        }
        
        collection_name = collections_map.get(software_type)
        if not collection_name:
            logger.warning(f"Unknown software type '{software_type}', cannot delete from Firebase")
            return False
        
        # Create version key (replace dots with underscores)
        version_key = version.replace('.', '_').lstrip('v')
        
        if FIREBASE_DB_KIND == 'realtime':
            from firebase_admin import db as fb_db
            
            # Check if this is the latest update
            latest_ref = fb_db.reference(f"{collection_name}/latest")
            latest_data = latest_ref.get()
            is_latest = False
            if latest_data and isinstance(latest_data, dict):
                latest_version = latest_data.get('version', '')
                if latest_version == version:
                    is_latest = True
                    logger.info(f"Update being deleted is the current 'latest' ({software_type} v{version})")
            
            # Delete from history
            ref = fb_db.reference(f"{collection_name}/history/{version_key}")
            ref.delete()
            logger.info(f"Deleted update from Firebase Realtime DB: {collection_name}/history/{version_key} ({software_type} v{version})")
            
            # If this was the latest, update or delete latest
            if is_latest:
                # Load all remaining updates from history
                history_ref = fb_db.reference(f"{collection_name}/history")
                history_data = history_ref.get() or {}
                
                if history_data and isinstance(history_data, dict) and len(history_data) > 0:
                    # Find the newest version
                    newest_item = None
                    newest_version = None
                    
                    for key, update_data in history_data.items():
                        if isinstance(update_data, dict):
                            update_version = update_data.get('version', '')
                            if update_version:
                                if newest_version is None:
                                    newest_item = update_data
                                    newest_version = update_version
                                else:
                                    comparison = _compare_versions(update_version, newest_version)
                                    if comparison > 0:  # update_version is newer
                                        newest_item = update_data
                                        newest_version = update_version
                    
                    if newest_item and newest_version:
                        # Update latest with the newest remaining update
                        latest_ref.set(newest_item)
                        logger.info(f"Updated 'latest' to {software_type} v{newest_version} after deleting previous latest")
                    else:
                        # No valid updates found, delete latest
                        latest_ref.delete()
                        logger.info(f"Deleted 'latest' node as no updates remain in history")
                else:
                    # No history left, delete latest
                    latest_ref.delete()
                    logger.info(f"Deleted 'latest' node as history is now empty")
            
            return True
        else:
            # Firestore
            from firebase_admin import firestore
            client = firestore.client()
            
            # Check if this is the latest update
            latest_doc_ref = client.collection(collection_name).document('latest')
            latest_doc = latest_doc_ref.get()
            is_latest = False
            if latest_doc.exists:
                latest_data = latest_doc.to_dict()
                latest_version = latest_data.get('version', '')
                if latest_version == version:
                    is_latest = True
                    logger.info(f"Update being deleted is the current 'latest' ({software_type} v{version})")
            
            # Delete from collection
            doc_ref = client.collection(collection_name).document(version_key)
            doc_ref.delete()
            logger.info(f"Deleted update from Firestore: {collection_name}/{version_key} ({software_type} v{version})")
            
            # If this was the latest, update or delete latest
            if is_latest:
                # Load all remaining updates
                remaining_docs = client.collection(collection_name).stream()
                newest_item = None
                newest_version = None
                
                for doc in remaining_docs:
                    if doc.id == 'latest':
                        continue  # Skip latest document
                    d = doc.to_dict()
                    if d:
                        update_version = d.get('version', '')
                        if update_version:
                            if newest_version is None:
                                newest_item = d
                                newest_version = update_version
                            else:
                                comparison = _compare_versions(update_version, newest_version)
                                if comparison > 0:  # update_version is newer
                                    newest_item = d
                                    newest_version = update_version
                
                if newest_item and newest_version:
                    # Update latest with the newest remaining update
                    latest_doc_ref.set(newest_item)
                    logger.info(f"Updated 'latest' to {software_type} v{newest_version} after deleting previous latest")
                else:
                    # No updates left, delete latest
                    latest_doc_ref.delete()
                    logger.info(f"Deleted 'latest' document as no updates remain")
            
            return True
    except Exception as e:
        logger.error(f"Failed to delete update from Firebase: {e}", exc_info=True)
        return False

@app.route('/updates/delete/<update_id>', methods=['POST'])
@admin_required
def delete_update(update_id):
    items = _load_updates()
    # find item to delete
    target = None
    for u in items:
        if u.get('id') == update_id:
            target = u
            break
    
    if not target:
        flash('Không tìm thấy bản cập nhật', 'warning')
        return redirect(url_for('updates'))
    
    # Delete from Firebase if enabled
    firebase_deleted = False
    if FIREBASE_UPDATES:
        logger.info(f"Attempting to delete update from Firebase: {target.get('software_type')} v{target.get('version')}")
        firebase_deleted = _delete_update_firebase(target)
        if firebase_deleted:
            logger.info(f"Successfully deleted from Firebase: {target.get('software_type')} v{target.get('version')}")
        else:
            logger.error(f"Failed to delete from Firebase: {target.get('software_type')} v{target.get('version')}")
    
    # Delete file from Google Drive if file_name is a Google Drive file ID
    drive_file_deleted = False
    file_name = target.get('file_name', '')
    download_url = target.get('download_url', '')
    
    # Extract Google Drive file ID
    # Google Drive file IDs are typically 33 characters long, alphanumeric with some special chars
    drive_file_id = None
    
    # Method 1: Check if file_name is a Google Drive file ID (when upload succeeded, file_name = drive_file_id)
    if file_name:
        # Google Drive file IDs are typically 28-33 chars, alphanumeric with - and _
        # Local filenames usually have .7z or .exe extension or contain underscores in specific pattern
        if len(file_name) >= 20 and len(file_name) <= 50:
            # Check if it looks like a Google Drive ID (no .7z or .exe extension, no path separators)
            if not (file_name.endswith('.7z') or file_name.endswith('.exe')) and os.path.sep not in file_name:
                # Check if it matches Google Drive ID pattern (alphanumeric, -, _)
                if all(c.isalnum() or c in '_-' for c in file_name):
                    drive_file_id = file_name
                    logger.info(f"Detected Google Drive file ID from file_name: {drive_file_id}")
    
    # Method 2: Extract from download_url if not found
    if not drive_file_id and download_url and 'drive.google.com' in download_url:
        import re
        match = re.search(r'[?&]id=([a-zA-Z0-9_-]+)', download_url)
        if match:
            drive_file_id = match.group(1)
            logger.info(f"Extracted Google Drive file ID from download_url: {drive_file_id}")
    
    # Delete from Google Drive
    if drive_file_id:
        logger.info(f"Attempting to delete file from Google Drive: {drive_file_id}")
        drive_file_deleted = _delete_from_google_drive(drive_file_id)
        if drive_file_deleted:
            logger.info(f"Successfully deleted file from Google Drive: {drive_file_id}")
        else:
            logger.warning(f"Failed to delete file from Google Drive: {drive_file_id}")
    
    # Delete file on disk if exists (local storage - only if not from Google Drive)
    if not drive_file_id and file_name:
        try:
            fpath = os.path.join(UPDATES_UPLOAD_DIR, file_name)
            if os.path.isfile(fpath):
                os.remove(fpath)
                logger.info(f"Deleted local file: {fpath}")
        except Exception as e:
            logger.warning(f"Failed to delete update file: {e}")
    
    # Delete from local JSON (only if Firebase is not enabled)
    if not FIREBASE_UPDATES:
        new_items = [u for u in items if u.get('id') != update_id]
        if len(new_items) != len(items):
            if _save_updates(new_items):
                flash('Đã xóa bản cập nhật', 'success')
            else:
                flash('Lỗi khi xóa bản cập nhật', 'error')
        else:
            flash('Không tìm thấy bản cập nhật', 'warning')
    else:
        # If Firebase is enabled, deletion is done on Firebase
        if firebase_deleted:
            flash(f'Đã xóa bản cập nhật từ Firebase: {target.get("software_type")} v{target.get("version")}', 'success')
        else:
            flash(f'Lỗi khi xóa bản cập nhật từ Firebase: {target.get("software_type")} v{target.get("version")}', 'error')
    
    return redirect(url_for('updates'))

# Public file download for updates
@app.route('/updates/files/<path:filename>')
def download_update_file(filename):
    # Only allow .7z and .exe files from updates directory
    try:
        if not (filename.lower().endswith('.7z') or filename.lower().endswith('.exe')):
            return jsonify({'error': 'Invalid file type'}), 400
        _ensure_updates_dir()
        return send_from_directory(UPDATES_UPLOAD_DIR, filename, as_attachment=True)
    except FileNotFoundError:
        return jsonify({'error': 'File not found'}), 404
    except Exception as e:
        logger.error(f"Error serving update file {filename}: {e}")
        return jsonify({'error': 'Internal error'}), 500

# Helper to normalize software names
import re

def _normalize_software_name(name: str) -> str:
    if not name:
        return ''
    # Lowercase, remove non-alphanum, collapse
    return re.sub(r'[^a-z0-9]+', '', name.lower())

# Debug endpoint to see raw Firebase data (admin only)
@app.route('/api/updates/debug')
@admin_required
def api_updates_debug():
    """Debug endpoint to see raw data from Firebase/Server before normalization."""
    debug_info = {
        'FIREBASE_UPDATES': FIREBASE_UPDATES,
        'USE_SERVER_UPDATES': USE_SERVER_UPDATES,
        'UPDATES_SERVER_SOFTWARE_DEFAULT': UPDATES_SERVER_SOFTWARE_DEFAULT,
    }
    
    if FIREBASE_UPDATES and _init_firebase_if_needed():
        try:
            # Load raw data from each collection separately
            from firebase_admin import db as fb_db
            collections_map = {
                'updates_pc': 'Cubase PR',
                'updates_mac': 'Cubase MacOS',
                'updates_s1': 'Studio One Pro'
            }
            debug_info['collections'] = {}
            for collection_name, software_type in collections_map.items():
                try:
                    ref = fb_db.reference(collection_name)
                    raw_data = ref.get() or {}
                    debug_info['collections'][collection_name] = {
                        'software_type': software_type,
                        'is_dict': isinstance(raw_data, dict),
                        'is_list': isinstance(raw_data, list),
                        'keys': list(raw_data.keys())[:20] if isinstance(raw_data, dict) else None,
                        'count': len(raw_data) if isinstance(raw_data, (dict, list)) else 0,
                        'has_history': 'history' in raw_data if isinstance(raw_data, dict) else False,
                        'history_count': len(raw_data.get('history', {})) if isinstance(raw_data, dict) and 'history' in raw_data else 0,
                        'history_keys': list(raw_data.get('history', {}).keys())[:20] if isinstance(raw_data, dict) and 'history' in raw_data else None,
                    }
                except Exception as e:
                    debug_info['collections'][collection_name] = {'error': str(e)}
            
            raw_items = _load_updates_firebase()
            debug_info['source'] = 'Firebase'
            debug_info['raw_count'] = len(raw_items)
            debug_info['raw_items'] = []
            for item in raw_items[:10]:  # Limit to first 10 for readability
                debug_info['raw_items'].append({
                    'id': item.get('id'),
                    'keys': list(item.keys()),
                    'software_type': item.get('software_type'),
                    'version': item.get('version'),
                    'file_name': item.get('file_name') or item.get('fileName') or item.get('file_id'),
                    'download_url': item.get('download_url') or item.get('url') or item.get('downloadUrl'),
                })
        except Exception as e:
            debug_info['error'] = str(e)
            import traceback
            debug_info['traceback'] = traceback.format_exc()
    elif USE_SERVER_UPDATES:
        try:
            raw_items = _load_updates_server()
            debug_info['source'] = 'Server-cubase API'
            debug_info['raw_count'] = len(raw_items)
            debug_info['raw_items'] = raw_items[:5]  # Limit to first 5
        except Exception as e:
            debug_info['error'] = str(e)
    else:
        debug_info['source'] = 'Local JSON'
        raw_items = _load_updates_local()
        debug_info['raw_count'] = len(raw_items)
        debug_info['raw_items'] = raw_items[:5]
    
    # Also show normalized data
    normalized = _load_updates()
    debug_info['normalized_count'] = len(normalized)
    debug_info['normalized_software_types'] = {}
    for item in normalized:
        st = item.get('software_type', 'Unknown')
        debug_info['normalized_software_types'][st] = debug_info['normalized_software_types'].get(st, 0) + 1
    
    return jsonify(debug_info)

# Public API for clients to check latest updates per software
@app.route('/api/updates')
def api_updates():
    software = (request.args.get('software') or request.args.get('software_type') or request.args.get('type') or '').strip()
    latest = (request.args.get('latest') or '').strip().lower()
    items = _load_updates()
    if software:
        q = _normalize_software_name(software)
        filtered = []
        for u in items:
            s = _normalize_software_name(u.get('software_type', ''))
            if s == q or s in q or q in s:
                filtered.append(u)
        items = filtered
    # sort newest first
    items = sorted(items, key=lambda x: (x.get('release_date',''), x.get('created_at','')), reverse=True)
    if latest in ('1','true','yes','latest'):
        return jsonify(items[0] if items else {})
    return jsonify(items)

# Admin debug endpoint to inspect update source/status
@app.route('/admin/debug_updates')
@admin_required
def admin_debug_updates():
    items = _load_updates()
    return jsonify({
        'source': 'firebase' if FIREBASE_UPDATES else 'local',
        'firebase': {
            'enabled': FIREBASE_UPDATES,
            'db_kind': FIREBASE_DB_KIND,
            'collection': FIREBASE_COLLECTION,
            'error': _firebase_error
        },
        'counts': {
            'total': len(items),
            'Cubase PR': len([u for u in items if _normalize_software_name(u.get('software_type')) in (_normalize_software_name('Cubase PR'),)]),
            'Cubase MacOS': len([u for u in items if _normalize_software_name(u.get('software_type')) in (_normalize_software_name('Cubase MacOS'),)]),
            'Studio One Pro': len([u for u in items if _normalize_software_name(u.get('software_type')) in (_normalize_software_name('Studio One Pro'),)])
        },
        'sample': items[:3]
    })

if __name__ == '__main__':
    logger.info("Starting Flask app with API integration...")
    app.run(debug=True, host='0.0.0.0', port=5000)
