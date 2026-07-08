import pandas as pd
import os

if not os.path.exists('test_data'):
    os.makedirs('test_data')

# =============================================
# SHEET 1: Login_Data
# =============================================
login_data = pd.DataFrame({
    'Role': ['I&PR (BO)', 'I&PR (ASO)', 'I&PR (SO)'],
    'User_Type': ['I & PR Department', 'I & PR Department', 'I & PR Department'],
    'Authority': ['Section User', 'Section User', 'Section User'],
    'Adv_Type': ['Electronic Media', 'Electronic Media', 'Electronic Media'],
    'User_ID': ['9861191190', '9776173089', '6371255232'],
    'Password': ['Inprpassword@123', 'Inprpassword@123', 'Inprpassword@123']
})

# =============================================
# SHEET 2: Request_Form_Data
# =============================================
request_form_data = pd.DataFrame({
    'Field_ID': [
        'cpg_name', 'department_list', 'payment_by', 'issuing_authority',
        'cpg_letter', 'cpg_letter_no', 'letter_issue_date',
        'cost_value', 'gstNoValue', 'cpg_description',
        'media_type', 'tv_view_type', 'startdate', 'enddate',
        'cpg_image', 'spotValue', 'duration'
    ],
    'Value': [
        'DYNAMIC_SUBJECT', 'Agriculture Department', 'Advertisers', 'Secretary',
        'C:\\Users\\secuo\\ownCloud\\Testing docs for test\\CULTURE DEPARTMENT\\TEST1.pdf',
        'LTR/2026/001', 'DYNAMIC_DATE',
        '5841', '854586541', 'DYNAMIC_REMARK',
        'TV', 'TVC', 'DYNAMIC_DATE', 'DYNAMIC_DATE',
        'www.example.com', '5', '20'
    ],
    'Type': [
        'dynamic', 'select2', 'select', 'text',
        'file', 'text', 'dynamic',
        'text', 'text', 'dynamic',
        'select', 'select', 'dynamic', 'dynamic',
        'text', 'text', 'text'
    ]
})

# =============================================
# SHEET 3: Channels_Data
# =============================================
channels_data = pd.DataFrame({
    'Channel': ['OTV', 'Kanak News'],
    'Action': ['Add', 'Add']
})

# =============================================
# SHEET 4: Media_Plan_Data
# =============================================
media_plan_data = pd.DataFrame({
    'Field_ID': [
        'channel_type', 'channel_name_1', 'channel_name_2',
        'startdate', 'enddate', 'duration', 'contentNo', 'tb1', 'tb2'
    ],
    'Value': [
        'News', 'OTV', 'Kanak News',
        'DYNAMIC_DATE', 'DYNAMIC_DATE', '5', '6',
        '06:00 AM - 12:00 PM', '12:00 PM - 05:00 PM'
    ]
})

# =============================================
# SHEET 5: Element_Selectors - FIXED LENGTH
# =============================================
element_selectors = pd.DataFrame({
    'Element_Name': [
        'admin_usertype', 'authorId', 'advertisement_type_select',
        'admin_userName', 'admin_password', 'captchaTxt',
        'login_btn', 'new_request',
        'cpg_name', 'department_list', 'payment_by', 'issuing_authority',
        'cpg_letter', 'cpg_letter_no', 'letter_issue_date',
        'cost_value', 'gstNoValue', 'cpg_description',
        'media_type', 'tv_view_type', 'startdate', 'enddate',
        'cpg_image', 'spotValue', 'duration',
        'add_btn', 'save_btn', 'addChannelDiv', 'channel_name',
        'submitButton', 'mediaPlanBtnDiv', 'channel_type', 'contentNo',
        'add_time_band', 'save_media_plan', 'release_order_tab',
        'saveROBtn', 'approveRoBtn', 'select_current_status',
        'saveAssignCampaign', 'logoutbtn', 'logout_confirm'
    ],
    'Selector_Type': [
        'id', 'id', 'id', 'id', 'id', 'id',
        'xpath', 'xpath',
        'id', 'id', 'id', 'id', 'id', 'id', 'id',
        'id', 'id', 'id', 'id', 'id', 'id', 'id',
        'id', 'id', 'id',
        'xpath', 'id', 'id', 'id', 'id', 'id', 'id', 'id',
        'id', 'xpath', 'id', 'id', 'id', 'id', 'id', 'id',
        'xpath'
    ],
    'Selector_Value': [
        'admin_usertype', 'authorId', 'advertisement_type_select',
        'admin_userName', 'admin_password', 'captchaTxt',
        '//button[contains(text(), "Login")]',
        '//a[contains(text(), "New Request")]',
        'cpg_name', 'department_list', 'payment_by', 'issuing_authority',
        'cpg_letter', 'cpg_letter_no', 'letter_issue_date',
        'cost_value', 'gstNoValue', 'cpg_description',
        'media_type', 'tv_view_type', 'startdate', 'enddate',
        'cpg_image', 'spotValue', 'duration',
        '//button[contains(text(), "Add")]', 'saveReq_btn',
        'addChannelDiv', 'channel_name', 'submitButton',
        'mediaPlanBtnDiv', 'channel_type', 'contentNo',
        'add_time_band', '//button[contains(text(), "Save")]',
        'tab3', 'saveROBtn', 'approveRoBtn',
        'select_current_status', 'saveAssignCampaign', 'logoutbtn',
        '//button[contains(text(), "Yes, Logout!")]'
    ]
})

# =============================================
# SHEET 6: Dynamic_Values
# =============================================
dynamic_values = pd.DataFrame({
    'Type': ['DYNAMIC_SUBJECT', 'DYNAMIC_DATE', 'DYNAMIC_REMARK'],
    'Value': ['ELEC_REQ_{timestamp}', '{current_date + 7 days}', 'Date: {date} Time: {time}'],
    'Description': ['Unique request ID', 'Future date', 'Timestamped remark']
})

# =============================================
# SHEET 7: Popup_Options
# =============================================
popup_options = pd.DataFrame({
    'Popup_Type': [
        'SELECT LOGIN TYPE', 'SELECT LOGIN TYPE', 'SELECT LOGIN TYPE',
        'SELECT REQUESTING DEPARTMENT', 'SELECT REQUESTING DEPARTMENT',
        'SELECT PAYMENT BY', 'SELECT PAYMENT BY',
        'ADD CHANNEL', 'ADD CHANNEL'
    ],
    'Option': [
        'I&PR (BO)', 'I&PR (ASO)', 'I&PR (SO)',
        'I&PR Department', 'Agriculture Department',
        'I&PR Department', 'Advertisers',
        'OTV', 'Kanak News'
    ]
})

# =============================================
# SAVE TO EXCEL
# =============================================
with pd.ExcelWriter('test_data/inpr_electronics_test_data.xlsx', engine='openpyxl') as writer:
    login_data.to_excel(writer, sheet_name='Login_Data', index=False)
    request_form_data.to_excel(writer, sheet_name='Request_Form_Data', index=False)
    channels_data.to_excel(writer, sheet_name='Channels_Data', index=False)
    media_plan_data.to_excel(writer, sheet_name='Media_Plan_Data', index=False)
    element_selectors.to_excel(writer, sheet_name='Element_Selectors', index=False)
    dynamic_values.to_excel(writer, sheet_name='Dynamic_Values', index=False)
    popup_options.to_excel(writer, sheet_name='Popup_Options', index=False)

print("✅ Excel file created: test_data/inpr_electronics_test_data.xlsx")
print("📊 Sheets created:")
print("   - Login_Data")
print("   - Request_Form_Data")
print("   - Channels_Data")
print("   - Media_Plan_Data")
print("   - Element_Selectors")
print("   - Dynamic_Values")
print("   - Popup_Options")