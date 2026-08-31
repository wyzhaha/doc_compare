import traceback
try:
    from app_new import app
    app.run(debug=True, host='0.0.0.0', port=5000)
except Exception as e:
    print('错误:', e)
    traceback.print_exc()