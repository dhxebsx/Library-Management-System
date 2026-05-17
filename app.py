from flask import Flask, render_template, request, redirect, session
import sqlite3
from datetime import datetime, timedelta
import pandas as pd

app = Flask(__name__)
app.secret_key = 'library2026'

# 初始化数据库
def init_db():
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS books
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                 name TEXT, author TEXT, count INTEGER,
                 category TEXT DEFAULT '未分类', borrow_days INTEGER DEFAULT 30)''')
    c.execute('''CREATE TABLE IF NOT EXISTS users
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                 username TEXT, password TEXT, role TEXT,
                 nickname TEXT DEFAULT '', stu_id TEXT DEFAULT '')''')
    c.execute('''CREATE TABLE IF NOT EXISTS records
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                 book_id INTEGER, user_id INTEGER,
                 borrow_time TEXT, return_time TEXT, status TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS fines
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                 user_id INTEGER, record_id INTEGER,
                 fine_money REAL, create_time TEXT, is_pay INTEGER DEFAULT 0)''')
    c.execute("SELECT * FROM users WHERE username='admin'")
    if not c.fetchone():
        c.execute("INSERT INTO users (username,password,role) VALUES ('admin','123456','admin')")
    conn.commit()
    conn.close()

# 登录
@app.route('/')
def login():
    return render_template('login.html')

@app.route('/login', methods=['POST'])
def do_login():
    u = request.form.get('username')
    p = request.form.get('password')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("SELECT * FROM users WHERE username=? AND password=?", (u, p))
    user = c.fetchone()
    conn.close()
    if user:
        session['user'] = u
        session['role'] = user[3]
        session['uid'] = user[0]
        if user[3] == 'admin':
            return redirect('/admin/index')
        else:
            return redirect('/user/index')
    return "登录失败"

# -------------------------- 管理员独立路由 --------------------------
@app.route('/admin/index')
def admin_index():
    if session.get('role') != 'admin':
        return redirect('/')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    book_total = len(c.execute("SELECT * FROM books").fetchall())
    user_total = len(c.execute("SELECT * FROM users").fetchall())
    record_total = len(c.execute("SELECT * FROM records").fetchall())
    conn.close()
    return render_template('admin_index.html',
                           book_total=book_total,
                           user_total=user_total,
                           record_total=record_total)

@app.route('/admin/books')
def admin_books():
    if session.get('role') != 'admin':
        return redirect('/')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    keyword = request.args.get('keyword', '')
    if keyword:
        c.execute("SELECT * FROM books WHERE name LIKE ? OR author LIKE ?",
                  ('%' + keyword + '%', '%' + keyword + '%'))
    else:
        c.execute("SELECT * FROM books")
    books = c.fetchall()
    conn.close()
    return render_template('admin_books.html', books=books, keyword=keyword)

@app.route('/admin/users')
def admin_users():
    if session.get('role') != 'admin':
        return redirect('/')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    users = c.execute("SELECT * FROM users").fetchall()
    conn.close()
    return render_template('admin_users.html', users=users)

@app.route('/admin/records')
def admin_records():
    if session.get('role') != 'admin':
        return redirect('/')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute('''SELECT records.id,books.name,users.username,
                 borrow_time,return_time,status
                 FROM records
                 JOIN books ON records.book_id=books.id
                 JOIN users ON records.user_id=users.id''')
    records = c.fetchall()
    conn.close()
    return render_template('admin_records.html', records=records)

# 图书操作
@app.route('/admin/book/add', methods=['POST'])
def admin_book_add():
    if session.get('role') != 'admin': return "无权限"
    name = request.form.get('name')
    author = request.form.get('author')
    count = request.form.get('count')
    category = request.form.get('category')
    borrow_days = request.form.get('borrow_days')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("INSERT INTO books (name,author,count,category,borrow_days) VALUES (?,?,?,?,?)",
              (name,author,count,category,borrow_days))
    conn.commit()
    conn.close()
    return redirect('/admin/books')

@app.route('/admin/book/edit/<int:id>')
def admin_book_edit(id):
    if session.get('role') != 'admin': return "无权限"
    conn = sqlite3.connect('library.db')
    book = conn.cursor().execute("SELECT * FROM books WHERE id=?", (id,)).fetchone()
    conn.close()
    return render_template('edit.html', book=book)

@app.route('/admin/book/update/<int:id>', methods=['POST'])
def admin_book_update(id):
    if session.get('role') != 'admin': return "无权限"
    name = request.form.get('name')
    author = request.form.get('author')
    count = request.form.get('count')
    category = request.form.get('category')
    borrow_days = request.form.get('borrow_days')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("UPDATE books SET name=?,author=?,count=?,category=?,borrow_days=? WHERE id=?",
              (name,author,count,category,borrow_days,id))
    conn.commit()
    conn.close()
    return redirect('/admin/books')

@app.route('/admin/book/delete/<int:id>')
def admin_book_delete(id):
    if session.get('role') != 'admin': return "无权限"
    conn = sqlite3.connect('library.db')
    conn.cursor().execute("DELETE FROM books WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return redirect('/admin/books')

# ✅ 批量导入图书（Excel）
@app.route('/admin/book/import', methods=['POST'])
def admin_book_import():
    if session.get('role') != 'admin':
        return "无权限"
    
    file = request.files.get('excel_file')
    if not file or file.filename == '':
        return "请选择Excel文件"

    try:
        df = pd.read_excel(file, engine='openpyxl')
        required = ['name','author','count','category','borrow_days']
        for col in required:
            if col not in df.columns:
                return f"Excel缺少列：{col}"

        conn = sqlite3.connect('library.db')
        c = conn.cursor()
        for _, row in df.iterrows():
            c.execute('''INSERT INTO books
                (name, author, count, category, borrow_days)
                VALUES (?,?,?,?,?)''',
                (row['name'], row['author'], int(row['count']),
                 row['category'], int(row['borrow_days'])))
        conn.commit()
        conn.close()
        return redirect('/admin/books')
    except Exception as e:
        return f"导入失败：{str(e)}"

# 用户操作
@app.route('/admin/user/add', methods=['POST'])
def admin_user_add():
    if session.get('role') != 'admin': return "无权限"
    username = request.form.get('username')
    pwd = request.form.get('password')
    nickname = request.form.get('nickname')
    stuid = request.form.get('stu_id')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("INSERT INTO users (username,password,role,nickname,stu_id) VALUES (?,?,?,?,?)",
              (username,pwd,'user',nickname,stuid))
    conn.commit()
    conn.close()
    return redirect('/admin/users')

# -------------------------- 普通用户独立路由 --------------------------
@app.route('/user/index')
def user_index():
    if 'user' not in session or session.get('role') != 'user':
        return redirect('/')
    keyword = request.args.get('keyword', '')
    category = request.args.get('category','全部')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    if keyword and category != '全部':
        c.execute("SELECT * FROM books WHERE category=? AND (name LIKE ? OR author LIKE ?)",
                  (category,f'%{keyword}%',f'%{keyword}%'))
    elif keyword:
        c.execute("SELECT * FROM books WHERE name LIKE ? OR author LIKE ?",(f'%{keyword}%',f'%{keyword}%'))
    elif category != '全部':
        c.execute("SELECT * FROM books WHERE category=?",(category,))
    else:
        c.execute("SELECT * FROM books")
    books = c.fetchall()
    c.execute("SELECT DISTINCT category FROM books")
    cate_list = [i[0] for i in c.fetchall()]
    conn.close()
    return render_template('user.html', books=books, keyword=keyword,cate_list=cate_list,now_cate=category)

@app.route('/user/center')
def user_center():
    if 'user' not in session:
        return redirect('/')
    uid = session['uid']
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    user = c.execute("SELECT * FROM users WHERE id=?",(uid,)).fetchone()
    borrow_num = len(c.execute("SELECT * FROM records WHERE user_id=? AND status!='已归还'",(uid,)).fetchall())
    conn.close()
    return render_template('user_center.html',user=user,borrow_num=borrow_num)

@app.route('/user/records')
def user_records():
    if 'user' not in session:
        return redirect('/')
    uid = session['uid']
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute('''SELECT records.id,books.name,borrow_time,return_time,status
                 FROM records
                 JOIN books ON records.book_id=books.id
                 WHERE user_id=?''', (uid,))
    records = c.fetchall()
    conn.close()
    return render_template('records.html', records=records, role='user')

# -------------------------- 公共功能 --------------------------
@app.route('/change_pwd')
def change_pwd():
    if 'user' not in session:
        return redirect('/')
    return render_template('change_pwd.html')

@app.route('/do_change_pwd', methods=['POST'])
def do_change_pwd():
    if 'user' not in session:
        return redirect('/')
    old = request.form.get('old_pwd')
    new = request.form.get('new_pwd')
    uid = session.get('uid')
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("SELECT password FROM users WHERE id=? AND password=?", (uid, old))
    if not c.fetchone():
        conn.close()
        return "原密码错误！"
    c.execute("UPDATE users SET password=? WHERE id=?", (new, uid))
    conn.commit()
    conn.close()
    return "修改成功！请重新登录 <a href='/logout'>返回登录</a>"

@app.route('/borrow/<int:book_id>')
def borrow(book_id):
    uid = session.get('uid')
    if not uid: return redirect('/')
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    book = c.execute("SELECT count FROM books WHERE id=?", (book_id,)).fetchone()
    if not book or book[0] <= 0: return "库存不足"
    c.execute("SELECT * FROM records WHERE book_id=? AND user_id=? AND status='未归还'", (book_id, uid))
    if c.fetchone(): return "你已借阅此书，不可重复借阅"
    c.execute("INSERT INTO records (book_id,user_id,borrow_time,return_time,status) VALUES (?,?,?,?,'未归还')", (book_id, uid, now, '未归还'))
    c.execute("UPDATE books SET count=count-1 WHERE id=?", (book_id,))
    conn.commit()
    conn.close()
    if session.get('role') == 'admin':
        return redirect('/admin/books')
    else:
        return redirect('/user/index')

@app.route('/request_return/<int:record_id>')
def request_return(record_id):
    if session.get('role') != 'user': return "无权限"
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    c.execute("SELECT * FROM records WHERE id=? AND user_id=? AND status='未归还'", (record_id, session.get('uid')))
    if not c.fetchone(): return "操作失败"
    c.execute("UPDATE records SET status='待管理员确认' WHERE id=?", (record_id,))
    conn.commit()
    conn.close()
    return redirect('/user/records')

@app.route('/confirm_return/<int:record_id>')
def confirm_return(record_id):
    if session.get('role') != 'admin': return "无权限"
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    conn = sqlite3.connect('library.db')
    c = conn.cursor()
    rec = c.execute("SELECT * FROM records WHERE id=? AND status='待管理员确认'", (record_id,)).fetchone()
    if not rec: return "无待确认申请"
    book_id = rec[1]
    borrow_time = rec[3]
    user_id = rec[2]
    c.execute("SELECT borrow_days FROM books WHERE id=?",(book_id,))
    limit_day = c.fetchone()[0]
    borrow_dt = datetime.strptime(borrow_time,"%Y-%m-%d %H:%M")
    now_dt = datetime.now()
    diff_day = (now_dt - borrow_dt).days
    fine = 0.0
    if diff_day > limit_day:
        fine = round((diff_day - limit_day) * 0.5,2)
    c.execute("UPDATE records SET status='已归还', return_time=? WHERE id=?", (now, record_id))
    c.execute("UPDATE books SET count=count+1 WHERE id=?", (book_id,))
    if fine > 0:
        c.execute("INSERT INTO fines(user_id,record_id,fine_money,create_time) VALUES (?,?,?,?)",
                  (user_id,record_id,fine,now))
    conn.commit()
    conn.close()
    return redirect('/admin/records')

@app.route('/records')
def records():
    if 'user' not in session: return redirect('/')
    if session.get('role') == 'admin':
        return redirect('/admin/records')
    else:
        return redirect('/user/records')

@app.route('/logout')
def logout():
    session.clear()
    return redirect('/')

if __name__ == '__main__':
    init_db()
    app.run(port=5000, debug=True)