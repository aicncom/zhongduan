# 办公终端管理系统
# 双击运行此文件即可启动

import os
import subprocess
import socket
from datetime import datetime
from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    send_file,
    flash,
    jsonify,
)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
import io
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.secret_key = "office-terminal-management-secret-key"

# 配置
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app.config["SQLALCHEMY_DATABASE_URI"] = (
    f"sqlite:///{os.path.join(BASE_DIR, 'devices.db')}"
)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["DEBUG"] = True
app.config["PORT"] = 5000

db = SQLAlchemy(app)


# 数据库模型
class Device(db.Model):
    __tablename__ = "device"
    id = db.Column(db.Integer, primary_key=True)
    ip = db.Column(db.String(50), unique=True, nullable=False)
    mac = db.Column(db.String(50))
    name = db.Column(db.String(100))
    type = db.Column(db.String(20))
    department = db.Column(db.String(50))
    username = db.Column(db.String(50))
    position = db.Column(db.String(100))
    remark = db.Column(db.String(500))
    create_time = db.Column(db.DateTime, default=datetime.now)


class User(db.Model):
    __tablename__ = "user"
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)


# 初始化数据库
def init_db():
    with app.app_context():
        db.create_all()
        # 创建默认管理员用户
        if not User.query.filter_by(username="admin").first():
            user = User(
                username="admin", password_hash=generate_password_hash("admin123")
            )
            db.session.add(user)
            db.session.commit()


# 路由
@app.route("/")
def index():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    search_query = request.args.get("search", "")
    search_type = request.args.get("search_type", "")
    sort_by = request.args.get("sort_by", "id")
    sort_order = request.args.get("sort_order", "asc")

    query = Device.query
    if search_query:
        if search_type == "ip":
            query = query.filter(Device.ip.contains(search_query))
        elif search_type == "department":
            query = query.filter(Device.department.contains(search_query))
        elif search_type == "type":
            query = query.filter(Device.type.contains(search_query))
        elif search_type == "username":
            query = query.filter(Device.username.contains(search_query))
        else:
            query = query.filter(
                (Device.ip.contains(search_query))
                | (Device.name.contains(search_query))
                | (Device.department.contains(search_query))
                | (Device.username.contains(search_query))
            )

    def ip_to_tuple(ip_str):
        if not ip_str:
            return (0, 0, 0, 0)
        try:
            return tuple(int(x) for x in ip_str.split("."))
        except:
            return (0, 0, 0, 0)

    all_devices = query.all()

    if sort_by == "ip":
        all_devices.sort(
            key=lambda x: ip_to_tuple(x.ip), reverse=(sort_order == "desc")
        )
    else:
        sort_column = getattr(Device, sort_by, Device.create_time)
        all_devices.sort(
            key=lambda x: getattr(x, sort_by) or "", reverse=(sort_order == "desc")
        )

    devices = all_devices

    departments = [
        d[0] for d in db.session.query(Device.department).distinct().all() if d[0]
    ]
    types = [d[0] for d in db.session.query(Device.type).distinct().all() if d[0]]
    usernames = [
        d[0] for d in db.session.query(Device.username).distinct().all() if d[0]
    ]

    return render_template(
        "index.html",
        devices=devices,
        search_query=search_query,
        search_type=search_type,
        sort_by=sort_by,
        sort_order=sort_order,
        departments=departments,
        types=types,
        usernames=usernames,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username")
        password = request.form.get("password")

        user = User.query.filter_by(username=username).first()
        if user and check_password_hash(user.password_hash, password):
            session["logged_in"] = True
            session["username"] = username
            return redirect(url_for("index"))
        else:
            flash("用户名或密码错误", "danger")

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/change-password", methods=["GET", "POST"])
def change_password():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    if request.method == "POST":
        old_password = request.form.get("old_password")
        new_password = request.form.get("new_password")
        confirm_password = request.form.get("confirm_password")

        user = User.query.filter_by(username=session["username"]).first()

        if not check_password_hash(user.password_hash, old_password):
            flash("原密码错误", "danger")
        elif new_password != confirm_password:
            flash("两次输入的新密码不一致", "danger")
        elif len(new_password) < 6:
            flash("新密码长度至少6位", "danger")
        else:
            user.password_hash = generate_password_hash(new_password)
            db.session.commit()
            flash("密码修改成功", "success")

    return render_template("change_password.html")


@app.route("/device/add", methods=["GET", "POST"])
def add_device():
    if not session.get("logged_in"):
        return jsonify({"success": False, "message": "未登录"}), 401

    if request.method == "POST":
        ip = request.form.get("ip", "").strip()
        username = request.form.get("username", "").strip()

        if not ip:
            return jsonify({"success": False, "message": "请输入IP地址"})

        if not username:
            return jsonify({"success": False, "message": "请输入使用人"})

        # IP唯一性检查
        if Device.query.filter_by(ip=ip).first():
            return jsonify({"success": False, "message": f"IP {ip} 已存在"})

        device = Device(
            ip=ip,
            mac=request.form.get("mac", "").strip(),
            name="",
            type=request.form.get("type", "").strip(),
            department=request.form.get("department", "").strip(),
            username=username,
            position=request.form.get("position", "").strip(),
            remark=request.form.get("remark", "").strip(),
        )
        db.session.add(device)
        db.session.commit()

        return jsonify({"success": True, "message": "添加成功"})

    return redirect(url_for("index"))


@app.route("/device/edit/<int:id>", methods=["GET", "POST"])
def edit_device(id):
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    device = Device.query.get_or_404(id)

    if request.method == "POST":
        ip = request.form.get("ip")

        # IP唯一性检查（排除自身）
        existing = Device.query.filter(Device.ip == ip, Device.id != id).first()
        if existing:
            flash(f"IP {ip} 已被其他设备使用", "danger")
        else:
            device.ip = ip
            device.mac = request.form.get("mac") or ""
            device.name = request.form.get("name") or ""
            device.type = request.form.get("type") or ""
            device.department = request.form.get("department") or ""
            device.username = request.form.get("username") or ""
            device.position = request.form.get("position") or ""
            device.remark = request.form.get("remark") or ""
            db.session.commit()
            flash("设备信息已更新", "success")

        # Render index with updated data
        devices = Device.query.order_by(Device.id.asc()).all()
        departments = [
            d[0] for d in db.session.query(Device.department).distinct().all() if d[0]
        ]
        types = [d[0] for d in db.session.query(Device.type).distinct().all() if d[0]]
        return render_template(
            "index.html",
            devices=devices,
            departments=departments,
            types=types,
            sort_by="id",
            sort_order="asc",
        )

    return redirect(url_for("index"))


@app.route("/device/delete/<int:id>", methods=["POST"])
def delete_device(id):
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    device = Device.query.get_or_404(id)
    db.session.delete(device)
    db.session.commit()
    flash("设备已删除", "success")
    return redirect(url_for("index"))


@app.route("/ping/<int:id>")
def ping_device(id):
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    device = Device.query.get_or_404(id)
    ip = device.ip

    try:
        # Windows使用 ping -n 1, Linux使用 ping -c 1
        param = "-n" if os.name == "nt" else "-c"
        result = subprocess.run(
            ["ping", param, "1", "-w", "2", ip], capture_output=True, timeout=3
        )
        if result.returncode == 0:
            flash(f"设备 {device.name} ({ip}) 在线", "success")
        else:
            flash(f"设备 {device.name} ({ip}) 离线", "warning")
    except Exception as e:
        flash(f"检测失败: {str(e)}", "danger")

    return redirect(url_for("index"))


@app.route("/ip-stats")
def ip_stats():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    devices = Device.query.all()
    stats = {}
    for device in devices:
        # 按前三段统计（如 192.168.1）
        parts = device.ip.split(".")
        if len(parts) >= 3:
            segment = ".".join(parts[:3])
            stats[segment] = stats.get(segment, 0) + 1

    stats = sorted(stats.items(), key=lambda x: x[0])
    return render_template("ip_stats.html", stats=stats)


@app.route("/export")
def export_excel():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    devices = Device.query.all()

    wb = Workbook()
    ws = wb.active
    ws.title = "设备列表"

    # 表头
    headers = [
        "ID",
        "IP地址",
        "MAC地址",
        "设备名称",
        "设备类型",
        "部门",
        "使用人",
        "位置",
        "备注",
        "创建时间",
    ]
    ws.append(headers)

    # 数据
    for d in devices:
        ws.append(
            [
                d.id,
                d.ip,
                d.mac,
                d.name,
                d.type,
                d.department,
                d.username,
                d.position,
                d.remark,
                d.create_time.strftime("%Y-%m-%d %H:%M:%S"),
            ]
        )

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"设备列表_{datetime.now().strftime('%Y%m%d')}.xlsx",
    )


@app.route("/template")
def download_template():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    wb = Workbook()
    ws = wb.active
    ws.title = "设备导入模板"

    headers = [
        "IP地址",
        "MAC地址",
        "设备名称",
        "设备类型",
        "部门",
        "使用人",
        "位置",
        "备注",
    ]
    ws.append(headers)

    ws.append(
        [
            "192.168.1.100",
            "00:11:22:33:44:55",
            "示例电脑",
            "电脑",
            "技术部",
            "张三",
            "3楼301室",
            "备注信息",
        ]
    )

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="设备导入模板.xlsx",
    )


@app.route("/import", methods=["GET", "POST"])
def import_excel():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    if request.method == "POST":
        if "file" not in request.files:
            flash("请选择文件", "danger")
            return redirect(request.url)

        file = request.files["file"]
        if file.filename == "":
            flash("请选择文件", "danger")
            return redirect(request.url)

        try:
            wb = load_workbook(file)
            ws = wb.active

            # 跳过表头
            rows = list(ws.iter_rows(min_row=2, values_only=True))

            imported = 0
            skipped = 0

            for row in rows:
                if not row[0]:  # IP为空则跳过
                    continue

                ip = str(row[0]).strip()

                # IP去重检查
                existing = Device.query.filter_by(ip=ip).first()
                if existing:
                    skipped += 1
                    continue

                device = Device(
                    ip=ip,
                    mac=str(row[1]).strip() if row[1] else "",
                    name=str(row[2]).strip() if row[2] else "",
                    type=str(row[3]).strip() if row[3] else "",
                    department=str(row[4]).strip() if row[4] else "",
                    username=str(row[5]).strip() if row[5] else "",
                    position=str(row[6]).strip() if row[6] else "",
                    remark=str(row[7]).strip() if row[7] else "",
                )
                db.session.add(device)
                imported += 1

            db.session.commit()
            flash(
                f"导入完成：成功 {imported} 条，跳过 {skipped} 条（IP重复）", "success"
            )

        except Exception as e:
            flash(f"导入失败: {str(e)}", "danger")

    return render_template("import.html")


@app.errorhandler(404)
def not_found(e):
    return render_template("404.html"), 404


if __name__ == "__main__":
    init_db()
    print(f"\n=== 办公终端管理系统 ===")
    print(f"访问地址: http://127.0.0.1:{app.config['PORT']}")
    print(f"初始账号: admin")
    print(f"初始密码: admin123")
    print(f"======================\n")
    app.run(host="127.0.0.1", port=app.config["PORT"], debug=True)
