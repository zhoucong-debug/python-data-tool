"""本机网页应用和批量处理命令。运行 python app.py --help 查看选项。"""
from __future__ import annotations

import argparse
import io
import secrets
import threading
import time
import webbrowser
from collections import OrderedDict
from pathlib import Path

from processor import DataError, MISSING, OPERATORS, SAMPLES, as_text, load_batch, process
from report import export_excel


def create_app():
    from flask import Flask, abort, jsonify, request, send_file

    app = Flask(__name__)
    app.config.update(MAX_CONTENT_LENGTH=32 * 1024**2, TRUSTED_HOSTS=["127.0.0.1", "localhost"])
    app.json.ensure_ascii = False
    # 只保留最近四批。随机标识在当前页面内有效，原文件不会写入项目目录。
    cache = OrderedDict()
    lock = threading.Lock()

    @app.before_request
    def local_request():
        if request.method == "POST" and request.headers.get("X-Local-Tool") != "1":
            abort(403)
        with lock:
            while cache and next(iter(cache.values()))["time"] < time.monotonic() - 1800:
                cache.popitem(last=False)

    @app.after_request
    def headers(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'")
        return response

    @app.errorhandler(DataError)
    def invalid(exc):
        return jsonify(error=str(exc)), 400

    @app.errorhandler(413)
    def too_large(_):
        return jsonify(error="上传内容超过 32 MB，请将文件分批导入。"), 413

    @app.get("/")
    def index():
        return app.send_static_file("index.html")

    @app.get("/sample/<int:index>")
    def sample(index):
        if index >= len(SAMPLES):
            abort(404)
        return send_file(SAMPLES[index])

    @app.post("/api/import")
    def upload():
        files = request.files.getlist("files")
        if not 1 <= len(files) <= 30:
            raise DataError("一次请选择 1 至 30 份表格。")
        batch = load_batch((Path(item.filename).name, item.read()) for item in files)
        token = secrets.token_urlsafe(24)
        with lock:
            cache[token] = dict(batch=batch, time=time.monotonic(), result=None, rules=None)
            if len(cache) > 4:
                cache.popitem(last=False)
        return jsonify(token=token, sources=batch.sources, columns=list(batch.raw.columns))

    @app.post("/api/clear")
    def clear():
        with lock:
            cache.pop(request.get_json()["token"], None)
        return "", 204

    @app.post("/api/preview")
    @app.post("/api/export")
    def view():
        payload = request.get_json()
        token = payload.get("token")
        with lock:
            job = cache.get(token)
            if job is None:
                return jsonify(error="本批数据已释放，请重新导入。"), 410
            job["time"] = time.monotonic()
            cache.move_to_end(token)
            rules = payload.get("rules", {})
            result = job["result"] if job["rules"] == rules else None
        if result is None:
            result = process(job["batch"], **rules)
            with lock:
                job.update(result=result, rules=rules)
        if request.path == "/api/export":
            return send_file(io.BytesIO(export_excel(result)), as_attachment=True,
                             download_name="数据处理结果.xlsx",
                             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        raw = payload.get("raw", False)
        frame = result.batch.raw if raw else result.data
        size = min(100, max(1, int(payload.get("size", 10))))
        page = max(1, min(int(payload.get("page", 1)), (len(frame) + size - 1) // size))
        part = frame.iloc[(page-1)*size:page*size]
        rows = [[as_text(v) for v in row] for row in part.itertuples(index=False, name=None)]
        return jsonify(page=page, total=len(frame), rows=rows, fields=result.fields,
                       metrics=result.metrics, log=result.rules,
                       duplicates=result.duplicates.loc[part.index].tolist() if raw else [],
                       filled=[] if raw else result.filled.loc[part.index].values.tolist())

    return app


def main():
    parser = argparse.ArgumentParser(description="批量处理 Excel 和 CSV。无输入文件时启动本地界面。")
    parser.add_argument("files", nargs="*", type=Path, help="源文件，按此顺序合并")
    parser.add_argument("--demo", action="store_true", help="使用两份内置示例")
    parser.add_argument("-o", "--output", type=Path, help="保存为新的 .xlsx 文件")
    parser.add_argument("--key", default="", help="按指定列去重，默认按整行")
    parser.add_argument("--keep-duplicates", action="store_true", help="保留重复行")
    parser.add_argument("--keep-spaces", action="store_true", help="保留首尾空格")
    parser.add_argument("--missing", choices=MISSING, default="auto", help=str(MISSING))
    parser.add_argument("--filter", nargs=3, action="append", default=[], metavar=("列名", "条件", "值"),
                        help=f"可重复指定。支持 {', '.join(OPERATORS)}")
    parser.add_argument("--sort", default="", help="排序列")
    parser.add_argument("--desc", action="store_true", help="降序排列")
    parser.add_argument("--port", type=int, default=8765, help="本机端口，0 表示自动分配")
    parser.add_argument("--open", action="store_true", help="启动后打开浏览器")
    args = parser.parse_args()
    if args.demo or args.files or args.output:
        if args.demo and args.files:
            parser.error("示例与实际文件请分开运行。")
        if not (args.output and args.output.suffix.lower() == ".xlsx"):
            parser.error("请使用 -o 指定新的 .xlsx 文件名。")
        if args.output.exists():
            parser.error("输出路径已存在，请指定新文件名，避免覆盖原有文件。")
        try:
            files = SAMPLES if args.demo else args.files
            batch = load_batch((p.name, p.read_bytes()) for p in files)
            result = process(batch, dedupe=not args.keep_duplicates, key=args.key, missing=args.missing,
                             trim=not args.keep_spaces, sort=args.sort, descending=args.desc,
                             filters=[dict(column=c, op=op, value=v) for c, op, v in args.filter])
            content = export_excel(result)
            args.output.parent.mkdir(parents=True, exist_ok=True)
            with args.output.open("xb") as output:
                output.write(content)
            m = result.metrics
            print(f"原始 {m['original']} 行，去重删除 {m['removed']} 行，填补 {m['filled']} 个空值，"
                  f"输出 {m['result']} 行。已保存到 {args.output}")
        except (DataError, OSError) as exc:
            parser.error(str(exc))
        return

    from werkzeug.serving import make_server
    server = make_server("127.0.0.1", args.port, create_app(), threaded=True)
    address = f"http://127.0.0.1:{server.server_port}"
    print(f"表格工坊已启动　{address}\n按 Control+C 停止运行。", flush=True)
    if args.open:
        webbrowser.open(address)
    server.serve_forever()


if __name__ == "__main__":
    main()
