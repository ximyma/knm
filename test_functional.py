# -*- coding: utf-8 -*-
"""无头功能测试：不进 mainloop，直接实例化系统并测试核心功能链路。
运行: D:/py3113/python.exe test_functional.py
"""
import os, sys, tempfile, traceback

os.chdir(os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

PASS, FAIL = [], []

def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(name)
    print(("PASS" if cond else "FAIL"), "|", name, ("| " + str(detail)[:150]) if detail else "")

# ---- 屏蔽所有弹窗，防止无头环境阻塞 ----
import tkinter.messagebox as mb
for fn in ('showinfo', 'showwarning', 'showerror', 'askyesno', 'askretrycancel', 'askokcancel'):
    setattr(mb, fn, lambda *a, **k: print(f"[messagebox拦截] {a[:2]}") or True)

import tkinter as tk
import knmchat4

root = tk.Tk()
root.withdraw()

try:
    app = knmchat4.KnowledgeBaseSystem(root)
    check("1.实例化 KnowledgeBaseSystem", True)
except Exception as e:
    check("1.实例化 KnowledgeBaseSystem", False, e)
    traceback.print_exc(); sys.exit(1)

# 关闭登录窗口，直接模拟登录成功
try:
    if hasattr(app, 'login_window'):
        try: app.login_window.window.destroy()
        except Exception: pass
    app.on_login_success({'id': 1, 'username': 'tester', 'is_admin': True})
    root.withdraw()
    check("2.初始化系统(建UI+加载模型)", app.initialized)
    check("3.嵌入模型加载", getattr(app, 'model', None) is not None,
          f"model_name={getattr(app,'model_name','?')} dim={getattr(app,'model_dim','?')}")
except Exception as e:
    check("2.初始化系统", False, e)
    traceback.print_exc(); sys.exit(1)

# 屏蔽UI筛选（无检索对话框）
app._get_filtered_doc_ids = lambda: None

# ---- 建测试知识库 ----
cur = app.db_conn.cursor()
cur.execute("DELETE FROM knowledge_bases WHERE name='__功能测试库__'")
app.db_conn.commit()
cur.execute("INSERT INTO knowledge_bases (name, description) VALUES (?,?)",
            ('__功能测试库__', '自动化功能测试'))
app.db_conn.commit()
kb_id = cur.lastrowid
check("4.创建测试知识库", kb_id is not None, f"kb_id={kb_id}")

# ---- 文档入库（走真实处理管线）----
docs = {
    "社保缴费指南.txt": "职工基本养老保险缴费比例为单位16%、个人8%。灵活就业人员可按当地社平工资的60%至300%自主选择缴费基数。医疗保险单位缴费6%，个人2%。社保断缴三个月以上将影响医保报销待遇，补缴需到社保经办机构办理。",
    "公积金提取办法.txt": "住房公积金可用于购房、租房、大修自住住房。租房提取每年不超过12000元，需提供租赁合同和发票。离职后账户封存满六个月可申请销户提取。公积金贷款额度最高为账户余额的15倍。",
    "营业执照办理流程.txt": "个体工商户注册需提交经营者身份证、经营场所证明。通过一网通办平台在线申请，材料齐全当日即可领取电子营业执照。企业设立登记需核准名称后提交章程、股东身份证明，三个工作日内办结。",
}
tmpdir = tempfile.mkdtemp(prefix="knmtest_")
doc_ids_before = set(r[0] for r in cur.execute("SELECT id FROM documents").fetchall())
ok_count = 0
for fname, content in docs.items():
    fpath = os.path.join(tmpdir, fname)
    with open(fpath, 'w', encoding='utf-8') as f:
        f.write(content)
    try:
        r = app._process_single_file(fpath, kb_id)
        ok_count += 1 if r else 0
    except Exception as e:
        print("  入库异常:", fname, e)
check("5.文档入库管线", ok_count == 3, f"{ok_count}/3")

new_ids = [r[0] for r in cur.execute("SELECT id FROM documents WHERE kb_id=?", (kb_id,)).fetchall()]
check("6.documents表写入", len(new_ids) == 3, f"ids={new_ids}")

# ---- 分块索引验证 ----
try:
    n_chunks = cur.execute("SELECT COUNT(*) FROM doc_chunks WHERE doc_id IN (%s)" %
                           ",".join("?"*len(new_ids)), new_ids).fetchone()[0]
    check("7.doc_chunks分块索引", n_chunks >= 3, f"chunks={n_chunks}")
except Exception as e:
    check("7.doc_chunks分块索引", False, e)
try:
    n_fts = cur.execute("SELECT COUNT(*) FROM chunks_fts").fetchone()[0]
    check("8.chunks_fts全文索引", n_fts >= 3, f"fts_rows={n_fts}")
except Exception as e:
    check("8.chunks_fts全文索引", False, e)

# ---- 四种检索 ----
def top_titles(results, n=2):
    return [r[1] for r in results[:n]] if results else []

try:
    r = app._fulltext_search("养老保险 缴费")
    check("9.全文检索", r and "社保缴费指南" in str(top_titles(r)), top_titles(r))
except Exception as e:
    check("9.全文检索", False, e); traceback.print_exc()

try:
    r = app._keyword_search("公积金 提取")
    check("10.关键词检索", r and "公积金提取办法" in str(top_titles(r)), top_titles(r))
except Exception as e:
    check("10.关键词检索", False, e)

try:
    r = app._vector_search("怎么申请个体户执照")
    check("11.向量语义检索", r and "营业执照办理流程" in str(top_titles(r)), top_titles(r))
except Exception as e:
    check("11.向量语义检索", False, e); traceback.print_exc()

try:
    r = app._hybrid_search("社保断缴了怎么补")
    check("12.混合检索", r and "社保缴费指南" in str(top_titles(r)), top_titles(r))
except Exception as e:
    check("12.混合检索", False, e); traceback.print_exc()

# ---- RAG 上下文 ----
try:
    ctx = app.retrieve_for_rag("租房怎么提取公积金", kb_id=kb_id)
    txt = str(ctx)
    check("13.RAG检索(retrieve_for_rag)", "公积金" in txt and "12000" in txt, txt[:120].replace("\n", " "))
except Exception as e:
    check("13.RAG检索(retrieve_for_rag)", False, e); traceback.print_exc()

# ---- 删除文档同步清理索引 ----
try:
    victim = new_ids[0]
    app._remove_document_index(victim)
    cur.execute("DELETE FROM documents WHERE id=?", (victim,))
    app.db_conn.commit()
    left = cur.execute("SELECT COUNT(*) FROM doc_chunks WHERE doc_id=?", (victim,)).fetchone()[0]
    check("14.删除文档索引清理", left == 0, f"残留chunks={left}")
except Exception as e:
    check("14.删除文档索引清理", False, e)

# ---- 向量索引缓存失效与重建 ----
try:
    app._invalidate_vector_index()
    idx = app._get_vector_index()
    check("15.向量索引缓存重建", idx is not None)
except Exception as e:
    check("15.向量索引缓存重建", False, e)

# ---- 清理测试数据 ----
try:
    for d in new_ids[1:]:
        app._remove_document_index(d)
    cur.execute("DELETE FROM documents WHERE kb_id=?", (kb_id,))
    cur.execute("DELETE FROM knowledge_bases WHERE id=?", (kb_id,))
    app.db_conn.commit()
    print("[清理] 测试数据已删除")
except Exception as e:
    print("[清理] 失败:", e)

print("\n========== 测试汇总 ==========")
print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
if FAIL:
    print("失败项:", FAIL)
try:
    root.destroy()
except Exception:
    pass
sys.exit(0 if not FAIL else 2)
