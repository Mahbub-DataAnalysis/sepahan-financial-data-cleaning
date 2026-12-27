# -*- coding: utf-8 -*-
"""
پاکسازی صورت‌های مالی کدال با هوش مصنوعی و سنجش دقت آن

مراحل:
  1) سه جدول (سود و زیان، ترازنامه، جریان نقد) از فایل خام کدال خوانده می‌شود.
  2) هر جدول به متن تبدیل و به مدل داده می‌شود؛ مدل فقط از طریق یک «ابزار» با ساختار
     ثابت (item, year, value) جواب می‌دهد.
  3) خروجی مدل با جدول Long تأییدشده مقایسه می‌شود (تعداد ردیف درست، مقدار اشتباه، ردیف گمشده، ردیف اضافه).
  4) همان کنترل‌های ترازنامه، سود ناخالص و مانده‌ی نقد روی خروجی مدل اجرا می‌شود.

اجرا:
  python ai_cleaning.py --selftest   (بدون API؛ تست ابزار مقایسه)
  python ai_cleaning.py --dry-run    (بدون API؛ فقط نمایش پرامپت و اندازه‌ی ورودی)
  python ai_cleaning.py              (با API؛ نیازمند ANTHROPIC_API_KEY)
"""
import argparse
import json
import os
import re
import sys

import pandas as pd

BASE = r"C:\Users\Mahboobe\Desktop\cement-financial-analysis\Data"
DEFAULT_RAW = BASE + r"\raw\raw\سپاها_سالیانه_1404_consol.xlsx.xls"
DEFAULT_TRUTH = BASE + r"\staging\sepahan_1404_long.csv"
DEFAULT_OUT = BASE + r"\staging"
MODEL = "claude-sonnet-5-5"

STATEMENTS = {
    "income":   {"marker": "درآمدهای عملیاتی", "periods": [1404, 1403]},
    "balance":  {"marker": "جمع دارایی ها",    "periods": [1404, 1403, 1402]},
    "cashflow": {"marker": "مانده موجودی نقد", "periods": [1404, 1403]},
}

SYSTEM_PROMPT = """تو یک دستیار پاکسازی داده‌ی مالی هستی. یک جدول از صورت‌های مالی شرکت (فایل کدال) به تو داده می‌شود.
فقط با فراخوانی ابزار save_clean_table جواب بده.

قواعد:
1. هر ردیفی که نام دارد و حداقل یک عدد دارد را برگردان. ردیف‌های بدون نام، و ردیف‌های سرتیتر بخش (مثل «دارایی‌ها» یا «عملیات در حال تداوم:») که عدد ندارند را حذف کن.
2. ستون اول نام ردیف است. ستون‌های عددی بعدی، به ترتیب، مربوط به سال‌هایی هستند که در پیام کاربر آمده است. ستون‌های بعد از آن (مثل «درصد تغییر») را نادیده بگیر.
3. اعداد: ارقام فارسی و عربی را به عدد تبدیل کن، کاما را حذف کن، عدد داخل پرانتز منفی است. اگر مقدار خالی یا «--» بود، برای آن ردیف و آن سال چیزی ننویس.
4. نام ردیف را همان‌طور که در جدول است بنویس. فقط «ي» و «ى» را به «ی» و «ك» را به «ک» تبدیل کن و فاصله‌های اضافی را یکی کن.
5. هیچ عددی را محاسبه، حدس یا اصلاح نکن. فقط آنچه در جدول نوشته شده را منتقل کن، حتی اگر به نظرت اشتباه باشد."""

TOOL = {
    "name": "save_clean_table",
    "description": "ذخیره‌ی ردیف‌های پاکسازی‌شده‌ی جدول",
    "input_schema": {
        "type": "object",
        "properties": {
            "rows": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "item": {"type": "string", "description": "نام ردیف"},
                        "year": {"type": "integer", "description": "سال، مثل 1404"},
                        "value": {"type": "number", "description": "مقدار عددی"},
                    },
                    "required": ["item", "year", "value"],
                },
            }
        },
        "required": ["rows"],
    },
}


# ---------- ابزارهای کمکی ----------
def fix_letters(s):
    return str(s).replace("ي", "ی").replace("ك", "ک").replace("ى", "ی")


def item_key(s):
    """نام ردیف بدون فاصله و نیم‌فاصله؛ برای مقایسه‌ی دقیق"""
    return re.sub(r"[\s\u200c\u200f\u00ad\u00a0]", "", fix_letters(s))


def find_table(tables, marker):
    """آخرین جدولی که عبارت شاخص در آن باشد (جدول آخر = شرکت اصلی)"""
    m = item_key(marker)
    hits = [i for i, t in enumerate(tables) if m in item_key(t.to_string())]
    if not hits:
        raise ValueError(f"جدولی با عبارت «{marker}» پیدا نشد")
    return hits[-1], tables[hits[-1]]


def table_to_text(df, n_numeric_cols):
    sub = df.iloc[:, : n_numeric_cols + 1]
    return sub.to_csv(index=False)


def user_message(text, periods):
    years = "، ".join(str(p) for p in periods)
    return (
        f"ستون‌های عددی به ترتیب مربوط به این سال‌ها هستند: {years}.\n\n"
        f"جدول (CSV):\n{text}"
    )


# ---------- مقایسه با جدول تأییدشده ----------
def compare(ai, truth, tol=0.5):
    a = ai.copy()
    t = truth.copy()
    for d in (a, t):
        d["key"] = d["item"].map(item_key)
    cols = ["statement", "year", "key"]
    dup = int(a.duplicated(cols).sum())
    a = a.drop_duplicates(cols)
    m = t[cols + ["item", "value"]].merge(
        a[cols + ["item", "value"]], on=cols, how="outer",
        suffixes=("_truth", "_ai"), indicator=True,
    )
    both = m[m["_merge"] == "both"].copy()
    ok = (both["value_truth"] - both["value_ai"]).abs() <= tol
    res = {
        "truth_rows": len(t),
        "ai_rows": len(ai),
        "ai_duplicates": dup,
        "matched": int(ok.sum()),
        "value_mismatch": int((~ok).sum()),
        "missing_in_ai": int((m["_merge"] == "left_only").sum()),
        "extra_in_ai": int((m["_merge"] == "right_only").sum()),
    }
    res["accuracy"] = res["matched"] / res["truth_rows"]
    detail = pd.concat([
        both[~ok].assign(problem="مقدار متفاوت"),
        m[m["_merge"] == "left_only"].assign(problem="در خروجی مدل نیست"),
        m[m["_merge"] == "right_only"].assign(problem="اضافه در خروجی مدل"),
    ]).drop(columns=["_merge"])
    return res, detail


# ---------- کنترل‌های سازگاری ----------
def run_checks(df):
    d = df.copy()
    d["key"] = d["item"].map(item_key)

    def g(st, y, k):
        s = d[(d.statement == st) & (d.year == y) & (d.key == item_key(k))]
        if len(s) != 1:
            return None
        return float(s.value.iloc[0])

    out = []
    for y in (1404, 1403, 1402):
        a, l, e, le = (g("balance", y, k) for k in
                       ("جمع دارایی ها", "جمع بدهی ها", "جمع حقوق مالکانه", "جمع حقوق مالکانه و بدهی ها"))
        ok = None not in (a, l, e, le) and round(a - l - e) == 0 and round(a - le) == 0
        out.append((f"ترازنامه {y}", ok))
    for y in (1404, 1403):
        r, c, gp = (g("income", y, k) for k in
                    ("درآمدهای عملیاتی", "بهای تمام شده درآمدهای عملیاتی", "سود(زیان) ناخالص"))
        ok = None not in (r, c, gp) and round(r - abs(c) - gp) == 0
        out.append((f"سود ناخالص {y}", ok))
        end, bal = g("cashflow", y, "مانده موجودی نقد در پایان سال"), g("balance", y, "موجودی نقد")
        beg = g("cashflow", y, "مانده موجودی نقد در ابتدای سال")
        net = g("cashflow", y, "خالص افزایش (کاهش) در موجودی نقد")
        fx = g("cashflow", y, "تاثیر تغییرات نرخ ارز")
        ok = None not in (end, bal, beg, net, fx) and round(end - bal) == 0 and round(beg + net + fx - end) == 0
        out.append((f"مانده و گردش نقد {y}", ok))
    return out


def print_report(res, checks):
    print("\n=== مقایسه با جدول تأییدشده ===")
    print(f"ردیف‌های درست در جدول تأییدشده : {res['truth_rows']}")
    print(f"ردیف‌های خروجی مدل             : {res['ai_rows']}")
    print(f"درست (نام و مقدار یکسان)        : {res['matched']}")
    print(f"مقدار متفاوت                    : {res['value_mismatch']}")
    print(f"ردیف گمشده در خروجی مدل         : {res['missing_in_ai']}")
    print(f"ردیف اضافه در خروجی مدل         : {res['extra_in_ai']}")
    print(f"ردیف تکراری در خروجی مدل        : {res['ai_duplicates']}")
    print(f"دقت                             : {res['accuracy']:.1%}")
    print("\n=== کنترل‌های سازگاری روی خروجی ===")
    for name, ok in checks:
        print(f"{name:28s} {'OK' if ok else 'خطا'}")


# ---------- حالت‌ها ----------
def selftest(truth_path):
    truth = pd.read_csv(truth_path, encoding="utf-8-sig")[["statement", "year", "item", "value"]]
    print("کنترل‌ها روی جدول تأییدشده:")
    base_checks = run_checks(truth)
    for n, ok in base_checks:
        print(f"  {n:28s} {'OK' if ok else 'خطا'}")
    assert all(ok for _, ok in base_checks), "کنترل‌ها روی جدول تأییدشده باید همه OK باشند"
    fake = truth.copy()
    fake = fake.drop(index=[5, 100, 200])                       # 3 ردیف گمشده
    fake.loc[10, "value"] += 1000                               # 2 مقدار متفاوت
    fake.loc[150, "value"] = fake.loc[150, "value"] * 2 + 1
    fake.loc[60, "item"] = "یک نام کاملا متفاوت"                # 1 گمشده + 1 اضافه
    fake = pd.concat([fake, pd.DataFrame([{"statement": "income", "year": 1404,
                                            "item": "ردیف ساختگی", "value": 5}])])  # 1 اضافه
    res, _ = compare(fake, truth)
    print_report(res, run_checks(fake))
    exp = dict(matched=252, value_mismatch=2, missing_in_ai=4, extra_in_ai=2)
    for k, v in exp.items():
        assert res[k] == v, f"{k}: انتظار {v}، به‌دست آمد {res[k]}"
    print("\nselftest موفق بود: ابزار مقایسه دقیقاً خطاهای کاشته‌شده را پیدا کرد.")


def load_tables(raw_path):
    tables = pd.read_html(raw_path)
    print(f"تعداد جدول‌های فایل خام: {len(tables)}")
    picked = {}
    for st, cfg in STATEMENTS.items():
        idx, df = find_table(tables, cfg["marker"])
        picked[st] = df
        print(f"  {st:9s} ← جدول {idx} ({df.shape[0]} ردیف، {df.shape[1]} ستون)")
    return picked


def call_model(client, st, df, periods):
    text = table_to_text(df, len(periods))
    resp = client.messages.create(
        model=MODEL,
        max_tokens=16000,
        system=SYSTEM_PROMPT,
        tools=[TOOL],
        tool_choice={"type": "tool", "name": "save_clean_table"},
        messages=[{"role": "user", "content": user_message(text, periods)}],
    )
    block = next(b for b in resp.content if b.type == "tool_use")
    rows = block.input["rows"]
    if isinstance(rows, str):
        rows = json.loads(rows)
    out = pd.DataFrame(rows)
    out.insert(0, "statement", st)
    print(f"  {st:9s} ← {len(out)} ردیف | توکن ورودی {resp.usage.input_tokens}، خروجی {resp.usage.output_tokens}"
          f" | stop_reason={resp.stop_reason}")
    if resp.stop_reason == "max_tokens":
        print("  هشدار: خروجی نیمه‌کاره ماند؛ max_tokens را بیشتر کن.")
    return out[["statement", "year", "item", "value"]]


CHAT_RULES = SYSTEM_PROMPT.replace("فقط با فراخوانی ابزار save_clean_table جواب بده.",
    "خروجی را فقط به شکل یک بلوک کد CSV با ستون‌های item,year,value بده (هر ردیف یک سال)، بدون هیچ توضیحی.")


def make_prompts(picked, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    for st, cfg in STATEMENTS.items():
        text = table_to_text(picked[st], len(cfg["periods"]))
        body = CHAT_RULES + "\n\n" + user_message(text, cfg["periods"])
        path = os.path.join(out_dir, f"prompt_{st}.txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write(body)
        print(f"ساخته شد: {path} ({len(body)} نویسه)")


CHECK_GROUP = {"income": "سود ناخالص", "balance": "ترازنامه", "cashflow": "مانده و گردش نقد"}


def compare_chat_csv(a):
    if not a.statement:
        sys.exit("--statement را مشخص کن (income یا balance یا cashflow)")
    ai = pd.read_csv(a.compare_csv, encoding="utf-8-sig")
    ai.insert(0, "statement", a.statement)
    ai = ai[["statement", "year", "item", "value"]]
    truth = pd.read_csv(a.truth, encoding="utf-8-sig")[["statement", "year", "item", "value"]]
    truth = truth[truth.statement == a.statement]
    res, detail = compare(ai, truth)
    checks = [(n, ok) for n, ok in run_checks(pd.concat([ai, pd.read_csv(a.truth, encoding="utf-8-sig")
              [["statement", "year", "item", "value"]].query("statement != @a.statement")]))
              if n.startswith(CHECK_GROUP[a.statement])]
    print_report(res, checks)
    out = os.path.join(a.out, f"chat_{a.statement}_problems.csv")
    detail.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"\nجزئیات اختلاف‌ها: {out}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", default=DEFAULT_RAW)
    ap.add_argument("--truth", default=DEFAULT_TRUTH)
    ap.add_argument("--out", default=DEFAULT_OUT)
    ap.add_argument("--compare-csv", help="فایل CSV خروجی چت (ستون‌ها: item,year,value)")
    ap.add_argument("--statement", choices=list(STATEMENTS), help="income یا balance یا cashflow")
    ap.add_argument("--make-prompts", action="store_true", help="ساخت فایل ورودی برای چت")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    if a.selftest:
        return selftest(a.truth)

    if a.compare_csv:
        return compare_chat_csv(a)

    picked = load_tables(a.raw)
    if a.make_prompts:
        return make_prompts(picked, a.out)
    if a.dry_run:
        for st, cfg in STATEMENTS.items():
            text = table_to_text(picked[st], len(cfg["periods"]))
            print(f"\n--- {st}: {len(text)} نویسه ---\n{text[:600]}")
        print("\n--- پرامپت سیستم ---\n" + SYSTEM_PROMPT)
        return

    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit("متغیر ANTHROPIC_API_KEY تنظیم نشده است.")
    import anthropic
    client = anthropic.Anthropic()
    parts = [call_model(client, st, picked[st], cfg["periods"]) for st, cfg in STATEMENTS.items()]
    ai = pd.concat(parts, ignore_index=True)
    ai.to_csv(os.path.join(a.out, "ai_long.csv"), index=False, encoding="utf-8-sig")

    truth = pd.read_csv(a.truth, encoding="utf-8-sig")[["statement", "year", "item", "value"]]
    res, detail = compare(ai, truth)
    detail.to_csv(os.path.join(a.out, "ai_vs_truth_problems.csv"), index=False, encoding="utf-8-sig")
    print_report(res, run_checks(ai))
    print(f"\nفایل‌ها ذخیره شد: ai_long.csv و ai_vs_truth_problems.csv در {a.out}")


if __name__ == "__main__":
    main()
