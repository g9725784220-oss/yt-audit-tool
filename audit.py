import os
import re
import html
import itertools
import datetime
from urllib.parse import urlparse
import xml.etree.ElementTree as ET

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

try:
    from youtube_comment_downloader import YoutubeCommentDownloader, SORT_BY_RECENT
    HAS_COMMENT_LIB = True
except Exception:
    HAS_COMMENT_LIB = False

try:
    from weasyprint import HTML as WeasyHTML
    HAS_PDF_LIB = True
except Exception:
    HAS_PDF_LIB = False


DEFAULT_UPI = "9725784220@ptaxis"
DEFAULT_WHATSAPP = "+91 7016523387"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9,hi;q=0.8",
}

SKIP_DOMAINS = (
    "youtube.com", "youtu.be", "instagram.com", "facebook.com",
    "fb.com", "fb.me", "twitter.com", "x.com", "linkedin.com",
    "t.me", "telegram.me", "pinterest.com", "threads.net"
)

HOT_KEYWORDS = [
    "price", "rate", "cost", "kitna", "kitne", "number", "contact",
    "whatsapp", "call", "mobile", "phone", "buy", "order", "purchase",
    "kharid", "fees", "fee", "booking", "book", "appointment",
    "कीमत", "रेट", "नंबर", "संपर्क", "ऑर्डर", "खरीद", "फीस", "कितना", "कितने"
]

WARM_KEYWORDS = [
    "lena hai", "chahiye", "available", "delivery", "location", "address",
    "kaha", "kahan", "city", "join", "course", "class", "batch", "link",
    "detail", "details", "dm", "message", "msg", "sir", "madam", "help",
    "कहां", "कहाँ", "पता", "चाहिए", "लिंक", "जॉइन", "कैसे"
]


def clean_excel_text(text):
    if not text:
        return ""
    return re.sub(r"[\x00-\x08\x0b-\x0c\x0e-\x1f]", "", str(text)).strip()


def resolve_channel_id(raw_input):
    raw_input = raw_input.strip()
    if not raw_input:
        return None, "Unknown Channel"

    direct_uc = re.search(r"(UC[a-zA-Z0-9_-]{22})", raw_input)
    if direct_uc and ("/channel/" in raw_input or raw_input.startswith("UC")):
        cid = direct_uc.group(1)
        return cid, cid

    if raw_input.startswith("@"):
        url = f"https://www.youtube.com/{raw_input}"
    elif not raw_input.startswith("http"):
        if "youtube.com" in raw_input or "youtu.be" in raw_input:
            url = "https://" + raw_input
        else:
            url = f"https://www.youtube.com/@{raw_input.lstrip('/')}"
    else:
        url = raw_input

    try:
        resp = requests.get(
            url,
            headers=HEADERS,
            cookies={"CONSENT": "YES+cb.20230531-04-p0.en+FX+999"},
            timeout=20,
        )
        text = resp.text
        patterns = [
            r'"externalId"\s*:\s*"(UC[a-zA-Z0-9_-]{22})"',
            r'"channelId"\s*:\s*"(UC[a-zA-Z0-9_-]{22})"',
            r'itemprop="identifier"\s+content="(UC[a-zA-Z0-9_-]{22})"',
            r'"browseId"\s*:\s*"(UC[a-zA-Z0-9_-]{22})"',
        ]
        cid = None
        for pat in patterns:
            m = re.search(pat, text)
            if m:
                cid = m.group(1)
                break

        title_match = re.search(r"<title>(.*?)</title>", text, re.S)
        cname = title_match.group(1).replace(" - YouTube", "").strip() if title_match else (cid or "Channel")
        return cid, html.unescape(cname)
    except Exception:
        return None, "Unknown Channel"


def fetch_rss_videos(channel_id):
    rss_url = f"https://www.youtube.com/feeds/videos.xml?channel_id={channel_id}"
    resp = requests.get(rss_url, headers=HEADERS, timeout=20)
    resp.raise_for_status()

    root = ET.fromstring(resp.text)
    ns = {
        "atom": "http://www.w3.org/2005/Atom",
        "yt": "http://www.youtube.com/xml/schemas/2015",
        "media": "http://search.yahoo.com/mrss/",
    }

    author_el = root.find("atom:title", ns)
    channel_name = author_el.text.strip() if (author_el is not None and author_el.text) else channel_id

    videos = []
    for entry in root.findall("atom:entry", ns):
        vid_el = entry.find("yt:videoId", ns)
        title_el = entry.find("atom:title", ns)
        pub_el = entry.find("atom:published", ns)
        group = entry.find("media:group", ns)

        desc = ""
        views = 0
        if group is not None:
            desc_el = group.find("media:description", ns)
            if desc_el is not None and desc_el.text:
                desc = desc_el.text
            comm = group.find("media:community", ns)
            if comm is not None:
                stats = comm.find("media:statistics", ns)
                if stats is not None:
                    try:
                        views = int(stats.attrib.get("views", "0"))
                    except ValueError:
                        views = 0

        if vid_el is not None and vid_el.text:
            vid = vid_el.text.strip()
            videos.append({
                "video_id": vid,
                "title": title_el.text.strip() if (title_el is not None and title_el.text) else "Untitled",
                "published": pub_el.text[:10] if (pub_el is not None and pub_el.text) else "",
                "video_url": f"https://www.youtube.com/watch?v={vid}",
                "description": desc,
                "views": views,
            })

    return channel_name, videos


def extract_urls(text):
    if not text:
        return []
    raw_urls = re.findall(r'(?:https?://|www\.)[^\s<>"{}|\\^`\[\]]+', text)
    cleaned = []
    for u in raw_urls:
        u = u.rstrip(".,;:!?)]}'\"")
        if u.lower().startswith("www."):
            u = "https://" + u
        try:
            domain = urlparse(u).netloc.lower()
            if domain.startswith("www."):
                domain = domain[4:]
            if any(domain == d or domain.endswith("." + d) for d in SKIP_DOMAINS):
                continue
            if domain and "." in domain:
                cleaned.append(u)
        except Exception:
            continue
    return list(dict.fromkeys(cleaned))


def check_url_status(url):
    try:
        r = requests.get(url, headers=HEADERS, timeout=10, allow_redirects=True, stream=True)
        code = r.status_code
        r.close()
        if code in (404, 410):
            return "BROKEN", f"HTTP {code} (Page Not Found)"
        if code >= 500:
            return "BROKEN", f"HTTP {code} (Server Error)"
        if code in (403, 429, 401):
            return "CHECK", f"HTTP {code} (संदिग्ध - खुद क्लिक कर जांचें)"
        if 200 <= code < 400:
            return "OK", f"HTTP {code}"
        return "CHECK", f"HTTP {code}"
    except requests.exceptions.Timeout:
        return "CHECK", "Timeout (साइट बहुत धीमी या बंद)"
    except requests.exceptions.SSLError:
        return "BROKEN", "SSL Certificate Error (सुरक्षा त्रुटि)"
    except requests.exceptions.ConnectionError:
        return "BROKEN", "Domain/Site Not Reachable (साइट बंद)"
    except Exception as e:
        return "CHECK", f"Error: {str(e)[:60]}"


def scan_broken_links(videos):
    url_cache = {}
    issues = []
    total_links_checked = 0

    for v in videos:
        urls = extract_urls(v["description"])
        for u in urls:
            if u not in url_cache:
                url_cache[u] = check_url_status(u)
                total_links_checked += 1
            status, detail = url_cache[u]
            if status in ("BROKEN", "CHECK"):
                issues.append({
                    "severity": "पक्का बंद/एरर" if status == "BROKEN" else "जांच ज़रूरी",
                    "video_title": v["title"],
                    "views": v["views"],
                    "url": u,
                    "detail": detail,
                    "video_url": v["video_url"],
                })

    issues.sort(key=lambda x: (0 if x["severity"] == "पक्का बंद/एरर" else 1, -x["views"]))
    return issues, total_links_checked


def make_reply_template(comment_text):
    low = comment_text.lower()
    if any(k in low for k in ["price", "rate", "cost", "kitna", "kitne", "fee", "कीमत", "रेट", "फीस"]):
        return "नमस्ते! पूरी कीमत और डिटेल के लिए कृपया हमारे WhatsApp नंबर [अपना नंबर डालें] पर मैसेज करें, हमारी टीम तुरंत मदद करेगी।"
    if any(k in low for k in ["number", "contact", "whatsapp", "call", "नंबर", "संपर्क"]):
        return "नमस्ते! आप हमसे सीधे WhatsApp/कॉल पर जुड़ सकते हैं: [अपना नंबर डालें]। धन्यवाद!"
    return "नमस्ते! आपके सवाल के लिए धन्यवाद। पूरी जानकारी के लिए कृपया हमारे WhatsApp [अपना नंबर डालें] पर संपर्क करें।"


def scan_missed_comments(videos):
    if not HAS_COMMENT_LIB:
        return [], "कमेंट लाइब्रेरी उपलब्ध नहीं"

    downloader = YoutubeCommentDownloader()
    missed = []
    checked_videos = 0

    top_videos = sorted(videos, key=lambda x: x["views"], reverse=True)[:6]

    for v in top_videos:
        try:
            gen = downloader.get_comments_from_url(v["video_url"], sort_by=SORT_BY_RECENT)
            checked_videos += 1
            for c in itertools.islice(gen, 50):
                if c.get("reply", False):
                    continue
                replies_val = str(c.get("replies", "0")).strip()
                if replies_val not in ("", "0"):
                    continue

                text = (c.get("text") or "").strip()
                if len(text) < 4:
                    continue
                low = text.lower()

                is_hot = any(k in low for k in HOT_KEYWORDS)
                is_warm = any(k in low for k in WARM_KEYWORDS) or ("?" in text and len(text) >= 12)

                if is_hot or is_warm:
                    cid = c.get("cid", "")
                    direct_link = f"https://www.youtube.com/watch?v={v['video_id']}&lc={cid}" if cid else v["video_url"]
                    missed.append({
                        "priority": "HOT (तुरंत संपर्क)" if is_hot else "WARM (पूछताछ)",
                        "video_title": v["title"],
                        "author": c.get("author", "User"),
                        "time": c.get("time", ""),
                        "comment": text,
                        "direct_link": direct_link,
                        "suggested_reply": make_reply_template(text),
                    })
        except Exception:
            continue

    missed.sort(key=lambda x: 0 if "HOT" in x["priority"] else 1)
    note = f"{checked_videos} प्रमुख वीडियो के ताज़ा कमेंट्स चेक किए गए"
    return missed, note


def save_excel(filepath, channel_name, videos, broken_links, missed_comments):
    wb = Workbook()

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    hot_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    warn_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    link_font = Font(color="1D4ED8", underline="single")

    ws1 = wb.active
    ws1.title = "Summary"
    summary_rows = [
        ["YouTube Channel Audit Report", ""],
        ["Channel Name", clean_excel_text(channel_name)],
        ["Audit Date", datetime.date.today().strftime("%d-%m-%Y")],
        ["Videos Checked (Latest RSS)", len(videos)],
        ["Broken / Suspicious Links Found", len(broken_links)],
        ["Unanswered Buyer Comments Found", len(missed_comments)],
        ["Prepared By (WhatsApp)", DEFAULT_WHATSAPP],
    ]
    for r_idx, row in enumerate(summary_rows, start=1):
        ws1.append(row)
        if r_idx == 1:
            ws1["A1"].font = Font(bold=True, size=14, color="1E3A8A")
        else:
            ws1[f"A{r_idx}"].font = Font(bold=True)
    ws1.column_dimensions["A"].width = 34
    ws1.column_dimensions["B"].width = 45

    ws2 = wb.create_sheet("Broken_Links")
    headers2 = ["Status", "Video Title", "Views", "Problem Link", "Error Detail", "Video URL"]
    ws2.append(headers2)
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font

    for item in broken_links:
        u_clean = clean_excel_text(item["url"])
        v_clean = clean_excel_text(item["video_url"])
        ws2.append([
            clean_excel_text(item["severity"]),
            clean_excel_text(item["video_title"]),
            item["views"],
            u_clean,
            clean_excel_text(item["detail"]),
            v_clean,
        ])
        row_num = ws2.max_row
        ws2[f"A{row_num}"].fill = hot_fill if "पक्का" in item["severity"] else warn_fill
        ws2[f"D{row_num}"].hyperlink = u_clean
        ws2[f"D{row_num}"].font = link_font
        ws2[f"F{row_num}"].hyperlink = v_clean
        ws2[f"F{row_num}"].font = link_font

    for col, width in [("A", 18), ("B", 38), ("C", 12), ("D", 42), ("E", 32), ("F", 38)]:
        ws2.column_dimensions[col].width = width

    ws3 = wb.create_sheet("Missed_Buyers")
    headers3 = ["Priority", "Video Title", "Buyer Name", "Time", "Comment Text", "Direct Clickable Link (&lc)", "Ready Reply", "Action Status"]
    ws3.append(headers3)
    for cell in ws3[1]:
        cell.fill = header_fill
        cell.font = header_font

    for m in missed_comments:
        d_link = clean_excel_text(m["direct_link"])
        ws3.append([
            clean_excel_text(m["priority"]),
            clean_excel_text(m["video_title"]),
            clean_excel_text(m["author"]),
            clean_excel_text(m["time"]),
            clean_excel_text(m["comment"]),
            d_link,
            clean_excel_text(m["suggested_reply"]),
            "Pending",
        ])
        row_num = ws3.max_row
        ws3[f"A{row_num}"].fill = hot_fill if "HOT" in m["priority"] else warn_fill
        ws3[f"E{row_num}"].alignment = Alignment(wrap_text=True)
        ws3[f"F{row_num}"].hyperlink = d_link
        ws3[f"F{row_num}"].font = link_font
        ws3[f"G{row_num}"].alignment = Alignment(wrap_text=True)

    for col, width in [("A", 20), ("B", 32), ("C", 20), ("D", 14), ("E", 42), ("F", 46), ("G", 45), ("H", 14)]:
        ws3.column_dimensions[col].width = width

    wb.save(filepath)


def save_html_and_pdf(html_path, pdf_path, channel_name, videos, broken_links, missed_comments, comment_note):
    today = datetime.date.today().strftime("%d-%m-%Y")

    links_html = ""
    for item in broken_links[:25]:
        links_html += f"""
        <tr>
          <td><b>{html.escape(item['severity'])}</b></td>
          <td>{html.escape(item['video_title'][:65])}</td>
          <td>{item['views']:,}</td>
          <td style="word-break:break-all;">{html.escape(item['url'])}<br><small>{html.escape(item['detail'])}</small></td>
        </tr>
        """
    if not links_html:
        links_html = "<tr><td colspan='4'>ताज़ा वीडियो में कोई बंद लिंक नहीं मिला।</td></tr>"

    comments_html = ""
    for m in missed_comments[:25]:
        comments_html += f"""
        <tr>
          <td><b>{html.escape(m['priority'])}</b></td>
          <td>{html.escape(m['author'])}</td>
          <td>{html.escape(m['comment'][:140])}</td>
          <td style="word-break:break-all;"><a href="{html.escape(m['direct_link'])}">सीधा कमेंट खोलें</a></td>
        </tr>
        """
    if not comments_html:
        comments_html = f"<tr><td colspan='4'>कोई बिना जवाब वाला खरीद कमेंट नहीं मिला ({html.escape(comment_note)})।</td></tr>"

    full_html = f"""<!DOCTYPE html>
<html lang="hi">
<head>
<meta charset="UTF-8">
<style>
  body {{ font-family: 'Noto Sans Devanagari', sans-serif; color: #0f172a; padding: 24px; line-height: 1.5; }}
  .header {{ background: #1e3a8a; color: white; padding: 18px 20px; border-radius: 10px; }}
  .header h1 {{ margin: 0 0 6px; font-size: 22px; }}
  .grid {{ display: flex; gap: 12px; margin: 18px 0; }}
  .box {{ flex: 1; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 8px; padding: 12px; text-align: center; }}
  .box .num {{ font-size: 24px; font-weight: bold; color: #b91c1c; }}
  h2 {{ font-size: 16px; color: #1e3a8a; border-bottom: 2px solid #e2e8f0; padding-bottom: 4px; margin-top: 22px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 8px; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 8px; text-align: left; vertical-align: top; }}
  th {{ background: #eff6ff; }}
  .footer {{ margin-top: 24px; font-size: 12px; color: #475569; border-top: 1px solid #cbd5e1; padding-top: 10px; }}
</style>
</head>
<body>
  <div class="header">
    <h1>YouTube चैनल कमाई-नुकसान ऑडिट रिपोर्ट</h1>
    <div>चैनल: <b>{html.escape(channel_name)}</b> | तारीख: {today}</div>
  </div>

  <div class="grid">
    <div class="box"><div class="num">{len(videos)}</div><div>ताज़ा वीडियो जाँचे</div></div>
    <div class="box"><div class="num">{len(broken_links)}</div><div>बंद / संदिग्ध लिंक</div></div>
    <div class="box"><div class="num">{len(missed_comments)}</div><div>छूटे ग्राहक कमेंट्स</div></div>
  </div>

  <h2>1. डिस्क्रिप्शन के बंद / संदिग्ध लिंक</h2>
  <table>
    <tr><th>स्थिति</th><th>वीडियो</th><th>व्यूज़</th><th>लिंक व समस्या</th></tr>
    {links_html}
  </table>

  <h2>2. बिना जवाब छूटे खरीदार कमेंट्स (सीधे लिंक सहित)</h2>
  <table>
    <tr><th>प्राथमिकता</th><th>नाम</th><th>असली कमेंट</th><th>डायरेक्ट लिंक</th></tr>
    {comments_html}
  </table>

  <div class="footer">
    संपर्क व मासिक YouTube हेल्थ-चेक सपोर्ट (WhatsApp): <b>{DEFAULT_WHATSAPP}</b>
  </div>
</body>
</html>
"""
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(full_html)

    if HAS_PDF_LIB:
        try:
            WeasyHTML(string=full_html).write_pdf(pdf_path)
        except Exception as e:
            print("PDF बनाने में मामूली समस्या (HTML सुरक्षित है):", e)


def save_teaser_message(txt_path, channel_name, videos, broken_links, missed_comments, price, upi_id):
    lines = [
        f"नमस्ते! आपके YouTube चैनल ({channel_name}) के ताज़ा {len(videos)} वीडियो का फ्री ऑडिट पूरा हो गया है।",
        "",
        "मुख्य निष्कर्ष:",
        f"• बंद / संदिग्ध डिस्क्रिप्शन लिंक: {len(broken_links)}",
        f"• बिना जवाब छूटे खरीदार कमेंट्स: {len(missed_comments)}",
        "",
    ]

    if broken_links:
        first_link = broken_links[0]
        lines.append("सबूत #1 (लिंक समस्या — भेजने से पहले खुद 1 बार क्लिक कर जांच लें):")
        lines.append(f"वीडियो: {first_link['video_title'][:65]}")
        lines.append(f"लिंक: {first_link['url']}")
        lines.append(f"स्थिति: {first_link['detail']}")
        lines.append("")

    if missed_comments:
        lines.append("सबूत #2 (असली छूटे ग्राहक कमेंट्स — क्लिक करते ही YouTube पर सीधे खुलेंगे):")
        for idx, m in enumerate(missed_comments[:2], start=1):
            lines.append(f"{idx}) \"{m['comment'][:90]}\"")
            lines.append(f"   सीधा लिंक: {m['direct_link']}")
        lines.append("")

    lines.append(f"पूरी क्लिकेबल Excel शीट (सभी लिंक + छूटे कमेंट्स + तैयार जवाब) और PDF रिपोर्ट अनलॉक करने का शुल्क केवल ₹{price} है।")
    if upi_id and upi_id.lower() != "none":
        lines.append(f"UPI ID: {upi_id}")
    lines.append("पेमेंट कन्फ़र्म होते ही पूरी Excel और PDF फ़ाइल इसी WhatsApp पर तुरंत भेज दी जाएगी।")

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    os.makedirs("output", exist_ok=True)

    channel_input = os.environ.get("CHANNEL_URL", "").strip()
    price = os.environ.get("PRICE", "499").strip() or "499"
    upi_id = os.environ.get("UPI_ID", DEFAULT_UPI).strip() or DEFAULT_UPI

    if not channel_input:
        with open("output/1_TEASER_WHATSAPP.txt", "w", encoding="utf-8") as f:
            f.write("कृपया Run workflow में सही YouTube चैनल लिंक या @handle डालें।")
        return

    cid, resolved_name = resolve_channel_id(channel_input)
    if not cid:
        with open("output/1_TEASER_WHATSAPP.txt", "w", encoding="utf-8") as f:
            f.write(
                f"दिए गए लिंक ({channel_input}) से YouTube Channel ID नहीं मिल सकी।\n"
                "कृपया चैनल का सही @handle (जैसे @ChannelName) या पूरा चैनल URL डालकर फिर से चलाएं।"
            )
        return

    try:
        channel_name, videos = fetch_rss_videos(cid)
    except Exception as e:
        with open("output/1_TEASER_WHATSAPP.txt", "w", encoding="utf-8") as f:
            f.write(f"चैनल ({resolved_name}) के वीडियो लोड नहीं हो सके। कारण: {e}")
        return

    broken_links, total_links = scan_broken_links(videos)
    missed_comments, comment_note = scan_missed_comments(videos)

    save_teaser_message(
        "output/1_TEASER_WHATSAPP.txt",
        channel_name, videos, broken_links, missed_comments, price, upi_id
    )
    save_excel(
        "output/2_FULL_EXCEL_REPORT.xlsx",
        channel_name, videos, broken_links, missed_comments
    )
    save_html_and_pdf(
        "output/3_AUDIT_REPORT.html",
        "output/3_AUDIT_REPORT.pdf",
        channel_name, videos, broken_links, missed_comments, comment_note
    )

    print("ऑडिट पूरा हुआ!")
    print(f"Channel: {channel_name} | Videos: {len(videos)} | Links Checked: {total_links}")
    print(f"Issues: {len(broken_links)} | Missed Buyers: {len(missed_comments)}")


if __name__ == "__main__":
    main()
