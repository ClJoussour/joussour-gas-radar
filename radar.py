import os
import json
import requests

# ==========================================
# 1. الإعدادات والمتغيرات السرية
# ==========================================
# نستخدم os.environ لجلب الكلمات السرية من السيرفر (GitHub) 
# لكي لا تكون مكشوفة لأي شخص يقرأ الكود.
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN")
TELEGRAM_CHAT_ID = os.environ.get("TELEGRAM_CHAT_ID")
APIFY_API_TOKEN = os.environ.get("APIFY_API_TOKEN")

# رابط صفحة الكلية
PAGE_URL = "https://www.facebook.com/nyabt.al.madt.lldrasat.al.lya"

# اسم الملف الذي سنخزن فيه أرقام المنشورات (لتفادي التكرار)
MEMORY_FILE = "last_posts_memory.json"

# ==========================================
# 2. وظائف الذاكرة (لكي لا نرسل نفس المنشور مرتين)
# ==========================================
def load_memory():
    """تقرأ أرقام المنشورات السابقة من الملف إن وجد"""
    if os.path.exists(MEMORY_FILE):
        with open(MEMORY_FILE, "r", encoding="utf-8") as file:
            return json.load(file)
    return []

def save_memory(post_ids):
    """تحفظ أحدث أرقام المنشورات في الملف"""
    with open(MEMORY_FILE, "w", encoding="utf-8") as file:
        json.dump(post_ids, file)

# ==========================================
# 3. وظيفة جلب المنشورات من فيسبوك
# ==========================================
def fetch_facebook_posts():
    """
    تتصل بوسيط (Apify) وتطلب منه جلب آخر المنشورات من صفحة الكلية.
    """
    print(f"🔄 جاري سحب المنشورات من الصفحة...")
    
    # رابط الأداة الجاهزة في منصة Apify لسحب منشورات فيسبوك
    apify_url = f"https://api.apify.com/v2/acts/apify~facebook-posts-scraper/run-sync-get-dataset-items?token={APIFY_API_TOKEN}"
    
    # نطلب منه سحب آخر 3 منشورات فقط لتقليل الاستهلاك
    payload = {
        "startUrls": [{"url": PAGE_URL}],
        "resultsLimit": 3
    }
    
    response = requests.post(apify_url, json=payload)
    
    if response.status_code == 201 or response.status_code == 200:
        return response.json()
    else:
        print(f"❌ خطأ في سحب البيانات: {response.text}")
        return []

# ==========================================
# 4. وظيفة إرسال الرسالة إلى تيليغرام
# ==========================================
def send_to_telegram(text, image_url, post_url):
    """
    تأخذ النص والصورة وترسلها للمجموعة عبر البوت
    """
    # تجهيز النص بشكل جميل
    message = f"📢 **منشور جديد من الكلية!**\n\n{text}\n\n🔗 [رابط المنشور الأصلي]({post_url})"
    
    if image_url:
        # إذا كان هناك صورة، نرسل صورة مع النص كتعليق (Caption)
        tg_url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
        data = {
            "chat_id": TELEGRAM_CHAT_ID,
            "photo": image_url,
            "caption": message,
            "parse_mode": "Markdown"
        }
    else:
        # إذا لم تكن هناك صورة، نرسل نصاً فقط
        tg_url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
        data = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": message,
            "parse_mode": "Markdown"
        }
    
    response = requests.post(tg_url, data=data)
    if response.status_code == 200:
        print("✅ تم الإرسال إلى تيليغرام بنجاح!")
    else:
        print(f"❌ خطأ في الإرسال: {response.text}")

# ==========================================
# 5. الدالة الرئيسية (نقطة انطلاق البرنامج)
# ==========================================
def main():
    # 1. جلب الذاكرة القديمة
    old_posts = load_memory()
    new_posts_memory = []
    
    # 2. جلب المنشورات من فيسبوك
    posts = fetch_facebook_posts()
    
    if not posts:
        print("لا توجد بيانات ليتم معالجتها.")
        return
        
    # 3. فحص كل منشور
    # نقرأ المنشورات بالمعكوس (من الأقدم للأحدث) ليتم إرسالها بالترتيب الصحيح
    for post in reversed(posts):
        post_id = post.get("postId")
        post_text = post.get("text", "بدون نص")
        post_url = post.get("url", PAGE_URL)
        
        # محاولة جلب صورة إن وجدت
        image_url = None
        if post.get("media") and len(post["media"]) > 0:
            image_url = post["media"][0].get("thumbnail") or post["media"][0].get("url")
            
        # نحفظ الـ ID في الذاكرة الجديدة
        new_posts_memory.append(post_id)
        
        # 4. هل المنشور جديد؟
        if post_id not in old_posts:
            print(f"🆕 منشور جديد وُجد! ({post_id})")
            send_to_telegram(post_text, image_url, post_url)
        else:
            print(f"⏭️ منشور مكرر، تم تخطيه. ({post_id})")
            
    # 5. حفظ الذاكرة الجديدة للمرة القادمة
    # نحتفظ بآخر 20 منشور فقط في الذاكرة لكي لا يكبر الملف جداً
    save_memory(list(set(old_posts + new_posts_memory))[-20:])

# تشغيل الكود
if __name__ == "__main__":
    main()
