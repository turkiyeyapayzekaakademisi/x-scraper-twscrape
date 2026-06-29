"""
twscrape - X (Twitter) API Wrapper Full Example & Excel Exporter
This script demonstrates how to programmatically use twscrape to:
1. Initialize the API client and Accounts Pool.
2. Fetch target user profiles, followers, and following.
3. Search tweets using X's advanced query syntax.
4. Retrieve specific tweet details and retweeters.
5. Export all collected data into a professionally styled, multi-sheet Excel file.

Requirements:
- Python 3.10+
- twscrape library (pip install twscrape)
- openpyxl library (pip install openpyxl)
- At least one valid X account cookie added to the pool.
"""
from __future__ import annotations

import asyncio
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from twscrape import API, AccountsPool, gather
from twscrape.logger import set_log_level

# Set logging level for twscrape
set_log_level("INFO")


async def setup_accounts():
    """
    Initializes the local SQLite accounts database.
    Shows account status to ensure we have credentials ready.
    """
    pool = AccountsPool()
    accounts = await pool.get_all()
    
    print("\n" + "="*50)
    print("🔑 ACCOUNT POOL STATUS")
    print("="*50)
    print(f"[*] Found {len(accounts)} accounts in the local database (accounts.db).")
    for acc in accounts:
        print(f"  - @{acc.username} (Active: {acc.active}, Error: {acc.error_msg})")
    
    if not accounts:
        print("[!] WARNING: No accounts found in the pool database.")
        print("[!] You can add an account using: twscrape add_cookie <username> \"auth_token=...; ct0=...\"")
        print("[!] then run: twscrape login_accounts")
    print("="*50 + "\n")


def create_excel_report(
    file_path: str | Path,
    profile: dict[str, Any] | None,
    followers: list[dict[str, Any]],
    following: list[dict[str, Any]],
    tweets: list[dict[str, Any]],
    tweet_details: dict[str, Any] | None,
) -> None:
    """
    Exports all collected data to a single Excel file with multiple sheets.
    Applies professional styling, auto-fits columns, and adds header formatting.
    """
    wb = openpyxl.Workbook()
    # Remove default sheet
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)
    
    # ------------------------------------------------------------------
    # Sheet 1: Profil Detayları
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Profil Detayları")
    ws_profile.append(["X Profil Analiz Raporu"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([]) # Empty row

    if profile:
        profile_headers = ["Metrik", "Değer"]
        ws_profile.append(profile_headers)
        
        # Style headers
        for col_idx in range(1, len(profile_headers) + 1):
            cell = ws_profile.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        profile_rows = [
            ["Kullanıcı ID", str(profile.get("id", ""))],
            ["Kullanıcı Adı", f"@{profile.get('username', '')}"],
            ["Görünen Adı", profile.get("name", "")],
            ["Takipçi Sayısı", profile.get("followers_count", 0)],
            ["Takip Ettiği Sayısı", profile.get("following_count", 0)],
            ["Tweet Sayısı", profile.get("tweets_count", 0)],
            ["Beğeni Sayısı", profile.get("favourites_count", 0)],
            ["Doğrulanmış (Verified)", "Evet" if profile.get("verified") else "Hayır"],
            ["Açıklama (Bio)", profile.get("description", "")],
            ["Konum", profile.get("location", "")],
            ["Katılım Tarihi", str(profile.get("created_at", ""))],
        ]
        for row in profile_rows:
            ws_profile.append(row)
    else:
        ws_profile.append(["Profil bilgisi çekilemedi veya havuz boş."])

    # ------------------------------------------------------------------
    # Sheet 2: Takipçiler
    # ------------------------------------------------------------------
    ws_followers = wb.create_sheet(title="Takipçiler")
    follower_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_followers.append(follower_headers)
    
    # Style headers
    for col_idx in range(1, len(follower_headers) + 1):
        cell = ws_followers.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in followers:
        ws_followers.append([
            str(user.get("id", "")),
            f"@{user.get('username', '')}",
            user.get("name", ""),
            user.get("followers_count", 0),
            user.get("following_count", 0),
            "Evet" if user.get("verified") else "Hayır",
            user.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Takip Edilenler
    # ------------------------------------------------------------------
    ws_following = wb.create_sheet(title="Takip Edilenler")
    following_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_following.append(following_headers)

    # Style headers
    for col_idx in range(1, len(following_headers) + 1):
        cell = ws_following.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in following:
        ws_following.append([
            str(user.get("id", "")),
            f"@{user.get('username', '')}",
            user.get("name", ""),
            user.get("followers_count", 0),
            user.get("following_count", 0),
            "Evet" if user.get("verified") else "Hayır",
            user.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 4: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Tweet Arama Sonuçları")
    tweet_headers = ["Tweet ID", "Yazar", "Tarih (UTC)", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S.", "Görüntülenme S."]
    ws_tweets.append(tweet_headers)

    # Style headers
    for col_idx in range(1, len(tweet_headers) + 1):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in tweets:
        ws_tweets.append([
            str(t.get("id", "")),
            f"@{t.get('username', '')}",
            str(t.get("date", "")),
            t.get("content", ""),
            t.get("like_count", 0),
            t.get("retweet_count", 0),
            t.get("reply_count", 0),
            t.get("view_count", 0)
        ])

    # ------------------------------------------------------------------
    # Sheet 5: Tweet Detayları ve Retweeters
    # ------------------------------------------------------------------
    ws_details = wb.create_sheet(title="Tweet Detay ve Etkileşimler")
    ws_details.append(["Detaylı Tweet Analizi"])
    ws_details.cell(row=1, column=1).font = title_font
    ws_details.append([]) # Empty row

    if tweet_details:
        details_headers = ["Tweet Metriği", "Değer"]
        ws_details.append(details_headers)
        for col_idx in range(1, len(details_headers) + 1):
            cell = ws_details.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        t_rows = [
            ["Tweet ID", str(tweet_details.get("id", ""))],
            ["Yazar", f"@{tweet_details.get('username', '')}"],
            ["Tarih", str(tweet_details.get("date", ""))],
            ["İçerik", tweet_details.get("content", "")],
            ["Beğeni Sayısı", tweet_details.get("like_count", 0)],
            ["Retweet Sayısı", tweet_details.get("retweet_count", 0)],
            ["Cevap Sayısı", tweet_details.get("reply_count", 0)],
            ["Görüntülenme Sayısı", tweet_details.get("view_count", 0)],
            ["Kaynak Cihaz", tweet_details.get("source", "")],
        ]
        for row in t_rows:
            ws_details.append(row)
    else:
        ws_details.append(["Tweet detay bilgisi bulunamadı."])

    # Styling optimization for all sheets: autofit columns
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            # Adjust column width with margins (min width: 10, max width: 60 to avoid overly stretched columns)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu başarıyla kaydedildi: {file_path}")


async def scrape_data():
    """
    Main orchestrator for querying twscrape endpoints.
    Returns normalized data structures ready for Excel export.
    """
    api = API()

    # Target parameters (adjust as necessary)
    target_user = "XDevelopers"
    query = "ChatGPT lang:tr"

    # Initialize collections
    profile_data = None
    followers_list = []
    following_list = []
    tweets_list = []
    tweet_details_data = None

    print(f"\n[*] @{target_user} için profil bilgileri çekiliyor...")
    try:
        user = await api.user_by_login(target_user)
        if user:
            profile_data = {
                "id": user.id,
                "username": user.username,
                "name": user.displayname,
                "followers_count": user.followersCount,
                "following_count": user.friendsCount,
                "tweets_count": user.statusesCount,
                "favourites_count": user.favouritesCount,
                "verified": user.verified,
                "description": user.rawDescription,
                "location": user.location,
                "created_at": user.created if hasattr(user, 'created') else ""
            }
            print(f"  - Bulundu: {user.displayname} (@{user.username}) | {user.followersCount} takipçi")

            # Fetch Followers (limit: 10)
            print(f"[*] @{target_user} takipçileri çekiliyor (limit: 10)...")
            followers_gen = api.followers(user.id, limit=10)
            async for f in followers_gen:
                followers_list.append({
                    "id": f.id,
                    "username": f.username,
                    "name": f.displayname,
                    "followers_count": f.followersCount,
                    "following_count": f.friendsCount,
                    "verified": f.verified,
                    "description": f.rawDescription
                })
            print(f"  - {len(followers_list)} takipçi çekildi.")

            # Fetch Following (limit: 10)
            print(f"[*] @{target_user} takip ettiği hesaplar çekiliyor (limit: 10)...")
            following_gen = api.following(user.id, limit=10)
            async for f in following_gen:
                following_list.append({
                    "id": f.id,
                    "username": f.username,
                    "name": f.displayname,
                    "followers_count": f.followersCount,
                    "following_count": f.friendsCount,
                    "verified": f.verified,
                    "description": f.rawDescription
                })
            print(f"  - {len(following_list)} takip edilen hesap çekildi.")
            
        else:
            print("[-] Kullanıcı bulunamadı ya da oturum doğrulanmadı.")

    except Exception as e:
        print(f"[-] Profil veya takipçi ilişkileri çekilirken hata oluştu: {e}")

    # Fetch Tweets Search (limit: 15)
    print(f"\n[*] '{query}' terimi için X araması yapılıyor (limit: 15)...")
    try:
        tweets_gen = api.search(query, limit=15)
        async for t in tweets_gen:
            tweets_list.append({
                "id": t.id,
                "username": t.user.username if t.user else "Bilinmeyen",
                "date": t.date,
                "content": t.rawContent,
                "like_count": t.likeCount,
                "retweet_count": t.retweetCount,
                "reply_count": t.replyCount,
                "view_count": t.viewCount if hasattr(t, 'viewCount') else 0
            })
        print(f"  - {len(tweets_list)} tweet bulundu.")
    except Exception as e:
        print(f"[-] Arama sorgusu çalıştırılırken hata oluştu: {e}")

    # Fetch single tweet details if search returned results
    if tweets_list:
        sample_tweet_id = tweets_list[0]["id"]
        print(f"\n[*] {sample_tweet_id} ID'li tweetin detayları çekiliyor...")
        try:
            td = await api.tweet_details(sample_tweet_id)
            if td:
                tweet_details_data = {
                    "id": td.id,
                    "username": td.user.username if td.user else "Bilinmeyen",
                    "date": td.date,
                    "content": td.rawContent,
                    "like_count": td.likeCount,
                    "retweet_count": td.retweetCount,
                    "reply_count": td.replyCount,
                    "view_count": td.viewCount if hasattr(td, 'viewCount') else 0,
                    "source": td.source if hasattr(td, 'source') else "Bilinmiyor"
                }
                print(f"  - Tweet detayları alındı. Yazar: @{td.user.username}")
        except Exception as e:
            print(f"[-] Tweet detayları çekilirken hata oluştu: {e}")

    # Export all results to Excel
    output_file = "twscrape/twscrape_results.xlsx"
    create_excel_report(
        file_path=output_file,
        profile=profile_data,
        followers=followers_list,
        following=following_list,
        tweets=tweets_list,
        tweet_details=tweet_details_data
    )


async def main():
    # Setup pool and show stats
    await setup_accounts()
    
    # Run active scraping if pool is configured
    pool = AccountsPool()
    accounts = await pool.get_all()
    if accounts:
        print("\n[*] Başlatılıyor...")
        await scrape_data()
    else:
        print("\n[!] HATA: Veri çekme işlemine başlanamadı.")
        print("[!] Lütfen öncelikle kütüphane veritabanına geçerli bir cookie/hesap ekleyin.")


if __name__ == "__main__":
    asyncio.run(main())
