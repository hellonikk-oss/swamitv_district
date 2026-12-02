
import os
import asyncio
from xmlrpc import client
from dotenv import load_dotenv
from telethon import TelegramClient

load_dotenv()


BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_DIR = os.path.join(BASE_DIR, 'file')


API_ID = int(os.getenv("API_ID"))
API_HASH = os.getenv("API_HASH")
PHONE = os.getenv("PHONE_NUMBER")

async def main(
    friend: str = "nikhil_claw_bot",
    caption: str = "Here is your Excel report.",
):

    session_path = os.path.join(BASE_DIR, "my_session")
    async with TelegramClient(
        session_path,
        API_ID,
        API_HASH
    ) as client:

        # Excel file path
        folder_name = FILE_DIR
        file1_1 = os.path.join(folder_name, 'block.xls')
        file1_2 = os.path.join(folder_name, 'District.xls')
        file1_3 = os.path.join(folder_name, 'bottom_patwari.xlsx')
        file1_4 = os.path.join(folder_name, 'Svamitva_Registry_District.xlsx')
        file1_5 = os.path.join(folder_name, 'svamitva_registry_tehsilwise.xlsx')
        file1_6 = os.path.join(folder_name, 'svamitva_registry_tehsilwise.pdf')
        file1_7 = os.path.join(folder_name, 'Svamitva_Registry_District.pdf')

        files = [
            file1_1,
            file1_2,
            file1_3,
            file1_4,
            file1_5,
            file1_6,
            file1_7,
        ]
        # Send Excel and PDF files
        await client.send_file(
            friend,
            files,
            caption=caption
        )

        print("Excel file sent successfully!")
        return files


if __name__ == "__main__":
    asyncio.run(main())

