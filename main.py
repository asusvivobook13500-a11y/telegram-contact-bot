import os
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.utils.keyboard import ReplyKeyboardBuilder
import asyncio

# !!! SIZNING MA'LUMOTLARINGIZ SHU YERDA !!!
BOT_TOKEN = "8435664756:AAEWyflGuuuNHbR4H2mW-I8XT1WH3L7vcBk"
ADMIN_ID = 5256241453  
# !!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

# Bot va Dispatcher obyektlarini initsializatsiya qilish
bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

# Foydalanuvchi Holatlarini (States) belgilash
class UserForm(StatesGroup):
    """Foydalanuvchining ma'lumotlarni kiritish bosqichlari"""
    waiting_for_contact = State()  # Kontakt (Telefon raqami) kutilmoqda
    waiting_for_message = State()  # Xabar (Matn) kutilmoqda

# 1. /start buyrug'iga javob beruvchi handler
@dp.message(Command("start"))
async def command_start_handler(message: types.Message, state: FSMContext):
    """
    Bot ishga tushganda foydalanuvchidan kontakt so'raydi.
    """
    # Kontakt yuborish tugmasini yaratish
    builder = ReplyKeyboardBuilder()
    builder.button(
        text="📱 Kontaktni Yuborish", 
        request_contact=True 
    )
    
    await message.answer(
        f"Assalomu alaykum, **{message.from_user.full_name}**!\n"
        "Iltimos, avval kontaktingizni (telefon raqamingizni) yuboring.",
        reply_markup=builder.as_markup(resize_keyboard=True),
        parse_mode="Markdown"
    )
    
    # Holatni 'waiting_for_contact'ga o'tkazish
    await state.set_state(UserForm.waiting_for_contact)

# 2. Kontakt (Telefon raqami) qabul qiluvchi handler
@dp.message(UserForm.waiting_for_contact, F.contact)
async def process_contact(message: types.Message, state: FSMContext):
    """
    Foydalanuvchi kontaktni yuborganda uni qabul qiladi.
    """
    # Kontaktni o'zi yuborganiga ishonch hosil qilish
    if message.contact.user_id != message.from_user.id:
         await message.answer("Iltimos, faqat o'zingizning kontaktingizni yuboring.")
         return
         
    phone_number = message.contact.phone_number
    
    # Olingan ma'lumotlarni xotirada saqlash
    await state.update_data(user_phone=phone_number)
    
    # Keyingi qadam (Xabar yozishni so'rash)
    await message.answer(
        f"✅ Raqamingiz ({phone_number}) qabul qilindi.\n"
        "Endi menga o'z **xabaringizni** yozishingiz mumkin.",
        reply_markup=types.ReplyKeyboardRemove() # Tugmani yopish
    )
    
    # Holatni 'waiting_for_message'ga o'tkazish
    await state.set_state(UserForm.waiting_for_message)

# 3. Xabar (Matn) qabul qiluvchi handler
@dp.message(UserForm.waiting_for_message, F.text)
async def process_message(message: types.Message, state: FSMContext):
    """
    Foydalanuvchi matnli xabar yuborganda uni qabul qiladi va adminlarga yuboradi.
    """
    user_message = message.text
    
    # Oldingi holatdan saqlangan ma'lumotlarni olish
    data = await state.get_data()
    phone_number = data.get('user_phone', 'Raqam topilmadi')
    
    # Adminlarga yuboriladigan xabar matnini tuzish
    admin_notification_text = (
        "📩 **Yangi Xabar Qabul Qilindi!**\n"
        f"👤 Foydalanuvchi: [{message.from_user.full_name}](tg://user?id={message.from_user.id})\n"
        f"📞 Telefon Raqami: `{phone_number}`\n"
        "--- \n"
        f"📝 Xabar:\n`{user_message}`"
    )

    try:
        # Xabarni admin ID'ga yuborish
        await bot.send_message(
            chat_id=ADMIN_ID, 
            text=admin_notification_text, 
            parse_mode="Markdown"
        )
        
        # Foydalanuvchiga muvaffaqiyatli yuborilgani haqida xabar berish
        await message.answer(
            "Rahmat! Xabaringiz adminlarga muvaffaqiyatli yetkazildi."
        )

    except Exception as e:
        # Agar xabar yuborishda xato yuz bersa
        await message.answer(
            f"Kechirasiz, xabarni yetkazishda xato yuz berdi: {e}"
        )
    
    # Jarayon tugadi, holatni bekor qilish
    await state.clear()


# 4. Botni ishga tushirish funksiyasi
async def main():
    """Botni doimiy ravishda ishga tushirish"""
    print("Bot ishga tushdi (ADMIN ID: %s)..." % ADMIN_ID)
    # Polling orqali botni doimiy ishlatish
    await dp.start_polling(bot)

if __name__ == "__main__":
    try:
        # Python 3.7+ uchun asyncio ishga tushirish
        asyncio.run(main())
    except KeyboardInterrupt:
        print("Bot o'chirildi.")
    except Exception as e:
        print(f"Ishga tushirishda xato: {e}")