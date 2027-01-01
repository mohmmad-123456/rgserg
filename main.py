"""Marz SMS: prepares one private SMS at a time for opted-in registrants."""
from __future__ import annotations

import os

from kivy.app import App
from kivy.core.window import Window
from kivy.metrics import dp, sp
from kivy.utils import platform
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.checkbox import CheckBox
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.scrollview import ScrollView
from kivy.uix.textinput import TextInput

from contacts_reader import read_contacts

__version__ = "1.1.0"
APP_VERSION = __version__
BATCH_SIZE = 50
FILE_PICK_REQUEST = 7104
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

try:
    import arabic_reshaper
    from bidi.algorithm import get_display

    def rtl(value: object) -> str:
        return get_display(arabic_reshaper.reshape(str(value)))
except Exception:
    def rtl(value: object) -> str:
        return str(value)


class MarzSmsApp(App):
    title = "Marz SMS"

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.contacts: list[dict[str, str]] = []
        self.current_index = 0
        self.sent_count = 0
        self.skipped_count = 0
        self.invalid_count = 0
        self.duplicate_count = 0
        self.pending_confirmation = False
        self.batch_paused = False
        self.consent_checked = False
        self.android_activity = None

    def build(self):
        Window.clearcolor = (0.96, 0.97, 0.99, 1)
        scroll = ScrollView(do_scroll_x=False, bar_width=dp(4))
        root = BoxLayout(
            orientation="vertical", padding=dp(14), spacing=dp(8),
            size_hint_y=None,
        )
        root.bind(minimum_height=root.setter("height"))
        scroll.add_widget(root)

        heading = Label(
            text=rtl("مدیریت پیامک کارت مرزنشینی"), bold=True,
            font_size=sp(21), color=(0.08, 0.16, 0.30, 1),
            size_hint_y=None, height=dp(44), halign="center", valign="middle",
        )
        root.add_widget(heading)

        self.summary_label = self._label("ابتدا فایل Excel مخاطبان را انتخاب کن.", 60, 14)
        root.add_widget(self.summary_label)

        load_button = self._button("انتخاب فایل Excel (.xlsx)", (0.12, 0.36, 0.72, 1))
        load_button.bind(on_release=self.pick_file)
        root.add_widget(load_button)

        root.add_widget(self._label("مبلغ حق ثبت (تومان)", 26, 12))
        self.amount_input = TextInput(
            hint_text="مثلاً ۱۵۰۰۰۰", multiline=False, size_hint_y=None,
            height=dp(46), halign="right", font_size=sp(16),
            padding=[dp(10), dp(10), dp(10), dp(10)],
        )
        root.add_widget(self.amount_input)

        root.add_widget(self._label("متن پیام (متغیرها: {نام} و {مبلغ})", 28, 12))
        self.message_input = TextInput(
            text=("متقاضی محترم {نام}،\n"
                  "جهت پرداخت حق ثبت کارت مرزنشینی، مبلغ {مبلغ} تومان را واریز فرمایید.\n"
                  "لطفاً پس از پرداخت، رسید را ارسال نمایید.\nبا تشکر"),
            multiline=True, size_hint_y=None, height=dp(142),
            halign="right", font_size=sp(15),
            padding=[dp(10), dp(10), dp(10), dp(10)],
        )
        root.add_widget(self.message_input)

        consent_row = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        self.consent_checkbox = CheckBox(size_hint_x=None, width=dp(42), active=False)
        self.consent_checkbox.bind(active=self._on_consent_changed)
        consent_text = self._label(
            "تأیید می‌کنم این افراد برای پیگیری ثبت‌نام، دریافت پیام را پذیرفته‌اند.",
            48, 11,
        )
        consent_row.add_widget(self.consent_checkbox)
        consent_row.add_widget(consent_text)
        root.add_widget(consent_row)

        self.contact_label = self._label("هنوز مخاطبی بارگذاری نشده است.", 86, 13)
        root.add_widget(self.contact_label)

        self.open_button = self._button("باز کردن پیام برای مخاطب فعلی", (0.12, 0.48, 0.34, 1))
        self.open_button.bind(on_release=self.open_current_sms)
        root.add_widget(self.open_button)

        action_row = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        self.sent_button = self._button("پیام را فرستادم؛ بعدی", (0.10, 0.43, 0.28, 1))
        self.sent_button.bind(on_release=self.confirm_sent)
        self.skip_button = self._button("رد کردن این مخاطب", (0.55, 0.32, 0.20, 1))
        self.skip_button.bind(on_release=self.skip_current)
        action_row.add_widget(self.sent_button)
        action_row.add_widget(self.skip_button)
        root.add_widget(action_row)

        self.next_batch_button = self._button("ادامه با دستهٔ بعدی (۵۰ نفر)", (0.30, 0.34, 0.48, 1))
        self.next_batch_button.bind(on_release=self.continue_batch)
        root.add_widget(self.next_batch_button)

        note = self._label(
            "پیام برای هر نفر جداگانه باز می‌شود. دکمهٔ ارسال را در برنامهٔ پیامک خودت بزن؛ "
            "این برنامه ارسال خودکار یا ارسال گروهیِ پنهانی انجام نمی‌دهد.",
            72, 11,
        )
        root.add_widget(note)

        if platform == "android":
            self._bind_android_activity()
        self._refresh_ui()
        return scroll

    def _label(self, text: str, height: int, font_size: int):
        label = Label(
            text=rtl(text), color=(0.16, 0.22, 0.32, 1),
            font_size=sp(font_size), size_hint_y=None, height=dp(height),
            halign="right", valign="middle",
        )
        label.bind(size=lambda instance, value: setattr(instance, "text_size", value))
        return label

    def _button(self, text: str, color):
        return Button(
            text=rtl(text), size_hint_y=None, height=dp(48), font_size=sp(14),
            background_normal="", background_color=color, color=(1, 1, 1, 1),
        )

    def _popup(self, title: str, message: str):
        content = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        label = self._label(message, 130, 13)
        content.add_widget(label)
        close_button = Button(text=rtl("متوجه شدم"), size_hint_y=None, height=dp(44))
        content.add_widget(close_button)
        popup = Popup(
            title=rtl(title), content=content, size_hint=(0.88, 0.48),
            auto_dismiss=False,
        )
        close_button.bind(on_release=popup.dismiss)
        popup.open()

    def _bind_android_activity(self):
        try:
            from android import activity as android_activity
            self.android_activity = android_activity
            android_activity.bind(on_activity_result=self._on_activity_result)
        except Exception as exc:
            self._popup("خطای اندروید", f"اتصال فایل‌گزین انجام نشد: {exc}")

    def pick_file(self, *_):
        if platform != "android":
            self._popup("انتخاب فایل", "انتخاب فایل Excel روی نسخهٔ اندروید فعال است.")
            return
        try:
            from jnius import autoclass, cast
            PythonActivity = autoclass("org.kivy.android.PythonActivity")
            Intent = autoclass("android.content.Intent")
            activity = cast("android.app.Activity", PythonActivity.mActivity)
            intent = Intent(Intent.ACTION_OPEN_DOCUMENT)
            intent.addCategory(Intent.CATEGORY_OPENABLE)
            intent.setType(XLSX_MIME)
            intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            activity.startActivityForResult(intent, FILE_PICK_REQUEST)
        except Exception as exc:
            self._popup("انتخاب فایل", f"فایل‌گزین باز نشد: {exc}")

    def _on_activity_result(self, request_code, result_code, intent):
        if int(request_code) != FILE_PICK_REQUEST or int(result_code) != -1 or intent is None:
            return
        descriptor = None
        try:
            from jnius import autoclass, cast
            PythonActivity = autoclass("org.kivy.android.PythonActivity")
            activity = cast("android.app.Activity", PythonActivity.mActivity)
            uri = intent.getData()
            descriptor = activity.getContentResolver().openFileDescriptor(uri, "r")
            file_descriptor = int(descriptor.detachFd())
            with os.fdopen(file_descriptor, "rb") as stream:
                data = stream.read()
            self._load_contacts(data, "contacts.xlsx")
        except Exception as exc:
            self._popup("خطا در خواندن فایل", f"فایل Excel باز نشد: {exc}")
        finally:
            if descriptor is not None:
                try:
                    descriptor.close()
                except Exception:
                    pass

    def _load_contacts(self, data: bytes, filename: str):
        try:
            contacts, invalid, duplicates = read_contacts(data, filename)
        except Exception as exc:
            self._popup("فایل نامعتبر", str(exc))
            return
        if not contacts:
            self._popup("شماره‌ای پیدا نشد", "شمارهٔ معتبر با قالب 09xxxxxxxxx در فایل پیدا نشد.")
            return
        self.contacts = contacts
        self.current_index = 0
        self.sent_count = 0
        self.skipped_count = 0
        self.invalid_count = invalid
        self.duplicate_count = duplicates
        self.pending_confirmation = False
        self.batch_paused = False
        self._refresh_ui()
        self._popup(
            "بارگذاری انجام شد",
            f"شمارهٔ معتبر و یکتا: {len(contacts)}\n"
            f"ردیف نامعتبر: {invalid}\nشمارهٔ تکراری حذف‌شده: {duplicates}\n\n"
            "فایل فقط روی همین گوشی پردازش می‌شود.",
        )

    def _on_consent_changed(self, _checkbox, is_active):
        self.consent_checked = bool(is_active)
        self._refresh_ui()

    def _make_message(self, contact: dict[str, str]) -> str:
        amount = self.amount_input.text.strip() or "[مبلغ]"
        return (
            self.message_input.text
            .replace("{نام}", contact["name"])
            .replace("{مبلغ}", amount)
            .replace("{name}", contact["name"])
            .replace("{amount}", amount)
        )

    def open_current_sms(self, *_):
        if not self.consent_checked:
            self._popup("تأیید لازم است", "ابتدا تأیید کن که مخاطبان برای دریافت پیام اطلاع‌رسانی رضایت داده‌اند.")
            return
        if not self.contacts or self.current_index >= len(self.contacts):
            return
        if self.batch_paused:
            self._popup("پایان دسته", "برای ادامه، دکمهٔ دستهٔ بعدی را بزن.")
            return
        if self.pending_confirmation:
            self._popup("پیام در انتظار ثبت", "پس از ارسال یا لغو پیام، به برنامه برگرد.")
            return

        contact = self.contacts[self.current_index]
        body = self._make_message(contact)
        if platform != "android":
            self._popup(
                "پیش‌نمایش پیام",
                f"گیرنده: {contact['name']}\n{contact['phone']}\n\n{body}\n\n"
                "ارسال واقعی فقط در نسخهٔ اندروید انجام می‌شود.",
            )
            return
        try:
            from jnius import autoclass, cast
            PythonActivity = autoclass("org.kivy.android.PythonActivity")
            Intent = autoclass("android.content.Intent")
            Uri = autoclass("android.net.Uri")
            activity = cast("android.app.Activity", PythonActivity.mActivity)
            intent = Intent(Intent.ACTION_SENDTO)
            intent.setData(Uri.parse("smsto:" + contact["phone"]))
            intent.putExtra("sms_body", body)
            activity.startActivity(intent)
            self.pending_confirmation = True
            self._refresh_ui()
        except Exception as exc:
            self._popup("باز کردن پیامک", f"برنامهٔ پیامک باز نشد: {exc}")

    def confirm_sent(self, *_):
        if not self.pending_confirmation:
            return
        self.sent_count += 1
        self.pending_confirmation = False
        self._advance()

    def skip_current(self, *_):
        if not self.contacts or self.current_index >= len(self.contacts) or self.batch_paused:
            return
        if self.pending_confirmation:
            self._popup("پیام باز است", "ابتدا پیام را ارسال یا پنجرهٔ پیامک را ببند.")
            return
        self.skipped_count += 1
        self._advance()

    def _advance(self):
        self.current_index += 1
        if self.current_index < len(self.contacts) and self.current_index % BATCH_SIZE == 0:
            self.batch_paused = True
        self._refresh_ui()

    def continue_batch(self, *_):
        if self.current_index >= len(self.contacts):
            return
        if self.current_index % BATCH_SIZE != 0:
            return
        self.batch_paused = False
        self._refresh_ui()

    def _refresh_ui(self):
        total = len(self.contacts)
        confirmed = self.sent_count + self.skipped_count
        self.summary_label.text = rtl(
            f"کل: {total} | ثبت‌شده به تأیید کاربر: {self.sent_count} | ردشده: {self.skipped_count}\n"
            f"نامعتبر: {self.invalid_count} | تکراری حذف‌شده: {self.duplicate_count}"
        )

        if total == 0:
            self.contact_label.text = rtl("هنوز مخاطبی بارگذاری نشده است.")
            self.open_button.disabled = True
            self.sent_button.disabled = True
            self.skip_button.disabled = True
            self.next_batch_button.disabled = True
            return

        if self.current_index >= total:
            self.contact_label.text = rtl(
                f"همهٔ مخاطبان بررسی شدند.\nتأییدشده توسط کاربر: {self.sent_count} | ردشده: {self.skipped_count}"
            )
            self.open_button.disabled = True
            self.sent_button.disabled = True
            self.skip_button.disabled = True
            self.next_batch_button.disabled = True
            return

        batch_number = self.current_index // BATCH_SIZE + 1
        position = self.current_index % BATCH_SIZE + 1
        contact = self.contacts[self.current_index]
        if self.batch_paused:
            self.contact_label.text = rtl(
                f"دستهٔ {batch_number - 1} تمام شد.\nبرای شروع دستهٔ {batch_number} دکمهٔ پایین را بزن."
            )
            self.open_button.disabled = True
            self.sent_button.disabled = True
            self.skip_button.disabled = True
            self.next_batch_button.disabled = False
            return

        state = "پیام باز شده؛ پس از ارسال به این برنامه برگرد." if self.pending_confirmation else "آمادهٔ بررسی"
        self.contact_label.text = rtl(
            f"مخاطب {self.current_index + 1} از {total} | دستهٔ {batch_number} | نفر {position} از ۵۰\n"
            f"نام: {contact['name']} | شماره: {contact['phone']}\n{state}"
        )
        self.open_button.disabled = self.pending_confirmation or not self.consent_checked
        self.sent_button.disabled = not self.pending_confirmation
        self.skip_button.disabled = self.pending_confirmation
        self.next_batch_button.disabled = True

    def on_pause(self):
        return True

    def on_stop(self):
        if self.android_activity:
            try:
                self.android_activity.unbind(on_activity_result=self._on_activity_result)
            except Exception:
                pass


if __name__ == "__main__":
    MarzSmsApp().run()
