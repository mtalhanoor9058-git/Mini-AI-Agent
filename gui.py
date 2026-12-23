
import customtkinter as ctk
from tkinter import messagebox
from pathlib import Path
from urllib.parse import urlencode
import webbrowser
import threading

import main as agent

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class MiniAIAgent(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Mini AI Agent")
        self.geometry("900x680")
        self.minsize(800, 600)
        self.configure(fg_color="#0C1228")

        title = ctk.CTkLabel(
            self,
            text="MINI AI AGENT",
            font=("Arial", 30, "bold"),
            text_color="#1ED2DC"
        )
        title.pack(pady=(20, 5))

        subtitle = ctk.CTkLabel(
            self,
            text="Your Personal AI Assistant",
            font=("Arial", 15),
            text_color="#CDD7EB"
        )
        subtitle.pack(pady=(0, 15))

        self.tabs = ctk.CTkTabview(
            self,
            width=820,
            height=510,
            fg_color="#1D284B"
        )
        self.tabs.pack(padx=25, pady=10, fill="both", expand=True)

        self.tabs.add("AI Chat")
        self.tabs.add("PowerPoint")
        self.tabs.add("Email")

        self.setup_chat()
        self.setup_presentation()
        self.setup_email()

        footer = ctk.CTkLabel(
            self,
            text="Powered by Ollama | Mini AI Agent",
            text_color="#9AAAC5"
        )
        footer.pack(pady=12)

    # AI CHAT
    def setup_chat(self):

        tab = self.tabs.tab("AI Chat")

        self.chat_output = ctk.CTkTextbox(
            tab,
            height=330,
            font=("Arial", 14),
            wrap="word"
        )
        self.chat_output.pack(
            padx=15, pady=15, fill="both", expand=True
        )

        self.chat_output.insert(
            "end",
            "Welcome! Ask me anything.\n\n"
        )
        self.chat_output.configure(state="disabled")

        self.chat_input = ctk.CTkEntry(
            tab,
            placeholder_text="Type your question here...",
            height=45
        )
        self.chat_input.pack(
            padx=15, pady=8, fill="x"
        )

        self.chat_input.bind(
            "<Return>",
            lambda event: self.send_message()
        )

        self.chat_button = ctk.CTkButton(
            tab,
            text="Send Message",
            height=40,
            command=self.send_message
        )
        self.chat_button.pack(pady=10)

    def send_message(self):

        question = self.chat_input.get().strip()

        if not question:
            return

        self.chat_input.delete(0, "end")
        self.chat_button.configure(state="disabled")

        self.chat_output.configure(state="normal")
        self.chat_output.insert("end", f"\nYou: {question}\n")
        self.chat_output.insert("end", "AI: Thinking...\n")
        self.chat_output.configure(state="disabled")
        self.chat_output.see("end")

        threading.Thread(
            target=self.get_ai_response,
            args=(question,),
            daemon=True
        ).start()

    def get_ai_response(self, question):

        try:
            answer = agent.ask_ai(question)
            self.after(0, self.show_ai_response, answer)

        except Exception as error:
            self.after(
                0,
                self.show_ai_response,
                f"Error: {error}"
            )

    def show_ai_response(self, answer):

        self.chat_output.configure(state="normal")
        self.chat_output.insert("end", f"{answer}\n")
        self.chat_output.configure(state="disabled")
        self.chat_output.see("end")

        self.chat_button.configure(state="normal")

    # POWERPOINT
    def setup_presentation(self):

        tab = self.tabs.tab("PowerPoint")

        heading = ctk.CTkLabel(
            tab,
            text="Create Your AI Presentation",
            font=("Arial", 22, "bold"),
            text_color="#1ED2DC"
        )
        heading.pack(pady=25)

        self.topic_entry = ctk.CTkEntry(
            tab,
            placeholder_text="Enter presentation topic...",
            width=450,
            height=45
        )
        self.topic_entry.pack(pady=12)

        self.slides_entry = ctk.CTkEntry(
            tab,
            placeholder_text="Number of slides (5-20)",
            width=450,
            height=45
        )
        self.slides_entry.pack(pady=12)

        self.ppt_button = ctk.CTkButton(
            tab,
            text="Generate PowerPoint",
            width=280,
            height=48,
            fg_color="#8255DC",
            hover_color="#6840B5",
            command=self.create_presentation
        )
        self.ppt_button.pack(pady=20)

        self.ppt_status = ctk.CTkLabel(
            tab,
            text="Your presentation will be saved in Generated_Presentations.",
            text_color="#CDD7EB",
            wraplength=600
        )
        self.ppt_status.pack(pady=15)

    def create_presentation(self):

        topic = self.topic_entry.get().strip()
        slides = self.slides_entry.get().strip()

        if not topic:
            messagebox.showwarning(
                "Missing Topic",
                "Please enter a presentation topic."
            )
            return

        try:
            count = int(slides)

            if not 5 <= count <= 20:
                raise ValueError

        except ValueError:
            messagebox.showwarning(
                "Invalid Slides",
                "Enter a whole number between 5 and 20."
            )
            return

        self.ppt_button.configure(state="disabled")
        self.ppt_status.configure(
            text="AI is preparing your presentation..."
        )

        threading.Thread(
            target=self.generate_ppt,
            args=(topic, count),
            daemon=True
        ).start()

    def generate_ppt(self, topic, count):

        try:
            file_path = agent.create_presentation(topic, count)

            agent.last_presentation = Path(file_path)

            self.after(
                0,
                self.ppt_success,
                str(file_path)
            )

        except Exception as error:
            self.after(
                0,
                self.ppt_error,
                str(error)
            )

    def ppt_success(self, file_path):

        self.ppt_button.configure(state="normal")
        self.ppt_status.configure(
            text=f"Presentation created!\n{file_path}"
        )

        messagebox.showinfo(
            "Success",
            f"Your presentation is ready!\n\n{file_path}"
        )

    def ppt_error(self, error):

        self.ppt_button.configure(state="normal")
        self.ppt_status.configure(text="Presentation failed.")

        messagebox.showerror(
            "Presentation Error",
            error
        )

    # EMAIL
    def setup_email(self):

        tab = self.tabs.tab("Email")

        heading = ctk.CTkLabel(
            tab,
            text="Email Your Presentation",
            font=("Arial", 22, "bold"),
            text_color="#1ED2DC"
        )
        heading.pack(pady=30)

        self.email_entry = ctk.CTkEntry(
            tab,
            placeholder_text="Enter recipient Gmail address...",
            width=450,
            height=45
        )
        self.email_entry.pack(pady=15)

        self.email_button = ctk.CTkButton(
            tab,
            text="Open Gmail",
            width=280,
            height=48,
            command=self.email_presentation
        )
        self.email_button.pack(pady=20)

        self.email_status = ctk.CTkLabel(
            tab,
            text="Create a presentation before emailing it.",
            text_color="#CDD7EB",
            wraplength=600
        )
        self.email_status.pack(pady=15)

    def email_presentation(self):

        file_path = agent.last_presentation

        if file_path is None or not Path(file_path).exists():
            messagebox.showwarning(
                "No Presentation",
                "Please create a presentation first."
            )
            return

        recipient = self.email_entry.get().strip()

        if not recipient or "@" not in recipient:
            messagebox.showwarning(
                "Invalid Email",
                "Please enter a valid email address."
            )
            return

        params = urlencode({
            "view": "cm",
            "fs": "1",
            "to": recipient,
            "su": "My AI Generated Presentation",
            "body": (
                "Hello,\n\n"
                "Please find my presentation attached.\n\n"
                "Thank you."
            )
        })

        webbrowser.open(
            "https://mail.google.com/mail/?" + params
        )

        self.email_status.configure(
            text=f"Gmail opened!\nAttach this file:\n{file_path}"
        )

        messagebox.showinfo(
            "Gmail Opened",
            "Gmail compose has opened.\n\n"
            f"Please manually attach:\n{file_path}\n\n"
            "Review and send your email."
        )


if __name__ == "__main__":
    app = MiniAIAgent()
    app.mainloop()
