import customtkinter as ctk
import dashboard

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class LoginApp(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Login")
        self.geometry("400x330")

        ctk.CTkLabel(
            self,
            text="Login Window",
            font=("Arial", 18, "bold")
        ).pack(pady=30)

        ctk.CTkButton(
            self,
            text="🛠 Admin Login",
            command=self.go_to_dashboard
        ).pack(pady=10)

        ctk.CTkButton(
            self,
            text="👨‍🏫 Teacher Login",
            fg_color="#1B2340",
            hover_color="#323B66",
            command=self.go_to_teacher_login
        ).pack(pady=10)

    def go_to_dashboard(self):
        self.destroy()
        app = dashboard.Dashboard()
        app.mainloop()

    def go_to_teacher_login(self):
        self.destroy()
        import teacher_dashboard
        app = teacher_dashboard.TeacherLoginApp()
        app.mainloop()