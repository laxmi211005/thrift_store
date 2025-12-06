import tkinter as tk

root = tk.Tk()
root.title("TEST WINDOW")
root.geometry("400x200")

label = tk.Label(root, text="If you see this, Tkinter UI is working!", font=("Arial", 12))
label.pack(pady=30)

root.mainloop()
