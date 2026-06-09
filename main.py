import tkinter as tk
from tkinter import ttk, messagebox
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import threading
import time
from datetime import datetime
import random
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


class IndustrialMonitor:
    def __init__(self, root):
        self.root = root
        self.root.title("Промышленный симулятор АСУ ТП - ООО ПО «Квант»")
        self.root.geometry("1400x800")
        self.root.configure(bg='#1a1a2e')

        # ========== ФИЗИЧЕСКИЕ ПАРАМЕТРЫ ==========
        self.temperature = 25.0
        self.leakage_current = 0.12
        self.heating_power = 0
        self.cooling_power = 0
        self.ambient_temp = -10.0
        self.isolation_wear = 0.0
        self.total_operating_hours = 0
        self.temp_limit = 80.0
        self.leak_limit = 1.5
        self.alarm = False
        self.alarm_type = None
        self.running = True

        self.heating_efficiency = 1.2
        self.cooling_efficiency = 0.8
        self.heat_loss_coeff = 0.04

        # История для графиков (200 точек = 40 секунд при 0.2 сек/точка)
        self.temp_history = [25.0] * 200
        self.leak_history = [0.12] * 200

        self.log_file = "alarm_log.json"
        self.alarms = []
        self.alarm_stats = {"temp": 0, "leak": 0, "both": 0, "resets": 0}
        self.load_log()

        self.create_widgets()

        self.simulation_thread = threading.Thread(target=self.simulation_loop, daemon=True)
        self.simulation_thread.start()

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.update_ui_loop()

    def create_widgets(self):
        # Верхняя панель
        top_frame = tk.Frame(self.root, bg='#16213e', height=100)
        top_frame.pack(fill=tk.X, padx=10, pady=5)

        temp_frame = tk.Frame(top_frame, bg='#16213e')
        temp_frame.pack(side=tk.LEFT, padx=30, pady=10)
        self.temp_label = tk.Label(temp_frame, text="25.0", font=('Arial', 36, 'bold'),
                                   bg='#16213e', fg='#e94560')
        self.temp_label.pack()
        tk.Label(temp_frame, text="Температура (°C)", font=('Arial', 10),
                 bg='#16213e', fg='#888').pack()

        leak_frame = tk.Frame(top_frame, bg='#16213e')
        leak_frame.pack(side=tk.LEFT, padx=30, pady=10)
        self.leak_label = tk.Label(leak_frame, text="0.12", font=('Arial', 36, 'bold'),
                                   bg='#16213e', fg='#e94560')
        self.leak_label.pack()
        tk.Label(leak_frame, text="Ток утечки (мА)", font=('Arial', 10),
                 bg='#16213e', fg='#888').pack()

        alarm_frame = tk.Frame(top_frame, bg='#16213e')
        alarm_frame.pack(side=tk.RIGHT, padx=30, pady=10)
        self.alarm_label = tk.Label(alarm_frame, text="НОРМА", font=('Arial', 20, 'bold'),
                                    bg='#2ecc71', fg='white', width=12)
        self.alarm_label.pack()

        wear_frame = tk.Frame(top_frame, bg='#16213e')
        wear_frame.pack(side=tk.RIGHT, padx=30, pady=10)
        self.wear_label = tk.Label(wear_frame, text="Износ: 0%", font=('Arial', 12),
                                   bg='#16213e', fg='#888')
        self.wear_label.pack()

        # Вкладки
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # ==================== ВКЛАДКА 1 ====================
        self.tab_control = tk.Frame(self.notebook, bg='#0f3460')
        self.notebook.add(self.tab_control, text="Управление и графики")

        left_frame = tk.Frame(self.tab_control, bg='#0f3460', width=400)
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)

        # Схема бака
        self.canvas = tk.Canvas(left_frame, width=350, height=250, bg='#1a1a2e', highlightthickness=0)
        self.canvas.pack(pady=10)
        self.canvas.create_rectangle(50, 30, 300, 220, outline='#e94560', width=3, fill='#0f3460')
        self.canvas.create_text(175, 15, text="РЕАКТОР", fill='#e94560', font=('Arial', 10))
        self.water_level = self.canvas.create_rectangle(52, 218, 298, 218, fill='#3498db', outline='')
        self.canvas.create_rectangle(320, 50, 335, 200, outline='#888', width=2)
        self.thermometer_fill = self.canvas.create_rectangle(322, 198, 333, 198, fill='#e94560', outline='')

        # Управление
        control_frame = tk.LabelFrame(left_frame, text="Управление процессом",
                                      font=('Arial', 12, 'bold'), bg='#0f3460', fg='white')
        control_frame.pack(fill=tk.X, pady=10)

        tk.Label(control_frame, text="Мощность нагрева:", bg='#0f3460', fg='white').grid(row=0, column=0, padx=10,
                                                                                         pady=5, sticky='w')
        self.heating_slider = tk.Scale(control_frame, from_=0, to_=100, orient=tk.HORIZONTAL,
                                       length=250, command=self.set_heating_power, bg='#0f3460', fg='white')
        self.heating_slider.grid(row=0, column=1, padx=10)
        self.heating_val = tk.Label(control_frame, text="0%", bg='#0f3460', fg='#e94560')
        self.heating_val.grid(row=0, column=2)

        tk.Label(control_frame, text="Мощность охлаждения:", bg='#0f3460', fg='white').grid(row=1, column=0, padx=10,
                                                                                            pady=5, sticky='w')
        self.cooling_slider = tk.Scale(control_frame, from_=0, to_=100, orient=tk.HORIZONTAL,
                                       length=250, command=self.set_cooling_power, bg='#0f3460', fg='white')
        self.cooling_slider.grid(row=1, column=1, padx=10)
        self.cooling_val = tk.Label(control_frame, text="0%", bg='#0f3460', fg='#3498db')
        self.cooling_val.grid(row=1, column=2)

        self.btn_reset = tk.Button(control_frame, text="СБРОС АВАРИИ", command=self.reset_alarm,
                                   bg='#2ecc71', fg='white', font=('Arial', 12, 'bold'), height=2)
        self.btn_reset.grid(row=2, column=0, columnspan=3, pady=15, sticky='we', padx=20)

        # Теплофизика
        loss_frame = tk.LabelFrame(left_frame, text="Теплофизика", font=('Arial', 10, 'bold'),
                                   bg='#0f3460', fg='white')
        loss_frame.pack(fill=tk.X, pady=10)
        self.loss_label = tk.Label(loss_frame, text="Теплопотери: 0.0 °C/сек", bg='#0f3460', fg='#888')
        self.loss_label.pack(pady=5)
        self.ambient_label = tk.Label(loss_frame, text=f"Окружающая среда: {self.ambient_temp}°C",
                                      bg='#0f3460', fg='#888')
        self.ambient_label.pack(pady=5)

        # Графики
        right_frame = tk.Frame(self.tab_control, bg='#0f3460')
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        self.fig = plt.Figure(figsize=(8, 7), facecolor='#0f3460')
        self.ax1 = self.fig.add_subplot(211)
        self.ax2 = self.fig.add_subplot(212)
        self.ax1.set_facecolor('#1a1a2e')
        self.ax2.set_facecolor('#1a1a2e')
        self.canvas_plot = FigureCanvasTkAgg(self.fig, master=right_frame)
        self.canvas_plot.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        # ==================== ВКЛАДКА 2 ====================
        self.tab_log = tk.Frame(self.notebook, bg='#0f3460')
        self.notebook.add(self.tab_log, text="Журнал аварий")

        log_frame = tk.Frame(self.tab_log, bg='#0f3460')
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.log_text = tk.Text(log_frame, height=25, font=('Courier', 10),
                                bg='#1a1a2e', fg='#00ff00', insertbackground='white')
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = tk.Scrollbar(log_frame, command=self.log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)

        btn_log_frame = tk.Frame(self.tab_log, bg='#0f3460')
        btn_log_frame.pack(fill=tk.X, padx=10, pady=5)

        self.btn_clear = tk.Button(btn_log_frame, text="Очистить журнал", command=self.clear_log,
                                   bg='#e74c3c', fg='white')
        self.btn_clear.pack(side=tk.LEFT, padx=5)

        self.btn_excel = tk.Button(btn_log_frame, text="Сохранить в Excel", command=self.save_to_excel,
                                   bg='#27ae60', fg='white')
        self.btn_excel.pack(side=tk.LEFT, padx=5)

        self.btn_csv = tk.Button(btn_log_frame, text="Сохранить в CSV", command=self.save_to_csv,
                                 bg='#3498db', fg='white')
        self.btn_csv.pack(side=tk.LEFT, padx=5)

        # ==================== ВКЛАДКА 3 ====================
        self.tab_settings = tk.Frame(self.notebook, bg='#0f3460')
        self.notebook.add(self.tab_settings, text="Настройки")

        settings_frame = tk.LabelFrame(self.tab_settings, text="Пороги срабатывания",
                                       font=('Arial', 12, 'bold'), bg='#0f3460', fg='white')
        settings_frame.pack(padx=20, pady=20, fill=tk.X)

        tk.Label(settings_frame, text="Порог температуры (°C):", bg='#0f3460', fg='white').grid(row=0, column=0,
                                                                                                padx=10, pady=10)
        self.temp_limit_var = tk.DoubleVar(value=self.temp_limit)
        self.temp_limit_scale = tk.Scale(settings_frame, from_=50, to_=120, orient=tk.HORIZONTAL,
                                         variable=self.temp_limit_var, length=300, command=self.update_temp_limit,
                                         bg='#0f3460', fg='white')
        self.temp_limit_scale.grid(row=0, column=1, padx=10)

        tk.Label(settings_frame, text="Порог тока утечки (мА):", bg='#0f3460', fg='white').grid(row=1, column=0,
                                                                                                padx=10, pady=10)
        self.leak_limit_var = tk.DoubleVar(value=self.leak_limit)
        self.leak_limit_scale = tk.Scale(settings_frame, from_=0.5, to_=3.0, resolution=0.05, orient=tk.HORIZONTAL,
                                         variable=self.leak_limit_var, length=300, command=self.update_leak_limit,
                                         bg='#0f3460', fg='white')
        self.leak_limit_scale.grid(row=1, column=1, padx=10)

        env_frame = tk.LabelFrame(self.tab_settings, text="Параметры среды",
                                  font=('Arial', 12, 'bold'), bg='#0f3460', fg='white')
        env_frame.pack(padx=20, pady=10, fill=tk.X)

        tk.Label(env_frame, text="Температура окружающей среды (°C):", bg='#0f3460', fg='white').grid(row=0, column=0,
                                                                                                      padx=10, pady=10)
        self.ambient_var = tk.DoubleVar(value=self.ambient_temp)
        self.ambient_scale = tk.Scale(env_frame, from_=-30, to_=40, orient=tk.HORIZONTAL,
                                      variable=self.ambient_var, length=300, command=self.update_ambient,
                                      bg='#0f3460', fg='white')
        self.ambient_scale.grid(row=0, column=1, padx=10)

        self.refresh_log_display()

    def set_heating_power(self, val):
        self.heating_power = int(val)
        self.heating_val.config(text=f"{self.heating_power}%")

    def set_cooling_power(self, val):
        self.cooling_power = int(val)
        self.cooling_val.config(text=f"{self.cooling_power}%")

    def update_temp_limit(self, val):
        self.temp_limit = float(val)

    def update_leak_limit(self, val):
        self.leak_limit = float(val)

    def update_ambient(self, val):
        self.ambient_temp = float(val)
        self.ambient_label.config(text=f"Окружающая среда: {self.ambient_temp}°C")

    def simulation_loop(self):
        last_time = time.time()
        while self.running:
            current_time = time.time()
            dt = min(current_time - last_time, 0.5)
            last_time = current_time

            heating_effect = self.heating_power / 100.0 * self.heating_efficiency
            cooling_effect = self.cooling_power / 100.0 * self.cooling_efficiency
            temp_diff = self.temperature - self.ambient_temp
            heat_loss = self.heat_loss_coeff * temp_diff

            dT = (heating_effect - cooling_effect - heat_loss) * dt
            if self.alarm:
                dT = (-cooling_effect - heat_loss) * dt

            self.temperature += dT
            if self.temperature > 150:
                self.temperature = 150
            if self.temperature < -20:
                self.temperature = -20

            # Ток утечки
            if self.temperature > 60:
                temp_factor = 0.01 * (self.temperature - 60) ** 1.5
            else:
                temp_factor = 0.002 * (self.temperature - 20)
            noise = random.uniform(-0.03, 0.03)
            wear_factor = self.isolation_wear / 100.0 * 0.5
            self.leakage_current = 0.05 + temp_factor + noise + wear_factor
            if self.leakage_current < 0:
                self.leakage_current = 0
            if self.leakage_current > 5.0:
                self.leakage_current = 5.0

            # Износ
            self.total_operating_hours += dt / 3600.0
            if self.total_operating_hours > 1000:
                self.isolation_wear += 0.0001 * dt
                if self.isolation_wear > 60:
                    self.isolation_wear = 60

            # Проверка аварий
            temp_alarm = self.temperature >= self.temp_limit
            leak_alarm = self.leakage_current >= self.leak_limit

            if (temp_alarm or leak_alarm) and not self.alarm:
                self.alarm = True
                if temp_alarm and leak_alarm:
                    self.alarm_type = "both"
                    self.alarm_stats["both"] += 1
                    alarm_msg = f"КРИТИЧЕСКАЯ АВАРИЯ: T={self.temperature:.1f}°C, L={self.leakage_current:.2f}мА"
                    self.isolation_wear += 5
                    if self.isolation_wear > 100:
                        self.isolation_wear = 100
                elif temp_alarm:
                    self.alarm_type = "temp"
                    self.alarm_stats["temp"] += 1
                    alarm_msg = f"АВАРИЯ ПО ТЕМПЕРАТУРЕ: T={self.temperature:.1f}°C (порог {self.temp_limit}°C)"
                else:
                    self.alarm_type = "leak"
                    self.alarm_stats["leak"] += 1
                    alarm_msg = f"АВАРИЯ ПО ТОКУ УТЕЧКИ: L={self.leakage_current:.2f}мА (порог {self.leak_limit}мА)"
                self.log_alarm(alarm_msg)

            self.temp_history.append(self.temperature)
            self.leak_history.append(self.leakage_current)
            if len(self.temp_history) > 200:
                self.temp_history.pop(0)
                self.leak_history.pop(0)

            time.sleep(0.2)

    def update_ui_loop(self):
        self.start_time = time.time()  # запоминаем время запуска

        def update():
            if not self.running:
                return
            self.temp_label.config(text=f"{self.temperature:.1f}")
            self.leak_label.config(text=f"{self.leakage_current:.2f}")
            self.wear_label.config(text=f"Износ: {self.isolation_wear:.1f}%")

            if self.temperature > self.temp_limit:
                self.temp_label.config(fg='#ff0000')
            elif self.temperature > self.temp_limit * 0.7:
                self.temp_label.config(fg='#ff8800')
            else:
                self.temp_label.config(fg='#00ff00')

            level_percent = min(100, max(0, (self.temperature + 20) / 170 * 100))
            level_height = (level_percent / 100) * 190
            self.canvas.coords(self.water_level, 52, 218 - level_height, 298, 218)

            if self.temperature > self.temp_limit:
                water_color = '#ff0000'
            elif self.temperature > 60:
                water_color = '#ff6600'
            elif self.temperature > 30:
                water_color = '#ffcc00'
            else:
                water_color = '#3498db'
            self.canvas.itemconfig(self.water_level, fill=water_color)

            therm_height = (self.temperature + 20) / 170 * 150
            therm_height = max(0, min(150, therm_height))
            self.canvas.coords(self.thermometer_fill, 322, 198 - therm_height, 333, 198)

            if self.alarm:
                self.alarm_label.config(text="АВАРИЯ!", bg='#ff0000')
                self.btn_reset.config(bg='#ffff00', fg='#000000')
            else:
                self.alarm_label.config(text="НОРМА", bg='#2ecc71')
                self.btn_reset.config(bg='#2ecc71', fg='#ffffff')

            temp_diff = self.temperature - self.ambient_temp
            heat_loss = self.heat_loss_coeff * temp_diff
            self.loss_label.config(text=f"Теплопотери: {heat_loss:.2f} °C/сек")

            # ========== ГРАФИКИ С НОРМАЛЬНОЙ ШКАЛОЙ ВРЕМЕНИ ==========
            # Шкала времени: от 0 до текущего времени в секундах
            current_time = time.time() - self.start_time
            time_step = 0.2  # шаг между точками
            time_axis = [current_time - (len(self.temp_history) - i) * time_step for i in range(len(self.temp_history))]

            self.ax1.clear()
            self.ax1.plot(time_axis, self.temp_history, '#e94560', linewidth=2)
            self.ax1.axhline(y=self.temp_limit, color='#ff0000', linestyle='--', linewidth=1,
                             label=f'Порог {self.temp_limit}°C')
            self.ax1.set_ylabel('Температура (°C)', color='white')
            self.ax1.set_xlabel('Время (секунды)', color='white')
            self.ax1.legend(loc='upper left', facecolor='#1a1a2e', labelcolor='white')
            self.ax1.grid(True, alpha=0.2)
            self.ax1.set_ylim(-20, 150)
            self.ax1.tick_params(colors='white')
            self.ax1.set_facecolor('#1a1a2e')
            self.ax1.set_title('Температура теплоносителя', color='white')

            self.ax2.clear()
            self.ax2.plot(time_axis, self.leak_history, '#3498db', linewidth=2)
            self.ax2.axhline(y=self.leak_limit, color='#ff0000', linestyle='--', linewidth=1,
                             label=f'Порог {self.leak_limit}мА')
            self.ax2.set_ylabel('Ток утечки (мА)', color='white')
            self.ax2.set_xlabel('Время (секунды)', color='white')
            self.ax2.legend(loc='upper left', facecolor='#1a1a2e', labelcolor='white')
            self.ax2.grid(True, alpha=0.2)
            self.ax2.set_ylim(0, 5)
            self.ax2.tick_params(colors='white')
            self.ax2.set_facecolor('#1a1a2e')
            self.ax2.set_title('Ток утечки изоляции', color='white')

            self.fig.tight_layout()
            self.canvas_plot.draw()
            self.root.after(100, update)

        update()

    def log_alarm(self, message):
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.alarms.append({
            "time": timestamp,
            "message": message,
            "type": self.alarm_type,
            "temperature": self.temperature,
            "leakage": self.leakage_current
        })
        self.save_log()
        self.refresh_log_display()

    def load_log(self):
        if os.path.exists(self.log_file):
            try:
                with open(self.log_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    self.alarms = data.get("alarms", [])
                    self.alarm_stats = data.get("stats", {"temp": 0, "leak": 0, "both": 0, "resets": 0})
                    self.isolation_wear = data.get("wear", 0)
                    self.total_operating_hours = data.get("hours", 0)
            except:
                pass

    def save_log(self):
        with open(self.log_file, 'w', encoding='utf-8') as f:
            json.dump({
                "alarms": self.alarms,
                "stats": self.alarm_stats,
                "wear": self.isolation_wear,
                "hours": self.total_operating_hours
            }, f, ensure_ascii=False, indent=2)

    def refresh_log_display(self):
        self.log_text.delete(1.0, tk.END)
        if not self.alarms:
            self.log_text.insert(tk.END, "Журнал аварий пуст.\n")
        else:
            for alarm in reversed(self.alarms[-100:]):
                msg = alarm["message"]
                if "КРИТИЧЕСКАЯ" in msg:
                    self.log_text.insert(tk.END, f"{alarm['time']} - {msg}\n", "critical")
                elif "ТЕМПЕРАТУРЕ" in msg:
                    self.log_text.insert(tk.END, f"{alarm['time']} - {msg}\n", "temp")
                elif "ТОКУ" in msg:
                    self.log_text.insert(tk.END, f"{alarm['time']} - {msg}\n", "leak")
                else:
                    self.log_text.insert(tk.END, f"{alarm['time']} - {msg}\n", "reset")
                self.log_text.insert(tk.END, "-" * 70 + "\n")
        self.log_text.tag_config("critical", foreground="#ff0000", font=('Courier', 10, 'bold'))
        self.log_text.tag_config("temp", foreground="#ff8800")
        self.log_text.tag_config("leak", foreground="#ff00ff")
        self.log_text.tag_config("reset", foreground="#00ff00")

    def clear_log(self):
        if messagebox.askyesno("Подтверждение", "Очистить весь журнал аварий?"):
            self.alarms = []
            self.alarm_stats = {"temp": 0, "leak": 0, "both": 0, "resets": 0}
            self.save_log()
            self.refresh_log_display()

    def reset_alarm(self):
        if self.alarm:
            self.alarm = False
            self.alarm_type = None
            self.alarm_stats["resets"] += 1
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.alarms.append({
                "time": timestamp,
                "message": "Авария сброшена оператором",
                "type": "reset",
                "temperature": self.temperature,
                "leakage": self.leakage_current
            })
            self.save_log()
            self.refresh_log_display()
            messagebox.showinfo("Сброс аварии", "Авария сброшена. Система продолжает работу.")

    def save_to_excel(self):
        if not self.alarms:
            messagebox.showwarning("Нет данных", "Журнал аварий пуст.")
            return
        filename = f"alarm_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Аварии"
        headers = ["№", "Дата и время", "Тип аварии", "Температура (°C)", "Ток утечки (мА)", "Сообщение"]
        for col, header in enumerate(headers, 1):
            cell = ws1.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="E94560", end_color="E94560", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        for i, alarm in enumerate(self.alarms, 1):
            ws1.cell(row=i + 1, column=1, value=i)
            ws1.cell(row=i + 1, column=2, value=alarm["time"])
            ws1.cell(row=i + 1, column=3, value=alarm["type"])
            ws1.cell(row=i + 1, column=4, value=round(alarm.get("temperature", 0), 1))
            ws1.cell(row=i + 1, column=5, value=round(alarm.get("leakage", 0), 2))
            ws1.cell(row=i + 1, column=6, value=alarm["message"])
        ws2 = wb.create_sheet("Статистика")
        stats_data = [["Показатель", "Значение"], ["Всего аварий", len(self.alarms)],
                      ["Аварий по температуре", self.alarm_stats["temp"]],
                      ["Аварий по току утечки", self.alarm_stats["leak"]],
                      ["Критических аварий", self.alarm_stats["both"]],
                      ["Сбросов аварий", self.alarm_stats["resets"]],
                      ["Износ изоляции", f"{self.isolation_wear:.1f}%"],
                      ["Наработка (часов)", f"{self.total_operating_hours:.1f}"]]
        for row, data in enumerate(stats_data, 1):
            for col, val in enumerate(data, 1):
                ws2.cell(row=row, column=col, value=val)
        ws3 = wb.create_sheet("Параметры системы")
        params_data = [["Параметр", "Значение"], ["Дата отчёта", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
                       ["Порог температуры", f"{self.temp_limit} °C"], ["Порог тока утечки", f"{self.leak_limit} мА"],
                       ["Температура окружающей среды", f"{self.ambient_temp} °C"],
                       ["Коэффициент теплопотерь", self.heat_loss_coeff],
                       ["Эффективность нагрева", f"{self.heating_efficiency} °C/сек"],
                       ["Эффективность охлаждения", f"{self.cooling_efficiency} °C/сек"]]
        for row, data in enumerate(params_data, 1):
            for col, val in enumerate(data, 1):
                ws3.cell(row=row, column=col, value=val)
        wb.save(filename)
        messagebox.showinfo("Сохранено", f"Отчёт сохранён в {filename}")

    def save_to_csv(self):
        if not self.alarms:
            messagebox.showwarning("Нет данных", "Журнал аварий пуст.")
            return
        filename = f"alarm_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        with open(filename, 'w', encoding='utf-8') as f:
            f.write("№;Дата и время;Тип аварии;Температура (°C);Ток утечки (мА);Сообщение\n")
            for i, alarm in enumerate(self.alarms, 1):
                f.write(
                    f"{i};{alarm['time']};{alarm['type']};{alarm.get('temperature', 0):.1f};{alarm.get('leakage', 0):.2f};{alarm['message']}\n")
        messagebox.showinfo("Сохранено", f"CSV сохранён в {filename}")

    def on_closing(self):
        self.running = False
        self.save_log()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = IndustrialMonitor(root)
    root.mainloop()
