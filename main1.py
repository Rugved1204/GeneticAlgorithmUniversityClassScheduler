from datetime import datetime, timedelta
from openpyxl import Workbook

class Subject:
    def _init_(self, name, teachers):
        self.name = name
        self.teachers = teachers

class Teacher:
    def _init_(self, name):
        self.name = name
        self.subjects = []

class Break:
    def _init_(self, duration):
        self.duration = duration

class TimeSlot:
    def _init_(self, start, end):
        self.start = start
        self.end = end

class Schedule:
    def _init_(self):
        self.time_slots = []
        self.breaks = []
        self.allocations = {}

    def add_time_slot(self, start, end):
        self.time_slots.append(TimeSlot(start, end))

    def add_break(self, duration):
        self.breaks.append(Break(duration))

    def add_allocation(self, subject, teacher, time_slot):
        if subject.name not in self.allocations:
            self.allocations[subject.name] = []
        self.allocations[subject.name].append((teacher, time_slot))

def create_teachers(num_teachers):
    teachers = []
    for i in range(num_teachers):
        name = input(f"Enter Teacher {i + 1} Name: ")
        teachers.append(Teacher(name))
    return teachers

def create_subjects(num_subjects, teachers):
    subjects = []
    for i in range(num_subjects):
        name = input(f"Enter Subject {i + 1} Name: ")
        num_teachers = int(input(f"Enter the number of teachers for {name}: "))
        teachers_for_subject = []
        for j in range(num_teachers):
            teacher_index = int(input(f"Enter Teacher {j + 1} Index for {name}: ")) - 1
            teachers_for_subject.append(teachers[teacher_index])
        subjects.append(Subject(name, teachers_for_subject))
    return subjects

def create_breaks(num_breaks):
    breaks = []
    for i in range(num_breaks):
        duration = int(input(f"Enter Break {i + 1} Duration (in minutes): "))
        breaks.append(Break(timedelta(minutes=duration)))
    return breaks

def create_time_slots(num_time_slots):
    time_slots = []
    for i in range(num_time_slots):
        start = datetime.now().replace(hour=9, minute=0, second=0) + timedelta(minutes=i * 60)
        end = start + timedelta(minutes=60)
        time_slots.append(TimeSlot(start, end))
    return time_slots

def main():
    num_teachers = int(input("Enter the number of teachers: "))
    teachers = create_teachers(num_teachers)
    print("Number of teachers:", num_teachers)

    num_subjects = int(input("Enter the number of subjects: "))
    subjects = create_subjects(num_subjects, teachers)
    print("Number of subjects:", num_subjects)

    num_time_slots = int(input("Enter the number of time slots: "))
    time_slots = create_time_slots(num_time_slots)
    print("Number of time slots:", num_time_slots)

    num_breaks = int(input("Enter the number of breaks: "))
    breaks = create_breaks(num_breaks)
    print("Number of breaks:", num_breaks)

    schedule = Schedule()

    # Add time slots
    for time_slot in time_slots:
        schedule.add_time_slot(time_slot.start, time_slot.end)

    # Add breaks
    for break_ in breaks:
        schedule.add_break(break_.duration)

    # Add allocations
    for subject in subjects:
        for teacher in subject.teachers:
            time_slot_index = int(input(f"Enter Time Slot Index for {subject.name} and {teacher.name}: ")) - 1
            schedule.add_allocation(subject, teacher, schedule.time_slots[time_slot_index])

    generate_excel(schedule)

def generate_excel(schedule):
    wb = Workbook()
    ws = wb.active

    # Headers
    ws.append(["Time Slot", "Subject", "Teacher"])

    # Time Slots
    for i, time_slot in enumerate(schedule.time_slots):
        ws.cell(row=i+2, column=1, value=f"{time_slot.start.strftime('%H:%M')} - {time_slot.end.strftime('%H:%M')}")

    # Allocations
    for subject, allocations in schedule.allocations.items():
        for teacher, time_slot in allocations:
            row = schedule.time_slots.index(time_slot) + 2
            ws.cell(row=row, column=2, value=subject)
            ws.cell(row=row, column=3, value=teacher.name)

    # Save the workbook
    wb.save("timetable.xlsx")
    print("Timetable generated successfully!")

if __name__ == "_main_":
    main()