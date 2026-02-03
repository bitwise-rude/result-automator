# Written by Meyan, thanks to Claude for helping me out :)

from openpyxl import load_workbook
import os
import random

# Quotes
EDUCATIONAL_QUOTES = [
    "Education is the most powerful weapon which you can use to change the world.",
    "The beautiful thing about learning is that no one can take it away from you.",
    "Live as if you were to die tomorrow. Learn as if you were to live forever.",
    "Education is not preparation for life; education is life itself.",
    "The more that you read, the more things you will know.",
    "An investment in knowledge pays the best interest.",
    "Learning is a treasure that will follow its owner everywhere.",
    "The expert in anything was once a beginner.",
    "Education is the passport to the future.",
    "Success is the sum of small efforts repeated day in and day out.",
    "The only way to do great work is to love what you do.",
    "Believe you can and you're halfway there.",
    "It always seems impossible until it's done.",
    "Don't watch the clock; do what it does. Keep going.",
    "The future belongs to those who believe in the beauty of their dreams.",
    "What we learn with pleasure we never forget.",
    "Knowledge is power. Information is liberating.",
    "The roots of education are bitter, but the fruit is sweet.",
    "A person who never made a mistake never tried anything new.",
    "Strive for progress, not perfection.",
    "The capacity to learn is a gift; the ability to learn is a skill; the willingness to learn is a choice.",
    "Learning never exhausts the mind.",
    "Education is the key to unlocking the world, a passport to freedom.",
    "The mind is not a vessel to be filled, but a fire to be kindled.",
    "Tell me and I forget. Teach me and I remember. Involve me and I learn.",
    "The only person who is educated is the one who has learned how to learn and change.",
    "Develop a passion for learning. If you do, you will never cease to grow.",
    "Education is what remains after one has forgotten what one has learned in school.",
    "The function of education is to teach one to think intensively and to think critically.",
    "Intelligence plus character—that is the goal of true education.",
    "You don't have to be great to start, but you have to start to be great.",
    "Success is not final, failure is not fatal: it is the courage to continue that counts.",
    "The secret of getting ahead is getting started.",
    "Don't let what you cannot do interfere with what you can do.",
    "Quality is not an act, it is a habit.",
    "The best time to plant a tree was 20 years ago. The second best time is now.",
    "Your attitude, not your aptitude, will determine your altitude.",
    "It does not matter how slowly you go as long as you do not stop.",
    "The harder you work for something, the greater you'll feel when you achieve it.",
    "Dream bigger. Do bigger.",
    "Great things never come from comfort zones.",
    "If you can dream it, you can do it.",
    "Don't stop when you're tired. Stop when you're done.",
    "Wake up with determination. Go to bed with satisfaction.",
    "Do something today that your future self will thank you for.",
    "Little things make big days.",
    "It's going to be hard, but hard does not mean impossible.",
    "Don't wait for opportunity. Create it.",
    "Sometimes we're tested not to show our weaknesses, but to discover our strengths.",
    "The key to success is to focus on goals, not obstacles.",
    "Dream it. Wish it. Do it.",
    "Success doesn't just find you. You have to go out and get it.",
    "The struggle you're in today is developing the strength you need for tomorrow.",
    "Don't be pushed around by the fears in your mind. Be led by the dreams in your heart.",
    "Push yourself, because no one else is going to do it for you.",
    "Great things never came from comfort zones.",
    "Dream it. Believe it. Build it.",
    "You are capable of amazing things.",
    "Learning is not attained by chance, it must be sought for with ardor and diligence.",
    "The expert in anything was once a beginner.",
    "Study while others are sleeping; work while others are loafing.",
    "The difference between ordinary and extraordinary is that little extra.",
    "Persistence is the twin sister of excellence.",
    "Education is the movement from darkness to light.",
    "Knowledge will bring you the opportunity to make a difference.",
    "The beautiful thing about learning is nobody can take it away from you.",
    "Success is no accident. It is hard work, perseverance, learning, studying, sacrifice.",
    "Education breeds confidence. Confidence breeds hope. Hope breeds peace.",
    "You learn something every day if you pay attention.",
    "The only limit to our realization of tomorrow will be our doubts of today.",
    "A journey of a thousand miles begins with a single step.",
    "The expert in everything was once a beginner.",
    "Believe in yourself and all that you are.",
    "Every accomplishment starts with the decision to try.",
    "Your limitation—it's only your imagination.",
    "Push yourself, because no one else is going to do it for you.",
    "Sometimes later becomes never. Do it now.",
    "Don't be afraid to give up the good to go for the great.",
    "I find that the harder I work, the more luck I seem to have.",
    "Success is walking from failure to failure with no loss of enthusiasm.",
    "A diamond is merely a lump of coal that did well under pressure.",
    "When you feel like quitting, think about why you started.",
    "Challenges are what make life interesting. Overcoming them is what makes life meaningful.",
    "Fall seven times and stand up eight.",
    "Opportunities don't happen, you create them.",
    "I never dreamed about success, I worked for it.",
    "The road to success and the road to failure are almost exactly the same.",
    "Success is getting what you want, happiness is wanting what you get.",
    "Don't wish it were easier. Wish you were better.",
    "You are never too old to set another goal or to dream a new dream.",
    "To be a champion, I think you have to see the big picture.",
    "What seems impossible today will one day become your warm-up.",
    "Whether you think you can or think you can't, you're right.",
    "I am not a product of my circumstances. I am a product of my decisions.",
    "Every strike brings me closer to the next home run.",
    "The only impossible journey is the one you never begin.",
    "Everything you've ever wanted is on the other side of fear.",
    "It's not whether you get knocked down, it's whether you get up.",
    "We may encounter many defeats but we must not be defeated.",
    "Knowing is not enough; we must apply. Willing is not enough; we must do.",
    "Imagine your life is perfect in every respect; what would it look like?",
    "We generate fears while we sit. We overcome them by action.",
    "Whether you think you can or think you can't, you're right.",
    "Security is mostly a superstition. Life is either a daring adventure or nothing.",
    "The man who has confidence in himself gains the confidence of others.",
    "The only way of finding the limits of the possible is by going beyond them.",
    "Don't let yesterday take up too much of today.",
    "You learn more from failure than from success. Don't let it stop you.",
    "If you are working on something that you really care about, you don't have to be pushed.",
    "It's not about perfect. It's about effort.",
    "Successful and unsuccessful people do not vary greatly in their abilities.",
    "The difference between who you are and who you want to be is what you do.",
    "Don't let the fear of losing be greater than the excitement of winning.",
    "You didn't come this far to only come this far.",
    "You are braver than you believe, stronger than you seem, and smarter than you think.",
    "The only way to achieve the impossible is to believe it is possible.",
    "In the middle of every difficulty lies opportunity.",
    "If you're going through hell, keep going.",
    "What you do today can improve all your tomorrows.",
    "Be so good they can't ignore you.",
    "The man who moves a mountain begins by carrying away small stones.",
    "Action is the foundational key to all success.",
    "Either you run the day or the day runs you.",
    "You don't need to be better than anyone else, you just need to be better than you used to be.",
    "An obstacle is often a stepping stone.",
    "Without hard work, nothing grows but weeds.",
    "Don't count the days, make the days count.",
    "If you want to achieve greatness, stop asking for permission.",
    "A goal without a plan is just a wish.",
    "Today's accomplishments were yesterday's impossibilities.",
    "The difference between try and triumph is just a little umph!",
    "Motivation is what gets you started. Habit is what keeps you going.",
    "Things work out best for those who make the best of how things work out.",
    "To know how much there is to know is the beginning of learning to live.",
    "Reading is to the mind what exercise is to the body.",
    "The more I read, the more I acquire, the more certain I am that I know nothing.",
    "A room without books is like a body without a soul.",
    "There is no friend as loyal as a book.",
    "Books are a uniquely portable magic.",
    "Reading is a discount ticket to everywhere.",
    "Today a reader, tomorrow a leader.",
    "The reading of all good books is like a conversation with the finest minds.",
    "I do believe something very magical can happen when you read a good book.",
    "A book is a dream that you hold in your hand.",
    "Books are the plane, and the train, and the road. They are the destination, and the journey.",
    "Reading gives us someplace to go when we have to stay where we are.",
    "If you don't like to read, you haven't found the right book.",
    "You can never get a cup of tea large enough or a book long enough to suit me.",
    "Once you learn to read, you will be forever free.",
    "The person who reads too much and uses his brain too little will fall into lazy habits.",
    "If we encounter a man of rare intellect, we should ask him what books he reads.",
    "A good education is a foundation for a better future.",
    "Think before you speak. Read before you think.",
    "Books are mirrors: you only see in them what you already have inside you.",
    "There is more treasure in books than in all the pirate's loot on Treasure Island.",
    "Education is not the filling of a pail, but the lighting of a fire.",
    "Children are made readers on the laps of their parents.",
    "Never trust anyone who has not brought a book with them.",
    "A book is a garden, an orchard, a storehouse, a party, a mentor, a teacher, a guidepost.",
    "One glance at a book and you hear the voice of another person, perhaps dead for 1,000 years.",
    "Show me a family of readers, and I will show you the people who move the world.",
    "The more that you learn, the more places you'll go.",
    "Education is learning what you didn't even know you didn't know.",
    "The highest activity a human being can attain is learning for understanding.",
    "Wisdom is not a product of schooling but of the lifelong attempt to acquire it.",
    "Change is the end result of all true learning.",
    "Anyone who stops learning is old, whether at twenty or eighty.",
    "The purpose of learning is growth, and our minds, unlike our bodies, can continue growing.",
    "Learning is a gift. Even when pain is your teacher.",
    "True education does not consist merely in the acquiring of a few facts of science.",
    "The whole purpose of education is to turn mirrors into windows.",
    "Education's purpose is to replace an empty mind with an open one.",
    "No one is dumb who is curious. The people who don't ask questions remain clueless.",
    "A well-educated mind will always have more questions than answers.",
    "Study hard what interests you the most in the most undisciplined, irreverent way possible.",
    "If you think education is expensive, try ignorance.",
    "Formal education will make you a living; self-education will make you a fortune.",
    "The best teachers are those who show you where to look but don't tell you what to see.",
    "A teacher affects eternity; he can never tell where his influence stops.",
    "Teaching is the one profession that creates all other professions.",
    "The art of teaching is the art of assisting discovery.",
    "To teach is to learn twice over.",
    "Teachers plant seeds of knowledge that grow forever.",
    "The mediocre teacher tells. The good teacher explains. The superior teacher demonstrates.",
    "Teachers open the door, but you must enter by yourself.",
    "One book, one pen, one child, and one teacher can change the world.",
    "The influence of a good teacher can never be erased.",
    "A good teacher can inspire hope, ignite the imagination, and instill a love of learning.",
    "Good teachers know how to bring out the best in students.",
    "What the teacher is, is more important than what he teaches.",
    "The task of the modern educator is not to cut down jungles, but to irrigate deserts.",
    "Knowledge is like a garden: if it is not cultivated, it cannot be harvested.",
    "You cannot open a book without learning something.",
    "The only thing that interferes with my learning is my education.",
    "I am still learning.",
    "Learn everything you can, anytime you can, from anyone you can.",
    "The beautiful thing about learning is that it is never too late to start.",
    "Mistakes are proof that you are trying.",
    "Don't be embarrassed by your failures, learn from them and start again.",
]

# =========================================================
# FILES
# =========================================================

classes_to_work = [[5,"Asmita Magar", "9818550680"],
                    [6, "Bhawani Acharya", "986-1337601"],                    
                   [7, "Hari Prasad Siwakoti", "981-7961882"],
                   [8, "Tek Bahadur Limbu", "980-1931202"],
                   [3, "Aayuska Khewa", "970-0911497"],
                   [2, "Deepa Acharya", "982-6947115"],
                   [1, "Tej Maya Poudel", "981-4992955"],
                   [10, "Meghanath Adhikari", "9745465241"],
                   [9, "Manohar Rajbanshi", "9824955348"],
                   ["Nursery", "Binita Gahatraj", "981-7926326"],
                   ["LKG", "Rabita Khewa", "970-5559616"],
                   ]

nn = 6

ledger_file = f"excel_files/class{classes_to_work[nn][0]}.xlsx"
template_file = "template.xlsx"
output_dir = f"output/class{classes_to_work[nn][0]}"
os.makedirs(output_dir, exist_ok=True)

# =========================================================
# USER INPUT
# =========================================================
# class_name = input("Class name (e.g. Class 5): ")
# class_no = int(input("Class number (e.g. 5): "))
# teacher_name = input("Class teacher name: ")
# teacher_phone = input("Class teacher phone: ")
# theory_pass_percent = float(input("Theory pass percentage (e.g. 40): "))
# order = input("Symbol order (asc / desc): ").lower()

class_name = f"Class {classes_to_work[nn][0]}"
class_no = classes_to_work[nn][0]  if type(classes_to_work[nn][0]) == int else None
teacher_name  = classes_to_work[nn][1]
teacher_phone = classes_to_work[nn][2]
theory_pass_percent = 35
order = "asc"

# =========================================================
# CONSTANTS
# =========================================================
SCHOOL_CODE = "056"
FM_ROW = 2
DATA_START = 4

# =========================================================
# GRADE SYSTEM
# =========================================================
def gpa_to_grade(gpa):
    if gpa >= 3.6: return "A+"
    if gpa >= 3.2: return "A"
    if gpa >= 2.8: return "B+"
    if gpa >= 2.4: return "B"
    if gpa >= 2.0: return "C+"
    if gpa >= 1.6: return "C"
    return "D"

grade_to_gpa = {
    "A+": 4.0, "A": 3.6, "B+": 3.2,
    "B": 2.8, "C+": 2.4, "C": 2.0, "D": 0.0
}

def remarks_from_gpa(gpa):
    if gpa >= 3.6: return "Outstanding"
    if gpa >= 3.2: return "Excellent"
    if gpa >= 2.8: return "Very Good"
    if gpa >= 2.4: return "Good"
    if gpa >= 2.0: return "Satisfactory"
    return "Needs Improvement"

# =========================================================
# LOAD LEDGER
# =========================================================
wb = load_workbook(ledger_file)
ws = wb.active
headers = [c.value for c in ws[1]]

subjects = {}
attendance_col = None

for idx, h in enumerate(headers):
    if not h:
        continue

    hl = h.lower()

    if "attendance" in hl:
        attendance_col = idx + 1
        continue

    parts = h.split()
    if len(parts) < 2:
        continue

    subject = parts[0].lower()
    kind = parts[-1].lower()

    subjects.setdefault(subject, {})
    if "th" in kind:
        subjects[subject]["th"] = idx + 1
    elif "pr" in kind or "in" in kind:
        subjects[subject]["pr"] = idx + 1

# =========================================================
# STUDENTS
# =========================================================
student_rows = [
    r for r in range(DATA_START, ws.max_row + 1)
    if ws.cell(r, 1).value
]

total_students = len(student_rows)

rolls = range(1, total_students + 1) if order == "asc" else range(total_students, 0, -1)

def make_symbol(n):
    if class_no: return f"{SCHOOL_CODE}{class_no:02d}{n:02d}"
    else: return f"{n}"

# =========================================================
# PROCESS STUDENTS
# =========================================================
for row, roll in zip(student_rows, rolls):
    name = ws.cell(row, 1).value
    symbol = make_symbol(roll)

    student_fail = False
    subject_results = []
    subject_gpas = []

    for subject, cols in subjects.items():
        print(subject, cols)

        th_gpa = pr_gpa = None
        th_grade = pr_grade = None
        part_gpas = []
        theory_failed = False

        # ---------------- THEORY ----------------
        if "th" in cols:
            th_col = cols["th"]
            th_fm = int(str(ws.cell(FM_ROW, th_col).value).split("/")[0])
            th_ob = ws.cell(row, th_col).value or 0
            th_pass = (theory_pass_percent / 100) * th_fm

            th_gpa = (th_ob / th_fm) * 4
            th_grade = gpa_to_grade(th_gpa)
            part_gpas.append(th_gpa)

            # ONLY FAIL CHECK: theory marks less than passing marks
            if th_ob < th_pass:
                student_fail = True
                theory_failed = True

        # ---------------- PRACTICAL / INTERNAL ----------------
        if "pr" in cols:
            pr_col = cols["pr"]
            pr_fm = int(str(ws.cell(FM_ROW, pr_col).value).split("/")[0])
            pr_ob = ws.cell(row, pr_col).value or 0

            pr_gpa = (pr_ob / pr_fm) * 4
            pr_grade = gpa_to_grade(pr_gpa)
            part_gpas.append(pr_gpa)

        # ---------------- SUBJECT FINAL ----------------
        if not part_gpas:
            continue

        sub_gpa = sum(part_gpas) / len(part_gpas)
        sub_grade = gpa_to_grade(sub_gpa)

        subject_results.append(
            (subject, th_gpa, th_grade, pr_gpa, pr_grade, sub_grade, theory_failed)
        )
        subject_gpas.append(grade_to_gpa[sub_grade])

    # FINAL
    final_gpa = sum(subject_gpas) / len(subject_gpas)
    final_grade = gpa_to_grade(final_gpa)
    result = "FAIL" if student_fail else "PASS"
    remarks = remarks_from_gpa(final_gpa)

    attendance = ws.cell(row, attendance_col).value if attendance_col else ""

    # =====================================================
    # WRITE TEMPLATE
    # =====================================================
    tpl_wb = load_workbook(template_file)
    tpl_ws = tpl_wb.active

    tpl_ws["P9"] = f"{class_name}"
    tpl_ws["N9"] = name
    tpl_ws["R9"] = symbol
    tpl_ws["N38"] = teacher_name
    tpl_ws["N39"] = teacher_phone

    # SUBJECT TABLE
    start_row = 14
    sn = 1

    for subject, th_gpa, th_grade, pr_gpa, pr_grade, sub_grade, theory_failed in subject_results:

        if th_gpa is not None:
            tpl_ws[f"L{start_row}"] = sn
            tpl_ws[f"M{start_row}"] = f"{subject.capitalize()} (TH)"
            tpl_ws[f"O{start_row}"] = 0 if theory_failed else round(th_gpa, 2)
            tpl_ws[f"P{start_row}"] = 0 if theory_failed else th_grade
            tpl_ws[f"Q{start_row}"] = 0 if theory_failed else sub_grade
            start_row += 1

        if pr_gpa is not None:
            tpl_ws[f"M{start_row}"] = f"{subject.capitalize()} (IN)"
            tpl_ws[f"O{start_row}"] = round(pr_gpa, 2)
            tpl_ws[f"P{start_row}"] = pr_grade
            start_row += 1

        sn += 1

    # FINAL
    tpl_ws["N34"] = round(final_gpa, 2) if "PASS" in result  else 0
    tpl_ws["N36"] = result
    tpl_ws["R14"] = remarks if "PASS" in result else "Failed"
    
    # ADD RANDOM EDUCATIONAL QUOTE
    tpl_ws["L41"] = random.choice(EDUCATIONAL_QUOTES)

    out_file = f"{output_dir}/{symbol}_{name.replace(' ', '_')}.xlsx"
    tpl_wb.save(out_file)

    print(f" Generated: {out_file}")

print("\n All grade sheets generated successfully.")
