import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from fpdf import FPDF

# ---------------------------------------------------------
# DATA
# ---------------------------------------------------------

slides_data = [
    {
        "title": "CodeAlpha: Phishing Awareness Training",
        "subtitle": "Defending Our Organization Against Cyber Threats\n\nCodeAlpha Cyber Security Internship",
        "type": "title",
        "notes": "Welcome everyone to the CodeAlpha Phishing Awareness Training. Today we will cover one of the most critical cybersecurity threats: Phishing. As part of our commitment to security, this training is designed to empower you with the knowledge to identify and stop phishing attacks. Please hold your questions until the end. Let's get started and learn how to protect our organization and your personal data from these deceptive attacks."
    },
    {
        "title": "Agenda",
        "content": ["1. Introduction to Cybersecurity", "2. What is Phishing?", "3. Types of Phishing Attacks", "4. Spotting Fake Emails & Websites", "5. Social Engineering Tactics", "6. Common Scams (Banking, UPI, Fake Internships)", "7. AI-Generated Phishing", "8. Defense Strategies & Safe Browsing", "9. Incident Response", "10. Interactive Quiz & Key Takeaways"],
        "type": "bullet",
        "notes": "Here is our agenda for today. We will start with a brief introduction to cybersecurity, followed by a deep dive into what phishing actually is. We'll explore the various types of phishing, such as spear phishing and smishing. Then, we will look at how to spot fake emails and websites, understand the psychology behind social engineering, and examine common real-world scams. We will also touch upon the new threat of AI-generated phishing. Finally, we will cover defense strategies, what to do if you click a bad link, and finish with a short quiz."
    },
    {
        "title": "Introduction to Cybersecurity",
        "content": ["• Cybersecurity is the practice of protecting systems, networks, and programs from digital attacks.", "• Why it matters: Cyber attacks aim to access, change, or destroy sensitive information, extort money, or interrupt business processes.", "• Human Firewall: Employees are the first and strongest line of defense against cyber threats."],
        "type": "bullet",
        "notes": "Before diving into phishing, let's understand cybersecurity. It's the practice of protecting our digital environments. Cyber attackers are constantly trying to breach our defenses to steal data or cause disruptions. While we have robust technical controls like firewalls and antivirus software, the human element is often the most targeted. You, as employees, are our 'Human Firewall'. By being vigilant and informed, you can block attacks that bypass our technical defenses."
    },
    {
        "title": "What is Phishing?",
        "content": ["• Phishing is a cyber attack that uses disguised email, SMS, or phone calls as a weapon.", "• Goal: Trick the email recipient into believing that the message is something they want or need.", "• It often involves a request to click a link, download an attachment, or provide sensitive information like passwords or financial data."],
        "type": "bullet",
        "notes": "So, what exactly is phishing? It's a form of cyber attack where attackers disguise themselves as a trustworthy entity—like a bank, a colleague, or a service provider. Their goal is to trick you into believing their message is legitimate. They usually want you to take an action: clicking a malicious link, downloading a malware-infected attachment, or handing over sensitive information like your password. It's a scam based on deception."
    },
    {
        "title": "Why Attackers Use Phishing",
        "content": ["• High Success Rate: It is easier to trick a human than to hack a computer system.", "• Low Cost & Scalable: Millions of emails can be sent with a single click at virtually no cost.", "• High ROI: Successful attacks can lead to massive data breaches, ransomware deployment, and financial theft.", "• Bypasses Security: It relies on human error rather than technical vulnerabilities."],
        "type": "bullet",
        "notes": "You might wonder, why is phishing so common? Simply put, it works. It is much easier to trick a person into handing over a password than it is to hack into a secure system. It's also incredibly cheap and scalable for attackers. They can send out thousands or millions of emails at once. The return on investment for them is huge. Furthermore, phishing often bypasses our advanced security perimeters because it targets the user directly, exploiting human psychology rather than software bugs."
    },
    {
        "title": "Types of Phishing",
        "content": ["• Email Phishing: Mass emails sent to a large number of people.", "• Spear Phishing: Targeted attacks against specific individuals or organizations.", "• Whaling: Highly targeted attacks aimed at senior executives (CEOs, CFOs).", "• Smishing: Phishing conducted via SMS/Text messages.", "• Vishing: Voice phishing conducted over phone calls.", "• Quishing: Phishing using malicious QR codes."],
        "type": "bullet",
        "notes": "Phishing isn't just about emails anymore. It comes in many forms. 'Email Phishing' is the standard mass-email approach. 'Spear Phishing' is highly targeted; they research you specifically. 'Whaling' is spear phishing aimed at top executives because they have higher access. 'Smishing' happens via text messages on your phone, often with urgent warnings. 'Vishing' involves voice calls where the attacker impersonates someone like IT support. Lastly, 'Quishing' uses fake QR codes to direct you to malicious sites. You must be on guard across all these channels."
    },
    {
        "title": "Anatomy of a Phishing Email",
        "content": ["1. Sender Address: Often spoofed or uses a lookalike domain (e.g., @rnicrosoft.com instead of @microsoft.com).", "2. Generic Greeting: 'Dear Customer' instead of your name.", "3. Sense of Urgency: 'Your account will be suspended in 24 hours!'", "4. Malicious Link: Hovering over the link reveals a strange URL.", "5. Suspicious Attachments: Unexpected invoices or documents (e.g., .exe, .zip)."],
        "type": "bullet",
        "notes": "Let's dissect a typical phishing email. First, look at the sender address. It might look legitimate at first glance, but close inspection reveals a typo or a different domain. Second, the greeting is often generic. Third, they create a false sense of urgency, trying to make you panic and act without thinking. Fourth, there's always a hook—a malicious link or a dangerous attachment. Always hover your mouse over a link without clicking to see the actual destination URL."
    },
    {
        "title": "Anatomy of a Fake Website",
        "content": ["• URL Check: Is the domain correct? (e.g., paypal-update.com instead of paypal.com)", "• HTTPS/Padlock: Just because it has a padlock doesn't mean it's safe! Attackers use free SSL certificates too.", "• Typos & Poor Design: Spelling mistakes and low-resolution logos.", "• Suspicious Login Forms: Asking for information they shouldn't need, like your PIN or Social Security Number."],
        "type": "bullet",
        "notes": "If you do click a link, you might land on a fake website. How can you tell? The most important check is the URL in the address bar. Is it the exact, correct domain? Also, don't trust the padlock icon blindly. Attackers can easily get SSL certificates for their fake sites. Look for poor design, spelling errors, or weird branding. Finally, be very suspicious of login forms that ask for excessive information, like your ATM PIN when you're just logging into an email account."
    },
    {
        "title": "Real Email vs Fake Email",
        "content": ["Real Email:", "- Sent from the official domain (@company.com).", "- Addresses you by your actual name.", "- No pressure or threats.", "- Links go to the official company website.", "\nFake Email:", "- Sent from a public domain (e.g., @gmail.com) or a typo domain.", "- Generic greeting.", "- Uses fear ('Account Suspended').", "- Links direct to unrelated, strange domains."],
        "type": "bullet",
        "notes": "Comparing a real email to a fake one side-by-side makes the differences clear. A real corporate email comes from the official domain, addresses you by name, and doesn't threaten you. A fake email often originates from a random address, uses generic greetings, and relies heavily on creating panic. The biggest giveaway is always where the links lead. If you are ever unsure, do not click the link. Instead, open your browser and manually type in the website address you know to be correct."
    },
    {
        "title": "Social Engineering: The Psychology of Hacking",
        "content": ["Attackers manipulate human emotions to bypass logic:", "• Fear: 'You have been hacked.'", "• Urgency: 'Act now or lose access.'", "• Curiosity: 'Look at these leaked photos!'", "• Greed: 'You have won a gift card!'", "• Authority: 'This is the CEO, I need you to buy gift cards.'", "• Trust: Spoofing a known colleague or vendor."],
        "type": "bullet",
        "notes": "Phishing relies heavily on Social Engineering—the psychological manipulation of people into performing actions or divulging confidential information. Attackers trigger specific emotions to stop you from thinking critically. They use fear and urgency to force a quick reaction. They use curiosity or greed to bait you. They also exploit authority by pretending to be your boss, or trust by impersonating a colleague. Whenever you feel a strong emotional reaction to an email or message, take a step back and verify."
    },
    {
        "title": "Common Threat: Banking Scams",
        "content": ["• The Scenario: An email or SMS claiming your bank account has a security issue or unauthorized charge.", "• The Hook: A link to a fake login page.", "• The Goal: Steal your banking credentials and empty your accounts.", "• Prevention: Never click links in banking alerts. Always use the official bank app or type the URL directly."],
        "type": "bullet",
        "notes": "Banking scams are incredibly common. You might receive an SMS or email stating there's a problem with your account, or a large unauthorized transaction has occurred. Panic sets in, and you click the link provided. The link takes you to a fake login page that looks identical to your bank's site. Once you enter your details, the attackers have them. To prevent this, never use links in these alerts. Always navigate to your bank's website manually or use their official mobile app."
    },
    {
        "title": "Common Threat: UPI Scams",
        "content": ["• The Scenario: A buyer on a marketplace offers to pay you via UPI but sends a 'Receive Money' request instead of paying.", "• The Trick: You are asked to enter your UPI PIN to 'receive' the money.", "• The Reality: You NEVER need a UPI PIN to receive money. Entering it authorizes a payment FROM your account.", "• Prevention: Read the prompt carefully before entering your PIN."],
        "type": "bullet",
        "notes": "For those using digital payments like UPI, scams are rampant, especially on online marketplaces. A common trick is a scammer posing as a buyer. They say they will send you money via UPI, but they actually initiate a 'Request Money' transaction. They instruct you to enter your UPI PIN to complete the receipt. Remember this golden rule: You NEVER need to enter your UPI PIN to receive money. You only enter it to send money. Always read the screen carefully."
    },
    {
        "title": "Common Threat: Fake Internship / Job Scams",
        "content": ["• The Scenario: You receive an unsolicited offer for an amazing internship or job.", "• The Hook: They ask for an 'onboarding fee', 'equipment deposit', or sensitive personal info (SSN/Aadhar) before you start.", "• The Reality: Legitimate companies NEVER ask you to pay for a job or internship.", "• Prevention: Verify the recruiter via LinkedIn and apply directly on the company's official career page."],
        "type": "bullet",
        "notes": "As interns and young professionals, you must be aware of fake job and internship scams. Attackers send out offers for dream roles with great pay. However, there's always a catch. They might ask for an 'onboarding fee', money for a laptop, or demand excessive personal information upfront for 'background checks'. Legitimate companies will never ask you to pay them to work for them. Always verify the recruiter's identity independently and apply through official company channels."
    },
    {
        "title": "The New Era: AI-Generated Phishing",
        "content": ["• Generative AI (like ChatGPT) is being used by attackers to craft perfect, error-free phishing emails.", "• Deepfakes: AI can clone voices for Vishing attacks (e.g., a fake call from your CEO).", "• Personalization: AI can scrape social media to create highly personalized spear-phishing campaigns at scale.", "• Defense: Rely less on spotting spelling errors and more on verifying the context and the sender's identity."],
        "type": "bullet",
        "notes": "We are entering a new era of cyber threats with AI. Historically, poor grammar and spelling were dead giveaways for phishing. Not anymore. Attackers use tools like ChatGPT to write flawless, highly persuasive emails. They can even use AI to create deepfake audio, cloning a colleague's voice for a vishing call. Because these attacks look and sound perfect, we can no longer rely just on spotting typos. We must verify the context of the request and independently confirm the sender's identity."
    },
    {
        "title": "What They Want: Password Theft",
        "content": ["• Passwords are the keys to the kingdom.", "• Password Reuse: If an attacker gets your password for one site, they will try it on your email, banking, and corporate accounts.", "• Credential Stuffing: Automated tools testing stolen passwords across thousands of websites.", "• Best Practice: Use a unique, strong password for EVERY account."],
        "type": "bullet",
        "notes": "What are these attackers usually after? Passwords. They are the keys to our digital lives. A major problem is password reuse. If you use the same password for a small online forum and your corporate email, a breach of the forum means your corporate account is compromised. Attackers use automated tools to test stolen passwords across thousands of sites—a technique called credential stuffing. The only defense is to use a strong, completely unique password for every single account you own."
    },
    {
        "title": "Defense Strategy: Multi-Factor Authentication (MFA)",
        "content": ["• What is MFA? It requires two or more pieces of evidence to log in (e.g., Password + SMS Code, or Password + Authenticator App).", "• Why it matters: Even if an attacker steals your password via phishing, they cannot access your account without the second factor.", "• Action: Enable MFA on EVERY account that supports it, especially email and financial accounts."],
        "type": "bullet",
        "notes": "The single most effective defense against password theft is Multi-Factor Authentication, or MFA. MFA requires you to provide at least two pieces of evidence when logging in: something you know (your password) and something you have (like your phone). With MFA enabled, even if you accidentally fall for a phishing scam and give away your password, the attacker still can't log in because they don't have your physical phone to get the second code. Enable MFA everywhere you can."
    },
    {
        "title": "Defense Strategy: Password Managers",
        "content": ["• What is it? A secure vault that generates and stores complex, unique passwords for all your accounts.", "• The Benefit: You only need to remember ONE master password.", "• Phishing Protection: Password managers auto-fill credentials ONLY on the correct URL, preventing you from logging into a fake site.", "• Action: Start using a reputable password manager today."],
        "type": "bullet",
        "notes": "We said you need a unique password for every site, but humanly remembering hundreds of complex passwords is impossible. This is where Password Managers come in. They are secure vaults that generate and store all your passwords. You only remember one strong Master Password. Crucially, password managers provide inherent phishing protection. They look at the website URL. If you are on a fake phishing site, the manager won't recognize the URL and won't auto-fill your password, immediately alerting you to the danger."
    },
    {
        "title": "Safe Browsing Practices",
        "content": ["• Think Before You Click: Verify the sender and the context.", "• Hover to Discover: Always hover over links to check the destination URL.", "• Verify Independently: If a message claims urgent action is needed, contact the person or company via a known, trusted method (e.g., call them).", "• Keep Software Updated: Ensure your browser and OS have the latest security patches."],
        "type": "bullet",
        "notes": "Let's review some safe browsing practices. The golden rule is 'Think Before You Click'. Always pause and evaluate the context. Hover over links to discover their true destination. If you receive an urgent request from your boss or a bank, verify it independently. Don't reply to the email; call them on a known, trusted phone number. Lastly, always keep your operating system, web browsers, and antivirus software updated. These updates often contain patches for new security vulnerabilities."
    },
    {
        "title": "Incident Response: What If You Clicked?",
        "content": ["Do not panic, but act quickly:", "1. Disconnect: Disconnect your device from the network/Wi-Fi to prevent malware spread.", "2. Change Passwords: If you entered credentials, change that password immediately on a DIFFERENT device.", "3. Report It: Notify your IT Security or Helpdesk immediately. Time is critical.", "4. Scan: Run a full antivirus scan on your system.", "Remember: Reporting a mistake quickly is better than hiding it!"],
        "type": "bullet",
        "notes": "What should you do if you accidentally click a malicious link or enter your password? First, don't panic, but act immediately. Disconnect your device from the internet to stop any potential malware from communicating with the attacker. If you gave away a password, use a different, safe device to change it right away. Most importantly, report the incident to our IT Security team immediately. Don't hide it out of embarrassment. Early reporting can prevent a minor incident from becoming a massive data breach."
    },
    {
        "title": "Interactive Quiz: Test Your Knowledge",
        "content": ["Let's see what you've learned!", "1. Is a padlock icon next to the URL a guarantee that the site is safe?", "   - No, attackers can obtain SSL certificates.", "2. What should you do if you receive an urgent email from the 'CEO' asking for gift cards?", "   - Verify independently by calling or messaging them on a trusted channel.", "3. Do you need to enter your UPI PIN to receive money?", "   - NO. PINs are only for sending money."],
        "type": "bullet",
        "notes": "Now, let's do a quick knowledge check. Question one: Is a padlock icon in the browser a guarantee of safety? The answer is no; attackers use SSL certificates too. Always check the domain name. Question two: What do you do if the 'CEO' emails you urgently for gift cards? You must verify this independently. Call them or use the official company chat to ask if it's real. Question three: Do you ever enter a UPI PIN to receive money? Absolutely not. It is only used to authorize outgoing payments."
    },
    {
        "title": "Key Takeaways",
        "content": ["• Be Skeptical: Always question urgent or unexpected requests.", "• Verify: Double-check URLs and sender addresses.", "• Protect Credentials: Use unique passwords and enable MFA everywhere.", "• Report: If you see something suspicious, report it to IT Security.", "• You are the Human Firewall!"],
        "type": "bullet",
        "notes": "To wrap up, here are the key takeaways. Always maintain a healthy level of skepticism. Question anything unexpected or overly urgent. Make it a habit to verify URLs and sender addresses. Protect your digital identity by using unique passwords and enabling Multi-Factor Authentication on all your accounts. And finally, if you see something suspicious, or if you make a mistake, report it to the IT Security team immediately. You are our first and best line of defense. You are the Human Firewall."
    },
    {
        "title": "Thank You!",
        "subtitle": "Stay Safe Online.\n\nCodeAlpha Cybersecurity Team\nQuestions? Contact IT Security.",
        "type": "title",
        "notes": "Thank you all for your time and attention today. Cybersecurity is a shared responsibility, and your vigilance is crucial to keeping our organization safe. Please review the provided materials and take the formal quiz. If you have any questions, feel free to ask now, or contact the IT Security team later. Stay safe online!"
    }
]

quiz_data = [
    {"q": "1. What is the primary goal of a phishing attack?", "options": ["A) To speed up your computer", "B) To steal sensitive information or deploy malware", "C) To fix internet connection issues", "D) To update your software"], "ans": "B", "exp": "Phishing aims to trick users into giving up credentials or installing malware."},
    {"q": "2. Which of the following is a common sign of a phishing email?", "options": ["A) Correct spelling and grammar", "B) Addressing you by your full name", "C) A generic greeting and a sense of extreme urgency", "D) A link to an official company website"], "ans": "C", "exp": "Phishing emails often lack personalization and use urgency to force you into acting quickly without thinking."},
    {"q": "3. What is 'Spear Phishing'?", "options": ["A) A targeted phishing attack against specific individuals or organizations", "B) Phishing conducted via SMS", "C) Phishing aimed only at CEOs", "D) Mass emails sent to millions of random addresses"], "ans": "A", "exp": "Spear phishing is highly targeted, often using specific information about the victim to appear more credible."},
    {"q": "4. What is 'Vishing'?", "options": ["A) Phishing over video calls", "B) Phishing using malicious QR codes", "C) Phishing over text messages", "D) Phishing conducted over phone calls (Voice Phishing)"], "ans": "D", "exp": "Vishing stands for Voice Phishing, where attackers try to scam you over a phone call."},
    {"q": "5. What does 'Smishing' refer to?", "options": ["A) Phishing over social media", "B) Phishing conducted via SMS or text messages", "C) Physical security breaches", "D) Phishing emails with smiley face emojis"], "ans": "B", "exp": "Smishing uses SMS text messages to deliver malicious links or deceptive instructions."},
    {"q": "6. True or False: A padlock icon in the browser address bar means the website is 100% safe and legitimate.", "options": ["A) True", "B) False"], "ans": "B", "exp": "False. The padlock only means the connection is encrypted (HTTPS). Attackers can easily set up HTTPS on fake websites."},
    {"q": "7. What is 'Quishing'?", "options": ["A) Phishing using malicious QR codes", "B) A type of quiz-based scam", "C) Quickly deleting phishing emails", "D) Phishing aimed at quantum computers"], "ans": "A", "exp": "Quishing involves attackers tricking victims into scanning malicious QR codes that lead to fake websites."},
    {"q": "8. Why is it dangerous to click links in unexpected emails?", "options": ["A) It might drain your battery", "B) It will automatically delete your files", "C) They may lead to fake login pages designed to steal your credentials", "D) It will send an email to all your contacts automatically"], "ans": "C", "exp": "Malicious links often direct victims to spoofed websites designed to harvest usernames and passwords."},
    {"q": "9. Which human emotion do social engineers commonly exploit in phishing?", "options": ["A) Fear and Urgency", "B) Happiness and Joy", "C) Sadness and Grief", "D) Boredom"], "ans": "A", "exp": "Attackers use fear (e.g., 'Your account is suspended!') and urgency to bypass logical thinking."},
    {"q": "10. What should you do if you receive a highly unusual, urgent email from your 'CEO' asking you to buy gift cards?", "options": ["A) Buy the gift cards immediately to impress them", "B) Reply to the email asking if it's real", "C) Verify the request independently by calling them or using an official internal chat", "D) Forward the email to all your colleagues"], "ans": "C", "exp": "Always verify unusual or financially sensitive requests through a known, trusted communication channel."},
    {"q": "11. If a buyer on an online marketplace asks you to enter your UPI PIN to RECEIVE a payment, what is happening?", "options": ["A) They are transferring the money securely", "B) It is a scam; UPI PINs are only used to SEND money, never to receive", "C) The bank requires it for large transactions", "D) It is a standard verification process"], "ans": "B", "exp": "Entering your UPI PIN always authorizes a payment FROM your account to someone else."},
    {"q": "12. What is Multi-Factor Authentication (MFA)?", "options": ["A) Using a very long password", "B) Changing your password every 30 days", "C) Sharing your password with multiple people", "D) Requiring two or more forms of verification to log in (e.g., Password + SMS code)"], "ans": "D", "exp": "MFA adds a critical layer of security, meaning a stolen password alone isn't enough for an attacker to access your account."},
    {"q": "13. How does a password manager help protect against phishing?", "options": ["A) It won't auto-fill your credentials if the website URL doesn't match the saved, legitimate URL", "B) It automatically blocks all spam emails", "C) It scans your computer for viruses", "D) It reports attackers to the police automatically"], "ans": "A", "exp": "Since a fake website has a different URL than the real one, the password manager won't suggest your credentials, alerting you to the scam."},
    {"q": "14. What is the very first thing you should do if you suspect you accidentally clicked a malicious link on your work computer?", "options": ["A) Restart the computer", "B) Ignore it and hope nothing happens", "C) Disconnect from the network/Wi-Fi and report it to IT Security immediately", "D) Try to hack the attacker back"], "ans": "C", "exp": "Disconnecting stops potential malware from communicating or spreading, and early reporting is crucial for damage control."},
    {"q": "15. Why should you avoid reusing the same password across multiple websites?", "options": ["A) It makes it harder to remember", "B) If one website is breached, attackers will use that password to access all your other accounts", "C) Websites will eventually block you", "D) It slows down your login process"], "ans": "B", "exp": "Credential stuffing attacks use passwords stolen from one breach to unlock accounts on many other platforms."}
]


# ---------------------------------------------------------
# GENERATORS
# ---------------------------------------------------------

def create_presentation():
    print("Generating Presentation (Phishing_Awareness_Training.pptx)...")
    prs = Presentation()
    
    # Define colors
    DARK_BLUE = RGBColor(10, 36, 99)
    LIGHT_BLUE = RGBColor(62, 146, 204)
    RED = RGBColor(215, 38, 61)
    
    for slide_data in slides_data:
        if slide_data["type"] == "title":
            slide = prs.slides.add_slide(prs.slide_layouts[0])
            title = slide.shapes.title
            subtitle = slide.placeholders[1]
            title.text = slide_data["title"]
            if "subtitle" in slide_data:
                subtitle.text = slide_data["subtitle"]
            
            # Simple formatting
            title.text_frame.paragraphs[0].font.color.rgb = DARK_BLUE
            title.text_frame.paragraphs[0].font.bold = True
            
        else:
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            title = slide.shapes.title
            title.text = slide_data["title"]
            title.text_frame.paragraphs[0].font.color.rgb = DARK_BLUE
            
            body_shape = slide.shapes.placeholders[1]
            tf = body_shape.text_frame
            tf.clear()
            
            for i, point in enumerate(slide_data["content"]):
                p = tf.add_paragraph()
                p.text = point
                p.font.size = Pt(20)
                p.level = 0
                if point.startswith("-") or point.startswith("  "):
                    p.level = 1
                    p.font.size = Pt(18)
                
                # Apply color based on content (Red for Warning, Green for Safe, etc. conceptually)
                if "Fake" in point or "Scam" in point or "Suspicious" in point or "Fear" in point:
                    p.font.color.rgb = RED
                else:
                    p.font.color.rgb = RGBColor(30, 30, 30)

        # Add notes
        notes_slide = slide.notes_slide
        text_frame = notes_slide.notes_text_frame
        text_frame.text = slide_data.get("notes", "")

    prs.save("Phishing_Awareness_Training.pptx")
    print("Presentation saved successfully.")

def sanitize(text):
    return text.replace("\u2014", "-").replace("\u2013", "-").replace("\u2018", "'").replace("\u2019", "'").replace("\u201C", '"').replace("\u201D", '"').replace("\u2022", "-")

def create_quiz_pdf():
    print("Generating Quiz (Quiz.pdf)...")
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    pdf.set_font("helvetica", 'B', 18)
    pdf.set_text_color(10, 36, 99)
    pdf.cell(0, 10, "CodeAlpha: Phishing Awareness Quiz", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(10)
    
    for q in quiz_data:
        pdf.set_font("helvetica", 'B', 12)
        pdf.set_text_color(0, 0, 0)
        # Handle multi-line question
        pdf.multi_cell(w=180, h=8, text=sanitize(q["q"]))
        
        pdf.set_font("helvetica", '', 11)
        for opt in q["options"]:
            pdf.multi_cell(w=180, h=6, text=sanitize("  " + opt))
            
        pdf.set_font("helvetica", 'I', 11)
        pdf.set_text_color(46, 196, 182) # Greenish for answer
        pdf.multi_cell(w=180, h=6, text=sanitize(f"Correct Answer: {q['ans']}"))
        pdf.set_text_color(100, 100, 100)
        pdf.multi_cell(w=180, h=6, text=sanitize(f"Explanation: {q['exp']}"))
        pdf.ln(5)
        
    pdf.output("Quiz.pdf")
    print("Quiz saved successfully.")

def create_speaker_notes_pdf():
    print("Generating Speaker Notes (Speaker_Notes.pdf)...")
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    pdf.set_font("helvetica", 'B', 18)
    pdf.set_text_color(10, 36, 99)
    pdf.cell(0, 10, "Phishing Awareness Training - Speaker Notes", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(10)
    
    for i, slide in enumerate(slides_data):
        pdf.set_font("helvetica", 'B', 14)
        pdf.set_text_color(0, 0, 0)
        pdf.cell(0, 8, sanitize(f"Slide {i+1}: {slide['title']}"), new_x="LMARGIN", new_y="NEXT")
        
        pdf.set_font("helvetica", '', 12)
        pdf.set_text_color(50, 50, 50)
        notes = slide.get("notes", "No notes provided.")
        pdf.multi_cell(w=180, h=6, text=sanitize(notes))
        pdf.ln(8)
        
    pdf.output("Speaker_Notes.pdf")
    print("Speaker Notes saved successfully.")

def create_report_pdf():
    print("Generating Report (Report.pdf)...")
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    # Title
    pdf.set_font("helvetica", 'B', 22)
    pdf.set_text_color(10, 36, 99)
    pdf.cell(0, 15, "CodeAlpha Cyber Security Internship", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("helvetica", 'B', 16)
    pdf.cell(0, 10, "Phishing Awareness Training - Project Report", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(10)
    
    sections = [
        ("1. Introduction", "This report outlines the development and deployment of the comprehensive Phishing Awareness Training module created for the CodeAlpha Cyber Security Internship. The project encompasses a professional PowerPoint presentation, interactive quizzes, detailed speaker notes, and this summarizing report."),
        ("2. Objective", "The primary objective is to create a realistic, corporate-grade cybersecurity awareness training program. The goal is to educate employees on how to identify, avoid, and report phishing attacks, thereby strengthening the organization's 'Human Firewall'."),
        ("3. Importance of Phishing Awareness", "Phishing remains the most prevalent initial attack vector for data breaches and ransomware deployments. Technical controls alone cannot stop all phishing emails. Therefore, educating users on the mechanics of phishing, social engineering tactics, and safe browsing practices is critical to maintaining a secure organizational environment."),
        ("4. Topics Covered", "- Fundamentals of Cybersecurity and Phishing\n- Various Phishing Vectors (Email, Spear Phishing, Smishing, Vishing, Quishing)\n- Identifying Fake Emails and Fraudulent Websites\n- Psychological Triggers used in Social Engineering\n- Real-world Scams (Banking, UPI, Fake Job Offers)\n- The Rise of AI-Generated Phishing and Deepfakes\n- Best Practices: Password Management and Multi-Factor Authentication (MFA)\n- Incident Response Procedures"),
        ("5. Learning Outcomes", "Upon completing this training, participants will be able to:\n1. Accurately identify red flags in emails and URLs.\n2. Understand the emotional manipulation techniques used by attackers.\n3. Secure their accounts using strong, unique passwords and MFA.\n4. Follow proper incident response protocols if they suspect a compromise."),
        ("6. Conclusion", "This training module provides a robust foundation for organizational security awareness. By combining visual learning (presentation), active testing (quiz), and guided delivery (speaker notes), it ensures high retention and practical application of cybersecurity principles."),
        ("7. References", "Content developed using guidelines from trusted cybersecurity organizations including OWASP, NIST, CISA, and Microsoft Security.")
    ]
    
    for title, content in sections:
        pdf.set_font("helvetica", 'B', 14)
        pdf.set_text_color(10, 36, 99)
        pdf.cell(0, 8, sanitize(title), new_x="LMARGIN", new_y="NEXT")
        
        pdf.set_font("helvetica", '', 12)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(w=180, h=6, text=sanitize(content))
        pdf.ln(6)
        
    pdf.output("Report.pdf")
    print("Report saved successfully.")

if __name__ == "__main__":
    print("Starting generation process...")
    create_presentation()
    create_quiz_pdf()
    create_speaker_notes_pdf()
    create_report_pdf()
    print("All files generated successfully!")
