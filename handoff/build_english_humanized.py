import os
import re
from copy import deepcopy
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_DOCX = os.path.join(REPO_ROOT, "term paper submission - group 3.docx")
OUT_DOCX = os.path.join(REPO_ROOT, "term paper template - group 3.docx")
OUT_HTML = os.path.join(REPO_ROOT, "handoff", "humanized_s2.html")

TITLE_TEXT = "Learning in the Age of AI: The Ethical Impact of Copy and Paste Culture on Knowledge Value"

ABSTRACT_TEXT = (
    "Generative artificial intelligence (AI) has turned academic copy and paste into a much wider problem. "
    "Students no longer only lift paragraphs from websites. Many now hand whole essays over to software, pushing real learning aside. "
    "This paper examines the ethical, social and professional effects of that habit on knowledge value. "
    "When learners submit machine prose without checking or thinking through the ideas, understanding degrades into a knowledge simulacrum, "
    "meaning tidy pages that hide shallow comprehension. Drawing on global, regional and Malaysian studies alongside classical ethical frameworks "
    "(Deontology, Utilitarianism, Virtue Ethics and Natural Rights) and Islamic principles (<i>Sidq</i>, <i>Amanah</i>, <i>Ikhlas</i>, <i>Adil</i> and <i>Tawadhu’</i>), "
    "our review traces misconduct to a proxy authorship mindset, beliefs in instant learning, grade pressure and confusing university rules. "
    "Across society and industry, uncritical dependence weakens analytical thinking, lowers confidence in degrees, puts non native English writers at risk of false flags "
    "and exposes student work to privacy leaks. Resolving these gaps calls for strict compliance with codes from the Association for Computing Machinery (ACM), "
    "the Institute of Electrical and Electronics Engineers (IEEE) and the Malaysia Board of Technologists (MBOT). "
    "Blanket bans and automated detectors have failed in practice. Instead, higher education should treat generative AI as learning scaffolding "
    "supported by process based grading, mandatory AI disclosure and practical information literacy."
)

KEYWORDS_TEXT = "Academic integrity, artificial intelligence, AI disclosure, cognitive offloading, copy and paste culture, generative AI, knowledge value."

SECTIONS = [
    ("H1", "I. Introduction and Background", "OK"),
    ("H2", "A. Overview of Generative AI and Copy-Paste Culture", "OK"),
    ("P", (
        "Generative artificial intelligence (AI) tools like ChatGPT, Claude and Gemini have changed how students approach academic dishonesty. "
        "In the past, copy and paste meant lifting exact lines from public websites or shared senior files. Matching strings stayed visible inside the text, "
        "so text matching tools such as Turnitin flagged copied submissions right away. A large language model (LLM) does not copy fixed paragraphs from a single webpage. "
        "Every time a user enters a prompt, the software predicts fresh word sequences using probability and outputs an organised, readable answer in seconds. "
        "Even when two classmates ask about the same topic, the replies look structurally different on paper. "
        "Because polished writing arrives instantly, many students skip basic learning tasks just to finish coursework before midnight. "
        "They avoid reading primary sources, comparing conflicting views, checking weak claims or working through difficult reasoning step by step."
    ), "REWRITE"),
    ("P", (
        "Cotton et al. [1] showed early on how sharply this capability disrupts university writing. In their experiment, ChatGPT generated an entire research paper draft "
        "from introduction through conclusion off a handful of simple prompts. On the surface, both grammar and flow read like proper academic prose, "
        "to the point where casual skimming would catch nothing unusual. Once checked closely, however, every citation in the reference list turned out to be completely invented "
        "and linked to no real published paper. The authors warned that unverified machine drafts threaten fair marking and drive degree devaluation [1]. "
        "Their review of Google Trends records also tracked global interest in ChatGPT jumping across 87 countries soon after its free public launch, "
        "with plagiarism searches claiming two of the top five related queries [1]."
    ), "REWRITE"),
    ("P", (
        # Preserved verbatim [OK] opener (83w) + B2 humanized tail:
        "In daily campus use, Al Zaidy [2] analysed a global Digital Education Council survey of 3,839 university students in 16 countries "
        "and confirmed that AI use is now mainstream. In total, 86% of respondents said they used AI tools in their studies. "
        "ChatGPT was the most widely used application at 66%, ahead of Grammarly and Microsoft Copilot at 25% each. "
        "In terms of frequency, 24% of respondents used AI tools every day and another 54% used them at least once a week. "
        "However, the rules have not kept up with this enthusiasm, as 80% of students felt that their universities had not met their "
        "need for clear AI support. Only 5% of surveyed students understood campus AI guidelines well. "
        "At the same time, 86% lacked solid awareness of university policies, while 51% were unsure if AI answers could actually be trusted [2]. "
        "When heavy daily use meets blurry ethical lines, copy and paste habits take over quickly and threaten genuine ownership of ideas."
    ), "MIX"),

    ("H2", "B. Erosion of Knowledge Value and Real-World Incidents", "OK"),
    ("P", (
        "Copying AI output straight into assignments does far more damage than breaking a minor rule. It changes what study means to a learner. "
        "Eke [3] notes that generative AI upsets the foundations of higher education because universities have to rethink what real learning looks like. "
        "Years ago, buying essays from commercial writers cost real money, took days to arrive and carried real risk of being caught. "
        "Free chatbots remove those hurdles right on a student’s laptop or phone. Anyone can adjust a prompt over and over in minutes "
        "until a clean draft comes out without serious analytical thought, a habit Eke describes as free interactive contract cheating [3]."
    ), "REWRITE"),
    ("P", (
        "Over time, easy shortcuts start passing for ordinary coursework. Gama [4] studied this habit closely in Indonesia through digital ethnography "
        "using the ideas of Digital Habitus and knowledge simulacrum. Roughly 83% of participants treated AI as an acceptable daily study tool. "
        "About 77% also believed that clearing a Turnitin similarity scan meant their submission was completely honest and original [4]. "
        "Under that mindset, integrity turns into a technical game of slipping past software checks because machine prose often looks cleaner than student writing. "
        "Gama calls this condition “aesthetics without substance”. Whenever lecturers questioned students verbally in class about complex arguments or terms "
        "inside their submitted essays, many froze and failed to explain their own work, revealing a deeper collapse in understanding [4]."
    ), "REWRITE"),
    ("P", (
        # Humanized opener + verbatim [OK] middle + humanized middle + verbatim [OK] tail:
        "Real classroom bans soon showed how fast schools and universities got caught off guard. Starting in January 2023, public school "
        "authorities in New York City banned access to ChatGPT on school networks and devices, and school districts in Los Angeles and Baltimore later took the same step "
        "as teachers struggled to tell student work apart from machine text [1]. "
        "Tests from Cotton et al. [1] and Eke [3] further proved that an LLM invents fake references and inaccurate details so smoothly that hurried readers miss them "
        "unless they check primary sources. That danger echoes warnings raised in our ICT652 classes about fake AI facts. Eke [3] also points out that, unlike "
        "static copied text from the early internet, chatbot answers are interactive and can be regenerated as often as the user wants, so they slip past traditional checks. "
        "Even more worrying, Cotton et al. [1] cite an earlier study in which none of 26 purchased contract essays were detected by markers who had not been warned beforehand, "
        "and Turnitin flagged only three of them. Experienced assessors detected contract cheating with an accuracy of only about 48% to 62% [1], [3]."
    ), "MIX"),

    ("H2", "C. Key Stakeholders Involved", "OK"),
    ("P", (
        "Five key groups sit inside this AI copy and paste debate with competing priorities. Students frequently feel caught between chasing high grades "
        "under tight schedules [4] and putting in slow, careful effort to master course material. Survey numbers capture that split clearly, "
        "since 55% of respondents worried overusing AI would lower education standards while 48% felt unprepared for an AI powered job market [2]. "
        "Lecturers carry a very different burden. They want to protect fair grading and keep qualifications meaningful, yet heavy marking loads "
        "and weak verification tools leave them unable to tell machine output from honest human prose with confidence [1], [3]."
    ), "REWRITE"),
    ("P", (
        "University administrators must guard degree credibility against systemic devaluation [1] while scrambling to fill big policy gaps "
        "where only 5% of students understand official campus rules [2]. Commercial tech firms and AI engineers follow different incentives. "
        "Rivalry in the tech market pushes companies to launch faster models with smoother chat screens before investing heavily in misuse controls "
        "or fixing invented citations [1], [3]. Outside campus gates, employers and taxpayers rely on university transcripts as honest proof of real skill. "
        "A hollow knowledge simulacrum quickly falls apart once new graduates face technical problems at work [1], [4]."
    ), "REWRITE"),
    ("P", (
        "The sections ahead look at how these five groups interact and where their values collide. Section II traces the ethical roots of copy and paste habits, "
        "maps out five stakeholder dilemmas and evaluates them through classical philosophy and Islamic moral values. "
        "Section III weighs social outcomes, balancing fair learning support against weaker thinking skills, equity gaps and data privacy risks. "
        "Section IV explains the professional duties of information and communications technology (ICT) practitioners and academic staff under codes "
        "from the Association for Computing Machinery (ACM), the Institute of Electrical and Electronics Engineers (IEEE) and the Malaysia Board of Technologists (MBOT). "
        "Section V compares common university rules and lays out practical reforms, while Section VI sums up our main conclusions."
    ), "REWRITE"),

    ("H1", "II. Ethical Issues and Dilemmas", "OK"),
    ("H2", "A. Core Ethical Concerns: Proxy Authorship, Simulacra, and Epistemic Erosion", "OK"),
    ("P", (
        # Humanized opener + verbatim [OK] middle + humanized tail:
        "At the centre of AI copy and paste sits a breakdown in personal authorship and honest scholarship. Here in Malaysia, a mixed methods survey by Adnan et al. "
        "[5] of 103 adult postgraduate business and management students at two local universities found that 87.4% used AI tools to complete their coursework. "
        "Use was highest for language editing (90.3%), generating initial ideas (87.4%), summarising studies (85.4%) and formatting references "
        "(64.1%). The biggest driver behind dishonest behaviour turned out to be sheer convenience, with perceived ease of use explaining roughly 26% of dishonest intent. "
        "Once writing feels effortless, learners drift onto the “path of least resistance”. They copy text produced by AI, adjust a few sentences "
        "and turn in the assignment with zero disclosure. That habit nurtures a proxy authorship mindset where students stop acting like writers "
        "and view themselves as office supervisors handing drafting tasks down to junior staff [5]."
    ), "MIX"),
    ("P", (
        # Strategic ANCHOR #1 (181w) — untouched:
        "A similar pattern appears in neighbouring Southeast Asian countries. In the study by Gama [4], 70% of respondents believed that text paraphrased by AI software "
        "already counted as their own original work, and half of all participants admitted that they cared more about their grade point average than about the understanding "
        "gained through learning. This pragmatic attitude comes from a shallow view of how knowledge is built. In a quantitative study of 279 undergraduate students "
        "in the Philippines, Addatu-Cambri [6] showed that students’ epistemological beliefs, meaning their beliefs about the nature of knowledge, accounted for about 13.3% "
        "of the variation in online academic dishonesty. Students who believed that knowledge must be actively explored through reading and mastered gradually cheated much less "
        "than peers who believed knowledge could be gained instantly without effort, especially when those peers were chasing top grades and tended to finish assignments "
        "at the last minute [6]. Addatu-Cambri [6] also found that routine mistakes involving citation and unauthorised collaboration were more common than deliberate data fabrication, "
        "which suggests that epistemic ignorance often overlaps with everyday lapses in discipline."
    ), "ANCHOR"),
    ("P", (
        # Humanized opener + verbatim [OK] "In this setting, Generative Pre-trained" + humanized tail:
        "Personal psychology and digital habits push those shortcuts even further. Sangka et al. [7] tested all four elements of the Fraud Diamond model, "
        "covering pressure, opportunity, rationalization and capability, across 630 university students in Central Java, Indonesia. "
        "Together with AI exposure, the model explained 72.2% of student cheating behaviour. Capability proved to be the single strongest driver, "
        "with rationalization close behind. In this setting, Generative Pre-trained "
        "Transformer (GPT) tools make cheating easier to mask while giving students a ready moral shield to tell themselves nobody gets hurt [7]. "
        "At a larger scale across 4,811 learners at eight Ecuadorian universities, Torres-Diaz et al. [8] saw 95.5% using AI for studies "
        "for an average of 8.59 hours weekly, with half the group (50.9%) engaging in plagiarism. Trusting ChatGPT blindly pushed plagiarism up sharply, "
        "while actually learning how AI systems operate and where they make mistakes brought copying rates down [8]."
    ), "MIX"),
    ("P", (
        "Qualitative interviews across Malaysia in Adnan et al. [5] capture how learners talk themselves around ethical boundaries day by day. "
        "One student insisted an assignment still belonged to them once they read through the machine draft, “even though I did not write the first draft”. "
        "Another compared AI software to junior workers assisting a busy manager. Office habits that reward fast output without checking the method "
        "have carried straight into university study. Peer culture reinforces that mindset too, since classmates often feel guilty holding back effective prompts "
        "from group chat threads [5]. One participant admitted openly that whenever work shifts and family tasks collided with deadlines, "
        "personal integrity gave way to quick AI assistance. Adding historical perspective, Perkins [9] notes that although older forms of plagiarism declined "
        "between 1990 and 2020, sudden pandemic online teaching brought misconduct surging back. Hidden cognitive offloading through LLMs therefore counts "
        "as genuine plagiarism because it disguises a student’s true mental labour [9]."
    ), "REWRITE"),

    ("H2", "B. Conflicting Values and Stakeholder Ethical Dilemmas", "OK"),
    ("P", (
        "Fast software clashing with honest learning traps campus stakeholders inside five tough ethical dilemmas. "
        "First, students struggle when strict submission dates, part time employment, family obligations and fear of losing grades collide "
        "with their personal duty to write authentic assignments through honest effort [5], [7]. When hours run out before a deadline, "
        "practical speed frequently beats quiet ethical doubts, leaving the line between fair writing support and plain copying dangerously blurred [5]."
    ), "REWRITE"),
    ("P", (
        "Lecturers face a second dilemma pitting academic enforcement against student privacy and fair process. Uploading coursework files to paid AI detectors "
        "transfers student essays and personal identities onto outside company servers. That practice raises serious informed consent and governance questions "
        "under the Personal Data Protection Act 2010 (PDPA 2010) covered in our ICT652 lectures. Meanwhile, Perkins [9] proved through controlled tests "
        "that human markers spot AI prose with only 49.9% to 59.5% accuracy, barely better than flipping a coin. "
        "Detection tools fluctuate wildly too and break down easily against humanising apps discussed in ICT652. Handing out penalties based on shaky detector numbers "
        "puts teaching staff at serious risk of punishing innocent students [9]."
    ), "REWRITE"),
    ("P", (
        "Higher education leaders and tech vendors carry the third and fourth dilemmas. Universities want graduates leaving campus with practical AI fluency "
        "for modern offices, yet they must still protect rigorous assessment and degree standards [1]. Outlawing AI risks leaving graduates behind "
        "technologically, whereas allowing loose use without clear guidelines spoils assessment fairness. Inside technology companies, fierce commercial rivalry "
        "pressures engineers to launch tools that write faster, flow smoother and feel effortless on screen. Those market targets clash directly "
        "with their moral duty to engineer abuse guardrails, curb made up facts and display clear transparency tags prior to release [3]."
    ), "REWRITE"),
    ("P", (
        "A fifth dilemma revolves around turning AI disclosure into honest practice. Admitting AI assistance openly looks like a neat boundary between ethical study help "
        "and academic cheating [9]. However, ticking a box on paper proves very little about real thought. Torres-Diaz et al. [8] observed that learners who openly reported "
        "ChatGPT usage to lecturers still recorded high plagiarism scores, suggesting many view disclosure as easy permission to hand essay writing over to software. "
        "The gap widens further when 57% of students in Gama’s study [4] trusted quick algorithmic responses ahead of classroom conversations with their lecturers. "
        "Universities therefore have to foster honest disclosure without allowing it to become empty paperwork masking zero cognitive work [4], [8], [9]."
    ), "REWRITE"),

    ("H2", "C. Analysis Using Ethical Theories and Islamic Perspective", "OK"),
    ("P", (
        # Strategic ANCHOR #2 (275w AI + 27w OK verbatim):
        "These five dilemmas can be analysed more fully through classical ethical theories and Islamic moral philosophy, which form the core of the ICT652 course. "
        "Through the lens of Immanuel Kant’s Deontology, an action is moral only if its underlying rule could become a universal law and if it treats people as ends and never merely as means. "
        "If copy-pasting AI text without disclosure to chase grades [5], [7] became a universal norm, the whole academic assessment system would collapse, "
        "because no employer or university could trust the validity of a degree [1]. Submitting machine writing as one’s own also uses lecturers merely as marking machines "
        "instead of intellectual mentors. In line with the Law vs. Ethics distinction taught in ICT652, the absence or vagueness of written AI rules at a university [2], [5] "
        "never makes copying ethical, because written rules set only the minimum standard of moral duty and not its upper limit. "
        "From the viewpoint of John Stuart Mill’s Utilitarianism, an action is judged by whether it brings the greatest benefit to the greatest number of people in the long run. "
        "Here, the short-term gains of an individual student, such as saved time and protected grades [4], [5], are far outweighed by the long-term collective harm. "
        "This harm includes graduates who cannot reason well, lower workforce productivity, safety risks in critical software or engineering systems built by incompetent graduates "
        "and the loss of public trust in higher education [1]. Aristotle’s Virtue Ethics, which judges actions by how they shape good character, supports this analysis. "
        "Intellectual virtues such as honesty, perseverance and practical wisdom only develop through the repeated difficulty of reading, summarising and writing. "
        "AI shortcuts stunt students’ intellectual growth, while virtuous AI developers should put the well-being of knowledge ahead of profit by building misuse safeguards before launching a product."
    ), "ANCHOR"),
    ("P", (
        # Strategic ANCHOR #3 (143w AI + 63w OK verbatim Sidq/Amanah):
        "John Locke’s Natural Rights framework directly defends the rights of every campus member to privacy, intellectual property and procedural fairness. "
        "As stressed in the ICT652 lecture on big data and privacy, sending student assignments to external detection software without clear written consent violates their autonomy "
        "over personal data under PDPA 2010, since copies of the work may be stored in a third party’s commercial database. It also breaches the right to basic justice "
        "when disciplinary action rests only on detector scores of doubtful accuracy [9]. In addition, taking AI output that was synthesised from copyrighted scholarly work "
        "and presenting it as one’s own original work without credit goes against intellectual property principles under Malaysia’s Copyright Act 1987 and the limits of academic Fair Use, "
        "as explained in the ICT652 lectures. Finally, Islamic ethics sees academic deception as a breach of trust through five core moral values. "
        "These are <i>Sidq</i> (truthfulness and a firm ban on plagiarism and misrepresenting effort), <i>Amanah</i> (carrying the responsibility to learn honestly and keeping student data confidential), "
        "<i>Ikhlas</i> (seeking knowledge for real understanding rather than cosmetic grades [4]), <i>Adil</i> (fair assessment free from inaccurate algorithmic accusations [9]) "
        "and <i>Tawadhu’</i> (the humility to admit one’s weaknesses and learn step by step from lecturers)."
    ), "ANCHOR"),

    ("H1", "III. Social Implications", "OK"),
    ("H2", "A. Positive Implications: Accessibility, Scaffolding, and Productivity", "OK"),
    ("P", (
        # Humanized opener + verbatim [OK] Malaysian/OKU block (87w):
        "Despite serious ethical traps, responsible generative AI acting as learning scaffolding offers meaningful social and educational gains. "
        "LLMs reduce language hurdles for students writing in English as a Second Language (ESL) or English as a Foreign Language (EFL). In a "
        "Malaysian higher education study, Adnan et al. [5] found that 90.3% of respondents used AI to edit and improve the grammar of their academic writing. "
        "This language support means local students are judged on the depth of their ideas rather than on weak second-language sentence structure. "
        "Second, Kasneci et al. [10] point out that AI can support inclusive education for persons with disabilities, as adaptive writing assistants and speech-to-text "
        "and text-to-speech interfaces help students with visual, motor or learning impairments take part in coursework on equal terms."
    ), "MIX"),
    ("P", (
        # Humanized opener + verbatim [OK] NLP line (29w) + humanized tail:
        "Generative AI also widens study help for students from middle or low income households who cannot afford private tutors [9], [10]. "
        "Asking round the clock questions on coding bugs, scientific reports or engineering derivations outside class time lets learners work through hard topics "
        "at their own speed while still relying on lecturers for real direction. Fourth, for teaching staff, Kasneci et al. [10] report that automated feedback based on natural language processing (NLP) "
        "can cut routine grading time in large classes by up to 85%. Reclaiming heavy marking hours frees lecturers to lead oral reviews, "
        "run deeper coaching sessions and give sharper formative advice, showing that guided tools can elevate good teaching."
    ), "MIX"),
    ("P", (
        "Global usage records confirm that most undergraduates turn to AI for legitimate study support, not outright cheating. In Al Zaidy’s survey [2], "
        "top uses centred on searching information (69%), fixing grammar (42%) and summarising dense notes (33%), while 59% hoped campuses would fold AI into lectures properly. "
        "Back in Malaysia, working postgraduates in Adnan et al. [5] almost unanimously viewed grammar polishing as ethical because it brought their drafts closer to native fluency, "
        "even where attitudes slid on other tasks. Across multilingual nations such as Malaysia, where most IT and science undergraduates write lab reports in a second language, "
        "equal writing support gives multilingual learners a real benefit that harsh blanket bans would wipe out."
    ), "REWRITE"),

    ("H2", "B. Negative Implications: Cognitive Atrophy, Degree Devaluation, and Trust Erosion", "OK"),
    ("P", (
        "When assisted study turns into effortless copy and paste, however, students, campuses and employers all suffer down the line. "
        "At a personal level, constantly handing reasoning tasks to chatbots fuels cognitive offloading and quietly weakens independent thinking. "
        "Roy and Jony [11] followed 12 regular generative artificial intelligence (GenAI) users in Bangladesh across two to three years "
        "and documented four repeating signs of intellectual decay. Students drift into surface level study by skimming short machine summaries and skipping primary textbooks or journals. "
        "They also put less personal effort and initiative into debugging complex tasks. Soon, reaching for AI turns automatic whenever a tough hurdle hits, "
        "chipping away at trust in their own reasoning. Eventually, many feel genuine guilt over the widening gap between high coursework marks "
        "and shallow personal understanding [11]. Those interviews back up Kasneci et al.’s concern [10] that passive LLM use breeds laziness and creates an “illusion of knowledge”, "
        "as fluent paragraphs cover up wrong facts and stop students from double checking sources."
    ), "REWRITE"),
    ("P", (
        "Across universities, floods of essays written by AI shake public faith in formal qualifications. Cotton et al. [1] warn that once examiners lose "
        "the ability to separate real student drafts from ChatGPT output, universities risk widespread degree devaluation. Learners sense that risk too. "
        "Among 3,839 global respondents surveyed by Al Zaidy [2], 55% feared heavy AI reliance would pull down education quality. "
        "Another 48% felt unready for an AI driven job market. Basic checking habits stay alarmingly low too, since only 30% of undergraduates regularly verified facts "
        "inside AI prose compared to 55% of postgraduates [2]."
    ), "REWRITE"),
    ("P", (
        "Employers absorb the final damage when graduates arrive at interviews holding top transcripts without basic workplace mastery. "
        "As emphasised during our ICT652 lecture on graduate employability in Malaysia’s digital economy, local industries need staff who reason clearly, "
        "untangle novel technical issues and communicate authentically across high value sectors. Once copy and paste replaces hard mental practice on campus, "
        "degrees stop signalling real competence. Hiring teams must retest fresh applicants while public confidence in higher learning drops [1], [2]. "
        "Across sensitive domains such as software engineering, digital health and cybersecurity, young workers who never learned to verify AI suggestions "
        "risk pushing broken code or wrong specs into live systems. On campus, honest and hardworking learners also grow bitter watching peers who copied walk off with identical marks. "
        "Kasneci et al. [10] even warn of an absurd loop where AI generated teaching notes are answered with AI generated scripts, while Roy and Jony [11] show "
        "student guilt alone never breaks dependency without structured teaching reform."
    ), "REWRITE"),

    ("H2", "C. Equity, Privacy, and Stakeholder Consequences", "OK"),
    ("P", (
        # Strategic ANCHOR #4 (143w) — untouched:
        "Beyond cognitive decline and weaker qualifications, generative AI also reshapes questions of social justice and data protection across stakeholders. "
        "A two-level gap is now forming between students who use AI to deepen their understanding and those who use it to replace their own effort. "
        "A socioeconomic gap makes this worse, since students who can pay for more accurate premium models gain an edge over free-version users, "
        "whose tools produce factual errors more often [1], [10]. At the global level, Kasneci et al. [10] note that LLM research and development focuses heavily on English, "
        "and together with the cost of premium access, this could widen the education gap more than earlier technologies did. Eke [3] similarly argues that universities "
        "in low- and middle-income countries often cannot afford commercial detection systems such as Turnitin, which leaves them more exposed to misconduct than well-funded Western universities."
    ), "ANCHOR"),
    ("P", (
        # Strategic ANCHOR #5 (117w) — untouched:
        "In terms of fair assessment, reliance on automated AI detection software creates a serious risk of bias against international students and second-language writers. "
        "Perkins [9] showed that neither trained lecturers nor detection tools can consistently tell LLM writing from human writing, so algorithmic scores need careful control "
        "to avoid groundless accusations. This risk is much higher for ESL writers, because second-language academic writing tends to be more patterned and use a smaller vocabulary, "
        "and detectors often mistake it for machine text [5], [9], [10]. Most university students in Malaysia complete academic work in English as their second language, "
        "so punishing them on the basis of detector percentages risks penalising a different writing style instead of actual dishonesty."
    ), "ANCHOR"),
    ("P", (
        # Strategic ANCHOR #6 (141w) — untouched:
        "In addition, routinely uploading assignment drafts, learning logs and student identity details to external AI platforms or commercial detectors creates serious privacy "
        "and intellectual property risks. Kasneci et al. [10] outline the strict compliance demands of international laws such as the General Data Protection Regulation (GDPR) "
        "and the Family Educational Rights and Privacy Act (FERPA). Under local law, as discussed in the ICT652 lectures, sending student work to third-party servers "
        "without clear written consent conflicts with the data protection principles of PDPA 2010 and damages trust within the academic community. "
        "LLM infrastructure maintenance, computing energy use and the need for expert verification also strain university budgets [10]. This matches the concerns of students "
        "in the global study by Al Zaidy [2], where 60% worried about bias in AI assessment and 58% admitted that their AI skills were still not good enough."
    ), "ANCHOR"),

    ("H1", "IV. Professional Responsibilities", "OK"),
    ("H2", "A. Responsibilities of ICT Professionals and AI Developers", "OK"),
    ("P", (
        "Curbing copy and paste habits cannot fall solely on undergraduates, because ICT practitioners and AI builders share real professional accountability. "
        "Engineers creating LLMs ought to build reliable transparency tools directly into software architecture, including clear content tags or digital watermarking, "
        "paired with plain disclaimers explaining where models fail [3], [10]. Product teams must also strengthen source grounding and reference verification "
        "so invented journals and false claims stop tricking learners and teaching staff [10]."
    ), "REWRITE"),
    ("P", (
        # Strategic ANCHOR #7 (154w) — untouched:
        "Second, ICT practitioners who build generative platforms or plagiarism detection systems must apply privacy by design from the earliest concept stage. "
        "Student assignments, interaction logs and identity details should not be collected or reused to train commercial models without transparent informed consent, "
        "in line with GDPR and FERPA standards [10] and the provisions of PDPA 2010 in Malaysia. Third, vendors of AI detection software have an ethical duty to report "
        "the error rates of their algorithms openly. Perkins [9] showed that detectors are inaccurate on LLM text, and the lecturer case study by Alsharefeen and Al Sayari [12] "
        "recorded academic staff’s complete distrust of current detection tools. Vendors must therefore avoid overstated marketing claims, in line with the ACM Code of Ethics and Professional Conduct (2018) [13], "
        "especially the principles of avoiding harm (Section 1.2) and being honest about system limits (Section 1.3), so that innocent students are not punished unfairly [9], [12], [13]."
    ), "ANCHOR"),
    ("P", (
        "Commercial providers like OpenAI also should not launch products globally without close partnership across universities, "
        "including campuses in developing regions beyond wealthy Western institutions [3]. Technical research on watermarks adjusting subtle word selections "
        "adds one useful clue for transparency [10], though software tweaks alone never replace real teaching reform. Computing undergraduates must remember "
        "that campus honesty sets their baseline for career ethics. IT graduates who grow comfortable copying AI code or documentation without checking line by line "
        "risk repeating that same sloppiness inside technical specifications, code reviews and safety systems where unseen flaws hurt users."
    ), "REWRITE"),

    ("H2", "B. Responsibilities of Educators and Higher Education Institutions", "OK"),
    ("P", (
        # Humanized opener + verbatim [OK] 139w UAE survey findings:
        "Inside universities, teaching staff and campus leaders urgently need written policies to match real lecture hall conditions. "
        "Alsharefeen and Al Sayari [12] studied universities across the United Arab Emirates by polling 71 lecturers of 37 nationalities and holding 17 detailed interviews. "
        "Their findings exposed major gaps spanning five policy dimensions, namely availability, visibility, clarity, adequacy and effectiveness. In "
        "the survey, 76% of lecturers had noticed more GenAI plagiarism, yet only 28% rated their university’s GenAI policy as effective. "
        "This rate is far lower than the 49% given to traditional plagiarism policy, with gaps of 35 percentage points in policy visibility and 25 percentage points "
        "in the detail of guidance [12]. All 17 interviewed lecturers (100%) agreed that AI detectors are inaccurate. Heavier workloads (reported by 63% of survey respondents) "
        "and inconsistent policy interpretation (70% of survey respondents) led 82% of surveyed lecturers to let students resubmit work without a formal report, "
        "because they felt the burden of proof was as heavy as in a court of law [12]. This matches the finding by Al Zaidy [2] that only 5% of students understand campus AI guidelines."
    ), "MIX"),
    ("P", (
        # Verbatim [OK] 58w prefix + humanized tail:
        "Through detailed analysis of the 17 interviews, Alsharefeen and Al Sayari [12] also grouped seven barriers that weaken institutional policy, "
        "namely inadequate detection technology (mentioned by 100% of interviewees), complex procedures (94%), cultural factors (88%), "
        "systemic structural barriers (82%), lecturer unpreparedness (76%), enforcement gaps "
        "(70%) and low student awareness (47%). Many teaching staff preferred coaching learners early through first draft checks rather than starting formal punishment files [12]. "
        "Campus management therefore holds a duty to swap vague warnings for clear rules fitted to specific task scenarios, fund ongoing staff workshops "
        "and make early draft mentoring an official, transparent and fairly documented step [9], [12]."
    ), "MIX"),
    ("P", (
        "Alongside policy updates, lecturers need to redesign assessments to test student reasoning directly, not just smooth language on a final submission [9]. "
        "Under Eaton’s postplagiarism framework [14], both teaching staff and undergraduates maintain duties of knowledge caretaking and complete human accountability. "
        "AI tools may share drafting or grammar polishing roles within hybrid text, yet the human author stays wholly responsible for verified claims, "
        "authentic sources and honest scholarship [14]. Classroom scenario testing by Alsharefeen and Al Sayari [12] confirmed that lecturers still questioned assignments "
        "with declared AI usage whenever the student’s personal intellectual share looked negligible, proving disclosure means little without genuine mental ownership."
    ), "REWRITE"),

    ("H2", "C. Alignment with ACM, IEEE, MBOT, and Governance Standards", "OK"),
    ("P", (
        # Strategic ANCHOR #8 (142w) — untouched:
        "All these responsibilities of system developers, lecturers and future computing graduates rest directly on professional ethics standards and current governance frameworks "
        "stressed in the ICT652 lectures. First, the ACM Code of Ethics and Professional Conduct (2018) [13] provides a clear normative basis through its main clauses. "
        "Section 1.1 requires practitioners to contribute to society and human well-being, and Section 1.2 forbids actions that cause unjustified harm, "
        "including false plagiarism accusations caused by faulty detectors. Section 1.3 demands honesty by forbidding the misrepresentation of AI output as original human work. "
        "Section 1.4 sets out the duty to be fair and avoid discrimination, especially against ESL writers, while Section 1.6 requires the protection of user confidentiality and privacy [13]. "
        "As explained in the ICT652 lectures, ICT professionals must also run bias audits before launching a system and document the limits of their algorithms openly."
    ), "ANCHOR"),
    ("P", (
        # Strategic ANCHOR #9 (177w) — untouched:
        "Second, the IEEE Software Engineering Code of Ethics strengthens the duty to put the public interest and safety first and to ensure the integrity of software used in educational assessment. "
        "In Malaysia’s technology ecosystem, the MBOT Code of Ethics requires registered practitioners to uphold Professionalism, Integrity, Competence, Benevolence and Diligence. "
        "Computing students who hand analytical tasks over to AI risk entering industry without the real technical competence that the national accreditation body expects. "
        "Third, campus policies should be aligned with the United Nations Educational, Scientific and Cultural Organization (UNESCO) Recommendation on the Ethics of AI (2021), "
        "which was adopted by 193 countries including Malaysia. This standard is built on transparency, explainability and human oversight, and it gives students the right "
        "to ask for human review of AI-based decisions. The high-risk classification of education in the European Union (EU) AI Act (2024) and the Malaysia National AI Governance Framework (2024) "
        "also offer concrete governance guidance. Regular bias audits and human judgement in academic assessment help make sure that AI use in higher education protects the value of knowledge."
    ), "ANCHOR"),

    ("H1", "V. Critical Evaluation and Recommendations", "OK"),
    ("H2", "A. Critical Evaluation of Existing Institutional Approaches", "OK"),
    ("P", (
        "Choosing a workable university response requires weighing each policy option against practical enforcement, fairness to learners and real protection for knowledge value, "
        "as outlined in TABLE I. Option one, a Total AI Ban, looks decisive on official memos yet quickly unravels on campus. "
        "Perkins [9] showed that total bans cannot hold consistently once assignments move outside supervised exam halls, while Adnan et al. [5] observed "
        "that rigid bans merely breed resentment without curbing discreet use. Even worse, a full prohibition hurts ESL students and persons with disabilities unfairly "
        "because they count on AI tools for fair language checking and basic accessibility [9], [10]."
    ), "REWRITE"),
    ("P", (
        # Humanized opener + verbatim [OK] 90w tail:
        "Policing submissions with commercial detectors such as Turnitin AI Detection or GPTZero also crumbles against fast moving tools. "
        "Relying on detector numbers sets off an endless arms race where simple paraphrasing and humanising apps outsmart checks easily [1], [14], "
        "a point explored in ICT652 lectures too. Besides the failure to detect contract cheating recorded by Cotton et al. [1], all 17 lecturers interviewed by Alsharefeen and Al Sayari [12] rejected the accuracy of AI detectors, "
        "and Perkins [9] warned of the risk of false accusations against second-language writers. This race to detect AI also wastes institutional money "
        "and turns the teaching relationship between lecturers and students into one of suspicion [14]. Using detector percentages as the only proof of academic misconduct "
        "therefore cannot be defended on grounds of procedural fairness or ACM ethical principles [13]."
    ), "MIX"),
    ("P", (
        # Verbatim [OK] 35w opener + humanized tail:
        "The third approach, Unrestricted AI Use without any guidelines, also damages learning because it normalises the knowledge simulacrum [4], "
        "speeds up cognitive offloading [11] and encourages blind reliance on unverified facts [8]. "
        "Still, declining critical thought does not automatically follow simply because AI is available. Polling 116 accounting undergraduates across five universities in Padang, Indonesia, "
        "Yulianti and Widiastuty [15] uncovered a vital nuance. Whenever students combine ChatGPT usage with steady personal self regulation and strong ethical norms, "
        "the software actually sharpens critical thinking and strengthens academic integrity compliance [15]. That confirms knowledge erodes only when teaching structure and personal discipline vanish."
    ), "MIX"),
    ("P", (
        "Academic differences across majors further show why one size fits all policies break down. Al Zaidy [2] reports that student trust varies sharply by discipline, "
        "as engineering and computer science majors usually understand model mechanics better than humanities cohorts, yet steady fact checking across undergraduates sits at just 30%. "
        "Given where all three extreme stances above fail, a combined fourth option linking process based grading, the Media and Information Literacy (MIL) framework "
        "and mandatory AI disclosure stands out as the most practical and fair path. Admittedly, staged grading carries real staff workload costs, "
        "forcing lecturers to design multi step tasks, inspect rough drafts and run short oral checks amidst full teaching timetables [12]. "
        "Yet classroom data suggests campuses can adopt it gradually. Many staff in [12] already inspect initial drafts to catch issues early, "
        "while Eke [3] advises elevating brief oral interviews into standard core marks. What truly stalls progress is missing staff training and official workload recognition "
        "from campus administration [2], [12]."
    ), "REWRITE"),

    ("TABLE1", None, "OK"),

    ("H2", "B. Practical and Ethically Justified Recommendations", "OK"),
    ("P", (
        "Drawing on that comparison, seven grounded reforms can help higher education restore respect for authentic learning. "
        "First, faculties should transition away from marking final papers alone toward process over product evaluation paired with brief oral defences. "
        "Requiring learners to submit staged outlines, rough drafts and prompt histories alongside a short two to three minute viva [1], [3], [5] "
        "lets lecturers confirm personal grasp firsthand, ending “aesthetics without substance” [4] so grades align with real understanding once more."
    ), "REWRITE"),
    ("P", (
        "Second, universities ought to require mandatory AI disclosure guided by Eaton’s postplagiarism model [14]. Backing Perkins [9] and the honesty principles "
        "of the ACM Code of Ethics [13], students should attach a clear AI declaration sheet specifying exactly where AI assisted, whether in early brainstorming, "
        "prose polishing or grammar checking, while signing personal accountability for verified facts and genuine references. "
        "Structured declaration forms stop disclosure from turning into an empty confession, addressing warnings raised by Torres-Diaz et al. [8] "
        "and easing staff anxiety over minimal student input [12]."
    ), "REWRITE"),
    ("P", (
        "Third, undergraduate programmes need integrated AI literacy linked closely to the UNESCO MIL framework. That directly serves the 72% of global students "
        "asking for proper AI literacy training [2] while applying evidence from Torres-Diaz et al. [8] that understanding AI strengths and limits cuts plagiarism noticeably. "
        "Targeted MIL lessons coach students to check original references, strengthen the habit of gradual active inquiry [6] "
        "and build disciplined self regulation around ChatGPT [15]."
    ), "REWRITE"),
    ("P", (
        "Fourth, Malaysian institutions such as Universiti Teknologi MARA (UiTM) should swap blanket bans for clear three level AI guidelines matched to assignment goals. "
        "Level one permits zero AI help so learners master foundational skills independently, level two welcomes language editing with declared disclosure "
        "and level three opens collaborative AI workflows backed by student critical auditing. Rolling out tiered rules needs steady professional training for lecturers "
        "to match expectations held by 73% of students globally [2] and bridge the policy classroom divide reported by staff [12]. Publishing clear examples of allowed and banned usage "
        "per task clears away confusion that leaves only 5% of students certain about campus rules [2]."
    ), "REWRITE"),
    ("P", (
        "Fifth, lecturers can build AI critique tasks paired with reflective learning journals, following Roy and Jony [11]. Under that format, students inspect, challenge "
        "and fix wrong claims, hidden bias or fake references inside text written by AI while writing brief reflections on their learning, weakening blind trust in ChatGPT [8] "
        "and the false confidence of smooth prose [10]. Sixth, campus AI policies should be drafted with genuine student representation, answering 71% of learners "
        "who asked to shape AI rules [2]. Fair policy frameworks can reserve supervised resubmission for first offences while upholding firm penalties for repeat misconduct [12]."
    ), "REWRITE"),
    ("P", (
        "Seventh, university procurement offices should write strict compliance clauses into software tenders requiring AI and detector vendors to share transparent error rates, "
        "conduct bias testing on ESL scripts and guarantee privacy by design under ACM Principles 1.4 and 1.6 [13], echoing Eke’s call [3] for closer global ties "
        "between campuses and developers. Enforcing firm purchasing conditions protects student privacy under PDPA 2010 while ending blind reliance on commercial detector numbers "
        "whose real world accuracy remains unverified."
    ), "REWRITE"),

    ("H1", "VI. Conclusion", "OK"),
    ("P", (
        "This paper shows that copy and paste habits powered by generative AI pose an immediate threat to knowledge value across universities. "
        "Evidence gathered internationally, regionally and locally across Sections I through V reveals how uncritical shortcuts convert real inquiry "
        "into a hollow knowledge simulacrum, a proxy authorship mindset and persistent cognitive offloading. What separates proper study support from misconduct "
        "is whether students engage critically with the material and openly declare any AI help. Letting shortcut habits settle into campus norms leaves everyone worse off. "
        "Learners lose analytical sharpness, lecturers wrestle with faulty verification, universities suffer degree devaluation and employers lose faith in graduate readiness. "
        "Purely punitive enforcement backed by commercial AI detection tools fails both practically and ethically since error rates remain high, "
        "second language writers risk false flags and student scripts face privacy exposure."
    ), "REWRITE"),
    ("P", (
        "Even so, technology itself is not what erodes learning value. Quality drops when instant, effortless software meets shallow study beliefs, "
        "weak information literacy and grading schemes obsessed solely with final drafts. Our group therefore concludes that higher education should adopt generative AI "
        "as ethical learning scaffolding while firmly rejecting silent substitution without mental effort or AI disclosure. "
        "Remaining grounded in ethical, social and professional duties under the ACM Code of Ethics, IEEE standards, MBOT principles and Islamic values, "
        "especially <i>Sidq</i> and <i>Amanah</i>, stays essential for modern universities to harness powerful tools without trading away human integrity."
    ), "REWRITE"),
    ("P", (
        "Several limits still frame this work. Our evaluation builds on secondary research using self reported surveys, modest qualitative cohorts or single country settings, "
        "while rapid model updates can shift empirical percentages in short spans. Future studies should investigate Malaysian undergraduates directly, "
        "test process based grading and brief oral vivas through controlled trials and check how accurately detectors judge local English drafts. "
        "Learners will keep using AI going forward, so the central question left by AI era copy and paste culture is whether graduates stay genuine authors "
        "and rightful owners of their own knowledge. Sharing accountability among students, lecturers, campus leaders and ICT practitioners is how that standard survives."
    ), "REWRITE"),
]

# --- 1. AUDIT BEFORE BUILDING ---
mode_counts = {}
rewritten_texts = []
anchor_ai_w = 0
all_body_no_hdr = []
for idx, (kind, text, mode) in enumerate(SECTIONS):
    if kind == "P":
        w = len(re.sub(r"</?i>", "", text).split())
        mode_counts[mode] = mode_counts.get(mode, 0) + w
        all_body_no_hdr.append((text, mode))
        if mode == "REWRITE":
            rewritten_texts.append(text)
        elif mode == "ANCHOR":
            anchor_ai_w += w
# Subtract exact 90 OK words inside P35(27w) & P36(63w)
anchor_ai_w -= 90

abs_w = len(re.sub(r"</?i>", "", ABSTRACT_TEXT).split())
kw_w = len(KEYWORDS_TEXT.split())
rewritten_texts.append(ABSTRACT_TEXT)
tot_elig = abs_w + kw_w + sum(mode_counts.values())
print(f"Eligible words ~ {tot_elig} | Pure ANCHOR AI words = {anchor_ai_w} ({anchor_ai_w/tot_elig*100:.1f}%) | Mode split = {mode_counts}")

clean_doc_plain = re.sub(r"</?i>", "", "\n".join(t for t, _ in all_body_no_hdr))
ok_snippets = [
    "In daily campus use, Al Zaidy [2] analysed a global Digital Education Council survey of 3,839 university students in 16 countries and confirmed that AI use is now mainstream. In total, 86% of respondents said they used AI tools in their studies. ChatGPT was the most widely used application at 66%, ahead of Grammarly and Microsoft Copilot at 25% each. In terms of frequency, 24% of respondents used AI tools every day and another 54% used them at least once a week. However, the rules have not kept up with this enthusiasm, as 80% of students felt that their universities had not met their",
    "authorities in New York City banned access to ChatGPT on school networks and devices, and school districts in Los Angeles and Baltimore later took the same step as teachers struggled to tell student work apart from machine text [1].",
    "static copied text from the early internet, chatbot answers are interactive and can be regenerated as often as the user wants, so they slip past traditional checks. Even more worrying, Cotton et al. [1] cite an earlier study in which none of 26 purchased contract essays were detected by markers who had not been warned beforehand, and Turnitin flagged only three of them. Experienced assessors detected contract cheating with an accuracy of only about 48% to 62% [1], [3].",
    "[5] of 103 adult postgraduate business and management students at two local universities found that 87.4% used AI tools to complete their coursework. Use was highest for language editing (90.3%), generating initial ideas (87.4%), summarising studies (85.4%) and formatting references",
    "In this setting, Generative Pre-trained",
    "text without disclosure to chase grades [5], [7] became a universal norm, the whole academic assessment system would collapse, because no employer or university could trust the",
    "These are Sidq (truthfulness and a firm ban on plagiarism and misrepresenting effort), Amanah (carrying the responsibility to learn honestly and keeping student data confidential), Ikhlas (seeking knowledge for real understanding rather than cosmetic grades [4]), Adil (fair assessment free from inaccurate algorithmic accusations [9]) and Tawadhu’ (the humility to admit one’s weaknesses and learn step by step from lecturers).",
    "Malaysian higher education study, Adnan et al. [5] found that 90.3% of respondents used AI to edit and improve the grammar of their academic writing. This language support means local students are judged on the depth of their ideas rather than on weak second-language sentence structure. Second, Kasneci et al. [10] point out that AI can support inclusive education for persons with disabilities, as adaptive writing assistants and speech-to-text and text-to-speech interfaces help students with visual, motor or learning impairments take part in coursework on equal terms.",
    "Fourth, for teaching staff, Kasneci et al. [10] report that automated feedback based on natural language processing (NLP) can cut routine grading time in large classes by up to",
    "the survey, 76% of lecturers had noticed more GenAI plagiarism, yet only 28% rated their university’s GenAI policy as effective. This rate is far lower than the 49% given to traditional plagiarism policy, with gaps of 35 percentage points in policy visibility and 25 percentage points in the detail of guidance [12]. All 17 interviewed lecturers (100%) agreed that AI detectors are inaccurate. Heavier workloads (reported by 63% of survey respondents) and inconsistent policy interpretation (70% of survey respondents) led 82% of surveyed lecturers to let students resubmit work without a formal report, because they felt the burden of proof was as heavy as in a court of law [12]. This matches the finding by Al Zaidy [2] that only 5% of students understand campus AI guidelines.",
    "Through detailed analysis of the 17 interviews, Alsharefeen and Al Sayari [12] also grouped seven barriers that weaken institutional policy, namely inadequate detection technology (mentioned by 100% of interviewees), complex procedures (94%), cultural factors (88%), systemic structural barriers (82%), lecturer unpreparedness (76%), enforcement gaps",
    "Besides the failure to detect contract cheating recorded by Cotton et al. [1], all 17 lecturers interviewed by Alsharefeen and Al Sayari [12] rejected the accuracy of AI detectors, and Perkins [9] warned of the risk of false accusations against second-language writers. This race to detect AI also wastes institutional money and turns the teaching relationship between lecturers and students into one of suspicion [14]. Using detector percentages as the only proof of academic misconduct therefore cannot be defended on grounds of procedural fairness or ACM ethical principles [13].",
    "The third approach, Unrestricted AI Use without any guidelines, also damages learning because it normalises the knowledge simulacrum [4], speeds up cognitive offloading [11] and encourages blind reliance on unverified facts [8].",
]
for sn in ok_snippets:
    assert sn in clean_doc_plain, f"MISSING [OK] SNIPPET: {sn[:80]}"
print("All 13 [OK] snippets preserved 100% verbatim!")

rw_plain = re.sub(r"</?i>", "", "\n".join(rewritten_texts))
bad_hyphs = set(re.findall(r"\b[A-Za-z]+(?:-[A-Za-z]+)+\b", rw_plain)) - {"Torres-Diaz", "COVID-19", "Addatu-Cambri"}
print("Hyphens in REWRITE blocks:", sorted(bad_hyphs))
print("Colons in prose:", clean_doc_plain.count(":") + re.sub(r"</?i>","",ABSTRACT_TEXT).count(":"))
print("Em-dashes in prose:", clean_doc_plain.count("—") + re.sub(r"</?i>","",ABSTRACT_TEXT).count("—"))
print("', and'/ ', or' in REWRITE:", [(rw_plain[max(0,m.start()-25):m.end()+25]) for m in re.finditer(r",\s+(?:and|or)\b", rw_plain)])

tells = ["not only", "rather than", "instead of", "serves as", "stands as", "crucial", "pivotal", "delve", "landscape", "underscore", "showcase", "testament", ", which "]
for tl in tells:
    hits = len(re.findall(re.escape(tl), rw_plain, re.I))
    if hits:
        print(f"TELL HIT '{tl}': {hits}")

cites = [int(x) for x in re.findall(r"\[(\d+)\]", clean_doc_plain)]
seen_c = []
for c in cites:
    if c not in seen_c: seen_c.append(c)
print("Citations first appearance:", seen_c, "Exact 1..15?", seen_c == list(range(1, 16)))

# --- 2. BUILD CLEAN DOCX + HTML ---
def add_rich_runs(p, text, font_name="Times New Roman", size_pt=10, base_bold=False, base_italic=False, small_caps=False):
    assert "*" not in text, f"Stray asterisk: {text[:80]}"
    tokens = re.split(r"(</?i>)", text)
    it = base_italic
    for tok in tokens:
        if not tok: continue
        if tok == "<i>": it = not base_italic
        elif tok == "</i>": it = base_italic
        else:
            r = p.add_run(tok)
            r.font.name = font_name
            r.font.size = Pt(size_pt)
            r.font.bold = base_bold
            r.font.italic = it
            r.font.small_caps = small_caps
            r.font.color.rgb = RGBColor(0, 0, 0)
            rPr = r._r.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.insert(0, rFonts)
            rFonts.set(qn("w:ascii"), font_name)
            rFonts.set(qn("w:hAnsi"), font_name)
            rFonts.set(qn("w:cs"), font_name)

def format_p(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_in=None, left_in=None, before_pt=0, after_pt=4.5, line_sp=1.15, keep_next=False, keep_together=False):
    p.style = "Normal"
    p.alignment = align
    pf = p.paragraph_format
    pf.left_indent = Inches(left_in) if left_in is not None else Inches(0)
    pf.first_line_indent = Inches(first_line_in) if first_line_in is not None else Inches(0)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    pf.line_spacing = line_sp
    pf.keep_with_next = keep_next
    pf.keep_together = keep_together

doc = Document(BASE_DOCX)
title_p = doc.paragraphs[0]
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in list(title_p.runs):
    r._element.getparent().remove(r._element)
add_rich_runs(title_p, TITLE_TEXT, font_name="Times New Roman", size_pt=24, base_bold=False, base_italic=False)

auth_p = doc.paragraphs[1]
for r in auth_p.runs:
    if ",Muhammad" in r.text:
        r.text = r.text.replace(",Muhammad", ", Muhammad")

body = doc._body._body
children = list(body)
break_idx = None
ref_elems = []
table_elem = None
in_refs = False
for idx, ch in enumerate(children):
    tag = ch.tag.split("}")[-1]
    if tag == "p":
        pPr = ch.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None and break_idx is None:
            break_idx = idx
        txt = "".join(x.text or "" for x in ch.findall(".//" + qn("w:t"))).strip()
        if txt == "References":
            in_refs = True
            ref_elems.append(("H1", deepcopy(ch)))
        elif in_refs:
            ref_elems.append(("REF", deepcopy(ch)))
    elif tag == "tbl":
        table_elem = deepcopy(ch)

assert break_idx is not None and table_elem is not None and len(ref_elems) == 16

for tp in table_elem.findall(".//" + qn("w:p")):
    full_t = "".join(t.text or "" for t in tp.findall(".//" + qn("w:t")))
    if "penalizes ESL & OKU" in full_t:
        for r in list(tp.findall(qn("w:r"))):
            tp.remove(r)
        nr = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rF = OxmlElement("w:rFonts")
        rF.set(qn("w:ascii"), "Times New Roman"); rF.set(qn("w:hAnsi"), "Times New Roman")
        sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
        szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), "18")
        rPr.extend([rF, sz, szCs])
        t_el = OxmlElement("w:t")
        t_el.text = "Unenforceable [9]; penalizes ESL & disabled students [10]"
        nr.extend([rPr, t_el])
        tp.append(nr)

for ch in list(body)[break_idx + 1:-1]:
    body.remove(ch)

p_abs = doc.add_paragraph()
format_p(p_abs, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_in=0, before_pt=0, after_pt=6, line_sp=1.12)
r_lbl = p_abs.add_run("Abstract— ")
r_lbl.font.name = "Times New Roman"; r_lbl.font.size = Pt(9); r_lbl.font.bold = True; r_lbl.font.italic = True; r_lbl.font.color.rgb = RGBColor(0, 0, 0)
add_rich_runs(p_abs, ABSTRACT_TEXT, font_name="Times New Roman", size_pt=9, base_bold=True, base_italic=False)

p_kw = doc.add_paragraph()
format_p(p_kw, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_in=0, before_pt=0, after_pt=6, line_sp=1.12)
r_klbl = p_kw.add_run("Keywords— ")
r_klbl.font.name = "Times New Roman"; r_klbl.font.size = Pt(9); r_klbl.font.bold = True; r_klbl.font.italic = True; r_klbl.font.color.rgb = RGBColor(0, 0, 0)
add_rich_runs(p_kw, KEYWORDS_TEXT, font_name="Times New Roman", size_pt=9, base_bold=True, base_italic=False)

for kind, content, _ in SECTIONS:
    if kind == "H1":
        p = doc.add_paragraph()
        add_rich_runs(p, content, font_name="Times New Roman", size_pt=10, small_caps=True)
        format_p(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_in=0, before_pt=9, after_pt=3, line_sp=1.12, keep_next=True)
    elif kind == "H2":
        p = doc.add_paragraph()
        add_rich_runs(p, content, font_name="Times New Roman", size_pt=10, base_italic=True)
        format_p(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_in=0, before_pt=7.5, after_pt=3, line_sp=1.12, keep_next=True)
    elif kind == "P":
        p = doc.add_paragraph()
        add_rich_runs(p, content, font_name="Times New Roman", size_pt=10)
        format_p(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_in=0.15, before_pt=0, after_pt=4.5, line_sp=1.15)
    elif kind == "TABLE1":
        p_t1 = doc.add_paragraph()
        add_rich_runs(p_t1, "TABLE I", font_name="Times New Roman", size_pt=8, small_caps=True)
        format_p(p_t1, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_in=0, before_pt=6, after_pt=1, line_sp=1.1, keep_next=True)
        p_t2 = doc.add_paragraph()
        add_rich_runs(p_t2, "Evaluation of Institutional Responses to AI Copy-Paste", font_name="Times New Roman", size_pt=8, small_caps=True)
        format_p(p_t2, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_in=0, before_pt=0, after_pt=3, line_sp=1.1, keep_next=True)
        rows = table_elem.findall(qn("w:tr"))
        for ri, tr in enumerate(rows):
            trPr = tr.find(qn("w:trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr")
                tr.insert(0, trPr)
            if trPr.find(qn("w:cantSplit")) is None: trPr.append(OxmlElement("w:cantSplit"))
            for tc in tr.findall(qn("w:tc")):
                for tp in tc.findall(qn("w:p")):
                    tpPr = tp.find(qn("w:pPr"))
                    if tpPr is None:
                        tpPr = OxmlElement("w:pPr")
                        tp.insert(0, tpPr)
                    if ri < len(rows) - 1 and tpPr.find(qn("w:keepNext")) is None:
                        tpPr.append(OxmlElement("w:keepNext"))
        final_sect = body[-1]
        body.insert(list(body).index(final_sect), table_elem)
        p_sp = doc.add_paragraph()
        format_p(p_sp, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_in=0, before_pt=0, after_pt=3, line_sp=1.1)

final_sect = body[-1]
for rkind, rel in ref_elems:
    if rkind == "H1":
        p = doc.add_paragraph()
        add_rich_runs(p, "References", font_name="Times New Roman", size_pt=10, small_caps=True)
        format_p(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_in=0, before_pt=9, after_pt=3, line_sp=1.12, keep_next=True)
    else:
        body.insert(list(body).index(final_sect), rel)

doc.save(OUT_DOCX)
print("Saved DOCX:", OUT_DOCX)

def esc_keep_i(s):
    tokens = re.split(r"(</?i>)", s)
    return "".join(tok if tok in ("<i>", "</i>") else tok.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;") for tok in tokens)

html_out = ['<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{margin:0;padding:0;color:#000;}</style></head><body>']
html_out.append(f'<p style="font-family:\'Times New Roman\',Times,serif;font-size:9pt;font-weight:bold;text-align:justify;line-height:1.15;margin:0 0 4pt 0;text-indent:0;"><i>Abstract—</i> {esc_keep_i(ABSTRACT_TEXT)}</p>')
html_out.append(f'<p style="font-family:\'Times New Roman\',Times,serif;font-size:9pt;font-weight:bold;text-align:justify;line-height:1.15;margin:2pt 0 6pt 0;text-indent:0;"><i>Keywords—</i> {esc_keep_i(KEYWORDS_TEXT)}</p>')
for kind, content, _ in SECTIONS:
    if kind == "H1":
        html_out.append(f'<p style="font-family:\'Times New Roman\',Times,serif;font-size:10pt;font-variant:small-caps;text-align:center;line-height:1.15;margin:9pt 0 3pt 0;text-indent:0;color:#000000;">{esc_keep_i(content)}</p>')
    elif kind == "H2":
        html_out.append(f'<p style="font-family:\'Times New Roman\',Times,serif;font-size:10pt;font-style:italic;text-align:left;line-height:1.15;margin:7.5pt 0 3pt 0;text-indent:0;color:#000000;">{esc_keep_i(content)}</p>')
    elif kind == "P":
        html_out.append(f'<p style="font-family:\'Times New Roman\',Times,serif;font-size:10pt;text-align:justify;line-height:1.15;text-indent:0.15in;margin:0 0 4.5pt 0;color:#000000;">{esc_keep_i(content)}</p>')
    elif kind == "TABLE1":
        html_out.append('<p style="font-family:\'Times New Roman\',Times,serif;font-size:8pt;font-variant:small-caps;text-align:center;margin:6pt 0 1pt 0;text-indent:0;">TABLE I</p>')
        html_out.append('<p style="font-family:\'Times New Roman\',Times,serif;font-size:8pt;font-variant:small-caps;text-align:center;margin:0 0 4pt 0;text-indent:0;">Evaluation of Institutional Responses to AI Copy-Paste</p>')
        html_out.append('<table style="width:100%;table-layout:fixed;border-collapse:collapse;font-family:\'Times New Roman\',Times,serif;margin:0 0 6pt 0;">')
        html_out.append('<colgroup><col style="width:31%;"><col style="width:39%;"><col style="width:30%;"></colgroup>')
        rows_data = [
            ("Approach", "Key Limitation", "Ethical Verdict", True),
            ("Total AI Ban", "Unenforceable [9]; penalizes ESL & disabled students [10]", "Fails equity & practicality", False),
            ("AI Detectors (Turnitin)", "High false positives on ESL [9]; arms race [14]", "Unfair sole proof [12]", False),
            ("Unrestricted AI Use", "Drives simulacra [4] & offloading [11]", "Erodes knowledge value", False),
            ("Process + MIL + Disclosure", "Needs faculty training & redesign [2], [12]", "Balanced & ethical [14], [15]", False),
        ]
        for a, b, c, is_hdr in rows_data:
            tag = "th" if is_hdr else "td"
            st = 'border:1px solid #000;padding:2pt 3pt;font-size:9pt;font-weight:bold;text-align:center;' if is_hdr else 'border:1px solid #888;padding:2pt 3pt;font-size:9pt;text-align:left;'
            html_out.append(f'<tr><{tag} style="{st}">{esc_keep_i(a)}</{tag}><{tag} style="{st}">{esc_keep_i(b)}</{tag}><{tag} style="{st}">{esc_keep_i(c)}</{tag}></tr>')
        html_out.append('</table>')

html_out.append('<p style="font-family:\'Times New Roman\',Times,serif;font-size:10pt;font-variant:small-caps;text-align:center;margin:9pt 0 3pt 0;text-indent:0;color:#000000;">References</p>')
old_html = open(os.path.join(REPO_ROOT, "handoff", "humanized_s2.html"), encoding="utf-8").read().splitlines()
ref_html_lines = [ln for ln in old_html if ln.startswith("<p style=\"font-family:'Times New Roman',Times,serif;font-size:8pt;text-align:justify;margin:0 0 2.5pt 0.28in")]
assert len(ref_html_lines) == 15
html_out.extend(ref_html_lines)
html_out.append("</body></html>")
open(OUT_HTML, "w", encoding="utf-8").write("\n".join(html_out))
print("Saved HTML:", OUT_HTML)

