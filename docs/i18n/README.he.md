<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — חבילת האופיס מבוססת ה-AI בקוד פתוח: Docs,‏ Sheets,‏ Slides,‏ PDF,‏ Markdown ו-HTML עם פאנל AI מובנה" width="100%">
    </picture>
  </a>
</p>

<h1 align="center" dir="rtl">GenOffice</h1>

<p align="center" dir="rtl"><b>הסוויטה המשרדית הראשונה בעולם מבוססת AI, בקוד פתוח ומלאת יכולות.</b><br>
קבצי Word, Excel, PowerPoint ו-PDF, נערכים על ידיכם ועל ידי ה-AI שלכם, ונשמרים בחזרה בפורמטים המקוריים.</p>

<p align="center" dir="rtl"><b>חדש:</b> <a href="#voice-control"><b>שליטה קולית — כמו OpenAI Skydive, אבל בקוד פתוח</b></a>.<br>
אמרו פקודה והיא עורכת את הקובץ האמיתי, ב-Mac,‏ Windows ו-Linux. כבוי כברירת מחדל.</p>

<p align="center" dir="rtl"><b>חדש:</b> <a href="#narrated-video"><b>מצגות שמציגות את עצמן — וידאו עם קריינות וסרטון קצר</b></a>.<br>
המצגת הופכת לסרטון שמוביל את הצופה לאורכה, בקול מוכן מראש או בקול שלכם. כל משפט נשאר ניתן לעריכה.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Follow @merrickbuilds on X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <b>עברית</b> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center" dir="rtl">
  <a href="#download"><b>הורדה</b></a> ·
  <a href="#voice-control"><b>שליטה קולית</b></a> ·
  <a href="#narrated-video"><b>וידאו עם קריינות</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>אתר</b></a> ·
  <a href="https://genoffice.ai/join"><b>קהילה</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>פרטיות</b></a>
</p>

GenOffice היא חלופה חינמית ובקוד פתוח ל-Microsoft Office עבור macOS,‏
Windows ו-Linux. היא פותחת ושומרת קבצי `.docx`,‏ `.xlsx` ו-`.pptx` מקוריים,
מאפשרת לערוך PDF,‏ Markdown ו-HTML, ומציבה סוכן AI לצד כל מסמך — לא תיבת
צ'אט שהודבקה בצד, אלא עורך שקורא את הקובץ, מבצע את השינוי, ומראה לכם בדיוק
מה נגע בו. קבצי ODF (`.odt`,‏ `.ods`,‏ `.odp` והתבניות `.ott`/`.ots`/`.otp`)
נפתחים כעותקי OOXML הניתנים לעריכה, וכך גם קובצי Word ישנים `.doc`/`.dot`,
קובצי Excel 97 ‏`.xls`, קובצי PowerPoint 97–2003 ‏`.ppt` ומסמכי Hancom
‏(`.hwp`,‏ `.hwpx`); הייבוא הוא open-only — השמירה כותבת OOXML, לעולם לא את
פורמט המקור.

- **פורמטים אמיתיים, בשמירה מדויקת על הבייטים.** רק מה שאתם עורכים נכתב
  מחדש. כל השאר בקובץ נשמר בדיוק כפי שהיה, בית לבית, כך שהמסמכים ממשיכים
  לעבוד ב-Word,‏ Excel וב-PowerPoint.
- **AI שאפשר לבדוק.** השינויים מגיעים כמעקב שינויים (tracked changes) וכ-diff
  עם שחזור בלחיצה אחת. גיליונות אלקטרוניים מקבלים נוסחאות חיות, לא מספרים
  מודבקים. מצגות ועמודים נוצרים ישירות על הקנבס ונשארים ניתנים לעריכה מלאה.
  הסתירו בחירה ב-Docs או טווח תאים ב-Sheets מהמודל, וה-AI רואה רק מציין מקום
  בעל שם; המילים המקוריות נשארות בקובץ וחוזרות. ההסתרה חלה על ה-AI של
  האפליקציה עצמה — ה-CLI, כלי ה-MCP והייצוא ללא ממשק גרפי קוראים את הקובץ
  ישירות ועדיין רואים את המילים האלה.
- **מקומי מטבעו.** פתיחה, עריכה, שמירה והמרה של קבצים מתבצעות על המחשב שלכם.
  ההמרות PDF → Word / Excel / PowerPoint,‏ Markdown → Word ו-HTML → Word —
  כולן רצות באופן מקומי במכשיר. רק קריאות ה-AI עוזבות את המכשיר, אל הספק
  שבחרתם.
- **מצאו קבצים לפי מה שכתוב בהם.** מסך הבית מחפש בשמות, בתיקיות ובטקסט המלא
  של קובצי ה-`.docx`,‏ `.xlsx`,‏ `.pptx`,‏ PDF,‏ Markdown ו-HTML שלכם
  מתוך אינדקס SQLite מקומי, כולל טקסט CJK. אם תרצו, התוצאות המובילות מדורגות
  מחדש על ידי **[TypeSafe Jev](https://typesafe.ai/)**, מודל השיפוט מסוג
  System One, כך שהקובץ שעונה על השאלה שלכם מופיע ראשון.
- **שאלו את הקבצים שלכם, עם מקורות.** סמנו בכוכב קבוצת מסמכים, ו-**Ask AI**
  במסך הבית עונה על שאלות על פני כולם, ומצטט את הקובץ שמאחורי כל טענה כדי
  שתוכלו לפתוח אותו ולבדוק.
- **המפתחות שלכם, או בלי מפתחות בכלל.** התחברו עם Genspark ודלגו על הצורך
  במפתח, או הביאו מפתח משלכם עבור Claude,‏ OpenAI,‏ Gemini,‏ DeepSeek,‏
  Kimi,‏ GLM,‏ Qwen,‏ Doubao,‏ MiniMax,‏ Grok,‏ Mistral,‏ OpenRouter,‏ Requesty,‏ Opper,‏ Cheaper Inference,‏
  Atlas Cloud, או כל
  endpoint תואם-OpenAI, כולל שרתים מקומיים.
- **דברו איתו.** שליטה קולית, ברוח OpenAI Skydive ובקוד פתוח: אמרו
  "make a three-slide deck from this" או "undo that" ו-GenOffice עורך את
  הקובץ הפתוח. כבוי כברירת מחדל — ראו [שליטה קולית](#voice-control).
- **שלחו את ההרצאה, לא רק את השקופיות.** Slides כותב תסריט לכל שקופית, מקריא אותו
  ומייצא סרטון עם כתוביות ועם מצביע על מה שנאמר — או מרכיב את המצגת מחדש כסרטון
  קצר. ראו [מצגות שמציגות את עצמן](#narrated-video).
- **ניתן לסקריפטים ומוכן לסוכנים.** האפליקציה מגיעה עם שורת פקודה `genoffice`
  ועם skill עבור Claude Code,‏ Codex,‏ Cursor,‏ Gemini CLI,‏ GitHub Copilot,‏
  OpenCode ו-Windsurf, כך שסוכן קוד יכול ליצור, להמיר, לקרוא ולערוך קבצי
  Office אמיתיים על המחשב שלכם בלי לפתוח חלון.

**להורדה:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) ‏(Apple Silicon ו-Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) ‏(x64 ו-Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) ‏(deb,‏ rpm,‏ AppImage) —
פרטים ודרישות בסעיף [הורדה](#download).

## <a id="voice-control"></a>שליטה קולית — כמו OpenAI Skydive, אבל בקוד פתוח

**אמרו את זה, ו-GenOffice עושה את זה — בקובץ האמיתי.** Skydive הראה איך
מרגיש לדבר עם המחשב. GenOffice מביא את אותו רעיון לסוויטה משרדית שאפשר לקרוא
את קוד המקור שלה: אמרו פקודה והיא עורכת את המסמך הפתוח, בונה ממנו מסמך חדש,
ומבטלת את הצעד האחרון כשאתם אומרים "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="סרטון השליטה הקולית של GenOffice מתנגן כלולאה שקטה: השליטה הקולית מופעלת בהגדרות, פקודה קולית צובעת באדום את תאי ספטמבר שמעל 100,000 ופקודה נוספת מבטלת זאת, מצגת נבנית מחוברת העבודה והכותרת שלה מוגדלת ונצבעת בכחול, תרשים זרימה מצויר על לוח לבן, ודף נחיתה של בית קפה נבנה, שמו משתנה וצבעיו מוחלפים" width="100%">

כל מה שרואים בסרטון הוא הקלטה של האפליקציה מבצעת את הפקודה שבכתובית;
זמני ההמתנה הואצו, והפקודות נשלחו לחלון הקול על ידי סקריפט.

- **"Give every September figure above one hundred thousand a red background."**
  עיצוב מותנה נוסף לגיליון. **"Undo that."** — והוא נעלם.
- **"Make a three-slide deck from this."** חוברת העבודה מועברת ל-Slides
  וחוזרת כקובץ `.pptx` שאפשר לערוך. **"Make the title bigger and turn it blue."**
  הכותרת משתנה בשקופית שמולכם.
- **"Open a whiteboard and draw our order approval flow."** לוח לבן חדש,
  ועליו תרשים המסלולים.
- **"Make a landing page for a small neighborhood coffee shop."** נכתב דף,
  ואחר כך **"Change the shop name to Blue Door Coffee."** ו-**"Make the buttons green."**
  ממשיכות לערוך אותו.

|               | השליטה הקולית של GenOffice                                   | OpenAI Skydive                 |
| ------------- | ------------------------------------------------------------ | ------------------------------ |
| רץ על         | macOS,‏ Windows,‏ Linux                                      | macOS‏ (Windows בעבודה)        |
| קוד מקור      | פתוח, Apache-2.0                                             | סגור                           |
| גישה          | אפליקציה חינמית; התחברו עם Genspark או הביאו מודלים משלכם    | ChatGPT Pro ו-Business Premium |
| על מה זה עובד | המסמך הפתוח ב-GenOffice, ואפליקציות אחרות ב-macOS וב-Windows | האפליקציות שב-Mac שלכם         |

**כבוי כברירת מחדל.** הפעילו אותו תחת
**Settings › Voice**; כפתור מיקרופון
מופיע בסרגל הלשוניות. דברו, או הקלידו את אותה פקודה בחלון הקול. כשאתם מחוברים
ל-Genspark, הדיבור שלכם והפקודה נשלחים ל-Genspark לזיהוי ולביצוע; אחרת, מלאו
מודלים משלכם תחת **Settings › Voice › Voice control models**. המודל מחליט
איך לבצע כל פקודה, ולכן אותו משפט לא תמיד עובר באותו מסלול — אמרו "undo that"
כשצעד אינו מה שהתכוונתם אליו. הפעלת אפליקציות אחרות דורשת את הרשאות הנגישות
והקלטת המסך של המערכת, והיא זמינה ב-macOS וב-Windows.

## <a id="narrated-video"></a>מצגות שמציגות את עצמן — וידאו עם קריינות וסרטון קצר

**מצגת שאתם שולחים מגיעה בלעדיכם. עכשיו היא יכולה להביא איתה גם את ההרצאה.**
Slides כותב את מה שמציג היה אומר בכל שקופית, מקריא זאת משפט אחר משפט ומייצא קובץ
`.mp4` שבו המצגת מוצגת: כתוביות מתחת לשקופית, ומצביע על התרשים, המספר או השורה
שכל משפט עוסק בהם. שלחו אותו ללקוח לפני השיחה, לעמית שהחמיץ את הפגישה, או פרסמו
אותו — אף אחד לא צריך לשבת ולהקליט דבר.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="לולאה שקטה שבה GenOffice Slides יוצר וידאו עם קריינות למצגת השקה בת שמונה שקופיות של מכונת אספרסו בדויה בשם Brio One: בהגדרות הקריינות נבחרים קול מוכן מראש, מצביע הסמן ומוזיקה רכה, משפט אחד בתסריט של שקופית מוקלד מחדש ורק המשפט הזה מוקרא שוב, הסרטון מיוצא, בסרטון המוגמר סמן נע אל מה שכל משפט עוסק בו כשהמשפט מופיע ככתובית, וסרטון קצר שנוצר מאותה מצגת מציג את המספרים המרכזיים שלה" width="100%">

כל מה שרואים בלולאה הוא הקלטה של האפליקציה; זמני ההמתנה הואצו, והלולאה נטולת
קול.

- **תסריט, לא קופסה שחורה.** התסריט של כל שקופית נמצא לצידה בחלונית התסריט. הקלידו
  משפט מחדש, הוסיפו משפט, כוונו אותו לרכיב אחר, או בקשו מה-AI לשכתב שקופית — רק
  המשפטים שהשתנו מוקראים שוב.
- **קול מוכן מראש, או הקול שלכם.** בחרו באחד הקולות המוכנים בכמה שפות, או בקול
  שהקלטתם תחת **Settings › Voice**. בחרו את המהירות, את האופן שבו הסרטון מצביע —
  סמן, מסגרת הדגשה או זרקור — אם יוצגו כתוביות, ואת מוזיקת הרקע.
- **שני סוגי וידאו ממצגת אחת.** **הווידאו עם הקריינות** עובר על השקופיות כפי
  שהייתם מציגים אותן, למקרים שבהם התוכן הוא העיקר. **הסרטון הקצר** מרכיב מחדש את
  המצגת כולה ל-20 עד 40 שניות של תנועה עם פסקול, למקרים שבהם המצגת צריכה קודם
  כול לזכות בתשומת לב.
- **היא נשארת מצגת.** התסריט והקריינות נשמרים בתוך ה-`.pptx`, כך שהקובץ ממשיך
  להיפתח, להיערך ולהיות מוצג כשקופיות.

שניהם נמצאים בלשונית **Video** ב-Slides: **Create Narrated Video** ואחר כך
**Export Video**; או **Generate short film**. הקולות דורשים התחברות ל-Genspark,
ואת הסרטון הקצר כותב המודל שהוגדר בפאנל ה-AI. ממסוף או מסוכן,
`genoffice slides narrate deck.pptx` מקריא מצגת באותו אופן — ראו
[שורת הפקודה וה-skill לסוכנים](#command-line-and-agent-skill).

## <a id="demo"></a>הדגמה

שבע אפליקציות, פאנל AI אחד, חיפוש קבצים שמדורג מחדש על ידי TypeSafe Jev,
Ask AI שעונה מתוך הקבצים שסימנתם בכוכב ומציין מקורות, ושורת פקודה לסוכן הקוד
שלכם. כל צילום מסך הוא
מהאפליקציה האמיתית ב-macOS, עם ה-AI מופעל מהפרומפט שאפשר לקרוא בפאנל.

### 1 · Docs — פתחו וערכו `.docx` עם AI שאפשר לבדוק

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs מציג עמוד דו-טורי מדוח שנתי עם תמונת שער ברוחב מלא, טבלת KPI מוצללת, כותרת עליונה ותחתונה, בתקריב של 80% עם פאנל ה-AI מכווץ"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: סקירת חברה עם תמונת באנר; ה-AI חידד את קטע ה-Overview והוסיף קטע חדש עם תבליטים, והפאנל מציע שחזור בלחיצה אחת"></td>
</tr>
<tr>
<td dir="rtl"><b>פותח את הקובץ בדיוק כפי ש-Word מעצב אותו</b> — קטעים דו-טוריים, תמונות עד לשולי העמוד, טבלאות מוצללות, כותרות עליונות ותחתונות, ומיספור עמודים המבוסס על מדדי השורות של Word. סטיילים, הערות, מעקב שינויים, נוסחאות, רישום בכתב יד ופקדי תוכן (content controls) עוברים הלוך ושוב ללא כל שינוי. לשונית <b>Mailings</b> הופכת את המסמך לתבנית מיזוג דואר: בחרו רשימת נמענים ב-<code>.xlsx</code> או ב-<code>.csv</code>, הוסיפו <code>MERGEFIELD</code> אמיתיים, הציגו תצוגה מקדימה רשומה אחר רשומה, ומזגו למסמך אחד או לקובץ <code>.docx</code> אחד לכל רשומה.</td>
<td dir="rtl"><b>בקשו את השינוי</b> — ה-AI קורא את הבלוקים הדרושים לו, כותב מחדש את קטע ה-Overview ומוסיף קטע חדש עם תבליטים. כל פנייה ל-AI היא תמונת מצב שאפשר לשחזר; כאשר <b>מעקב שינויים</b> פעיל, השינויים מגיעים כתיקונים בסגנון Word. בקשו במקום זאת מפת מחשבה (mind map) והתשובה תהיה דיאגרמה אינטראקטיבית של כל המסמך: ענפים שניתנים לקיפול, זום והזזה, לחיצה על צומת פותחת שאלת המשך, וציטוטים שקופצים חזרה אל הבלוק שממנו הגיעו.</td>
</tr>
</table>

### 2 · Sheets — קובצי `.xlsx` עם נוסחאות ותרשימים חיים, לא מספרים מודבקים

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: ה-AI הוסיף גיליון Summary עם הכנסות לפי אזור וקטגוריה באמצעות נוסחאות SUMIF, בתוספת תרשים עמודות, ומדווח על 43 שינויים שהוחלו עם כפתור ביטול"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: בתשובה לשאלה איזה אזור הוביל בהכנסות ברבעון השני, ה-AI עונה אירופה עם פירוט לפי קטגוריה, ומצטט כקישורים את התאים שבהם השתמש, לצד גיליון Orders"></td>
</tr>
<tr>
<td dir="rtl"><b>בנו אותו</b> — ממשפט אחד הסוכן מוסיף גיליון Summary עם נוסחאות <code>SUMIF</code> אמיתיות לפי אזור וקטגוריה, מוסיף תרשים עמודות, ומחיל את 43 השינויים כאצווה אחת שאפשר לבטל.</td>
<td dir="rtl"><b>שאלו אותו</b> — שאלות על חוברת העבודה מקבלות מענה עם ההיגיון שמאחורי התשובה והתאים המדויקים שבהם נעשה שימוש, כציטוטים שאפשר ללחוץ עליהם. מתחת למכסה המנוע: מנוע `.xlsx` פנימי הכתוב ב-Rust, טבלאות פיבוט, מגזרים (slicers), עיצוב מותנה, מעקב אחר נוסחאות, ותמונות המוטבעות בתאים כערכים עשירים (rich values) מקוריים של Excel — Excel פותח אותן מחדש והן נשארות בתוך התא. הערת תא יכולה לשאת תמונה, המוצגת מתחת לחלונית ההערה.</td>
</tr>
</table>

### 3 · Slides — מפרומפט למצגת `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="טיים-לאפס של GenOffice Slides יוצר את מצגת המשקיעים Aurora Home: ה-AI מתכנן את קו העלילה בפאנל, השקופיות מופיעות על הקנבס אחת אחרי השנייה, והמצגת המוגמרת מסתיימת בבקשת הסגירה (closing ask)" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: שקופית השער של מצגת משקיעים בשם Aurora Home שנוצרה על ידי AI, על הקנבס, עם הפרומפט המקורי בשורה אחת וסיכום ה-AI של מה שנבנה בפאנל"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: שקופית הסיום המעוצבת של אותה מצגת בת 11 שקופיות, עם רצועת התמונות הממוזערות בצד שמאל ופאנל ה-AI מסכם את קו העלילה"></td>
</tr>
<tr>
<td dir="rtl"><b>שורה אחת בכניסה</b> — ״צרו מצגת משקיעים בת 10 שקופיות בשביל Aurora Home…״. GenOffice מתכננת את קו העלילה, חוקרת את המספרים, ומכינה כל שקופית ישירות על הקנבס כקובץ <code>.pptx</code> אמיתי.</td>
<td dir="rtl"><b>מצגת מוגמרת בפלט</b> — אחת עשרה שקופיות מעוצבות עם טיפוגרפיה ותמונות עקביות וקריאה לפעולה בסיום; המשיכו לערוך עם מאסטרים (masters), פריסות, קווי הנחיה חכמים וחיתוך תמונות שאינו הרסני, או בקשו מהפאנל לעצב מחדש, לכתוב מחדש ולסדר מחדש. הוסיפו קובץ <code>.glb</code> ותקבלו מודל תלת-ממדי אמיתי: סובבו אותו בגרירה בתוך העורך, הוא נשמר באותו אופן שבו PowerPoint מאחסן תלת-ממד, והוא נשאר תלת-ממדי גם ב-PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** מקריא את המצגת שקופית אחר שקופית, עם השהיה והמשך.
הקריינות וזמני המעבר האוטומטי שהוא מודד נשמרים אל תוך ה-`.pptx`, וב-PowerPoint
הם מושמעים באותו אופן. כדי שהמצגת תוקרא עבורכם במקום זאת, ראו [מצגות שמציגות את
עצמן](#narrated-video).

### 4 · PDF — ערכו טקסט ב-PDF במקום, והמירו PDF ל-Word במכשיר

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: מצב 'ערוך טקסט' מתאר בקו כל בלוק טקסט בעמוד לעריכה במקום, בזמן שפאנל ה-AI עונה על שאלה בנוגע לדוח עם ציטוטים למספרי עמוד"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs מציג מסמך Word שהומר באופן מקומי מקובץ ה-PDF של סיכום הרבעון של Helios, ונפתח בכרטיסייה שנייה לצד קובץ ה-PDF המקורי"></td>
</tr>
<tr>
<td dir="rtl"><b>ערכו בתוך העמוד</b> — מצב 'ערוך טקסט' מתאר בקו כל בלוק טקסט להקלדה חוזרת במקום; זרם התוכן נכתב מחדש באמצעות PDFium עם הגופנים המקוריים, ולא באמצעות הערת כיסוי. שאלו את ה-AI על דוח ארוך וקבלו תשובות עם ציטוטים למספרי עמוד.</td>
<td dir="rtl"><b>המירו במכשיר</b> — <b>PDF Converter → PDF to Word</b> מייצר קובץ <code>.docx</code> הניתן לעריכה, שנפתח ב-Docs לצד המקור, עם כותרות, שורות נתונים ופסקאות שלמות. יעדי Excel ו-PowerPoint עובדים באותו האופן; עמודים סרוקים עוברים דרך ה-OCR של המערכת.</td>
</tr>
</table>

### 5 · HTML — בונה עמודים וממשקים מבוסס AI, שמתחיל מתדריך עיצוב

תארו למה העמוד מיועד ולמי הוא מיועד. ה-AI מציע קודם **תדריך עיצוב** (design
brief) — משפט פתיחה, פלטת צבעים, טיפוגרפיה וכיווני סטייל — ולאחר מכן בונה
קובץ `.html` אחד ועצמאי בהתאם לפרמטרים האלה.

<img src="../assets/readme/html-restyle-motion.webp" alt="טיים-לאפס של GenOffice HTML משנה את העיצוב של דף הנחיתה של Lumen: בקשת Restyle אחת בפאנל הופכת את הדף הכהה של Midnight Studio לגרסת Solar Daybreak החמימה, בעוד כל קטע וכל התוכן נשארים במקומם" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: עמוד נחיתה שנוצר עבור מנורת שולחן סולארית בכיוון העיצובי הכהה Midnight Studio, מוצג בתצוגה המקדימה החיה עם פאנל ה-AI מסכם את העמוד שבנה"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="אותו עמוד נחיתה של Lumen, שעוצב מחדש על ידי ה-AI לכיוון החם Solar Daybreak: רקע בצבע נייר, כותרות בגופן serif ומבטא כתום, בשמירה על כל הקטעים וכל התוכן הכתוב"></td>
</tr>
<tr>
<td dir="rtl"><b>נוצר מפרומפט אחד</b> — hero בולט, כרטיסי פיצ'רים, תמחור וטופס הרשמה לרשימת המתנה בשביל Lumen, שנבנו בכיוון Midnight Studio. לחצו על כל אלמנט כדי לעצב אותו מחדש, לחיצה כפולה לעריכת טקסט, או החלפה לתצוגת קוד המקור של CodeMirror.</td>
<td dir="rtl"><b>אותו עיצוב, כיוון חדש</b> — בקשת <b>Restyle</b> אחת מחליפה את הפרמטרים של התדריך, והעמוד מתאים את עצמו: נייר חם, גופן serif עיתונאי, מבטא כתום-שמש, בלי לכתוב מחדש שום דבר. הציגו במסך מלא, או ייצאו כ-PDF או כמסמך Word אמיתי הניתן לעריכה.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: ממשק דשבורד אישי שנוצר לעצמאי/ת בתחום העיצוב, בסטייל 'לינן' חם, עם עמודת ניווט בצד שמאל, ברכה בגופן serif וארבעה כרטיסי מדדים"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: דוח נתונים על שוק הרכב החשמלי (EV) שנוצר בסטייל 'עיתון רחב' (broadsheet), עם כותרת ראשית בגופן serif, נתון כותרת של 17.3 מיליון ושורת סטטיסטיקות"></td>
</tr>
<tr>
<td dir="rtl"><b>מוקאפים לממשק</b> — נקודת ההתחלה "דשבורד אישי" הופכת פרסונה לפריסה עובדת: עמודת ניווט, ברכה, sparkline של שעות לחיוב, כרטיסי חשבוניות וניצולת — הכול HTML אמיתי שאפשר להעביר למפתח.</td>
<td dir="rtl"><b>סיפורי נתונים</b> — נקודת ההתחלה "דוח נתונים" בונה עיתון רחב בסגנון עיתונאי: כותרת ראשית בגופן serif, נתון כותרת אחד, שורת סטטיסטיקות מופרדת בקו, תרשימי SVG מוטבעים והערת מתודולוגיה.</td>
</tr>
</table>

### 6 · Markdown — עורך בלוקים מעל קובצי `.md` רגילים, עם Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: פסקה מסומנת מציגה חלונית קופצת Ask AI עם הנחיה מוקלדת וצ'יפים של הצעות כמו Polish,‏ Make more concise,‏ Expand ו-Fix grammar, וגם כפתורי Send now ו-Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown מציג מסמך הערות השקה עם טבלה, תרשים זרימה של Mermaid ורשימת משימות, עם פרומפטי הפתיחה של פאנל ה-AI בצד שמאל"></td>
</tr>
<tr>
<td dir="rtl"><b>שאלו את ה-AI על קטע מסומן</b> — סמנו כל קטע וצ'יפ <b>Ask AI</b> יופיע: הקלידו הנחיה או בחרו הצעה, שלחו אותה עכשיו, או העמידו בתור כמה שינויים מעוגנים והריצו אותם במעבר אחד. אותה נקודת כניסה קיימת בכל אחת מהאפליקציות.</td>
<td dir="rtl"><b>מוצג ויזואלית, נשמר כ-Markdown רגיל</b> — כותרות, רשימות, טבלאות, תמונות, בלוקי קוד ותרשימי Mermaid בעורך בלוקים מבוסס Tiptap, שנכתבים בחזרה כקובץ <code>.md</code> רגיל, עם ייצוא Markdown → Word שרץ באופן מקומי מלא.</td>
</tr>
</table>

**הערות מקושרות, בשיטת Obsidian.** `[[wiki links]]` נפתחים בלחיצה אל ההערה
שהם מציינים, הקלדת `[[` מציעה השלמה של שם הערה, ו-`![[…]]` מטמיע הערה או
תמונה בתוך הטקסט. פאנל **Backlinks** מפרט את כל ההערות המצביעות על ההערה
הפתוחה, ותצוגת **Graph** ממפה את הקישורים של ה-vault כולו.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · חיפוש — מצאו את הקובץ שעונה על השאלה, עם TypeSafe Jev

כל קובץ בתיקיית העבודה שלכם מאונדקס במכשיר: שמות, תיקיות והטקסט שחולץ
מקובצי Word,‏ Excel,‏ PowerPoint,‏ PDF,‏ Markdown ו-HTML, באינדקס טקסט
מלא של SQLite עם טוקניזציה שמותאמת ל-CJK. הפעילו את **Jev search reranking**,
ו-20 התוצאות המקומיות המובילות נשפטות על ידי
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
מודל System One שמחזיר ציון רלוונטיות מכויל אחד לכל מסמך בקריאה אחת, במקום
לייצר טקסט. הרשימה מסודרת מחדש לפי הציון הזה; אם הקריאה נכשלת או שפג הזמן
שהוקצב לה, הסדר המקומי נשאר.

<img src="../assets/readme/search-jev-motion.webp" alt="הקלטת מסך של מסך הבית של GenOffice: הקלדת laptop refresh policy מציגה תחילה מדיניות מטמון דפדפן, תוכנית לרענון המותג ולוח זמנים לרענון דשבורד, בעוד מסמך תקני הציוד מופיע אחרון; עמוד ההגדרות מציג את Jev search reranking מופעל תחת AI Media & Search עם ה-endpoint של TypeSafe; אותו חיפוש מציג לאחר מכן את מסמך תקני הציוד ראשון, עם תג Jev ליד מספר התוצאות" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="שתי רשימות תוצאות לשאילתה laptop refresh policy זו לצד זו: בלי Jev מובילים לוח הזמנים לרענון הדשבורד, תוכנית רענון המותג ומדיניות רענון מטמון הדפדפן, ומסמך תקני הציוד של החברה חמישי; עם Jev מסמך תקני הציוד, שקובע מחזור החלפה של שלוש שנים למחשבים ניידים, מופיע ראשון"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="הגדרות GenOffice, עמוד AI Media & Search: הבלוק Local file search עם המתג Jev search reranking, בחירת ה-endpoint בין OpenRouter ל-TypeSafe ושדה מפתח ה-API"></td>
</tr>
<tr>
<td dir="rtl"><b>אותן מילים, תשובות שונות</b> — ״laptop refresh policy״ תואם מילה במילה למדיניות רענון מטמון דפדפן, לתוכנית רענון מותג וללוח זמנים לרענון דשבורד, ולכן דירוג הטקסט המלא מציב אותם ראשונים. Jev קורא את הקטעים ומעביר לראש הרשימה את מסמך תקני הציוד, זה שקובע את מחזור ההחלפה של שלוש שנים. התג <b>Jev</b> ליד מספר התוצאות מראה מתי הסדר הגיע מהמודל.</td>
<td dir="rtl"><b>כבוי כברירת מחדל, מתג אחד להפעלה</b> — Settings → AI Media & Search → Local file search. בחרו OpenRouter או TypeSafe ישירות, הדביקו מפתח ולחצו על Test connection. רק כשהמתג פועל, קטעים מהתוצאות המובילות יוצאים מהמכשיר; האינדקס עצמו לעולם לא.</td>
</tr>
</table>

### 8 · Ask AI — הקבצים שסימנתם בכוכב, עם תשובות ומקורות

סמנו בכוכב את הקבצים שאתם עובדים איתם, ו-**Ask AI** במסך הבית מתייחס אליהם
כאל בסיס ידע. שאלו שאלה בשפה פשוטה; הסוכן מחפש בקבצים המסומנים בכוכב, קורא
את אלה שהוא צריך ועונה עם ציטוט אחרי כל טענה. לחצו על ציטוט והקובץ נפתח
באפליקציה המתאימה. צרפו קבצים לשאלה בגרירה, בהדבקה או מתפריט **+** — תמונות
נשלחות למודל כקלט חזותי — וכל שאלה נשמרת כשיחה נפרדת: עברו ביניהן, התחילו
חדשה, מחקו אחת; הרשימה נשמרת גם אחרי הפעלה מחדש.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="הקלטת מסך של Ask AI ב-GenOffice: השאלה quick summary, what drove our Q3 growth and how did Asia-Pacific perform מוקלדת במסך הבית; הסוכן קורא שני קבצים המסומנים בכוכב ועונה עם השקת Aurora X1 וההתרחבות באסיה-פסיפיק, כשאחרי כל טענה מופיע צ'יפ ציטוט עם שם הדוח הרבעוני או חוברת העבודה של המכירות האזוריות; לחיצה על הצ'יפ של חוברת העבודה פותחת אותה ב-Sheets כששורת Asia-Pacific מודגשת" width="100%">

Ask AI מחפש באותו אינדקס טקסט מלא שבמכשיר שבו משתמש
ה[חיפוש](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
וקורא קבצים עמוד אחר עמוד, כך שהמודל רואה רק את התוצאות ואת הקטעים שביקש,
דרך הספק שבחרתם. הוא יכול גם לקרוא ל-CLI המובנה `genoffice` כדי לבנות קבצים
שלמים; כל אחד מהם מופיע ככרטיס תוצר (artifact) מתחת לתשובה, ולחיצה פותחת
אותו.

### 9 · CLI — סוכן הקוד שלכם מפעיל את GenOffice, על המחשב שלכם

GenOffice מגיעה עם שורת פקודה `genoffice` ועם skill לסוכנים. התקינו את
ה-skill, ו-Claude Code,‏ Codex,‏ Cursor,‏ Gemini CLI,‏ GitHub Copilot,‏ OpenCode
או Windsurf יוכלו ליצור, להמיר, לקרוא ולערוך קבצי Office אמיתיים דרך אותם
מנועים שמפעילים את האפליקציות, בלי לפתוח חלון.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides מציג מצגת בת שמונה שקופיות על מערכת השמש שסוכן קוד בנה דרך שורת הפקודה genoffice: שקופית השער על הקנבס, שמונה תמונות ממוזערות בצד שמאל ופאנל ה-AI פתוח" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="שמונה השקופיות המרונדרות של מצגת מערכת השמש זו לצד זו: שער, ציר זמן של החקר, ארבעה מספרים מרכזיים, תרשים עמודות של קוטרי כוכבי הלכת, עולמות סלעיים מול ענקים, המספר הבולט 99.8% של השמש, רשת ארבעת הענקים ומסקנות"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="הגדרות GenOffice, עמוד Integrations: ה-skill של genoffice מותקן ב-Claude Code, עם כפתורי Install ליד Codex ו-Cursor"></td>
</tr>
<tr>
<td dir="rtl"><b>פרומפט אחד לסוכן שלכם</b> — ״בנו מצגת בת שמונה שקופיות על מערכת השמש.״ הסוכן קורא את ה-skill, כותב גיליון סטייל, מתווה ומפרט עמוד אחד לכל שקופית, מייצר את שתי התמונות עם <code>genoffice image</code>, ונותן ל-<code>genoffice slides check</code> לדחות כל דבר שגולש או חופף לפני ש-<code>genoffice create</code> מרכיב את ה-<code>.pptx</code> ו-<code>slides render</code> מחזיר PNG לכל שקופית להתרשמות.</td>
<td dir="rtl"><b>התקינו פעם אחת, מתוך הגדרות → שילובים</b> — GenOffice מציגה את סוכני הקוד שהיא מוצאת על המחשב הזה וכותבת את ה-skill לכל אחד שתבחרו. או הורידו את ה-skill כ-zip, או הריצו <code>npx skills add genspark-ai/genoffice</code>. הפקודות ותהליך העבודה המלא נמצאים ב<a href="#command-line-and-agent-skill">שורת הפקודה וה-skill לסוכנים</a>.</td>
</tr>
</table>

### 10 · MCP — אותם כלים דרך Model Context Protocol

כל פקודת `genoffice` היא גם כלי MCP. Claude Code,‏ Claude Desktop,‏ Cursor
וכל לקוח MCP אחר יכולים להפעיל בעצמם את `genoffice mcp`, בלי צורך להתקין
skill ובלי לפתוח חלון, ולקבל 29 כלים בתוספת מדריכי הפעולות כמשאבים
(resources). שרת HTTP שני בתוך האפליקציה מאפשר לסוכן לבנות מסמך Word
בלשונית עורך גלויה בזמן שאתם צופים.

<img src="../assets/readme/mcp-deck-motion.webp" alt="צילום מואץ של Claude Code בונה תדריך משקיעים בן שמונה שקופיות על אנרגיה מתחדשת דרך שרת ה-MCP של genoffice: מחפש איורים ותמונות, בודק כל תמונה מועמדת עם media, deck_start כותב את גיליון הסטייל והתווה, deck_page מוסיף עמוד מאומת אחד בכל פעם, deck_build מרכיב את קובץ ה-.pptx ו-slides_render מחזיר תמונה של כל שקופית; המצגת המוגמרת נפתחת לאחר מכן ב-GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides מציג את מצגת Renewable Energy 2026 בת שמונה השקופיות ש-Claude Code בנה דרך שרת ה-MCP של genoffice: שקופית השער עם תצלום של חוות רוח על הקנבס ושמונה תמונות ממוזערות בצד שמאל"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="הגדרות GenOffice, עמוד Integrations, חלק ה-MCP: פקודת claude mcp add בשורה אחת עבור Claude Code, בלוק ה-JSON עבור Cursor,‏ Claude Desktop ולקוחות MCP אחרים, ואפשרות שרת ה-HTTP המקומי מתחת"></td>
</tr>
<tr>
<td dir="rtl"><b>פרומפט אחד, 38 קריאות לכלים, בלי shell</b> — ״בנו תדריך משקיעים בן שמונה שקופיות על אנרגיה מתחדשת ב-2026, עם תמונה אמיתית על השער ובכל מקום שתמונה עוזרת.״ הסוכן מושך את האיורים והתמונות עם <code>search</code>, שואל את <code>media</code> אם כל תמונה מועמדת היא תצלום אמיתי, קורא ל-<code>deck_start</code> עם גיליון סטייל ותווה, ואז <code>deck_page</code> פעם אחת לכל שקופית; כל עמוד נבדק מול התווה והפלטה לפני שהוא נשמר, <code>deck_build</code> מרכיב את ה-<code>.pptx</code>, <code>slides_audit</code> מחפש גלישות, <code>slides_render</code> מחזיר PNG לכל שקופית כתוכן תמונה שהמודל יכול להסתכל עליו, ו-<code>deck_replace</code> מתקן את שלושת העמודים שלא מצאו חן בעיניו.</td>
<td dir="rtl"><b>התחברו פעם אחת, מתוך הגדרות → שילובים</b> — העתיקו את שורת <code>claude mcp add</code> עבור Claude Code, או את בלוק ה-JSON אל Cursor,‏ Claude Desktop או כל לקוח MCP אחר. אפשרות B מפעילה את שרת ה-HTTP המקומי עבור עורך ה-Word הגלוי. שתיהן מתוארות ב<a href="#mcp-server">שרת MCP</a>.</td>
</tr>
</table>

### 11 · קבצים ישנים — גם `.doc`, `.xls` ו-`.ppt` משנות ה-2000 נפתחים

קובץ `.doc` של Word 97–2003, קובץ `.xls` של Excel או קובץ `.ppt` של PowerPoint נפתח כעותק מומר בפורמט `.docx`, `.xlsx` או `.pptx` שנוצר במחשב שלך; הקובץ המקורי לעולם אינו משתנה. תמונות, טבלאות, נוסחאות, תבניות מספרים, מילויים ופריסה נשמרים. מה כל פורמט שומר ועל מה הוא מוותר מפורט ב[קבצים ישנים וקובצי ODF נפתחים כעותקים מומרים](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="הילוך מהיר של GenOffice פותח קובצי .ppt, .doc ו-.xls של דוח שנתי בדיוני משנת 2004, ולאחר מכן שקופית אחת המוצגת ב-PowerPoint לצד המצגת המומרת ב-GenOffice" width="100%">

### 12 · לוח לבן — ממשפט אחד לתרשים, וה-AI ממשיך לערוך אותו

תארו מערכת, תהליך או צוות, וה-AI מצייר אותם על הלוח כאובייקטים שאפשר להזיז ולעצב מחדש: תרשימי זרימה, מסלולים, תרשימים ארגוניים, מפות חשיבה, ארכיטקטורות בשכבות ותרשימי רצף. בקשו שוב והוא צובע מחדש, מזיז, מחבר או מוסיף הערות למה שכבר נמצא שם. שרטוטי Visio `.vsdx` נפתחים כאובייקטים הניתנים לעריכה, קובצי Mermaid, draw.io ו-Excalidraw מיובאים, והלוח מיוצא ל-PNG, SVG, PDF או Visio — או נכנס ישירות לעמוד ב-Docs או לשקופית ב-Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="צילום מואץ של הלוח הלבן ב-GenOffice: משפט אחד בפאנל ה-AI הופך לתרשים ארכיטקטורה בארבע שכבות של חנות מקוונת; בקשה שנייה צובעת את נתיב התשלום בכתום ומוסיפה פתקית; לאחר מכן פאנל הייצוא מוסיף את הלוח למצגת Slides חדשה" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="הלוח הלבן ב-GenOffice: תרשים הארכיטקטורה עם נתיב התשלום בכתום ופתקית, לצד פאנל ה-AI שמציג את השינויים שהוחלו"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: מצגת חדשה שבשקופית הראשונה שלה תמונת התרשים מהלוח הלבן"></td>
</tr>
<tr>
<td><b>עריכה בבקשה</b> — "צבע בכתום את כל מה שנמצא בנתיב התשלום והוסף פתקית ליד התרשים." התשובה מפרטת מה ישתנה (<i>Edit 4 · Add 1</i>) ושום דבר לא זז עד שמחילים.</td>
<td><b>מהלוח למצגת</b> — Export board → Insert into Slides מציב תמונה של הלוח בשקופית. אותו פאנל מייצא PNG, SVG, PDF ו-Visio <code>.vsdx</code>.</td>
</tr>
</table>

## למה GenOffice

- **קוד פתוח**, ברישיון Apache-2.0, מפותח בפומבי ב-GitHub.
- **שלך להרצה.** אפליקציות מקוריות ל-macOS, Windows ו-Linux; הקבצים נשארים
  על הדיסק שלך וכל פעולת עריכה, שמירה והמרה מתבצעת על המחשב שלך.
- **קבצי Office אמיתיים.** קבצי `.docx`, `.xlsx` ו-`.pptx` מקוריים, בשמירה על
  הבייטים: החלקים בקובץ שלא נגעת בהם מועתקים כמו שהם בדיוק.
- **AI שעורך את המסמך עצמו.** מעקב שינויים ב-Docs, נוסחאות וגרפים חיים
  ב-Sheets, שקופיות המצוירות ישירות על הקנבס, כל תור של ה-AI הוא תמונת מצב
  שאפשר לחזור אליה.
- **המודל שלך, המפתח שלך.** התחברו עם Genspark, או הביאו מפתח משלכם
  ל-Claude, OpenAI, Gemini, DeepSeek ועוד, כולל שרתים מקומיים וכל endpoint
  תואם-OpenAI.
- **PDF שמטופל כמו שצריך.** ערכו טקסט ישירות בתוך העמוד, והמירו PDF ל-Word,
  Excel או PowerPoint במכשיר עצמו, עם OCR מובנה למסמכים סרוקים.
- **גם Markdown ו-HTML**, עם אותו פאנל AI וייצוא מקומי ל-Word.
- **חיפוש שמוצא את התשובה, לא את מילת המפתח.** חיפוש טקסט מלא בכל מסמך
  בתיקיות שלך, באינדקס שנבנה על המכשיר, עם דירוג מחדש אופציונלי על ידי
  TypeSafe Jev, מודל השיפוט מסוג System One.
- **Ask AI על פני הקבצים שלך.** סמנו בכוכב את הקבצים החשובים ושאלו שאלות
  בשפה פשוטה; כל תשובה מצטטת את הקובץ שממנו הגיעה, במרחק לחיצה אחת.
- **Skills.** skills מוכנים או `SKILL.md` משלך, מצורפים מתפריט **+** בכל חלונית AI.
- **ניתן לסקריפטים.** שורת פקודה `genoffice`, skill לסוכנים ושרת MCP
  מעמידים כל מנוע לרשות Claude Code,‏ Claude Desktop,‏ Codex,‏ Cursor וסוכנים
  אחרים, עדיין על המכשיר.
- **חינם**, גם ליחידים וגם לצוותים.

## ספקי ה-AI

**התחברות עם Genspark** לא מצריכה שום הגדרה: קריאות המודל עוברות דרך
ה-proxy של Genspark (משפחות Claude,‏ GPT ו-Gemini), והסוכנים מקבלים חיפוש
רשת ותמונות, יצירת תמונות, וניתוח תמונה/אודיו/וידאו.

**או הביאו מפתח משלכם.** בתפריט Settings → AI מופיעים Claude,‏ OpenAI,‏
Gemini,‏ DeepSeek,‏ Kimi,‏ GLM,‏ Qwen,‏ Doubao,‏ MiniMax,‏ Grok,‏ Mistral,‏
OpenRouter,‏ Requesty,‏
Opper,‏
Cheaper Inference,‏
Atlas Cloud,‏
SiliconFlow,‏
PPIO,‏
Command Code ו-OpenCode Zen/Go, ובנוסף שדה מותאם אישית לכל endpoint
תואם-OpenAI (כתובת בסיס + מפתח), כולל שרתי מודלים מקומיים. לחיפוש ולמדיה יש
ספקים נפרדים לפי יכולת תחת **AI Media & Search**: Serper,‏ Serply,‏ SearchApi,‏ Tavily,‏
Parallel,‏ Keenable,‏ Exa או Firecrawl לחיפוש
ברשת, ו-OpenAI,‏ Gemini,‏ Doubao/Seedream,‏ GLM,‏ Grok,‏ Qwen,‏ MiniMax,‏ Stability,‏ FLUX או
כל endpoint תמונות תואם-OpenAI ליצירת תמונות ולניתוח תמונה/וידאו, ובנוסף
DeepSeek V4.1 Flash לניתוח תמונות.

**TypeSafe Jev** מדרג מחדש את חיפוש הקבצים במסך הבית. תחת **AI Media & Search →
Local file search**, הפעילו את Jev search reranking ובחרו endpoint:
[OpenRouter](https://openrouter.ai/typesafe) (המודל `typesafe/jev-1.13`) או
ה-API של TypeSafe עצמה. המפתח נשמר רק במכשיר הזה. האפשרות כבויה כברירת מחדל;
כשהיא פועלת, קטעים מ-20 התוצאות המקומיות המובילות נשלחים לשיפוט, ושום דבר אחר
לא עוזב את המחשב.

**Parallel** עובד בלי חשבון: ה-Search MCP החינמי שלו (עם הגבלת קצב) הוא
חיפוש הרשת שמוגדר כברירת מחדל בכל פעם שלא הוגדרו התחברות ל-Genspark או מפתח
חיפוש, והוא רץ לפני גירוד התוצאות מ-DuckDuckGo. בחרו ב-Parallel תחת Web
search והזינו מפתח [Parallel](https://platform.parallel.ai/) כדי להשתמש
ב-Search API במקום זאת. גם Keenable לא דורש מפתח; מפתח רק מעלה את מגבלות
הקצב.

כל החבילה מגיעה עם ערכות עיצוב בהיר, כהה ומצב מערכת. ערכות העיצוב משנות רק
את מה שמוצג על המסך: קבצים מיוצאים, מודפסים ונשמרים תמיד שומרים על הצבעים
המקוריים של המסמך.

## <a id="skills"></a>Skills

Skill הוא קובץ `SKILL.md` שמסביר ל-AI איך לבצע היטב משימה אחת: דוח שבועי, NDA, מערך שיעור.
GenOffice מגיע עם אוסף כזה ומקבל גם skills משלך, באותו פורמט שבו משתמשים סוכני הקוד.

- **הגדרות ← Skills.** **התקן** skill מומלץ, או **ייבא** תיקייה, zip או `SKILL.md` יחיד. בייבוא לא מורץ דבר. לשונית **הכול** מציגה את כל הקטלוג המומלץ במקום אחד, עם תיאורים בשפת האפליקציה.
- **בשיחה.** פתח את תפריט **+** ליד תיבת ההקלדה בכל חלונית AI, בחר **Skills**, סמן אחד ושלח. ה-skill מצורף להודעה הזו בלבד.

---

## <a id="command-line-and-agent-skill"></a>שורת הפקודה וה-skill לסוכנים

כל מה שהאפליקציות יכולות לעשות לקובץ, שורת הפקודה `genoffice` יכולה לעשות
מהטרמינל: לבדוק, להמיר, ליצור, לקרוא ולערוך Word,‏ Excel,‏ PowerPoint,‏ PDF,‏
Markdown ו-HTML על אותם מנועים, ללא ממשק גרפי. היא מותקנת יחד עם GenOffice,
לא דורשת סביבת הרצה משלה, ולעולם לא שולחת מסמך לשום מקום. יחד עם **ה-skill
לסוכנים** המצורף, היא הופכת סוכן קוד לעובד מסמכים שמייצר קבצי Office אמיתיים
במקום קירובים ב-Markdown.

**עובד עם:** Claude Code,‏ Codex,‏ Cursor,‏ Gemini CLI,‏ GitHub Copilot,‏
OpenCode ו-Windsurf ישר מהקופסה, עם כל סוכן אחר שקורא skills, וגם, דרך
[שרת ה-MCP](#mcp-server), עם Claude Desktop וכל לקוח MCP.

### התקנת ה-skill

| איך                                    | מה קורה                                                                                                                                             |
| -------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------- |
| **הגדרות → שילובים** באפליקציה         | מציג את הסוכנים שנמצאו על המחשב הזה; לחיצה אחת כותבת את ה-skill לכל אחד שתבחרו. כפתור **Update** מופיע כשגרסת GenOffice חדשה מגיעה עם skill מעודכן. |
| **הורדה כ-zip** באותו העמוד            | המבנה ש-claude.ai, אפליקציות Claude לדסקטופ ועוזרים אחרים מקבלים כ-skill שהועלה.                                                                    |
| `npx skills add genspark-ai/genoffice` | מתקין מהמאגר הזה לכל סוכן שתומך ב-skills.                                                                                                           |

לאחר מכן פתחו צ'אט חדש ובקשו מסמך. ה-skill מלמד את הסוכן מתי לפנות
ל-`genoffice`, איך לקרוא קובץ לפני שעורכים אותו, ואיך לבדוק את העבודה של
עצמו.

### התחלה מהירה מהטרמינל

```bash
genoffice --version
genoffice info report.docx --json                  # headings and blocks; or sheets, slides, pages
genoffice convert report.md --to pdf               # md/html/docx/xlsx/pptx → pdf, pdf → docx/xlsx/pptx/md/html, odt/ods/odp → docx/xlsx/pptx, doc/dot → docx, ppt → pptx, …
genoffice create --type docx --from notes.md --out notes.docx
genoffice create --type xlsx --from table.json --out sales.xlsx   # "=SUM(B2:B9)" cells stay live formulas
genoffice docs read report.docx --range 0-9 --json # then `docs apply --ops edits.json` edits in place
genoffice docs compare original.docx revised.docx --out redline.docx   # the differences as tracked Word revisions
genoffice render report.docx --out shots/          # one PNG per page, to look at what you made
genoffice open sales.xlsx                          # hand the result to the editor
```

כל פקודה מדפיסה סיכום בשורה אחת, או אובייקט JSON יחיד עם `--json`. השינויים
אטומיים: פעולה שנדחתה משאירה את הקובץ ללא שינוי וחוזרת עם שגיאה מנחה.
`genoffice help` מציג את מערך הפקודות הנוכחי; התיעוד המלא נמצא
ב-[packages/cli/README.md](../../packages/cli/README.md).

### מה הסוכן מריץ בפועל

מצגת מערכת השמש ב[הדגמה](#demo) נוצרה מפרומפט אחד ב-Claude Code. מאחורי
הקלעים, הסוכן עקב אחרי תהליך העבודה המדורג של ה-skill, וה-CLI בדק כל שלב
לפני שהשלב הבא התחיל:

```bash
genoffice capabilities --json                        # which cloud tools GenOffice has configured
genoffice guide slides design                        # the deck workflow and layout library
genoffice image "the eight planets in a row …" --aspect 16:9 --out deck/assets/cover.jpg
genoffice slides check deck/outline.json --json      # 8 pages, no findings
genoffice slides check deck/pages/01.json --json     # builds one slide, audits overflow and overlap
…                                                    # one page file per slide, fixed until each check is clean
genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/solar-system.pptx --json
genoffice slides render deck/solar-system.pptx --out deck/shots --json
genoffice slides audit deck/solar-system.pptx --json    # 8 slides, no layout issues
genoffice slides replace deck/solar-system.pptx --slide 4 --spec deck/pages/05.json --json
genoffice open deck/solar-system.pptx
```

שום קריאה למודל לא מתבצעת בתוך `genoffice`: הסוכן חושב, ה-CLI בונה ובודק,
והתוצאה נפתחת ב-GenOffice או ב-PowerPoint כקובץ `.pptx` רגיל.

### <a id="mcp-server"></a>שרת MCP

אותן פקודות זמינות ככלי [Model Context Protocol](https://modelcontextprotocol.io)
עבור עוזרים שלא יכולים להריץ טרמינל, או שהייתם מעדיפים לא לתת להם אחד. יש
שתי דרכים להתחבר, שתיהן מוצגות עם קטעי קוד מוכנים להעתקה ב-**הגדרות →
שילובים → MCP**:

| דרך                              | מה זה                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **A ·‏ `genoffice mcp`** (מומלץ) | שרת stdio שהעוזר מפעיל בעצמו; אין צורך ש-GenOffice יהיה פתוח. כלי אחד לכל פקודה (`info`,‏ `convert`,‏ `create_docx`,‏ `create_xlsx`,‏ `create_pptx`,‏ `create_pdf`,‏ `docs_read` / `docs_apply` / `docs_check`,‏ `sheet_*`,‏ `slides_*`,‏ `render`,‏ `guide`,‏ `search`,‏ `image`,‏ `media`,‏ `open`) ובנוסף תהליך המצגת המדורג `deck_start` → `deck_page` → `deck_build` → `deck_replace`. פעולות, מפרטים ו-Markdown מועברים ישירות בקריאה, כך שגם לקוח בלי מערכת קבצים עובד. |
| **B · שרת HTTP מקומי**           | רץ בתוך אפליקציית GenOffice בכתובת `http://127.0.0.1:3093/mcp` (Streamable HTTP, עם SSE ישן לתאימות). הכלים שלו מפעילים לשונית עורך Word גלויה: `create_session`,‏ `insert_content`,‏ `replace_blocks`,‏ `apply_ops`,‏ `read_document`,‏ `save_session`, ואתם צופים במסמך מקבל צורה. כבוי כברירת מחדל; הפעילו אותו באותה חלונית הגדרות.                                                                                                                                        |
| **C ·‏ `genoffice mcp --http`**  | מערך הכלים של stdio כשרת Streamable HTTP ללקוחות במחשבים אחרים: קונטיינר, sandbox או מחשב משותף ברשת שלכם. הקבצים עוברים יחד עם הקריאות: `PUT /files/<name>` מעלה קובץ ומחזיר URL, כל פרמטר `file` מקבל כתובת http(s), וכלי שכותב קובץ מחזיר אותו ככתובת להורדה ובנוסף, כשהוא קטן, את הבייטים כמשאב MCP. ‏`--host 0.0.0.0` פותח אותו לרשת, ו-`--token` מגן עליו.                                                                                                               |

```bash
# Claude Code
claude mcp add --transport stdio genoffice -- genoffice mcp
```

```jsonc
// Cursor, Claude Desktop or any other MCP client
{ "mcpServers": { "genoffice": { "command": "genoffice", "args": ["mcp"] } } }
```

```bash
# On the machine that has GenOffice (private network; add --token for a shared box)
genoffice mcp --http 3093 --host 0.0.0.0 --token "$GENOFFICE_MCP_TOKEN"

# From the client: upload, then use the URL wherever a tool takes a file
curl -T report.docx -H "Authorization: Bearer $GENOFFICE_MCP_TOKEN" http://server:3093/files/
#   → { "url": "http://server:3093/files/<id>/report.docx", ... }
#   docs_read({ "file": "http://server:3093/files/<id>/report.docx" })
#   docs_apply(...) → output_url, downloadable with curl -o
```

דרך HTTP כל סשן מקבל תיקיית עבודה זמנית פרטית, נתיבים יחסיים ותיקיות מצגת
נפתרים בתוכה, `open` אינו מוצע, וכש-`GENOFFICE_ALLOWED_ROOTS` לא מוגדר הכלים
אינם יכולים לצאת ממאגר הקבצים של השרת עצמו. `render`,‏ `convert` ל-PDF
ו-`create_pdf` עדיין מפעילים תהליך GenOffice נסתר, ולכן מארח ללא ממשק גרפי
צריך שהאפליקציה תהיה מותקנת בו וגם תצוגה וירטואלית (`xvfb-run`).

`genoffice` כאן הוא ה-CLI המצורף בתוך האפליקציה (ב-macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; חלונית
ההגדרות מציגה את הנתיב המדויק להתקנה שלכם). השרת נושא הוראות תהליך עבודה
משלו וחושף את מדריכי הפעולות כמשאבי `genoffice://guide/*`, כך שאין צורך
ב-skill; ה-skill ושרת ה-MCP יכולים להתקיים זה לצד זה, והעוזר בוחר אחד
מהם. יכולות הענן (`search`,‏ `image`,‏ `media`) עדיין עוברות דרך הספק
שהוגדר ב-GenOffice; כל השאר רץ מקומית, ו-`GENOFFICE_ALLOWED_ROOTS` מגביל
כל כלי לתיקיות שציינתם.

מצגת האנרגיה המתחדשת ב[הדגמה](#demo) היא איך שנראה פרומפט אחד ב-Claude Code
עם שרת ה-MCP של `genoffice` בלבד מחובר, מצד הפרוטוקול:

```text
capabilities · guide(slides, spec) · guide(slides, design)
search(query) ×4                         → IEA, BNEF and IRENA figures for the slides
search(query, images) ×7 · media(url, ask) ×7
                                         → candidate photos, each one checked to be a real photograph
deck_start(dir, style, outline)          → outline checked: 8 pages to write
deck_page(dir, 0, page) … deck_page(dir, 7, page)
                                         → each page checked against the outline and the palette; one page sent again
deck_build(dir, out)                     → renewables-2026.pptx, no image failures
slides_audit(file) · slides_render(file, out)
                                         → no layout findings; 8 PNGs come back as image content
deck_replace(dir, n, page) ×3 · slides_render(file, out)
                                         → three pages fixed after looking at the renders
```

שלושים ושמונה קריאות, כשלוש עשרה דקות, והעוזר מעולם לא נגע בטרמינל: האיורים,
התמונות, כל המדריכים, הבדיקות והרינדורים עברו כתוצאות של קריאות לכלי MCP. רק
`search` ו-`media` יצאו מהמכונה, אל הספק המוגדר ב-GenOffice.

## <a id="download"></a>הורדה

| פלטפורמה                             | דרישות                                                    | הורדה                                                                                           |
| ------------------------------------ | --------------------------------------------------------- | ----------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                                 | [הגרסה האחרונה של `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)     |
| **macOS** — Intel (x64)              | macOS 11+                                                 | [הגרסה האחרונה של `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)       |
| **Windows** (x64, רוב המחשבים)       | Windows 10+, Intel/AMD                                    | [הגרסה האחרונה של מתקין `-x64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** על Arm (ARM64)           | Windows 11 על Arm (Snapdragon X ומעבדים דומים)            | [הגרסה האחרונה של מתקין `-arm64.exe`](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64,‏ glibc 2.34+‎ (Ubuntu 22.04 ואילך)                | [הגרסה האחרונה של `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)             |
| **Linux** — Fedora / RHEL / openSUSE | x86_64,‏ glibc 2.34+‎ (Fedora 35+,‏ RHEL 9+,‏ Leap 15.6+) | [הגרסה האחרונה של `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)             |
| **Linux** — הפצות אחרות              | x86_64,‏ glibc 2.34+‎, FUSE 2                             | [הגרסה האחרונה של `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)        |

כל הבנייות (builds) מגיעות מ-`main`; מתקיני macOS ו-Windows חתומים
דיגיטלית. גרסאות ישנות יותר נמצאות בעמוד
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>התקנה ב-Linux</b></summary>

קובץ ה-deb מותקן באמצעות apt — הוא מוריד את יחסי התלות ומוסיף את GenOffice
לתפריט האפליקציות:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

ב-Fedora, במשפחת RHEL או ב-openSUSE, התקינו במקום זאת את קובץ ה-rpm:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

חבילות ה-deb וה-rpm מוסיפות גם תבניות ריקות ל-Dolphin של KDE Plasma: לחיצה
ימנית בתוך תיקייה → **Create New** מציגה את _GenOffice Document_,‏
_GenOffice Spreadsheet_ ו-_GenOffice Presentation_. הן נמצאות
ב-`/usr/share/templates` ומוסרות יחד עם החבילה.

ה-AppImage רץ במקומו: התקינו את סביבת ההרצה FUSE 2
(`sudo apt install libfuse2`; ב-Ubuntu 24.04 שם החבילה הוא `libfuse2t64`),
הפכו את הקובץ להרצה (executable), ואז הריצו אותו:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

ב-Chromebook, החבילות האלה רצות בתוך סביבת הלינוקס (Crostini) — הפרטים ב-[docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## איך זה עובד

שבע אפליקציות Electron — Docs,‏ Sheets,‏ Slides,‏ PDF,‏ Markdown,‏ HTML
ומעטפת הכרטיסיות (shell) — חולקות שכבת מנוע אחת של חבילות TypeScript
טהורות, בתוספת sidecar ב-Rust לקובצי `.xlsx`. הקובץ המקורי הוא תמיד מקור
האמת: שינויים מוחלים כתיקונים (patches) מדויקים וממוקדים, וכל מה שהעורך לא
נגע בו שורד את המסע הלוך ושוב ללא כל שינוי.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

סיור חבילה-אחר-חבילה (מנועי docx/pptx,‏ `pdf2docx`,‏ `html2docx`, ליבת
הסוכן והספקים) נמצא ב-[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>קבצים ישנים וקובצי ODF נפתחים כעותקים מומרים

פורמטים ש-GenOffice לא יכולה לכתוב אליהם בחזרה — קובצי Word ישנים
`.doc`/`.dot`, קובצי Hancom ‏`.hwp`/`.hwpx`, קובצי Excel 97 ‏`.xls`,‏
`.tsv`, קובצי PowerPoint ישנים `.ppt` ומשפחת OpenDocument ‏(`.odt`,‏
`.ott`,‏ `.ods`,‏ `.ots`,‏ `.odp`,‏ `.otp`) — הם ייבוא, לא קבצים
מקוריים.
פתיחה של קובץ כזה ממירה אותו במחשב שלכם לעותק `.docx`,‏ `.xlsx` או `.pptx`
ופותחת את העותק; המקור לא נקרא שוב ולעולם לא נכתב.

- Docs ו-Slides שואלים קודם איפה לשמור את העותק (כברירת מחדל, קובץ
  `.docx`/`.pptx` אח לצד המקור), כך שכל שמירה בהמשך נכתבת לשם. קובץ `.ppt`
  מומר יחד עם המאסטרים, גאומטריית הצורות, המילויים, התמונות ועיצוב הטקסט
  שלו, כך שהמצגת נראית כפי ש-PowerPoint הציג אותה; הערות דובר, אנימציות,
  מעברים והיפר-קישורים עדיין לא מועברים.
- Sheets פותחת מיד את חוברת העבודה המומרת ומנתבת את השמירה הראשונה דרך
  Save As לקובץ `.xlsx` חדש. `.csv` הוא היוצא מן הכלל: הוא שומר על זהותו,
  והשמירה כותבת את הערכים בחזרה ל-`.csv`, כמו ב-Excel.
- ההמרה היא חד-כיוונית ועלולה להשמיט תכונות שקיימות בפורמט המקור אבל לא
  ב-OOXML. עבור `.doc`,‏ `.ppt`,‏ `.hwp` ופורמטי ה-ODF מוצגת תיבת אישור
  שמציינת זאת; סמנו את ״Convert without asking next time״ כדי לדלג עליה,
  והאפשרות ״Ask before converting legacy files״ תחת Settings → General
  מחזירה אותה.

## פיתוח

```bash
npm install
npm run fixtures     # generate test .docx fixtures
npm test             # engine + app unit tests (docs/sheets/slides need no display)
npm run typecheck    # tsc --noEmit across every workspace
npm run dev          # all six editors + shell against Vite dev servers
npm run dev:docs     # a single app (same pattern works per workspace)
npm run dist:mac     # package macOS dmg (regenerates third-party notices)
npm run dist:win     # package Windows nsis installer
npm run dist:linux   # package Linux AppImage + deb + rpm
```

אפליקציית ה-sheets דורשת בנוסף toolchain של Rust בשביל ה-sidecar של
ה-xlsx (`cargo` נגיש ב-PATH); `npm run build -w @genoffice/sheets` מקמפל
אותו אוטומטית. ראו [CONTRIBUTING.md](../../CONTRIBUTING.md) לבדיקות שכל
שינוי חייב לעבור ולאופן שבו pull requests מתקבלים.

## קהילה

GenOffice נמצאת בפיתוח פעיל, והמשוב שלכם מעצב אותה.

- **דווחו על באג או בקשו פיצ'ר** ב-
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **הצטרפו לצ'אט הקבוצתי של GenOffice** ב-
  [GenTeam](https://genoffice.ai/join) כדי לדבר עם הצוות ועם משתמשים אחרים.
- **עקבו אחרי [@merrickbuilds](https://x.com/merrickbuilds) ב-X** להערות
  גרסה, הדגמות ומה שנבנה בהמשך.
- **תנו כוכב (star) למאגר** אם GenOffice שימושית לכם — זו הדרך הטובה ביותר
  לתמוך בפרויקט.

## שאלות נפוצות

<details>
<summary><b>האם GenOffice חינמית?</b></summary>

כן. GenOffice חינמית ובקוד פתוח, בהתאם לרישיון Apache-2.0 — אין תקופת
ניסיון ואין מסלול בתשלום לאפליקציות עצמן.

</details>

<details>
<summary><b>האם GenOffice יכולה לפתוח קבצי Microsoft Word,‏ Excel ו-PowerPoint?</b></summary>

כן. GenOffice פותחת ושומרת קבצי `.docx`,‏ `.xlsx` ו-`.pptx` מקוריים.
השמירה נעשית בשמירה על הבייטים: חלקים בקובץ שלא נגעתם בהם נכתבים בחזרה בית
לבית, כך שהמסמכים ממשיכים לעבוד ב-Microsoft Office.
גם קובצי `.doc`/`.dot`,‏ `.xls` ו-`.ppt` ישנים נפתחים, כעותקים מומרים
בפורמט `.docx`/`.xlsx`/`.pptx` — ראו [קבצים ישנים וקובצי ODF נפתחים כעותקים
מומרים](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>האם GenOffice עובדת באופן לא מקוון?</b></summary>

עריכת מסמכים מתבצעת באופן מקומי מלא — קבצים לעולם לא עוזבים את המכשיר שלכם
כדי להיפתח, להיערך, להישמר או להיות מומרים. תכונות ה-AI (סוכנים, חיפוש,
כלי תמונה) דורשות חיבור לרשת, עם התחברות ל-Genspark או עם מפתח API של מודל
משלכם.

</details>

<details>
<summary><b>האם GenOffice יכולה לערוך קבצי PDF?</b></summary>

כן — עריכה אמיתית של טקסט ותמונות ב-PDF, שכותבת מחדש את זרם התוכן של העמוד
עם שימור הגופנים המקוריים, ולא באמצעות הערות כיסוי.

</details>

<details>
<summary><b>האם GenOffice יכולה להמיר PDF ל-Word,‏ Excel או PowerPoint?</b></summary>

כן — הכול באופן מקומי במכשיר: חילוץ תווים באמצעות PDFium, בשילוב ניתוח
פריסה מבוסס גאומטריה, בלי שירות cloud ובלי העלאה. גם עמודים סרוקים מכוסים:
ב-macOS וב-Windows ה-OCR של המערכת קורא אותם, כך שהם מומרים לטקסט הניתן
לעריכה במקום לתמונת עמוד.

</details>

<details>
<summary><b>האם אפשר להשתמש במודל AI או במפתח API משלי?</b></summary>

כן. מעבר להתחברות ל-Genspark שאינה דורשת מפתח, GenOffice מאפשרת להביא מפתח
משלכם עבור Claude,‏ OpenAI,‏ Gemini,‏ DeepSeek,‏ Kimi,‏ GLM,‏ Qwen,‏ Doubao,‏
MiniMax,‏ Grok,‏ Mistral,‏ OpenRouter,‏ Requesty,‏ Opper,‏ Cheaper Inference,‏ Atlas Cloud ו-OpenCode Zen/Go, וכן כל endpoint
תואם-OpenAI — כולל שרתי מודלים מקומיים. חיפוש, יצירת תמונות וניתוח
תמונה/וידאו דורשים מפתחות נפרדים תחת Settings → AI Media & Search.

</details>

<details>
<summary><b>האם אפשר לכבות את פאנל ה-AI?</b></summary>

כן. בתפריט Settings → AI מופיע מתג **Show the AI sidebar**. כשהמתג כבוי, כל
העורכים מסתירים את סרגל הצד; מסמכים חדשים מפסיקים לפתוח אותו מאליהם. פעולת
AI מפורשת — כפתור ברצועה (ribbon) או פריט בתפריט — עדיין פותחת את הפאנל עבור
אותו מסמך, וסגירתו מחזירה למצב המוסתר.

</details>

<details>
<summary><b>האם GenOffice יכולה להמיר HTML ל-Word?</b></summary>

כן — פעולת Export as Word באפליקציית ה-HTML מייצרת קובץ `.docx` מקורי
הניתן לעריכה, הכול באופן מקומי במכשיר. העמוד מוצג באמצעות Chromium המובנה
ומצטמצם למבני Word אמיתיים: כותרות, פסקאות, רשימות, טבלאות, כרטיסים, שורות
KPI, שדות טופס ורקעי עמוד; רק אלמנטים ויזואליים שאין להם מקביל ב-Word
(תרשימים, אייקונים, תיבות מעוצבות) מוטבעים כתמונות.

</details>

<details>
<summary><b>האם אפשר להפעיל את GenOffice מתוך Claude Code,‏ Codex,‏ Cursor או מסקריפט?</b></summary>

כן. GenOffice מתקינה שורת פקודה `genoffice` שמריצה את אותם מנועים ללא ממשק
גרפי: בדיקה, המרה, יצירה, קריאה ועריכה של מסמכים מהטרמינל או מסקריפט, עם
פלט `--json` לתוכנות. ה-skill המצורף לסוכנים מלמד את Claude Code,‏ Codex,‏
Cursor,‏ Gemini CLI,‏ GitHub Copilot,‏ OpenCode ו-Windsurf להשתמש בה; התקינו
אותו מתוך **הגדרות → שילובים**. ראו
[שורת הפקודה וה-skill לסוכנים](#command-line-and-agent-skill).

</details>

<details>
<summary><b>האם GenOffice אוספת מידע?</b></summary>

בגרסאות הרשמיות הארוזות נשלח כברירת מחדל מידע אנליטי מוגבל על השימוש,
ואפשר לבטל את הדיווח בכל עת תחת Settings → General. הנתונים האנליטיים
לעולם לא כוללים תוכן מסמכים, שמות קבצים, נתיבי קבצים, זהות חשבון או כתובות
אימייל. לפירוט המלא של האירועים והנתונים המדווחים ראו
[GenOffice Privacy](../../PRIVACY.md).

</details>

## אבטחה

ראו את [SECURITY.md](../../SECURITY.md) למדיניות האבטחה של התהליכים (בידוד
ה-renderer בסביבת sandbox, אימות IPC, חסימת קישורים חיצוניים) ולמודלי האיום
עבור תוכן שנוצר על ידי AI.

## תודות

GenOffice לא הייתה יכולה להתקיים בלי הפרויקטים הבאים בקוד פתוח:

- [Electron](https://www.electronjs.org/) — סביבת ההרצה לדסקטופ של כל
  האפליקציות.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — ליבת
  ממשק הגיליונות האלקטרוניים ש-Sheets מבוססת עליה ומרחיבה.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, מגיע
  ארוז באמצעות [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) —
  מנוע זרם התוכן שמאחורי עריכת הטקסט והתמונות האמיתית ב-PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) ו-
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — הצגת PDF
  (rendering) והרכבת מסמכים.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  עורכי הבלוקים ב-Docs וב-Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — עורך קוד המקור
  באפליקציית ה-HTML.
- [Konva](https://konvajs.org/) — הצגת הקנבס עבור Slides ועבור
  התרשימים ב-Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — מדדי עיצוב
  טקסט (text shaping) עבור כתבים מורכבים.
- [calamine](https://github.com/tafia/calamine) ו-
  [IronCalc](https://github.com/ironcalc/IronCalc) — שכבות הקריאה
  והחישוב של ה-sidecar ב-Rust לקובצי xlsx.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — מפענח
  ה-MicroType Express לגופנים מוטבעים של PowerPoint, שהועבר ל-TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — קורא מסמכי `.hwp`
  בינאריים אל HWPX עבור ייבוא Hancom; גרסת ה-WebAssembly שלו כוללת את
  ה-crates של Rust ואת ההסבה של hwp-extract מבית Volexity, המפורטים בהודעות
  הצדדים השלישיים. "한글",‏ "한컴",‏ "HWP" ו-"HWPX" הם סימנים מסחריים
  רשומים של Hancom Inc.;‏ GenOffice אינה קשורה ל-Hancom.
- [React](https://react.dev/) (MIT) — שכבת ה-UI של כל האפליקציות.
- [Mermaid](https://mermaid.js.org/) (MIT) ו-[KaTeX](https://katex.org/)
  (MIT) — דיאגרמות ומתמטיקה ב-Markdown וב-Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — ניתוח גופנים לצורכי מדדים
  וחיפוש גליפים.
- [JSZip](https://stuk.github.io/jszip/) (MIT) ו-
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — שכבות מארז ה-OOXML וה-XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — סט האיקונים בכל הרצועות (ribbons).
- [electron-updater](https://www.electron.build/) (MIT) — עדכונים בתוך
  האפליקציה.
- הגופנים Liberation,‏ Carlito,‏ Caladea ו-Noto CJK (OFL/Apache-2.0) —
  גופנים המצורפים למסמכים.

`npm run notices` מייצר מחדש את סיכום רישיונות הצדדים השלישיים המצורף
(`tools/gen-third-party-notices.mjs`); כל יחסי התלות בזמן הרצה הם ברישיונות
MIT/Apache-2.0/BSD-3-Clause/OFL.

## רישיון

GenOffice מופצת ברישיון [Apache License 2.0](../../LICENSE), עם חריג אחד:
התיקייה `ee/` שמורה למודולים עסקיים (enterprise) עתידיים, והיא כפופה
ל-[GenOffice Enterprise License](../../ee/LICENSE).

השמות והלוגואים GenOffice ו-Genspark הם סימנים מסחריים של Mainfunc, Inc.
רישיון Apache-2.0 אינו מעניק הרשאה לשימוש בהם (ראו סעיף 6); על forks
להשתמש במיתוג משלהם.
