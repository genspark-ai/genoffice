<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — สวีท Office ที่ขับเคลื่อนด้วย AI แบบโอเพนซอร์ส: Docs, Sheets, Slides, PDF, Markdown และ HTML พร้อมแผง AI ในตัว" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>ชุดโปรแกรม Office AI แบบโอเพนซอร์สที่ครบฟีเจอร์รายแรกของโลก</b><br>
ไฟล์ Word, Excel, PowerPoint และ PDF แก้ไขโดยคุณและ AI ของคุณ บันทึกกลับเป็นฟอร์แมตจริง</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Follow @merrickbuilds on X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <b>ไทย</b> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>ดาวน์โหลด</b></a> ·
  <a href="#skills"><b>สกิล</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>เว็บไซต์</b></a> ·
  <a href="https://genoffice.ai/join"><b>คอมมูนิตี้</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>ความเป็นส่วนตัว</b></a>
</p>

GenOffice คือทางเลือกฟรีและโอเพนซอร์สของ Microsoft Office สำหรับ macOS,
Windows และ Linux เปิดและบันทึกไฟล์ `.docx`, `.xlsx` และ `.pptx` แบบดั้งเดิม
แก้ไข PDF, Markdown และ HTML ได้ และวางเอเจนต์ AI ไว้ข้างเอกสารทุกฉบับ —
ไม่ใช่กล่องแชทที่แปะไว้ข้างๆ แต่เป็นเอดิเตอร์ที่อ่านไฟล์ ทำการแก้ไข
และแสดงให้เห็นชัดเจนว่าแก้ไขส่วนใดไปบ้าง ไฟล์ ODF (`.odt`, `.ods`, `.odp`
และเทมเพลต `.ott`/`.ots`/`.otp`) เปิดเป็นสำเนา OOXML ที่แก้ไขได้ เช่นเดียวกับ
ไฟล์รุ่นเก่าอย่าง Word `.doc`/`.dot`, Excel 97 `.xls` และ PowerPoint 97–2003 `.ppt`
รวมถึงเอกสาร Hancom (`.hwp`, `.hwpx`) การนำเข้าเป็นแบบ open-only —
การบันทึกจะเขียนเป็น OOXML ไม่ใช่ฟอร์แมตต้นทาง

- **ฟอร์แมตจริง คงบิตต่อบิต** เฉพาะส่วนที่คุณแก้ไขเท่านั้นที่จะถูกเขียนใหม่
  ส่วนอื่นๆ ของไฟล์จะยังคงเดิมทุกไบต์ เอกสารจึงใช้งานได้ต่อใน Word,
  Excel และ PowerPoint
- **AI ที่ตรวจสอบได้** การแก้ไขจะมาในรูปแบบ tracked changes และ diff
  พร้อมปุ่มย้อนกลับคลิกเดียว สเปรดชีตได้สูตรที่คำนวณสด ไม่ใช่ตัวเลขที่วางทับ
  สไลด์และหน้าเอกสารถูกสร้างขึ้นบนแคนวาสและยังแก้ไขได้เต็มรูปแบบ ซ่อนส่วนที่เลือก
  ใน Docs หรือช่วงเซลล์ใน Sheets จากโมเดล แล้ว AI จะเห็นเพียง placeholder ที่มีชื่อ
  เท่านั้น ข้อความเดิมยังคงอยู่ในไฟล์และกลับคืนมาได้ การซ่อนนี้ครอบคลุมเฉพาะ AI
  ของแอปนี้ — CLI, เครื่องมือ MCP และการส่งออกแบบ headless อ่านไฟล์โดยตรง
  จึงยังเห็นข้อความเหล่านี้อยู่
- **ทำงานในเครื่องโดยออกแบบมาแบบนั้น** ไฟล์เปิด แก้ไข บันทึก
  และแปลงบนเครื่องของคุณเอง PDF → Word / Excel / PowerPoint, Markdown → Word
  และ HTML → Word ทั้งหมดทำงานในเครื่อง มีเพียงการเรียก AI เท่านั้นที่ออกจาก
  เครื่องไปยังผู้ให้บริการที่คุณเลือก
- **ค้นหาไฟล์จากเนื้อหาข้างใน** หน้าจอหลักค้นหาชื่อ โฟลเดอร์ และข้อความทั้งหมดของไฟล์
  `.docx`, `.xlsx`, `.pptx`, PDF, Markdown และ HTML ของคุณจากดัชนี SQLite ในเครื่อง
  รวมถึงข้อความ CJK ด้วย และเลือกได้ว่าจะให้ **[TypeSafe Jev](https://typesafe.ai/)**
  ซึ่งเป็นโมเดลตัดสินแบบ System One จัดอันดับผลลัพธ์อันดับต้นๆ ใหม่
  เพื่อให้ไฟล์ที่ตอบคำถามของคุณขึ้นมาเป็นอันดับแรก
- **ถามไฟล์ของคุณ พร้อมแหล่งอ้างอิง** ติดดาวเอกสารชุดหนึ่ง แล้ว **Ask AI**
  บนหน้าจอหลักจะตอบคำถามจากเอกสารทั้งชุดนั้น โดยอ้างอิงไฟล์ที่อยู่เบื้องหลังทุกข้อความ
  คุณจึงเปิดไฟล์ขึ้นมาตรวจสอบได้
- **ใช้คีย์ของคุณเองหรือไม่ต้องใช้เลยก็ได้** ลงชื่อเข้าใช้ด้วย Genspark
  แล้วข้ามการตั้งค่าคีย์ไปได้เลย หรือใช้คีย์ของคุณเองกับ Claude, OpenAI,
  Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral,
  OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud หรือ endpoint
  ที่รองรับ OpenAI-compatible ใดๆ รวมถึงเซิร์ฟเวอร์โมเดลภายในเครื่องด้วย
- **เขียนสคริปต์ได้และพร้อมสำหรับเอเจนต์** แอปมาพร้อมบรรทัดคำสั่ง `genoffice`
  และสกิลสำหรับ Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
  OpenCode และ Windsurf ทำให้เอเจนต์เขียนโค้ดสามารถสร้าง แปลง อ่าน
  และแก้ไขไฟล์ Office จริงบนเครื่องของคุณได้โดยไม่ต้องเปิดหน้าต่างใดๆ

**ดาวน์โหลด:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon และ Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 และ Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
รายละเอียดและความต้องการของระบบดูได้ในหัวข้อ [ดาวน์โหลด](#download)

## <a id="demo"></a>เดโม

เจ็ดแอป แผง AI เดียว การค้นหาไฟล์ที่จัดอันดับใหม่ด้วย TypeSafe Jev, Ask AI
ที่ตอบจากไฟล์ที่คุณติดดาวไว้พร้อมแหล่งอ้างอิง และบรรทัดคำสั่งสำหรับเอเจนต์เขียนโค้ดของคุณ
ทุกภาพหน้าจอคือแอปจริงที่รันบน macOS โดย AI ถูกสั่งงานจากพรอมป์ที่คุณอ่านได้ในแผง

### 1 · Docs — เปิดและแก้ไข `.docx` ด้วย AI ที่ตรวจสอบได้

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs แสดงหน้ารายงานประจำปีแบบสองคอลัมน์ พร้อมภาพหน้าปกเต็มความกว้าง ตาราง KPI แบบมีเงา หัวกระดาษและท้ายกระดาษ ที่ซูม 80% โดยแผง AI ถูกย่อไว้"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: ภาพรวมบริษัทพร้อมภาพแบนเนอร์ AI ได้ปรับส่วน Overview ให้กระชับขึ้นและแทรกส่วนบุลเลตใหม่ โดยแผงมีปุ่มย้อนกลับคลิกเดียว"></td>
</tr>
<tr>
<td><b>เปิดไฟล์ตามที่ Word จัดวาง</b> — ส่วนสองคอลัมน์ ภาพเต็มหน้า ตารางแบบมีเงา หัวกระดาษและท้ายกระดาษ การแบ่งหน้าตามมาตรวัดบรรทัดของ Word สไตล์ ความคิดเห็น tracked changes สมการ งานเขียนด้วยลายมือ และ content controls คงเดิมทุกรอบการเปิด-บันทึก แท็บ <b>Mailings</b> เปลี่ยนเอกสารให้เป็นเทมเพลต mail merge: เลือกรายชื่อผู้รับจากไฟล์ <code>.xlsx</code> หรือ <code>.csv</code> แทรก <code>MERGEFIELD</code> จริง พรีวิวทีละรายการ แล้วรวมเป็นเอกสารฉบับเดียว หรือ <code>.docx</code> หนึ่งไฟล์ต่อหนึ่งรายการ</td>
<td><b>ขอให้แก้ไข</b> — AI อ่านบล็อกที่จำเป็น เขียนส่วน Overview ใหม่ และแทรกส่วนบุลเลตใหม่ ทุกรอบของ AI คือสแนปช็อตที่ย้อนกลับได้ และเมื่อเปิด <b>Track changes</b> การแก้ไขจะมาในรูปแบบการแก้ไขสไตล์ Word หรือขอ mind map แทน คำตอบที่ได้คือไดอะแกรมแบบอินเทอร์แอกทีฟของเอกสารทั้งฉบับ: กิ่งก้านพับย่อได้ ซูมและเลื่อนดูได้ คลิกที่โหนดเพื่อถามต่อ และการอ้างอิงกระโดดกลับไปยังบล็อกที่มาของมัน</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` ที่มีสูตรและกราฟที่คำนวณสด ไม่ใช่ตัวเลขที่วางทับ

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: AI เพิ่มชีต Summary พร้อมรายรับตามภูมิภาคและหมวดหมู่โดยใช้สูตร SUMIF บวกกราฟแท่ง และรายงานว่ามีการเปลี่ยนแปลง 43 รายการพร้อมปุ่ม Undo"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: เมื่อถูกถามว่าภูมิภาคใดมีรายรับ Q2 นำหน้า AI ตอบว่ายุโรป พร้อมรายละเอียดแยกตามหมวดหมู่และอ้างอิงเซลล์ที่ใช้เป็นลิงก์ ข้างชีต Orders"></td>
</tr>
<tr>
<td><b>สร้างมันขึ้นมา</b> — จากประโยคเดียว เอเจนต์เพิ่มชีต Summary พร้อมสูตร <code>SUMIF</code> จริงแยกตามภูมิภาคและหมวดหมู่ แทรกกราฟแท่ง และรวมการเปลี่ยนแปลงทั้ง 43 รายการเป็นชุดเดียวที่ย้อนกลับได้</td>
<td><b>ถามมัน</b> — คำถามเกี่ยวกับเวิร์กบุ๊กจะได้คำตอบพร้อมเหตุผลและเซลล์ที่ใช้จริงในรูปแบบลิงก์อ้างอิงที่คลิกได้ เบื้องหลังคือเอนจิน `.xlsx` ของ Rust ที่พัฒนาขึ้นเอง ตาราง pivot, slicer, การจัดรูปแบบตามเงื่อนไข การตรวจสอบที่มาของสูตร และภาพที่ฝังในเซลล์ในรูป rich value เนทิฟของ Excel — เปิดใหม่ใน Excel แล้วภาพยังอยู่ในเซลล์เดิม โน้ตของเซลล์ใส่รูปภาพได้ โดยแสดงไว้ใต้ป๊อปอัปของโน้ต</td>
</tr>
</table>

### 3 · Slides — จากพรอมป์สู่สไลด์ `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="ภาพไทม์แลปส์ของ GenOffice Slides ขณะสร้างสไลด์นำเสนอนักลงทุน Aurora Home: AI วางโครงเรื่องในแผงควบคุม สไลด์ปรากฏบนแคนวาสทีละแผ่น และเดคที่เสร็จสมบูรณ์ปิดท้ายด้วย closing ask" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: สไลด์หน้าปกของดาต้าเดคนักลงทุน Aurora Home ที่สร้างโดย AI บนแคนวาส พร้อมพรอมป์บรรทัดเดียวต้นฉบับและสรุปของ AI ว่าสร้างอะไรไปในแผง"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: สไลด์ปิดที่ออกแบบแล้วของเดคเดียวกันที่มี 11 สไลด์ พร้อมแถบภาพย่อทางซ้ายและแผง AI สรุปเนื้อเรื่อง"></td>
</tr>
<tr>
<td><b>ใส่แค่บรรทัดเดียว</b> — "สร้างสไลด์นำเสนอนักลงทุน 10 สไลด์สำหรับ Aurora Home…" GenOffice วางเนื้อเรื่อง ค้นคว้าตัวเลข และร่างทุกสไลด์ลงบนแคนวาสเป็น `.pptx` จริง</td>
<td><b>ได้เดคที่เสร็จสมบูรณ์</b> — สไลด์ที่ออกแบบแล้ว 11 สไลด์ด้วยไทโปกราฟีและภาพที่สอดคล้องกัน และคำกระตุ้นการตัดสินใจปิดท้าย แก้ไขต่อได้ด้วย master, layout, smart guide และการครอปแบบไม่ทำลายต้นฉบับ หรือให้แผงช่วยปรับสไตล์ เขียนใหม่ และจัดลำดับใหม่ แทรกไฟล์ `.glb` แล้วจะเป็นโมเดล 3D จริง: หมุนด้วยการลากในตัวเอดิเตอร์ จัดเก็บด้วยวิธีเดียวกับที่ PowerPoint เก็บ 3D และยังเป็น 3D เมื่อเปิดใน PowerPoint</td>
</tr>
</table>

**Slide Show → Record** บันทึกเสียงบรรยายของเดคทีละสไลด์ พร้อมหยุดพักและทำต่อได้
เสียงบรรยายและเวลาเปลี่ยนสไลด์อัตโนมัติที่วัดได้จะถูกบันทึกลงใน `.pptx` และ PowerPoint
ก็เล่นกลับได้เหมือนกัน

### 4 · PDF — แก้ไขข้อความ PDF ในตำแหน่งเดิม แปลง PDF เป็น Word ในเครื่อง

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: โหมด Edit text ขีดกรอบทุกบล็อกข้อความบนหน้าเพื่อแก้ไขในตำแหน่งเดิม ขณะที่แผง AI ตอบคำถามเกี่ยวกับรายงานพร้อมอ้างอิงหมายเลขหน้า"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs แสดงเอกสาร Word ที่แปลงในเครื่องจาก PDF รายงานรายไตรมาส Helios เปิดในแท็บที่สองข้างไฟล์ PDF ต้นฉบับ"></td>
</tr>
<tr>
<td><b>แก้ไขในหน้าเอกสาร</b> — โหมด Edit text ขีดกรอบทุกบล็อกข้อความเพื่อพิมพ์ทับในตำแหน่งเดิม โดย content stream ถูกเขียนใหม่ผ่าน PDFium ด้วยฟอนต์เดิม ไม่ใช่การแปะข้อความทับ ถาม AI เกี่ยวกับรายงานยาวๆ แล้วได้คำตอบพร้อมอ้างอิงหมายเลขหน้า</td>
<td><b>แปลงในเครื่อง</b> — <b>PDF Converter → PDF to Word</b> สร้าง `.docx` ที่แก้ไขได้ ซึ่งเปิดใน Docs ข้างไฟล์ต้นฉบับ โดยหัวเรื่อง แถวข้อมูลสถิติ และพารากราฟยังคงอยู่ครบ ปลายทาง Excel และ PowerPoint ก็ทำงานแบบเดียวกัน ส่วนหน้าที่สแกนมาจะผ่านระบบ OCR ของเครื่อง</td>
</tr>
</table>

### 5 · HTML — ตัวช่วยสร้างหน้าเว็บและ UI ด้วย AI โดยเริ่มจากบรีฟการออกแบบ

บอกว่าหน้านี้มีไว้เพื่ออะไรและสำหรับใคร AI จะเสนอ **บรีฟการออกแบบ**
ก่อน — hook, จานสี, ไทโปกราฟี และแนวทางสไตล์ — จากนั้นจึงสร้างไฟล์ `.html`
แบบครบในตัวไฟล์เดียวตามโทเคนเหล่านั้น

<img src="../assets/readme/html-restyle-motion.webp" alt="ภาพไทม์แลปส์ของ GenOffice HTML ขณะปรับสไตล์หน้า Landing Page ของ Lumen: คำขอ Restyle เพียงครั้งเดียวในแผงควบคุมเปลี่ยนหน้า Midnight Studio ที่มืดให้เป็นเวอร์ชัน Solar Daybreak ที่อบอุ่น โดยทุกส่วนและเนื้อหาทั้งหมดยังคงอยู่ในตำแหน่งเดิม" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: หน้า landing page ที่สร้างขึ้นสำหรับโคมไฟตั้งโต๊ะพลังงานแสงอาทิตย์ในแนว Midnight Studio โทนมืด แสดงในพรีวิวสดพร้อมแผง AI สรุปหน้าที่สร้างไปแล้ว"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="หน้า landing page Lumen เดิมที่ถูก AI ปรับสไตล์ใหม่เป็นแนว Solar Daybreak โทนอบอุ่น: พื้นหลังสีกระดาษ หัวข้อฟอนต์ serif และสีเน้นส้ม โดยทุกส่วนและเนื้อหาทั้งหมดยังคงอยู่"></td>
</tr>
<tr>
<td><b>สร้างจากพรอมป์เดียว</b> — hero ที่โดดเด่น การ์ดฟีเจอร์ ราคา และฟอร์ม waitlist สำหรับ Lumen สร้างในแนว Midnight Studio คลิกที่อีลิเมนต์ใดก็ได้เพื่อปรับสไตล์ ดับเบิลคลิกเพื่อแก้ไขข้อความ หรือสลับไปดูซอร์สโค้ดผ่าน CodeMirror</td>
<td><b>ดีไซน์เดิม แนวทางใหม่</b> — คำขอ <b>Restyle</b> เดียวสลับโทเคนของบรีฟ และหน้าเว็บก็ปรับตาม: พื้นกระดาษโทนอุ่น ฟอนต์ serif แบบบทบรรณาธิการ สีเน้นส้มแดด โดยไม่มีอะไรถูกเขียนใหม่ทั้งหมด นำเสนอแบบเต็มจอ หรือส่งออกเป็น PDF หรือเอกสาร Word ที่แก้ไขได้แบบเนทิฟ</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: หน้า dashboard ส่วนตัวที่สร้างขึ้นสำหรับนักออกแบบฟรีแลนซ์ในสไตล์ผ้าลินินโทนอุ่น มีแถบด้านซ้าย คำทักทายฟอนต์ serif และการ์ดเมตริกสี่ใบ"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: รายงานข้อมูลตลาดรถยนต์ไฟฟ้าที่สร้างขึ้นในสไตล์หนังสือพิมพ์ พร้อมหัวเรื่องฟอนต์ serif ตัวเลขเด่น 17.3 ล้าน และแถวข้อมูลสถิติ"></td>
</tr>
<tr>
<td><b>โมเดล UI จำลอง</b> — เทมเพลตเริ่มต้น "personal dashboard" เปลี่ยนเพอร์โซนาให้เป็นเลย์เอาต์ที่ใช้งานได้จริง: แถบด้านซ้าย คำทักทาย สปาร์กไลน์ชั่วโมงที่เรียกเก็บเงินได้ การ์ดใบแจ้งหนี้และการใช้งาน ทั้งหมดเป็น HTML จริงที่ส่งต่อให้นักพัฒนาได้</td>
<td><b>เรื่องราวจากข้อมูล</b> — เทมเพลตเริ่มต้น "data report" สร้างหนังสือพิมพ์บทบรรณาธิการ: หัวเรื่องฟอนต์ serif ตัวเลขเด่นตัวเดียว แถวข้อมูลสถิติที่มีเส้นแบ่ง กราฟ SVG แบบฝังในตัว และหมายเหตุวิธีการ</td>
</tr>
</table>

### 6 · Markdown — บล็อกเอดิเตอร์เหนือไฟล์ `.md` แบบข้อความล้วน พร้อม Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: พารากราฟที่เลือกไว้แสดงป็อปโอเวอร์ Ask AI พร้อมคำสั่งที่พิมพ์และชิปคำแนะนำ เช่น Polish, Make more concise, Expand และ Fix grammar พร้อมปุ่ม Send now และ Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown แสดงเอกสารบันทึกการเปิดตัวที่มีตาราง แผนภาพโฟลว์ Mermaid และรายการงาน พร้อมพรอมป์เริ่มต้นของแผง AI ทางซ้าย"></td>
</tr>
<tr>
<td><b>ถาม AI เกี่ยวกับข้อความที่เลือก</b> — เลือกข้อความส่วนใดก็ได้ แล้วชิป <b>Ask AI</b> จะปรากฏขึ้น: พิมพ์คำสั่งหรือเลือกคำแนะนำ ส่งทันที หรือจัดคิวการแก้ไขแบบยึดตำแหน่งไว้หลายรายการแล้วรันทีเดียว จุดเข้าใช้งานเดียวกันนี้มีอยู่ในทุกแอป</td>
<td><b>เรนเดอร์แล้วบันทึกกลับเป็น Markdown ล้วน</b> — หัวเรื่อง รายการ ตาราง ภาพ บล็อกโค้ด และไดอะแกรม Mermaid ในบล็อกเอดิเตอร์ Tiptap เขียนกลับเป็น <code>.md</code> ล้วน พร้อมการส่งออก <b>Markdown → Word</b> ที่ทำงานในเครื่องทั้งหมด</td>
</tr>
</table>

**โน้ตที่เชื่อมโยงถึงกัน แบบเดียวกับที่ Obsidian ทำ** `[[wiki links]]` คลิกแล้วไปยังโน้ตที่
ระบุชื่อ พิมพ์ `[[` จะมีรายชื่อโน้ตให้เติมอัตโนมัติ และ `![[…]]` ฝังโน้ตหรือรูปภาพไว้ใน
บรรทัดนั้น แผง **Backlinks** แสดงรายการโน้ตทุกฉบับที่ชี้มาที่โน้ตที่เปิดอยู่ และมุมมอง
**Graph** วาดแผนที่ลิงก์ของ vault ทั้งหมด

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · ค้นหา — หาไฟล์ที่ตอบคำถามได้ ด้วย TypeSafe Jev

ทุกไฟล์ในโฟลเดอร์งานของคุณถูกทำดัชนีในเครื่อง: ชื่อ โฟลเดอร์ และข้อความที่ดึงออกมา
จากไฟล์ Word, Excel, PowerPoint, PDF, Markdown และ HTML เก็บอยู่ในดัชนีค้นหา
ข้อความเต็มของ SQLite ที่ตัดคำโดยรองรับ CJK เปิด **จัดอันดับใหม่ด้วย Jev**
แล้วผลลัพธ์ในเครื่อง 20 อันดับแรกจะถูกตัดสินโดย
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev)
โมเดล System One ที่ส่งคะแนนความเกี่ยวข้องแบบปรับเทียบแล้วกลับมาหนึ่งค่าต่อเอกสาร
ในการเรียกครั้งเดียว แทนที่จะสร้างข้อความ รายการจะถูกเรียงใหม่ตามคะแนนนั้น
หากการเรียกล้มเหลวหรือหมดเวลา ลำดับเดิมในเครื่องจะยังคงอยู่

<img src="../assets/readme/search-jev-motion.webp" alt="ภาพบันทึกหน้าจอของหน้าจอหลัก GenOffice: พิมพ์ laptop refresh policy แล้วนโยบายแคชของเบราว์เซอร์ แผนรีเฟรชแบรนด์ และตารางรีเฟรชแดชบอร์ดขึ้นมาก่อน ส่วนเอกสารมาตรฐานอุปกรณ์อยู่ท้ายสุด หน้า Settings แสดงสวิตช์จัดอันดับใหม่ด้วย Jev ที่เปิดอยู่ภายใต้ AI Media & Search พร้อม endpoint ของ TypeSafe จากนั้นการค้นหาเดิมแสดงเอกสารมาตรฐานอุปกรณ์เป็นอันดับแรก พร้อมป้าย Jev ข้างจำนวนผลลัพธ์" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="รายการผลลัพธ์สองชุดของคำค้น laptop refresh policy วางเคียงกัน: เมื่อไม่ใช้ Jev ตารางรีเฟรชแดชบอร์ด แผนรีเฟรชแบรนด์ และนโยบายรีเฟรชแคชของเบราว์เซอร์อยู่ด้านบน ส่วนเอกสารมาตรฐานอุปกรณ์ของบริษัทอยู่อันดับห้า เมื่อใช้ Jev เอกสารมาตรฐานอุปกรณ์ซึ่งระบุรอบการเปลี่ยนแล็ปท็อปทุกสามปีขึ้นเป็นอันดับแรก"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="GenOffice Settings หน้า AI Media & Search: บล็อกค้นหาไฟล์ในเครื่องพร้อมสวิตช์จัดอันดับใหม่ด้วย Jev ตัวเลือก endpoint ระหว่าง OpenRouter กับ TypeSafe และช่องใส่คีย์ API"></td>
</tr>
<tr>
<td><b>คำเดียวกัน คำตอบต่างกัน</b> — "laptop refresh policy" ตรงกับนโยบายรีเฟรชแคชของเบราว์เซอร์ แผนรีเฟรชแบรนด์ และตารางรีเฟรชแดชบอร์ดแบบคำต่อคำ การจัดอันดับด้วยข้อความเต็มจึงวางเอกสารเหล่านั้นไว้ก่อน Jev อ่านข้อความตัดตอนแล้วย้ายเอกสารมาตรฐานอุปกรณ์ ซึ่งเป็นฉบับที่ระบุรอบการเปลี่ยนเครื่องทุกสามปี ขึ้นไปไว้บนสุด ป้าย <b>Jev</b> ข้างจำนวนผลลัพธ์บอกให้รู้ว่าลำดับนี้มาจากโมเดล</td>
<td><b>ปิดอยู่โดยค่าเริ่มต้น เปิดได้ด้วยสวิตช์เดียว</b> — Settings → AI Media & Search → ค้นหาไฟล์ในเครื่อง เลือก OpenRouter หรือเชื่อมต่อ TypeSafe โดยตรง วางคีย์ แล้วกดทดสอบการเชื่อมต่อ ข้อความตัดตอนของผลลัพธ์อันดับต้นๆ จะออกจากเครื่องก็ต่อเมื่อเปิดสวิตช์เท่านั้น ส่วนตัวดัชนีไม่ออกจากเครื่องเลย</td>
</tr>
</table>

### 8 · Ask AI — ไฟล์ที่คุณติดดาวไว้ ตอบพร้อมแหล่งอ้างอิง

ติดดาวไฟล์ที่คุณใช้ทำงาน แล้ว **Ask AI** บนหน้าจอหลักจะใช้ไฟล์เหล่านั้นเป็นฐานความรู้
ถามคำถามด้วยภาษาธรรมดา เอเจนต์จะค้นหาในไฟล์ที่ติดดาว อ่านไฟล์ที่จำเป็น
แล้วตอบพร้อมการอ้างอิงท้ายทุกข้อความ คลิกที่การอ้างอิงแล้วไฟล์จะเปิดในแอปที่ตรงกัน
แนบไฟล์ไปกับคำถามได้ด้วยการลากไฟล์มาใส่ การวางจากคลิปบอร์ด หรือจากเมนู **+** —
รูปภาพจะถูกส่งให้โมเดลเป็นอินพุตภาพ — และทุกคำถามจะถูกเก็บเป็นบทสนทนาของตัวเอง:
สลับไปมาระหว่างบทสนทนา เริ่มบทสนทนาใหม่ หรือลบทิ้งได้ และรายการยังอยู่หลังเปิดแอปใหม่

<img src="../assets/readme/home-ask-ai-motion.webp" alt="ภาพบันทึกหน้าจอของ GenOffice Ask AI: พิมพ์คำถาม สรุปสั้นๆ อะไรขับเคลื่อนการเติบโตใน Q3 ของเรา และเอเชียแปซิฟิกทำผลงานเป็นอย่างไร บนหน้าจอหลัก เอเจนต์อ่านไฟล์ที่ติดดาวสองไฟล์แล้วตอบด้วยการเปิดตัว Aurora X1 และการขยายตลาดเอเชียแปซิฟิก โดยทุกข้อความตามด้วยชิปการอ้างอิงที่ระบุชื่อรายงานรายไตรมาสหรือเวิร์กบุ๊กยอดขายตามภูมิภาค คลิกที่ชิปของเวิร์กบุ๊กแล้วไฟล์เปิดใน Sheets โดยไฮไลต์แถวเอเชียแปซิฟิกไว้" width="100%">

Ask AI ค้นหาจากดัชนีข้อความเต็มในเครื่องชุดเดียวกับ
[ค้นหา](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
และอ่านไฟล์ทีละหน้า โมเดลจึงเห็นเฉพาะผลการค้นหาและข้อความส่วนที่มันขอ
ผ่านผู้ให้บริการที่คุณเลือก นอกจากนี้ยังเรียก CLI `genoffice` ที่มีในตัวเพื่อสร้างไฟล์
ขึ้นมาทั้งไฟล์ได้ด้วย แต่ละไฟล์จะปรากฏเป็นการ์ด artifact ใต้คำตอบ และคลิกเพื่อเปิดได้

### 9 · CLI — เอเจนต์เขียนโค้ดของคุณสั่งงาน GenOffice บนเครื่องของคุณ

GenOffice มาพร้อมบรรทัดคำสั่ง `genoffice` และสกิลสำหรับเอเจนต์ ติดตั้งสกิลแล้ว
Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode หรือ Windsurf
ก็สร้าง แปลง อ่าน และแก้ไขไฟล์ Office จริงผ่านเอนจินเดียวกับตัวแอปได้
โดยไม่ต้องเปิดหน้าต่างใดๆ

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides แสดงเดคเรื่องระบบสุริยะ 8 สไลด์ที่เอเจนต์เขียนโค้ดสร้างผ่านบรรทัดคำสั่ง genoffice: สไลด์หน้าปกบนแคนวาส ภาพย่อ 8 ภาพทางซ้าย และแผง AI ที่เปิดอยู่" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="สไลด์ที่เรนเดอร์แล้วทั้ง 8 แผ่นของเดคระบบสุริยะเรียงเคียงกัน: หน้าปก ไทม์ไลน์การสำรวจ ตัวเลขสำคัญ 4 ตัว กราฟแท่งเส้นผ่านศูนย์กลางดาวเคราะห์ ดาวเคราะห์หินเทียบกับดาวยักษ์ ตัวเลขเด่น 99.8% ของดวงอาทิตย์ กริดดาวยักษ์ทั้ง 4 และบทสรุป"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice Settings หน้า Integrations: สกิล genoffice ติดตั้งใน Claude Code แล้ว พร้อมปุ่ม Install ข้าง Codex และ Cursor"></td>
</tr>
<tr>
<td><b>พรอมป์เดียวถึงเอเจนต์ของคุณ</b> — "สร้างเดค 8 สไลด์เกี่ยวกับระบบสุริยะ" เอเจนต์อ่านสกิล เขียนสไตล์ชีต โครงร่าง และสเปกหน้าหนึ่งชุดต่อสไลด์ สร้างภาพถ่ายสองภาพด้วย <code>genoffice image</code> และให้ <code>genoffice slides check</code> ปฏิเสธทุกอย่างที่ล้นหรือซ้อนทับกันก่อนที่ <code>genoffice create</code> จะประกอบ <code>.pptx</code> และ <code>slides render</code> ส่ง PNG กลับมาให้ดูหนึ่งภาพต่อสไลด์</td>
<td><b>ติดตั้งครั้งเดียวจาก การตั้งค่า → การเชื่อมต่อ</b> — GenOffice แสดงรายการเอเจนต์เขียนโค้ดที่พบในคอมพิวเตอร์เครื่องนี้และเขียนสกิลลงในแต่ละตัวที่คุณเลือก หรือดาวน์โหลดสกิลเป็น zip หรือรัน <code>npx skills add genspark-ai/genoffice</code> คำสั่งและเวิร์กโฟลว์ฉบับเต็มอยู่ใน <a href="#command-line-and-agent-skill">บรรทัดคำสั่งและสกิลสำหรับเอเจนต์</a></td>
</tr>
</table>

### 10 · MCP — เครื่องมือชุดเดียวกันผ่าน Model Context Protocol

ทุกคำสั่ง `genoffice` ก็เป็นเครื่องมือ MCP ด้วยเช่นกัน Claude Code, Claude
Desktop, Cursor และไคลเอนต์ MCP อื่นใดสามารถสั่ง `genoffice mcp` ได้เอง
โดยไม่ต้องติดตั้งสกิลและไม่ต้องเปิดหน้าต่างใดๆ แล้วได้เครื่องมือ 29 ตัว
พร้อมเอกสารอ้างอิงการทำงานในรูปแบบ resource เซิร์ฟเวอร์ HTTP ตัวที่สอง
ภายในแอปยังช่วยให้เอเจนต์สร้างเอกสาร Word ในแท็บเอดิเตอร์ที่มองเห็นได้
ขณะที่คุณเฝ้าดูอยู่ได้ด้วย

<img src="../assets/readme/mcp-deck-motion.webp" alt="ภาพไทม์แลปส์ของ Claude Code กำลังสร้างเดคบรีฟให้นักลงทุนเรื่องพลังงานหมุนเวียน 8 สไลด์ผ่านเซิร์ฟเวอร์ genoffice MCP: ค้นหาข้อมูลและภาพถ่ายด้วย search ตรวจสอบภาพถ่ายที่เป็นตัวเลือกแต่ละภาพด้วย media, deck_start เขียนสไตล์ชีตและโครงร่าง, deck_page เพิ่มหน้าที่ผ่านการตรวจสอบทีละหน้า, deck_build ประกอบไฟล์ .pptx และ slides_render ส่งภาพของทุกสไลด์กลับมา; เดคที่เสร็จแล้วจึงเปิดใน GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides แสดงเดคเรื่องพลังงานหมุนเวียน 2026 จำนวน 8 สไลด์ที่ Claude Code สร้างผ่านเซิร์ฟเวอร์ genoffice MCP: สไลด์หน้าปกที่มีภาพถ่ายฟาร์มกังหันลมบนแคนวาสและภาพย่อ 8 ภาพทางซ้าย"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice Settings หน้า Integrations ส่วน MCP: คำสั่ง claude mcp add บรรทัดเดียวสำหรับ Claude Code, บล็อก JSON สำหรับ Cursor, Claude Desktop และไคลเอนต์ MCP อื่นๆ และตัวเลือกเซิร์ฟเวอร์ HTTP ในเครื่องด้านล่าง"></td>
</tr>
<tr>
<td><b>พรอมป์เดียว เรียกเครื่องมือสามสิบแปดครั้ง ไม่ต้องใช้เทอร์มินัล</b> — "สร้างบรีฟให้นักลงทุน 8 สไลด์เกี่ยวกับพลังงานหมุนเวียนในปี 2026 ใส่ภาพถ่ายจริงที่หน้าปกและทุกจุดที่ภาพช่วยได้" เอเจนต์ดึงข้อมูลและภาพถ่ายด้วย <code>search</code> ถาม <code>media</code> ว่าภาพที่เป็นตัวเลือกแต่ละภาพเป็นภาพถ่ายจริงหรือไม่ จากนั้นเรียก <code>deck_start</code> พร้อมสไตล์ชีตและโครงร่าง แล้วเรียก <code>deck_page</code> ทีละสไลด์ ทุกหน้าจะถูกตรวจสอบกับโครงร่างและจานสีก่อนจะถูกเก็บไว้ <code>deck_build</code> ประกอบ <code>.pptx</code>, <code>slides_audit</code> ตรวจหาความล้น, <code>slides_render</code> ส่ง PNG กลับมาทีละสไลด์เป็นเนื้อหาภาพให้โมเดลดู และสุดท้าย <code>deck_replace</code> แก้ไขสามหน้าที่ไม่ถูกใจ</td>
<td><b>เชื่อมต่อครั้งเดียวจาก การตั้งค่า → การเชื่อมต่อ</b> — คัดลอกคำสั่ง <code>claude mcp add</code> สำหรับ Claude Code หรือบล็อก JSON ไปวางใน Cursor, Claude Desktop หรือไคลเอนต์ MCP อื่นใด ตัวเลือก B เปิดใช้เซิร์ฟเวอร์ HTTP ในเครื่องสำหรับเอดิเตอร์ Word ที่มองเห็นได้ ทั้งสองแบบอธิบายไว้ใน <a href="#mcp-server">เซิร์ฟเวอร์ MCP</a></td>
</tr>
</table>

### 11 · ไฟล์รุ่นเก่า — `.doc`, `.xls` และ `.ppt` จากยุค 2000 ก็เปิดได้

ไฟล์ `.doc` ของ Word 97–2003, `.xls` ของ Excel หรือ `.ppt` ของ PowerPoint จะเปิดเป็นสำเนา `.docx`, `.xlsx` หรือ `.pptx` ที่แปลงบนเครื่องของคุณ ไฟล์ต้นฉบับจะไม่ถูกแก้ไข รูปภาพ ตาราง สูตร รูปแบบตัวเลข สีเติม และเค้าโครงจะถูกนำมาด้วย ส่วนที่แต่ละฟอร์แมตเก็บไว้และตัดทิ้งดูได้ใน [ไฟล์รุ่นเก่าและไฟล์ ODF เปิดเป็นสำเนาที่แปลงแล้ว](#legacy-and-odf-files-open-as-converted-copies)

<img src="../assets/readme/legacy-formats-motion.webp" alt="ไทม์แลปส์ของ GenOffice ขณะเปิดไฟล์ .ppt, .doc และ .xls ของรายงานประจำปี 2004 ที่สมมติขึ้น จากนั้นแสดงสไลด์หนึ่งแผ่นใน PowerPoint เทียบกับงานนำเสนอที่แปลงแล้วใน GenOffice" width="100%">

### 12 · ไวท์บอร์ด — จากประโยคเดียวเป็นไดอะแกรม แล้ว AI ยังแก้ไขต่อได้

อธิบายระบบ กระบวนการ หรือทีม แล้ว AI จะวาดลงบนบอร์ดเป็นออบเจ็กต์ที่คุณย้ายและปรับรูปแบบได้ ทั้งผังงาน สวิมเลน ผังองค์กร แผนที่ความคิด สถาปัตยกรรมแบบหลายชั้น และไดอะแกรมลำดับ สั่งอีกครั้ง AI จะเปลี่ยนสี ย้าย เชื่อมต่อ หรือใส่หมายเหตุให้สิ่งที่มีอยู่แล้ว ภาพวาด Visio `.vsdx` เปิดเป็นออบเจ็กต์ที่แก้ไขได้ นำเข้าไฟล์ Mermaid, draw.io และ Excalidraw ได้ และส่งออกบอร์ดเป็น PNG, SVG, PDF หรือ Visio หรือแทรกลงในหน้า Docs หรือสไลด์ของ Slides ได้โดยตรง

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="ไทม์แลปส์ของไวท์บอร์ด GenOffice: ประโยคเดียวในแผง AI กลายเป็นไดอะแกรมสถาปัตยกรรมร้านค้าออนไลน์สี่ชั้น คำขอที่สองเปลี่ยนเส้นทางการชำระเงินเป็นสีส้มและเพิ่มโน้ตแปะ จากนั้นแผงส่งออกแทรกบอร์ดลงในงานนำเสนอ Slides ใหม่" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="ไวท์บอร์ด GenOffice: ไดอะแกรมสถาปัตยกรรมที่เส้นทางการชำระเงินเป็นสีส้มพร้อมโน้ตแปะ ข้างแผง AI ที่แสดงการเปลี่ยนแปลงที่นำไปใช้แล้ว"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: งานนำเสนอใหม่ที่สไลด์แรกมีรูปไดอะแกรมจากไวท์บอร์ด"></td>
</tr>
<tr>
<td><b>แก้ไขด้วยการสั่ง</b> — “ทำให้ทุกอย่างบนเส้นทางการชำระเงินเป็นสีส้ม และเพิ่มโน้ตแปะข้างไดอะแกรม” คำตอบจะแสดงรายการสิ่งที่จะเปลี่ยน (<i>Edit 4 · Add 1</i>) และจะไม่มีอะไรเปลี่ยนจนกว่าคุณจะกดนำไปใช้</td>
<td><b>จากบอร์ดสู่งานนำเสนอ</b> — Export board → Insert into Slides วางรูปของบอร์ดลงบนสไลด์ แผงเดียวกันส่งออกเป็น PNG, SVG, PDF และ Visio <code>.vsdx</code> ได้</td>
</tr>
</table>

## ทำไมต้อง GenOffice

- **โอเพนซอร์ส** Apache-2.0 พัฒนาแบบเปิดบน GitHub
- **เป็นของคุณให้รันเอง** แอปเนทิฟสำหรับ macOS, Windows และ Linux ไฟล์อยู่บนดิสก์
  ของคุณ และการแก้ไข บันทึก และแปลงไฟล์ทุกครั้งเกิดขึ้นบนเครื่องของคุณเอง
- **ไฟล์ Office ตัวจริง** `.docx`, `.xlsx` และ `.pptx` แบบเนทิฟ คงบิตต่อบิต:
  ส่วนของไฟล์ที่คุณไม่ได้แก้ไขจะถูกคัดลอกไว้เหมือนเดิม
- **AI ที่แก้ไขเอกสารได้เอง** tracked changes ใน Docs สูตรและกราฟที่คำนวณสดใน
  Sheets สไลด์ที่วาดตรงบนแคนวาส ทุกรอบของ AI คือสแนปช็อตที่คุณย้อนกลับได้
- **โมเดลของคุณ คีย์ของคุณ** ลงชื่อเข้าใช้ด้วย Genspark หรือใส่คีย์ของคุณเองสำหรับ
  Claude, OpenAI, Gemini, DeepSeek และอื่นๆ รวมถึงเซิร์ฟเวอร์ในเครื่องและ
  endpoint ที่รองรับ OpenAI-compatible ใดๆ
- **PDF ที่ทำได้อย่างถูกต้อง** แก้ไขข้อความในตำแหน่งเดิมบนหน้า และแปลง PDF เป็น
  Word, Excel หรือ PowerPoint ในเครื่อง พร้อม OCR ของระบบสำหรับไฟล์สแกน
- **Markdown และ HTML ด้วย** ใช้แผง AI ตัวเดียวกันและส่งออกไปยัง Word ในเครื่อง
- **การค้นหาที่เจอคำตอบ ไม่ใช่แค่คีย์เวิร์ด** ค้นหาข้อความเต็มในเอกสารทุกฉบับใน
  โฟลเดอร์ของคุณ ทำดัชนีในเครื่อง พร้อมตัวเลือกจัดอันดับใหม่ด้วย TypeSafe Jev
  โมเดลตัดสินแบบ System One
- **Ask AI กับไฟล์ทั้งหมดของคุณ** ติดดาวไฟล์ที่สำคัญแล้วถามด้วยภาษาธรรมดา
  ทุกคำตอบอ้างอิงไฟล์ที่เป็นที่มา เปิดดูได้ในคลิกเดียว
- **สกิล** สกิลสำเร็จรูปหรือ `SKILL.md` ของคุณเอง แนบได้จากเมนู **+** ในแผง AI ใดก็ได้
- **เขียนสคริปต์ได้** บรรทัดคำสั่ง `genoffice`, สกิลสำหรับเอเจนต์ และเซิร์ฟเวอร์
  MCP นำทุกเอนจินมารับใช้ Claude Code, Claude Desktop, Codex, Cursor และ
  เอเจนต์อื่นๆ โดยยังคงทำงานในเครื่อง
- **ฟรี** สำหรับบุคคลทั่วไปและทีมเช่นเดียวกัน

## แบ็กเอนด์ AI

**ลงชื่อเข้าใช้ด้วย Genspark** แล้วไม่ต้องตั้งค่าอะไรเลย: การเรียกโมเดล
จะส่งผ่านพร็อกซีของ Genspark (ตระกูล Claude, GPT และ Gemini) และเอเจนต์
จะได้รับความสามารถค้นหาเว็บและภาพ สร้างภาพ และวิเคราะห์ภาพ/เสียง/วิดีโอ

**หรือใช้คีย์ของคุณเอง** เมนู Settings → AI มีให้เลือก Claude, OpenAI,
Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral,
OpenRouter, Requesty,
Opper,
Cheaper Inference,
Atlas Cloud,
SiliconFlow,
PPIO,
Command Code และ OpenCode Zen/Go พร้อมช่องสำหรับ endpoint ที่รองรับ
OpenAI-compatible แบบกำหนดเอง (base URL + คีย์) รวมถึงเซิร์ฟเวอร์โมเดล
ในเครื่องด้วย การค้นหาและมีเดียมีผู้ให้บริการแยกตามความสามารถของตัวเอง
ภายใต้ **AI Media & Search**: Serper, Serply, SearchApi, Tavily, Parallel, Keenable,
Exa หรือ Firecrawl สำหรับการค้นหาเว็บ และ OpenAI, Gemini, Doubao/Seedream,
GLM, Grok, Qwen, MiniMax, Stability, FLUX หรือ endpoint ที่รองรับ OpenAI-compatible ใดๆ
สำหรับการสร้างภาพและการวิเคราะห์ภาพ/วิดีโอ รวมถึง DeepSeek V4.1 Flash
สำหรับการวิเคราะห์ภาพ

**TypeSafe Jev** จัดอันดับผลการค้นหาไฟล์บนหน้าจอหลักใหม่ ภายใต้ **AI Media & Search →
ค้นหาไฟล์ในเครื่อง** ให้เปิดสวิตช์จัดอันดับใหม่ด้วย Jev แล้วเลือก endpoint:
[OpenRouter](https://openrouter.ai/typesafe) (โมเดล `typesafe/jev-1.13`) หรือ API
ของ TypeSafe เอง คีย์จะถูกเก็บไว้ในเครื่องนี้เท่านั้น ฟีเจอร์นี้ปิดอยู่โดยค่าเริ่มต้น
เมื่อเปิด ข้อความตัดตอนของผลลัพธ์ในเครื่อง 20 อันดับแรกจะถูกส่งไปให้ตัดสิน
และไม่มีอย่างอื่นออกจากเครื่อง

**Parallel** ใช้งานได้โดยไม่ต้องมีบัญชี: Search MCP แบบฟรี (จำกัดอัตราการเรียก)
เป็นการค้นหาเว็บเริ่มต้นเมื่อไม่ได้ลงชื่อเข้าใช้ Genspark และไม่ได้ตั้งค่าคีย์ค้นหาไว้
และจะทำงานก่อนการ scrape DuckDuckGo หากต้องการใช้ Search API แทน ให้เลือก Parallel
ภายใต้ Web search แล้วใส่คีย์ [Parallel](https://platform.parallel.ai/) Keenable
ก็ไม่ต้องใช้คีย์เช่นกัน คีย์มีไว้เพิ่มเพดานอัตราเรียกเท่านั้น

สวีททั้งชุดมาพร้อมธีมสว่าง มืด และตามระบบ ธีมจะเปลี่ยนแค่สิ่งที่แสดง
บนหน้าจอเท่านั้น: การส่งออก การพิมพ์ และไฟล์ที่บันทึกจะคงสีของเอกสาร
เดิมไว้เสมอ

## <a id="skills"></a>สกิล

สกิลคือไฟล์ `SKILL.md` ที่บอก AI ว่าจะทำงานหนึ่งอย่างให้ดีได้อย่างไร เช่น รายงานประจำสัปดาห์ NDA หรือแผนการสอน
GenOffice มีสกิลชุดหนึ่งมาให้และรับสกิลของคุณเองด้วย ในรูปแบบเดียวกับที่เอเจนต์เขียนโค้ดใช้

- **การตั้งค่า → สกิล** **ติดตั้ง**สกิลแนะนำ หรือ**นำเข้า**โฟลเดอร์ ไฟล์ zip หรือ `SKILL.md` ไฟล์เดียว การนำเข้าไม่รันอะไรทั้งสิ้น แท็บ **ทั้งหมด** แสดงแคตตาล็อกที่แนะนำทั้งหมดไว้ในที่เดียว พร้อมคำอธิบายตามภาษาของแอป
- **ในแชต** เปิดเมนู **+** ข้างช่องพิมพ์ของแผง AI ใดก็ได้ เลือก **สกิล** ติ๊กหนึ่งรายการแล้วส่ง สกิลจะแนบไปกับข้อความนั้นเท่านั้น

---

## <a id="command-line-and-agent-skill"></a>บรรทัดคำสั่งและสกิลสำหรับเอเจนต์

ทุกอย่างที่แอปทำกับไฟล์ได้ บรรทัดคำสั่ง `genoffice` ก็ทำได้จากเทอร์มินัล:
ตรวจสอบ แปลง สร้าง อ่าน และแก้ไข Word, Excel, PowerPoint, PDF, Markdown
และ HTML บนเอนจินเดียวกันแบบ headless มันติดตั้งมาพร้อม GenOffice
ไม่ต้องการรันไทม์ของตัวเอง และไม่เคยส่งเอกสารไปที่ใดเลย เมื่อจับคู่กับ
**สกิลสำหรับเอเจนต์** ที่รวมมาให้ มันเปลี่ยนเอเจนต์เขียนโค้ดให้เป็นผู้ทำงาน
เอกสารที่ผลิตไฟล์ Office จริง ไม่ใช่ของเทียบเคียงในรูป Markdown

**ใช้งานได้กับ:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode และ Windsurf ได้ทันทีโดยไม่ต้องตั้งค่าเพิ่ม รวมถึงเอเจนต์อื่นใดที่อ่านสกิลได้
และผ่าน [เซิร์ฟเวอร์ MCP](#mcp-server) ยังรองรับ Claude Desktop และไคลเอนต์ MCP ทุกตัว

### ติดตั้งสกิล

| วิธี                                   | สิ่งที่เกิดขึ้น                                                                                                                                                    |
| -------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **การตั้งค่า → การเชื่อมต่อ** ในแอป    | แสดงรายการเอเจนต์ที่พบในคอมพิวเตอร์เครื่องนี้ คลิกเดียวเขียนสกิลลงในแต่ละตัวที่คุณเลือก ปุ่ม **Update** จะปรากฏเมื่อรีลีสของ GenOffice มาพร้อมสกิลเวอร์ชันใหม่กว่า |
| **ดาวน์โหลดเป็น zip** ในหน้าเดียวกัน   | โครงสร้างที่ claude.ai แอปเดสก์ท็อป Claude และผู้ช่วยอื่นๆ ยอมรับเป็นสกิลที่อัปโหลด                                                                                |
| `npx skills add genspark-ai/genoffice` | ติดตั้งจาก repository นี้ลงในเอเจนต์ใดก็ได้ที่รองรับสกิล                                                                                                           |

จากนั้นเริ่มแชทใหม่แล้วขอเอกสารสักฉบับ สกิลจะสอนเอเจนต์ว่าเมื่อใดควรใช้
`genoffice` วิธีอ่านไฟล์ก่อนแก้ไข และวิธีตรวจสอบงานของตัวเอง

### เริ่มต้นอย่างรวดเร็วจากเทอร์มินัล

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

ทุกคำสั่งพิมพ์สรุปหนึ่งบรรทัด หรือออบเจ็กต์ JSON เดียวเมื่อใช้ `--json`
การแก้ไขเป็นแบบอะตอมิก: op ที่ถูกปฏิเสธจะไม่แตะไฟล์เลยและส่งกลับพร้อม
ข้อความแนะนำวิธีแก้ `genoffice help` แสดงรายการคำสั่งทั้งหมดในปัจจุบัน
เอกสารอ้างอิงฉบับเต็มอยู่ที่ [packages/cli/README.md](../../packages/cli/README.md)

### สิ่งที่เอเจนต์รันจริงๆ

เดคระบบสุริยะใน[เดโม](#demo)ใช้พรอมป์เพียงครั้งเดียวใน Claude Code เบื้องหลังนั้น
เอเจนต์ทำตามเวิร์กโฟลว์เป็นขั้นตอนของสกิล และ CLI ตรวจสอบทุกขั้นตอน
ก่อนที่ขั้นตอนถัดไปจะเริ่ม:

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

ไม่มีการเรียกโมเดลเกิดขึ้นภายใน `genoffice`: เอเจนต์เป็นฝ่ายคิด CLI
เป็นฝ่ายสร้างและตรวจสอบ และผลลัพธ์เปิดใน GenOffice หรือ PowerPoint
เป็นไฟล์ `.pptx` ธรรมดา

### <a id="mcp-server"></a>เซิร์ฟเวอร์ MCP

คำสั่งชุดเดียวกันนี้ใช้งานได้เป็นเครื่องมือ
[Model Context Protocol](https://modelcontextprotocol.io) เช่นกัน สำหรับ
ผู้ช่วยที่รันเทอร์มินัลไม่ได้ หรือที่คุณไม่อยากให้สิทธิ์เทอร์มินัล มีสองวิธี
ในการเชื่อมต่อ ทั้งสองแบบมาพร้อมโค้ดตัวอย่างที่คัดลอกใช้ได้ทันทีใน
**การตั้งค่า → การเชื่อมต่อ → MCP**:

| วิธี                               | รายละเอียด                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| ---------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (แนะนำ)    | เซิร์ฟเวอร์ stdio ที่ผู้ช่วยสั่งรันเอง โดยไม่ต้องเปิด GenOffice ค้างไว้ มีเครื่องมือหนึ่งตัวต่อหนึ่งคำสั่ง (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) รวมถึงขั้นตอนสร้างเดคแบบเป็นขั้น `deck_start` → `deck_page` → `deck_build` → `deck_replace` ops, spec และ Markdown ส่งแบบ inline ทั้งหมด ไคลเอนต์ที่ไม่มีระบบไฟล์ก็ยังใช้งานได้ |
| **B · เซิร์ฟเวอร์ HTTP ในเครื่อง** | ทำงานอยู่ภายในแอป GenOffice ที่ `http://127.0.0.1:3093/mcp` (Streamable HTTP รองรับ SSE แบบเก่าด้วย) เครื่องมือของมันขับเคลื่อนแท็บเอดิเตอร์ Word ที่มองเห็นได้: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session` คุณเฝ้าดูเอกสารค่อยๆ เป็นรูปเป็นร่างได้ ปิดอยู่โดยค่าเริ่มต้น เปิดใช้ได้ในแผงตั้งค่าเดียวกัน                                                                                                                                   |
| **C · `genoffice mcp --http`**     | ชุดเครื่องมือ stdio ในรูปเซิร์ฟเวอร์ Streamable HTTP สำหรับไคลเอนต์บนเครื่องอื่น: คอนเทนเนอร์ แซนด์บ็อกซ์ หรือเครื่องที่ใช้ร่วมกันในเครือข่ายของคุณ ไฟล์เดินทางไปกับการเรียก: `PUT /files/<name>` อัปโหลดไฟล์แล้วส่ง URL กลับมา พารามิเตอร์ `file` ทุกตัวรับ URL แบบ http(s) และเครื่องมือที่เขียนไฟล์จะส่งไฟล์กลับเป็น URL สำหรับดาวน์โหลด พร้อมไบต์ในรูป resource ของ MCP เมื่อไฟล์มีขนาดเล็ก `--host 0.0.0.0` เปิดให้เข้าถึงจากเครือข่าย ส่วน `--token` ใช้ป้องกัน                              |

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

เมื่อใช้ผ่าน HTTP ทุกเซสชันจะได้โฟลเดอร์ชั่วคราวส่วนตัว พาธแบบ relative
และโฟลเดอร์เดคจะถูก resolve ภายในโฟลเดอร์นั้น ไม่มี `open` ให้ใช้ และเมื่อไม่ได้ตั้งค่า
`GENOFFICE_ALLOWED_ROOTS` เครื่องมือจะออกนอกที่เก็บไฟล์ของเซิร์ฟเวอร์เองไม่ได้
`render`, `convert` เป็น PDF และ `create_pdf` ยังคงเริ่มโปรเซส GenOffice แบบซ่อน
โฮสต์แบบ headless จึงต้องติดตั้งแอปไว้และมีจอแสดงผลเสมือน (`xvfb-run`)

`genoffice` ที่นี่คือ CLI ตัวเดียวกับที่มาพร้อมแอป (บน macOS อยู่ที่
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; แผงตั้งค่า
จะแสดง path ที่แน่นอนของเครื่องคุณ) เซิร์ฟเวอร์นี้มีคำแนะนำเวิร์กโฟลว์ของ
ตัวเองและเปิดให้ใช้เอกสารอ้างอิงการทำงานเป็น resource `genoffice://guide/*`
จึงไม่จำเป็นต้องใช้สกิลเลย สกิลกับเซิร์ฟเวอร์ MCP อยู่ร่วมกันได้ โดยผู้ช่วย
เป็นฝ่ายเลือกใช้ตัวใดตัวหนึ่ง ความสามารถบนคลาวด์ (`search`, `image`,
`media`) ยังคงผ่านผู้ให้บริการที่ตั้งค่าไว้ใน GenOffice ส่วนที่เหลือทั้งหมด
ทำงานในเครื่อง และ `GENOFFICE_ALLOWED_ROOTS` จำกัดทุกเครื่องมือให้อยู่ใน
โฟลเดอร์ที่คุณระบุเท่านั้น

เดคพลังงานหมุนเวียนใน[เดโม](#demo)คือสิ่งที่พรอมป์เดียวใน Claude Code ซึ่ง
เชื่อมต่อกับเซิร์ฟเวอร์ genoffice MCP เพียงตัวเดียว มีหน้าตาเป็นอย่างไรใน
ระดับโปรโตคอล:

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

สามสิบแปดครั้งของการเรียก ประมาณสิบสามนาที และผู้ช่วยไม่แตะเทอร์มินัลเลยสักครั้ง: ข้อมูล ภาพถ่าย คู่มือ การตรวจสอบ และผลเรนเดอร์ทั้งหมดเดินทางมาในรูปผลลัพธ์ของเครื่องมือ MCP มีเพียง `search` และ `media` เท่านั้นที่ออกจากเครื่อง ไปยังผู้ให้บริการที่ตั้งค่าไว้ใน GenOffice

## <a id="download"></a>ดาวน์โหลด

| แพลตฟอร์ม                            | ความต้องการของระบบ                                    | ดาวน์โหลด                                                                                  |
| ------------------------------------ | ----------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                             | [`.dmg` ล่าสุด (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)          |
| **macOS** — Intel (x64)              | macOS 11+                                             | [`.dmg` ล่าสุด (x64)](https://github.com/genspark-ai/genoffice/releases/latest)            |
| **Windows** (x64, พีซีทั่วไป)        | Windows 10+, Intel/AMD                                | [ตัวติดตั้ง `-x64.exe` ล่าสุด](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** บน Arm (ARM64)           | Windows 11 on Arm (Snapdragon X และรุ่นใกล้เคียง)     | [ตัวติดตั้ง `-arm64.exe` ล่าสุด](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 ขึ้นไป)             | [`.deb` ล่าสุด](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [`.rpm` ล่าสุด](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — ดิสโทรอื่นๆ              | x86_64, glibc 2.34+, FUSE 2                           | [`.AppImage` ล่าสุด](https://github.com/genspark-ai/genoffice/releases/latest)             |

บิลด์ทั้งหมดมาจาก `main` ตัวติดตั้ง macOS และ Windows ผ่านการลงนามแล้ว
เวอร์ชันเก่ากว่านี้ดูได้ที่หน้า [Releases](https://github.com/genspark-ai/genoffice/releases)

<details>
<summary><b>การติดตั้งบน Linux</b></summary>

ไฟล์ deb ติดตั้งด้วย apt — จะดึงดีเพนเดนซีที่ต้องใช้และเพิ่ม GenOffice
ลงในเมนูแอปพลิเคชันให้อัตโนมัติ:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

บน Fedora / ตระกูล RHEL / openSUSE ให้ติดตั้งไฟล์ rpm แทน:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

ไฟล์ deb และ rpm ยังเพิ่มเทมเพลตเปล่าสำหรับ Dolphin ของ KDE Plasma ด้วย:
คลิกขวาในโฟลเดอร์ → **Create New** จะมีรายการ _GenOffice Document_,
_GenOffice Spreadsheet_ และ _GenOffice Presentation_ เทมเพลตเหล่านี้อยู่ใน
`/usr/share/templates` และจะถูกลบออกไปพร้อมกับแพ็กเกจ

ไฟล์ AppImage รันได้ทันทีในตำแหน่งที่อยู่: ติดตั้งรันไทม์ FUSE 2
(`sudo apt install libfuse2`; บน Ubuntu 24.04 แพ็กเกจคือ `libfuse2t64`)
กำหนดสิทธิ์ให้ไฟล์รันได้ แล้วรัน:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

บน Chromebook แพ็กเกจเดียวกันรันได้ในสภาพแวดล้อม Linux (Crostini) — ดูรายละเอียดที่ [docs/platforms/chromeos.md](../platforms/chromeos.md)

</details>

## หลักการทำงาน

แอป Electron เจ็ดตัว — Docs, Sheets, Slides, PDF, Markdown, HTML และเชลล์
แบบแท็บ — ใช้เอนจินร่วมกันเป็นชุดแพ็กเกจ TypeScript แท้ๆ บวก sidecar Rust
สำหรับ `.xlsx` ไฟล์ต้นฉบับคือแหล่งข้อมูลจริงเสมอ: การแก้ไขจะถูกใช้เป็นแพตช์
เฉพาะจุด และทุกอย่างที่เอดิเตอร์ไม่ได้แตะจะคงเดิมทุกรอบการเปิด-บันทึก

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

ทัวร์แพ็กเกจแต่ละตัว (เอนจิน docx/pptx, `pdf2docx`, `html2docx`, แกนหลัก
ของเอเจนต์ และผู้ให้บริการ) อยู่ใน [CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages)

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>ไฟล์รุ่นเก่าและไฟล์ ODF เปิดเป็นสำเนาที่แปลงแล้ว

ฟอร์แมตที่ GenOffice เขียนกลับไม่ได้ — Word รุ่นเก่า `.doc`/`.dot`, Hancom
`.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, PowerPoint รุ่นเก่า `.ppt` และตระกูล
OpenDocument (`.odt`, `.ott`, `.ods`, `.ots`, `.odp`, `.otp`) — ถือเป็นการนำเข้า
ไม่ใช่ไฟล์เนทิฟ เมื่อเปิดไฟล์ประเภทนี้ ไฟล์จะถูกแปลงบนเครื่องของคุณเป็นสำเนา `.docx`,
`.xlsx` หรือ `.pptx` แล้วเปิดสำเนานั้น ไฟล์ต้นฉบับจะไม่ถูกอ่านอีกและไม่ถูกเขียนทับเลย

- Docs และ Slides จะถามก่อนว่าจะวางสำเนาไว้ที่ใด (ค่าเริ่มต้นคือ `.docx`/`.pptx`
  ชื่อเดียวกันข้างไฟล์ต้นฉบับ) การบันทึกทุกครั้งหลังจากนั้นจึงลงที่นั่น ไฟล์ `.ppt`
  แปลงมาพร้อม master รูปทรงของ shape สีเติม รูปภาพ และการจัดรูปแบบข้อความ
  เดคจึงมีหน้าตาเหมือนที่ PowerPoint แสดง ส่วนโน้ต แอนิเมชัน ทรานซิชัน
  และไฮเปอร์ลิงก์ยังไม่ถูกนำมาด้วย
- Sheets เปิดเวิร์กบุ๊กที่แปลงแล้วทันที และส่งการบันทึกครั้งแรกผ่าน Save As ไปยัง
  `.xlsx` ไฟล์ใหม่ `.csv` เป็นข้อยกเว้น: ยังคงเป็น `.csv` เหมือนเดิม
  และการบันทึกจะเขียนค่ากลับลงใน `.csv` เช่นเดียวกับ Excel
- การแปลงเป็นแบบทางเดียว และอาจตัดฟีเจอร์ที่ฟอร์แมตต้นทางมีแต่ OOXML ไม่มีออกไป
  `.doc`, `.ppt`, `.hwp` และฟอร์แมต ODF จะแสดงกล่องยืนยันที่แจ้งเรื่องนี้ ติ๊ก
  "ครั้งถัดไปแปลงทันทีโดยไม่ต้องถาม" เพื่อข้ามไป และ "ถามก่อนแปลงไฟล์รูปแบบเก่า"
  ใน Settings → General จะเปิดกลับมาอีกครั้ง

## การพัฒนา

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

แอป sheets ยังต้องการ Rust toolchain สำหรับ xlsx sidecar เพิ่มเติม
(`cargo` ต้องอยู่ใน PATH); `npm run build -w @genoffice/sheets` จะคอมไพล์
ให้อัตโนมัติ ดู [CONTRIBUTING.md](../../CONTRIBUTING.md) สำหรับการตรวจสอบ
ที่การเปลี่ยนแปลงทุกครั้งต้องผ่าน และวิธีที่ pull request จะถูกรวมเข้าโปรเจกต์

## คอมมูนิตี้

GenOffice อยู่ในระหว่างการพัฒนาอย่างต่อเนื่อง และความคิดเห็นของคุณ
มีส่วนกำหนดทิศทางของมัน

- **รายงานบั๊กหรือขอฟีเจอร์ใหม่** ได้ที่
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues)
- **เข้าร่วมกลุ่มแชทของ GenOffice** ได้ที่
  [GenTeam](https://genoffice.ai/join) เพื่อพูดคุยกับทีมงานและผู้ใช้คนอื่นๆ
- **ติดตาม [@merrickbuilds](https://x.com/merrickbuilds) บน X** เพื่อดูบันทึกรีลีส
  เดโม และสิ่งที่กำลังจะสร้างต่อไป
- **ให้ดาว repo นี้** หาก GenOffice มีประโยชน์กับคุณ — เป็นวิธีที่ดีที่สุด
  ในการสนับสนุนโปรเจกต์นี้

## คำถามที่พบบ่อย

<details>
<summary><b>GenOffice ฟรีหรือไม่</b></summary>

ใช่ GenOffice ฟรีและโอเพนซอร์สภายใต้สัญญาอนุญาต Apache-2.0 — ไม่มีช่วง
ทดลองใช้ ไม่มีระดับที่ต้องเสียเงินสำหรับตัวแอปเอง

</details>

<details>
<summary><b>GenOffice เปิดไฟล์ Microsoft Word, Excel และ PowerPoint ได้หรือไม่</b></summary>

ได้ GenOffice เปิดและบันทึกไฟล์ `.docx`, `.xlsx` และ `.pptx` แบบดั้งเดิม
การบันทึกคงบิตต่อบิต: ส่วนของไฟล์ที่คุณไม่ได้แตะจะถูกเขียนกลับเหมือนเดิม
ทุกไบต์ เอกสารจึงยังใช้งานได้ต่อใน Microsoft Office
ไฟล์รุ่นเก่า `.doc`/`.dot`, `.xls` และ `.ppt` ก็เปิดได้เช่นกัน โดยเปิดเป็นสำเนา
`.docx`/`.xlsx`/`.pptx` ที่แปลงแล้ว — ดู
[ไฟล์รุ่นเก่าและไฟล์ ODF เปิดเป็นสำเนาที่แปลงแล้ว](#legacy-and-odf-files-open-as-converted-copies)

</details>

<details>
<summary><b>GenOffice ใช้งานแบบออฟไลน์ได้หรือไม่</b></summary>

การแก้ไขเอกสารทำงานในเครื่องทั้งหมด — ไฟล์ไม่ออกจากเครื่องของคุณเลย
เมื่อเปิด แก้ไข บันทึก หรือแปลง ฟีเจอร์ AI (เอเจนต์ การค้นหา เครื่องมือภาพ)
ต้องมีการเชื่อมต่อเครือข่าย โดยลงชื่อเข้าใช้ด้วย Genspark หรือใช้คีย์ API
โมเดลของคุณเอง

</details>

<details>
<summary><b>GenOffice แก้ไขไฟล์ PDF ได้หรือไม่</b></summary>

ได้ — การแก้ไขข้อความและภาพใน PDF จริง ที่เขียน content stream ของหน้า
ใหม่โดยคงฟอนต์เดิมไว้ ไม่ใช่การแปะ annotation ทับ

</details>

<details>
<summary><b>GenOffice แปลง PDF เป็น Word, Excel หรือ PowerPoint ได้หรือไม่</b></summary>

ได้ — ทำงานในเครื่องทั้งหมด: การดึงข้อมูลระดับตัวอักษรด้วย PDFium
ร่วมกับการวิเคราะห์เลย์เอาต์แบบตามเรขาคณิต ไม่ต้องใช้บริการคลาวด์
ไม่ต้องอัปโหลด หน้าที่สแกนมาก็รองรับด้วย: บน macOS และ Windows ระบบ OCR
จะอ่านให้ จึงแปลงเป็นข้อความที่แก้ไขได้ ไม่ใช่ภาพของหน้ากระดาษ

</details>

<details>
<summary><b>ใช้โมเดล AI หรือคีย์ API ของตัวเองได้หรือไม่</b></summary>

ได้ นอกจากการลงชื่อเข้าใช้ด้วย Genspark ที่ไม่ต้องใช้คีย์แล้ว GenOffice
ยังรองรับการใช้คีย์ของคุณเองกับ Claude, OpenAI, Gemini, DeepSeek, Kimi,
GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud และ OpenCode Zen/Go
พร้อม endpoint ที่รองรับ OpenAI-compatible ใดๆ — รวมถึงเซิร์ฟเวอร์โมเดล
ในเครื่องด้วย การค้นหา การสร้างภาพ และการวิเคราะห์ภาพ/วิดีโอ ใช้คีย์
แยกของตัวเองภายใต้ Settings → AI Media & Search

</details>

<details>
<summary><b>ปิดแผง AI ได้หรือไม่</b></summary>

ได้ Settings → AI มีสวิตช์ **Show the AI sidebar** เมื่อปิด เอดิเตอร์ทุกตัวจะซ่อน
แถบด้านข้าง และเอกสารใหม่จะไม่เปิดแถบนี้ขึ้นเองอีก การสั่งงาน AI อย่างชัดเจน —
ปุ่มในริบบอนหรือรายการในเมนู — ยังคงเปิดแผงสำหรับเอกสารนั้น และเมื่อปิดแผง
ก็กลับไปซ่อนตามเดิม

</details>

<details>
<summary><b>GenOffice แปลง HTML เป็น Word ได้หรือไม่</b></summary>

ได้ — Export as Word ในแอป HTML สร้าง `.docx` ที่แก้ไขได้แบบเนทิฟทั้งหมด
ในเครื่อง หน้าเว็บถูกเรนเดอร์ใน Chromium ที่มีในตัวและลดรูปลงเป็นโครงสร้าง
Word จริง: หัวเรื่อง พารากราฟ รายการ ตาราง การ์ด แถวข้อมูล KPI ฟิลด์ฟอร์ม
และพื้นหลังของหน้า มีเพียงองค์ประกอบภาพที่ไม่มีสิ่งเทียบเท่าใน Word
(กราฟ ไอคอน กล่องที่ตกแต่ง) เท่านั้นที่จะถูกฝังเป็นภาพ

</details>

<details>
<summary><b>สั่งงาน GenOffice จาก Claude Code, Codex, Cursor หรือสคริปต์ได้หรือไม่</b></summary>

ได้ GenOffice ติดตั้งบรรทัดคำสั่ง `genoffice` ที่รันเอนจินเดียวกันแบบ headless:
ตรวจสอบ แปลง สร้าง อ่าน และแก้ไขเอกสารจากเทอร์มินัลหรือสคริปต์ พร้อมเอาต์พุต
`--json` สำหรับโปรแกรม สกิลสำหรับเอเจนต์ที่รวมมาให้สอน Claude Code, Codex,
Cursor, Gemini CLI, GitHub Copilot, OpenCode และ Windsurf ให้ใช้งานมัน
ติดตั้งได้จาก **การตั้งค่า → การเชื่อมต่อ** ดู
[บรรทัดคำสั่งและสกิลสำหรับเอเจนต์](#command-line-and-agent-skill)

</details>

<details>
<summary><b>GenOffice เก็บข้อมูลอะไรบ้างหรือไม่</b></summary>

บิลด์ที่แพ็กเกจอย่างเป็นทางการส่งข้อมูลวิเคราะห์การใช้งานแบบจำกัดเป็นค่า
เริ่มต้น และคุณสามารถปิดการรายงานได้ทุกเมื่อที่ Settings → General ข้อมูล
วิเคราะห์จะไม่ส่งเนื้อหาเอกสาร ชื่อไฟล์ พาธไฟล์ ข้อมูลบัญชี หรือที่อยู่อีเมล
ดู [GenOffice Privacy](../../PRIVACY.md) สำหรับรายละเอียดเหตุการณ์และข้อมูล
ทั้งหมดที่เปิดเผย

</details>

## ความปลอดภัย

ดู [SECURITY.md](../../SECURITY.md) สำหรับสถานะความปลอดภัยของโปรเซส
(การแซนด์บ็อกซ์ renderer, การตรวจสอบ IPC, การกั้นลิงก์ภายนอก) และโมเดล
ภัยคุกคามสำหรับเนื้อหาที่สร้างโดย AI

## คำขอบคุณ

GenOffice จะไม่สามารถเกิดขึ้นได้หากไม่มีโครงการโอเพนซอร์สเหล่านี้:

- [Electron](https://www.electronjs.org/) — รันไทม์เดสก์ท็อปสำหรับทุกแอป
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — คอร์ของ UI
  สเปรดชีตที่ Sheets ต่อยอดมา
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, ฝังผ่าน
  [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) — เอนจิน
  content-stream ที่อยู่เบื้องหลังการแก้ไขข้อความและภาพ PDF ของจริง
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) และ
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — การเรนเดอร์ PDF
  และการประกอบเอกสาร
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  บล็อกเอดิเตอร์ใน Docs และ Markdown
- [CodeMirror](https://codemirror.net/) (MIT) — ซอร์สเอดิเตอร์ใน HTML
- [Konva](https://konvajs.org/) — การเรนเดอร์บนแคนวาสสำหรับ Slides และกราฟ
  ใน Sheets
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — มาตรวัดการ
  shaping ข้อความสำหรับสคริปต์ที่ซับซ้อน
- [calamine](https://github.com/tafia/calamine) และ
  [IronCalc](https://github.com/ironcalc/IronCalc) — เลเยอร์การอ่านและ
  การคำนวณของ xlsx sidecar ที่เขียนด้วย Rust
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — ตัวถอดรหัส
  MicroType Express สำหรับฟอนต์ PowerPoint ที่ฝังมา ซึ่งพอร์ตมาเป็น
  TypeScript
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — อ่านเอกสาร `.hwp` แบบไบนารี
  ให้เป็น HWPX สำหรับการนำเข้า Hancom บิลด์ WebAssembly ของมันมี Rust crate และพอร์ต
  Volexity hwp-extract ที่ระบุไว้ในประกาศของบุคคลที่สามรวมอยู่ด้วย "한글", "한컴",
  "HWP" และ "HWPX" เป็นเครื่องหมายการค้าจดทะเบียนของ Hancom Inc. และ GenOffice
  ไม่มีความเกี่ยวข้องกับ Hancom
- [React](https://react.dev/) (MIT) — เลเยอร์ UI ของทุกแอป
- [Mermaid](https://mermaid.js.org/) (MIT) และ [KaTeX](https://katex.org/)
  (MIT) — แผนภาพและสมการคณิตศาสตร์ใน Markdown และ Docs
- [opentype.js](https://opentype.js.org/) (MIT) — การแยกวิเคราะห์ฟอนต์สำหรับ
  มาตรวัดและการค้นหา glyph
- [JSZip](https://stuk.github.io/jszip/) (MIT) และ
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — เลเยอร์คอนเทนเนอร์ OOXML และ XML
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — ชุดไอคอนทั่วทั้งริบบอน
- [electron-updater](https://www.electron.build/) (MIT) — การอัปเดตในแอป
- ฟอนต์ Liberation, Carlito, Caladea และ Noto CJK (OFL/Apache-2.0) —
  ฟอนต์เอกสารที่รวมมาให้

`npm run notices` จะสร้างสรุปสัญญาอนุญาตของบุคคลที่สามที่รวมมาให้ใหม่
(`tools/gen-third-party-notices.mjs`); ดีเพนเดนซีรันไทม์ทั้งหมดอยู่ภายใต้
MIT/Apache-2.0/BSD-3-Clause/OFL

## สัญญาอนุญาต

GenOffice อยู่ภายใต้สัญญาอนุญาต [Apache License 2.0](../../LICENSE)
โดยมีข้อยกเว้นหนึ่งข้อ: ไดเรกทอรี `ee/` สงวนไว้สำหรับโมดูลระดับองค์กร
ในอนาคต และอยู่ภายใต้ [GenOffice Enterprise License](../../ee/LICENSE)

ชื่อและโลโก้ของ GenOffice และ Genspark เป็นเครื่องหมายการค้าของ
Mainfunc, Inc. สัญญาอนุญาต Apache-2.0 ไม่ได้ให้สิทธิ์ในการใช้เครื่องหมาย
เหล่านี้ (ดูข้อ 6) โปรเจกต์ที่ fork ไปควรใช้แบรนด์ของตัวเอง
