\
    import os
    import streamlit as st
    import tempfile
    import math
    from youtube_transcript_api import YouTubeTranscriptApi, TranscriptsDisabled, NoTranscriptFound
    from gtts import gTTS
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    try:
        from moviepy.editor import ColorClip, AudioFileClip, concatenate_videoclips
    except Exception:
        ColorClip = None
        AudioFileClip = None
        concatenate_videoclips = None
    import json

    # Config per user choices
    TEACHER_NAME = "ميس ايه"  # user's chosen name
    ROBOT_STYLE = "مزيج"  # mix of robots/animals/kids
    TONE = "مشجعة معًا"
    INCLUDE_BG_MUSIC = False  # user chose No

    # Optional Gemini integration via GEMINI_API_KEY (set in Streamlit Cloud as env var)
    USE_GEMINI = False
    try:
        import google.generativeai as genai
        GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
        if GEMINI_API_KEY:
            genai.configure(api_key=GEMINI_API_KEY)
            USE_GEMINI = True
    except Exception:
        USE_GEMINI = False

    st.set_page_config(page_title="يلا نذاكر بذكاء - ميس ايه", page_icon="🤖", layout="centered")
    st.markdown(
        """
        <style>
        body { background: linear-gradient(135deg, #FFD7FF 0%, #FFF6A7 50%, #A8FFD1 100%); }
        .card { background: #FFFFFFCC; padding:16px; border-radius:14px; box-shadow:0 8px 20px rgba(0,0,0,0.08); }
        .big-btn { font-size:18px; padding:10px 14px; border-radius:12px; }
        </style>
        """, unsafe_allow_html=True
    )

    st.title("🤖 يلا نذاكر بذكاء — مع " + TEACHER_NAME)
    st.caption("أسلوب: " + TONE + " · شخصيات: " + ROBOT_STYLE)

    youtube_url = st.text_input("🔗 ضع رابط فيديو YouTube هنا:")
    output_choice = st.selectbox("نوع المخرجات:", ("فيديو بصوت وتوضيحات", "شرائح PowerPoint (عرض)"))
    generate_questions = st.checkbox("توليد الأسئلة (6 MCQ, 4 T/F, 3 قصيرة, 1 تفكير)", value=True)
    enable_scoring = st.checkbox("تفعيل نظام التقييم والدرجات", value=True)

    def extract_video_id(url):
        if "v=" in url:
            return url.split("v=")[1].split("&")[0]
        if "youtu.be/" in url:
            return url.split("youtu.be/")[1].split("?")[0]
        return None

    def call_gemini(prompt_text):
        try:
            if not USE_GEMINI:
                return None
            resp = genai.generate_text(model="text-bison-001", prompt=prompt_text, max_output_tokens=800)
            return resp.text
        except Exception as e:
            st.warning("خطأ في استدعاء Gemini: " + str(e))
            return None

    if st.button("ابدأ التحليل والإنشاء ✨"):
        if not youtube_url.strip():
            st.error("لو سمحت ضع رابط يوتيوب صالح.")
        else:
            vid = extract_video_id(youtube_url)
            if not vid:
                st.error("لم أتمكن من استخراج معرّف الفيديو. تأكد من الرابط.")
            else:
                st.info("أحاول الحصول على تفريغ الفيديو (Transcript)...")
                transcript = ""
                try:
                    t = YouTubeTranscriptApi.get_transcript(vid, languages=['ar','ar-EG','en'])
                    transcript = ' '.join([seg['text'] for seg in t])
                except (TranscriptsDisabled, NoTranscriptFound):
                    st.warning("التفريغ غير متاح لهذا الفيديو. الرجاء لصق النص يدوياً إذا أمكن.")
                    transcript = st.text_area("📋 الصق نص التفريغ هنا (إذا لم يتوفر تلقائياً):", height=220)
                except Exception as e:
                    st.warning("حصل خطأ أثناء سحب التفريغ: " + str(e))
                    transcript = st.text_area("📋 الصق نص التفريغ هنا (إذا لم يتوفر تلقائياً):", height=220)

                if not transcript or len(transcript.strip()) < 20:
                    st.error("لا يوجد نص صالح للتحليل. أضف تفريغًا أو جرّب فيديو آخر.")
                else:
                    st.success("تم الحصول على نص الدرس — جاري توليد المخرجات...")

                    # Build teacher prompt
                    prompt = ("أنت مدرس لطفل في الصف الخامس باللهجة المصرية. اقرأ النص التالي ثم قدم مخرجات مرتبة:\n"
                              "1) شرح مبسط لكل النقاط المهمة (جمل قصيرة، مثال واحد على الأقل).\n"
                              "2) ملخص لا يتجاوز 7 أسطر.\n"
                              "3) أسئلة: 6 MCQ (مع 4 اختيارات والإجابة الصحيحة)، 4 T/F، 3 Short answer، 1 Thinking question مع نموذج إجابة.\n"
                              "4) قدم نظام تقييم (Rubric) يوضح درجات كل نوع سؤال بحيث المجموع من 100.\n\n"
                              "النص:\n" + transcript[:20000])

                    gemini_text = call_gemini(prompt)
                    if gemini_text:
                        # try to parse JSON inside gemini output
                        start = gemini_text.find('{')
                        end = gemini_text.rfind('}')
                        if start!=-1 and end!=-1:
                            try:
                                parsed = json.loads(gemini_text[start:end+1])
                                explanation = parsed.get('explanation','')
                                summary = parsed.get('summary','')
                                questions = parsed.get('questions',[])
                                rubric = parsed.get('rubric',{})
                            except Exception:
                                explanation = gemini_text[:1500]
                                summary = gemini_text[1500:2500] if len(gemini_text)>1500 else ''
                                questions = []
                                rubric = {}
                        else:
                            explanation = gemini_text[:1500]
                            summary = gemini_text[1500:2500] if len(gemini_text)>1500 else ''
                            questions = []
                            rubric = {}
                    else:
                        # Local fallback: simple splitting and templated questions
                        explanation = "الشرح المبسّط:\n" + transcript[:1000]
                        summary = transcript[:600] + " ..."
                        questions = []
                        # create simple MCQs from first sentences (template)
                        sent = transcript.split('.')
                        for i in range(6):
                            qtext = (sent[i][:120] + "...") if i < len(sent) else "اكتب سؤالًا مفتوحًا"
                            questions.append({"type":"MCQ","q":f"سؤال {i+1}: {qtext}","choices":["أ","ب","ج","د"],"answer":"أ"})
                        for i in range(4):
                            questions.append({"type":"TF","q":f"سؤال صح/خطأ {i+1}: {sent[i][:80]} ...","answer":"صح"})
                        for i in range(3):
                            questions.append({"type":"Short","q":f"سؤال قصير {i+1}: اذكر معلومة من الدرس.","answer":""})
                        questions.append({"type":"Thinking","q":"سؤال تفكير: كيف تطبّق ما تعلمته في حياتك؟","answer":"نموذج إجابة"})
                        rubric = {"MCQ":6,"TF":4,"Short":6,"Thinking":10}

                    st.subheader("🧠 الشرح المبسّط")
                    st.write(explanation)
                    st.subheader("📝 الملخص")
                    st.write(summary)

                    # Generate PPTX (enhanced professional slides)
                    prs = Presentation()
                    title_layout = prs.slide_layouts[0]
                    slide = prs.slides.add_slide(title_layout)
                    slide.shapes.title.text = "شرح الدرس — " + TEACHER_NAME
                    slide.placeholders[1].text = f"المصدر: {youtube_url}"

                    # split explanation into slide-sized chunks
                    chunk_size = 700
                    chunks = [explanation[i:i+chunk_size] for i in range(0, len(explanation), chunk_size)]
                    for i, ch in enumerate(chunks[:12]):
                        s = prs.slides.add_slide(prs.slide_layouts[1])
                        s.shapes.title.text = f"جزء {i+1}"
                        tf = s.shapes.placeholders[1].text_frame
                        tf.text = ch[:1000]
                        for p in tf.paragraphs:
                            for r in p.runs:
                                r.font.size = Pt(18)
                                r.font.name = 'Arial'
                                r.font.color.rgb = RGBColor(33, 33, 33)

                    tmp_ppt = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
                    prs.save(tmp_ppt.name)
                    st.success("✅ تم إنشاء شرائح PowerPoint احترافية للتحميل.")
                    with open(tmp_ppt.name, "rb") as f:
                        st.download_button("⬇️ تحميل الشرائح (PPTX)", f, file_name=f"lesson_{vid}.pptx")

                    # Video generation (colored slides + TTS) if moviepy available and user chose video
                    if output_choice == "فيديو بصوت وتوضيحات" and ColorClip is not None:
                        st.info("⏳ جاري إنشاء فيديو شرح... هذا قد يستغرق وقتًا.")
                        clips = []
                        for i, ch in enumerate(chunks[:12]):
                            tfile = tempfile.NamedTemporaryFile(delete=False, suffix=".mp3")
                            try:
                                gTTS(text=ch[:900], lang="ar").save(tfile.name)
                                audio = AudioFileClip(tfile.name)
                                # choose playful carnival colors based on index
                                color = ((255 - (i*25))%256, (200 + (i*20))%256, (255 - (i*15))%256)
                                img_clip = ColorClip(size=(1280,720), color=color, duration=audio.duration)
                                img_clip = img_clip.set_audio(audio)
                                clips.append(img_clip)
                            except Exception as e:
                                st.warning(f"خطأ أثناء إنشاء TTS لجزء {i+1}: {e}")

                        if clips:
                            try:
                                final = concatenate_videoclips(clips, method="compose")
                                out_path = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4").name
                                final.write_videofile(out_path, fps=24, codec="libx264", audio_codec="aac", verbose=False, logger=None)
                                with open(out_path, "rb") as vf:
                                    st.video(vf.read())
                                with open(out_path, "rb") as ff:
                                    st.download_button("⬇️ تحميل الفيديو (MP4)", ff, file_name=f"lesson_{vid}.mp4")
                            except Exception as e:
                                st.error("فشل إنشاء الفيديو في هذه البيئة (قد لا يتوفر ffmpeg). استخدم PPTX أو شغّل الفيديو محليًا.")
                        else:
                            st.warning("لم يتم توليد مقاطع الفيديو — جرّب تشغيل PPTX محليًا.")

                    # Show questions and scoring rubric
                    st.subheader("❓ الأسئلة (المولّدة)")
                    st.write(questions)

                    st.subheader("🏅 نظام التقييم (Rubric)")
                    st.write(rubric)

                    # Simple scoring demo if enable_scoring
                    if enable_scoring:
                        st.markdown("### جرب النظام: أدخل إجابتك للأسئلة المتاحة")
                        total_possible = 0
                        total_score = 0
                        # handle MCQ and TF for demo scoring
                        if isinstance(questions, list):
                            for idx, q in enumerate(questions):
                                qid = f"q_{idx}"
                                if q.get("type") == "MCQ":
                                    opts = q.get("choices", ["أ","ب","ج","د"])
                                    ans = st.radio(q.get("q","سؤال"), opts, key=qid)
                                    total_possible += 1
                                    if ans == q.get("answer"):
                                        total_score += 1
                                elif q.get("type") == "TF":
                                    ans = st.radio(q.get("q","سؤال"), ["صح","خطأ"], key=qid)
                                    total_possible += 1
                                    if ans == q.get("answer"):
                                        total_score += 1
                        if st.button("احسب نتيجتي"):
                            if total_possible == 0:
                                st.warning("لا توجد أسئلة قابلة للتقييم الآن.")
                            else:
                                percent = math.ceil((total_score/total_possible)*100)
                                st.success(f"درجتك التجريبية: {percent}%")
                                if percent >= 80:
                                    st.balloons()
                                    st.info(f"{TEACHER_NAME}: ممتاز! استمري كده 🚀")
                                elif percent >= 50:
                                    st.info(f"{TEACHER_NAME}: شاطرة جدًا لكن راجعي الدرس تاني 😉")
                                else:
                                    st.warning(f"{TEACHER_NAME}: متقلقيش، ذاكرية تاني وهتتحسني ❤️")

    st.markdown("---")
    st.caption("ملاحظة: ضع GEMINI_API_KEY في متغيرات بيئة Streamlit لتفعيل Google Gemini. إنشاء الفيديو قد يفشل إن لم يتوفر ffmpeg; استخدم PPTX كخطة بديلة.")
