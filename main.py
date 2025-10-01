import streamlit as st
import speech_recognition as sr
import pyttsx3
import random
import threading
import time
import subprocess
import sys
from collections import defaultdict
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.svm import SVC
import joblib
import numpy as np
import os
import queue
import json
from datetime import datetime
import webbrowser
from question_bank import QUESTION_BANK

# ========== SPEECH RECOGNITION SETTINGS ==========
MICROPHONE_SETTINGS = {
    'device_index': 0,
    'sample_rate': 16000,
    'chunk_size': 1024,
    'timeout': 5,
    'phrase_time_limit': 10
}

# ========== AUDIO QUEUE FOR THREAD SAFETY ==========
audio_queue = queue.Queue()

# ========== MACHINE LEARNING SETUP ==========
class FeedbackGenerator:
    def __init__(self):
        self.vectorizer = TfidfVectorizer(max_features=1000)
        self.model = SVC(kernel='linear', probability=True)
        self.is_trained = False
        self.load_or_train_model()

    def load_or_train_model(self):
        if os.path.exists('svm_model.joblib') and os.path.exists('vectorizer.joblib'):
            try:
                self.model = joblib.load('svm_model.joblib')
                self.vectorizer = joblib.load('vectorizer.joblib')
                self.is_trained = True
                print("Loaded pre-trained SVM model")
            except:
                self.train_default_model()
        else:
            self.train_default_model()

    def train_default_model(self):
        X_train = [
            "I implemented a binary search algorithm for efficient data retrieval",
            "I used hash tables to optimize the lookup process",
            "I don't know how to solve this problem",
            "I would ask for help from a senior developer",
            "I have experience with team leadership and conflict resolution",
            "I communicate clearly and listen actively to team members",
            "I designed a digital filter using Verilog for signal processing",
            "For embedded systems, I optimize power consumption using sleep modes",
            "In VLSI design, I consider clock skew and power dissipation factors",
            "I implemented UART communication between microcontrollers",
            "I'm not familiar with CMOS fabrication process details",
            "For communication systems, I understand modulation techniques"
        ]
        y_train = [9, 8, 0, 4, 7, 8, 8, 7, 8, 7, 0, 6]
        
        X_vec = self.vectorizer.fit_transform(X_train)
        self.model.fit(X_vec, y_train)
        self.is_trained = True
        
        joblib.dump(self.model, 'svm_model.joblib')
        joblib.dump(self.vectorizer, 'vectorizer.joblib')
        print("Trained and saved default SVM model")

    def generate_feedback(self, answer, question_type):
        if not answer or len(answer.strip()) < 3:
            return "Please provide a more detailed answer", 0
            
        if not self.is_trained:
            return "System not ready for evaluation", 5
            
        answer = answer.lower()
        if any(word in answer for word in ["idk", "don't know", "no idea", "not sure", "i don't know"]):
            return "Consider researching this topic more", 0
            
        try:
            X = self.vectorizer.transform([answer])
            score = int(self.model.predict(X)[0])
            score = max(0, min(10, score))
            
            if len(answer.split()) < 5 and score > 5:
                score = min(5, score)
                
            feedback = self._create_detailed_feedback(score, question_type, answer)
            return feedback, score
        except Exception as e:
            print(f"Feedback error: {e}")
            return "Evaluation error", 5

    def _create_detailed_feedback(self, score, question_type, answer):
        feedback = f"Evaluation: {score}/10\n"
        
        if "Technical" in question_type:
            if score >= 8:
                feedback += "Excellent technical response! Your answer demonstrated "
                if "algorithm" in answer.lower():
                    feedback += "strong algorithmic thinking."
                elif "code" in answer.lower() or "program" in answer.lower():
                    feedback += "good practical coding knowledge."
                elif any(word in answer.lower() for word in ["circuit", "signal", "vlsi", "embedded"]):
                    feedback += "deep understanding of ECE concepts."
                else:
                    feedback += "strong technical knowledge."
            elif score >= 5:
                feedback += "Good technical response. Consider "
                if len(answer.split()) < 20:
                    feedback += "expanding your answer with more details."
                else:
                    feedback += "providing specific examples or applications."
            else:
                feedback += "Needs improvement. For technical questions:\n"
                feedback += "- Structure your answer clearly (Problem, Approach, Solution)\n"
                feedback += "- Include relevant technical terms\n"
                feedback += "- Provide examples if possible"
        else:
            if score >= 8:
                feedback += "Exceptional soft skills response! You demonstrated "
                if "team" in answer.lower():
                    feedback += "strong teamwork abilities."
                elif "communicate" in answer.lower():
                    feedback += "excellent communication skills."
                else:
                    feedback += "good behavioral understanding."
            elif score >= 5:
                feedback += "Good response. To improve:\n"
                feedback += "- Use the STAR method (Situation, Task, Action, Result)\n"
                feedback += "- Be more specific about your role and impact"
            else:
                feedback += "Needs work. For behavioral questions:\n"
                feedback += "- Structure your answer using STAR method\n"
                feedback += "- Focus on your specific contributions\n"
                feedback += "- Highlight what you learned"
        
        # ECE-specific feedback enhancements
        if "Technical" in question_type and any(word in answer.lower() for word in ["ece", "circuit", "signal", "vlsi", "embedded"]):
            feedback += "\n\nECE-specific tips:\n"
            if score >= 8:
                feedback += "- Great job applying ECE concepts!\n"
                feedback += "- Consider mentioning practical applications"
            else:
                feedback += "- Try to relate concepts to real-world ECE applications\n"
                feedback += "- Reference relevant theories or principles"
        
        return feedback

feedback_gen = FeedbackGenerator()

# ========== SPEECH FUNCTIONS ==========
def init_tts():
    global engine, use_system_tts
    try:
        engine = pyttsx3.init()
        engine.setProperty('rate', 150)
        use_system_tts = False
    except Exception as e:
        print(f"pyttsx3 failed, falling back to system TTS: {e}")
        engine = None
        use_system_tts = True

init_tts()

def speak(text):
    if engine and not use_system_tts:
        try:
            engine.say(text)
            engine.runAndWait()
            return True
        except Exception as e:
            print(f"pyttsx3 error: {e}")
            return speak_system_tts(text)
    else:
        return speak_system_tts(text)

def speak_system_tts(text):
    try:
        if sys.platform == 'linux':
            subprocess.run(['espeak', text])
        elif sys.platform == 'win32':
            import win32com.client
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
            speaker.Speak(text)
        elif sys.platform == 'darwin':
            subprocess.run(['say', text])
        return True
    except Exception as e:
        print(f"System TTS failed: {e}")
        return False

def speak_question(question):
    if not speak(question):
        time.sleep(0.5)
        speak(question)

def recognize_speech():
    r = sr.Recognizer()
    r.energy_threshold = 4000
    r.pause_threshold = 1.0
    
    try:
        with sr.Microphone(
            device_index=MICROPHONE_SETTINGS['device_index'],
            sample_rate=MICROPHONE_SETTINGS['sample_rate']
        ) as source:
            print("Calibrating microphone...")
            r.adjust_for_ambient_noise(source, duration=1)
            
            st.session_state.listening = True
            st.toast("Listening... Speak now!", icon="🎤")
            
            audio = r.listen(
                source,
                timeout=MICROPHONE_SETTINGS['timeout'],
                phrase_time_limit=MICROPHONE_SETTINGS['phrase_time_limit']
            )
            
            try:
                text = r.recognize_google(audio)
                return text
            except sr.UnknownValueError:
                return None
            except sr.RequestError:
                return "Speech service unavailable"
                
    except Exception as e:
        print(f"Microphone error: {e}")
        return f"Microphone error: {e}"
    finally:
        st.session_state.listening = False

# ========== SESSION STATE ==========
def initialize_session_state():
    if 'messages' not in st.session_state:
        st.session_state.messages = []
    if 'interview_active' not in st.session_state:
        st.session_state.interview_active = False
    if 'current_question' not in st.session_state:
        st.session_state.current_question = None
    if 'scores' not in st.session_state:
        st.session_state.scores = defaultdict(list)
    if 'current_mode' not in st.session_state:
        st.session_state.current_mode = "Technical"
    if 'listening' not in st.session_state:
        st.session_state.listening = False
    if 'questions_asked' not in st.session_state:
        st.session_state.questions_asked = []
    if 'recognition_active' not in st.session_state:
        st.session_state.recognition_active = False
    if 'interview_start_time' not in st.session_state:
        st.session_state.interview_start_time = None
    if 'circuit_design_active' not in st.session_state:
        st.session_state.circuit_design_active = False
    if 'current_circuit_question' not in st.session_state:
        st.session_state.current_circuit_question = None
    if 'show_formulas' not in st.session_state:
        st.session_state.show_formulas = False
    if 'show_resources' not in st.session_state:
        st.session_state.show_resources = False
    if 'available_questions_cache' not in st.session_state:
        st.session_state.available_questions_cache = {}
    if 'all_questions_asked' not in st.session_state:
        st.session_state.all_questions_asked = set()

initialize_session_state()

# ========== CORE FUNCTIONS ==========
def get_questions_for_category(mode, category, subcategory):
    """Safely get questions for a specific category/subcategory"""
    try:
        questions = QUESTION_BANK[mode][category]
        if isinstance(questions, dict):
            return questions.get(subcategory, [])
        return questions
    except KeyError:
        return []

def get_available_questions():
    """Get available questions based on current settings with caching"""
    mode = st.session_state.current_mode
    category = st.session_state.selected_category
    subcategory = st.session_state.selected_subcategory
    difficulty = st.session_state.difficulty
    
    cache_key = f"{mode}_{category}_{subcategory}_{difficulty}"
    
    if cache_key not in st.session_state.available_questions_cache:
        all_questions = get_questions_for_category(mode, category, subcategory)
        filtered_questions = [
            q for q in all_questions 
            if isinstance(q, dict) and q.get('difficulty', 5) <= difficulty
        ]
        st.session_state.available_questions_cache[cache_key] = filtered_questions
    
    return st.session_state.available_questions_cache[cache_key]

def generate_question():
    """Generate a new question that hasn't been asked in this session"""
    try:
        available_questions = get_available_questions()
        
        if not available_questions:
            return "No questions available for current settings. Please adjust difficulty or category."
        
        # Get questions not yet asked in this session
        unasked_questions = [
            q for q in available_questions 
            if q['text'] not in st.session_state.all_questions_asked
        ]
        
        # If all questions have been asked, start recycling (but avoid immediate repeats)
        if not unasked_questions:
            # Find the least recently asked questions
            recently_asked = list(st.session_state.questions_asked[-3:]) if st.session_state.questions_asked else []
            potential_questions = [
                q for q in available_questions 
                if q['text'] not in [q['text'] for q in recently_asked]
            ]
            
            if potential_questions:
                unasked_questions = potential_questions
            else:
                unasked_questions = available_questions
        
        if not unasked_questions:
            return "No questions available after filtering. Please adjust settings."
            
        question = random.choice(unasked_questions)
        st.session_state.questions_asked.append(question)
        st.session_state.all_questions_asked.add(question['text'])
        return question['text']
    
    except Exception as e:
        print(f"Error generating question: {str(e)}")
        return "Could not generate question. Please try again with different settings."

def add_message(role, content, speak_it=False):
    st.session_state.messages.append({"role": role, "content": content})
    if speak_it and role == "assistant":
        threading.Thread(target=speak_question, args=(content,), daemon=True).start()

def start_interview():
    st.session_state.interview_start_time = datetime.now()
    welcome_text = "Welcome to the interview! Let's begin."
    add_message("assistant", welcome_text, speak_it=True)
    
    question = generate_question()
    if question.startswith(("Could not generate", "No questions")):
        add_message("assistant", question, speak_it=True)
        return
        
    st.session_state.current_question = question
    question_text = f"Your first question is: {question}"
    add_message("assistant", question_text, speak_it=True)
    
    st.session_state.interview_active = True

def next_question():
    question = generate_question()
    if question.startswith(("Could not generate", "No questions")):
        add_message("assistant", question, speak_it=True)
        return
        
    st.session_state.current_question = question
    question_text = f"Next question: {question}"
    add_message("assistant", question_text, speak_it=True)
    
    st.rerun()

def evaluate_answer(answer):
    feedback, score = feedback_gen.generate_feedback(answer, st.session_state.current_mode)
    category = st.session_state.selected_category
    st.session_state.scores[category].append(score)
    return feedback


def end_interview():
    st.session_state.interview_active = False
    duration = datetime.now() - st.session_state.interview_start_time
    minutes = duration.total_seconds() / 60
    
    # Generate performance report
    report = "📊 Interview Performance Report\n\n"
    report += f"⏱️ Duration: {minutes:.1f} minutes\n"
    report += f"📝 Questions Attempted: {len(st.session_state.questions_asked)}\n\n"
    
    if st.session_state.scores:
        report += "Category-wise Performance:\n"
        for skill, scores in st.session_state.scores.items():
            avg = sum(scores)/len(scores) if scores else 0
            report += f"- {skill}: {avg:.1f}/10\n"
        
        overall_avg = sum([sum(scores) for scores in st.session_state.scores.values()]) / \
                     sum([len(scores) for scores in st.session_state.scores.values()])
        report += f"\n🌟 Overall Score: {overall_avg:.1f}/10\n"
        
        if overall_avg >= 8:
            report += "Excellent performance! You demonstrated strong knowledge and communication skills."
        elif overall_avg >= 6:
            report += "Good performance. With some more preparation, you'll be interview-ready!"
        else:
            report += "Keep practicing! Focus on areas where your scores were lower."
    
    add_message("assistant", report, speak_it=True)
    st.session_state.interview_start_time = None

# ========== ECE RESOURCES ==========
def show_ece_formulas():
    st.sidebar.subheader("🧮 ECE Formula Reference")
    
    tab1, tab2, tab3, tab4 = st.sidebar.tabs(["Digital", "Signals", "VLSI", "Comm"])
    
    with tab1:
        st.markdown("**Digital Electronics**")
        st.code("Flip-flop setup time: t_su ≥ t_hold")
        st.code("Propagation delay: t_pd = t_plh + t_phl")
        st.code("Clock frequency: f_max = 1/(t_pd + t_su)")
        st.code("Fan-out: N = I_OH(max)/I_IH")
        st.code("Noise margin: NM_H = V_OH - V_IH\nNM_L = V_IL - V_OL")
        
    with tab2:
        st.markdown("**Signals & Systems**")
        st.code("Fourier Transform: X(ω) = ∫x(t)e^(-jωt)dt")
        st.code("Sampling Theorem: f_s > 2f_max")
        st.code("Convolution: y(t) = x(t)*h(t) = ∫x(τ)h(t-τ)dτ")
        st.code("Energy: E = ∫|x(t)|²dt")
        st.code("Power: P = lim(T→∞) (1/T)∫|x(t)|²dt")
        
    with tab3:
        st.markdown("**VLSI**")
        st.code("Dynamic Power: P_dyn = αCV²f")
        st.code("Static Power: P_stat = I_leakage * V")
        st.code("Delay: t_d = 0.69RC")
        st.code("Current Density: J = I/A")
        st.code("Resistance: R = ρL/A")
        
    with tab4:
        st.markdown("**Communication**")
        st.code("Shannon Capacity: C = B*log₂(1 + SNR)")
        st.code("AM Modulation: s(t) = A_c[1 + m(t)]cos(ω_ct)")
        st.code("FM Modulation: s(t) = A_c cos[ω_ct + βsin(ω_mt)]")
        st.code("SNR: SNR = P_signal/P_noise")
        st.code("Bit Error Rate: BER = 0.5*erfc(√(E_b/N_0))")

def show_ece_resources():
    resources = {
        "Digital Electronics": [
            ("NPTEL Digital Circuits", "https://nptel.ac.in/courses/117105080"),
            ("All About Circuits", "https://www.allaboutcircuits.com"),
            ("Electronics Tutorials", "https://www.electronics-tutorials.ws")
        ],
        "VLSI Design": [
            ("VLSI Concepts", "https://www.vlsiconcepts.com"),
            ("ASIC World", "http://www.asic-world.com"),
            ("VLSI Encyclopedia", "https://www.vlsielectronics.com")
        ],
        "Embedded Systems": [
            ("Embedded Artistry", "https://embeddedartistry.com"),
            ("Embedded.com", "https://www.embedded.com"),
            ("FreeRTOS Documentation", "https://www.freertos.org")
        ],
        "Communication Systems": [
            ("RF Wireless World", "https://www.rfwireless-world.com"),
            ("Tutorials Point Comm", "https://www.tutorialspoint.com/communication_technologies"),
            ("DSP Guide", "http://www.dspguide.com")
        ]
    }
    
    st.sidebar.subheader("📚 ECE Learning Resources")
    for category, links in resources.items():
        with st.sidebar.expander(category):
            for name, url in links:
                if st.button(name):
                    webbrowser.open_new_tab(url)

# ========== UI COMPONENTS ==========
def sidebar_controls():
    with st.sidebar:
        st.header("🎙️ Interview Settings")
        
        st.session_state.difficulty = st.slider(
            "Question Difficulty", 
            min_value=1, 
            max_value=10, 
            value=5,
            help="1 = Easy, 10 = Hard"
        )
        
        st.session_state.current_mode = st.radio(
            "Interview Mode",
            ["Technical", "Soft-Skills"],
            index=0
        )
        
        categories = list(QUESTION_BANK[st.session_state.current_mode].keys())
        st.session_state.selected_category = st.selectbox("Category", categories)
        
        selected_category_data = QUESTION_BANK[st.session_state.current_mode][st.session_state.selected_category]
        
        if isinstance(selected_category_data, dict):
            subcategories = list(selected_category_data.keys())
            st.session_state.selected_subcategory = st.selectbox("Subcategory", subcategories)
        else:
            st.session_state.selected_subcategory = "General"
        
        if st.session_state.scores:
            st.header("📊 Your Progress")
            for skill, scores in st.session_state.scores.items():
                avg = sum(scores)/len(scores) if scores else 0
                st.progress(int(avg*10), text=f"{skill}: {avg:.1f}/10")
        
        # ECE-specific features
        if st.session_state.current_mode == "Technical" and st.session_state.selected_category == "ECE Core":
            
            st.session_state.show_formulas = st.checkbox("Show ECE Formula Reference")
            st.session_state.show_resources = st.checkbox("Show ECE Learning Resources")
            
            if st.session_state.show_formulas:
                show_ece_formulas()
            if st.session_state.show_resources:
                show_ece_resources()

def chat_interface():
    for message in st.session_state.messages:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])

# ========== MAIN APP ==========
def main():
    st.title("🎙️ Voice-Based Interview Chatbot")
    #st.caption("🚀 Enhanced for ECE Students with Circuit Design Practice & Learning Resources")
    
    if not engine and not use_system_tts:
        st.warning("⚠️ Text-to-speech not available. Voice output disabled.")
    
    if not st.session_state.messages and not st.session_state.interview_active:
        welcome_msg = "Welcome to Voice Interview Coach! Select your settings and click Start Interview."
        add_message("assistant", welcome_msg)
    
    sidebar_controls()
    chat_interface()
    
    if st.session_state.circuit_design_active:
        st.subheader("🎛️ Circuit Design Practice")
        st.write(st.session_state.current_circuit_question)
        
        if st.button("Submit Circuit Design"):
            add_message("user", "Submitted circuit design sketch")
            feedback = "Good effort! For circuit design questions:\n"
            feedback += "- Clearly label all components\n"
            feedback += "- Show signal flow direction\n"
            feedback += "- Consider adding brief explanations\n"
            feedback += "- Verify your design meets specifications"
            add_message("assistant", feedback, speak_it=True)
            st.session_state.circuit_design_active = False
            st.rerun()
            
        if st.button("Exit Practice"):
            st.session_state.circuit_design_active = False
            st.rerun()
            
    elif not st.session_state.interview_active:
        if st.button("🎤 Start Voice Interview", type="primary"):
            start_interview()
            st.rerun()
    else:
        col1, col2, col3 = st.columns(3)
        with col1:
            if st.button("🔊 Repeat Question"):
                if st.session_state.current_question:
                    speak_question(st.session_state.current_question)
        with col2:
            if st.button("⏭️ Skip Question"):
                add_message("user", "(Skipped question)")
                next_question()
        with col3:
            if st.button("⏹️ End Interview"):
                end_interview()
                st.rerun()
        
        st.subheader("Your Response")
        input_method = st.radio(
            "Answer via:",
            ["🎤 Voice", "⌨️ Text"],
            horizontal=True,
            index=0,
            label_visibility="collapsed"
        )
        
        if input_method == "🎤 Voice":
            if st.button("🎤 Speak Answer"):
                with st.spinner("Listening..."):
                    answer = recognize_speech()
                    
                if answer:
                    add_message("user", f"🎤: {answer}")
                    feedback = evaluate_answer(answer)
                    add_message("assistant", feedback, speak_it=True)
                    time.sleep(1)
                    next_question()
                else:
                    st.warning("Could not understand audio. Please try again.")
        else:
            if prompt := st.chat_input("Type your answer..."):
                add_message("user", f"✍️: {prompt}")
                feedback = evaluate_answer(prompt)
                add_message("assistant", feedback, speak_it=True)
                time.sleep(1)
                next_question()

if __name__ == "__main__":
    main()