import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor
import io
import json
import re
from collections import Counter
import string

# Page configuration
st.set_page_config(
    page_title="AI Resume Optimizer (Free)",
    page_icon="",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Initialize session state
if 'step' not in st.session_state:
    st.session_state.step = 1
if 'template_doc' not in st.session_state:
    st.session_state.template_doc = None
if 'experience_bank' not in st.session_state:
    st.session_state.experience_bank = ""
if 'job_description' not in st.session_state:
    st.session_state.job_description = ""
if 'experiences' not in st.session_state:
    st.session_state.experiences = []
if 'selected_experiences' not in st.session_state:
    st.session_state.selected_experiences = []
if 'rewritten_bullets' not in st.session_state:
    st.session_state.rewritten_bullets = []
if 'jd_keywords' not in st.session_state:
    st.session_state.jd_keywords = []

# ============================================================================
# OFFLINE NLP FUNCTIONS - No API calls, pure Python
# ============================================================================

def simple_tokenize(text):
    """Basic tokenization"""
    text = text.lower()
    # Remove punctuation
    text = text.translate(str.maketrans('', '', string.punctuation))
    return text.split()

def extract_keywords(text, top_n=15):
    """Extract keywords using TF-IDF-like approach"""
    # Common stop words
    stop_words = {
        'the', 'is', 'at', 'which', 'on', 'a', 'an', 'and', 'or', 'but', 'in', 'with',
        'to', 'for', 'of', 'as', 'by', 'from', 'this', 'that', 'it', 'be', 'are', 'was',
        'were', 'been', 'being', 'have', 'has', 'had', 'do', 'does', 'did', 'will', 'would',
        'should', 'could', 'may', 'might', 'must', 'can', 'our', 'your', 'their', 'we', 'you',
        'they', 'he', 'she', 'its', 'his', 'her', 'who', 'what', 'where', 'when', 'why', 'how'
    }
    
    tokens = simple_tokenize(text)
    
    # Filter stop words and short tokens
    filtered = [t for t in tokens if t not in stop_words and len(t) > 2]
    
    # Count frequency
    word_freq = Counter(filtered)
    
    # Get top N
    keywords = [word for word, _ in word_freq.most_common(top_n * 2)]
    
    # Also extract skill-like phrases (looking for common tech terms)
    skill_patterns = [
        'python', 'java', 'javascript', 'sql', 'aws', 'docker', 'kubernetes',
        'react', 'node', 'api', 'machine learning', 'deep learning', 'tensorflow',
        'pytorch', 'git', 'agile', 'scrum', 'microservices', 'cloud', 'data',
        'algorithm', 'database', 'frontend', 'backend', 'fullstack', 'devops',
        'ci/cd', 'testing', 'security', 'scalability', 'architecture'
    ]
    
    text_lower = text.lower()
    found_skills = [skill for skill in skill_patterns if skill in text_lower]
    
    # Combine and deduplicate
    all_keywords = list(dict.fromkeys(found_skills + keywords))
    
    return all_keywords[:top_n]

def calculate_similarity(text1, text2):
    """Calculate simple word overlap similarity"""
    tokens1 = set(simple_tokenize(text1))
    tokens2 = set(simple_tokenize(text2))
    
    if not tokens1 or not tokens2:
        return 0.0
    
    # Jaccard similarity
    intersection = len(tokens1.intersection(tokens2))
    union = len(tokens1.union(tokens2))
    
    return intersection / union if union > 0 else 0.0

def extract_experiences_from_bank(experience_bank):
    """Parse experience bank into individual experiences"""
    experiences = []
    
    # Split by common delimiters
    sections = re.split(r'\n\n+|\n---+\n', experience_bank)
    
    for section in sections:
        section = section.strip()
        if len(section) > 50:  # Minimum length for valid experience
            experiences.append({
                'content': section,
                'selected': False,
                'relevance_score': 0.0
            })
    
    return experiences

def rank_experiences(experiences, job_description):
    """Rank experiences by keyword overlap with job description"""
    jd_keywords = set(simple_tokenize(job_description))
    
    for exp in experiences:
        exp_keywords = set(simple_tokenize(exp['content']))
        
        # Calculate overlap score
        overlap = len(jd_keywords.intersection(exp_keywords))
        total = len(jd_keywords)
        
        exp['relevance_score'] = overlap / total if total > 0 else 0.0
    
    # Sort by relevance
    experiences.sort(key=lambda x: x['relevance_score'], reverse=True)
    return experiences

def extract_action_verbs(text):
    """Extract action verbs from experience"""
    action_verbs = [
        'developed', 'built', 'created', 'designed', 'implemented', 'led',
        'managed', 'improved', 'optimized', 'reduced', 'increased', 'achieved',
        'collaborated', 'analyzed', 'researched', 'published', 'presented',
        'deployed', 'automated', 'migrated', 'integrated', 'established'
    ]
    
    text_lower = text.lower()
    found_verbs = [verb for verb in action_verbs if verb in text_lower]
    
    return found_verbs

def extract_metrics(text):
    """Extract numbers and metrics from text"""
    # Find percentages
    percentages = re.findall(r'\d+%', text)
    
    # Find numbers with units
    metrics = re.findall(r'\d+[\+]?\s*(?:million|thousand|hours|days|users|clients|projects)', text, re.IGNORECASE)
    
    # Find dollar amounts
    dollars = re.findall(r'\$\d+[KkMmBb]?', text)
    
    return percentages + metrics + dollars

def rewrite_bullet_offline(experience_content, job_keywords):
    """Rewrite bullets using rule-based approach - no AI needed"""
    
    # Split experience into sentences
    sentences = [s.strip() for s in experience_content.split('.') if len(s.strip()) > 20]
    
    if not sentences:
        sentences = [experience_content]
    
    # Extract key information
    action_verbs = extract_action_verbs(experience_content)
    metrics = extract_metrics(experience_content)
    exp_keywords = extract_keywords(experience_content, top_n=10)
    
    # Check for missing metrics
    has_metrics = len(metrics) > 0
    
    bullets_conservative = []
    bullets_strong = []
    placeholders = []
    missing_keywords = []
    ats_warnings = []
    
    # Identify technologies/skills mentioned
    tech_mentioned = [kw for kw in exp_keywords if kw in job_keywords]
    tech_missing = [kw for kw in job_keywords[:5] if kw not in experience_content.lower()]
    
    # Generate bullets from sentences
    for i, sentence in enumerate(sentences[:3]):  # Max 3 bullets
        sentence = sentence.strip()
        
        # Conservative version - keep it factual
        conservative = sentence
        
        # Ensure it starts with action verb
        if action_verbs and not any(sentence.lower().startswith(verb) for verb in action_verbs):
            if i < len(action_verbs):
                conservative = f"{action_verbs[i].capitalize()} {sentence}"
        
        # Strong version - add emphasis
        strong = conservative
        
        # Add metric emphasis if available
        if metrics and i < len(metrics):
            if metrics[i] not in strong:
                strong += f" achieving {metrics[i]} improvement"
        
        # Ensure bullets aren't too long
        if len(conservative) > 150:
            conservative = conservative[:147] + "..."
            ats_warnings.append(f"Bullet {i+1} too long")
        
        if len(strong) > 150:
            strong = strong[:147] + "..."
        
        bullets_conservative.append(conservative)
        bullets_strong.append(strong)
    
    # Check for missing metrics
    if not has_metrics:
        placeholders.append("Add quantifiable metrics (%, $, numbers)")
        placeholders.append("Specify impact or results achieved")
    
    # Check for missing keywords
    if tech_missing:
        missing_keywords = tech_missing[:3]
    
    # ATS warnings
    if not action_verbs:
        ats_warnings.append("Add strong action verbs")
    
    if len(bullets_conservative) < 2:
        ats_warnings.append("Consider adding more detail")
    
    return {
        'conservative_bullets': bullets_conservative,
        'strong_bullets': bullets_strong,
        'placeholders': placeholders,
        'missing_keywords': missing_keywords,
        'ats_warnings': ats_warnings,
        'metrics_found': metrics,
        'action_verbs_found': action_verbs
    }

def create_resume_from_template(template_doc, rewritten_bullets):
    """Fill template with rewritten content"""
    doc = Document(io.BytesIO(template_doc))
    
    # Find paragraphs with [EXPERIENCE] marker
    for para_idx, paragraph in enumerate(doc.paragraphs):
        if '[EXPERIENCE]' in paragraph.text:
            # Clear the placeholder
            paragraph.clear()
            
            # Add all rewritten experiences
            for bullet_set in rewritten_bullets:
                # Add role/company if available (first line of original)
                original_lines = bullet_set['original'].split('\n')
                if original_lines:
                    run = paragraph.add_run(original_lines[0] + '\n')
                    run.bold = True
                    run.font.size = Pt(11)
                
                # Add bullets
                for bullet in bullet_set['selected_bullets']:
                    run = paragraph.add_run(f"• {bullet}\n")
                    run.font.size = Pt(10)
                
                # Add spacing
                paragraph.add_run('\n')
            break
    
    # Save to bytes
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

# ============================================================================
# STREAMLIT UI
# ============================================================================

# Sidebar navigation
with st.sidebar:
    st.title(" Resume Optimizer")
    st.markdown("**100% FREE • No API Keys**")
    st.markdown("---")
    
    steps = [
        " Upload Template",
        " Experience Bank", 
        " Job Description",
        " Experience Selection",
        " Bullet Rewrite",
        " Export Resume"
    ]
    
    for i, step_name in enumerate(steps, 1):
        if st.session_state.step == i:
            st.markdown(f"**→ {step_name}**")
        else:
            st.markdown(f"{step_name}")
    
    st.markdown("---")
    st.info(" This version uses offline algorithms instead of AI APIs")
    
    if st.button(" Reset All"):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()

# Main content
st.title(" AI Resume Optimizer (Free Edition)")
st.markdown("100% free, no API keys required • Uses intelligent algorithms instead of AI")

# Step 1: Upload Template
if st.session_state.step == 1:
    st.header("Step 1: Upload Resume Template")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.markdown("Upload a DOCX resume template. Include `[EXPERIENCE]` where you want the optimized content.")
        
        uploaded_file = st.file_uploader("Choose DOCX template", type=['docx'])
        
        if uploaded_file:
            st.session_state.template_doc = uploaded_file.read()
            st.success(" Template uploaded successfully!")
            
            if st.button("Next: Experience Bank →", type="primary"):
                st.session_state.step = 2
                st.rerun()
    
    with col2:
        st.info("""
        **Template Tips:**
        - Use standard fonts
        - Add [EXPERIENCE] marker
        - Keep it simple
        - One page preferred
        """)

# Step 2: Experience Bank
elif st.session_state.step == 2:
    st.header("Step 2: Master Experience Bank")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.markdown("Paste all your experiences. Separate each with `---` or blank lines.")
        
        experience_bank = st.text_area(
            "Experience Bank",
            value=st.session_state.experience_bank,
            height=400,
            placeholder="""Software Engineering Intern | Google | Summer 2023
Developed microservices using Python and FastAPI
Reduced API latency by 40%
Worked with team of 8 engineers

---

Machine Learning Project | University | 2023
Built NLP model achieving 92% accuracy
Created dataset of 10,000 samples
Published in conference proceedings"""
        )
        
        col_a, col_b = st.columns(2)
        with col_a:
            if st.button("← Back"):
                st.session_state.step = 1
                st.rerun()
        
        with col_b:
            if st.button("Next: Job Description →", type="primary"):
                if experience_bank.strip():
                    st.session_state.experience_bank = experience_bank
                    st.session_state.experiences = extract_experiences_from_bank(experience_bank)
                    st.session_state.step = 3
                    st.rerun()
                else:
                    st.error("Please enter experience content")
    
    with col2:
        st.info("""
        **Tips:**
        - Include metrics & numbers
        - Use action verbs
        - Mention technologies
        - Separate clearly
        - Include all experiences
        """)

# Step 3: Job Description
elif st.session_state.step == 3:
    st.header("Step 3: Target Job Description")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.markdown("Paste the complete job description. Keywords will be extracted automatically.")
        
        job_description = st.text_area(
            "Job Description",
            value=st.session_state.job_description,
            height=400,
            placeholder="""Senior Software Engineer

Requirements:
- 3+ years Python development
- Experience with AWS, Docker, Kubernetes
- Strong background in distributed systems
- Machine learning experience preferred
- Excellent communication skills"""
        )
        
        col_a, col_b = st.columns(2)
        with col_a:
            if st.button("← Back"):
                st.session_state.step = 2
                st.rerun()
        
        with col_b:
            if st.button("Analyze & Rank Experiences →", type="primary"):
                if job_description.strip():
                    with st.spinner("Extracting keywords and ranking experiences..."):
                        st.session_state.job_description = job_description
                        st.session_state.jd_keywords = extract_keywords(job_description)
                        st.session_state.experiences = rank_experiences(
                            st.session_state.experiences,
                            job_description
                        )
                    st.session_state.step = 4
                    st.rerun()
                else:
                    st.error("Please enter job description")
    
    with col2:
        st.info("""
        **What's Analyzed:**
        - Key skills
        - Technologies
        - Requirements
        - Responsibilities
        - Qualifications
        """)

# Step 4: Experience Selection
elif st.session_state.step == 4:
    st.header("Step 4: Review & Select Experiences")
    st.markdown("Experiences ranked by keyword overlap with job description.")
    
    # Show extracted keywords
    with st.expander(" Extracted Job Keywords", expanded=True):
        if st.session_state.jd_keywords:
            cols = st.columns(5)
            for i, keyword in enumerate(st.session_state.jd_keywords):
                cols[i % 5].markdown(f"• `{keyword}`")
        else:
            st.warning("No keywords extracted")
    
    st.markdown("---")
    st.subheader("Ranked Experiences (by keyword overlap)")
    
    selected_indices = []
    
    for i, exp in enumerate(st.session_state.experiences[:10]):
        relevance_pct = exp['relevance_score'] * 100
        
        # Color code by relevance
        if relevance_pct > 30:
            color = ""
        elif relevance_pct > 15:
            color = ""
        else:
            color = ""
        
        with st.expander(
            f"{color} #{i+1} - Relevance: {relevance_pct:.1f}%",
            expanded=(i < 3)
        ):
            st.text_area(
                "Experience Content",
                value=exp['content'],
                height=150,
                key=f"exp_{i}",
                disabled=True
            )
            
            # Show matching keywords
            exp_keywords = set(simple_tokenize(exp['content']))
            jd_keywords = set(st.session_state.jd_keywords)
            matches = exp_keywords.intersection(jd_keywords)
            
            if matches:
                st.caption(f"**Matching keywords:** {', '.join(list(matches)[:5])}")
            
            if st.checkbox(" Include in resume", key=f"select_{i}", value=(i < 3)):
                selected_indices.append(i)
    
    col1, col2 = st.columns(2)
    with col1:
        if st.button("← Back"):
            st.session_state.step = 3
            st.rerun()
    
    with col2:
        if st.button(f"Rewrite {len(selected_indices)} Experiences →", type="primary"):
            if selected_indices:
                st.session_state.selected_experiences = [
                    st.session_state.experiences[i] for i in selected_indices
                ]
                st.session_state.step = 5
                st.rerun()
            else:
                st.error("Please select at least one experience")

# Step 5: Bullet Rewrite
elif st.session_state.step == 5:
    st.header("Step 5: Review Rewritten Bullets")
    st.markdown("Rule-based rewriting: no AI needed, fully offline")
    
    if not st.session_state.rewritten_bullets:
        with st.spinner("Rewriting bullets using intelligent algorithms..."):
            for exp in st.session_state.selected_experiences:
                result = rewrite_bullet_offline(
                    exp['content'],
                    st.session_state.jd_keywords
                )
                result['original'] = exp['content']
                result['selected_version'] = 'strong'
                result['selected_bullets'] = result['strong_bullets']
                st.session_state.rewritten_bullets.append(result)
    
    for i, bullet_set in enumerate(st.session_state.rewritten_bullets):
        st.markdown(f"### Experience {i+1}")
        
        with st.expander(" Original Experience", expanded=False):
            st.text(bullet_set['original'])
        
        # Show what was found
        col1, col2 = st.columns(2)
        with col1:
            if bullet_set.get('metrics_found'):
                st.success(f" Metrics found: {', '.join(bullet_set['metrics_found'][:3])}")
            else:
                st.warning("️ No metrics found - add numbers!")
        
        with col2:
            if bullet_set.get('action_verbs_found'):
                st.info(f" Action verbs: {', '.join(bullet_set['action_verbs_found'][:3])}")
        
        version = st.radio(
            "Choose version",
            ["Conservative", "Strong"],
            key=f"version_{i}",
            horizontal=True,
            index=1 if bullet_set.get('selected_version') == 'strong' else 0
        )
        
        selected_key = 'strong_bullets' if version == "Strong" else 'conservative_bullets'
        bullet_set['selected_bullets'] = bullet_set[selected_key]
        bullet_set['selected_version'] = version.lower()
        
        for j, bullet in enumerate(bullet_set[selected_key]):
            edited_bullet = st.text_area(
                f"Bullet {j+1}",
                value=bullet,
                height=80,
                key=f"bullet_{i}_{j}"
            )
            bullet_set[selected_key][j] = edited_bullet
        
        # Show warnings
        if bullet_set.get('placeholders'):
            st.warning("️ **Add These:** " + " • ".join(bullet_set['placeholders']))
        
        if bullet_set.get('missing_keywords'):
            st.info(" **Consider mentioning:** " + ", ".join(bullet_set['missing_keywords']))
        
        if bullet_set.get('ats_warnings'):
            st.error(" **ATS Warnings:** " + " • ".join(bullet_set['ats_warnings']))
        
        st.markdown("---")
    
    col1, col2 = st.columns(2)
    with col1:
        if st.button("← Back"):
            st.session_state.step = 4
            st.rerun()
    
    with col2:
        if st.button("Generate Final Resume →", type="primary"):
            st.session_state.step = 6
            st.rerun()

# Step 6: Export
elif st.session_state.step == 6:
    st.header("Step 6: Export Your Resume")
    st.markdown("Download your tailored resume - no AI needed, all processed locally!")
    
    # Display final bullets
    st.subheader(" Final Resume Content")
    for i, bullet_set in enumerate(st.session_state.rewritten_bullets):
        st.markdown(f"**Experience {i+1}** ({bullet_set['selected_version']} version)")
        for bullet in bullet_set['selected_bullets']:
            st.markdown(f"• {bullet}")
        st.markdown("")
    
    # Generate resume
    if st.session_state.template_doc:
        try:
            resume_docx = create_resume_from_template(
                st.session_state.template_doc,
                st.session_state.rewritten_bullets
            )
            
            col1, col2, col3 = st.columns(3)
            
            with col1:
                st.download_button(
                    label=" Download DOCX",
                    data=resume_docx,
                    file_name="optimized_resume.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary"
                )
            
            with col2:
                st.download_button(
                    label=" Download TXT",
                    data="\n\n".join([
                        "\n".join(bs['selected_bullets']) 
                        for bs in st.session_state.rewritten_bullets
                    ]),
                    file_name="resume_bullets.txt",
                    mime="text/plain"
                )
            
            with col3:
                if st.button(" Start New Resume"):
                    for key in list(st.session_state.keys()):
                        del st.session_state[key]
                    st.rerun()
            
            st.success(" Resume generated successfully!")
            
            # Show summary
            st.markdown("---")
            st.subheader(" Optimization Summary")
            
            total_metrics = sum(len(bs.get('metrics_found', [])) for bs in st.session_state.rewritten_bullets)
            total_warnings = sum(len(bs.get('ats_warnings', [])) for bs in st.session_state.rewritten_bullets)
            total_keywords = len(set(st.session_state.jd_keywords))
            
            col_a, col_b, col_c = st.columns(3)
            col_a.metric("Metrics Found", total_metrics)
            col_b.metric("Keywords Targeted", total_keywords)
            col_c.metric("ATS Warnings", total_warnings)
            
        except Exception as e:
            st.error(f"Error generating resume: {e}")
    
    if st.button("← Back to Edit"):
        st.session_state.step = 5
        st.rerun()

# Footer
st.markdown("---")
st.markdown(
    "<div style='text-align: center; color: gray;'>AI Resume Optimizer (Free Edition) • No API Keys • Fully Offline Processing</div>",
    unsafe_allow_html=True
)