import streamlit as st
import pandas as pd
import numpy as np
from wordcloud import WordCloud, STOPWORDS     # corrected names
import matplotlib.pyplot as plt
import PyPDF2                                  # correct package name
from docx import Document                      # correct class name from python-docx
import plotly.express as px
import base64
from io import BytesIO

import streamlit as st
import pandas as pd
import numpy as np
from wordcloud import WordCloud, STOPWORDS
import matplotlib.pyplot as plt
import PyPDF2
from docx import Document
import plotly.express as px
import base64
from io import BytesIO
import re
from collections import Counter
import tempfile
import os

# Page configuration
st.set_page_config(
    page_title="Word Cloud Generator",
    page_icon="☁️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    .main-header {
        font-size: 3rem;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .wordcloud-container {
        background-color: #f0f2f6;
        padding: 20px;
        border-radius: 10px;
        margin: 10px 0;
    }
    .stAlert {
        margin-bottom: 20px;
    }
</style>
""", unsafe_allow_html=True)

class WordCloudGenerator:
    def __init__(self):
        self.stopwords = set(STOPWORDS)
        self.custom_stopwords = set()
    
    def add_custom_stopwords(self, words):
        """Add custom stopwords"""
        if words:
            custom_words = [word.strip().lower() for word in words.split(',') if word.strip()]
            self.custom_stopwords.update(custom_words)
    
    def clean_text(self, text):
        """Clean and preprocess text"""
        if not text:
            return ""
        
        # Remove special characters and digits, keep only letters and spaces
        text = re.sub(r'[^a-zA-Z\s]', ' ', text)
        # Convert to lowercase
        text = text.lower()
        # Remove extra whitespace
        text = ' '.join(text.split())
        return text
    
    def extract_text_from_pdf(self, pdf_file):
        """Extract text from PDF file"""
        try:
            # Create a temporary file
            with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
                tmp_file.write(pdf_file.getvalue())
                tmp_file_path = tmp_file.name
            
            # Read from temporary file
            with open(tmp_file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                text = ""
                for page in pdf_reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + " "
                
                # Clean up temporary file
                os.unlink(tmp_file_path)
                return text.strip()
                
        except Exception as e:
            st.error(f"Error reading PDF: {str(e)}")
            return ""
    
    def extract_text_from_docx(self, docx_file):
        """Extract text from DOCX file"""
        try:
            # Create a temporary file
            with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_file:
                tmp_file.write(docx_file.getvalue())
                tmp_file_path = tmp_file.name
            
            # Read from temporary file
            doc = Document(tmp_file_path)
            text = ""
            for paragraph in doc.paragraphs:
                if paragraph.text:
                    text += paragraph.text + " "
            
            # Clean up temporary file
            os.unlink(tmp_file_path)
            return text.strip()
            
        except Exception as e:
            st.error(f"Error reading DOCX: {str(e)}")
            return ""
    
    def get_available_words_count(self, text, include_numbers=False):
        """Count available words after processing"""
        if not text:
            return 0
        
        cleaned_text = self.clean_text(text)
        if not cleaned_text:
            return 0
        
        if not include_numbers:
            cleaned_text = re.sub(r'\d+', '', cleaned_text)
        
        words = cleaned_text.split()
        all_stopwords = self.stopwords.union(self.custom_stopwords)
        filtered_words = [word for word in words if word not in all_stopwords and len(word) > 2]
        
        return len(filtered_words)
    
    def generate_wordcloud(self, text, width=800, height=400, background_color='white', 
                          colormap='viridis', max_words=100, include_numbers=False):
        """Generate word cloud from text"""
        if not text:
            return None, "No text provided"
        
        # Clean text
        cleaned_text = self.clean_text(text)
        if not cleaned_text:
            return None, "No valid text found after cleaning"
        
        # Combine stopwords
        all_stopwords = self.stopwords.union(self.custom_stopwords)
        
        if not include_numbers:
            cleaned_text = re.sub(r'\d+', '', cleaned_text)
        
        # Check if we have enough words
        
        words = cleaned_text.split()
        filtered_words = [word for word in words if word not in all_stopwords and len(word) > 2]
        
        if len(filtered_words) == 0:
            return None, "No words available after filtering. Try reducing stopwords or check your text."
        
        # Limit max_words to available words
        actual_max_words = min(max_words, len(filtered_words))
        
        try:
            # Generate word cloud
            wordcloud = WordCloud(
                width=width,
                height=height,
                background_color=background_color,
                colormap=colormap,
                max_words=actual_max_words,
                stopwords=all_stopwords,
                random_state=42
            ).generate(cleaned_text)
            
            return wordcloud, None
            
        except Exception as e:
            return None, f"Error generating word cloud: {str(e)}"
    
    def get_word_frequencies(self, text, top_n=20):
        """Get word frequencies for bar chart"""
        if not text:
            return None, "No text provided"
        
        cleaned_text = self.clean_text(text)
        if not cleaned_text:
            return None, "No valid text found after cleaning"
        
        words = cleaned_text.split()
        
        # Filter out stopwords
        all_stopwords = self.stopwords.union(self.custom_stopwords)
        filtered_words = [word for word in words if word not in all_stopwords and len(word) > 2]
        
        if len(filtered_words) == 0:
            return None, "No words available after filtering"
        
        word_freq = Counter(filtered_words)
        return word_freq.most_common(top_n), None

def main():
    # Initialize word cloud generator
    wc_gen = WordCloudGenerator()
    
    # Main header
    st.markdown('<h1 class="main-header">☁️ Word Cloud Generator</h1>', unsafe_allow_html=True)
    
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        # Word cloud settings
        st.subheader("Word Cloud Settings")
        width = st.slider("Width", 400, 1200, 800, 100)
        height = st.slider("Height", 200, 800, 400, 100)
        max_words = st.slider("Max Words", 50, 500, 100, 50)
        background_color = st.selectbox("Background Color", 
                                      ["white", "black", "gray", "lightblue"])
        colormap = st.selectbox("Color Map", 
                               ["viridis", "plasma", "inferno", "magma", "coolwarm", 
                                "rainbow", "tab10", "Set3"])
        include_numbers = st.checkbox("Include Numbers", False)
        
        # Stopwords settings
        st.subheader("Stopwords Settings")
        custom_stopwords = st.text_area("Custom Stopwords (comma-separated)", 
                                       placeholder="example, test, sample, word, please")
        wc_gen.add_custom_stopwords(custom_stopwords)
        
        # Show available stopwords count
        st.info(f"Custom stopwords: {len(wc_gen.custom_stopwords)}")
    
    # Main content area
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.header("📁 Input Methods")
        
        # Input method selection
        input_method = st.radio("Choose input method:", 
                               ["Text Input", "File Upload", "Sample Data"])
        
        text_input = ""
        
        if input_method == "Text Input":
            default_text = """Artificial intelligence machine learning deep learning neural networks 
data science python programming cloud computing big data analytics 
blockchain cryptocurrency internet of things cybersecurity automation 
robotics virtual reality augmented reality quantum computing 
software development web development mobile applications 
database management serverless architecture microservices 
DevOps continuous integration deployment containers docker kubernetes"""
            
            text_input = st.text_area("Enter your text here:", 
                                    height=200,
                                    value=default_text,
                                    placeholder="Paste your text here to generate a word cloud...")
        
        elif input_method == "File Upload":
            uploaded_file = st.file_uploader("Upload a file", 
                                           type=['txt', 'pdf', 'docx'],
                                           help="Supported formats: TXT, PDF, DOCX")
            
            if uploaded_file is not None:
                # Display file info
                file_details = {
                    "Filename": uploaded_file.name,
                    "File size": f"{uploaded_file.size / 1024:.2f} KB",
                    "File type": uploaded_file.type
                }
                st.write(file_details)
                
                file_type = uploaded_file.type
                
                if file_type == "text/plain":
                    try:
                        text_input = str(uploaded_file.read(), "utf-8")
                    except:
                        text_input = str(uploaded_file.read(), "latin-1")
                elif file_type == "application/pdf":
                    text_input = wc_gen.extract_text_from_pdf(uploaded_file)
                elif file_type == "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
                    text_input = wc_gen.extract_text_from_docx(uploaded_file)
                else:
                    st.error("Unsupported file format")
        
        else:  # Sample Data
            sample_options = {
                "Technology Blog": """
                    Artificial intelligence machine learning deep learning neural networks 
                    data science python programming cloud computing big data analytics 
                    blockchain cryptocurrency internet of things cybersecurity automation 
                    robotics virtual reality augmented reality quantum computing 
                    software development web development mobile applications 
                    database management serverless architecture microservices 
                    DevOps continuous integration deployment containers docker kubernetes
                """,
                "Business Report": """
                    company business strategy market analysis financial performance 
                    revenue growth profit margin customer satisfaction innovation 
                    leadership management team collaboration productivity efficiency 
                    investment opportunities risk assessment strategic planning 
                    competitive advantage market share business development 
                    partnership collaboration digital transformation
                """,
                "Scientific Paper": """
                    research study methodology results analysis conclusion hypothesis 
                    experiment data collection statistical significance variables 
                    control group experimental group peer review publication 
                    scientific method theory practical application findings 
                    limitations future research recommendations
                """
            }
            
            selected_sample = st.selectbox("Choose sample data:", list(sample_options.keys()))
            text_input = sample_options[selected_sample]
        
        # Display text statistics
        if text_input:
            words_count = len(text_input.split())
            chars_count = len(text_input)
            available_words = wc_gen.get_available_words_count(text_input, include_numbers)
            
            st.success(f"📊 Text Statistics: {words_count} total words, {chars_count} characters")
            st.info(f"🔍 Available for word cloud: {available_words} words (after filtering)")
            
            if available_words == 0:
                st.warning("⚠️ No words available after filtering. Try:")
                st.write("- Reduce custom stopwords")
                st.write("- Check if text contains valid words")
                st.write("- Enable 'Include Numbers' if needed")
    
    with col2:
        st.header("📊 Visualization")
        
        if text_input and wc_gen.get_available_words_count(text_input, include_numbers) > 0:
            # Generate word cloud
            wordcloud, error = wc_gen.generate_wordcloud(
                text_input, width, height, background_color, 
                colormap, max_words, include_numbers
            )
            
            if error:
                st.error(f"Error: {error}")
            elif wordcloud:
                # Display word cloud
                st.subheader("Word Cloud")
                fig, ax = plt.subplots(figsize=(10, 5))
                ax.imshow(wordcloud, interpolation='bilinear')
                ax.axis('off')
                ax.set_title(f"Word Cloud ({max_words} max words)", fontsize=16)
                st.pyplot(fig)
                
                # Word frequency analysis
                st.subheader("Word Frequency Analysis")
                word_freq, freq_error = wc_gen.get_word_frequencies(text_input, 15)
                
                if freq_error:
                    st.warning(f"Frequency analysis: {freq_error}")
                elif word_freq:
                    # Create bar chart
                    words, frequencies = zip(*word_freq)
                    freq_df = pd.DataFrame({
                        'Words': words,
                        'Frequency': frequencies
                    })
                    
                    fig_bar = px.bar(freq_df, x='Words', y='Frequency', 
                                   title='Top 15 Most Frequent Words',
                                   color='Frequency',
                                   color_continuous_scale=colormap)
                    fig_bar.update_layout(xaxis_tickangle=-45)
                    st.plotly_chart(fig_bar, use_container_width=True)
                    
                    # Display frequency table
                    with st.expander("View Detailed Word Frequencies"):
                        st.dataframe(freq_df, use_container_width=True)
                
                # Download options
                st.subheader("📥 Download Options")
                
                col_d1, col_d2 = st.columns(2)
                
                with col_d1:
                    # Download word cloud as PNG
                    if st.button("Download Word Cloud as PNG"):
                        buffer = BytesIO()
                        plt.figure(figsize=(12, 6))
                        plt.imshow(wordcloud, interpolation='bilinear')
                        plt.axis('off')
                        plt.title("Word Cloud", fontsize=16)
                        plt.tight_layout()
                        plt.savefig(buffer, format='png', dpi=300, bbox_inches='tight', 
                                  facecolor=background_color)
                        plt.close()
                        
                        b64 = base64.b64encode(buffer.getvalue()).decode()
                        href = f'<a href="data:image/png;base64,{b64}" download="wordcloud.png" style="background-color: #4CAF50; color: white; padding: 10px 20px; text-align: center; text-decoration: none; display: inline-block; border-radius: 5px;">Download PNG Image</a>'
                        st.markdown(href, unsafe_allow_html=True)
                
                with col_d2:
                    # Download frequencies as CSV
                    if word_freq and st.button("Download Frequencies as CSV"):
                        freq_df = pd.DataFrame(word_freq, columns=['Word', 'Frequency'])
                        csv = freq_df.to_csv(index=False)
                        b64 = base64.b64encode(csv.encode()).decode()
                        href = f'<a href="data:file/csv;base64,{b64}" download="word_frequencies.csv" style="background-color: #2196F3; color: white; padding: 10px 20px; text-align: center; text-decoration: none; display: inline-block; border-radius: 5px;">Download CSV Data</a>'
                        st.markdown(href, unsafe_allow_html=True)
        
        elif text_input:
            st.warning("""
            **No words available to generate word cloud!**
            
            This usually happens when:
            - All words are filtered out by stopwords
            - Text contains only numbers (with 'Include Numbers' disabled)
            - Text is in an unsupported language or format
            
            **Solutions:**
            - Reduce custom stopwords in the sidebar
            - Enable 'Include Numbers' if your text has numbers
            - Add more meaningful text content
            - Check if your file was read correctly
            """)
        
        else:
            st.info("👆 Enter some text or upload a file to generate your word cloud!")
            st.image("https://via.placeholder.com/600x300/4CAF50/FFFFFF?text=Word+Cloud+Generator", 
                    use_column_width=True)
    
    # Additional features in expanders
    with st.expander("ℹ️ About this App"):
        st.markdown("""
        **Word Cloud Generator Features:**
        - 📝 Text input and file upload (TXT, PDF, DOCX)
        - 🎨 Customizable word cloud appearance
        - 🛑 Custom stopwords filtering
        - 📊 Word frequency analysis and visualization
        - 📥 Download options for word clouds and data
        - 🎯 Sample datasets for testing
        - ⚠️ Robust error handling and validation
        
        **Supported File Formats:**
        - Text files (.txt)
        - PDF documents (.pdf)
        - Word documents (.docx)
        """)
    
    with st.expander("💡 Tips for Better Word Clouds"):
        st.markdown("""
        1. **Use meaningful text**: Longer, relevant text produces better results
        2. **Remove common words**: Add frequent but unimportant words to stopwords
        3. **Adjust max words**: Start with 100-150 words for clarity
        4. **Experiment with colors**: Different colormaps can highlight different aspects
        5. **Clean your data**: Remove numbers and special characters if not needed
        6. **Check available words**: Monitor the 'available words' counter to ensure you have enough data
        """)

if __name__ == "__main__":
    main()