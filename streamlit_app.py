import streamlit as st
import google.generativeai as genai

st.title("Gemini Chatbot")

API_KEY = st.text_input("Enter your Gemini API Key", type="password")

if API_KEY:
    genai.configure(api_key=API_KEY)
    model = genai.GenerativeModel("gemini-1.5-flash")

    user_input = st.text_input("Ask something:")

    if st.button("Generate"):
        response = model.generate_content(user_input)
        st.write("### Response:")
        st.write(response.text)

