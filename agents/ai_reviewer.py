import google.generativeai as genai
from configure import GEMINI_API_KEY

genai.configure(api_key=GEMINI_API_KEY)

model = genai.GenerativeModel("gemini-2.5-flash")

def review_document(content):

    print("STEP 1: Function Started")

    prompt = f"""
    You are an EdTech Content Quality Reviewer.

    Review this document and provide:

    1. Strengths
    2. Weaknesses
    3. Missing Content
    4. Suggestions for Improvement

    Document:

    {content}
    """

    print("STEP 2: About to call Gemini")

    response = model.generate_content(prompt)

    print("STEP 3: Gemini Returned")

    print("\n===== GEMINI RAW RESPONSE =====")
    print(response)
    print("===============================\n")

    return response.text