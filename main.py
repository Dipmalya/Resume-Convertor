from rag_pipeline import build_vector_chain, create_vector
from ppt_generator import create_resume_ppt
import json
import re


def extract_valid_json(json_string):
    """
    Extract valid JSON from a potentially truncated or malformed JSON string.
    """
    # Try to parse as-is first
    try:
        return json.loads(json_string)
    except json.JSONDecodeError:
        pass
    
    # Try to fix incomplete JSON by closing all open brackets
    attempt = json_string
    open_braces = attempt.count('{') - attempt.count('}')
    open_brackets = attempt.count('[') - attempt.count(']')
    
    # Add closing brackets
    attempt += '}' * open_braces + ']' * open_brackets
    
    try:
        return json.loads(attempt)
    except json.JSONDecodeError:
        pass
    
    # Try to extract the last valid JSON object
    # Find the position of the last complete object
    last_valid_pos = -1
    brace_count = 0
    in_string = False
    escape = False
    
    for i, char in enumerate(json_string):
        if escape:
            escape = False
            continue
        if char == '\\':
            escape = True
            continue
        if char == '"' and not escape:
            in_string = not in_string
            continue
        if not in_string:
            if char == '{':
                brace_count += 1
            elif char == '}':
                brace_count -= 1
                if brace_count == 0:
                    last_valid_pos = i
    
    if last_valid_pos > 0:
        try:
            return json.loads(json_string[:last_valid_pos + 1])
        except json.JSONDecodeError:
            pass
    
    return {}


def generate_resume_summary():
    vs = create_vector('./DipmalyaCV.pdf')
    # Further processing with the vector store and Groq client
    
    answer = build_vector_chain(vs)
    print("Raw JSON response:")
    print(answer[:500] + "..." if len(answer) > 500 else answer)
    print("\n" + "="*50 + "\n")

    return answer

if __name__ == "__main__":
    json_string = generate_resume_summary()
    
    # Parse JSON string to dictionary with robust error handling
    try:
        json_answer = extract_valid_json(json_string)
        print("Parsed JSON successfully")
        print("JSON keys:", list(json_answer.keys()))
        print("\nJSON data sample:")
        sample_data = {k: v for k, v in list(json_answer.items())[:5]}
        print(json.dumps(sample_data, indent=2))
    except Exception as e:
        print(f"Error: Could not parse JSON response - {e}")
        json_answer = {}
    
    # Generate PowerPoint presentation from JSON data
    create_resume_ppt(json_answer)

