from rag_pipeline import build_vector_chain, create_vector


def generate_resume_summary():
    vs = create_vector('./CV.pdf')
    # Further processing with the vector store and Groq client
    
    answer = build_vector_chain(vs)
    print(answer)

if __name__ == "__main__":
    generate_resume_summary()
