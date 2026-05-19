import json

from langchain_community.embeddings import HuggingFaceEmbeddings
from langchain_community.vectorstores import FAISS
from langchain_core.runnables import RunnableLambda
from groq import Groq

from prompt import SUMMARY_REPORT_PROMPT
from resume_loader import load_and_split_resume

def create_embed_client():
    embed_client = HuggingFaceEmbeddings(
        model_name="sentence-transformers/all-MiniLM-L6-v2",
        model_kwargs={"device": "cpu"},
    )

    return embed_client

def create_vector(file_path: str):
    embed_client = create_embed_client()
    split_doc = load_and_split_resume(file_path)

    vector_store = FAISS.from_documents(
        documents=split_doc,
        embedding=embed_client
    )

    return vector_store

def call_groq_client(
    question: str,
    context: str,
    history: list[dict] | None = None,
    output_schema: str | None = None,
):
    client = Groq(api_key="gsk_abcd1234")  # Replace with your actual API key

    # Load default schema from file
    with open('output_schema.json', 'r') as f:
        default_schema = json.dumps(json.load(f), indent=2)

    schema_description = output_schema or default_schema

    messages = [
        {
            "role": "system",
            "content": SUMMARY_REPORT_PROMPT
        }
    ]

    if history:
        messages.extend(history)

    user_prompt = (
        "Resume context:\n" + context + "\n\n" +
        "Task:\nConvert the resume into a JSON object using the schema below. "
        "Only return the JSON object and nothing else.\n\n" +
        "Schema:\n" + schema_description + "\n\n" +
        "Question:\n" + question
    )

    messages.append({"role": "user", "content": user_prompt})

    response = client.chat.completions.create(
        model="llama-3.1-8b-instant",
        messages=messages,
        temperature=0.0,
        max_tokens=1024
    )

    return response.choices[0].message.content.strip()


def build_vector_chain(vectorstore):
    retriever = vectorstore.as_retriever(search_kwargs={"k": 4})
    question = "Convert the resume into structured JSON format."

    docs = retriever.invoke(question)
    context = "\n\n".join(
        f"Source: {doc.metadata.get('source', 'unknown')}\n{doc.page_content}"
        for doc in docs
    )

    answer = call_groq_client(
        question,
        context,
        history=None,
        output_schema=None        
    )

    return answer