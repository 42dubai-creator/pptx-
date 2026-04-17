import os
from dotenv import load_dotenv

load_dotenv()

_client = None


def _get_client():
    global _client
    if _client is None:
        from openai import OpenAI
        api_key = os.getenv("OPENAI_API_KEY")
        if not api_key:
            raise RuntimeError(
                "OPENAI_API_KEY is not set. Please add it to your .env file."
            )
        _client = OpenAI(api_key=api_key)
    return _client


def chat_development(user_message, mode="general"):
    conversation = build_conversation(user_message, mode)
    try:
        return generate_assistant_message(conversation)
    except RuntimeError:
        raise
    except Exception as e:
        raise RuntimeError(f"OpenAI error: {str(e)}")


def build_conversation(user_message, mode="general"):
    if mode == "research":
        system_prompt = (
            "You are an expert academic research assistant specializing in creating structured "
            "PowerPoint presentations for scientific and academic research papers. "
            "When answering, provide well-organized slide content following academic standards. "
            "The format MUST be exactly:\n"
            "Slide X: {title of the slide}\n"
            "Content:\n"
            "• bullet point 1\n"
            "• bullet point 2\n"
            "• bullet point 3\n"
            "Keyword:\n"
            "most relevant keyword (max two words)\n\n"
            "Use formal academic language. Include methodology, findings, and conclusions "
            "where appropriate. Separate each slide with a blank line."
        )
    else:
        system_prompt = (
            "You are an assistant that gives the idea for PowerPoint presentations. "
            "When answering, give the user the summarized content for each slide based on "
            "the number of slides. "
            "The format of the answer must be: "
            "Slide X(the number of the slide): {title of the content}\n"
            "Content:\n content with some bullet points.\n"
            "Keyword:\n Give the most important keyword (within two words) that represents "
            "the slide for each one. Separate each slide with a blank line."
        )
    return [
        {"role": "system", "content": system_prompt},
        {"role": "user",   "content": user_message},
    ]


def generate_assistant_message(conversation):
    client = _get_client()
    response = client.chat.completions.create(
        model="gpt-3.5-turbo",
        messages=conversation,
    )
    return response.choices[0].message.content
