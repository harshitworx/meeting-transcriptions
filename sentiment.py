from pydantic import BaseModel
from pydantic_ai import Agent

class SentimentResult(BaseModel):
    positive: float
    neutral: float
    negative: float
    summary: str

agent = Agent("gpt-4o-mini", system_prompt="""
You are an assistant that reads a meeting transcript and returns:
{
  "positive": <float>,
  "neutral": <float>,
  "negative": <float>,
  "summary": "<short summary>"
}
""")

def analyze_transcript(transcript_text):
    result = agent.run(transcript_text)
    return SentimentResult.model_validate(result).model_dump()
