const conversationStarters = /^(?:what|who|why|how|where|when|which)\b/i;
const casualMessage = /^(?:(?:hi|hello|hey)(?:\s+there)?|good morning|good afternoon|good evening|thanks|thank you|thx)[.!?]*$/i;
const deckRequest = /\b(?:create|make|build|generate|draft|design|prepare|produce)\b[\s\S]{0,100}\b(?:presentation|slides?|slide deck|deck)\b/i;
const conversationalRequest = /^(?:explain|tell me|describe|define|summarize|compare|help)\b/i;

export function isConversationalPrompt(prompt) {
  const text = prompt.trim().replace(/\s+/g, ' ');
  if (!text) return false;
  if (casualMessage.test(text) || conversationStarters.test(text)) return true;
  if (deckRequest.test(text)) return false;
  return conversationalRequest.test(text) || /\?\s*$/.test(text);
}
