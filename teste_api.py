import anthropic

client = anthropic.Anthropic()  # lê ANTHROPIC_API_KEY automaticamente
MODELO = "claude-opus-5-5"
PERGUNTA = [{"role": "user", "content": "Responda apenas: OK"}]

def texto(msg):
    return "".join(b.text for b in msg.content if b.type == "text")

# Teste 1: conexão básica
msg = client.messages.create(model=MODELO, max_tokens=50, messages=PERGUNTA)
print("Teste 1 -> modelo:", msg.model)
print("Resposta:", texto(msg))
print("Tokens:", msg.usage.input_tokens, "entrada /", msg.usage.output_tokens, "saida")

# Teste 2: o modelo aceita o parâmetro temperature?
try:
    msg2 = client.messages.create(model=MODELO, max_tokens=50,
                                  temperature=1.0, messages=PERGUNTA)
    print("Teste 2 -> temperature ACEITA. Resposta:", texto(msg2))
except anthropic.BadRequestError as e:
    print("Teste 2 -> temperature RECUSADA:", e)