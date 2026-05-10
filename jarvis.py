import speech_recognition as sr
import win32com.client
import os
from groq import Groq
import requests
from dotenv import load_dotenv

load_dotenv()
GROQ_API_KEY = os.getenv("GROQ_API_KEY")
NEWS_API_KEY = os.getenv("NEWS_API_KEY")
client = Groq()
# Conecta DIRETAMENTE ao sistema de voz do Windows (SAPI5)
speaker = win32com.client.Dispatch("SAPI.SpVoice")
speaker.Rate = 2

def pensar(texto_usuario):
    try:
        # A requisição para a API
        chat_completion = client.chat.completions.create(
            messages=[
                {
                    "role": "system",
                    "content": "Você é o Jarvis, um assistente virtual sarcástico e altamente eficiente. Responda sempre de forma curta e direta, com no máximo duas frases. Nunca use emojis ou formatação Markdown, pois sua resposta será lida por um sintetizador de voz."
                },
                {
                    "role": "user",
                    "content": texto_usuario
                }
            ],
            model="llama-3.1-8b-instant",  # Modelo leve e ultrarrápido da Meta que roda no Groq
            temperature=0.5,  # De 0 a 1. 0.5 deixa ele inteligente, mas não muito criativo/alucinógeno
        )

        # Extraindo apenas o texto da resposta do JSON que a API devolve
        resposta = chat_completion.choices[0].message.content
        return resposta

    except Exception as e:
        print(f"Erro no cérebro: {e}")
        return "Desculpe senhor, meus servidores de lógica estão inacessíveis no momento."

def falar(texto):
    print(f"Jarvis: {texto}")
    # O método Speak já pausa o código automaticamente até terminar de falar
    speaker.Speak(texto)


def ouvir():
    rec = sr.Recognizer()
    with sr.Microphone() as fonte:
        rec.adjust_for_ambient_noise(fonte, duration=1)
        print("Ouvindo...")
        try:
            audio = rec.listen(fonte, timeout=5, phrase_time_limit=5)
            fala = rec.recognize_google(audio, language='pt-BR')
            return fala.lower()
        except sr.UnknownValueError:
            return ""
        except sr.WaitTimeoutError:
            return ""
        except Exception:
            return ""


# LOOP PRINCIPAL
falar("Sistemas online. API conectada.")

while True:
    comando = ouvir()

    if comando:
        print(f"Você disse: {comando}")

        # Se for um comando de desligar, a gente trava no código para não gastar API
        if "desligar" in comando or "encerrar" in comando:
            falar("Desligando sistemas. Até logo!")
            break

        # Para qualquer outra coisa, o cérebro assume o controle
        resposta_do_jarvis = pensar(comando)
        falar(resposta_do_jarvis)