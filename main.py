from call_gpt import call_llm_gpt
from call_gpt_mini import call_llm_mini

def loop():
    while True:
        user_input = input("You: ")

        if user_input.lower() in ["exist", "quit"]:
            break

        response = call_llm_gpt(user_input)

        print("Bot:", response.choices[0].message.content)


#basic print
promt = "write a short paragraph about prompt engineering"
call_gpt = call_llm_gpt(promt)
call_mini = call_llm_mini(promt)

print("compare 2 models")

print("gpt :", call_gpt.choices[0].message.content)
print("gpt mini :", call_mini.choices[0].message.content)

print("Prompt token:", call_gpt.usage.prompt_tokens)
print("Completion tokens:", call_gpt.usage.completion_tokens)
print("Total token:", call_gpt.usage.total_tokens)
print(call_gpt.choices[0].finish_reason)

print("Prompt token:", call_mini.usage.prompt_tokens)
print("Completion tokens:", call_mini.usage.completion_tokens)
print("Total token:", call_mini.usage.total_tokens)
print(call_mini.choices[0].finish_reason)

#loop
# if __name__ == "__main__":
#     loop()

#chunk
# stream = client.chat.completions.create(
#         model="gpt-4o",
#         messages=[
#             {"role": "user", "content": "Write a poem"}
#         ],
#         stream=True,
#         max_tokens=1024
#     )
# for chunk in stream:
#     if chunk.choices[0].delta.content is not None:
#         print(chunk.choices[0].delta.content, end="", flush=True)