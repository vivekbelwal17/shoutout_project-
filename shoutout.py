import win32com.client

names = ["jayant", "vivek", "Charlie", "rahul", "tanu", "mayank", "leela", "modi ji"]

speaker = win32com.client.Dispatch("SAPI.SpVoice")
print("starting the shoutouts...\n")
#the loop iterating through the names list and generating shoutouts
for name in names:
    #using f-string to create the shoutout text
    shoutout_text = f"shoutout to {name}"
    print(shoutout_text)
    speaker.speak(shoutout_text)
    
print("\n All shoutouts completed!")