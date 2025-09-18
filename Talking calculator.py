def speak(volume,rate,sentence):
    print(sentence)
    import win32com.client
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    speaker.Volume = volume
    speaker.Rate = rate
    speaker.Speak(sentence)


vol=100
rate=1

speak(vol,rate,"initializing calculator")
speak(vol,rate,"Enter two numbers")
(speak(vol,rate,"Enter first number :"))
a=float(input())
(speak(vol,rate,"Enter second number :"))
b=float(input())

speak(vol,rate,"Select operation you wanna perform on these numbers")
print("1. Addition\n2. Subtraction\n3. Multiplication\n4. Division")
choice=input()
if choice=="1":
    speak(vol,rate,"performing addition")
    print(a,"+",b,"=",a+b)
elif choice=="2":
    speak(vol,rate,"performing subtraction")
    print(a,"-",b,"=",a-b)
elif choice=="3":
    speak(vol,rate,"performing multiplication")
    print(a,"x",b,"=",a*b)
elif choice=="4":
    if b==0:
        speak(vol,rate,"Division cannot be performed")
    else:
        speak(vol,rate,"performing division")
        print(a,"/",b,"=",a/b)
else:
    speak(vol,rate,"invalid choice")

speak(vol,rate,"Thank you")