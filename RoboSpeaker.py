#importing win32com.client module 
#for this installed PyWin32 using pip install pywin32
import win32com.client as wincom

#main method starts form here
if __name__ =='__main__':
    print("\nWelcome to RoboSpeaker Creater by Prashant")    #prints welcome
    print("\nType e to end conversation\n")                  #prints exit instrcuitnons
    while True:                                              #while loop to keep it running
       text= input("Enter what you want to say \n")          #takes the text as input and stores in a variable
       if text == "e":                                       #checks the exit condition
           break                          
       speak = wincom.Dispatch("SAPI.SpVoice")               #creates object of the imported class win32com.client using S API and it's spVoice method   
       speak.Speak(text)                                     #calls Speak method to speak created speak object with text as input 



