# Reboot and Shutdown (1.2.4)

This is a small program, written for my own needs.  
It comes in 2 flavors: A batch script, and a win32 executable written in VB6.  
Both does roughly the same:  
They are very simple. They reboot the computer and then shuts down.  

The batch script does 5 things:  
- Writes a single byte to the registry, to know that it has just ran.  
- Restarts the computer.  
- Wait for Windows to start up and for the user to log in.  
- Deletes the byte saved in registry. It cleans up after itself.  
- Shut down the computer.  
  
The executable does not save anything to the registry, but otherwise performs the same.  
The executable will also attempt to install updates during reboot on newer Windows versions.  

It's that simple.  
The files can be run from any location. 100% portable.  

## Recent changes and fixes
### Changes to the application:
- 1.2.4
  - Changed: The common controls are set up the same way as in the other PowerTools, which keeps the program from crashing when it closes.
  - Fixed: On PCs where Windows has no "RunOnce" registry key yet, the program could not register itself and did not reboot. It now creates the key.
  - Fixed: A space after the shutdown argument on the command line made the program reboot instead of shutting down.
- 1.2.3
  - Fixed: Four common-controls constants were written as decimal numbers instead of hexadecimal, so the program asked Windows for the wrong set of common controls.
- 1.2.2
  - Fixed: On Windows XP the program crashed while closing, and the crash report stopped the reboot and the shutdown until someone clicked "End now".
  - Fixed: The entry that starts the program again after the reboot is now stored with its closing null character, as Windows requires.
- 1.2.1
  - Fixed: If registration fails, the program will alert and ask if you want to shut down immediately.
- 1.2.0
  - Added countdown to both reboot and shutdown.
- 1.1.1
  - Small change of internal logic due to an issue with Windows XP.
- 1.1.0
  - Added a short delay of 5 seconds before shutting down after reboot, with a visual countdown.
- 1.0.1
  - Program would shut down instead of rebooting on Windows 10/11.
  
## Copyright
Written by Ubehage 2026.  

## License
- MIT License. All code is free to use and modify.
