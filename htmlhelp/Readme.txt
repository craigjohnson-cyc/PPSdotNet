Vfphtml.exe contains three files: Hhctrl.ocx, Test.chm, and Htmlhelp.prg. The example is dependent on the version of the Hhctrl.ocx file. These files allow one to implement an HTML-style Help file within Visual FoxPro 3.0x or 5.0x. To setup the files, follow the following steps:

1. Unzip the self-extracting VfpHtml.zip file in to a folder called Test.
2. Register the Hhctrl.ocx file following the instructions in the 
   Knowledge Base article Q146219. 
3. Modify the program and change the values of the lcSampleHelp and 
   lcHhctrl variables. These variables contain the locations of the 
   Test.chm and Hhctrl.ocx files respectively.  These files can reside in 
   different folders as long as the variables contain the correct file
   locations.  
4. Start Visual FoxPro 3.0x or 5.0x and run the program.
5. The HTLM-style help appears on the screen.
