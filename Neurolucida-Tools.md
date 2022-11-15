
#### 1 - Create a summary table from [3-D recontructions](https://www.mbfbioscience.com/help/si11/Content/SI_SPECIFIC/Probes/Optical_Fractionator.htm) from [Neurolucida](https://www.mbfbioscience.com/neurolucida)
First we need to download the `.xlsm` file called [Neurolucida-Summary-Table.xlsm](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/NL/NL_11.06.1/SummaryTableDataExtraction/Neurolucida-Summary-Table.xlsm) from the git-hub page, after download open the file in the Microsoft Excel (2016/2019 is preferred).
### WARNING:
IT IS VERY IMPORTANT **NEVER RENAME THE `.XLSM` FILES**, IF YOU DO THIS THE MACRO WILL NOT WORK!

### WARNING 2:
To run this code you need to create the worksheets using Neurolucida 11.03, IT WILL NOT WORK IN NEWEST VERSION OF NEUROLUCIDA

### WARNING 3:
Don't forget to remove any 2D cell bodies from all cells in the .dat file, differences inn the 3D position of cell bodies and dendrites may cause bug and produces values of zero in Convex Hull Volume]
### WARNING 4:
There are big differences between Neurolucida (NL) old and new versions, if you extract files using NL Explorer 11 or 2017-21 you should use the appropriate version, which you can find here in this repository, please take a look into [folders accordantly your NL version](https://github.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/tree/master/NL)

## Running the code 
### 1. Where the results will be placed?
Every time  you run the macro, remember that the results will be placed below the selected cell and will  be placed in the left to right sense, so before start the code place the cursor in the cell **A1** to get the results in cell **A2**:

![!](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/Wiki/neurolucida-cellA1-example.png)

### 2. Getting the results
As default in **Excel** you just need press `Alt+F8` to open the **Macro Run Window**, select the macro in list and click in **Run**

![macro-window](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/Wiki/macro-example-neurolucida.PNG)

After click **Run** a new window will opened and you need select which raw data you will select (You can select multiple files). You need choose the correct workbook for the correct macro you are running.

![example-selecting-files](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/Wiki/Secting-files-Example-neurolucida.PNG)

After click in **Open** you will see the **Excel window blinking** don't worry everything is fine, the code is running. Depending on your data set the process may take a very long time, be patient. 
### WARNING:
IT IS VERY IMPORTANTE **DON'T USE THE COMPUTER WHILE THE MACRO IS RUNNING, OTHERWISE IT MAY FAIL**!

#### When finished the results will be displayed as bellow:

![example-result](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/Wiki/Results-example-neurolucida.PNG)
>IMPORTANT: Don't use you computer while the macro is running this may cause errors in the process.
### 3. What each result really is? 
#### 3.1 Column B: `Total Length(µm)`:
From sheet **Segment-Dendrites** 
				  
    =SUM(C:C)
#### 3.2 Column C: `Average Segment Length(µm)`:
From sheet **Segment-Dendrites** 

    =AVERAGE(C:C)
#### 3.3 Column D: `Average Tortuosity(µm)`:
From sheet **Segment-Dendrites** 

    =AVERAGE(D:D)
#### 3.3 Column E: `Average  Surface Area(µm²)`:
From sheet **Segment-Dendrites** 

    =AVERAGE(E:E)
#### 3.4 Column F: `Total Branch Volume(µm³)`:
From sheet **Segment-Dendrites** 

    =SUM(F:F)
#### 3.5 Column G: `Average Branch Volume(µm³)`:
From sheet **Segment-Dendrites** 

    =AVERAGE(F:F)
#### 3.6 Column H: `Average  Base Diameter(µm)`:
From sheet **Segment-Dendrites** 

    =AVERAGE(L:L)
#### 3.7 Column I: `Total N° of segments`:
From sheet **Tree Totals-Dendrite** 

    =SUM(B:B)
#### 3.8 Column J: `Segments/mm`:
From sheet **Tree Totals-Dendrite** 

    =(SUM(B:B))/((SUM(C:C))/1000)
#### 3.9 Column K: `No of trees`:
From sheet **Neuron Summary** 

    =B4
#### 3.10 Column L: `Surface(µm²)`:
From sheet **Neuron Summary** 

    =R4
#### 3.11 Column M: `Complexity`:
From sheet **Neuron Summary** 

    =V4
#### 3.12 Column N: `Average Planar Angle`:
From sheet **Branch Angle-Dendrite**

    =AVERAGE(C:C)
#### 3.13 Column O: `Convex Hull Volume(µm³)`:
From sheet **Convex Hull 3D**

    =A2
#### 3.14 Column P: `Convex Hull Surface`:
From sheet **Convex Hull 3D**

    =B2
#### 3.15 Column Q: `Convex Hull Area(µm²)`:
From sheet **Convex Hull 2D**

    =A2
#### 3.16 Column R: `Convex Hull Perimeter(µm)`:
From sheet **Convex Hull 2D**

    =B2
#### 3.17 Column S: `k-dim`:
From sheet **Box Counting-Trees**

    =C13
#### 3.18 Column T: `Total Va`:
From sheet **Vertex-Dendrite**
>First delete all lines that contains the strings `Total` and `Adjusted` then:

    =SUM(C:C)
#### 3.19 Column U: `Total Vb`:
From sheet **Vertex-Dendrite**
>First delete all lines that contains the strings `Total` and `Adjusted` then:

    =SUM(D:D)
#### 3.20 Column V: `Total Vb`:
From sheet **Vertex-Dendrite**
>First delete all lines that contains the strings `Total` and `Adjusted` then:

    =SUM(E:E)
### 4. Video Tutorial:
[![Watch the video](https://raw.githubusercontent.com/patrick-douglas/StereoInvestigator-Neurolucida-VBA-tools/master/Wiki/neurolucida-vide-tutorial-thumb.png)](https://youtu.be/Bp3GPrQsEuI)