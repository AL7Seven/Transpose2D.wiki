# Why AL7_Transpose2D?

I know Excel does Transpose. So why to wright a program to do … the same.

### This function is available in two versions:
•	**Transpose2D** (alias Trans2D) : 
Primarily intended for use in VBA.

•	**TransRange** (alias TransRng) : 
Some options are not available in order to be used more easily in the cells. If necessary, use the Transpose2D (Trans2D) function.

Of course, both functions can be used in cells or in VBA, the difference is that Transpose2D offers more functions than TransRange.
While keeping the advantages of Transpose2D, you can ask to keep the same characteristics/numbering behaviour of transpositions as the Excel's Transpose function. For this set the **option LikeExcel = True (-1)**. 

### **Additional Features**:
**PARTIAL TRANSPOSITION** of the table indicating the beginning and end of each dimension.

**DEFINE INDEPENDENTLY THE BASIS** of each array dimensions.

So … The same? Really?

Just have a look here down and let me know:

![Compare TRANSPOSE_EN](https://github.com/user-attachments/assets/097cbb17-9540-4de6-89a5-2282d755dbe7)

### Practical cases and recommendations
✅ Processing large data sets : Faster and without limitation.
 
✅ Partial transpose on one or 2 dimensions.

✅ Use with numbers and text : Unlike Application.Transpose, no conversion errors. 

✅ Dynamic table compatible : Seamless integration with new Excel features. 

✅ Use with named ranges and closed workbooks.

# **Two types of functions for specific uses**

## Transpose2D (alias Trans2D) – VBA oriented
1. Main use:
Function optimized for use in VBA because it has more possibilities than TransRange.
2. Why use it?
Handles dynamic arrays better and avoids classic Application.Transpose errors.
## TransRange (alias TransRng) – Excel Cell Oriented
1. Main use:
Function intended to be used directly in Excel sheets.
2. Why use it?
Simpler because fewer parameters, it is often enough to transpose all or part of a range.
Allows smooth integration into Excel formulas without requiring VBA.


Waiting for your feedback…

See you soon











































