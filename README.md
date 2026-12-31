**Excel Permutation Generator Add-in**

An Excel VBA add-in that generates and lists all possible permutations of selected items, rather than just calculating the number of permutations.

Supports single and multiple input lists using the mathematical nPr method, where the order of items matters. Returns actual ordered arrangements as a vertical list in Excel.

Includes a ready-to-use Excel Add-in (".xlam") and complete VBA source code (".bas").

---

**🛠️ 1. Excel Add-in Installation Guide**

Follow the visual instructions below to install the PERM Add-in in Microsoft Excel.

![Excel PERM Add-in Installation Guide](./Addin.png)

**Installation Steps**

1. Download "PermAddin.xlam" from this repository.
2. Open Microsoft Excel Desktop.
3. Navigate to File → Options → Add-ins.
4. At the bottom, select Excel Add-ins and click Go.
5. Click Browse and select "PermAddin.xlam".
6. Make sure the PERM Add-in is checked.
7. Click OK to complete the installation.
8. If Excel displays a security warning, enable the content only if you trust the downloaded file and its source.

---

**💻 2. VBA Source Code**

The complete VBA source code is included in this repository.

Source file: "PERM.bas"

You can view the complete VBA code directly on GitHub without downloading it.

**How to View the VBA Code**

1. Open "PERM.bas" in this repository.
2. GitHub will display the readable VBA source code.
3. You can inspect the complete source code directly on GitHub.
4. Download the ".bas" file if you want to save or modify the code.

---

**📘 3. VBA Source Code Installation Guide**

Follow the visual guide below to view, download and import the VBA source code into Excel.

![PERM VBA Source Code Installation Guide](./vba.png)

**How to Import VBA Code into Excel**

1. Open Microsoft Excel Desktop.
2. Press Alt + F11 to open the VBA Editor.
3. Select File → Import File.
4. Choose "PERM.bas".
5. The VBA module will appear in the Project Explorer.

Note: The ".bas" file contains the readable VBA source code, while the ".xlam" file is the ready-to-use Excel Add-in.

---

**📊 4. Function Syntax and Usage**

The PERM function generates actual permutations (ordered arrangements) of selected items.

Function Syntax

Single input list:

"=PERM(array1, r)"

Multiple input lists:

"=PERM(array1, array2, ..., r)"

Example 1: Single Input List

Input:

Items<br>
A<br>
B<br>
C<br>

Formula:

"=PERM(A2:A4, 2)"

Output:

Permutations<br>
A-B<br>
A-C<br>
B-A<br>
B-C<br>
C-A<br>
C-B<br>

Total permutations: 3P₂ = 6

Example 2: Multiple Input Lists

The function also accepts multiple input lists, with "r" supplied as the final argument.

Example:

"=PERM(A2:A4, C2:C3, 2)"

The function generates ordered arrangements using the supplied input lists.

Important Points

- "array1, array2, ..." – One or more input lists or individual items.
- "r" – Number of items in each permutation.
- Order matters: A-B and B-A are different permutations.
- Results are returned as a vertical array.
- The function checks the validity of inputs and Excel's worksheet row limit.

---

**📜 5. License**

This project is licensed under the MIT License.

You are free to use, copy, modify, merge, publish, distribute, sublicense and sell copies of the software, subject to the conditions of the MIT License.

See the "LICENSE" file for details.

---

**⭐ Thought and Execution**

**Ilavarasan with the help of Gemini**
