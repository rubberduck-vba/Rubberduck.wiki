# Autocompletion

## Configuration

Autocompletion is disabled by default. The 'Autocompletion Settings' tab of the 'Settings' dialog lets you enable each sub-feature individually:

![Autocompletion Settings](https://user-images.githubusercontent.com/5751684/48104493-c6071e00-e201-11e8-83d6-4c7b8d388587.png)  
<sub>image as of [v2.2.0.4100](https://github.com/rubberduck-vba/Rubberduck/releases/tag/Rubberduck-v2.2.0.4100); subject to change.</sub>

**Enable autocompletion features**  
This checkbox determines whether Rubberduck responds to a keypress in the active code pane.

**Enable self-closing pairs**  
Determines whether Rubberduck swallows a keypress and takes over the VBE, depending on context-sensitive information from the current logical line of code.

**Enable smart-concatenation**  
Determines whether Rubberduck handles the <kbd>ENTER</kbd> key when the caret is inside a string literal.

- **Concatenate 'vbNewLine' on Ctrl+Enter**  
 Determines whether Rubberduck handles the <kbd>CTRL</kbd>+<kbd>ENTER</kbd> key combination when the caret is inside a string literal.

**Enable block completion**  
Determines whether Rubberduck captures a set of specific block-starting tokens when the <kbd>SPACE</kbd> key is pressed after typing them. Once captured, any keypress other than <kbd>ENTER</kbd> or <kbd>TAB</kbd> (as configured) cancels block completion.

One or both of the following settings must be enabled:

- **Autocomplete blocks on ENTER**  
 Makes the <kbd>ENTER</kbd> key trigger block completion given a captured block-starting token.

- **Autocomplete blocks on TAB**  
 Makes the <kbd>TAB</kbd> key trigger block completion given a captured block-starting token.



---

## Self-Closing Pairs

When the *self-closing pairs* feature (SCP) is enabled, Rubberduck will capture a keypress in specific conditions. Pairs are defined by an *opening* and a *closing* single-character token - the list is hard-coded for now:

<table id="scp_list">
<tr><th>Opening</th><th>Closing</th></tr>
<tr><td>"</td><td>"</td></tr>
<tr><td>(</td><td>)</td></tr>
<tr><td>[</td><td>]</td></tr>
<tr><td>{</td><td>}</td></tr>
</table>

A self-closing pair is said to be *symetric* when the opening and closing characters are the same; SCP handling has special rules for symetric pairs, that don't necessarily presume the pair delimits a string literal.

Note that SCP will generally not be handled for a keypress of either the opening or closing character when the caret position is inside a comment or string literal.

### Opening a Pair

The base behavior is that when the keypress matches the opening character of a self-closing pair, Rubberduck completes the pair by inserting both the opening and closing characters, placing the caret between the two, replacing the entire current logical line of code, and then preventing the keypress from reaching the code pane.

For example, given `"` for input on this code (where `|` denotes the caret position):

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>msgbox |</pre>
</td>
<td>
<pre>"</pre>
</td>
<td>
<pre>MsgBox "|"</pre>
</td>
</tr>
</table>

### Closing a Pair

Self-closing pairs *close themselves*, so when the caret is immediately to the left of a pair-closing character, typing that pair-closing character will simply move the caret one position to the right - resulting in exactly the same outcome as if you would have typed it:

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>MsgBox "|"</pre>
</td>
<td>
<pre>"</pre>
</td>
<td>
<pre>MsgBox ""|</pre>
</td>
</tr>
</table>

### Nesting Pairs

If the next character isn't the pair-closing character being input, and that input matches a SCP opening character, pairs get nested:

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>msgbox (|)</pre>
</td>
<td>
<pre>"</pre>
</td>
<td>
<pre>MsgBox ("|")</pre>
</td>
</tr>
</table>


### Backspace

The <kbd>BACK</kbd> key is handled by a SCP when the caret immediately follows a pair-opening character... and that the pair is closed. If handled, both the pair-opening and pair-closing characters are removed from the logical line, i.e. irrespective of line continuations.

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>MsgBox "|"</pre>
</td>
<td>
<pre>{BACK}</pre>
</td>
<td>
<pre>MsgBox|</pre>
</td>
</tr>
<tr>
<td>
<pre>
Debug.Print ((|2 + 2) + _
             (2 - 2) - _
             (2 + 2))
</pre>
</td>
<td>
<pre>{BACK}</pre>
</td>
<td>
<pre>
Debug.Print (|2 + 2 + _
             (2 - 2) - _
             (2 + 2))
</pre>
</td>
</tr>
<tr>
<td>
<pre>
Debug.Print (|(2 + 2) + _
             (2 - 2) - _
             (2 + 2))
</pre>
</td>
<td>
<pre>{BACK}</pre>
</td>
<td>
<pre>
Debug.Print |(2 + 2) + _
             (2 - 2) - _
             (2 + 2)
</pre>
</td>
</tr>
</table>

---

## Smart-Concat

When typing a multi-line string literal, Rubberduck assists by automating the `" & _` on the caret line, and the `{indent}"|"` on the next line... keeping in mind that VBA will not compile an instruction that spans more than 25 lines.

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, |"
</pre>
</td>
<td>
<pre>{ENTER}</pre>
</td>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, " & _
       "|"
</pre>
</td>
</tr>

<tr>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, |"
</pre>
</td>
<td>
<pre>{CTRL}+{ENTER}</pre>
</td>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, " & vbNewLine & _
       "|"
</pre>
</td>
</tr>
</table>

In both cases, when the caret line contains only a pair of double quotes, the smart-concatenation can be undone by a single <kbd>BACK</kbd> keypress:

<table>
<tr><th>Original</th><th>Input</th><th>Result</th></tr>
<tr>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, " & vbNewLine & _
       "|"
</pre>
</td>
<td>
<pre>{BACK}</pre>
</td>
<td>
<pre>
MsgBox "Lorem ipsum dolor sit amet, |"
</pre>
</td>
</tr>
</table>

---

## Block Completion

[coming soon]