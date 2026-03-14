# PowerPoint VBA Automation Toolkit

<div align="center">

![VBA](https://img.shields.io/badge/Language-VBA-blue) ![PowerPoint](https://img.shields.io/badge/Platform-PowerPoint-orange) ![Automation](https://img.shields.io/badge/Type-Automation-green)

**A collection of productivity-enhancing VBA macros for PowerPoint automation**

*Designed to streamline presentation creation and formatting*

</div>

---

## 📋 Table of Contents

- [Workflow](#workflow)
- [Keyboard Shortcuts](#keyboard-shortcuts)
- [Macros](#macros)
- [Installation & Usage](#installation--usage)

---

## 🔄 Workflow

```mermaid
flowchart TD
    A[User Opens PowerPoint] --> B[Press Alt+F8]
    B --> C[Select RunSelectedMacro]
    C --> D{Choose Action}
    D -->|1| E[Insert Red Box and Arrow]
    D -->|2| F[Insert Bold Centered Text]
    D -->|3| G[Cycle Text Color]
    D -->|4| H[Cycle Shape Size]
    D -->|5| I[Toggle Picture Grayscale]
    E --> J[Visual Element Created]
    F --> J
    G --> K[Text Updated]
    H --> L[Shape Resized]
    I --> M[Image Modified]
```

---

## ⌨️ Keyboard Shortcuts

| Macro | Shortcut | Description |
|-------|----------|-------------|
| `InsertRedBoxAndArrow` | `Ctrl + Shift + R` | Creates red callout box with arrow |
| `InsertBoldCenteredText` | `Ctrl + Shift + T` | Adds bold centered text box |
| `CycleSelectedTextColor` | `Ctrl + Shift + C` | Cycles text through color palette |
| `CycleShapeSize` | `Ctrl + Shift + S` | Resizes shapes (small/medium/large) |
| `TogglePictureGrayscale` | `Ctrl + Shift + G` | Toggles image color/grayscale |

---

## 📝 Macros

### 1. InsertRedBoxAndArrow

**Function:** Creates a centered, thick red-bordered rectangle with a downward arrow for visual emphasis.

<!-- **GIF Demo:** `red-box-arrow-demo.gif` -->

**Key Features:**
- Auto-centers on the current slide
- Transparent box fill with bold red border
- Red-filled arrow positioned above the box
- Multi-shape selection for easy movement

---

### 2. InsertBoldCenteredText

**Function:** Adds a clean, bold text box centered on the slide.

<!-- **GIF Demo:** `bold-centered-text-demo.gif` -->

**Key Features:**
- Auto-centers horizontally and vertically
- Bold, 36pt Arial font
- Clean design (no border/fill)
- Customizable text content

---

### 3. CycleSelectedTextColor

**Function:** Cycles the selected text through a preset color palette: Black → Red → Green → Grey → White → Black.

<!-- **GIF Demo:** `cycle-text-color-demo.gif` -->

**Key Features:**
- State machine pattern for color cycling
- Preserves selection after color change
- Fallback handling for mixed formatting
- User feedback through message box

---

### 4. CycleShapeSize

**Function:** Resizes selected shapes through three predefined sizes: Small (100pt) → Medium (250pt) → Large (450pt).

<!-- **GIF Demo:** `cycle-shape-size-demo.gif` -->

**Key Features:**
- Tolerance-based matching (±10%)
- Maintains aspect ratio
- Works on multiple selected shapes
- Resets to small if size is unknown

---

### 5. TogglePictureGrayscale

**Function:** Toggles selected pictures between full color and grayscale.

<!-- **GIF Demo:** `toggle-picture-grayscale-demo.gif` -->

**Key Features:**
- Works on one or multiple selected pictures
- Detects current state before toggling
- Restores original colors when toggled back
- Clear user feedback

---

### 6. RunSelectedMacro (Hub Launcher)

**Function:** Central launcher that prompts the user to select and run any of the defined macros.

<!-- **GIF Demo:** `run-selected-macro-demo.gif` -->

**Key Features:**
- User-friendly input box interface
- Numbered menu for easy selection
- Input validation
- Clear error messages

---

## 🚀 Installation & Usage

### Step 1: Open the VBA Editor

1. Open PowerPoint
2. Press `Alt + F11` to open the VBA Editor
3. In the VBA Editor, go to **Insert > Module**

### Step 2: Import the Code

1. Copy all the code from [`PowerPointAutomationToolkit.vba`](PowerPointAutomationToolkit.vba)
2. Paste it into the new module
3. Save the file (optional, but recommended)

### Step 3: Run a Macro

**Method A: Using the Hub Launcher**
1. Press `Alt + F8` to open the Macro dialog
2. Select `RunSelectedMacro`
3. Click **Run**
4. Enter the number corresponding to the macro you want to run

**Method B: Using Keyboard Shortcuts**
1. Press the assigned shortcut key (e.g., `Ctrl + Shift + R`)

**Method C: Direct Execution**
1. Press `Alt + F8` to open the Macro dialog
2. Select the desired macro directly
3. Click **Run**

### Step 4: Assign Keyboard Shortcuts (Optional)

1. Press `Alt + F8` to open the Macro dialog
2. Select a macro
3. Click **Options...**
4. Enter a shortcut key
5. Click **OK**

---

## 📄 License

This VBA toolkit is provided as-is for educational and professional use.

---
