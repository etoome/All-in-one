# Features

## Align and Distribute

Every Align and Distribute button works on the picked shapes when you click it. Its arrow holds the options that use the slide or group instead. Options that can't run with the current selection are greyed out. Nothing is remembered between clicks.

| Button | Click (needs) | Arrow |
| --- | --- | --- |
| **Align** (left, center, right, top, middle, bottom) | Lines the other shapes up with the first shape you picked, which stays put (2 or more shapes) | **To Slide/Group** (1 or more) |
| **Distribute** (horizontal, vertical) | Makes every gap equal; the two outer shapes stay put (3 or more shapes) | **Space Around** (1 or more), **No Space Around** (2 or more) |

The **container** is the group when you pick shapes inside a group, otherwise the slide.

---

### Align

Clicking lines the other picked shapes up with the first shape you picked, which stays put. Ctrl-click or Shift-click that shape first; when you drag a box to select, PowerPoint orders shapes by how they are stacked, not by when you picked them. **To Slide/Group** lines the shapes up with the container edge or middle.

```
Align Left (click), B picked first

        [A]                 [A]
  [B]                 -->   [B]
     [C]                    [C]
  ^ left edge of B (B stays put)
```

```
Align Left to Slide/Group (picked A inside a group)

 Group                          Group
+----------------------+       +----------------------+
|[X]                   |       |[X]                   |
|          [A]         |  -->  |[A]                   |
|                  [Y] |       |                  [Y] |
+----------------------+       +----------------------+
```

---

### Distribute

Clicking uses PowerPoint's own Distribute, relative to the picked shapes. **Space Around** and **No Space Around** use the container instead.

| Choice | Spreads across | Needs |
| --- | --- | --- |
| **Click** | The two outermost picked shapes, which stay put | 3 or more shapes |
| **Space Around** | The container, with the same gap at both edges | 1 or more shapes |
| **No Space Around** | The container, with the outer shapes against its edges | 2 or more shapes |

The arrow options order shapes by their centers; shapes with the same center keep the order you picked them.

```
Distribute (click)

 [A] [B]        [C]   -->   [A]    [B]    [C]
                             ^ stays       ^ stays
```

```
Space Around

 Slide                          Slide
+----------------------+       +----------------------+
|     [A] [B]          |  -->  |     [A]      [B]     |
+----------------------+       +----------------------+
                                  ^       ^        ^
                                  all gaps the same
```

```
No Space Around

 Slide                          Slide
+----------------------+       +----------------------+
|     [A] [B]          |  -->  |[A]                [B]|
+----------------------+       +----------------------+
```

---

### Edge cases

| Situation | What happens |
| --- | --- |
| Fewer shapes than an option needs | The option is greyed out. |
| Shapes in the group that you didn't pick | **To Slide/Group**, **Space Around** and **No Space Around** ignore them and can overlap them. |
| Your picked shapes are the group's outermost shapes | **Space Around** measures from the group's original edges, so the group shrinks as the shapes move inward. **No Space Around** keeps it the same size. |
| Shapes too wide for the space | They overlap evenly, as if the gaps were negative. With **Space Around**, the outer shapes also stick out past the container edges. |
| Shapes of different sizes | Gaps are measured edge to edge, not centre to centre. |
| Shape larger than its container | **To Slide/Group** still lines it up; part of it sticks out past the other side. |
| Rotated shapes | The arrow options and Align (click) line them up by their visible outline, not their unrotated box. Distribute (click) uses whatever PowerPoint's own Distribute does. |
| Connectors attached to shapes | Left alone by Align and the arrow options; they follow the shapes they are attached to. |

---

### At a glance

| You want to... | Use |
| --- | --- |
| Line shapes up with one shape you pick first | Align (click) |
| Put shapes against the slide or group edge | Align arrow, **To Slide/Group** |
| Even out shapes without moving the outer ones | Distribute (click) |
| Spread shapes across the slide or group with margins | Distribute arrow, **Space Around** |
| Spread shapes edge to edge across the slide or group | Distribute arrow, **No Space Around** |
