# Electrical Single Line Browser

FFE-pyRevit for Revit 2025 and 2026

## Drawing workflow

Reload pyRevit, open a drafting view and choose **MEP Tools > Electrical Single Lines > SLD Browser**. The existing batch generator creates a new view for an entire project. The browser stays open while you build a diagram in the active view one equipment instance at a time.

1. Load the required point-based Detail Items. Linked details need writable instance parameters named `ElementId` and `ElementId_Associated Model Element`. Text supports the full 64-bit ID range.
2. Search for an equipment name, model ID, family or type. For equipment, select the detail type below the list. For drafting symbols, click a type button in the family row. Drag the preview or family name into the view, double-click the row or click **Place**. Click the insertion point or press Esc to cancel.
3. Use **Locate** to select existing placements. **Refresh** reloads model edits, loaded families and previews. Select placed symbols and run **Elec Equip Sync** to refresh their labels.

For example, a project with panels LP-1 and LP-2 of the same type shows two entries with the same detail preview. Dragging LP-2 carries its model identity through placement. Renaming LP-2 later does not change the association.

## Family rules

Match the complete model family name. Never resolve a model by a partial name, display label, or list position. In particular, the two transformer rules must remain distinct. Limit detail choices to loaded Detail Items with the literal prefix `FFE_SLD_`.

| Model family | Detail family |
| --- | --- |
| `FFE_Transformer_Universal Single Phase` | `FFE_SLD_TRANSFORMER_1P` |
| `FFE_Transformer_Universal` | `FFE_SLD_TRANSFORMER_3P` |
| `FFE_Panelboard_Universal` | `FFE_SLD_PANELBOARD` |
| `FFE_ATS_Universal` | `FFE_SLD_ATS` |
| `FFE_Distribution SB_Universal` | `FFE_SLD_SWB_NEW` and `FFE_SLD_SWB_INFO` |
| `FFE_EE_VFD` | `FFE_SLD_VFD` |
| `FFE_Disconnect Switches` | `FFE_SLD_DISCONNECT` |

### Equipment phase defaults

**Model Equipment** selects a type for each instance from its model phases. The preview, type picker and placement use the same selection. New and New Construction are equivalent. Phase and type names are matched without regard to case.

| Phase Created | Phase Demolished | Detail type |
| --- | --- | --- |
| New | Any | `NORM` |
| Existing | New | `DEMO` |
| Existing | Unset or another phase | `EXIST` |

Each switchboard component resolves its type separately. A family with one generic type, such as an information block, uses that type. If the expected variant is missing, select a substitute before placing. For unrecognized creation phases, the picker starts with the first available type in the drafting list order.

Manual selections, including `EM`, apply to that individual equipment item and component while the browser stays open. A change in phase classification resets the default on refresh. Drafting Symbols, existing placements and the batch generator retain their own type choices.

## Browser behavior

- In **Model Equipment**, click a heading to collapse or expand its group. The number at the right counts matching equipment. The browser remembers collapsed groups across searches, tab changes and refreshes in the current project. Each entry shows the equipment name, detail preview when available, model type, distribution system and mains when present. Use the model ID to distinguish duplicate names.
- Show placement status for the active view. Offer **Unplaced** and **All** filters. Selecting a placed row can locate the existing symbol. Allow placement in a different diagram and require an explicit choice to repeat equipment in the same view.
- Show the exact missing family name or unsupported placement type on affected rows. Keep other rows usable. Refresh after placement and when changing projects or views. Include a manual refresh for loaded families and model edits.
- **Drafting Symbols** shows one row per loaded `FFE_SLD_` family, including all eight mapped families. Only loaded types appear. The buttons show NORM, EXIST, EM and DEMO first when present, followed by other types in alphabetical order. The highlighted type controls the preview and placement. Each family remembers its own choice while the browser stays open in the same project.
- You can browse drafting symbols in any project view and place them in a drafting view. Equipment filters and link status stay on **Model Equipment**. Placing a drafting symbol creates just the selected type, including either switchboard component individually. These placements have no equipment association or separate note and are skipped by Sync.

## Custom previews

Place PNGs in `SLDBrowser.pushbutton/support/previews` and click **Refresh**. Both tabs show the preview for the currently selected type. Hover over its thumbnail for a larger view.

The browser first looks for a type-specific image such as `FFE_SLD_ATS__NORM.png`, then a family image such as `FFE_SLD_ATS.png`. Matching ignores capitalization. Missing or unreadable images fall back to the next available preview, then Revit's thumbnail and finally the placeholder. Preview files do not create or load Revit types.

## Switchboard placement

A single switchboard entry represents one model instance. One insertion point places both `FFE_SLD_SWB_NEW` and `FFE_SLD_SWB_INFO`. Both details carry the same model ID and each carries its own detail ID. INFO starts to the right of NEW, aligned to the top of its bounding box with a 1/8-inch gap on paper. Both symbols remain independently movable. If either type is missing or either creation fails, neither symbol is placed.

Record a shared placement identifier and distinct roles on the two details so Sync can distinguish repeated placements of the same switchboard. Show **Incomplete** if one member is deleted. Selecting either member for Sync refreshes both members of that placement once. Report missing partners or copied, ambiguous pairs without changing unrelated details.

## Placement and association

1. Drag an entry into a drafting view or double-click it. Use a modeless WPF window with a [Revit drop handler](https://help.autodesk.com/cloudhelp/2026/ENU/Revit-API-MainReference/files/html/205f588e-23a2-e41d-b141-b575fccff2e8.htm) for drag and drop and an external event for double-click. Both paths run the same placement logic.
2. Check the active document, view, equipment instance and selected detail type again. Reject stale requests after a document change. Start with point-based, view-based detail families. Verify the actual placement type of each supplied family before development.
3. Prompt for the insertion point with [PickPoint](https://help.autodesk.com/cloudhelp/2026/ENU/Revit-API-MainReference/files/html/e35b0233-64b5-d0c0-713a-292f62942769.htm). Collect all required points before opening a transaction. Esc leaves the drawing unchanged. Prototype this interaction in drafting views first, including snapping and cancellation. A live moving symbol preview is outside this initial proposal.
4. Create each [detail instance in the target view](https://help.autodesk.com/cloudhelp/2026/ENU/Revit-API-MainReference/files/html/7499013d-e0d1-df16-92d0-ceefe7cf5c2a.htm). For linked placements, write each detail's own 64-bit ID to `ElementId` and the source equipment ID to `ElementId_Associated Model Element`. Reuse `FFE-pyRevit.extension/lib/ffe_electrical_equipment.py`. For the browser, treat a failed required association as a failed placement. The current helper reports warnings, so check its results explicitly.
5. Commit the complete placement as one Undo operation. Rebuild placement status from actual detail instances and their model links, including those created by the existing generator. Flag stale or conflicting links for review.

## Family labels and Sync

The browser creates **no TextNote**. Values appear through labels built into the detail families. Store a versioned browser marker on each placed detail using a separate Extensible Storage schema. Include placement kind, role, placement identifier and the source equipment reference for linked items. Preserve the existing reciprocal symbol and note schema for older drawings.

| Selection in Elec Equip Sync | Action |
| --- | --- |
| Browser equipment symbol | Validate the model reference and family mapping, then refresh the mapped instance parameters in place. |
| Browser switchboard member | Resolve the pair, validate both associations and update the four labels on `FFE_SLD_SWB_INFO` once. |
| Browser drafting symbol | Skip without looking for a model element or note. |
| Existing ESL symbol | Retain the current linked-note and legacy-note behavior. |

### Confirmed detail parameters

Use the same destination list for placement and **Elec Equip Sync**. The two ID parameters apply separately to every linked detail.

| Detail family | Label parameters |
| --- | --- |
| `FFE_SLD_PANELBOARD` | `PANEL_NAME`, `VOLTAGE`, `WIRE_TYPE`, `TRIP_RATING`, `BREAKER`, `KAIC`, `KISC` |
| `FFE_SLD_SWB_INFO` | `SWB_NAME`, `AMP_RATING`, `VOLTAGE`, `WIRE_TYPE` |
| `FFE_SLD_TRANSFORMER_1P` | `PRIMARY_VOLTAGE`, `KVA`, `SECONDARY_VOLTAGE` |
| `FFE_SLD_TRANSFORMER_3P` | `PRIMARY_VOLTAGE`, `KVA`, `SECONDARY_VOLTAGE` |

Treat `FFE_SLD_SWB_NEW`, `FFE_SLD_ATS`, `FFE_SLD_VFD` and `FFE_SLD_DISCONNECT` as linked symbols with no label writes. Sync still validates their equipment associations. Selecting NEW also refreshes its paired INFO.

### Confirmed model sources

Initial placement and **Elec Equip Sync** both read the model parameter and write the corresponding detail parameter. The transformer rows apply to both `FFE_SLD_TRANSFORMER_1P` and `FFE_SLD_TRANSFORMER_3P`.

| Detail family | Detail parameter | Model parameter |
| --- | --- | --- |
| Panelboard | `TRIP_RATING` | `MCB Rating` |
| Panelboard | `BREAKER` | `Mains Type` |
| Panelboard | `KAIC` | `Short Circuit Rating Comments` |
| Panelboard | `KISC` | `KISC` |
| Both transformers | `PRIMARY_VOLTAGE` | `Primary Voltage` |
| Both transformers | `SECONDARY_VOLTAGE` | `Secondary Distribution System` |
| Both transformers | `KVA` | `Transformer KVA` |

### Voltage and wire labels

Use these formats for both placement and **Elec Equip Sync**. Format only the detail labels. Leave the model's distribution system name unchanged.

| Example distribution system | `VOLTAGE` or `SECONDARY_VOLTAGE` | `WIRE_TYPE` |
| --- | --- | --- |
| `480Y/277V, 3PH, 4W` | `480/277V` | `3Φ-4W` |
| `208Y/120V, 3PH, 4W` | `208/120V` | `3Φ-4W` |

- For panelboards and switchboard INFO, write the voltage and wire type separately. For both transformers, extract only the voltage from `Secondary Distribution System` for `SECONDARY_VOLTAGE`. Leave `PRIMARY_VOLTAGE` formatting unchanged.
- Remove the `Y` immediately before the voltage slash. When a distribution system uses a name like `120/208 Wye`, read its line-to-line and line-to-ground voltages in that order to produce `208/120V`. Use the same values for custom system names without a voltage label.
- Use the actual phase and wire counts for `WIRE_TYPE`, with uppercase Greek phi (`Φ`), a hyphen and uppercase `W`, without spaces. If either count is unavailable, preserve the existing wire label and report the missing data.

### Model defaults to verify with FFE content

The browser uses the following defaults from the existing [equipment helper](FFE-pyRevit.extension/lib/ffe_electrical_equipment.py). Verify them against representative FFE families. [SLD rules](FFE-pyRevit.extension/lib/ffe_sld_rules.py) defines the family and label mappings. [Placement and Sync](FFE-pyRevit.extension/lib/ffe_sld.py) resolves source data and writes detail values.

| Destination | Model input to confirm |
| --- | --- |
| `PANEL_NAME`, `SWB_NAME` | Check Panel Name (`RBS_ELEC_PANEL_NAME`) on each model family. Keep browser display-name fallbacks separate from label values. |
| `VOLTAGE`, `WIRE_TYPE` | Distribution System name and voltage definitions for voltage. ElectricalPhase and NumWires on the referenced system for wire type, with a fallback to explicit phase and wire counts in the name. |
| `AMP_RATING` | Check whether switchboard mains (`RBS_ELEC_MAINS`) is the intended rating. |

For each confirmed source, record whether it lives on the model instance or type. Check that the destination is a writable instance parameter and verify its storage type, units and formatting. If a source is missing or ambiguous, preserve the current label and report the affected equipment and field. Leave manual fields, detail type parameters, positions and rotations untouched.

## Acceptance checks

1. **Verify the content.** Inspect a representative project for model categories, loaded detail types, insertion origins and writable ID fields. The browser matches host model families by exact name across model categories, including VFDs and disconnects. The original batch generator continues to collect Electrical Equipment.
2. **Prove one linked placement.** Use two identical panelboard types with different equipment IDs. Drop the second panel into an existing drafting view. Check the IDs, cancel a second attempt, undo and redo, then rename the model panel and run Sync. Confirm the detail label changes without creating a text note and that the first panel and existing drawings are untouched.
3. **Complete the browser.** Test all seven rules, multiple types, unavailable families, duplicate labels, project changes, deleted equipment and an already placed item. Cache previews by document and detail type.
4. **Check label transfer and pairing.** Verify the seven panelboard fields, four INFO fields and three fields on each transformer during placement and Sync. Use distinct values for `Short Circuit Rating Comments` and `KISC`, and for primary and secondary voltages on each transformer. Move INFO, sync from NEW and check both associations, labels and positions. Check cancellation, failure of the second symbol and deletion of one member. Verify that linked symbols without labels retain their IDs and unlinked drafting symbols remain untouched.
5. **Check compatibility.** Exercise the existing batch generator and Sync on older drawings in Revit 2025 and 2026. The automated [Revit smoke test](tests/revit/electrical_one_line_smoke.py) uses renamed Snowdon sample families and temporary instance bindings. It closes the background model without saving.

Automatic feeder routing, circuit tracing, external family loading and rearrangement of existing diagrams are outside the proposed first release.
