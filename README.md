# faniry-robot

OA Robot command collection with Faniry's LAMBDAs and VBA macros.

## Install

1. In Excel, open the OA Robot palette (`Ctrl+Shift+O`).
2. Type `+@` and add this file as a synchable GitHub command collection: `https://github.com/Faniry14/faniry-robot/blob/main/FaniryBot.xlsm` (the link to the file, not to the repository).
3. Open the case workbook and run **Import My Lambdas** (`FIL`).

### Other OA Robot collections (setup codes)

In the OA Robot palette, type `+`, run **Enter Setup Code** and type the code (an activated OA Robot license is required). Codes from the *Getting Started With OA Robot* workbook:

| Collection | Setup code | What it does |
|---|---|---|
| Lambda Robot (Advanced) | `NR42EW` | Create, edit and audit LAMBDAs (Generate Lambda Statement `gl`, Save Lambda `sl`…) |
| Array Robot Volume 1 | `CK71QS` | Reshape, unpivot, deduplicate and aggregate arrays |
| Text Robot Volume 1 | `FC27VT` | Format and clean text |
| Format Robot Volume 1 | `VA78CV` | Number, text and fill formatting |
| Getting Started | `PX89RJ` | Introductory collection (optional) |

To update any collection: type `@`, right-click it and choose **Update To Latest Version**.

## Editing

Keep your working copy under a different name (for example `Lambda.xlsm`): OA Robot keeps `FaniryBot.xlsm` open in the background, and Excel cannot open two workbooks with the same name. To publish a new version, copy your working file over `FaniryBot.xlsm` in File Explorer (not with Save As), then commit and push.

## Commands

| Code | Command | What it does |
|---|---|---|
| `FIL` | Import My Lambdas | Copies all LAMBDAs of this collection into the active workbook. Same-named lambdas are updated; names the case already uses for something else are left alone. |
| `FNQ` | Next Level Sheet | From a level sheet, creates the empty sheet of the next level (L3 → L4). |
| `FPM` | Play Model | Builds a match model from I7: assumptions (players, levels, null point label, minimum to win and required lead per level), points table, LET calculations per level, Match winner column and result, summary tables (overwrites the cells it needs). |
| `FLS` | Create Level Sheet | Asks the level number (e.g. 3) and creates its LN sheet right after the Case / Cas sheet (Example3 or Exemple3): linked headers, example check in D3, answer cell C6 in green, games from B7, no gridlines, frozen panes, instructions picture (image_LN) in H28, zoom 60%. |
| `FDT` | Data Table VBA Simulation | On a level sheet, put the cursor on your final answer cell and run: C6 is linked to it, every game is calculated (B3 → C6) and the results C7:C.. are selected, ready to copy. |
| `FCC` | Turn Selected Cells Into Color Code | Writes each selected cell's fill color code into the cell. |
| `FRC` | Replace Based On Color | With two areas selected, fills area 1 with the values of area 2 that share the same color. |
| `FRGB` | RGB Color | Writes the RGB code of each selected cell's fill. |
| `FHEX` | RGB Color In Hex | Writes the hex code of each selected cell's fill. |
| `FXC` | XLookup Color | Looks up values by fill color between two ranges (fast version; select both areas with Ctrl to skip the prompts). |
| `FPC` | Paste Value With Similar Background Color | Copy a legend (values + fill colors), then run it: every cell of the sheet with the same fill color gets that value (fast: color blocks, grouped writes, unchanged cells skipped). |
| `FUC` | Unique Colors RGB Hex | Lists the unique fill colors of a range with RGB, hex and count. |
| `FBAT` | Bataille | Adds a « Bataille » sheet to the active workbook: team A vs team B battle (Name, HP, Attack, who strikes first) pre-filled with sample data, 40-duel log written with readable LET formulas, and result. |
| `FDOC` | Lambda Doc | Copies the « Lambda Docs » sheet (Name / Category / Description of the lambdas) into the active workbook. |
| `FDUP` | Duplicate sheet to next level | Duplicates a level sheet with your model as the next level (L5 → L6): level read from the sheet name (else the games numbers), new example, linked headers and games from Case; the new sheet goes right after Case and the old one moves to the end; all pictures of the copy are replaced by the instructions picture (image_LN) in H28; zoom 60%. No duplicate LAMBDA names. |

## LAMBDAs (243)

`_addresses`, `_cardnum`, `_countOcc`, `_distfrom`, `_MostOf`, `_neighborOp`, `_next`, `_pip`, `_PNext`, `_Pprev`, `_prev`, `_xscan`, `Ad_To_Contents`, `Add_to_RC_ref`, `Add2Kyear`, `Addres`, `AddressOfCells`, `AddressOfRectangle`, `adrsFromRC_helper`, `ALevel`, `Alphabet`, `array_transform_helper`, `ArrayShift`, `ArrLookup`, `ARROW_FIELD.FOLLOW`, `Arrow_to_RC_ref`, `Arrows`, `Arwscomb`, `Bcol`, `Best_Path`, `Between`, `BiCol`, `Biggest`, `BigMath`, `BiRow`, `BlockOutMap`, `Bmap`, `BoardGameMove`, `Bround`, `Brow`, `BscanC`, `BscanR`, `BscanT`, `ByAll`, `ByRectangle`, `Candy_Crush`, `CardDetails`, `Cartesian_Product`, `Case_Lookup`, `CaseQuestions`, `ChessMoves`, `ChessNext`, `ChessPiece`, `Cipher`, `Closest_RC_ref`, `ClosestOnMap`, `ClosestOnMapPro`, `cm_to_inches`, `Col_Letter`, `Coll_lab`, `ColNum`, `Combinations`, `Consecutive`, `Consecutives`, `Contain`, `Content_to_add`, `ContentOnMap`, `ConversionTable`, `Count_Word`, `CountOcc`, `CurrentRegion`, `Cyclic_Gap`, `Dart`, `Devise_conversion`, `Diag_to_Row`, `Dice`, `DICE.ROLL`, `DICE.WAYS_TO_ROLL`, `Dir_To_End`, `direction_list_helper`, `direction_step_helper`, `Dist`, `Distance`, `distance_cells_helper`, `Div`, `Exists`, `Extract_emojis`, `ExtractWords`, `Fall`, `Find_In_Map`, `FindMatches`, `Flat_Map`, `Flatten`, `Flip_letters`, `FlipHV`, `FordFulkerson`, `French`, `Gby`, `GRAPH.ADJACENCY_MATRIX`, `GRAPH.MEASURE`, `GRID.CHEAPEST_COST`, `grid_find_helper`, `grid_index_helper`, `grid_mark_cells_helper`, `grid_shortest_steps_helper`, `HEXA_to_RGB`, `Hungarian`, `Idirecrt`, `inches_to_cm`, `Is_palindromic`, `ISBETWEEN`, `isin_helper`, `IsMultiple`, `ISPRIME`, `IsPrimeBetween`, `ISSIMILAR`, `ITERATE`, `kmh_to_ms`, `Kth_Value`, `LeagueStat`, `Level_Lookup`, `LevenshteinDist`, `Line_in_map`, `LINE_OF_SIGHT`, `LIST.COMBIN`, `LIST.PERMUTATIONA`, `Longaddition`, `Map_dijkstra`, `map_to_RC_ref`, `MapBlocker`, `MapGroup`, `MapRC`, `MapV`, `Mark_Map`, `Max_Lookup`, `Maze`, `Maze_old`, `Min_lookup`, `MinCoins`, `MinDisFrom`, `Money`, `Month_Trad`, `MostOf`, `Mov`, `MOVE.SLIDE`, `Move_On_Map_Array`, `move_parse_steps_helper`, `MoveOnMap`, `ms_to_kmh`, `Mulg`, `Multiset_Combinations`, `N_of_kind`, `Neighbor`, `NetWorkHours`, `NT.BigMod`, `NT.Collatz`, `NT.CountWithDigit`, `NT.Digits`, `NT.Divisors`, `NT.Fib`, `NT.FirstPal`, `NT.InSeries`, `NT.MissingDigit`, `NT.MostDivisors`, `NT.Prime`, `NT.SameDiv`, `NT.Sk`, `NT.SumMultiples`, `Offset_Plus`, `Origami`, `packCol_helper`, `Palindrome`, `Pascal_Triangle`, `PATH.REBUILD`, `Percom`, `PIPE.CONNECTIONS`, `Plus`, `PokerHand`, `POWERLIFT`, `Prev`, `Primes`, `PriorityMovement`, `RC_Ref_Convert`, `RC_ref_to_Add`, `Rectangle_Possible_to_row`, `RegexFromExample`, `RemoveChar`, `RemoveCharacters`, `Repeat_array`, `Repeat_Elements`, `Replace_Block`, `ResolveBoard`, `Reverse`, `reverse_array_2D`, `RGB_to_HEX`, `Rlookup`, `RoCo`, `Rotate90`, `RotateC`, `Row_lab`, `RowNum`, `runMask_helper`, `running_helper`, `RwClNm`, `Scan_RC`, `sequence_expand_range`, `SHAPE.AT_CELL`, `sheet_content`, `Sheet_name`, `Shift_text`, `ShiftText`, `ShortPath`, `SIMILARITY`, `Snake`, `SnakeG`, `solveBoard_helper`, `SpellNo`, `Spiral`, `Split_add`, `SplitCards`, `SplitText`, `Sudoku`, `Suite_card`, `SwapOnMap`, `Take_diagonals`, `Take_Text`, `TEXTBETWEEN`, `TextPT`, `TimerN`, `Tlookup`, `To_ref`, `TopCombos`, `Tslate`, `UnitCombine`, `UnitSepG`, `Unpivot`, `value_at_helper`, `VStacks`, `Week_Day_Trad`, `WeekMonth`, `winEq_helper`, `WordMaker`, `WordValue`

## Credits

Some lambdas are adapted from the Excel community (Excel Robot, MEWC competitors and others), and some were written with the help of Claude (Anthropic).
