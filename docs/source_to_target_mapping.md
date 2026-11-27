# Source to target mapping

The supplied 2021 Apuseni and Buteasa instrument contains two Word tables. The mammal table has merged headings for coordinates and paw dimensions, with separate N/E and length/width cells. A single asterisk marks mandatory input. Two asterisks mark optional information recorded when clearly identifiable. The second instrument presents 12 camera slots and 10 printed inspection slots. The application models each inspection as a row and stores each species or disturbance as a child row.

| Instrument and source field | Target fields | Requirement |
|---|---|---|
| Mammal header, COD PLOT, ZONA GENERALA, DATA, COD GPS, OBSERVATORI | Survey sessions: plot code, area, survey date, GPS device, observers | Mandatory in source |
| Mammal header, CONDITII CLIMATICE | Five independent weather flags, duration and days/hours unit, snow depth in cm | Optional in source. Unit paired with duration |
| Mammal summary, PLOT, DATA, SPECIALIST | Reuses session plot and date. Stores specialist in session | Mandatory in source |
| Mammal summary, TOTAL EXEMPLARE and Alte specii | Separate manually assessed totals for seven named species and other species notes | Manual assessment on printable summary. A completed summary requires an assessment of named species. |
| Mammal table, Specia, Indice de prezenta, Punct GPS, COORDONATE GPS, Habitat, Nr. total exemp., Substrat indice prezență | Species, presence, GPS point and N/E, habitat, total individuals, substrate | Mandatory in source. Coordinate format is a system field |
| Mammal table, Sex.Varsta/Nr., Vechime urmă/semn, Urma laba anterioara, Urma laba posterioara, Observatii | Sex/age code and count, track age, front and hind lengths and widths, notes | Optional in source. Measurements use 0.5 cm increments |
| Mammal form, OBSERVATII | Session notes | Optional |
| Camera header, CAMERA Nr., Locatia, Echipa, Alte date | Number, location, monitoring team, notes | Original headings carry no mandatory marks |
| Camera table, Cod Foto Trap, Cod plot, Localizare GPS, Data instalarii, Perioada monitorizare | Camera code, plot, location pair, install date, original-style period text and optional explicit start/end dates | Required identity/date fields are system rules. Coordinate format and CRS capture are system extensions |
| Camera table, Data verificarii, Prezență specii/presiuni amenințări | Inspection date, monitoring results and notes, team, species and disturbance children | Date and deployment relationship are system rules |
| Camera example, 2UA; 1 CL, 2 CC | Three child rows with independent codes and counts | Count and species required by the application for each child row |

## Methodological notes

The source gives N and E without a CRS. Decimal degrees use latitude and longitude bounds. Projected pairs require a CRS label and use numeric coordinates without geographic bounds. The option `Unspecified` preserves N/E as entered when the instrument does not establish the format. The source describes habitat as “100 m² (100 m stânga şi dreapta)” around the GPS point. Review the area and distance interpretation with the instrument owner before operational collection. The reference table retains the >30 and <30 year mixed forest thresholds, the <2 m regeneration phrase, and source spelling where it carries provenance. Source camera cell PNA07 reads `I PNA 07`; the internal code removes the extra prefix and spacing.

The source has no named people, filled GPS coordinates or completed sightings in its visible text and tables. It identifies protected areas and describes the original monitoring protocol. Keep the original form private pending permission. The synthetic demonstration uses fictional plot codes, generic observer roles and fictional projected coordinates.
