# geoXL — student distribution

- [geoXL: install / update a workbook and function reference](https://jpbardet.github.io/geoXL/) (geotechnical engineering course)
- [geolabXL: the laboratory library](https://jpbardet.github.io/geolabXL/) (soil mechanics laboratory)

Use the updater to import the published LAMBDA library into a new copy of your
workbook. Save and close the original first. No add-in or macro installation is
required to update. Files are processed in your browser and are not uploaded.
Open the updated copy in Excel to calculate and check results.

The help describes arguments, returned values and existing usage notes. Theory,
references and validated worked examples will be expanded in later releases.
The textbook explains the teaching workbooks.

The updater reads `docs/library/current.json` and verifies the version and
SHA256 of its published library snapshot. It does not fetch the development
Gist. Current published version: 0.54 (2026-12-06); earlier snapshots are kept under `docs/library/releases/`, and a frozen copy of each release page under `docs/releases/`. Native Excel
numerical and iterative-tool release validation remains pending.

Development tools, candidate testing and future release approval are maintained
separately. Historical JavaScript add-in files may remain in this repository for
later archiving; they are not required by the LAMBDA student updater.


Version 0.16 promotes the tested lateral-pile V2 integration under the original
function names. The updater migrates temporary _v2 names and preserves earlier
library snapshots. Independent analytical and browser checks passed; native
Excel numerical and iterative-tool validation remains pending.

Version 0.17 adds nine seepage_ functions for head interpolation, gradients, stream functions, contours/flow lines and segment profiles/statistics. Original formulas are preserved. The reference documents rectangular-grid, bottom-boundary and contour-plotting assumptions.

Version 0.22 revises bearing capacity: `bearing_capacity` takes `author` first and handles vertical, centred or eccentric loads; `bearing_capacity_inclined` handles inclined loads (Meyerhof, Hansen, Vesic, EC7 2004/2025).

Version 0.23 removes `bearing_inclinationFactors`; `bearing_capacity_inclined(..., out = 2)` returns the inclination factors. Workbooks that still call the old function keep their existing copy.

Version 0.24 adds nine mse_ functions for mechanically stabilized earth walls: earth pressure coefficient Kr (Rankine, AASHTO/FHWA simplified, coherent gravity), active zone (Rankine or bilinear), pullout factor F*, internal and external stability tables for ASD or LRFD, chart data, and a result reader. No existing function changed.

Version 0.25 adds 13 soil-laboratory functions and the separate laboratory page geolabXL 0.1. No existing function changed.

Version 0.54 removes bearing_capacity_from, bearing_capacity_inclined_from, bearing_capacity_input and bearing_capacity_inclined_input, used only in two examples of Bearing_2024 (Example A and Example B now call bearing_capacity and bearing_capacity_inclined directly, with the same results). soil_vertical_stress becomes the one level-ground function {σv, u, σv′} from the soil block; soil_vertical_total_stress and soil_total_stress_profile are removed, and vertical_effective_stress reads column 3 of soil_vertical_stress (Retaining_walls2026b Ex2 detail uses one soil_vertical_stress call for σv, u and σv′; same results). sheetpile_cantilever_design and sheetpile_cantilever_design_input are removed: no workbook calls them any more.

Version 0.53 gives every input block one method: each `_input` function holds its table (key, description, SI unit, US unit, default) and returns the labels for the sheet, or the keys, units, descriptions, defaults or the whole table; `field_value(block, fields, key)` reads any block by key. The soil block keys live in `soil_layers_input` (`soil_fields` removed; `soil_field` is a shortcut to `field_value`). The MSE tables move into their `_input` functions. `sheetpile_pressure_profile` uses `stress_profile` and the standard soil block. 67 user functions get explicit argument names (the short notation is kept inside the formulas). Same results in every course workbook. geolabXL 0.26 is rebuilt from it.

Version 0.52 is rebuilt from the functions the course workbooks use (352). Piles are organised in steps: unit shaft friction by author (pile_shaft_alpha_Reese, pile_shaft_alpha_Terzaghi, pile_shaft_beta_Fellenius, pile_shaft_beta_Burland, pile_shaft_beta_Meyerhof, pile_shaft_beta_Reese), the shaft capacity pile_shaft_capacity(depths, shaft_frictions, perimeter, top_depth, bottom_depth), tip factors and tip pressures by author (pile_tip_Fellenius_factor/pile_tip_Fellenius, pile_tip_Meyerhof_factor/pile_tip_Meyerhof, pile_tip_Vesic_factor/pile_tip_Vesic); the total is the sum of shaft and tip. pile_capacity_alpha, pile_capacity_Fellenius, pile_shaft_alpha, pile_shaft_alpha_factor and pile_shaft_Fellenius_factor are removed (workbooks that call them keep their copy). The tip factors return {Nc, Nq} in a row; pile_shaft_lambda takes three columns (depths, undrained_strengths, effective_stresses). New soil block: soil_fields, soil_layers_input, soil_layers_block, soil_field, props_at_depth, profile_nodes, and stress_profile(depth, soil_block, state, ...) with states rest, active, passive, and alpha or beta for the shaft friction (soil_fields gains α and β); vertical_effective_stress takes an optional water unit weight. Degrees only: sind, cosd, tand, asind, atand. The bearing, MSE and sheet-pile functions take the versions of their course workbooks (some arguments changed); the walls, Coulomb wedge and plotting functions of the retaining-wall workbooks are added. bearing_shapeFactors, bearing_depthFactors, pressure_forceMoment, shearMoment and SPT_depthCorrection become bearing_shape_factors, bearing_depth_factors, pressure_force_moment, shear_moment and SPT_correction_depth (the updater rewrites the calls). 27 functions that no workbook uses are left out. geolabXL 0.25 is rebuilt from it (atand and asind added). Native Excel validation remains pending.

Version 0.51 adds pile_shaft_Fellenius_factor(friction_angle, soil_type) and pile_tip_Fellenius_factor(friction_angle, soil_type), the Fellenius (2014) shaft coefficient β and toe coefficient Nt for clay, silt, sand and gravel; pile_capacity_Fellenius now calls them (same results for those four soil names; an unknown soil type still contributes 0). New layer_value(depths, layer_tops, layer_values) returns the value (name or number) of the layer whose top is at or above each depth. total_stress_profile becomes soil_total_stress_profile (the updater rewrites workbook calls), and the geostatic functions take explicit argument names (depths, elevations, water_table_depth, water_unit_weight); results are unchanged.

Version 0.50 adds gravity([units]), the one value of g used by the library (9.81 m/s², "cm" 981 cm/s², "ft" 32.2 ft/s²); unit_weight_water takes the same optional units ("ft" gives 62.4 lb/ft³). step_profile(x_values, y_values, [step_position]) replaces stepProfile, SPT_stepProfile, PMT_staircase (step_position 0.5, the default) and Step_table (step_position 1, without its stray first row); the updater rewrites the old calls, adding the 1 to Step_table calls. polygon_centroidArea is retired in favour of polygon_area_centroid, and polygon_weightMoment becomes polygon_weight_moment. In the function reference, the laboratory functions are listed under Soil laboratory tests. geolabXL 0.24 is rebuilt from it.

Version 0.49 tidies the pile functions: PMT_shaftFriction becomes pile_shaft_PMT; the α and λ coefficients pile_sidefriction_alpha and pile_sidefriction_lambda become pile_shaft_alpha_factor and pile_shaft_lambda_factor (pile_shaft_alpha and pile_shaft_lambda remain the shaft capacities); the lateral pile functions become lateral_pile_capacity, lateral_pile_reaction, lateral_pile_profile and lateral_pile_soil_resistance; pile_capacity_CPT_Schmertman is spelled pile_capacity_CPT_Schmertmann. The updater rewrites workbook formulas that call the old names. pile_tip_Vesic, pile_tip_Vesic_factor and pile_tip_Meyerhof_factor take a capital. The axial pile functions take explicit argument names (perimeter, tip_area, pile_length, atmospheric_pressure, ...); results are unchanged. water_pressure is listed under Geostatic stresses. geolabXL 0.23 is rebuilt from it.

Version 0.48 renames two stress functions so that every word is separated by an underscore: stress_ForceMoment becomes stress_force_moment and stress_Mohrcircle becomes stress_Mohr_circle (names of people keep their capital); Stress_Mohr is written stress_Mohr. The updater rewrites workbook formulas that call the old names. stress_force_moment and stress_Mohr_Coulomb take explicit argument names; results are unchanged. geolabXL 0.22 is rebuilt from it.

Version 0.47 continues the explicit argument names: the soil classification group (classify_ASTM, classify_CPT_LCPC, classify_PMT_LCPC: percent_passing_no4, cone_resistance, limit_pressure, soil_type, pile_type, ...) and the elastic_ functions (circle_radius, radial_distance, depth, poisson_ratio, strip_width, horizontal_offset, ...). classify_Plasticity is renamed classify_plasticity (Excel names ignore case, so existing formulas keep working) and tests its defaulted organic flag. Argument order is unchanged everywhere. geolabXL 0.21 is rebuilt from it.

Version 0.46 gives the bearing-capacity functions explicit argument names (for example friction_angle, cohesion, footing_width, footing_depth, depths, limit_pressures instead of phi, coh, B, D, z, pl); the order of the arguments is unchanged, so existing formulas keep working. Coulomb_forces now calls Coulomb_cohesiveforces with zero cohesion, and the two cantilever sheet-pile design functions share a new two-equation Newton solver, newton_solve2; results are unchanged. The pages have a back-to-top button. geolabXL 0.20 is the same laboratory library, rebuilt from geoXL 0.46.

Version 0.45 adds 40 functions from the course workbooks: stress_principal, stress_normal_shear, atan2d; the geostatic soil_* family (soil_property, soil_layers, soil_column, soil_vertical_stress_profile, soil_stress_profile), total_stress_profile, depth_doubled, depth_from_elevation; eight sheetpile_* functions and maximum_amplitude; reliability functions (block_*, hlrf_step, lognormal_*, beta_lognormal, phi_fit, phi_calibration); strain_element, strain_face_element, strain_vector_plot; stress_Mohr_Coulomb; min_by_row, max_by_row, average_between, map_rows, rectangle_points, wall_plot_data. The Mohr functions take the Stress2024 versions (orientations in (-90°, 90°]); stress_Mohrcircle takes optional number_of_points and upper_half. pile_sidefriction_lambda and pile_shaft_lambda use the power-law fit λ = 0.5768 L^-0.4017 (L in m); shaft capacities by the λ method change. lateralpile_reaction no longer returns #N/A when the capacity depths are 1×1 arrays. Repeated code now calls shared functions (unit_weight_water, integrate_trapezoid, Rankine_Ka, PMT_bearing, triaxial_table) with unchanged results. The updater now writes STDEV.S, STDEV.P, VAR.S, VAR.P and RANK.EQ with the prefix Excel needs (they returned #NAME? before). Checked in Excel for Mac on the 33 course workbooks: identical results except the changes listed here, Monte Carlo noise, and old cached errors that now compute.

Version 0.44 removes 21 functions that no course workbook calls and geolabXL does not use.

Version 0.43 reduces the Broms lateral-pile functions to three, for clay and sand: `lateralpile_capacity`, `lateralpile_reaction`, `lateralpile_profile` (helper `lateralpile_soil_resistance`); design by Goal Seek. `shear_moment_profile` replaces `pressure_shear_moment` and `pressure_shear_moment_anchor`. The twelve `lateralpile_Broms_…` functions and `lateralpile_integrate` are removed; workbooks that still call them keep their existing copy.

Version 0.28 (geolabXL 0.4) brings the laboratory functions to the masters used in *Experimental Soil Mechanics*, 2nd edition: 30 functions replaced (consolidation, seepage, classification, grain size, water properties, interpolate) and 66 added (compaction, consolidation ruler and creep, seepage blocks and profiles, permeability, triaxial, direct shear, error analysis, utilities). Argument help for the new functions is still to be written.

## Maintaining the two pages

There is one library and two separate student sites: geoXL (this repository, `docs/`, jpbardet.github.io/geoXL/) and geolabXL (repository `jpbardet/geolabXL`, `docs/`, jpbardet.github.io/geolabXL/). Both are built from this repository; `tools/build.py` writes the geolabXL site into a sibling checkout `../geolabXL` (or `GEOLABXL_DOCS`). Commit and push that repository separately.

| File | What it is |
|---|---|
| `library/geoXL.txt` | The master library. Every function is written here once. |
| `library/geolab.txt` | The names installed by the laboratory page. Functions they call are added automatically. |
| `documentation/function-help.txt` | Argument help, returns and method notes for both pages. |
| `documentation/geoxl-guide.html`, `geoxl-install-notes.html` | geoXL student guide and install-tab notices. |
| `documentation/geolab-guide.html` | geolabXL student guide. |
| `tools/build.py` | Builds both libraries, both pages and the frozen release copies (geoXL in `docs/`, geolabXL in `../geolabXL/docs/`). |
| `tools/updater-core.js`, `tools/page.js`, `tools/page.css` | The in-browser updater and page code shared by both pages. |
| `tests/updater/` | Runs the real updater in Chromium on folders of workbooks and checks the copies. |

To release:

1. Edit `library/geoXL.txt`: raise the version in its first line and in `version()`, and add a dated history line.
   If a function on the laboratory list (or one it calls) changed, also raise `version:` in `library/geolab.txt`.
2. Update the help text and the release notes in the guide(s).
3. Run `python3 tools/build.py`. It refuses to overwrite a published library snapshot.
4. Test: `TESTBED_DIRS='course=/path/to/course/workbooks' node tests/updater/run.js` then
   `python3 tests/updater/check.py` (see `tests/updater/run.js` for the laboratory page settings).
5. Commit and push `main`; GitHub Pages publishes `docs/`.

Each page stamps the workbooks it updates (`_GeoEXCEL_UpdateInfo` or `_GeoLabXL_UpdateInfo`). The geoXL page
refuses workbooks stamped only by geolabXL, so a laboratory workbook never receives the full library. The
laboratory page updates a geoXL workbook's laboratory functions and leaves the rest unchanged.
Example and laboratory workbooks are not kept in this repository; they are distributed through Canvas.
