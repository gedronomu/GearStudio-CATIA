# Gear Studio 3 for CATIA V5

Design an external spur gear pair at a fixed center distance, check a known pair, or calculate a cylindrical ZA worm drive. The spur generator builds two CATParts and a CATProduct with parallel axes and an initial tooth-to-space alignment.

## Run the macro

1. Download **GearStudio3.catvba** to a writable folder on Windows. The library includes the form and engine. Review the source and follow your usual macro security policy.
2. In CATIA V5 with VBA installed, press **Alt+F8**. Choose **Macro libraries > VBA projects > Add existing library** and select the file.
3. Choose the GearStudio3 library and run **GearStudioEngine**. Its entry point is **CATMain**. In the VBA editor you can also press F5 inside CATMain.
4. Start with **Calculate**. Select a row and inspect the report and preview. Drag the slider through one tooth pitch. Recalculate after edits. Decimal points and decimal commas work without thousands separators.
5. Choose **Sampled involute teeth** or **Envelope layout**, then **Generate CAD**. Save both new parts and the product together to preserve the external links. The envelope uses outside diameters, so its cylinders overlap intentionally.
6. **Export files** creates a timestamped folder with a calculation report and, for spur pairs, two closed DXF profiles centered at the origin. Select millimeters on import. DXFs always use the detailed profile. The report in this repository is converted to UTF-8 for viewing.

## Workflows

- **Spur design** ranks up to five feasible pairs by absolute ratio error. Enter 0 for module to search the built-in size list. Asterisks mark deviations requiring explicit acceptance before generation or export.
- **Pair check** solves center distance from tooth counts and module, infers module from centers, or converts diametral pitch. Choose torque, power or geometry only.
- **Worm drive** calculates lead, efficiency in each direction, forces and a steady-state thermal estimate. Set UA to zero to skip thermal estimates. This tab generates a report only.

## Changes in version 3

- Reports the active path, peak sliding speed, normal force, tangential load per millimeter of overlap and rim thickness.
- Finds hunting tooth pairs, distinct mating teeth and the interval before the same pair meets again.
- Flags insufficient thermal margin under the chosen worm friction model and calculates required heat rejection per kelvin.
- Validates outline edge count, minimum length and angular order before generating detailed parts or exporting DXFs.
- Adds contact ratio, base diameter, bore, face width and edge count to CATPart parameters. These are recorded values. Regenerate to change geometry.
- Adds DXF and text export, decimal comma support and a built-in VBA test suite.

## Worked example

The two DXFs and [calculation report](Calculation.txt) come from the default 20/40 pair, module 2 mm, pressure angle 20 degrees, backlash 0.08 mm, width 20 mm, torque 30 N m and speed 1200 rpm.

| Result | Value |
| --- | ---: |
| Center distance | 60 mm |
| Transverse contact ratio | 1.6352 |
| Tangential force | 1500 N |
| Normal force | 1596.27 N |
| Mesh frequency | 400 Hz |
| Same tooth pair repeats | 0.1 s |
| Peak sliding speed | 0.9535 m/s |

For each gear, pitch radius r = mz/2, base radius b = r cos(a) and tip radius R = r + m. The path from pitch point to the tip along the line of action is sqrt(R^2 - b^2) - r sin(a). Divide the sum of those two distances by pi m cos(a) for contact ratio. Peak sliding speed uses the longer distance times the sum of absolute angular speeds. Repeat time is lcm(z1,z2) divided by mesh frequency. Normal force is tangential force divided by cos(a).

## Rebuild and verify

To rebuild from source, create a fresh CATVBA library, insert a blank **UserForm1** in the VBA editor, press F7 and replace its code with [UserForm1.txt](UserForm1.txt). Import [GearStudioEngine.bas](GearStudioEngine.bas) using File > Import File. Compile and save. The form creates its own controls at runtime.

Run **GearStudioSelfTest** from the VBA editor. On CATIA V5R21 it passed the outline checks for 18 through 120 teeth at 20 degrees and the reference checks for loads, reverse drive, search ranking, contact ratio, tooth repetition, undercut rejection and worm efficiency. The default detailed pair generated two CATParts and an updated CATProduct. The export routine produced [440 vertices](Gear1_mm.dxf) and [960 vertices](Gear2_mm.dxf). Both example profiles were checked for closure flags, rotational repetition, bore, root and tip dimensions.

## Engineering limits

Use for preliminary layout and calculations. Full-depth, unshifted external spur teeth use straight segments with a 0.02 mm sampling target, simplified radial transitions and no generated cutter fillets. The detailed profile is limited to 3500 edges per gear and rejects edges below 0.001 mm. The assembled parts have initial placement only. No motion constraints, interference sweep, stress rating, tolerance stack or manufacturing validation are included. Worm efficiency assumes constant effective friction. Thermal estimates omit bearing and churning losses. A predicted blocked reverse drive cannot establish braking capacity.
