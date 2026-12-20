# Electrical-Properties-Calculations-of-solids
Piezo, pyro and Ferroelectricity calculations for research of crystals.

## Pyroelectricity:
* Calculations are done using the periodic temperature change technique.
* You can choose between the formulas of either in plane or out of plane to extract the pyroelectric coefficient.
* In this calculations, thermal expansion is neglected.
* Both the calculate parameters, given parameters, and identifying information can be extracted to a table in excel, either in a new file or as an added row in an existing file that was made in the program before. The file can then be saved.

### known parameters:
*  The 3 dimensions of the crystals (given in any units but converted to cm for the calculations). Either w and l dimensions for the top phase area or the value of the area itself of the crystal can be given (at least one of them must be). The crystal's thickness would also be given as d (same direction as the laser ray and normal to the top phase area).
* heat capacity C_v (or C_p and the density of the crystal) given in any unit but converted to J/(K*(cm)^3)
* Amplification of the electrical current during measurements. Since the current is amplified in order to be seen in our system, we need to divide the values by the amplification order to extract the true values of the current.
* **possibly** the volt difference between active laser shoot equilibrium and no laser equilibrium (given in an excel file in any units of voltage but converted to Ampere to represent the current generated in the crystal).

### calculated parameters:
* F_D (laser flux) calculated using this formula given by a reference with a known pyroelectric constant: (-3.9731* w*l)+3.0403  . w and l will be input in units of (cm)^2 and the flux Will be calculated to be with the units W/((cm)^2)
* I (electrical current in Ampere) - Calculated from either the volt difference parameter or either from an excel with the current vector given in Ampere. Both lack the amplification correction when given. When calculated from an excel file, the average of the values at equilibrium reaction to the laser are calculated, as well as the average of the current values with no laser at equilibrium. the averages are then subtracted (average current while active laser minus average current with no active laser). If the current value is negative, it's absolute value will be used to calculate the pyroelectric coefficient. it's negativity or positivity will be mentioned in the final table created by the program.
* pyroelectric coefficient marked as alpha in units of C/(K*(cm)^2) . Calculated from either the in plane or the out of plane formulas. 

### identifying details of the crystals:
Although not a direct part of the calculations, these details would be possible to add (but not necessary) to help identifying the crystal.
* Phase direction (given as miller indices as known parameters)
* Whether the current generated is positive or negative (calculated by the program)

