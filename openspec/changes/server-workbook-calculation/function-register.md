# Worksheet identifier register

Use [the coverage contract](functions.md) for acceptance criteria and additional investigation cases. The definition column gives the ECMA-376 Part 1 subclause or identifies an extension for investigation. The last three columns are planning hints for tests and resource accounting. No row implies runtime support. Each implementation must prove its dependencies, result shape, volatility and cost for each signature. Never use a family label as a work bound. Unverified functions block calculation rather than running without a bound.

- Recheck describes the trigger beyond ordinary input changes. Always propagate volatile or dynamic arguments through callers. Inputs includes every typed, range and implicit dependency. Run includes every calculation in scope. Context checks explicit host or workbook metadata. Version checks the authorized input snapshot.
- References identifies extra binding work. Arguments includes all transitive references. Resolve tracks targets at runtime. Inspect checks reference identity or metadata. Nested repeats dependency collection inside a supplied expression.
- Cost names the first stress case. Charge all applicable operations, intermediate results and array lifting. General requires per-signature bounds before use. Scan includes every visited item. Pattern includes input and pattern sizes. Iterate charges each step. Matrix checks dimension products. Nested charges the full body on each call. Order measures comparison count and working storage. Output checks generated dimensions and text bytes.

- First set starts the isolated evaluator. Local means a candidate for bounded server evaluation.
- Snapshot requires authorized data. Context requires safe workbook or host metadata.
- Report requires a verified pivot table. Inert prohibits execution. Field means a field operation.
- Keep the original stored spelling. Never resolve a name by guessing a similar function.

| Identifier | Family | Definition | Planned treatment | Recheck | References | Cost |
| --- | --- | --- | --- | --- | --- | --- |
| `.GetFieldNames` | Field operations | Extension | Field | Version | Arguments | General |
| `.GetFieldValues` | Field operations | Extension | Field | Version | Arguments | General |
| `.GetFields` | Field operations | Extension | Field | Version | Arguments | General |
| `.HasField` | Field operations | Extension | Field | Version | Arguments | General |
| `.RemoveFields` | Field operations | Extension | Field | Version | Arguments | General |
| `.SetEntityText` | Field operations | Extension | Field | Version | Arguments | General |
| `.SetFields` | Field operations | Extension | Field | Version | Arguments | General |
| `.SetIcon` | Field operations | Extension | Field | Version | Arguments | General |
| `.SetNumberFormat` | Field operations | Extension | Field | Version | Arguments | General |
| `ABS` | Math and trigonometry | 18.17.7.1 | First set | Inputs | Arguments | General |
| `ACCRINT` | Financial | 18.17.7.2 | Local | Inputs | Arguments | General |
| `ACCRINTM` | Financial | 18.17.7.3 | Local | Inputs | Arguments | General |
| `ACOS` | Math and trigonometry | 18.17.7.4 | Local | Inputs | Arguments | General |
| `ACOSH` | Math and trigonometry | 18.17.7.5 | Local | Inputs | Arguments | General |
| `ACOT` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `ACOTH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `ADDRESS` | Lookup and reference | 18.17.7.6 | Local | Inputs | Inspect | Scan |
| `AGGREGATE` | Math and trigonometry | Extension | Local | Inputs | Inspect | Scan |
| `AMORDEGRC` | Financial | 18.17.7.7 | Local | Inputs | Arguments | General |
| `AMORLINC` | Financial | 18.17.7.8 | Local | Inputs | Arguments | General |
| `AND` | Logical | 18.17.7.9 | First set | Inputs | Arguments | Scan |
| `ARABIC` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `AREAS` | Lookup and reference | 18.17.7.10 | Local | Inputs | Inspect | Scan |
| `ARRAYTOTEXT` | Text | Extension | Local | Inputs | Arguments | General |
| `ASC` | Text | 18.17.7.11 | Local | Inputs | Arguments | General |
| `ASIN` | Math and trigonometry | 18.17.7.12 | Local | Inputs | Arguments | General |
| `ASINH` | Math and trigonometry | 18.17.7.13 | Local | Inputs | Arguments | General |
| `ATAN` | Math and trigonometry | 18.17.7.14 | Local | Inputs | Arguments | General |
| `ATAN2` | Math and trigonometry | 18.17.7.15 | Local | Inputs | Arguments | General |
| `ATANH` | Math and trigonometry | 18.17.7.16 | Local | Inputs | Arguments | General |
| `AVEDEV` | Statistical | 18.17.7.17 | Local | Inputs | Arguments | Scan |
| `AVERAGE` | Statistical | 18.17.7.18 | First set | Inputs | Arguments | Scan |
| `AVERAGEA` | Statistical | 18.17.7.19 | Local | Inputs | Arguments | Scan |
| `AVERAGEIF` | Statistical | 18.17.7.20 | Local | Inputs | Arguments | Pattern |
| `AVERAGEIFS` | Statistical | 18.17.7.21 | Local | Inputs | Arguments | Pattern |
| `BAHTTEXT` | Text | 18.17.7.22 | Local | Inputs | Arguments | General |
| `BASE` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `BESSELI` | Engineering | 18.17.7.23 | Local | Inputs | Arguments | General |
| `BESSELJ` | Engineering | 18.17.7.24 | Local | Inputs | Arguments | General |
| `BESSELK` | Engineering | 18.17.7.25 | Local | Inputs | Arguments | General |
| `BESSELY` | Engineering | 18.17.7.26 | Local | Inputs | Arguments | General |
| `BETA.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `BETA.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `BETADIST` | Compatibility | 18.17.7.27 | Local | Inputs | Arguments | General |
| `BETAINV` | Compatibility | 18.17.7.28 | Local | Inputs | Arguments | Iterate |
| `BIN2DEC` | Engineering | 18.17.7.29 | Local | Inputs | Arguments | General |
| `BIN2HEX` | Engineering | 18.17.7.30 | Local | Inputs | Arguments | General |
| `BIN2OCT` | Engineering | 18.17.7.31 | Local | Inputs | Arguments | General |
| `BINOM.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `BINOM.DIST.RANGE` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `BINOM.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `BINOMDIST` | Compatibility | 18.17.7.32 | Local | Inputs | Arguments | General |
| `BITAND` | Engineering | Extension | Local | Inputs | Arguments | General |
| `BITLSHIFT` | Engineering | Extension | Local | Inputs | Arguments | General |
| `BITOR` | Engineering | Extension | Local | Inputs | Arguments | General |
| `BITRSHIFT` | Engineering | Extension | Local | Inputs | Arguments | General |
| `BITXOR` | Engineering | Extension | Local | Inputs | Arguments | General |
| `BYCOL` | Logical | Extension | Local | Inputs | Nested | Nested |
| `BYROW` | Logical | Extension | Local | Inputs | Nested | Nested |
| `CALL` | Automation and conversion | Extension | Inert | Never | Arguments | Refuse |
| `CEILING` | Compatibility | 18.17.7.33 | Local | Inputs | Arguments | General |
| `CEILING.MATH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `CEILING.PRECISE` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `CELL` | Information | 18.17.7.34 | Context | Context | Inspect | General |
| `CHAR` | Text | 18.17.7.35 | Local | Inputs | Arguments | General |
| `CHIDIST` | Compatibility | 18.17.7.36 | Local | Inputs | Arguments | General |
| `CHIINV` | Compatibility | 18.17.7.37 | Local | Inputs | Arguments | Iterate |
| `CHISQ.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CHISQ.DIST.RT` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CHISQ.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `CHISQ.INV.RT` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `CHISQ.TEST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CHITEST` | Compatibility | 18.17.7.38 | Local | Inputs | Arguments | General |
| `CHOOSE` | Lookup and reference | 18.17.7.39 | Local | Inputs | Resolve | Scan |
| `CHOOSECOLS` | Lookup and reference | Extension | Local | Inputs | Arguments | Scan |
| `CHOOSEROWS` | Lookup and reference | Extension | Local | Inputs | Arguments | Scan |
| `CLEAN` | Text | 18.17.7.40 | Local | Inputs | Arguments | General |
| `CODE` | Text | 18.17.7.41 | Local | Inputs | Arguments | General |
| `COLUMN` | Lookup and reference | 18.17.7.42 | Local | Inputs | Inspect | Scan |
| `COLUMNS` | Lookup and reference | 18.17.7.43 | Local | Inputs | Inspect | Scan |
| `COMBIN` | Math and trigonometry | 18.17.7.44 | Local | Inputs | Arguments | General |
| `COMBINA` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `COMPLEX` | Engineering | 18.17.7.45 | Local | Inputs | Arguments | General |
| `CONCAT` | Text | Extension | Local | Inputs | Arguments | Scan |
| `CONCATENATE` | Text | 18.17.7.46 | First set | Inputs | Arguments | Scan |
| `CONFIDENCE` | Compatibility | 18.17.7.47 | Local | Inputs | Arguments | General |
| `CONFIDENCE.NORM` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CONFIDENCE.T` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CONVERT` | Engineering | 18.17.7.48 | Local | Inputs | Arguments | General |
| `CORREL` | Statistical | 18.17.7.49 | Local | Inputs | Arguments | Scan |
| `COS` | Math and trigonometry | 18.17.7.50 | Local | Inputs | Arguments | General |
| `COSH` | Math and trigonometry | 18.17.7.51 | Local | Inputs | Arguments | General |
| `COT` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `COTH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `COUNT` | Statistical | 18.17.7.52 | First set | Inputs | Arguments | Scan |
| `COUNTA` | Statistical | 18.17.7.53 | First set | Inputs | Arguments | Scan |
| `COUNTBLANK` | Statistical | 18.17.7.54 | Local | Inputs | Arguments | Scan |
| `COUNTIF` | Statistical | 18.17.7.55 | Local | Inputs | Arguments | Pattern |
| `COUNTIFS` | Statistical | 18.17.7.56 | Local | Inputs | Arguments | Pattern |
| `COUPDAYBS` | Financial | 18.17.7.57 | Local | Inputs | Arguments | General |
| `COUPDAYS` | Financial | 18.17.7.58 | Local | Inputs | Arguments | General |
| `COUPDAYSNC` | Financial | 18.17.7.59 | Local | Inputs | Arguments | General |
| `COUPNCD` | Financial | 18.17.7.60 | Local | Inputs | Arguments | General |
| `COUPNUM` | Financial | 18.17.7.61 | Local | Inputs | Arguments | General |
| `COUPPCD` | Financial | 18.17.7.62 | Local | Inputs | Arguments | General |
| `COVAR` | Compatibility | 18.17.7.63 | Local | Inputs | Arguments | General |
| `COVARIANCE.P` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `COVARIANCE.S` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `CRITBINOM` | Compatibility | 18.17.7.64 | Local | Inputs | Arguments | General |
| `CSC` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `CSCH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `CUBEKPIMEMBER` | Cube | 18.17.7.65 | Snapshot | Version | Arguments | General |
| `CUBEMEMBER` | Cube | 18.17.7.66 | Snapshot | Version | Arguments | General |
| `CUBEMEMBERPROPERTY` | Cube | 18.17.7.67 | Snapshot | Version | Arguments | General |
| `CUBERANKEDMEMBER` | Cube | 18.17.7.68 | Snapshot | Version | Arguments | General |
| `CUBESET` | Cube | 18.17.7.69 | Snapshot | Version | Arguments | General |
| `CUBESETCOUNT` | Cube | 18.17.7.70 | Snapshot | Version | Arguments | General |
| `CUBEVALUE` | Cube | 18.17.7.71 | Snapshot | Version | Arguments | General |
| `CUMIPMT` | Financial | 18.17.7.72 | Local | Inputs | Arguments | General |
| `CUMPRINC` | Financial | 18.17.7.73 | Local | Inputs | Arguments | General |
| `DATE` | Date and time | 18.17.7.74 | Local | Inputs | Arguments | General |
| `DATEDIF` | Date and time | 18.17.7.75 | Local | Inputs | Arguments | General |
| `DATEVALUE` | Date and time | 18.17.7.76 | Local | Inputs | Arguments | General |
| `DAVERAGE` | Database | 18.17.7.77 | Local | Inputs | Arguments | Scan |
| `DAY` | Date and time | 18.17.7.78 | Local | Inputs | Arguments | General |
| `DAYS` | Date and time | Extension | Local | Inputs | Arguments | General |
| `DAYS360` | Date and time | 18.17.7.79 | Local | Inputs | Arguments | General |
| `DB` | Financial | 18.17.7.80 | Local | Inputs | Arguments | General |
| `DBCS` | Text | Extension | Local | Inputs | Arguments | General |
| `DCOUNT` | Database | 18.17.7.81 | Local | Inputs | Arguments | Scan |
| `DCOUNTA` | Database | 18.17.7.82 | Local | Inputs | Arguments | Scan |
| `DDB` | Financial | 18.17.7.83 | Local | Inputs | Arguments | General |
| `DEC2BIN` | Engineering | 18.17.7.84 | Local | Inputs | Arguments | General |
| `DEC2HEX` | Engineering | 18.17.7.85 | Local | Inputs | Arguments | General |
| `DEC2OCT` | Engineering | 18.17.7.86 | Local | Inputs | Arguments | General |
| `DECIMAL` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `DEGREES` | Math and trigonometry | 18.17.7.87 | Local | Inputs | Arguments | General |
| `DELTA` | Engineering | 18.17.7.88 | Local | Inputs | Arguments | General |
| `DETECTLANGUAGE` | Text | Extension | Snapshot | Version | Arguments | General |
| `DEVSQ` | Statistical | 18.17.7.89 | Local | Inputs | Arguments | Scan |
| `DGET` | Database | 18.17.7.90 | Local | Inputs | Arguments | Scan |
| `DISC` | Financial | 18.17.7.91 | Local | Inputs | Arguments | General |
| `DMAX` | Database | 18.17.7.92 | Local | Inputs | Arguments | Scan |
| `DMIN` | Database | 18.17.7.93 | Local | Inputs | Arguments | Scan |
| `DOLLAR` | Text | 18.17.7.94 | Local | Inputs | Arguments | General |
| `DOLLARDE` | Financial | 18.17.7.95 | Local | Inputs | Arguments | General |
| `DOLLARFR` | Financial | 18.17.7.96 | Local | Inputs | Arguments | General |
| `DPRODUCT` | Database | 18.17.7.97 | Local | Inputs | Arguments | Scan |
| `DROP` | Lookup and reference | Extension | Local | Inputs | Arguments | Scan |
| `DSTDEV` | Database | 18.17.7.98 | Local | Inputs | Arguments | Scan |
| `DSTDEVP` | Database | 18.17.7.99 | Local | Inputs | Arguments | Scan |
| `DSUM` | Database | 18.17.7.100 | Local | Inputs | Arguments | Scan |
| `DURATION` | Financial | 18.17.7.101 | Local | Inputs | Arguments | General |
| `DVAR` | Database | 18.17.7.102 | Local | Inputs | Arguments | Scan |
| `DVARP` | Database | 18.17.7.103 | Local | Inputs | Arguments | Scan |
| `ECMA.CEILING` | Math and trigonometry | 18.17.7.104 | Local | Inputs | Arguments | General |
| `EDATE` | Date and time | 18.17.7.105 | Local | Inputs | Arguments | General |
| `EFFECT` | Financial | 18.17.7.106 | Local | Inputs | Arguments | General |
| `ENCODEURL` | Data and encoding | Extension | Local | Inputs | Arguments | General |
| `ENTITY` | Lookup and reference | Extension | Context | Context | Arguments | Scan |
| `EOMONTH` | Date and time | 18.17.7.107 | Local | Inputs | Arguments | General |
| `ERF` | Engineering | 18.17.7.108 | Local | Inputs | Arguments | General |
| `ERF.PRECISE` | Engineering | Extension | Local | Inputs | Arguments | General |
| `ERFC` | Engineering | 18.17.7.109 | Local | Inputs | Arguments | General |
| `ERFC.PRECISE` | Engineering | Extension | Local | Inputs | Arguments | General |
| `ERROR.TYPE` | Information | 18.17.7.110 | Local | Inputs | Arguments | General |
| `EUROCONVERT` | Automation and conversion | Extension | Local | Inputs | Arguments | General |
| `EVEN` | Math and trigonometry | 18.17.7.111 | Local | Inputs | Arguments | General |
| `EXACT` | Text | 18.17.7.112 | Local | Inputs | Arguments | General |
| `EXP` | Math and trigonometry | 18.17.7.113 | Local | Inputs | Arguments | General |
| `EXPAND` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `EXPON.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `EXPONDIST` | Compatibility | 18.17.7.114 | Local | Inputs | Arguments | General |
| `F.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `F.DIST.RT` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `F.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `F.INV.RT` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `F.TEST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `FACT` | Math and trigonometry | 18.17.7.115 | Local | Inputs | Arguments | General |
| `FACTDOUBLE` | Math and trigonometry | 18.17.7.116 | Local | Inputs | Arguments | General |
| `FALSE` | Logical | 18.17.7.117 | Local | Inputs | Arguments | General |
| `FDIST` | Compatibility | 18.17.7.118 | Local | Inputs | Arguments | General |
| `FIELDVALUE` | Lookup and reference | Extension | Snapshot | Version | Arguments | Scan |
| `FILTER` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `FILTERXML` | Data and encoding | Extension | Local | Inputs | Arguments | General |
| `FIND` | Text | 18.17.7.119 | Local | Inputs | Arguments | Pattern |
| `FINDB` | Text | 18.17.7.120 | Local | Inputs | Arguments | Pattern |
| `FINV` | Compatibility | 18.17.7.121 | Local | Inputs | Arguments | Iterate |
| `FISHER` | Statistical | 18.17.7.122 | Local | Inputs | Arguments | Scan |
| `FISHERINV` | Statistical | 18.17.7.123 | Local | Inputs | Arguments | Iterate |
| `FIXED` | Text | 18.17.7.124 | Local | Inputs | Arguments | General |
| `FLOOR` | Compatibility | 18.17.7.125 | Local | Inputs | Arguments | General |
| `FLOOR.MATH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `FLOOR.PRECISE` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `FORECAST` | Statistical | 18.17.7.126 | Local | Inputs | Arguments | Scan |
| `FORECAST.ETS` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `FORECAST.ETS.CONFINT` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `FORECAST.ETS.SEASONALITY` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `FORECAST.ETS.STAT` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `FORECAST.LINEAR` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `FORMATNUMBER` | Text | Extension | Local | Inputs | Arguments | General |
| `FORMULATEXT` | Lookup and reference | Extension | Context | Context | Inspect | Scan |
| `FREQUENCY` | Statistical | 18.17.7.127 | Local | Inputs | Arguments | Scan |
| `FTEST` | Compatibility | 18.17.7.128 | Local | Inputs | Arguments | General |
| `FV` | Financial | 18.17.7.129 | Local | Inputs | Arguments | General |
| `FVSCHEDULE` | Financial | 18.17.7.130 | Local | Inputs | Arguments | General |
| `GAMMA` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `GAMMA.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `GAMMA.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `GAMMADIST` | Compatibility | 18.17.7.131 | Local | Inputs | Arguments | General |
| `GAMMAINV` | Compatibility | 18.17.7.132 | Local | Inputs | Arguments | Iterate |
| `GAMMALN` | Statistical | 18.17.7.133 | Local | Inputs | Arguments | Scan |
| `GAMMALN.PRECISE` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `GAUSS` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `GCD` | Math and trigonometry | 18.17.7.134 | Local | Inputs | Arguments | General |
| `GEOMEAN` | Statistical | 18.17.7.135 | Local | Inputs | Arguments | Scan |
| `GESTEP` | Engineering | 18.17.7.136 | Local | Inputs | Arguments | General |
| `GETPIVOTDATA` | Lookup and reference | 18.17.7.137 | Report | Version | Resolve | Scan |
| `GROUPBY` | Lookup and reference | Extension | Local | Inputs | Nested | Nested |
| `GROWTH` | Statistical | 18.17.7.138 | Local | Inputs | Arguments | Matrix |
| `HARMEAN` | Statistical | 18.17.7.139 | Local | Inputs | Arguments | Scan |
| `HEX2BIN` | Engineering | 18.17.7.140 | Local | Inputs | Arguments | General |
| `HEX2DEC` | Engineering | 18.17.7.141 | Local | Inputs | Arguments | General |
| `HEX2OCT` | Engineering | 18.17.7.142 | Local | Inputs | Arguments | General |
| `HLOOKUP` | Lookup and reference | 18.17.7.143 | Local | Inputs | Resolve | Pattern |
| `HOUR` | Date and time | 18.17.7.144 | Local | Inputs | Arguments | General |
| `HSTACK` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `HYPERLINK` | Lookup and reference | 18.17.7.145 | Inert | Never | Arguments | Refuse |
| `HYPGEOM.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `HYPGEOMDIST` | Compatibility | 18.17.7.146 | Local | Inputs | Arguments | General |
| `IF` | Logical | 18.17.7.147 | First set | Inputs | Arguments | General |
| `IFERROR` | Logical | 18.17.7.148 | First set | Inputs | Arguments | General |
| `IFNA` | Logical | Extension | Local | Inputs | Arguments | General |
| `IFS` | Logical | Extension | Local | Inputs | Arguments | General |
| `IMABS` | Engineering | 18.17.7.149 | Local | Inputs | Arguments | General |
| `IMAGE` | Lookup and reference | Extension | Snapshot | Version | Arguments | Scan |
| `IMAGINARY` | Engineering | 18.17.7.150 | Local | Inputs | Arguments | General |
| `IMARGUMENT` | Engineering | 18.17.7.151 | Local | Inputs | Arguments | General |
| `IMCONJUGATE` | Engineering | 18.17.7.152 | Local | Inputs | Arguments | General |
| `IMCOS` | Engineering | 18.17.7.153 | Local | Inputs | Arguments | General |
| `IMCOSH` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMCOT` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMCSC` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMCSCH` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMDIV` | Engineering | 18.17.7.154 | Local | Inputs | Arguments | General |
| `IMEXP` | Engineering | 18.17.7.155 | Local | Inputs | Arguments | General |
| `IMLN` | Engineering | 18.17.7.156 | Local | Inputs | Arguments | General |
| `IMLOG10` | Engineering | 18.17.7.157 | Local | Inputs | Arguments | General |
| `IMLOG2` | Engineering | 18.17.7.158 | Local | Inputs | Arguments | General |
| `IMPOWER` | Engineering | 18.17.7.159 | Local | Inputs | Arguments | General |
| `IMPRODUCT` | Engineering | 18.17.7.160 | Local | Inputs | Arguments | General |
| `IMREAL` | Engineering | 18.17.7.161 | Local | Inputs | Arguments | General |
| `IMSEC` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMSECH` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMSIN` | Engineering | 18.17.7.162 | Local | Inputs | Arguments | General |
| `IMSINH` | Engineering | Extension | Local | Inputs | Arguments | General |
| `IMSQRT` | Engineering | 18.17.7.163 | Local | Inputs | Arguments | General |
| `IMSUB` | Engineering | 18.17.7.164 | Local | Inputs | Arguments | General |
| `IMSUM` | Engineering | 18.17.7.165 | Local | Inputs | Arguments | General |
| `IMTAN` | Engineering | Extension | Local | Inputs | Arguments | General |
| `INDEX` | Lookup and reference | 18.17.7.166 | First set | Inputs | Resolve | Scan |
| `INDIRECT` | Lookup and reference | 18.17.7.167 | Local | Run | Resolve | Scan |
| `INFO` | Information | 18.17.7.168 | Context | Context | Inspect | General |
| `INT` | Math and trigonometry | 18.17.7.169 | Local | Inputs | Arguments | General |
| `INTERCEPT` | Statistical | 18.17.7.170 | Local | Inputs | Arguments | Scan |
| `INTRATE` | Financial | 18.17.7.171 | Local | Inputs | Arguments | General |
| `IPMT` | Financial | 18.17.7.172 | Local | Inputs | Arguments | General |
| `IRR` | Financial | 18.17.7.173 | Local | Inputs | Arguments | Iterate |
| `ISBLANK` | Information | 18.17.7.174 | Local | Inputs | Arguments | General |
| `ISERR` | Information | 18.17.7.175 | Local | Inputs | Arguments | General |
| `ISERROR` | Information | 18.17.7.176 | Local | Inputs | Arguments | General |
| `ISEVEN` | Information | 18.17.7.177 | Local | Inputs | Arguments | General |
| `ISFORMULA` | Information | Extension | Context | Context | Inspect | General |
| `ISLOGICAL` | Information | 18.17.7.178 | Local | Inputs | Arguments | General |
| `ISNA` | Information | 18.17.7.179 | Local | Inputs | Arguments | General |
| `ISNONTEXT` | Information | 18.17.7.180 | Local | Inputs | Arguments | General |
| `ISNUMBER` | Information | 18.17.7.181 | Local | Inputs | Arguments | General |
| `ISO.CEILING` | Math and trigonometry | 18.17.7.182 | Local | Inputs | Arguments | General |
| `ISODD` | Information | 18.17.7.183 | Local | Inputs | Arguments | General |
| `ISOMITTED` | Information | Extension | Local | Inputs | Arguments | General |
| `ISOWEEKNUM` | Date and time | Extension | Local | Inputs | Arguments | General |
| `ISPMT` | Financial | 18.17.7.184 | Local | Inputs | Arguments | General |
| `ISREF` | Information | 18.17.7.185 | Local | Inputs | Inspect | General |
| `ISTEXT` | Information | 18.17.7.186 | Local | Inputs | Arguments | General |
| `JIS` | Text | 18.17.7.187 | Local | Inputs | Arguments | General |
| `KURT` | Statistical | 18.17.7.188 | Local | Inputs | Arguments | Scan |
| `LAMBDA` | Logical | Extension | Local | Inputs | Nested | Nested |
| `LARGE` | Statistical | 18.17.7.189 | Local | Inputs | Arguments | Order |
| `LCM` | Math and trigonometry | 18.17.7.190 | Local | Inputs | Arguments | General |
| `LEFT` | Text | 18.17.7.191 | First set | Inputs | Arguments | General |
| `LEFTB` | Text | 18.17.7.192 | Local | Inputs | Arguments | General |
| `LEN` | Text | 18.17.7.193 | First set | Inputs | Arguments | General |
| `LENB` | Text | 18.17.7.194 | Local | Inputs | Arguments | General |
| `LET` | Logical | Extension | Local | Inputs | Nested | Nested |
| `LINEST` | Statistical | 18.17.7.195 | Local | Inputs | Arguments | Matrix |
| `LN` | Math and trigonometry | 18.17.7.196 | Local | Inputs | Arguments | General |
| `LOG` | Math and trigonometry | 18.17.7.197 | Local | Inputs | Arguments | General |
| `LOG10` | Math and trigonometry | 18.17.7.198 | Local | Inputs | Arguments | General |
| `LOGEST` | Statistical | 18.17.7.199 | Local | Inputs | Arguments | Matrix |
| `LOGINV` | Compatibility | 18.17.7.200 | Local | Inputs | Arguments | Iterate |
| `LOGNORM.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `LOGNORM.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `LOGNORMDIST` | Compatibility | 18.17.7.201 | Local | Inputs | Arguments | General |
| `LOOKUP` | Lookup and reference | 18.17.7.202 | Local | Inputs | Resolve | Scan |
| `LOWER` | Text | 18.17.7.203 | First set | Inputs | Arguments | General |
| `MAKEARRAY` | Logical | Extension | Local | Inputs | Nested | Nested |
| `MAP` | Logical | Extension | Local | Inputs | Nested | Nested |
| `MATCH` | Lookup and reference | 18.17.7.204 | First set | Inputs | Arguments | Pattern |
| `MAX` | Statistical | 18.17.7.205 | First set | Inputs | Arguments | Scan |
| `MAXA` | Statistical | 18.17.7.206 | Local | Inputs | Arguments | Scan |
| `MAXIFS` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `MDETERM` | Math and trigonometry | 18.17.7.207 | Local | Inputs | Arguments | Matrix |
| `MDURATION` | Financial | 18.17.7.208 | Local | Inputs | Arguments | General |
| `MEDIAN` | Statistical | 18.17.7.209 | Local | Inputs | Arguments | Order |
| `MID` | Text | 18.17.7.210 | First set | Inputs | Arguments | General |
| `MIDB` | Text | 18.17.7.211 | Local | Inputs | Arguments | General |
| `MIN` | Statistical | 18.17.7.212 | First set | Inputs | Arguments | Scan |
| `MINA` | Statistical | 18.17.7.213 | Local | Inputs | Arguments | Scan |
| `MINIFS` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `MINUTE` | Date and time | 18.17.7.214 | Local | Inputs | Arguments | General |
| `MINVERSE` | Math and trigonometry | 18.17.7.215 | Local | Inputs | Arguments | Matrix |
| `MIRR` | Financial | 18.17.7.216 | Local | Inputs | Arguments | General |
| `MMULT` | Math and trigonometry | 18.17.7.217 | Local | Inputs | Arguments | Matrix |
| `MOD` | Math and trigonometry | 18.17.7.218 | Local | Inputs | Arguments | General |
| `MODE` | Compatibility | 18.17.7.219 | Local | Inputs | Arguments | General |
| `MODE.MULT` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `MODE.SNGL` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `MONTH` | Date and time | 18.17.7.220 | Local | Inputs | Arguments | General |
| `MROUND` | Math and trigonometry | 18.17.7.221 | Local | Inputs | Arguments | General |
| `MULTINOMIAL` | Math and trigonometry | 18.17.7.222 | Local | Inputs | Arguments | General |
| `MUNIT` | Math and trigonometry | Extension | Local | Inputs | Arguments | Matrix |
| `N` | Information | 18.17.7.223 | Local | Inputs | Arguments | General |
| `NA` | Information | 18.17.7.224 | Local | Inputs | Arguments | General |
| `NEGBINOM.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `NEGBINOMDIST` | Compatibility | 18.17.7.225 | Local | Inputs | Arguments | General |
| `NETWORKDAYS` | Date and time | 18.17.7.226 | Local | Inputs | Arguments | General |
| `NETWORKDAYS.INTL` | Date and time | 18.17.7.227 | Local | Inputs | Arguments | General |
| `NOMINAL` | Financial | 18.17.7.228 | Local | Inputs | Arguments | General |
| `NORM.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `NORM.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `NORM.S.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `NORM.S.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `NORMDIST` | Compatibility | 18.17.7.229 | Local | Inputs | Arguments | General |
| `NORMINV` | Statistical | 18.17.7.230 | Local | Inputs | Arguments | Iterate |
| `NORMSDIST` | Compatibility | 18.17.7.231 | Local | Inputs | Arguments | General |
| `NORMSINV` | Compatibility | 18.17.7.232 | Local | Inputs | Arguments | Iterate |
| `NOT` | Logical | 18.17.7.233 | First set | Inputs | Arguments | General |
| `NOW` | Date and time | 18.17.7.234 | First set | Run | Arguments | General |
| `NPER` | Financial | 18.17.7.235 | Local | Inputs | Arguments | General |
| `NPV` | Financial | 18.17.7.236 | Local | Inputs | Arguments | Scan |
| `NUMBERVALUE` | Text | Extension | Local | Inputs | Arguments | General |
| `OCT2BIN` | Engineering | 18.17.7.237 | Local | Inputs | Arguments | General |
| `OCT2DEC` | Engineering | 18.17.7.238 | Local | Inputs | Arguments | General |
| `OCT2HEX` | Engineering | 18.17.7.239 | Local | Inputs | Arguments | General |
| `ODD` | Math and trigonometry | 18.17.7.240 | Local | Inputs | Arguments | General |
| `ODDFPRICE` | Financial | 18.17.7.241 | Local | Inputs | Arguments | General |
| `ODDFYIELD` | Financial | 18.17.7.242 | Local | Inputs | Arguments | Iterate |
| `ODDLPRICE` | Financial | 18.17.7.243 | Local | Inputs | Arguments | General |
| `ODDLYIELD` | Financial | 18.17.7.244 | Local | Inputs | Arguments | Iterate |
| `OFFSET` | Lookup and reference | 18.17.7.245 | Local | Run | Resolve | Scan |
| `OR` | Logical | 18.17.7.246 | First set | Inputs | Arguments | Scan |
| `PDURATION` | Financial | Extension | Local | Inputs | Arguments | General |
| `PEARSON` | Statistical | 18.17.7.247 | Local | Inputs | Arguments | Scan |
| `PERCENTILE` | Compatibility | 18.17.7.248 | Local | Inputs | Arguments | Order |
| `PERCENTILE.EXC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `PERCENTILE.INC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `PERCENTOF` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `PERCENTRANK` | Compatibility | 18.17.7.249 | Local | Inputs | Arguments | Order |
| `PERCENTRANK.EXC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `PERCENTRANK.INC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `PERMUT` | Statistical | 18.17.7.250 | Local | Inputs | Arguments | Scan |
| `PERMUTATIONA` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `PHI` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `PHONETIC` | Text | 18.17.7.251 | Context | Context | Arguments | General |
| `PI` | Math and trigonometry | 18.17.7.252 | Local | Inputs | Arguments | General |
| `PIVOTBY` | Lookup and reference | Extension | Local | Inputs | Nested | Nested |
| `PMT` | Financial | 18.17.7.253 | Local | Inputs | Arguments | General |
| `POISSON` | Compatibility | 18.17.7.254 | Local | Inputs | Arguments | General |
| `POISSON.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `POWER` | Math and trigonometry | 18.17.7.255 | Local | Inputs | Arguments | General |
| `PPMT` | Financial | 18.17.7.256 | Local | Inputs | Arguments | General |
| `PRICE` | Financial | 18.17.7.257 | Local | Inputs | Arguments | General |
| `PRICEDISC` | Financial | 18.17.7.258 | Local | Inputs | Arguments | General |
| `PRICEMAT` | Financial | 18.17.7.259 | Local | Inputs | Arguments | General |
| `PROB` | Statistical | 18.17.7.260 | Local | Inputs | Arguments | Scan |
| `PRODUCT` | Math and trigonometry | 18.17.7.261 | Local | Inputs | Arguments | Scan |
| `PROPER` | Text | 18.17.7.262 | Local | Inputs | Arguments | General |
| `PV` | Financial | 18.17.7.263 | Local | Inputs | Arguments | General |
| `QUARTILE` | Compatibility | 18.17.7.264 | Local | Inputs | Arguments | Order |
| `QUARTILE.EXC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `QUARTILE.INC` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `QUOTIENT` | Math and trigonometry | 18.17.7.265 | Local | Inputs | Arguments | General |
| `RADIANS` | Math and trigonometry | 18.17.7.266 | Local | Inputs | Arguments | General |
| `RAND` | Math and trigonometry | 18.17.7.267 | Local | Run | Arguments | General |
| `RANDARRAY` | Math and trigonometry | Extension | Local | Run | Arguments | Output |
| `RANDBETWEEN` | Math and trigonometry | 18.17.7.268 | Local | Run | Arguments | General |
| `RANK` | Compatibility | 18.17.7.269 | Local | Inputs | Arguments | Order |
| `RANK.AVG` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `RANK.EQ` | Statistical | Extension | Local | Inputs | Arguments | Order |
| `RATE` | Financial | 18.17.7.270 | Local | Inputs | Arguments | Iterate |
| `RECEIVED` | Financial | 18.17.7.271 | Local | Inputs | Arguments | General |
| `REDUCE` | Logical | Extension | Local | Inputs | Nested | Nested |
| `REGEXEXTRACT` | Text | Extension | Local | Inputs | Arguments | Pattern |
| `REGEXREPLACE` | Text | Extension | Local | Inputs | Arguments | Pattern |
| `REGEXTEST` | Text | Extension | Local | Inputs | Arguments | Pattern |
| `REGISTER.ID` | Automation and conversion | Extension | Inert | Never | Arguments | Refuse |
| `REPLACE` | Text | 18.17.7.272 | Local | Inputs | Arguments | General |
| `REPLACEB` | Text | 18.17.7.273 | Local | Inputs | Arguments | General |
| `REPT` | Text | 18.17.7.274 | Local | Inputs | Arguments | Output |
| `RIGHT` | Text | 18.17.7.275 | First set | Inputs | Arguments | General |
| `RIGHTB` | Text | 18.17.7.276 | Local | Inputs | Arguments | General |
| `ROMAN` | Math and trigonometry | 18.17.7.277 | Local | Inputs | Arguments | General |
| `ROUND` | Math and trigonometry | 18.17.7.278 | First set | Inputs | Arguments | General |
| `ROUNDDOWN` | Math and trigonometry | 18.17.7.279 | Local | Inputs | Arguments | General |
| `ROUNDUP` | Math and trigonometry | 18.17.7.280 | Local | Inputs | Arguments | General |
| `ROW` | Lookup and reference | 18.17.7.281 | Local | Inputs | Inspect | Scan |
| `ROWS` | Lookup and reference | 18.17.7.282 | Local | Inputs | Inspect | Scan |
| `RRI` | Financial | Extension | Local | Inputs | Arguments | General |
| `RSQ` | Statistical | 18.17.7.283 | Local | Inputs | Arguments | Scan |
| `RTD` | Lookup and reference | 18.17.7.284 | Inert | Never | Arguments | Refuse |
| `SCAN` | Logical | Extension | Local | Inputs | Nested | Nested |
| `SEARCH` | Text | 18.17.7.285 | Local | Inputs | Arguments | Pattern |
| `SEARCHB` | Text | 18.17.7.286 | Local | Inputs | Arguments | Pattern |
| `SEC` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `SECH` | Math and trigonometry | Extension | Local | Inputs | Arguments | General |
| `SECOND` | Date and time | 18.17.7.287 | Local | Inputs | Arguments | General |
| `SEQUENCE` | Math and trigonometry | Extension | Local | Inputs | Arguments | Output |
| `SERIESSUM` | Math and trigonometry | 18.17.7.288 | Local | Inputs | Arguments | General |
| `SHEET` | Information | Extension | Context | Context | Inspect | General |
| `SHEETS` | Information | Extension | Context | Context | Inspect | General |
| `SIGN` | Math and trigonometry | 18.17.7.289 | Local | Inputs | Arguments | General |
| `SIN` | Math and trigonometry | 18.17.7.290 | Local | Inputs | Arguments | General |
| `SINH` | Math and trigonometry | 18.17.7.291 | Local | Inputs | Arguments | General |
| `SKEW` | Statistical | 18.17.7.292 | Local | Inputs | Arguments | Scan |
| `SKEW.P` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `SLN` | Financial | 18.17.7.293 | Local | Inputs | Arguments | General |
| `SLOPE` | Statistical | 18.17.7.294 | Local | Inputs | Arguments | Scan |
| `SMALL` | Statistical | 18.17.7.295 | Local | Inputs | Arguments | Order |
| `SORT` | Lookup and reference | Extension | Local | Inputs | Arguments | Order |
| `SORTBY` | Lookup and reference | Extension | Local | Inputs | Arguments | Order |
| `SQRT` | Math and trigonometry | 18.17.7.296 | Local | Inputs | Arguments | General |
| `SQRTPI` | Math and trigonometry | 18.17.7.297 | Local | Inputs | Arguments | General |
| `STANDARDIZE` | Statistical | 18.17.7.298 | Local | Inputs | Arguments | Scan |
| `STDEV` | Compatibility | 18.17.7.299 | Local | Inputs | Arguments | General |
| `STDEV.P` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `STDEV.S` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `STDEVA` | Statistical | 18.17.7.300 | Local | Inputs | Arguments | Scan |
| `STDEVP` | Compatibility | 18.17.7.301 | Local | Inputs | Arguments | General |
| `STDEVPA` | Statistical | 18.17.7.302 | Local | Inputs | Arguments | Scan |
| `STEYX` | Statistical | 18.17.7.303 | Local | Inputs | Arguments | Scan |
| `STOCKHISTORY` | Information | Extension | Snapshot | Version | Arguments | General |
| `SUBSTITUTE` | Text | 18.17.7.304 | Local | Inputs | Arguments | Pattern |
| `SUBTOTAL` | Math and trigonometry | 18.17.7.305 | Local | Inputs | Inspect | Scan |
| `SUM` | Math and trigonometry | 18.17.7.306 | First set | Inputs | Arguments | Scan |
| `SUMIF` | Math and trigonometry | 18.17.7.307 | Local | Inputs | Arguments | Pattern |
| `SUMIFS` | Math and trigonometry | 18.17.7.308 | Local | Inputs | Arguments | Pattern |
| `SUMPRODUCT` | Math and trigonometry | 18.17.7.309 | Local | Inputs | Arguments | Scan |
| `SUMSQ` | Math and trigonometry | 18.17.7.310 | Local | Inputs | Arguments | Scan |
| `SUMX2MY2` | Math and trigonometry | 18.17.7.311 | Local | Inputs | Arguments | Scan |
| `SUMX2PY2` | Math and trigonometry | 18.17.7.312 | Local | Inputs | Arguments | Scan |
| `SUMXMY2` | Math and trigonometry | 18.17.7.313 | Local | Inputs | Arguments | Scan |
| `SWITCH` | Logical | Extension | Local | Inputs | Arguments | General |
| `SYD` | Financial | 18.17.7.314 | Local | Inputs | Arguments | General |
| `T` | Text | 18.17.7.315 | Local | Inputs | Arguments | General |
| `T.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `T.DIST.2T` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `T.DIST.RT` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `T.INV` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `T.INV.2T` | Statistical | Extension | Local | Inputs | Arguments | Iterate |
| `T.TEST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `TAKE` | Lookup and reference | Extension | Local | Inputs | Arguments | Scan |
| `TAN` | Math and trigonometry | 18.17.7.316 | Local | Inputs | Arguments | General |
| `TANH` | Math and trigonometry | 18.17.7.317 | Local | Inputs | Arguments | General |
| `TBILLEQ` | Financial | 18.17.7.318 | Local | Inputs | Arguments | General |
| `TBILLPRICE` | Financial | 18.17.7.319 | Local | Inputs | Arguments | General |
| `TBILLYIELD` | Financial | 18.17.7.320 | Local | Inputs | Arguments | General |
| `TDIST` | Compatibility | 18.17.7.321 | Local | Inputs | Arguments | General |
| `TEXT` | Text | 18.17.7.322 | Local | Inputs | Arguments | General |
| `TEXTAFTER` | Text | Extension | Local | Inputs | Arguments | General |
| `TEXTBEFORE` | Text | Extension | Local | Inputs | Arguments | General |
| `TEXTJOIN` | Text | Extension | Local | Inputs | Arguments | Scan |
| `TEXTSPLIT` | Text | Extension | Local | Inputs | Arguments | Output |
| `TIME` | Date and time | 18.17.7.323 | Local | Inputs | Arguments | General |
| `TIMEVALUE` | Date and time | 18.17.7.324 | Local | Inputs | Arguments | General |
| `TINV` | Compatibility | 18.17.7.325 | Local | Inputs | Arguments | Iterate |
| `TOCOL` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `TODAY` | Date and time | 18.17.7.326 | First set | Run | Arguments | General |
| `TOROW` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `TRANSLATE` | Text | Extension | Snapshot | Version | Arguments | General |
| `TRANSPOSE` | Lookup and reference | 18.17.7.327 | Local | Inputs | Arguments | Output |
| `TREND` | Statistical | 18.17.7.328 | Local | Inputs | Arguments | Matrix |
| `TRIM` | Text | 18.17.7.329 | First set | Inputs | Arguments | General |
| `TRIMMEAN` | Statistical | 18.17.7.330 | Local | Inputs | Arguments | Order |
| `TRIMRANGE` | Lookup and reference | Extension | Local | Inputs | Arguments | Scan |
| `TRUE` | Logical | 18.17.7.331 | Local | Inputs | Arguments | General |
| `TRUNC` | Math and trigonometry | 18.17.7.332 | Local | Inputs | Arguments | General |
| `TTEST` | Compatibility | 18.17.7.333 | Local | Inputs | Arguments | General |
| `TYPE` | Information | 18.17.7.334 | Local | Inputs | Arguments | General |
| `UNICHAR` | Text | Extension | Local | Inputs | Arguments | General |
| `UNICODE` | Text | Extension | Local | Inputs | Arguments | General |
| `UNIQUE` | Lookup and reference | Extension | Local | Inputs | Arguments | Order |
| `UPPER` | Text | 18.17.7.335 | First set | Inputs | Arguments | General |
| `USDOLLAR` | Text | 18.17.7.336 | Local | Inputs | Arguments | General |
| `VALUE` | Text | 18.17.7.337 | Local | Inputs | Arguments | General |
| `VALUETOTEXT` | Text | Extension | Local | Inputs | Arguments | General |
| `VAR` | Compatibility | 18.17.7.338 | Local | Inputs | Arguments | General |
| `VAR.P` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `VAR.S` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `VARA` | Statistical | 18.17.7.339 | Local | Inputs | Arguments | Scan |
| `VARP` | Compatibility | 18.17.7.340 | Local | Inputs | Arguments | General |
| `VARPA` | Statistical | 18.17.7.341 | Local | Inputs | Arguments | Scan |
| `VDB` | Financial | 18.17.7.342 | Local | Inputs | Arguments | General |
| `VLOOKUP` | Lookup and reference | 18.17.7.343 | First set | Inputs | Resolve | Pattern |
| `VSTACK` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `WEBSERVICE` | Data and encoding | Extension | Inert | Never | Arguments | Refuse |
| `WEEKDAY` | Date and time | 18.17.7.344 | Local | Inputs | Arguments | General |
| `WEEKNUM` | Date and time | 18.17.7.345 | Local | Inputs | Arguments | General |
| `WEIBULL` | Compatibility | 18.17.7.346 | Local | Inputs | Arguments | General |
| `WEIBULL.DIST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `WORKDAY` | Date and time | 18.17.7.347 | Local | Inputs | Arguments | General |
| `WORKDAY.INTL` | Date and time | 18.17.7.348 | Local | Inputs | Arguments | General |
| `WRAPCOLS` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `WRAPROWS` | Lookup and reference | Extension | Local | Inputs | Arguments | Output |
| `XIRR` | Financial | 18.17.7.349 | Local | Inputs | Arguments | Iterate |
| `XLOOKUP` | Lookup and reference | Extension | Local | Inputs | Resolve | Pattern |
| `XMATCH` | Lookup and reference | Extension | Local | Inputs | Arguments | Pattern |
| `XNPV` | Financial | 18.17.7.350 | Local | Inputs | Arguments | Scan |
| `XOR` | Logical | Extension | Local | Inputs | Arguments | Scan |
| `YEAR` | Date and time | 18.17.7.351 | Local | Inputs | Arguments | General |
| `YEARFRAC` | Date and time | 18.17.7.352 | Local | Inputs | Arguments | General |
| `YIELD` | Financial | 18.17.7.353 | Local | Inputs | Arguments | Iterate |
| `YIELDDISC` | Financial | 18.17.7.354 | Local | Inputs | Arguments | General |
| `YIELDMAT` | Financial | 18.17.7.355 | Local | Inputs | Arguments | General |
| `Z.TEST` | Statistical | Extension | Local | Inputs | Arguments | Scan |
| `ZTEST` | Compatibility | 18.17.7.356 | Local | Inputs | Arguments | General |

## Attribution for the standard names

```text
/*!
 * ECMA-376 predefined function names. The names below are the names of the predefined functions of
 * ECMA-376 Part 1, 5th edition (2016), 18.17.7.1 to 18.17.7.356, (c) Ecma International. They are
 * a derivative work under item (iv) of the Ecma copyright notice, and the Ecma terms below apply
 * to them, not the Apache License of @xlsx-editor.dev/core.
 *
 * COPYRIGHT NOTICE
 *
 * © Ecma International
 *
 * By obtaining and/or copying this work, you (the licensee) agree that you have read, understood,
 * and will comply with the following terms and conditions.
 *
 * This document may be copied, published and distributed to others, and certain derivative works
 * of it may be prepared, copied, published, and distributed, in whole or in part, provided that
 * the above copyright notice and this Copyright License and Disclaimer are included on all such
 * copies and derivative works. The only derivative works that are permissible under this Copyright
 * License and Disclaimer are:
 *
 * (i) works which incorporate all or portion of this document for the purpose of providing
 * commentary or explanation (such as an annotated version of the document),
 *
 * (ii) works which incorporate all or portion of this document for the purpose of incorporating
 * features that provide accessibility,
 *
 * (iii) translations of this document into languages other than English and into different formats
 * and
 *
 * (iv) works by making use of this specification in standard conformant products by implementing
 * (e.g. by copy and paste wholly or partly) the functionality therein.
 *
 * However, the content of this document itself may not be modified in any way, including by
 * removing the copyright notice or references to Ecma International, except as required to
 * translate it into languages other than English or into a different format.
 *
 * The official version of an Ecma International document is the English language version on the
 * Ecma International website. In the event of discrepancies between a translated version and the
 * official version, the official version shall govern.
 *
 * The limited permissions granted above are perpetual and will not be revoked by Ecma
 * International or its successors or assigns.
 *
 * This document and the information contained herein is provided on an "AS IS" basis and ECMA
 * INTERNATIONAL DISCLAIMS ALL WARRANTIES, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY
 * WARRANTY THAT THE USE OF THE INFORMATION HEREIN WILL NOT INFRINGE ANY OWNERSHIP RIGHTS OR ANY
 * IMPLIED WARRANTIES OF MERCHANTABILITY OR FITNESS FOR A PARTICULAR PURPOSE.
 */
```
