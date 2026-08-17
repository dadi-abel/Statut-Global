/* Adapted from AB15003_Metrics.sas (dadi-abel/Statut-Global), lines ~159-241.
   Original joined ARISGLOBAL EDC visit exports (AB15003.REP_VD, AB15003.REP_RANDOMIZATION)
   against an IWRS patient-number export to flag potential screen failures --
   patients screened more than 16 days ago with no randomization date on file.
   Substitution: REP_VD / REP_RANDOMIZATION / IWRS libname reads replaced with small
   inline datalines shaped like the exported columns; core join + date-diff + flag
   logic is unchanged from the original script. */

data REP_VD;
	length SUBJID $10 STUDYID $10 COUNTRYID $2 VISPER $3 SUBJEVENTNAME $20 VSDAT $10;
	input STUDYID $ COUNTRYID $ SUBJID $ VISPER $ SUBJEVENTNAME $ VSDAT $;
	datalines;
AB15003 FR 1001-001 Yes Screening 01-JUL-2021
AB15003 FR 1001-002 Yes Screening 15-JUL-2021
AB15003 FR 1001-003 Yes Screening 20-JUL-2021
AB15003 DE 1002-001 Yes Screening 05-JUL-2021
AB15003 DE 1002-002 Yes Screening 10-JUL-2021
;
run;
PROC SORT DATA=REP_VD; BY SUBJID; RUN;

data REP_RANDOMIZATION;
	length SUBJID $10 DSSTDAT $10;
	input SUBJID $ DSSTDAT $;
	datalines;
1001-001 05-JUL-2021
1002-001 08-JUL-2021
;
run;
PROC SORT DATA=REP_RANDOMIZATION; BY SUBJID; RUN;

data IWRS;
	length Patient_number $10 Visit $20 Findings_name $20;
	input Patient_number $ Visit $ Findings_name $;
	datalines;
1001-001 RANDOMISATION posology
1002-001 RANDOMISATION posology
;
run;

/* Site lookup mirrors what BRANDO derives from ENROLL in the original script */
data SCREENED;
	length Site $10 Screening_ID_ $10;
	input Site $ Screening_ID_ $;
	datalines;
1001 1001-001
1001 1001-002
1001 1001-003
1002 1002-001
1002 1002-002
;
run;

/*** FAIRE UNE JOINTURE ENTRE REP_VD ET REP_RANDO ***/
PROC SQL;
CREATE TABLE REP_VD_RANDO AS
SELECT A.*, B.DSSTDAT
FROM REP_VD AS A
LEFT JOIN REP_RANDOMIZATION AS B
ON A.SUBJID = B.SUBJID;
QUIT;

/* Number screen failed patient */
DATA REP_VD_RANDO1;
SET REP_VD_RANDO;
VSDAT1= INPUT(COMPRESS(VSDAT, "-"),date9.);
FORMAT VSDAT1 DATE9.;
Diff = intck('day', VSDAT1, '01AUG2021'd);   /* fixed reference date so the bundle is reproducible */
WHERE DSSTDAT ='';
RUN;

/*MAKE A JOIN BETWEEN REP_VD_RANDO IWRS AND BRANDO*/
PROC SQL ;
CREATE TABLE REP_VD_RANDO2 AS
SELECT  DISTINCT A.STUDYID, A.COUNTRYID, C.Site, A.SUBJID, B.Patient_number, A.VISPER, A.VSDAT1,
A.DSSTDAT, A.Diff
FROM REP_VD_RANDO1 AS A
LEFT JOIN IWRS AS B
ON A.SUBJID = B.Patient_number
LEFT JOIN SCREENED AS C
ON A.SUBJID = C.Screening_ID_;
quit;

/*SCREEN FAILURE PATIENT DETECTION */
DATA BRANDO1 (KEEP = Site SUBJID Patient_number VSDAT1 Diff SCR_FAIL);
SET REP_VD_RANDO2 ;
IF SUBJID NE Patient_number
AND Diff > 16
THEN SCR_FAIL = 'Yes';
ELSE SCR_FAIL = 'No';
LABEL SCR_FAIL = 'Detected a Potential Screen Failure';
LABEL Patient_number = 'Patient Number (IWRS)';
LABEL Diff = 'Number Of Day Between Date Of visit Of Screening and Today';
LABEL SUBJID = 'Patient Number (eCRF)';
LABEL VSDAT1 = 'Date Of visit Of Screening';
RUN;

/*COUNT THE NUMBER OF SCREEN FAILURE PATIENT*/
proc sql ;
	create table scr_failed_patient as
	select distinct Site, count(SCR_FAIL) as Detected_Screen_Failed_Patient
	from BRANDO1
	group by Site;
run;

proc print data=BRANDO1 label noobs;
	title "Screen failure detection (t001, adapted from AB15003_Metrics.sas)";
run;

proc print data=scr_failed_patient noobs;
	title "Screen-failed patient count by site";
run;
