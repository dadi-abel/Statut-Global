/* Adapted from AB15003_Metrics.sas (dadi-abel/Statut-Global), lines ~1189-1263.
   Original read AB15003.rep_ae (an ARISGLOBAL adverse-event export) and flagged
   date inconsistencies: AE end date before start date, or an AE marked "ongoing"
   that nonetheless has an end date recorded. Substitution: rep_ae libname read
   replaced with a small inline AE dataset shaped like the original columns;
   the date-parsing (compress + cats + input date9.) and the flagging CASE logic
   are unchanged from the original script. */

data AE;
	length SUBJID $10 AESPID $10 AETERM $30 AESTDTC $11 AEENDTC $11 AEONGO $3 AESER $3;
	input SUBJID $ AESPID $ AETERM $ AESTDTC $ AEENDTC $ AEONGO $ AESER $;
	datalines;
1001-001 AE01 Headache 01-JUL-2021 03-JUL-2021 No No
1001-001 AE02 Nausea 10-JUL-2021 . Yes No
1001-002 AE03 Injection-site-reaction 12-JUL-2021 08-JUL-2021 No No
1002-001 AE04 Fatigue 01-AUG-2021 15-AUG-2021 Yes No
1002-002 AE05 Dizziness 03-AUG-2021 . No Yes
;
run;

/*NUMBER 0 : Number of AE */
proc sql noprint;
	select count(*) into: AE
	from AE
	;
run;
%put &AE;

/*NUMBER 1 : Number of AE serious*/
proc sql noprint;
	select count(*) into: AE_SER
	from AE
	where upper(AESER)='YES';
run;
%put &AE_SER;

/*NUMBER 2 : Number of AE ONGOING*/
proc sql noprint;
	select count(*) into: AE_ONGO
	from AE
	where upper(AEONGO)='YES';
run;
%put &AE_ONGO;

/*Check 1 : Start date after end date / end date before start date*/
data CHECK1 ;
	set AE;
	STARTDATE = compress(AESTDTC,'-');
	if length(STARTDATE)=8 then STARTDATE_D = cats('0',STARTDATE);
	else STARTDATE_D = STARTDATE;
	attrib STARTDATE_DD format=date9. label="CREATED ON";
	STARTDATE_DD = input ( STARTDATE_D, date9.);

	ENDDATE = compress(AEENDTC,'-');
	if length(ENDDATE)=8 then ENDDATE_D = cats('0',ENDDATE);
	else ENDDATE_D = ENDDATE;
	attrib ENDDATE_DD format=date9. label="CREATED ON";
	ENDDATE_DD = input ( ENDDATE_D, date9.);
run;

/*Harmonize date*/
proc sql;
	create table AE2 as
	select SUBJID, AESPID, AETERM, STARTDATE_DD as AESTART, ENDDATE_DD as AEEND, AEONGO, AESER
	from CHECK1;
quit;

proc sql;
	create table AE5 as
	select a.*,
	case
				when AESTART is not null and AEEND is not null and (AESTART> AEEND) then  'Start date before end date'
				when AEEND is not null and (AEEND < AESTART) then 'End date before start date'
				when AEEND is not null and AEONGO='Yes' then 'AE has an end date, but ongoing is ticked'
				end as FLAG

	from
	AE2 a
	;
quit;

proc print data=AE5 label noobs;
	title "AE date-consistency flags (t002, adapted from AB15003_Metrics.sas)";
run;
