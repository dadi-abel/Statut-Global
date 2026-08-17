/* Adapted from AB15003_Metrics.sas (dadi-abel/Statut-Global), lines ~514-589.
   Original read an ARISGLOBAL "Query Listings Report" Excel export (DQUERY) and
   split queries by status, computing an Age_Days1 numeric from a text column,
   then counted open queries overall and open queries aged past 30 days, per
   site, with a Total row appended. Substitution: the Excel PROC IMPORT / libname
   xls read is replaced with a small inline DQUERY dataset shaped like the
   export; the aging + per-site-count + Total-row logic is unchanged from the
   original script. */

data DQUERY;
	length site $10 Location $20 Subject_Id_ $10 event $20 page $10 field $20
	       query_type $20 Status $10 Query_Comments $40 Age_Days $5;
	input site $ Subject_Id_ $ Status $ query_type & $20. Age_Days $;
	datalines;
1001 1001-001 Open     Manual-alert 5
1001 1001-002 Open     Auto-alert   45
1001 1001-003 Answered Manual-alert 12
1002 1002-001 Open     Auto-alert   31
1002 1002-002 Answered Manual-alert 3
;
run;

proc sql;
	create table DQUERY2 as
	select site, Subject_Id_, Status, query_type, input(Age_Days,4.) as Age_Days1
	from DQUERY;
quit;

/* NUMBER 1 : Number of open queries */
Data Open_queries;
set DQUERY2;
where Status = "Open";
run;

proc sql ;
	create table Open_quieries1 as
	select distinct Site,count(Status)as Number_of_open_queries
	from Open_queries
	group by Site;
run;

proc sql ;
create table Total_Open_Queries as
select sum(Number_of_open_queries) as Number_of_open_queries
from Open_quieries1;
quit;
DATA Total_Open_Queries1;
Set  Total_Open_Queries;
site = "Total";
RUN;
DATA Open_quieries2;
Set Open_quieries1 Total_Open_Queries1;
Run;

/* NUMBER 1Bis : Number of open queries > than 30 days */
Data Open_queries3;
set DQUERY2;
where Status = "Open" and Age_Days1 > 30;
run;

proc sql ;
	create table Open_quieries_301 as
	select distinct Site,count(Status)as Number_of_open_queries30
	from Open_queries3
	group by Site;
run;

proc sql ;
create table Total_Open_Queries_30 as
select sum(Number_of_open_queries30) as Number_of_open_queries30
from Open_quieries_301;
quit;
DATA Total_Open_Queries_301;
Set  Total_Open_Queries_30;
site = "Total";
RUN;
DATA Open_quieries302;
Set Open_quieries_301 Total_Open_Queries_301;
Run;

proc print data=Open_quieries2 noobs;
	title "Open queries by site, with Total row (t004, adapted from AB15003_Metrics.sas)";
run;

proc print data=Open_quieries302 noobs;
	title "Open queries aged over 30 days, by site";
run;
