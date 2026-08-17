/* Adapted from Efficacy_Parameters.sas (dadi-abel/Statut-Global), lines ~148-217.
   Original double-transposed a per-visit efficacy score table (HAMD, Flushes,
   Pruritus, FSS, FIS scales) so weeks became columns, then used an explicit
   ARRAY over the transposed varlist to compute a percent-evolution-from-baseline
   for each week (W004, W008, ... Final_Visit). Substitution: the metrics.
   REP_NORMALIZED_DATA libname read is replaced with a small inline long-format
   dataset shaped like it (subject, scale, visit week, score); the two-step
   PROC TRANSPOSE and the array-driven percent-change computation are unchanged
   from the original script. */

data REP_NORMALIZED_DATA;
	length SUBJID $10 SUBJEVENTNAME $12 Handicaps $10;
	input SUBJID $ SUBJEVENTNAME $ Handicaps $ Score;
	datalines;
1001-001 Baseline HAMD 22
1001-001 W004     HAMD 18
1001-001 W008     HAMD 14
1001-001 W012     HAMD 10
1001-002 Baseline HAMD 20
1001-002 W004     HAMD 19
1001-002 W008     HAMD 17
1001-002 W012     HAMD 15
;
run;

proc sort data=REP_NORMALIZED_DATA out=abc;
by subjid SUBJEVENTNAME;
run;

proc transpose data=abc out=xyz(drop=_label_);
by subjid Handicaps;
var Score;
id SUBJEVENTNAME;
idlabel SUBJEVENTNAME;
run;

data final1;
set xyz;
run;

PROC CONTENTS DATA=final1 OUT=contents noprint;
RUN;
proc sql noprint;
 select name into :varlist separated by ' '
 from contents
 order by varnum
 ;
quit;
%put &varlist.;

/* Percent evolution from baseline, one array pass over every transposed
   visit column -- this is the technique from the original script. */
data final2;
set final1;
array variables {*} &varlist. ;
W004_Evolution_Rate = put((W004-Baseline)/Baseline, percentn7.0) ;
W008_Evolution_Rate = put((W008-Baseline)/Baseline, percentn7.0) ;
W012_Evolution_Rate = put((W012-Baseline)/Baseline, percentn7.0) ;
run;

proc print data=final2 noobs;
	title "Percent evolution from baseline per subject (t005, adapted from Efficacy_Parameters.sas)";
run;
