/* Simulated promo flags for 60 stores, with the column names from the promo sheet. */
data promo_activity;
length Competitor_Oct_Promo Competitor_Nov_Promo $ 12;
do i = 1 to 60;
  if mod(i, 3) = 0 then Competitor_Oct_Promo = "有促销"; else Competitor_Oct_Promo = "无促销";
  if mod(i, 4) = 0 then Competitor_Nov_Promo = "有促销"; else Competitor_Nov_Promo = "无促销";
  output;
end;
run;

/* As written in the current script: both tests read the October column. */
data before;
set promo_activity;
if Competitor_Oct_Promo = "有促销"  or Competitor_Oct_Promo = "有促销" then Competitor_Promo = "有促销";
else Competitor_Promo = "无促销";
run;

/* With the second test reading the November column. */
data after;
set promo_activity;
if Competitor_Oct_Promo = "有促销"  or Competitor_Nov_Promo = "有促销" then Competitor_Promo = "有促销";
else Competitor_Promo = "无促销";
run;

title "before: Competitor_Promo";
proc freq data = before; tables Competitor_Promo; run;
title "after: Competitor_Promo";
proc freq data = after; tables Competitor_Promo; run;
