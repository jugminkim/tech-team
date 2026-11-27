select cat, count(*) as n, round(avg(case when pr >= 1000 then pr else null end)) as price
from (
  select case
    when medfee_nm ~ '(인플루엔자|플루|독감)' then 'flu'
    when medfee_nm ~ '(비타|아스코르빈|콜레칼시|비타민)' then 'vitamin'
    when medfee_nm ~ '(수액|포도당|생리식염|링거|하트만|염화나트륨|덱스트로)' then 'fluid'
    when medfee_nm ~ '(대상포진|조스타|싱그릭스)' then 'shingles'
    when medfee_nm ~ '(폐렴구균|프리베나|뉴모|박스누베)' then 'pneumo'
    when medfee_nm ~ '(알레르기)' then 'allergy'
    else 'other' end as cat,
    coalesce(nullif(base_amt,0), nullif(user_amt,0), nullif(use_amt,0), 0) as pr
  from h2opd_doct_ord
  where ord_ymd >= to_char(date_trunc('month', now()),'YYYYMMDD')
    and ord_ymd <  to_char(date_trunc('month', now()),'YYYYMMDD')
) t
where cat <> 'other'
group by cat
