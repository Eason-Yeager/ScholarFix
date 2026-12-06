#!/usr/bin/env python3
"""Repair agriculture.1docx.docx: fix data/wording inconsistencies and
structure/style issues (categories 二 and 三 from review)."""

import shutil, zipfile, sys, re
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = "/Users/chengyiming/Desktop/agriculture.1docx.docx"
WORK = "/Users/chengyiming/ComateProjects/清华nlp/agriculture_work.docx"
OUT = "/Users/chengyiming/ComateProjects/清华nlp/agriculture_revised.docx"
shutil.copy(SRC, WORK)

doc = docx.Document(WORK)
body = doc.element.body
WP, WR, WT = qn('w:p'), qn('w:r'), qn('w:t')

def para_text(p):
    return ''.join(t.text or '' for t in p.iter(WT))

def unsafe(p):
    for tag in ('w:fldSimple', 'm:oMath', 'w:object', 'w:drawing', 'w:instrText'):
        if p.iter(qn(tag)) and next(p.iter(qn(tag)), None) is not None:
            return True
    return False

def set_para_text(p, new):
    """Collapse paragraph into its first run with new text, preserving that run's rPr."""
    if unsafe(p):
        return False
    runs = p.findall(WR)
    first = None
    for r in runs:
        if r.find(WT) is not None or r.find(qn('w:rPr')) is not None:
            first = r
            break
    if first is None:
        first = OxmlElement('w:r')
        p.insert(0, first)
    for r in runs:
        if r is not first:
            p.remove(r)
    # clear text of any nested runs elsewhere (hyperlinks etc.)
    for t in list(p.iter(WT)):
        if t.getparent() is not first:
            t.text = ''
    t = first.find(WT)
    if t is None:
        t = OxmlElement('w:t')
        first.append(t)
    t.set(qn('xml:space'), 'preserve')
    t.text = new
    return True

# ---------- pass 0: strip literal escaped-XML garbage ----------
cleaned = 0
for p in body.iter(WP):
    txt = para_text(p)
    if '<w:rPr>' in txt and '<w:t>' in txt:
        new = txt.split('<w:t>')[-1]
        if set_para_text(p, new):
            cleaned += 1
    elif '</w:r><w:r><w:t>' in txt:
        new = txt.replace('</w:r><w:r><w:t>', '')
        if set_para_text(p, new):
            cleaned += 1
print(f'pass0 cleaned paragraphs: {cleaned}')

# ---------- replacements ----------
R = [
# ==== abstract / keywords / title ====
("Exposure to Moving Average Temperature and the Risk of Illness Among Rural Households in China: The Moderating Roles of Drinking Water and Sanitation Facilities and Household Economic Burden",
 "Moving Average Temperature and Illness Risk Among Rural Households in China: The Moderating Roles of Drinking Water, Sanitation, and Economic Burden"),
("reanalysis dataset . We", "reanalysis dataset. We"),
("with an estimated coefficient of 0.045 for ln(OOP+1).In contrast",
 "with an estimated semi-elasticity of 0.045 for ln(OOP + 1), corresponding to approximately a 4.5% increase in out-of-pocket medical expenditure. In contrast"),
("However, the WBGT analysis indicated", "However, the wet-bulb temperature (Tw) analysis indicated"),
("temperature exposure -> household morbidity -> health expenditure",
 "temperature exposure → household morbidity → health expenditure"),
("risk                     of illness", "risk of illness"),
("climate adaptation; rural household livelihood resilience      ",
 "climate adaptation; rural household livelihood resilience"),
("Mediation analysis suggested that household illness accounts for approximately 60%",
 "Descriptive mediation analysis suggested that household illness accounts for approximately 60%"),
# ==== H3a corrupted block ====
("H3a: Household illness acts as a mediating mechanism through which a higher 28-day moving average temperatH3a: Household illness serves as a mediating mechanism through which a higher 28-day moving average temperature prior to the survey is associated with increased out-of-pocket medical expenditure in the same four-week period. healthcare burden. They may reduce the health impacts of heat (i.e. the risk of illness) and thus reduce the increased healthcare demand that households face in response to health shocks. The net effect of this would be a relatively smaller increase in out of pocket healthcare expenditure due to rising temperatures. We propose:",
 "H3a: Household illness serves as a mediating mechanism through which a higher 28-day moving average temperature prior to the survey is associated with increased out-of-pocket medical expenditure in the same four-week period. Drinking water and sanitation facilities may also reduce the healthcare burden associated with temperature: they may reduce the health impacts of heat (i.e., the risk of illness) and thus reduce the increased healthcare demand that households face in response to health shocks. The net effect would be a relatively smaller increase in out-of-pocket healthcare expenditure due to rising temperatures. We propose:"),
# ==== headings / numbering ====
("2.Literature Review and Research Hypotheses", "2. Literature Review and Research Hypotheses"),
(" 2.4 Literature Review", "2.4 Research Gaps"),
("Materials and Methods", "3. Materials and Methods"),
(" 3.5 Baseline and Moderation Models", "3.5 Baseline and Moderation Models"),
("5.Conclusions, Limitations, and Future Research", "5. Conclusions, Limitations, and Future Research"),
("6. Policy Implications", "5.3 Policy Implications"),
# ==== 2.4 register ====
("The existing literature has gone some way to understanding the risk of illness and the economic implications of that risk by looking at temperature exposure, the level of infrastructure protection and household level risk responses. For rural households in China there are three issues that are interrelated which need to be explored further.",
 "The existing literature has advanced the understanding of illness risk and its economic implications by examining temperature exposure, infrastructure protection, and household-level risk responses. For rural households in China, three interrelated issues merit further exploration."),
("First of all the different exposure indicators provide complementary evidence, though they have very different time frames and different interpretations. With household surveys using retrospective illness records you can look at the health risks associated with actual air temperature, deviations from the seasonal norm and heat/humidity exposure (the latter being based on the temporal association between exposure and outcome) and that helps to clarify the implications of the various exposure indicators and the relevance of the findings.",
 "First, the different exposure indicators provide complementary evidence, although they differ in time frame and interpretation. Household surveys with retrospective illness records allow the health risks associated with actual air temperature, deviations from the seasonal norm, and heat/humidity exposure to be examined on a temporal basis consistent with the outcome window, which helps clarify the implications of the various exposure indicators and the relevance of the findings."),
("Secondly, whilst the general health benefits of infrastructure and the propensity of residents to carry out improvements are well documented, this does not in any way address the question of whether such infrastructure actually reduces the health risks associated with temperature. Previous work that has combined meteorological data with drinking water and sanitation interventions has largely been in the area of childhood diarrhea [28–30] and the research on rural toilet renovation has been focused on willingness to pay and the conditions of participation. Extending these perspectives to look at a wider range of recent morbidity outcomes in rural households in China would provide a much more complete picture of the value of living infrastructure for climate adaptation.",
 "Second, although the general health benefits of infrastructure and residents' propensity to adopt improvements are well documented, it remains unclear whether such infrastructure reduces the health risks associated with temperature. Previous work combining meteorological data with drinking water and sanitation interventions has largely focused on childhood diarrhea [28–30], and research on rural toilet renovation has centered on willingness to pay and participation conditions. Extending these perspectives to a wider range of recent morbidity outcomes among rural households in China would provide a more complete picture of the value of living infrastructure for climate adaptation."),
("Thirdly, whilst there have been studies looking at the impact of health pressures and resource conditions on rural household livelihoods, it's not at all obvious whether infrastructure will in fact reduce the health care burden associated with temperature. To answer that question you need to bring together the specific exposures, the morbidity and the contemporaneous expenditure. You need to have that in a single framework in order to be able to assess whether health protection is in fact economic protection and to be able to work out what role the infrastructure is playing in reducing the health care burden on the household.",
 "Third, although studies have examined the impact of health pressures and resource conditions on rural household livelihoods, it remains unclear whether infrastructure reduces the healthcare burden associated with temperature. Answering this question requires combining specific exposures, morbidity, and contemporaneous expenditure within a single framework, in order to assess whether health protection is also economic protection and to identify the role infrastructure plays in reducing the household healthcare burden."),
("This paper looks at three things: the time relationship between exposure and outcomes, the health buffering effects of infrastructure and the relationship between illness and health care spending. It also looks at household composition and pre-existing economic resources as a way of explaining the variation in these relationships.",
 "This paper addresses three issues: the temporal relationship between exposure and outcomes, the health-buffering effects of infrastructure, and the relationship between illness and healthcare spending. It also considers household composition and pre-existing economic resources as potential sources of variation in these relationships."),
# ==== 3.x register / wet-bulb rename ====
("Four week average temperature exposure is the indicator that represents the overall temperature exposure experienced by the household during the disease recall period. The four week window was used in this study to match the CHNS disease recall period of \"illnesses in the four weeks prior to the survey\" rather than adopt 28 days as a general threshold to distinguish between short term and long term temperature exposure.",
 "This four-week average temperature exposure represents the overall temperature exposure experienced by the household during the illness recall period. The four-week window was adopted to match the CHNS recall period of \"illnesses in the four weeks prior to the survey\", rather than as a general threshold for distinguishing short-term from long-term temperature exposure."),
("The core relative exposure indicator `temp_anomaly_28` is the arithmetic mean of the daily mean temperature anomalies for the 28 full days prior to the survey date. It's in degrees C. A positive value means the temperatures over that 28 day period were above the historical average, a negative value means they were below the historical average.",
 "The core relative exposure indicator temp_anomaly_28 is the arithmetic mean of the daily mean temperature anomalies over the 28 full days prior to the survey date, expressed in degrees Celsius. A positive value indicates that temperatures over the 28-day period were above the historical average, and a negative value indicates that they were below the historical average."),
("To look at any possible asymmetry between the heat and cold exposure we calculated the mean intensity of the positive anomalies and the mean intensity of the absolute value of the negative anomalies over the 28 day window.",
 "To examine possible asymmetry between heat and cold exposure, we calculated the mean intensity of positive anomalies and the mean intensity of the absolute value of negative anomalies over the 28-day window."),
("These are expressed as the daily average intensity over the 28 day time window. Using the average rather than the cumulative sum is just a change of scale, it doesn't affect the interpretability of the daily estimated temperature effect.",
 "These indicators are expressed as the daily average intensity over the 28-day window. Using the average rather than the cumulative sum is a rescaling that does not affect the interpretation of the estimated daily temperature effect."),
("To assess sensitivity to the exposure time window we used the same method to calculate daily anomalies. We constructed anomaly indices for 7 day, 14 day and days 29-56 prior to the survey date as well as for days 1-28 post survey date. The post survey indices formed the control group as future weather would not be expected to have any impact on disease that had already occurred prior to the survey.",
 "To assess sensitivity to the exposure time window, daily anomalies were calculated using the same method. Anomaly indices were constructed for 7-day and 14-day windows and for days 29–56 prior to the survey date, as well as for days 1–28 after the survey date. The post-survey indices served as a placebo control, as future weather should not affect illness that occurred before the survey."),
("These indicators provide a measure of duration, frequency and peak intensity from two complementary points of view and so we estimate them separately in different model specifications rather than together.",
 "These indicators capture duration, frequency, and peak intensity from complementary perspectives; they are therefore estimated separately in different model specifications rather than jointly."),
("To capture the superimposed effect of humidity on the temperature-related health risks we constructed a 28 day moving average of Wet Bulb Globe Temperature (WBGT) based on the ERA5 daily mean temperature and relative humidity. We used the standard approximation formula of Stull [31] to calculate wet-bulb temperature. The WBGT itself is calculated using the standard WBGT formula which incorporates both the natural wet-bulb and dry-bulb components. This index was used as the exposure surrogate in the mechanistic analysis in Section 4.6.3.",
 "To capture the superimposed effect of humidity on temperature-related health risks, we constructed a 28-day moving average of wet-bulb temperature based on the ERA5 daily mean temperature and relative humidity, using the standard approximation formula of Stull [31]. Because wet-bulb temperature incorporates evaporative cooling and humidity without requiring the black-globe radiation measurement needed for the full wet-bulb globe temperature index, it serves as a practical heat-stress proxy. This index was used as the exposure surrogate in the mechanistic analysis in Section 4.6.3."),
("Standard errors are clustered at the neighborhood level", "Standard errors are clustered at the community level"),
("If rising temperatures or positive tIf rising temperatures or positive temperature anomalies increase the risk of illness",
 "If rising temperatures or positive temperature anomalies increase the risk of illness"),
# ==== WBGT → wet-bulb temperature (Tw) renaming, ordered ====
("Wet-Bulb Globe Temperature (WBGT)", "Wet-Bulb Temperature (Tw)"),
("Wet Bulb Globe Temperature (WBGT)", "Wet-Bulb Temperature (Tw)"),
("wet-bulb globe temperature (WBGT)", "wet-bulb temperature (Tw)"),
("WBGT", "Tw"),
# ==== results numbers ====
("the slope for cold is 0.0112 per degree Celsius (p=0.004), and for hot is 0.0181 per degree Celsius",
 "the slope for cold is 0.0105 per degree Celsius (p=0.004), and for hot is 0.0175 per degree Celsius"),
# ==== Table 3 row labels (terminology) ====
("Average Temperature + Year Effect", "28-day average temperature + year fixed effects"),
("Average Temperature + Annual and Monthly Effects", "28-day average temperature + annual and monthly fixed effects"),
("Temperature outliers + Year effect", "Temperature anomaly + year fixed effects"),
("Temperature outliers + annual and monthly effects", "Temperature anomaly + annual and monthly fixed effects"),
("Normalized temperature anomaly", "Standardized temperature anomaly"),
("30-Year Historical Outliers", "Temperature anomaly, 1974–2003 baseline"),
# ==== Table 5 note FE ====
("All models include individual and annual fixed effects, province-year trends, and all control variables.",
 "All models include household and year fixed effects, province-year linear trends, and all control variables."),
# ==== Table 9 rows ====
("Temperature anomaly on the 28th", "28-day temperature anomaly"),
# ==== Table 18 row ====
("Temperature outliers—ratio of expenditure to income", "28-day temperature anomaly — expenditure-to-income ratio"),
# ==== 4.4 register + corrupted placebo paragraph ====
("We looked at robustness by using alternative health outcomes and temperature measures. When we substituted the incidence rate with the number of sick members in the household or the household prevalence of illness, the average temperature coefficient was positive. The level of statistical significance of that coefficient varied however across the different outcomes. In contrast the temperature anomaly coefficients were not statistically significant for either of the alternative outcomes. So the association with actual temperature was more consistent across the different outcomes than the association with temperature anomalies.",
 "Robustness was assessed using alternative health outcomes and temperature measures. When the incidence dummy was replaced with the number of ill household members or the household illness rate, the average temperature coefficient remained positive, although its statistical significance varied across outcomes. In contrast, the temperature anomaly coefficients were not statistically significant for either alternative outcome. The association with actual temperature was therefore more consistent across outcomes than the association with temperature anomalies."),
("To check whether the core estTo assess whether the core estimates reflect true climate exposure rather than spurious spatial correlations, a random spatial placebo test was conducted using Young's [19] permutation inference approach.",
 "To assess whether the core estimates reflect true climate exposure rather than spurious spatial correlations, a random spatial placebo test was conducted using Young's [19] permutation inference approach."),
("this procedure was repeated 1,000 times to generate an empirical zero distribution of the placebo coefficients.istribution and how it compares to the actual estimates.",
 "this procedure was repeated 1,000 times to generate an empirical null distribution of the placebo coefficients, which was then compared with the actual estimate."),
# ==== 4.3.5 corrupted sentence ====
("The figures in Table 8 show the immediate temp exposure cTable 8 reports the immediate temperature exposure coefficient as 0.0141",
 "Table 8 reports the immediate temperature exposure coefficient as 0.0141"),
# ==== Table 12 note reference ====
("The actual estimate (0.0084) is taken from column (2) of Table 2.",
 "The actual estimate (0.0084) is taken from the baseline specification with annual and monthly fixed effects in Table 3."),
# ==== toilet terminology in tables ====
("Average Temperature × Toilet Usage × Density of Medical Facilities",
 "Average temperature × indoor flush toilet × county medical facility density"),
("Average Temperature × Water Sources × Density of Healthcare Facilities",
 "Average temperature × improved drinking water source × county medical facility density"),
("Average Temperature × Number of Toilets", "Average temperature × indoor flush toilet"),
("Average Temperature × Number of Restrooms × Northern Regions", "Average temperature × indoor flush toilet × northern region"),
("Cold (≤10°C) × Toilet", "Cold (≤10°C) × indoor flush toilet"),
("Mild (10–25°C) × Restroom", "Mild (10–25°C) × indoor flush toilet"),
("High temperature (>25°C) × restroom", "High temperature (>25°C) × indoor flush toilet"),
("Figure B: Infrastructure Interaction (Restroom)", "Panel B: Infrastructure interaction (indoor flush toilet)"),
("Current Temperature × Restroom", "Immediate temperature × indoor flush toilet"),
# ==== 4.6.1 margins + mediation caveat ====
("(generalized margin, p &lt; 0.01)", "(extensive margin, p < 0.01)"),
("(generalized margin, p < 0.01)", "(extensive margin, p < 0.01)"),
("Generalized Marginal—Pr(OOP &gt; 0), Logit Marginal Effect", "Extensive margin — Pr(OOP > 0), logit marginal effect"),
("Dense Margin — ln(OOP + 1) | OOP &gt; 0", "Intensive margin — ln(OOP + 1) | OOP > 0"),
("there is a 4.5% increase in short-term precautionary OOP medical expenditure (ln(OOP+1) coefficient = 0.045, p &lt; 0.01)",
 "there is a 4.5% increase in short-term precautionary out-of-pocket medical expenditure (semi-elasticity: ln(OOP + 1) coefficient = 0.045, p < 0.01)"),
("confirming that the economic burden of temperature exposure primarily arises from households incurring defensive medical expenditure in response to illness.",
 "confirming that the economic burden of temperature exposure primarily arises from households incurring defensive medical expenditure in response to illness. Because illness and expenditure are measured over the same retrospective window, this decomposition is descriptive rather than a formal causal mediation analysis."),
# ==== 4.6.2 IV: clustering + hedging ====
("as an instrumental variable for household sanitation facilities in an IV-2SLS model.",
 "as an instrumental variable for household sanitation facilities in an IV-2SLS model. Because the instrument varies at the provincial level, standard errors for the IV estimates are clustered at the provincial level."),
("suggesting that exogenous policy-driven facility upgrades can reduce the increase in out-of-pocket expenditure from rising temperatures by 8.5 percentage points.",
 "suggesting that policy-driven facility upgrades under exogenous policy variation more than fully offset the estimated temperature-related increase in out-of-pocket expenditure under the IV specification."),
("The values in parentheses are robust standard errors calculated using community-level clustering. Column (1) presents estimates with household fixed effects; Column (2) uses the intensity of provincial “Toilet Revolution” policies as an instrumental variable for household sanitation facilities (two-stage least squares).",
 "The values in parentheses are standard errors clustered at the community level for Column (1) and at the provincial level for the IV specification in Column (2). Column (1) presents estimates with household fixed effects; Column (2) uses the intensity of provincial “Toilet Revolution” policies as an instrumental variable for household sanitation facilities (two-stage least squares)."),
# ==== 4.6.3 WBGT text numbers ====
("For each one-unit increase in 28-day Tw, the incidence rate rose by approximately 1.9 percentage points, and out-of-pocket medical costs increased by about 8.2% (coefficients of 0.019 and 0.008, respectively). This impact is roughly 2.5 times greater than that implied by dry-bulb temperature alone.",
 "For each one-unit increase in 28-day wet-bulb temperature, the incidence rate rose by approximately 1.9 percentage points (coefficient of 0.019, versus 0.008 for dry-bulb temperature), and out-of-pocket medical costs increased by about 8.2% (coefficient of 0.082 for ln(OOP + 1)). These estimates are roughly twice as large as those implied by dry-bulb temperature alone (0.082 versus 0.045 for out-of-pocket expenditure, and 0.019 versus 0.008 for incidence)."),
("Incidence / ln(out-of-pocket costs + 1)", "Incidence rate; OOP semi-elasticity 0.082 (see text)"),
("Tw refers to the 28-day moving average wet-bulb globe temperature calculated based on ERA5 temperature and relative humidity.",
 "Tw refers to the 28-day moving average wet-bulb temperature calculated from ERA5 temperature and relative humidity using the Stull [31] approximation."),
# ==== 4.6.5 corrupted ====
("The temp anomaly x indooThe interaction between temperature anomaly and indoor flush toilet was not significant",
 "The interaction between temperature anomaly and indoor flush toilet was not significant"),
# ==== conclusions corruption + register ====
("CHNS 2004-2018 household panel data with ERA5 climate data to examine the association between the 28-day moving average temperature prior to the survey and the risk of illness in rural Chinese households. It further investigates the health buffering effects of water and sanitation facilities and the related economic implications. The main findings are as follows. as follows.",
 "This study matched CHNS 2004–2018 household panel data with ERA5 climate data to examine the association between the 28-day moving average temperature prior to the survey and the risk of illness among rural Chinese households. It further investigated the health-buffering effects of water and sanitation facilities and the related economic implications. The main findings are as follows."),
("Secondly，both indoor flush toilets", "Second, both indoor flush toilets"),
("a fully functional WASH service.ly, the results on out-of-pocket",
 "a fully functional WASH service. Third, the results on out-of-pocket"),
("Under the assumptions of instrumental variable correlation and exclusion, the IV-2SLS results based on the intensity of the 'Toilet Revolution' policy also support the finding that improvements in sanitation facilities driven by policy will reduce medical expenditure.",
 "Under the assumptions of instrumental variable relevance and exclusion, the IV-2SLS results based on the intensity of the 'Toilet Revolution' policy are consistent with the finding that policy-driven improvements in sanitation facilities reduce medical expenditure; because the instrument varies at the provincial level, these estimates should be interpreted as suggestive rather than definitive causal evidence."),
# ==== policy section corruption ====
("Thirdly, assessments of rural infrastructure and climate adaptation investment should take into account the medical burden that adThirdly, assessments of rural infrastructure and climate adaptation investments should consider the medical burden that adequate sanitation facilities can prevent.",
 "Third, assessments of rural infrastructure and climate adaptation investments should take into account the medical burden that adequate sanitation facilities can prevent."),
]

all_paras = list(body.iter(WP))
report = []
for old, new in R:
    hits = 0
    for p in all_paras:
        txt = para_text(p)
        if old in txt:
            if set_para_text(p, txt.replace(old, new)):
                hits += 1
    report.append((hits, old[:70]))

missed = [o for h, o in report if h == 0]
print(f'replacements applied: {sum(h for h,_ in report)}/{len(R)}')
for o in missed:
    print('  MISSED:', o)

# global Figure A/B → Panel A/B (after specific fixes)
g_hits = 0
for p in all_paras:
    txt = para_text(p)
    if 'Figure A' in txt or 'Figure B' in txt:
        new = txt.replace('Figure A', 'Panel A').replace('Figure B', 'Panel B')
        if set_para_text(p, new):
            g_hits += 1
print(f'Figure→Panel paragraphs: {g_hits}')

# US spelling
s_hits = 0
for p in all_paras:
    txt = para_text(p)
    if 'hospitalisation' in txt.lower():
        new = txt.replace('hospitalisations', 'hospitalizations').replace('Hospitalisations', 'Hospitalizations')
        if set_para_text(p, new):
            s_hits += 1
print(f'spelling paragraphs: {s_hits}')

doc.save(OUT)
print('saved:', OUT)

# repack document.xml into a clean copy (python-docx save already writes valid zip)
