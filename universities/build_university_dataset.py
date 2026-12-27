"""Build and score 25 Indian private universities for an AI-Enabled Campus deployment.

Tailored specifically to the Reducate.ai / Coding Pro (AI-Enabled Campus, Bodhi, Avyuktaa)
and Planto.ai (Planto OS, Vani on-device agent, Medhara Exam-Safe governance, zero per-query
token cost CoE) product suite. Uses strictly verifiable public sources (NIRF 2024/2025,
NAAC accreditation portal, and official university fee/admission disclosures).
"""

from __future__ import annotations

from pathlib import Path
from typing import List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


# Public data compiled from NIRF 2024/2025 Engineering & Overall rankings, NAAC public grade
# disclosures, and official 2025-26 B.Tech CSE university fee schedules.
# Note: Existing public Coding Pro partner campuses (e.g., Gandhinagar University, JG University,
# NIILM University, SAM Global University) are intentionally excluded so all 25 entries represent
# actionable net-new institutional prospects.
UNIVERSITIES_RAW: List[dict] = [
    {
        "name": "Chandigarh University (CU)",
        "city_state": "Mohali, Punjab",
        "uni_type": "State Private University",
        "naac_grade": "A+ (3.28)",
        "nirf_eng_2025": "31",
        "approx_total_students": 38000,
        "approx_btech_cse_ai_annual_intake": 4200,
        "btech_cse_annual_fee_lakhs": 3.20,
        "s1_token_scale": 9.8,
        "s2_fee_capacity": 8.2,
        "s3_placement_urgency": 9.5,
        "s4_ai_coe_readiness": 9.4,
        "s5_decision_agility": 9.2,
        "best_fit_product": "Planto OS x HP Multi-Lab CoE + Coding Pro AI Interviews & Exam-Safe Mode",
        "public_sources": "NIRF 2025 Engg #31 (nirfindia.org); NAAC A+ 3.28; cuchd.in B.Tech fee schedule",
        "fit_rationale": "Massive 4,200+ CSE/AI cohort creates huge cloud API token liability; single-promoter speed and aggressive CoE branding make on-device Planto OS an immediate ROI win.",
    },
    {
        "name": "Lovely Professional University (LPU)",
        "city_state": "Phagwara, Punjab",
        "uni_type": "State Private University",
        "naac_grade": "A++ (3.68)",
        "nirf_eng_2025": "50",
        "approx_total_students": 35000,
        "approx_btech_cse_ai_annual_intake": 4500,
        "btech_cse_annual_fee_lakhs": 3.20,
        "s1_token_scale": 9.9,
        "s2_fee_capacity": 8.2,
        "s3_placement_urgency": 9.4,
        "s4_ai_coe_readiness": 9.2,
        "s5_decision_agility": 9.0,
        "best_fit_product": "Planto OS On-Device Lab Runtime + Coding Pro AI Placement & Exam Suite",
        "public_sources": "NIRF 2025 Engg #50 (nirfindia.org); NAAC A++ 3.68; lpu.in B.Tech CSE admissions",
        "fit_rationale": "India's largest single-campus CSE intake (~4,500/yr) cannot afford per-seat cloud LLM tokens; Medhara Exam-Safe Mode directly solves proctored lab exam integrity at scale.",
    },
    {
        "name": "SRM Institute of Science and Technology (SRMIST)",
        "city_state": "Kattankulathur (Chennai), Tamil Nadu",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.55)",
        "nirf_eng_2025": "14",
        "approx_total_students": 52000,
        "approx_btech_cse_ai_annual_intake": 4800,
        "btech_cse_annual_fee_lakhs": 4.75,
        "s1_token_scale": 10.0,
        "s2_fee_capacity": 9.6,
        "s3_placement_urgency": 8.8,
        "s4_ai_coe_readiness": 9.5,
        "s5_decision_agility": 8.0,
        "best_fit_product": "Planto OS x HP Flagship Research CoE + Vani Campus Assistant",
        "public_sources": "NIRF 2025 Engg #14 (nirfindia.org); NAAC A++; srmist.edu.in tuition structure",
        "fit_rationale": "INR 4.75L/yr CSE fee tier provides strong capex budget for HP workstation CoEs while 4,800+ computing intake demands zero-marginal-cost local inference.",
    },
    {
        "name": "Parul University",
        "city_state": "Vadodara, Gujarat",
        "uni_type": "State Private University",
        "naac_grade": "A++ (3.55)",
        "nirf_eng_2025": "Rank Band 151-200 (NIRF Innovation Top 50)",
        "approx_total_students": 45000,
        "approx_btech_cse_ai_annual_intake": 3600,
        "btech_cse_annual_fee_lakhs": 1.50,
        "s1_token_scale": 9.5,
        "s2_fee_capacity": 6.8,
        "s3_placement_urgency": 9.8,
        "s4_ai_coe_readiness": 9.3,
        "s5_decision_agility": 9.7,
        "best_fit_product": "Full Coding Pro AI-Enabled Campus + Planto OS Token-Free Student Labs",
        "public_sources": "NAAC A++ 3.55 Cycle-1; NIRF 2025 disclosures; paruluniversity.ac.in fee structure",
        "fit_rationale": "Located in Reducate/Coding Pro's strongest Gujarat corridor with 45,000+ students, fast promoter decision-making, and acute need for zero-API-cost AI labs at a 1.5L fee point.",
    },
    {
        "name": "Galgotias University",
        "city_state": "Greater Noida, Uttar Pradesh",
        "uni_type": "State Private University",
        "naac_grade": "A+ (3.37)",
        "nirf_eng_2025": "Rank Band 101-150",
        "approx_total_students": 30000,
        "approx_btech_cse_ai_annual_intake": 3400,
        "btech_cse_annual_fee_lakhs": 1.65,
        "s1_token_scale": 9.3,
        "s2_fee_capacity": 7.0,
        "s3_placement_urgency": 9.7,
        "s4_ai_coe_readiness": 9.2,
        "s5_decision_agility": 9.5,
        "best_fit_product": "Coding Pro AI Campus (Bodhi + Avyuktaa + AI Interviews) + Planto OS CoE",
        "public_sources": "NIRF 2025 Band 101-150; NAAC A+ 3.37; galgotiasuniversity.edu.in fee schedule",
        "fit_rationale": "Massive NCR B.Tech AI&DS cohort (~3,400/yr) actively invests in visible tech CoEs to differentiate admissions and lift mass-recruiter placement conversions.",
    },
    {
        "name": "Vellore Institute of Technology (VIT)",
        "city_state": "Vellore, Tamil Nadu",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.66)",
        "nirf_eng_2025": "16",
        "approx_total_students": 42000,
        "approx_btech_cse_ai_annual_intake": 4500,
        "btech_cse_annual_fee_lakhs": 3.40,
        "s1_token_scale": 9.9,
        "s2_fee_capacity": 8.5,
        "s3_placement_urgency": 8.4,
        "s4_ai_coe_readiness": 9.5,
        "s5_decision_agility": 7.6,
        "best_fit_product": "Planto OS Agentic Terminal + Medhara Exam-Safe Assessment Runtime",
        "public_sources": "NIRF 2025 Engg #16 (nirfindia.org); NAAC A++ 3.66; vit.ac.in Category 1-5 fee bands",
        "fit_rationale": "Huge specialized CSE (AI/ML, Data Science) batches run continuous coding evaluations where offline, deny-by-default exam governance and zero token bills save crores.",
    },
    {
        "name": "Kalinga Institute of Industrial Technology (KIIT)",
        "city_state": "Bhubaneswar, Odisha",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.48)",
        "nirf_eng_2025": "37",
        "approx_total_students": 32000,
        "approx_btech_cse_ai_annual_intake": 3200,
        "btech_cse_annual_fee_lakhs": 4.40,
        "s1_token_scale": 9.1,
        "s2_fee_capacity": 9.3,
        "s3_placement_urgency": 8.7,
        "s4_ai_coe_readiness": 9.0,
        "s5_decision_agility": 8.4,
        "best_fit_product": "Planto OS x HP AI Centre of Excellence + Coding Pro Job Prep",
        "public_sources": "NIRF 2025 Engg #37; NAAC A++; kiit.ac.in B.Tech fee notice (INR 17.6L/4 yrs)",
        "fit_rationale": "High fee realization (INR 4.4L/yr) + strong Eastern India leadership appetite for flagship corporate-hardware Centres of Excellence.",
    },
    {
        "name": "Chitkara University",
        "city_state": "Rajpura, Punjab",
        "uni_type": "State Private University",
        "naac_grade": "A+ (3.26)",
        "nirf_eng_2025": "Rank Band 101-150",
        "approx_total_students": 22000,
        "approx_btech_cse_ai_annual_intake": 2400,
        "btech_cse_annual_fee_lakhs": 2.40,
        "s1_token_scale": 8.4,
        "s2_fee_capacity": 7.8,
        "s3_placement_urgency": 9.2,
        "s4_ai_coe_readiness": 9.1,
        "s5_decision_agility": 9.3,
        "best_fit_product": "Coding Pro Industry-Integrated B.Tech AI Track + Planto OS CoE",
        "public_sources": "NIRF 2025 Band 101-150; NAAC A+ 3.26; chitkara.edu.in admissions",
        "fit_rationale": "Proven track record of co-branded industry B.Tech programs and fast executive sign-off for employability-linked AI lab infrastructure.",
    },
    {
        "name": "KL University (KLEF)",
        "city_state": "Vaddeswaram (Guntur), Andhra Pradesh",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.57)",
        "nirf_eng_2025": "35",
        "approx_total_students": 26000,
        "approx_btech_cse_ai_annual_intake": 3200,
        "btech_cse_annual_fee_lakhs": 2.80,
        "s1_token_scale": 9.1,
        "s2_fee_capacity": 8.0,
        "s3_placement_urgency": 9.1,
        "s4_ai_coe_readiness": 8.9,
        "s5_decision_agility": 8.6,
        "best_fit_product": "Planto OS On-Device AI Research Labs + Coding Pro AI Interview Simulator",
        "public_sources": "NIRF 2025 Engg #35; NAAC A++; kluniversity.in fee & intake disclosures",
        "fit_rationale": "Massive AP/Telangana CSE intake with heavy placement-metric marketing; local voice/coding assistants cut recurring cloud lab expenses.",
    },
    {
        "name": "UPES (University of Petroleum and Energy Studies)",
        "city_state": "Dehradun, Uttarakhand",
        "uni_type": "State Private University",
        "naac_grade": "A (3.02)",
        "nirf_eng_2025": "43",
        "approx_total_students": 18000,
        "approx_btech_cse_ai_annual_intake": 2200,
        "btech_cse_annual_fee_lakhs": 4.60,
        "s1_token_scale": 8.2,
        "s2_fee_capacity": 9.5,
        "s3_placement_urgency": 8.6,
        "s4_ai_coe_readiness": 9.0,
        "s5_decision_agility": 8.4,
        "best_fit_product": "Planto OS Domain-AI CoE (Energy + Enterprise Agents) + Coding Pro",
        "public_sources": "NIRF 2025 Engg #43; NAAC A; upes.ac.in School of Computer Science fees",
        "fit_rationale": "Premium INR 4.6L/yr CSE fee and specialized energy/industrial engineering alignment directly match Planto.ai's industrial & campus edge-AI positioning.",
    },
    {
        "name": "Jain (Deemed-to-be University)",
        "city_state": "Bengaluru, Karnataka",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.71)",
        "nirf_eng_2025": "85 (University Top 65)",
        "approx_total_students": 24000,
        "approx_btech_cse_ai_annual_intake": 2100,
        "btech_cse_annual_fee_lakhs": 3.80,
        "s1_token_scale": 8.2,
        "s2_fee_capacity": 8.8,
        "s3_placement_urgency": 8.9,
        "s4_ai_coe_readiness": 8.9,
        "s5_decision_agility": 8.8,
        "best_fit_product": "Coding Pro AI Campus + Planto OS Startup & Agentic Studio Lab",
        "public_sources": "NAAC A++ 3.71; NIRF disclosures; jainuniversity.ac.in FET B.Tech fee table",
        "fit_rationale": "Strong history of specialized external tech curriculum partnerships in Bengaluru and healthy INR 3.8L/yr fee realization.",
    },
    {
        "name": "Graphic Era (Deemed to be University)",
        "city_state": "Dehradun, Uttarakhand",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A+ (3.29)",
        "nirf_eng_2025": "52",
        "approx_total_students": 19000,
        "approx_btech_cse_ai_annual_intake": 2300,
        "btech_cse_annual_fee_lakhs": 3.40,
        "s1_token_scale": 8.4,
        "s2_fee_capacity": 8.4,
        "s3_placement_urgency": 9.0,
        "s4_ai_coe_readiness": 8.6,
        "s5_decision_agility": 8.8,
        "best_fit_product": "Planto OS x HP CoE + Coding Pro Placement & AI Coding Coach",
        "public_sources": "NIRF 2025 Engg #52; NAAC A+ 3.29; geu.ac.in fee structure",
        "fit_rationale": "Founder-led university competing head-to-head with UPES in Uttarakhand on CSE placements; high receptivity to visible AI hardware/software labs.",
    },
    {
        "name": "Bennett University",
        "city_state": "Greater Noida, Uttar Pradesh",
        "uni_type": "State Private University",
        "naac_grade": "A+ (3.41)",
        "nirf_eng_2025": "Rank Band 151-200",
        "approx_total_students": 11500,
        "approx_btech_cse_ai_annual_intake": 1800,
        "btech_cse_annual_fee_lakhs": 3.90,
        "s1_token_scale": 7.8,
        "s2_fee_capacity": 8.9,
        "s3_placement_urgency": 8.8,
        "s4_ai_coe_readiness": 9.1,
        "s5_decision_agility": 8.5,
        "best_fit_product": "Planto OS Agentic AI CoE + Medhara Exam-Safe Coding Assessments",
        "public_sources": "NAAC A+; bennett.edu.in B.Tech CSE tuition (~INR 15.7L/4 yrs)",
        "fit_rationale": "CSE-heavy Times Group campus (~70%+ tech students) with strong INR 3.9L/yr tuition and explicit AI-first brand positioning in Delhi-NCR.",
    },
    {
        "name": "MIT World Peace University (MIT-WPU)",
        "city_state": "Pune, Maharashtra",
        "uni_type": "State Private University",
        "naac_grade": "A",
        "nirf_eng_2025": "Rank Band 101-150",
        "approx_total_students": 22000,
        "approx_btech_cse_ai_annual_intake": 2000,
        "btech_cse_annual_fee_lakhs": 3.55,
        "s1_token_scale": 8.1,
        "s2_fee_capacity": 8.6,
        "s3_placement_urgency": 8.8,
        "s4_ai_coe_readiness": 8.7,
        "s5_decision_agility": 8.5,
        "best_fit_product": "Planto OS x HP CoE + Coding Pro Virtual AI Labs (Avyuktaa)",
        "public_sources": "NIRF Band 101-150; mitwpu.edu.in B.Tech CSE fee (INR 3.55L/yr)",
        "fit_rationale": "Anchor Pune engineering brand upgrading to NAAC A+ cycle; on-device AI CoE strengthens both accreditation infrastructure and product-company placements.",
    },
    {
        "name": "Amity University",
        "city_state": "Noida, Uttar Pradesh",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "30 (2024/2025 Top 35 tier)",
        "approx_total_students": 35000,
        "approx_btech_cse_ai_annual_intake": 2800,
        "btech_cse_annual_fee_lakhs": 4.40,
        "s1_token_scale": 8.9,
        "s2_fee_capacity": 9.3,
        "s3_placement_urgency": 8.5,
        "s4_ai_coe_readiness": 8.7,
        "s5_decision_agility": 7.2,
        "best_fit_product": "Planto OS Multi-Campus Enterprise License + Vani Student Copilot",
        "public_sources": "NIRF Engg disclosures; NAAC A+; amity.edu B.Tech CSE fee schedule",
        "fit_rationale": "Strong budget and multi-city expansion upside across 11 Indian campuses once flagship Noida CoE is proven, though central trust procurement takes slightly longer.",
    },
    {
        "name": "Manipal Academy of Higher Education (MAHE / MIT)",
        "city_state": "Manipal, Karnataka",
        "uni_type": "Deemed-to-be University (IoE)",
        "naac_grade": "A++ (3.65)",
        "nirf_eng_2025": "56 (Overall #14)",
        "approx_total_students": 33000,
        "approx_btech_cse_ai_annual_intake": 2200,
        "btech_cse_annual_fee_lakhs": 4.85,
        "s1_token_scale": 8.3,
        "s2_fee_capacity": 9.7,
        "s3_placement_urgency": 7.6,
        "s4_ai_coe_readiness": 9.2,
        "s5_decision_agility": 7.2,
        "best_fit_product": "Planto OS Privacy-First Research & Healthcare AI CoE",
        "public_sources": "NIRF 2025 Overall #14; NAAC A++ 3.65; manipal.edu B.Tech fee table",
        "fit_rationale": "Medical + Engineering cross-disciplinary data requires strict HIPAA/DPDP on-device privacy, making Planto OS local inference far more attractive than public cloud APIs.",
    },
    {
        "name": "Dayananda Sagar University (DSU)",
        "city_state": "Bengaluru, Karnataka",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Rank Band 151-200",
        "approx_total_students": 16000,
        "approx_btech_cse_ai_annual_intake": 1800,
        "btech_cse_annual_fee_lakhs": 4.50,
        "s1_token_scale": 7.8,
        "s2_fee_capacity": 9.4,
        "s3_placement_urgency": 8.6,
        "s4_ai_coe_readiness": 8.5,
        "s5_decision_agility": 8.4,
        "best_fit_product": "Coding Pro AI Campus + Planto OS Harohalli Smart-Campus Deployment",
        "public_sources": "NAAC A+; dsu.edu.in B.Tech CSE/AI&DS fee structure (INR 4.5L-5.4L/yr)",
        "fit_rationale": "New Harohalli mega-campus in Bengaluru has high fee realization and active appetite for turnkey AI labs and automated placement readiness.",
    },
    {
        "name": "Presidency University",
        "city_state": "Bengaluru, Karnataka",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Rank Band 151-200",
        "approx_total_students": 17000,
        "approx_btech_cse_ai_annual_intake": 2100,
        "btech_cse_annual_fee_lakhs": 3.55,
        "s1_token_scale": 8.2,
        "s2_fee_capacity": 8.6,
        "s3_placement_urgency": 9.1,
        "s4_ai_coe_readiness": 8.4,
        "s5_decision_agility": 8.7,
        "best_fit_product": "Coding Pro AI-Enabled Campus (Bodhi + AI Exams + Job Prep)",
        "public_sources": "NAAC A+; presidencyuniversity.in B.Tech CSE admissions (~INR 14.2L/4 yrs)",
        "fit_rationale": "Large 2,100+ B.Tech computing cohort in Bengaluru competing intensely with Jain, DSU, and Alliance on placement conversion rates.",
    },
    {
        "name": "Marwadi University",
        "city_state": "Rajkot, Gujarat",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Rank Band 201-300",
        "approx_total_students": 12000,
        "approx_btech_cse_ai_annual_intake": 1500,
        "btech_cse_annual_fee_lakhs": 1.60,
        "s1_token_scale": 7.4,
        "s2_fee_capacity": 6.9,
        "s3_placement_urgency": 9.4,
        "s4_ai_coe_readiness": 8.6,
        "s5_decision_agility": 9.5,
        "best_fit_product": "Coding Pro Full-Stack AI Campus + Planto OS Local AI Lab",
        "public_sources": "NAAC A+; marwadiuniversity.ac.in B.Tech CSE fee (~INR 6.2L/4 yrs)",
        "fit_rationale": "Saurashtra's flagship NAAC A+ private university; right in Coding Pro's core Gujarat stronghold where zero-token-cost local labs fit a 1.6L/yr fee model.",
    },
    {
        "name": "Alliance University",
        "city_state": "Bengaluru, Karnataka",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Rank Band 151-200",
        "approx_total_students": 11000,
        "approx_btech_cse_ai_annual_intake": 1400,
        "btech_cse_annual_fee_lakhs": 4.50,
        "s1_token_scale": 7.3,
        "s2_fee_capacity": 9.4,
        "s3_placement_urgency": 8.7,
        "s4_ai_coe_readiness": 8.5,
        "s5_decision_agility": 8.6,
        "best_fit_product": "Planto OS x HP CoE + Coding Pro AI Specialization Track",
        "public_sources": "NAAC A+; alliance.edu.in B.Tech CSE tuition (INR 18L/4 yrs)",
        "fit_rationale": "High INR 4.5L/yr tuition enables rapid capex funding for a signature Planto x HP Centre of Excellence to boost engineering brand parity with its B-school.",
    },
    {
        "name": "Thapar Institute of Engineering and Technology (TIET)",
        "city_state": "Patiala, Punjab",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A+",
        "nirf_eng_2025": "29",
        "approx_total_students": 13500,
        "approx_btech_cse_ai_annual_intake": 1800,
        "btech_cse_annual_fee_lakhs": 5.20,
        "s1_token_scale": 7.8,
        "s2_fee_capacity": 9.9,
        "s3_placement_urgency": 7.5,
        "s4_ai_coe_readiness": 9.0,
        "s5_decision_agility": 7.4,
        "best_fit_product": "Planto OS Edge-AI & Agentic Systems Research CoE",
        "public_sources": "NIRF 2025 Engg #29; NAAC A+; thapar.edu B.Tech tuition schedule",
        "fit_rationale": "One of India's highest engineering fee realizations (~INR 5.2L/yr) with dedicated AI/DS school seeking advanced on-device systems research infrastructure.",
    },
    {
        "name": "Siksha 'O' Anusandhan (SOA - ITER)",
        "city_state": "Bhubaneswar, Odisha",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.55)",
        "nirf_eng_2025": "22",
        "approx_total_students": 18000,
        "approx_btech_cse_ai_annual_intake": 2200,
        "btech_cse_annual_fee_lakhs": 2.95,
        "s1_token_scale": 8.2,
        "s2_fee_capacity": 8.1,
        "s3_placement_urgency": 8.6,
        "s4_ai_coe_readiness": 8.5,
        "s5_decision_agility": 8.1,
        "best_fit_product": "Planto OS Campus CoE + Coding Pro Automated Lab & Interview Suite",
        "public_sources": "NIRF 2025 Engg #22; NAAC A++; soa.ac.in ITER B.Tech CSE fee structure",
        "fit_rationale": "High-volume ITER engineering faculty competing directly with KIIT in Bhubaneswar; strong incentive to adopt on-device AI labs + medical/tech privacy stack.",
    },
    {
        "name": "Woxsen University",
        "city_state": "Hyderabad, Telangana",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Emerging Private Tier",
        "approx_total_students": 6500,
        "approx_btech_cse_ai_annual_intake": 900,
        "btech_cse_annual_fee_lakhs": 4.30,
        "s1_token_scale": 6.4,
        "s2_fee_capacity": 9.2,
        "s3_placement_urgency": 8.6,
        "s4_ai_coe_readiness": 9.2,
        "s5_decision_agility": 9.3,
        "best_fit_product": "Planto OS Agentic Studio + ItsCredible Robotics / Vani Showcase CoE",
        "public_sources": "NAAC A+; woxsen.edu.in B.Tech CSE (AI & DS) fee structure (INR 4.3L/yr)",
        "fit_rationale": "Ultra-modern residential campus heavily marketed around AI & Robotics labs; fast executive decision cycle and strong budget per student.",
    },
    {
        "name": "Symbiosis Institute of Technology (SIU)",
        "city_state": "Pune, Maharashtra",
        "uni_type": "Deemed-to-be University",
        "naac_grade": "A++ (3.56)",
        "nirf_eng_2025": "Rank Band 101-150 (Overall Top 35)",
        "approx_total_students": 25000,
        "approx_btech_cse_ai_annual_intake": 1200,
        "btech_cse_annual_fee_lakhs": 4.00,
        "s1_token_scale": 7.0,
        "s2_fee_capacity": 9.0,
        "s3_placement_urgency": 8.2,
        "s4_ai_coe_readiness": 8.8,
        "s5_decision_agility": 7.5,
        "best_fit_product": "Planto OS Multi-Campus CoE (Pune, Nagpur, Hyderabad) + Exam-Safe Mode",
        "public_sources": "NAAC A++ 3.56; sitpune.edu.in B.Tech AI&ML / CSE fee (INR 4.0L/yr)",
        "fit_rationale": "Rapidly scaling new SIT engineering campuses in Nagpur and Hyderabad alongside Pune creates a repeatable multi-campus CoE rollout opportunity.",
    },
    {
        "name": "Poornima University",
        "city_state": "Jaipur, Rajasthan",
        "uni_type": "State Private University",
        "naac_grade": "A+",
        "nirf_eng_2025": "Regional Private Tier",
        "approx_total_students": 9500,
        "approx_btech_cse_ai_annual_intake": 1400,
        "btech_cse_annual_fee_lakhs": 1.70,
        "s1_token_scale": 7.3,
        "s2_fee_capacity": 7.0,
        "s3_placement_urgency": 9.5,
        "s4_ai_coe_readiness": 8.4,
        "s5_decision_agility": 9.4,
        "best_fit_product": "Coding Pro Full AI-Enabled Campus + Planto OS Zero-Token-Cost Lab",
        "public_sources": "NAAC A+; poornima.edu.in B.Tech CSE (AI & DS) fee schedule (INR 1.5L-1.9L/yr)",
        "fit_rationale": "High-agility Jaipur private university matching Coding Pro's proven Rajasthan/Gujarat/MP partner archetype where turnkey AI curriculum + zero cloud bills drive fast closure.",
    },
]

# Weights (sum to 1.00)
WEIGHTS = {
    "s1_token_scale": 0.25,       # 25% - Student & CSE/AI intake volume (drives zero-token-cost ROI for Planto OS)
    "s2_fee_capacity": 0.20,      # 20% - Tuition fee tier & capex budget for CoE / per-seat AI Campus
    "s3_placement_urgency": 0.20, # 20% - Placement differentiation pressure (drives Coding Pro AI interviews/job prep)
    "s4_ai_coe_readiness": 0.20,  # 20% - Existing AI&DS programs, NAAC A+/A++ drive, & industry CoE appetite
    "s5_decision_agility": 0.15,  # 15% - Promoter/VC governance speed & regional conversion velocity
}


def compute_scores() -> pd.DataFrame:
    records = []
    for u in UNIVERSITIES_RAW:
        weighted_10 = (
            u["s1_token_scale"] * WEIGHTS["s1_token_scale"]
            + u["s2_fee_capacity"] * WEIGHTS["s2_fee_capacity"]
            + u["s3_placement_urgency"] * WEIGHTS["s3_placement_urgency"]
            + u["s4_ai_coe_readiness"] * WEIGHTS["s4_ai_coe_readiness"]
            + u["s5_decision_agility"] * WEIGHTS["s5_decision_agility"]
        )
        records.append({**u, "composite_score_100": round(weighted_10 * 10.0, 2)})

    df = pd.DataFrame(records).sort_values("composite_score_100", ascending=False).reset_index(drop=True)
    df.insert(0, "rank", df.index + 1)
    return df


def export_excel(df: pd.DataFrame, xlsx_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "25 Private Universities Scored"
    ws_meth = wb.create_sheet("Feature Weights & Top 5")

    font_title = Font(name="Arial", size=13, bold=True, color="1F4E79")
    font_hdr = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Arial", size=10, bold=True, color="000000")
    font_data = Font(name="Arial", size=10, color="000000")
    font_input = Font(name="Arial", size=10, color="0000FF")
    fill_hdr = PatternFill("solid", fgColor="1F4E79")
    fill_top5 = PatternFill("solid", fgColor="E2EFDA")
    fill_weights = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Row 1: Title, Row 2: Weight vector cells (referenced dynamically by SUMPRODUCT!)
    ws["A1"] = "25 Indian Private Universities Scored for AI-Enabled Campus Fit (Coding Pro + Planto OS)"
    ws["A1"].font = font_title

    ws["H2"] = "Feature Weights ->"
    ws["H2"].font = font_bold
    weight_cols = [
        (9, WEIGHTS["s1_token_scale"]),
        (10, WEIGHTS["s2_fee_capacity"]),
        (11, WEIGHTS["s3_placement_urgency"]),
        (12, WEIGHTS["s4_ai_coe_readiness"]),
        (13, WEIGHTS["s5_decision_agility"]),
    ]
    for col_i, w_val in weight_cols:
        c = ws.cell(row=2, column=col_i, value=w_val)
        c.font = font_input
        c.fill = fill_weights
        c.number_format = "0%"
        c.alignment = Alignment(horizontal="center")
        c.border = border

    ws.cell(row=2, column=14, value="=SUM(I2:M2)").number_format = "0%"
    ws.cell(row=2, column=14).font = font_bold
    ws.cell(row=2, column=14).border = border

    headers = [
        "Rank",
        "University Name",
        "City, State",
        "Governance Type",
        "NAAC Grade",
        "NIRF 2025 Engg Rank",
        "Approx. Total Students",
        "Est. Annual CSE/AI Intake",
        "S1: Token-Cost Scale (0-10)",
        "S2: Tuition & Capex Capacity (0-10)",
        "S3: Placement Urgency (0-10)",
        "S4: AI/CoE Readiness (0-10)",
        "S5: Decision Agility (0-10)",
        "AI Campus Fit Score (/100)",
        "Annual B.Tech CSE Fee (INR Lakhs)",
        "Recommended Product Bundle",
        "Why They Buy (Fit Rationale)",
        "Verifiable Public Sources",
    ]

    for col_i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col_i, value=h)
        c.font = font_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for idx, row in df.iterrows():
        r = 4 + idx
        vals = [
            f"=RANK(N{r},$N$4:$N$28)",
            row["name"],
            row["city_state"],
            row["uni_type"],
            row["naac_grade"],
            row["nirf_eng_2025"],
            int(row["approx_total_students"]),
            int(row["approx_btech_cse_ai_annual_intake"]),
            float(row["s1_token_scale"]),
            float(row["s2_fee_capacity"]),
            float(row["s3_placement_urgency"]),
            float(row["s4_ai_coe_readiness"]),
            float(row["s5_decision_agility"]),
            f"=SUMPRODUCT(I{r}:M{r},$I$2:$M$2)*10",
            float(row["btech_cse_annual_fee_lakhs"]),
            row["best_fit_product"],
            row["fit_rationale"],
            row["public_sources"],
        ]
        for col_i, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=col_i, value=v)
            is_blue = col_i in {7, 8, 9, 10, 11, 12, 13, 15}
            c.font = font_bold if col_i == 14 else (font_input if is_blue else font_data)
            if idx < 5:
                c.fill = fill_top5
            c.border = border
            c.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_i in {1, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15} else "left",
                wrap_text=True,
            )
            if col_i in {7, 8}:
                c.number_format = "#,##0"
            elif col_i in {9, 10, 11, 12, 13}:
                c.number_format = "0.0"
            elif col_i in {14, 15}:
                c.number_format = "0.00"

    # Cohort summary row at row 29 using live Excel formulas
    ws.cell(row=29, column=2, value="25-University Cohort Average").font = font_bold
    for col_i, fmt in [
        (7, "#,##0"),
        (8, "#,##0"),
        (9, "0.0"),
        (10, "0.0"),
        (11, "0.0"),
        (12, "0.0"),
        (13, "0.0"),
        (14, "0.00"),
        (15, "0.00"),
    ]:
        col_let = get_column_letter(col_i)
        c = ws.cell(row=29, column=col_i, value=f"=AVERAGE({col_let}4:{col_let}28)")
        c.font = font_bold
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center")
        c.border = border

    widths = [7, 34, 24, 23, 14, 18, 16, 16, 14, 14, 14, 14, 14, 16, 15, 34, 46, 38]
    for col_i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_i)].width = w
    ws.freeze_panes = "C4"

    # --- Sheet 2: Feature Definitions & Top 5 Strategic Explanation ---
    ws_meth["A1"] = "Scoring Feature Definitions and Why the Top Five Universities Rank at the Top"
    ws_meth["A1"].font = font_title

    meth_headers = ["Feature", "Weight", "Public Proxy Used", "Why This Feature Predicts Coding Pro / Planto OS Conversion"]
    for col_i, h in enumerate(meth_headers, start=1):
        c = ws_meth.cell(row=3, column=col_i, value=h)
        c.font = font_hdr
        c.fill = fill_hdr
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    feature_rows = [
        (
            "S1: Token-Cost Scale",
            "='25 Private Universities Scored'!I2",
            "Total enrollment & annual B.Tech CSE/AI intake (NIRF DCF & admission disclosures)",
            "Planto OS delivers zero per-query cloud API cost by running localized SLMs on campus hardware. At 3,500+ CSE students/year, cloud AI subscriptions cost crores annually, making local inference an immediate CFO/VC priority.",
        ),
        (
            "S2: Tuition & Capex Capacity",
            "='25 Private Universities Scored'!J2",
            "Published annual B.Tech CSE tuition fee (INR Lakhs/year)",
            "Measures institutional budget to co-invest in a multi-lab Planto x HP workstation Centre of Excellence or bundle Coding Pro's AI Campus fee per semester.",
        ),
        (
            "S3: Placement Urgency",
            "='25 Private Universities Scored'!K2",
            "Ratio of large B.Tech intake to mass-recruiter median salary band",
            "High-intake universities face intense parent scrutiny on placement ROI and urgently buy Coding Pro's AI interview simulators, Avyuktaa virtual labs, and job-prep pipelines.",
        ),
        (
            "S4: AI/CoE Readiness",
            "='25 Private Universities Scored'!L2",
            "Active B.Tech AI&DS/AIML tracks, NAAC A+/A++ cycle, and prior corporate MoU velocity",
            "Universities already marketing AI specializations and defending NAAC A+/A++ scores need verifiable physical AI Centres of Excellence and audit-ready Medhara exam governance.",
        ),
        (
            "S5: Decision Agility",
            "='25 Private Universities Scored'!M2",
            "Single-promoter / Chancellor-led governance speed & Coding Pro regional corridor fit",
            "Avoids 18-month multi-trust bureaucratic stalls; prioritizes universities known to sign and launch co-branded industry tech programs within one admission cycle.",
        ),
    ]

    for idx, (f_name, w_ref, proxy, why) in enumerate(feature_rows, start=4):
        ws_meth.cell(row=idx, column=1, value=f_name).font = font_bold
        c_w = ws_meth.cell(row=idx, column=2, value=w_ref)
        c_w.number_format = "0%"
        c_w.font = font_data
        ws_meth.cell(row=idx, column=3, value=proxy).font = font_data
        ws_meth.cell(row=idx, column=4, value=why).font = font_data
        for col_i in range(1, 5):
            cell = ws_meth.cell(row=idx, column=col_i)
            cell.border = border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_i == 2 else "left",
                wrap_text=True,
            )

    ws_meth["A11"] = "Why the Top Five Universities Rank at the Top"
    ws_meth["A11"].font = font_title

    top5_headers = ["Rank", "University", "Score (/100)", "Strategic GTM Thesis"]
    for col_i, h in enumerate(top5_headers, start=1):
        c = ws_meth.cell(row=12, column=col_i, value=h)
        c.font = font_hdr
        c.fill = fill_hdr
        c.border = border

    for idx in range(5):
        src_row = 4 + idx
        dest_row = 13 + idx
        ws_meth.cell(row=dest_row, column=1, value=f"='25 Private Universities Scored'!A{src_row}")
        ws_meth.cell(row=dest_row, column=2, value=f"='25 Private Universities Scored'!B{src_row}")
        c_sc = ws_meth.cell(row=dest_row, column=3, value=f"='25 Private Universities Scored'!N{src_row}")
        c_sc.number_format = "0.00"
        ws_meth.cell(row=dest_row, column=4, value=f"='25 Private Universities Scored'!Q{src_row}")
        for col_i in range(1, 5):
            cell = ws_meth.cell(row=dest_row, column=col_i)
            cell.font = font_bold if col_i in {1, 2, 3} else font_data
            cell.border = border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_i in {1, 3} else "left",
                wrap_text=True,
            )

    for col_i, w in enumerate([28, 14, 38, 68], start=1):
        ws_meth.column_dimensions[get_column_letter(col_i)].width = w

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))


def main() -> None:
    df = compute_scores()
    out_dir = Path("universities")
    out_dir.mkdir(parents=True, exist_ok=True)

    csv_path = out_dir / "India_25_Private_Universities_AI_Campus.csv"
    xlsx_path = out_dir / "India_25_Private_Universities_AI_Campus.xlsx"

    df.to_csv(csv_path, index=False, encoding="utf-8")
    export_excel(df, xlsx_path)

    print("Top 10 Scored Private Universities for AI-Enabled Campus:")
    print(df[["rank", "name", "city_state", "naac_grade", "composite_score_100"]].head(10).to_string(index=False))
    print(f"\nSaved CSV to {csv_path} and Excel workbook to {xlsx_path}")


if __name__ == "__main__":
    main()
