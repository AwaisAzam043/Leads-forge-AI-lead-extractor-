# LeadForge Pro – B2B Lead Generation & Verification Platform

LeadForge Pro is a Python-based B2B lead generation and verification application designed to help businesses discover potential customers, identify key decision-makers, extract contact information, and evaluate lead quality through an automated workflow.

The platform combines web search APIs, contact discovery services, website data extraction, and Python-based data processing to simplify the process of building accurate and organized B2B prospect lists.

# Key Features

1. Automated Company Discovery

Discover companies using search APIs.

Search by industry, country, location, and company criteria.

Identify actual businesses while filtering out news websites, directories, and aggregators.

2. Decision-Maker Discovery

Find business contacts by designation.

Focus on CEOs, Chairmen, and Managing Directors.

Support contact enrichment through Apollo.

3. Contact Information Extraction

Extract names, email addresses, phone numbers, company names, and websites.

Extract information from publicly accessible company websites and supplied text.

Organize extracted information into structured records.

4. Email and Phone Validation

Identify invalid and generic email addresses.

Detect email and company-domain mismatches.

Validate and normalize phone numbers.

5. Lead Quality Scoring

Evaluate leads based on email validity, website availability, industry relevance, designation, and domain matching.

Assign quality scores to help prioritize prospects.

6. CSV and Excel Import

Import leads from external platforms.

Clean and normalize imported records.

Apply designation filtering and duplicate detection.

7. Duplicate Detection

Detect duplicate companies and contacts.

Reduce repeated records across imported and discovered leads.

8. Advanced Lead Filtering

Filter leads by company name, location, industry, designation, email status, and lead score.

9. Excel Export

Export organized lead lists.

Include contact details, verification statuses, and lead quality scores.

10. User Authentication and Dashboard

User registration and login.

Centralized dashboard.

Lead discovery and verification workflow management.

# Technology Stack

Backend: Python, Flask

Database: SQLAlchemy

Frontend: HTML, CSS, JavaScript, Bootstrap

Search API: Tavily

Contact Discovery: Apollo API

Data Extraction: BeautifulSoup, Regex

Data Processing: Pandas

Phone Validation: Python Phonenumbers

Local AI (Optional): Ollama and Qwen

Export: Excel / OpenPyXL

# Project Objective

The primary objective of LeadForge Pro is to reduce the manual effort involved in B2B prospecting by providing an integrated platform for company discovery, decision-maker identification, contact extraction, data validation, lead qualification, and export.

The application is designed to support scalable lead generation workflows while keeping data processing efficient and minimizing dependence on paid AI services.
