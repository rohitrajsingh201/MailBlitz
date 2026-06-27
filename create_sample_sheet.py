"""
Run this once to create a sample hr_contacts.xlsx template.
Fill it with your real HR data, then run send_cold_emails.py.
"""
import pandas as pd

sample_data = {
    "Company Name": ["Google India", "Flipkart", "Infosys"],
    "HR Name":      ["Priya Sharma", "Rahul Mehta", "Ananya Iyer"],
    "HR Email":     ["priya.sharma@google.com", "rahul.mehta@flipkart.com", "ananya.iyer@infosys.com"],
    "Job Role":     ["Software Engineer II", "Backend Developer", "Systems Engineer"],
    "Requirements": [
        "Python, distributed systems, 2+ years experience, REST APIs, GCP preferred",
        "Java or Go, microservices, SQL/NoSQL databases, high-scale systems experience",
        "Java, Spring Boot, agile methodology, B.Tech CS or equivalent",
    ],
}

df = pd.DataFrame(sample_data)
df.to_excel("hr_contacts.xlsx", index=False)
print("✅  Sample 'hr_contacts.xlsx' created!")
print("    Open it, replace the sample data with real HR contacts, and you're ready.")
