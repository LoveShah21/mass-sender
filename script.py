import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

# Initialize workbook and worksheet
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Outreach Leads 2"

# Define headers
headers = [
    "#", "Startup", "Contact", "Title", "Email", 
    "Fit Angle", "Size / Stage", "Source / Notes", "Tier"
]
ws.append(headers)

# Format headers
header_font = Font(bold=True)
for col_num, cell in enumerate(ws[1], 1):
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center")

# Define color fills based on tiers
fills = {
    "Green": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
    "Yellow": PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
    "Gray": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
    "Red": PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
}

# Lead data (50 completely new entries)
leads = [
    [1, "Mobasi", "Founders", "Founders", "founders@mobasi.ai", "Your forensic agents need reliable infrastructure. I containerized a multi service architecture using Docker for Leazo ensuring high uptime.", "3 employees", "Feb 2026 HN / Flag: Pattern-inferred", "Green"],
    [2, "Kyber", "Founders", "Founders", "founders@kyber.media", "Remote teleoperation needs extreme low latency. I implemented real time WebSocket updates for user interactions in my bitAstra_StackIT platform.", "2 employees", "Jan 2026 HN / Flag: Pattern-inferred", "Green"],
    [3, "Helicone", "Scott", "CEO", "scott@helicone.ai", "Your LLM observability tool needs fast data writing. I optimized database queries using aggregation pipelines for my Aqua Overseas internship backend.", "Small", "April 2026 HN / Verified email", "Green"],
    [4, "TensorDock", "David", "Founder", "david@tensordock.com", "Renting GPUs requires precise billing. I integrated payment gateways and dynamic pricing into a multi location platform for Leazo.", "Small", "Feb 2026 HN / Verified email", "Green"],
    [5, "DeepInfra", "Hiring Team", "Engineering", "jobs@deepinfra.com", "Inference hosting needs scalable orchestration. I deployed containerized services on Render with Docker during my Aqua Overseas software engineering internship.", "Small", "March 2026 HN / Flag: Pattern-inferred", "Green"],
    [6, "Lepton AI", "Yang", "Founder", "yang@lepton.ai", "You build platforms for running AI fast. I built deterministic API tests with Jest to validate backend logic on bitAstra_StackIT.", "Small", "Jan 2026 HN / Verified email", "Green"],
    [7, "Pezzo", "Founders", "Founders", "founders@pezzo.ai", "Managing prompts requires solid state control. I built complex booking lifecycle workflows and role based access control for Leazo.", "Tiny", "Feb 2026 HN / Flag: Pattern-inferred", "Green"],
    [8, "Langfuse", "Max", "Co-Founder", "max@langfuse.com", "Tracing LLM execution requires clean data flow. I implemented data ingestion and tracking with MLflow for my Python predictive models.", "Small", "April 2026 HN / Verified email", "Green"],
    [9, "Parea AI", "Joel", "Founder", "joel@parea.ai", "You help teams evaluate LLMs. I designed structured API test suites to validate moderation and reputation logic for bitAstra_StackIT.", "Tiny", "Jan 2026 HN / Verified email", "Green"],
    [10, "Autoblocks", "Hiring Team", "Engineering", "careers@autoblocks.ai", "Building AI products requires testing guardrails. I used test driven validation for critical auth and moderation routes on my Q&A platform.", "Small", "Feb 2026 HN / Flag: Pattern-inferred", "Green"],
    [11, "Portkey", "Founders", "Founders", "founders@portkey.ai", "You route LLM requests efficiently. I implemented rate limiting and input validation to protect production APIs at Aqua Overseas.", "Small", "March 2026 HN / Flag: Pattern-inferred", "Yellow"],
    [12, "Vellum", "Hiring Alias", "Talent", "talent@vellum.ai", "Your reasoning workflows require solid backends. I developed an enterprise grade forum using Node and Express with secure authentication.", "Small", "April 2026 HN / Verified email", "Yellow"],
    [13, "PromptLayer", "Founders", "Founders", "hello@promptlayer.com", "Your platform logs complex interactions. I implemented real time inventory tracking and analytics dashboards for a premium rental platform.", "Small", "Feb 2026 HN / Flag: Pattern-inferred", "Yellow"],
    [14, "Humanloop", "Raza", "CEO", "raza@humanloop.com", "Fine tuning models needs structured inputs. I processed and tracked housing dataset features using ZenML before training predictive models.", "Small", "Jan 2026 HN / Verified email", "Yellow"],
    [15, "Context AI", "Hiring Team", "Engineering", "jobs@context.ai", "You analyze AI conversations. I designed a moderation pipeline with admin control panels to manage discussions on bitAstra_StackIT.", "Small", "March 2026 HN / Flag: Pattern-inferred", "Yellow"],
    [16, "Cleanlab", "Curtis", "Founder", "curtis@cleanlab.ai", "Cleaning data is critical for AI. I applied Excel and Tableau for data classification tasks during my Deloitte job simulation.", "Small", "Feb 2026 HN / Verified email", "Yellow"],
    [17, "Encord", "Hiring Alias", "Careers", "careers@encord.com", "Labeling data requires a smooth UI and backend. I enhanced UX with Framer Motion and built secure Express APIs.", "Medium", "April 2026 HN / Verified email", "Yellow"],
    [18, "Modal", "Erik", "Founder", "erik@modal.com", "Running code in the cloud demands strong DevOps. I containerized multi service setups and maintained deployment parity for local dev environments.", "Medium", "Jan 2026 HN / Verified email", "Yellow"],
    [19, "Baseten", "Hiring Team", "Talent", "jobs@baseten.co", "You serve machine learning models. I provided multiple deployment options including Flask APIs and MLflow servers for my prediction pipeline.", "Medium", "March 2026 HN / Flag: Pattern-inferred", "Yellow"],
    [20, "Fireworks AI", "Founders", "Founders", "careers@fireworks.ai", "Fast inference requires optimized architectures. I designed a scalable hosting architecture using AWS Elastic Beanstalk to solve client performance issues.", "Small", "Feb 2026 HN / Flag: Pattern-inferred", "Yellow"],
    [21, "Predibase", "Piero", "Founder", "piero@predibase.com", "You make fine tuning accessible. I developed an end to end ML pipeline using Scikit learn to predict housing prices accurately.", "Small", "April 2026 HN / Verified email", "Yellow"],
    [22, "Voxel51", "Jason", "CEO", "jason@voxel51.com", "Computer vision needs organized datasets. I built a full stack e commerce backend with MongoDB to strictly manage user and product data.", "Small", "Jan 2026 HN / Verified email", "Yellow"],
    [23, "Wednesday Solutions", "Hiring Manager", "Engineering", "careers@wednesday.is", "You scale unicorn products. I built Leazo using Node and Next with real time tracking and automated notification pipelines.", "Small", "Feb 2026 HN / Flag: Pattern-inferred", "Gray"],
    [24, "Return Energy", "Tech Lead", "Engineering", "jobs@return.energy", "Your battery platforms need tight data logic. I developed end to end ML pipelines using Python and Flask for predictive modeling.", "13 tech employees", "Feb 2026 HN / Verified email", "Gray"],
    [25, "Fusionbox", "Hiring Team", "Talent", "info@fusionbox.com", "You value elegant state machines. I implemented complex booking lifecycle workflows and role based access control for Leazo.", "Small", "Feb 2026 HN / Verified email", "Gray"],
    [26, "Drivetrain", "Talent", "HR", "talent@drivetrain.ai", "You build robust SaaS platforms. I built deterministic API tests with Jest and Supertest to validate business logic on bitAstra_StackIT.", "Medium", "April 2026 HN / Flag: Pattern-inferred", "Gray"],
    [27, "Galileo", "Founders", "Founders", "founders@rungalileo.io", "You need precise system monitoring. I built analytics dashboards and automated email notifications to track usage for a production platform.", "Medium", "March 2026 HN / Flag: Pattern-inferred", "Gray"],
    [28, "Arthur AI", "Hiring Team", "Careers", "jobs@arthur.ai", "Monitoring AI requires continuous data streams. I implemented real time WebSocket updates to track user interactions and reputation changes.", "Medium", "Feb 2026 HN / Verified email", "Gray"],
    [29, "Fiddler AI", "Hiring Alias", "Talent", "talent@fiddler.ai", "Explainable AI needs clear dashboards. I built interactive visualizations in Tableau to surface business insights during my Deloitte simulation.", "Medium", "Jan 2026 HN / Flag: Pattern-inferred", "Gray"],
    [30, "Surge AI", "Founders", "Founders", "hello@surgehq.ai", "You manage massive human labeling work. I implemented secure JWT authentication with token rotation to protect sensitive backend systems.", "Medium", "April 2026 HN / Flag: Pattern-inferred", "Gray"],
    [31, "Roboflow", "Joseph", "CEO", "joseph@roboflow.com", "You streamline vision pipelines. I created reproducible local dev environments and wrote step by step setup documentation for new contributors.", "Medium", "Feb 2026 HN / Verified email", "Gray"],
    [32, "RunPod", "Zhen", "Founder", "zhen@runpod.io", "Your serverless GPU platform needs robust orchestration. I containerized multi service architectures using Docker for API and Redis on Leazo.", "Medium", "March 2026 HN / Verified email", "Gray"],
    [33, "OctoML", "Hiring Team", "Engineering", "careers@octoml.ai", "You optimize model performance. I optimized database queries using indexing and aggregation pipelines to protect production APIs at Aqua Overseas.", "Medium", "Jan 2026 HN / Flag: Pattern-inferred", "Gray"],
    [34, "Deci AI", "Yonatan", "CEO", "yonatan@deci.ai", "Building fast models requires deep infrastructure control. I designed AWS cloud architectures explaining cost breakdowns for performance constrained clients.", "Medium", "April 2026 HN / Verified email", "Gray"],
    [35, "Lightning AI", "William", "Founder", "william@lightning.ai", "You build frameworks for AI researchers. I implemented end to end feature engineering and model evaluation tracking using ZenML.", "Medium", "Feb 2026 HN / Verified email", "Gray"],
    [36, "Comet ML", "Hiring Alias", "Talent", "jobs@comet.ml", "Experiment tracking is your core product. I used MLflow and ZenML to rigorously track training evaluations for a Python prediction model.", "Medium", "March 2026 HN / Flag: Pattern-inferred", "Gray"],
    [37, "Neptune AI", "Founders", "Founders", "founders@neptune.ai", "You handle metadata at scale. I maintained clear API documentation for frontend backend integration while validating reputation logic with Jest.", "Medium", "Jan 2026 HN / Flag: Pattern-inferred", "Gray"],
    [38, "Marker Learning", "CTO", "Engineering", "hiring@markerlearning.com", "You scale educational tech. I built a full stack backend with JWT authentication and secure middleware during my Aqua Overseas internship.", "Medium", "March 2026 HN / Flag: Pattern-inferred", "Gray"],
    [39, "Crowdstrike", "Corneliu", "Hiring", "corneliureplacewithdotcreanga@crowdstrike.com", "You process massive data lakes. I optimize database queries using indexing and aggregation pipelines in MongoDB for fast execution.", "8000+ employees", "Feb 2026 HN / Too big", "Red"],
    [40, "Adobe Behance", "Jberto", "Engineering", "jbertouch@adobe.com", "You need recommendation engines. I implemented data ingestion and feature engineering using Scikit learn and MLflow for my predictive model.", "20000+ employees", "Jan 2026 HN / Too big", "Red"],
    [41, "Arize AI", "Hiring Team", "Talent", "careers@arize.com", "You monitor large scale models. I integrated external services like Razorpay and Cloudinary into robust Next and Node architectures.", "100+ employees", "Feb 2026 HN / Flag: Too big", "Red"],
    [42, "TruEra", "Hiring Team", "Talent", "jobs@truera.com", "Testing models is critical for enterprises. I built deterministic test suites with Supertest to validate business logic before production deployment.", "100+ employees", "April 2026 HN / Flag: Too big", "Red"],
    [43, "Snorkel AI", "Hiring Alias", "Careers", "careers@snorkel.ai", "You programmatically label data. I delivered infrastructure explanations in cost aware production focused language during my AWS job simulation.", "150+ employees", "Jan 2026 HN / Flag: Too big", "Red"],
    [44, "Labelbox", "Hiring Team", "Talent", "jobs@labelbox.com", "You build heavy data interfaces. I implemented cart order and payment orchestration while ensuring high uptime on Render.", "200+ employees", "March 2026 HN / Flag: Too big", "Red"],
    [45, "Scale AI", "Recruiting", "Talent", "careers@scale.com", "You process immense datasets. I used Python and Flask to serve an end to end machine learning pipeline securely.", "700+ employees", "Feb 2026 HN / Flag: Too big", "Red"],
    [46, "Replicate", "Ben", "Founder", "ben@replicate.com", "You host thousands of models. I containerized multi service architecture using Docker for API databases and Redis to ensure deployment parity.", "100+ employees", "April 2026 HN / Flag: Too big", "Red"],
    [47, "Anyscale", "Hiring Team", "Talent", "jobs@anyscale.com", "You scale distributed computing. I developed an enterprise grade platform featuring advanced moderation and reputation based voting logic.", "150+ employees", "Jan 2026 HN / Flag: Too big", "Red"],
    [48, "Together AI", "Hiring Alias", "Careers", "careers@together.ai", "You train open source models. I wrote structured technical documentation for onboarding contributors to my advanced Q&A platform.", "100+ employees", "March 2026 HN / Flag: Too big", "Red"],
    [49, "Weights & Biases", "Hiring Team", "Talent", "jobs@wandb.com", "You track developer ML metrics. I managed experiment monitoring and reproducibility using MLflow servers alongside Scikit learn.", "300+ employees", "Feb 2026 HN / Flag: Too big", "Red"],
    [50, "Weaviate", "Bob", "CEO", "bob@weaviate.io", "Vector databases need fast search. I optimized backend queries using MongoDB indexing to protect production APIs during my engineering internship.", "100+ employees", "April 2026 HN / Flag: Too big", "Red"]
]

# Append data and apply color fills
for row_idx, lead in enumerate(leads, start=2):
    ws.append(lead)
    tier_color = lead[8]
    
    # Apply color coding to the entire row
    for col_idx in range(1, len(headers) + 1):
        ws.cell(row=row_idx, column=col_idx).fill = fills.get(tier_color, PatternFill())
        
        # Enable text wrapping for the Fit Angle column
        if headers[col_idx - 1] == "Fit Angle":
            ws.cell(row=row_idx, column=col_idx).alignment = Alignment(wrap_text=True)

# Adjust column widths for readability
column_widths = {
    "A": 5,   # #
    "B": 20,  # Startup
    "C": 15,  # Contact
    "D": 15,  # Title
    "E": 35,  # Email
    "F": 65,  # Fit Angle
    "G": 20,  # Size / Stage
    "H": 40,  # Source / Notes
    "I": 10   # Tier
}

for col, width in column_widths.items():
    ws.column_dimensions[col].width = width

# Save the workbook
file_name = "startup_outreach_batch2.xlsx"
wb.save(file_name)
print(f"Spreadsheet successfully generated: {file_name}")