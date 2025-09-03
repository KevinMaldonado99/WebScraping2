import os
from dotenv import load_dotenv
load_dotenv()

print("CLIENT_SECRET:", repr(os.getenv("CLIENT_SECRET")))
