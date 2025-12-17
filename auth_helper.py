import streamlit as st
from supabase import create_client
from datetime import datetime

@st.cache_resource
def init_supabase():
    url = st.secrets["SUPABASE_URL"]
    key = st.secrets["SUPABASE_SERVICE_KEY"]
    return create_client(url, key)

supabase = init_supabase()
print("CONNECTED TO:", st.secrets["SUPABASE_URL"])

print(">>> DUMP TOKENS START")
rows = supabase.table("access_tokens").select("*").limit(5).execute()
for r in rows.data:
    print(repr(r["token"]))
print(">>> DUMP TOKENS END")


# ---------------------------------------------------------
# VERIFY TOKEN
# ---------------------------------------------------------
def clean_token(t):
    if not t:
        return ""
    return t.replace("\ufeff", "").replace("\r", "").replace("\n", "").strip()


def verify_token(email, token):
    token = clean_token(token)
    try:
        print("verify_token() received:", repr(token))

        result = (
            supabase.table("access_tokens")
            .select("*")
            .eq("token", token)
            .eq("used", False)
            .execute()
        )

        print("Token query result:", result.data)

        if not result.data:
            return False, "Invalid or already-used access token."

        supabase.table("access_tokens").update(
            {
                "used": True,
                "used_by": email,
                "used_at": datetime.utcnow().isoformat(),
            }
        ).eq("token", token).execute()

        return True, None

    except Exception as e:
        return False, str(e)


# ---------------------------------------------------------
# SIGNUP  (NO TOKEN CHECK HERE!)
# ---------------------------------------------------------
def signup(email, password, company=None, role=None, access_token=None):
    try:
        result = supabase.auth.sign_up(
            {
                "email": email,
                "password": password,
                "data": {
                    "company": company,
                    "role": role,
                    "token": access_token,
                },
            }
        )
        return True, None

    except Exception as e:
        return None, str(e)


# ---------------------------------------------------------
# LOGIN
# ---------------------------------------------------------
def login(email, password, token):
    try:
        token = clean_token(token)
        if token == "":
            return None, "Access token required."

        resp = supabase.auth.sign_in_with_password(
            {"email": email, "password": password}
        )
        return resp, None

    except Exception as e:
        return None, str(e)


# ---------------------------------------------------------
# LOGOUT + GET USER
# ---------------------------------------------------------
def logout():
    try:
        supabase.auth.sign_out()
    except:
        pass


def get_current_user():
    try:
        resp = supabase.auth.get_user()
        if resp and resp.user:
            return {"email": resp.user.email}
        return None
    except:
        return None
