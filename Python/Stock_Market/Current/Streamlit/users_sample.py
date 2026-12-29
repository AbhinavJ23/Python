## This python file is just used to save user details as a JSON format.

AUTHORIZED_USERS = {
    "ADMIN": {
        #"username": "ADMIN",
        "FirstName":"Admin",
        "LastName":"Admin",
        "machine_id": "16-Char Alphanumeric Device ID",  # Replace with tester's 16-char Device ID
        "computer_name": "LAPTOP-1234ABCD",
        "expiry_date": "2026-12-31",
        "active": True,
        "System": "Windows",
        "Machine":"AMD64"
    },
    "TRIAL01": {
        #"username": "TRIAL01",
        "FirstName":"ABC",
        "LastName":"DEF",
        "machine_id": "16-Char Alphanumeric Device ID",  # Replace with tester's 16-char Device ID
        "computer_name": "LAPTOP-1234XYZ",
        "expiry_date": "2026-12-27",
        "active": True,
        "System": "Windows",
        "Machine":"INTEL"
    }
}