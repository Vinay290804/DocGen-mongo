'''Set up the MongoDB connection using PyMongo and verify the connection by listing the available databases. Replace the placeholder with your actual MongoDB connection string.'''
%pip install Flask pymongo python-docx openpyxl
from pymongo import MongoClient

# Replace with your MongoDB connection string
mongo_uri = "mongodb://localhost:27017/"
client = None
try:
    client = MongoClient(mongo_uri)
    # Verify the connection by listing databases
    client.admin.command('ismaster')
    print("MongoDB connection successful.")
    print("Databases:", client.list_database_names())
except Exception as e:
    print(f"MongoDB connection failed: {e}")
#Define the MongoDB schemas for the templates, audit_logs, and documents collections using Python dictionaries.
templates_schema = {
    "name": {"type": "string", "required": True},
    "type": {"type": "string", "required": True, "allowed": ["offer letter", "appointment letter", "experience letter", "certificate"]},
    "content": {"type": "string", "required": True}, # Or consider a more structured format like JSON
    "created_at": {"type": "datetime", "default": "datetime.utcnow"},
    "updated_at": {"type": "datetime", "default": "datetime.utcnow"}
}

audit_logs_schema = {
    "event_type": {"type": "string", "required": True, "allowed": ["document generated", "template updated"]},
    "timestamp": {"type": "datetime", "default": "datetime.utcnow"},
    "user_id": {"type": "objectid", "required": True}, # Assuming user IDs will be MongoDB ObjectIds
    "template_id": {"type": "objectid"}, # Optional, if the event relates to a template
    "document_id": {"type": "objectid"}  # Optional, if the event relates to a document
}

documents_schema = {
    "name": {"type": "string", "required": True},
    "type": {"type": "string", "required": True, "allowed": ["offer letter", "appointment letter", "experience letter", "certificate"]},
    "generated_at": {"type": "datetime", "default": "datetime.utcnow"},
    "generated_by_user_id": {"type": "objectid", "required": True},
    "template_used_id": {"type": "objectid", "required": True}, # Link to the template used
    "generation_metadata": {"type": "dict"}, # Store information about data used (especially for bulk)
    "storage_location": {"type": "string"} # Or consider storing the document content directly if size permits
}

print("Schemas defined.")
#Define the functions to add, retrieve, update, and delete templates in MongoDB using the pymongo client and the defined templates_schema.
from bson.objectid import ObjectId
from datetime import datetime

db = client.document_generation_system # Use a specific database

def add_template(name: str, template_type: str, content: str):
    """Adds a new template to the database."""
    if template_type not in templates_schema["type"]["allowed"]:
        return {"status": "failure", "message": f"Invalid template type: {template_type}. Allowed types are: {templates_schema['type']['allowed']}"}

    template_data = {
        "name": name,
        "type": template_type,
        "content": content,
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    }
    try:
        result = db.templates.insert_one(template_data)
        return {"status": "success", "template_id": str(result.inserted_id)}
    except Exception as e:
        return {"status": "failure", "message": str(e)}

def get_template(template_id=None, name=None):
    """Retrieves a template by ID or name."""
    query = {}
    if template_id:
        try:
            query["_id"] = ObjectId(template_id)
        except Exception:
            return {"status": "failure", "message": "Invalid template ID format."}
    elif name:
        query["name"] = name
    else:
        return {"status": "failure", "message": "Please provide either template_id or name."}

    try:
        template = db.templates.find_one(query)
        if template:
            template['_id'] = str(template['_id']) # Convert ObjectId to string for easier handling
            return {"status": "success", "template": template}
        else:
            return {"status": "failure", "message": "Template not found."}
    except Exception as e:
        return {"status": "failure", "message": str(e)}

def update_template(template_id: str, updated_data: dict):
    """Updates an existing template by ID."""
    try:
        object_id = ObjectId(template_id)
    except Exception:
        return {"status": "failure", "message": "Invalid template ID format."}

    if "type" in updated_data and updated_data["type"] not in templates_schema["type"]["allowed"]:
         return {"status": "failure", "message": f"Invalid template type: {updated_data['type']}. Allowed types are: {templates_schema['type']['allowed']}"}

    updated_data["updated_at"] = datetime.utcnow()

    try:
        result = db.templates.update_one({"_id": object_id}, {"$set": updated_data})
        if result.matched_count > 0:
            return {"status": "success", "message": f"Template with ID {template_id} updated."}
        else:
            return {"status": "failure", "message": "Template not found."}
    except Exception as e:
        return {"status": "failure", "message": str(e)}

def delete_template(template_id: str):
    """Deletes a template by ID."""
    try:
        object_id = ObjectId(template_id)
    except Exception:
        return {"status": "failure", "message": "Invalid template ID format."}

    try:
        result = db.templates.delete_one({"_id": object_id})
        if result.deleted_count > 0:
            return {"status": "success", "message": f"Template with ID {template_id} deleted."}
        else:
            return {"status": "failure", "message": "Template not found."}
    except Exception as e:
        return {"status": "failure", "message": str(e)}

print("Template management functions defined.")
'''Implement the generate_single_document and generate_bulk_documents functions as described in the instructions. This involves retrieving templates, using data to generate documents (using string formatting as a simple templating mechanism), storing document metadata, and handling bulk generation from a file.'''
from datetime import datetime
import pandas as pd
from bson.objectid import ObjectId

db = client.document_generation_system # Ensure the database connection is available

def generate_single_document(template_id: str, user_id: str, data: dict):
    """
    Generates a single document from a template using provided data.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the document.
        data: A dictionary containing data to populate the template.

    Returns:
        A dictionary with status, message, and optionally document metadata or content.
    """
    # 2. Retrieve the specified template from the database.
    template_result = get_template(template_id=template_id)
    if template_result["status"] == "failure":
        return {"status": "failure", "message": f"Failed to retrieve template: {template_result['message']}"}

    template = template_result["template"]
    template_content = template["content"]

    # 3. Use the template content and the provided data to generate the document.
    # Using simple string formatting as a templating engine
    try:
        # Format the template content with the provided data.
        # This assumes the template content uses placeholders like {key}
        generated_content = template_content.format(**data)
    except KeyError as e:
        return {"status": "failure", "message": f"Missing data for placeholder in template: {e}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error during document generation: {e}"}

    # In a real application, you would generate a PDF/DOCX here and save it.
    # For this example, we'll just return the generated string content.
    # A placeholder for storage location is included in metadata.
    storage_location = f"generated_documents/{template_id}_{datetime.utcnow().timestamp()}.txt" # Example placeholder

    # 4. Store metadata about the generated document in the documents collection.
    document_metadata = {
        "name": f"Generated Document - {template.get('name', 'Unknown')}", # Example name
        "type": template["type"],
        "generated_at": datetime.utcnow(),
        "generated_by_user_id": ObjectId(user_id),
        "template_used_id": ObjectId(template_id),
        "generation_metadata": data, # Store the data used for generation
        "storage_location": storage_location # Store reference to the generated file
    }

    try:
        result = db.documents.insert_one(document_metadata)
        document_metadata["_id"] = str(result.inserted_id) # Convert ObjectId to string
        print(f"Document metadata stored with ID: {document_metadata['_id']}")
    except Exception as e:
        # Log this error, but still return the generated content if possible
        print(f"Failed to store document metadata: {e}")
        # Decide if you want to fail the whole process or just log the metadata failure
        # For this example, we'll return a failure status
        return {"status": "failure", "message": f"Failed to store document metadata: {e}"}


    # 5. Return the generated document content or a reference to its storage location, along with the document metadata.
    return {
        "status": "success",
        "generated_content": generated_content,
        "document_metadata": document_metadata
        # In a real system, you might return a file path or binary data
    }

def generate_bulk_documents(template_id: str, user_id: str, file_path: str):
    """
    Generates multiple documents from a template using data from a CSV/Excel file.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the documents.
        file_path: The path to the CSV or Excel file containing the data.

    Returns:
        A dictionary with status, a list of generated document metadata or references, and error information.
    """
    generated_documents_metadata = []
    errors = []

    # 7. Inside generate_bulk_documents, read the data from the specified CSV or Excel file.
    try:
        if file_path.lower().endswith('.csv'):
            df = pd.read_csv(file_path)
        elif file_path.lower().endswith(('.xls', '.xlsx')):
            df = pd.read_excel(file_path)
        else:
            return {"status": "failure", "message": "Unsupported file format. Please provide a CSV or Excel file."}
    except FileNotFoundError:
        return {"status": "failure", "message": f"File not found: {file_path}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error reading file {file_path}: {e}"}

    # Convert DataFrame rows to list of dictionaries
    data_rows = df.to_dict('records')

    # 8. Iterate through each row of data in the file and call generate_single_document for each row.
    for i, row_data in enumerate(data_rows):
        print(f"Generating document for row {i+1}...")
        # Ensure data is in the correct format (e.g., all keys are strings if needed by templating)
        row_data_str_keys = {str(k): v for k, v in row_data.items()}

        single_doc_result = generate_single_document(template_id, user_id, row_data_str_keys)

        if single_doc_result["status"] == "success":
            # 9. Store metadata for each generated document in the documents collection
            # This is handled within generate_single_document, we just collect the result
            if "document_metadata" in single_doc_result:
                generated_documents_metadata.append(single_doc_result["document_metadata"])
        else:
            # 10. Consider how to handle potential errors during bulk generation
            errors.append({"row": i + 1, "message": single_doc_result.get("message", "Unknown error")})
            print(f"Error generating document for row {i+1}: {single_doc_result.get('message', 'Unknown error')}")

    # 11. Return a list of generated document metadata or references.
    return {
        "status": "success" if not errors else "partial_success",
        "generated_documents": generated_documents_metadata,
        "errors": errors,
        "message": f"Bulk generation completed with {len(generated_documents_metadata)} documents generated and {len(errors)} errors."
    }

print("Document generation functions defined.")
'''Modify the generate_single_document function to return the generated content without storing it permanently, and create a new function preview_document that calls the modified function for preview purposes, fulfilling instructions 1, 2, and 3.'''
from bson.objectid import ObjectId
from datetime import datetime

# Assume db and get_template are available from previous steps

def generate_single_document(template_id: str, user_id: str, data: dict, for_preview: bool = False):
    """
    Generates a single document from a template using provided data.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the document.
        data: A dictionary containing data to populate the template.
        for_preview: Boolean flag to indicate if the generation is for preview.

    Returns:
        A dictionary with status, message, and optionally document metadata or content.
    """
    template_result = get_template(template_id=template_id)
    if template_result["status"] == "failure":
        return {"status": "failure", "message": f"Failed to retrieve template: {template_result['message']}"}

    template = template_result["template"]
    template_content = template["content"]

    try:
        generated_content = template_content.format(**data)
    except KeyError as e:
        return {"status": "failure", "message": f"Missing data for placeholder in template: {e}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error during document generation: {e}"}

    if for_preview:
        # Return content directly for preview without storing metadata or file
        return {
            "status": "success",
            "generated_content": generated_content
        }
    else:
        # Original logic for permanent storage and metadata saving
        storage_location = f"generated_documents/{template_id}_{datetime.utcnow().timestamp()}.txt" # Example placeholder

        document_metadata = {
            "name": f"Generated Document - {template.get('name', 'Unknown')}",
            "type": template["type"],
            "generated_at": datetime.utcnow(),
            "generated_by_user_id": ObjectId(user_id),
            "template_used_id": ObjectId(template_id),
            "generation_metadata": data,
            "storage_location": storage_location
        }

        try:
            result = db.documents.insert_one(document_metadata)
            document_metadata["_id"] = str(result.inserted_id)
            print(f"Document metadata stored with ID: {document_metadata['_id']}")
        except Exception as e:
            print(f"Failed to store document metadata: {e}")
            return {"status": "failure", "message": f"Failed to store document metadata: {e}"}

        return {
            "status": "success",
            "generated_content": generated_content, # Still return content, perhaps for immediate download/display
            "document_metadata": document_metadata
        }

def preview_document(template_id: str, user_id: str, data: dict):
    """
    Generates a document preview from a template and data.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user requesting the preview.
        data: A dictionary containing data to populate the template.

    Returns:
        A dictionary with status, message, and the generated content for preview.
    """
    # Call generate_single_document with for_preview=True
    preview_result = generate_single_document(template_id, user_id, data, for_preview=True)
    return preview_result

print("Modified generate_single_document and added preview_document function.")
'''Define the log_event function as described in the instructions, including handling of ObjectId conversion and inserting into the audit logs collection'''
from bson.objectid import ObjectId
from datetime import datetime

# Assume db and get_template are available from previous steps

def log_event(event_type: str, user_id: str, template_id: str = None, document_id: str = None):
    """
    Logs an event in the audit_logs collection.

    Args:
        event_type: The type of event (e.g., "document generated").
        user_id: The ID of the user who performed the action.
        template_id: Optional ID of the template involved.
        document_id: Optional ID of the document involved.
    """
    if event_type not in audit_logs_schema["event_type"]["allowed"]:
        print(f"Warning: Attempted to log invalid event type: {event_type}")
        return

    event_data = {
        "event_type": event_type,
        "timestamp": datetime.utcnow(),
    }

    try:
        event_data["user_id"] = ObjectId(user_id)
    except Exception:
        print(f"Error logging event: Invalid user_id format: {user_id}")
        return

    if template_id:
        try:
            event_data["template_id"] = ObjectId(template_id)
        except Exception:
            print(f"Warning: Invalid template_id format for event logging: {template_id}")

    if document_id:
        try:
            event_data["document_id"] = ObjectId(document_id)
        except Exception:
            print(f"Warning: Invalid document_id format for event logging: {document_id}")

    try:
        db.audit_logs.insert_one(event_data)
        print(f"Event logged: {event_type} by user {user_id}")
    except Exception as e:
        print(f"Error inserting audit log event: {e}")

print("log_event function defined.")
'''Modify the generate_single_document and generate_bulk_documents functions to include calls to log_event after successful document generation and metadata storage.'''
from bson.objectid import ObjectId
from datetime import datetime
import pandas as pd

# Assume db, get_template, and log_event are available from previous steps

def generate_single_document(template_id: str, user_id: str, data: dict, for_preview: bool = False):
    """
    Generates a single document from a template using provided data.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the document.
        data: A dictionary containing data to populate the template.
        for_preview: Boolean flag to indicate if the generation is for preview.

    Returns:
        A dictionary with status, message, and optionally document metadata or content.
    """
    template_result = get_template(template_id=template_id)
    if template_result["status"] == "failure":
        return {"status": "failure", "message": f"Failed to retrieve template: {template_result['message']}"}

    template = template_result["template"]
    template_content = template["content"]

    try:
        generated_content = template_content.format(**data)
    except KeyError as e:
        return {"status": "failure", "message": f"Missing data for placeholder in template: {e}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error during document generation: {e}"}

    if for_preview:
        # Return content directly for preview without storing metadata or file
        return {
            "status": "success",
            "generated_content": generated_content
        }
    else:
        # Original logic for permanent storage and metadata saving
        storage_location = f"generated_documents/{template_id}_{datetime.utcnow().timestamp()}.txt" # Example placeholder

        document_metadata = {
            "name": f"Generated Document - {template.get('name', 'Unknown')}",
            "type": template["type"],
            "generated_at": datetime.utcnow(),
            "generated_by_user_id": ObjectId(user_id),
            "template_used_id": ObjectId(template_id),
            "generation_metadata": data,
            "storage_location": storage_location
        }

        try:
            result = db.documents.insert_one(document_metadata)
            document_metadata["_id"] = str(result.inserted_id)
            print(f"Document metadata stored with ID: {document_metadata['_id']}")
            # Log the document generation event
            log_event(event_type="document generated", user_id=user_id, template_id=template_id, document_id=document_metadata["_id"])

        except Exception as e:
            print(f"Failed to store document metadata: {e}")
            return {"status": "failure", "message": f"Failed to store document metadata: {e}"}

        return {
            "status": "success",
            "generated_content": generated_content,
            "document_metadata": document_metadata
        }

def generate_bulk_documents(template_id: str, user_id: str, file_path: str):
    """
    Generates multiple documents from a template using data from a CSV/Excel file.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the documents.
        file_path: The path to the CSV or Excel file containing the data.

    Returns:
        A dictionary with status, a list of generated document metadata or references, and error information.
    """
    generated_documents_metadata = []
    errors = []
    generated_document_ids = [] # To collect IDs for bulk logging

    try:
        if file_path.lower().endswith('.csv'):
            df = pd.read_csv(file_path)
        elif file_path.lower().endswith(('.xls', '.xlsx')):
            df = pd.read_excel(file_path)
        else:
            return {"status": "failure", "message": "Unsupported file format. Please provide a CSV or Excel file."}
    except FileNotFoundError:
        return {"status": "failure", "message": f"File not found: {file_path}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error reading file {file_path}: {e}"}

    data_rows = df.to_dict('records')

    for i, row_data in enumerate(data_rows):
        print(f"Generating document for row {i+1}...")
        row_data_str_keys = {str(k): v for k, v in row_data.items()}

        single_doc_result = generate_single_document(template_id, user_id, row_data_str_keys, for_preview=False) # Ensure not in preview mode

        if single_doc_result["status"] == "success":
            if "document_metadata" in single_doc_result and "_id" in single_doc_result["document_metadata"]:
                generated_documents_metadata.append(single_doc_result["document_metadata"])
                generated_document_ids.append(single_doc_result["document_metadata"]["_id"]) # Collect ID
        else:
            errors.append({"row": i + 1, "message": single_doc_result.get("message", "Unknown error")})
            print(f"Error generating document for row {i+1}: {single_doc_result.get('message', 'Unknown error')}")

    # Log a single event for the bulk generation
    if generated_document_ids:
        # You could potentially store the list of document_ids in the generation_metadata
        # of the documents collection if needed for more detailed linking.
        # For a single bulk log event, we just log the fact that a bulk generation happened.
        # If granular logging per document is needed, the log_event call inside generate_single_document handles it.
        # Let's log a single event for the bulk operation referring to the template and user.
        log_event(event_type="bulk document generated", user_id=user_id, template_id=template_id)
        print(f"Logged bulk generation event for template {template_id} by user {user_id}")


    return {
        "status": "success" if not errors else "partial_success",
        "generated_documents": generated_documents_metadata,
        "errors": errors,
        "message": f"Bulk generation completed with {len(generated_documents_metadata)} documents generated and {len(errors)} errors."
    }

print("Document generation functions modified to include logging.")
#Define the roles, permissions, and a user schema, and outline how permissions would be enforced in the application logic.
# 1. Define roles and permissions
# This dictionary maps roles to a list of allowed permissions.
roles_permissions = {
    "Admin": [
        "create_template", "read_template", "update_template", "delete_template",
        "generate_document", "view_audit_logs", "manage_users" # Added manage_users permission
    ],
    "HR": [
        "create_template", "read_template", "update_template",
        "generate_document", "view_audit_logs"
    ],
    "Staff": [
        "read_template",
        "generate_document"
    ]
}

print("Roles and permissions defined.")
print(roles_permissions)

# 2. Consider adding a user schema
# Assuming a user schema is needed and not already present.
# This schema would be used for a 'users' collection in MongoDB.
user_schema = {
    "username": {"type": "string", "required": True, "unique": True},
    "password_hash": {"type": "string", "required": True}, # Store hashed passwords
    "role": {"type": "string", "required": True, "allowed": list(roles_permissions.keys())},
    "created_at": {"type": "datetime", "default": "datetime.utcnow"},
    "updated_at": {"type": "datetime", "default": "datetime.utcnow"}
}

print("\nUser schema defined.")
print(user_schema)

# 3. Outline how permissions will be enforced in backend logic
# This is a conceptual outline, not executable code.
# In a real application (Flask/Django/Express), this logic would be
# implemented in route handlers or middleware.

def check_permission(user_role: str, required_permission: str) -> bool:
    """
    Checks if a user with a given role has the required permission.

    Args:
        user_role: The role of the user (e.g., "Admin", "HR", "Staff").
        required_permission: The permission being checked (e.g., "create_template").

    Returns:
        True if the user has the permission, False otherwise.
    """
    # Ensure the role exists in our defined permissions
    if user_role in roles_permissions:
        # Check if the required permission is in the list of permissions for that role
        return required_permission in roles_permissions[user_role]
    else:
        # Role not found, deny permission
        return False

# Example usage (conceptual):
# Imagine a request comes in from a user with role "HR" trying to delete a template.
# user_role = "HR"
# required_permission = "delete_template"
# if check_permission(user_role, required_permission):
#     # Proceed with template deletion
#     print(f"User with role {user_role} has permission to {required_permission}.")
# else:
#     # Deny the action, return an error response
#     print(f"User with role {user_role} DOES NOT have permission to {required_permission}.")

# Another example: User with role "Admin" trying to view audit logs.
# user_role = "Admin"
# required_permission = "view_audit_logs"
# if check_permission(user_role, required_permission):
#     # Proceed with viewing logs
#     print(f"User with role {user_role} has permission to {required_permission}.")
# else:
#     # Deny the action
#     print(f"User with role {user_role} DOES NOT have permission to {required_permission}.")


print("\nPermission enforcement outline provided.")
'''Define the send_document_email function using smtplib and email.mime to construct and send emails with attachments, including error handling. Modify the document generation functions to optionally call this new function based on a send_email parameter.'''
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from datetime import datetime
import pandas as pd
from bson.objectid import ObjectId

# Assume db, get_template, log_event are available from previous steps

# --- Email Sending Function ---
def send_document_email(recipients: list, subject: str, body: str, document_content: bytes = None, document_filepath: str = None, document_name: str = "document.txt"):
    """
    Sends an email with a document attachment.

    Args:
        recipients: A list of recipient email addresses.
        subject: The subject of the email.
        body: The body of the email.
        document_content: The content of the document as bytes.
        document_filepath: The file path to the document.
        document_name: The name to use for the attached document.

    Returns:
        A dictionary with status and message.
    """
    # Configure your SMTP server details
    smtp_server = "your_smtp_server.com" # Replace with your SMTP server
    smtp_port = 587 # Replace with your SMTP port (e.g., 587 for TLS)
    sender_email = "your_email@your_domain.com" # Replace with your email address
    sender_password = "your_email_password" # Replace with your email password (use environment variables or secure storage in production)

    if not recipients:
        return {"status": "failure", "message": "No recipients specified for the email."}

    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = ", ".join(recipients) # Join list of recipients into a comma-separated string
    msg['Subject'] = subject

    msg.attach(MIMEText(body, 'plain'))

    # Attach the document
    if document_content is not None:
        part = MIMEApplication(document_content)
        part['Content-Disposition'] = f'attachment; filename="{document_name}"'
        msg.attach(part)
    elif document_filepath is not None:
        try:
            with open(document_filepath, "rb") as f:
                part = MIMEApplication(f.read())
                part['Content-Disposition'] = f'attachment; filename="{document_name}"'
                msg.attach(part)
        except FileNotFoundError:
            return {"status": "failure", "message": f"Attachment file not found: {document_filepath}"}
        except Exception as e:
            return {"status": "failure", "message": f"Error reading attachment file: {e}"}
    else:
        print("Warning: No document content or filepath provided for email attachment.")


    try:
        with smtplib.SMTP(smtp_server, smtp_port) as server:
            server.starttls() # Secure the connection
            server.login(sender_email, sender_password)
            text = msg.as_string()
            server.sendmail(sender_email, recipients, text)
        print(f"Email sent successfully to {recipients}")
        return {"status": "success", "message": "Email sent successfully."}
    except smtplib.SMTPAuthenticationError:
        return {"status": "failure", "message": "SMTP authentication failed. Check username and password."}
    except smtplib.SMTPConnectError as e:
         return {"status": "failure", "message": f"SMTP connection failed: {e}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error sending email: {e}"}


# --- Modified Document Generation Functions ---

def generate_single_document(template_id: str, user_id: str, data: dict, for_preview: bool = False, send_email: bool = False, recipient_email: str = None, email_subject: str = "Generated Document", email_body: str = "Please find your generated document attached."):
    """
    Generates a single document from a template using provided data and optionally emails it.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the document.
        data: A dictionary containing data to populate the template.
        for_preview: Boolean flag to indicate if the generation is for preview.
        send_email: Boolean flag to indicate if the generated document should be emailed.
        recipient_email: The email address of the recipient (if send_email is True).
        email_subject: The subject for the email.
        email_body: The body for the email.

    Returns:
        A dictionary with status, message, and optionally document metadata or content.
    """
    template_result = get_template(template_id=template_id)
    if template_result["status"] == "failure":
        return {"status": "failure", "message": f"Failed to retrieve template: {template_result['message']}"}

    template = template_result["template"]
    template_content = template["content"]

    try:
        generated_content = template_content.format(**data)
        # Convert generated content to bytes (assuming text for now)
        generated_content_bytes = generated_content.encode('utf-8')
    except KeyError as e:
        return {"status": "failure", "message": f"Missing data for placeholder in template: {e}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error during document generation: {e}"}

    if for_preview:
        return {
            "status": "success",
            "generated_content": generated_content
        }
    else:
        # Original logic for permanent storage and metadata saving
        # In a real application, this is where you'd save to a file (PDF/DOCX)
        # For this example, we'll just use a placeholder storage location
        storage_location = f"generated_documents/{template_id}_{datetime.utcnow().timestamp()}.txt" # Example placeholder
        document_name = f"{template.get('name', 'document')}_{datetime.utcnow().strftime('%Y%m%d')}.txt" # Example document name

        document_metadata = {
            "name": document_name,
            "type": template["type"],
            "generated_at": datetime.utcnow(),
            "generated_by_user_id": ObjectId(user_id),
            "template_used_id": ObjectId(template_id),
            "generation_metadata": data,
            "storage_location": storage_location
        }

        try:
            result = db.documents.insert_one(document_metadata)
            document_metadata["_id"] = str(result.inserted_id)
            print(f"Document metadata stored with ID: {document_metadata['_id']}")
            log_event(event_type="document generated", user_id=user_id, template_id=template_id, document_id=document_metadata["_id"])

            # --- Emailing logic ---
            if send_email and recipient_email:
                 # In a real scenario, you would attach the actual generated file (PDF/DOCX)
                 # For this example, we attach the generated content string as a .txt file
                email_result = send_document_email(
                    recipients=[recipient_email],
                    subject=email_subject,
                    body=email_body,
                    document_content=generated_content_bytes, # Attach the content as bytes
                    document_name=document_name # Use the generated document name
                )
                if email_result["status"] == "failure":
                    print(f"Failed to send email for document {document_metadata['_id']}: {email_result['message']}")
                    # Decide how to handle email failure - fail the whole process or log and continue?
                    # For now, we'll just print a warning and continue.

        except Exception as e:
            print(f"Failed to store document metadata or send email: {e}")
            return {"status": "failure", "message": f"Failed to store document metadata or send email: {e}"}


        return {
            "status": "success",
            "generated_content": generated_content,
            "document_metadata": document_metadata
        }

def generate_bulk_documents(template_id: str, user_id: str, file_path: str, send_email: bool = False, email_subject: str = "Generated Document", email_body: str = "Please find your generated document attached.", recipient_email_column: str = None):
    """
    Generates multiple documents from a template using data from a CSV/Excel file and optionally emails them.

    Args:
        template_id: The ID of the template to use.
        user_id: The ID of the user generating the documents.
        file_path: The path to the CSV or Excel file containing the data.
        send_email: Boolean flag to indicate if generated documents should be emailed.
        email_subject: The subject for the email.
        email_body: The body for the email.
        recipient_email_column: The name of the column in the data file containing recipient email addresses.

    Returns:
        A dictionary with status, a list of generated document metadata or references, and error information.
    """
    generated_documents_metadata = []
    errors = []
    generated_document_ids = []

    try:
        if file_path.lower().endswith('.csv'):
            df = pd.read_csv(file_path)
        elif file_path.lower().endswith(('.xls', '.xlsx')):
            df = pd.read_excel(file_path)
        else:
            return {"status": "failure", "message": "Unsupported file format. Please provide a CSV or Excel file."}
    except FileNotFoundError:
        return {"status": "failure", "message": f"File not found: {file_path}"}
    except Exception as e:
        return {"status": "failure", "message": f"Error reading file {file_path}: {e}"}

    data_rows = df.to_dict('records')

    if send_email and not recipient_email_column:
        return {"status": "failure", "message": "recipient_email_column must be specified for bulk email sending."}
    if send_email and recipient_email_column not in df.columns:
         return {"status": "failure", "message": f"Recipient email column '{recipient_email_column}' not found in the data file."}


    for i, row_data in enumerate(data_rows):
        print(f"Generating document for row {i+1}...")
        row_data_str_keys = {str(k): v for k, v in row_data.items()}

        # Determine recipient email for this row
        recipient_email = None
        if send_email and recipient_email_column in row_data:
             recipient_email = row_data[recipient_email_column]
             if not isinstance(recipient_email, str) or "@" not in recipient_email:
                 print(f"Warning: Invalid or missing email address for row {i+1}: {recipient_email}. Skipping email for this document.")
                 recipient_email = None # Invalidate if not a valid string email

        # Call generate_single_document, passing email parameters if needed
        single_doc_result = generate_single_document(
            template_id,
            user_id,
            row_data_str_keys,
            for_preview=False,
            send_email=send_email and recipient_email is not None, # Only attempt to email if send_email is True and a valid recipient is found
            recipient_email=recipient_email,
            email_subject=email_subject,
            email_body=email_body
        )

        if single_doc_result["status"] == "success":
            if "document_metadata" in single_doc_result and "_id" in single_doc_result["document_metadata"]:
                generated_documents_metadata.append(single_doc_result["document_metadata"])
                generated_document_ids.append(single_doc_result["document_metadata"]["_id"])
        else:
            errors.append({"row": i + 1, "message": single_doc_result.get("message", "Unknown error")})
            print(f"Error generating document for row {i+1}: {single_doc_result.get('message', 'Unknown error')}")

    # Log a single event for the bulk generation
    if generated_document_ids:
        log_event(event_type="bulk document generated", user_id=user_id, template_id=template_id)
        print(f"Logged bulk generation event for template {template_id} by user {user_id}")

    return {
        "status": "success" if not errors else "partial_success",
        "generated_documents": generated_documents_metadata,
        "errors": errors,
        "message": f"Bulk generation completed with {len(generated_documents_metadata)} documents generated and {len(errors)} errors."
    }

print("Email sending function defined and document generation functions modified.")
'''Initialize a Flask application and define the API endpoints for managing templates, document generation, preview, and audit logs, including basic error handling. Authentication/authorization will be placeholders for now.'''
from flask import Flask, request, jsonify
from bson.objectid import ObjectId
from datetime import datetime
import pandas as pd # Assuming pandas might be needed for file handling in endpoints

# Assume db, templates_schema, audit_logs_schema, documents_schema, roles_permissions, user_schema are available from previous steps
# Assume add_template, get_template, update_template, delete_template,
# generate_single_document, generate_bulk_documents, preview_document, log_event
# and check_permission are available from previous steps.

app = Flask(__name__)

# Placeholder for authentication/authorization middleware
# In a real app, this would check tokens, user roles, and call check_permission
def require_permission(permission):
    def decorator(func):
        def wrapper(*args, **kwargs):
            # --- Placeholder Authentication/Authorization Logic ---
            # In a real application:
            # 1. Get user identity from request (e.g., from a token)
            # 2. Get user's role (e.g., from a user database lookup)
            # 3. Call check_permission(user_role, permission)
            # 4. If True, call the original function (func(*args, **kwargs))
            # 5. If False, return jsonify({"message": "Permission denied"}), 403
            # --- End Placeholder ---

            # For now, assume all requests have permission for simplicity
            print(f"Placeholder: Checking permission '{permission}' - allowing access.")
            return func(*args, **kwargs)
        wrapper.__name__ = func.__name__ # Flask requires unique function names for endpoints
        return wrapper
    return decorator

# API Endpoints for Template Management

@app.route('/templates', methods=['POST'])
@require_permission('create_template')
def add_template_endpoint():
    """Endpoint to add a new template."""
    data = request.get_json()
    if not data:
        return jsonify({"status": "failure", "message": "No input data provided."}), 400

    name = data.get('name')
    template_type = data.get('type')
    content = data.get('content')
    user_id = data.get('user_id', 'placeholder_user_id') # Placeholder user_id

    if not all([name, template_type, content, user_id]):
        return jsonify({"status": "failure", "message": "Missing required fields: name, type, content, user_id."}), 400

    result = add_template(name, template_type, content)

    if result["status"] == "success":
        log_event(event_type="template created", user_id=user_id, template_id=result["template_id"]) # Log template creation
        return jsonify(result), 201 # 201 Created
    else:
        return jsonify(result), 400 # 400 Bad Request or other appropriate error

@app.route('/templates/<template_id>', methods=['GET'])
@require_permission('read_template')
def get_template_endpoint(template_id):
    """Endpoint to get a template by ID."""
    user_id = request.args.get('user_id', 'placeholder_user_id') # Placeholder user_id

    result = get_template(template_id=template_id)

    if result["status"] == "success":
        # Optionally log template read event, but might be too verbose
        # log_event(event_type="template read", user_id=user_id, template_id=template_id)
        return jsonify(result), 200 # 200 OK
    else:
        return jsonify(result), 404 # 404 Not Found

@app.route('/templates/<template_id>', methods=['PUT'])
@require_permission('update_template')
def update_template_endpoint(template_id):
    """Endpoint to update a template by ID."""
    data = request.get_json()
    if not data:
        return jsonify({"status": "failure", "message": "No input data provided for update."}), 400

    user_id = data.pop('user_id', 'placeholder_user_id') # Placeholder user_id, remove from update data

    result = update_template(template_id, data)

    if result["status"] == "success":
        log_event(event_type="template updated", user_id=user_id, template_id=template_id) # Log template update
        return jsonify(result), 200 # 200 OK
    else:
        return jsonify(result), 404 # 404 Not Found or 400 Bad Request if data invalid

@app.route('/templates/<template_id>', methods=['DELETE'])
@require_permission('delete_template')
def delete_template_endpoint(template_id):
    """Endpoint to delete a template by ID."""
    user_id = request.args.get('user_id', 'placeholder_user_id') # Placeholder user_id

    result = delete_template(template_id)

    if result["status"] == "success":
        log_event(event_type="template deleted", user_id=user_id, template_id=template_id) # Log template deletion
        return jsonify(result), 200 # 200 OK
    else:
        return jsonify(result), 404 # 404 Not Found

# API Endpoints for Document Generation

@app.route('/generate/single', methods=['POST'])
@require_permission('generate_document')
def generate_single_document_endpoint():
    """Endpoint to generate a single document."""
    data = request.get_json()
    if not data:
        return jsonify({"status": "failure", "message": "No input data provided."}), 400

    template_id = data.get('template_id')
    user_id = data.get('user_id', 'placeholder_user_id') # Placeholder user_id
    document_data = data.get('data') # Data to populate the template
    send_email = data.get('send_email', False)
    recipient_email = data.get('recipient_email')
    email_subject = data.get('email_subject', 'Generated Document')
    email_body = data.get('email_body', 'Please find your generated document attached.')


    if not all([template_id, user_id, document_data is not None]): # Check if document_data is provided (can be empty dict)
        return jsonify({"status": "failure", "message": "Missing required fields: template_id, user_id, data."}), 400

    result = generate_single_document(
        template_id=template_id,
        user_id=user_id,
        data=document_data,
        for_preview=False, # This endpoint is for final generation, not preview
        send_email=send_email,
        recipient_email=recipient_email,
        email_subject=email_subject,
        email_body=email_body
    )

    if result["status"] == "success":
        # The log_event is called inside generate_single_document
        return jsonify(result), 200 # 200 OK
    else:
        return jsonify(result), 400 # 400 Bad Request or other appropriate error

@app.route('/generate/bulk', methods=['POST'])
@require_permission('generate_document')
def generate_bulk_documents_endpoint():
    """Endpoint to generate documents in bulk from a file upload."""
    # This endpoint would typically handle file uploads, which is more complex in Flask.
    # For now, we'll assume the file is already accessible on the server
    # or the request body contains the file content/path.
    # A more robust implementation would use request.files

    data = request.get_json() # Assuming JSON body with file path for simplicity
    if not data:
        return jsonify({"status": "failure", "message": "No input data provided."}), 400

    template_id = data.get('template_id')
    user_id = data.get('user_id', 'placeholder_user_id') # Placeholder user_id
    file_path = data.get('file_path') # Assuming file_path is provided in the JSON body
    send_email = data.get('send_email', False)
    email_subject = data.get('email_subject', 'Generated Document')
    email_body = data.get('email_body', 'Please find your generated document attached.')
    recipient_email_column = data.get('recipient_email_column') # Column name for recipient emails in the file


    if not all([template_id, user_id, file_path]):
        return jsonify({"status": "failure", "message": "Missing required fields: template_id, user_id, file_path."}), 400

    # In a real Flask app with file upload:
    # if 'file' not in request.files:
    #     return jsonify({"status": "failure", "message": "No file part in the request."}), 400
    # file = request.files['file']
    # if file.filename == '':
    #     return jsonify({"status": "failure", "message": "No selected file."}), 400
    # if file:
    #     # Save the file temporarily and get the path
    #     file_path = f"/tmp/{file.filename}" # Example temporary path
    #     file.save(file_path)
    #     # Call generate_bulk_documents with file_path

    result = generate_bulk_documents(
        template_id=template_id,
        user_id=user_id,
        file_path=file_path,
        send_email=send_email,
        email_subject=email_subject,
        email_body=email_body,
        recipient_email_column=recipient_email_column
    )

    if result["status"] == "success" or result["status"] == "partial_success":
        # The log_event is called inside generate_bulk_documents
        return jsonify(result), 200 # 200 OK, even for partial success
    else:
        return jsonify(result), 400 # 400 Bad Request or other appropriate error

# API Endpoint for Document Preview

@app.route('/preview', methods=['POST'])
@require_permission('read_template') # Assuming preview requires reading templates, and potentially generate permission later
def preview_document_endpoint():
    """Endpoint to preview a document."""
    data = request.get_json()
    if not data:
        return jsonify({"status": "failure", "message": "No input data provided."}), 400

    template_id = data.get('template_id')
    user_id = data.get('user_id', 'placeholder_user_id') # Placeholder user_id
    document_data = data.get('data') # Data to populate the template for preview

    if not all([template_id, user_id, document_data is not None]): # Check if document_data is provided
        return jsonify({"status": "failure", "message": "Missing required fields: template_id, user_id, data."}), 400

    # The preview_document function internally calls generate_single_document with for_preview=True
    result = preview_document(
        template_id=template_id,
        user_id=user_id,
        data=document_data
    )

    if result["status"] == "success":
        return jsonify(result), 200 # 200 OK
    else:
        return jsonify(result), 400 # 400 Bad Request or other appropriate error

# API Endpoint for Viewing Audit Logs

@app.route('/auditlogs', methods=['GET'])
@require_permission('view_audit_logs')
def view_audit_logs_endpoint():
    """Endpoint to view audit logs."""
    user_id = request.args.get('user_id', 'placeholder_user_id') # Placeholder user_id
    # In a real application, you might add pagination, filtering by user, date range, etc.

    try:
        # Retrieve audit logs from MongoDB
        # Limit to a certain number for performance, e.g., last 100 logs
        # Or implement pagination based on query parameters
        logs = list(db.audit_logs.find().sort("timestamp", -1).limit(100))

        # Convert ObjectId to string for JSON serialization
        for log in logs:
            log['_id'] = str(log['_id'])
            if 'user_id' in log:
                 log['user_id'] = str(log['user_id'])
            if 'template_id' in log and log['template_id'] is not None:
                 log['template_id'] = str(log['template_id'])
            if 'document_id' in log and log['document_id'] is not None:
                 log['document_id'] = str(log['document_id'])


        # Optionally log the audit log view event itself? Probably too noisy.
        # log_event(event_type="viewed audit logs", user_id=user_id)

        return jsonify({"status": "success", "logs": logs}), 200 # 200 OK
    except Exception as e:
        return jsonify({"status": "failure", "message": f"Error retrieving audit logs: {e}"}), 500 # 500 Internal Server Error


# Basic Error Handling (Example)
@app.errorhandler(404)
def not_found_error(error):
    return jsonify({"status": "failure", "message": "Resource not found."}), 404

@app.errorhandler(405)
def method_not_allowed_error(error):
    return jsonify({"status": "failure", "message": "Method not allowed for this resource."}), 405

# You would typically run the Flask app with `app.run()` in a separate script
# or use a production-ready WSGI server. For this interactive environment,
# we just define the app and endpoints.

print("Flask application and API endpoints defined.")
'''Define sample data for templates, users, single document generation, and bulk document generation according to the provided schema and requirements, and print them.'''
from bson.objectid import ObjectId
from datetime import datetime

# 1. Define sample template data
sample_templates = [
    {
        "name": "Offer Letter Template",
        "type": "offer letter",
        "content": "Dear {employee_name},\n\nWe are pleased to offer you the position of {position} at a salary of {salary} per annum. Your start date will be {start_date}.\n\nSincerely,\n{company_name}",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    },
    {
        "name": "Appointment Letter Template",
        "type": "appointment letter",
        "content": "This letter is to confirm your appointment as {position} in the {department} department, effective {start_date}.\n\nTerms and conditions apply.\n\nRegards,\n{company_name}",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    },
    {
        "name": "Certificate of Completion",
        "type": "certificate",
        "content": "This certifies that {student_name} has successfully completed the course titled '{course_name}' on {completion_date}.\n\nIssued by,\n{organization_name}",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    }
]

# Add placeholder ObjectIds for templates (they would be generated by MongoDB)
# We'll use simple strings for now since we are not inserting into MongoDB yet.
for template in sample_templates:
    template['_id'] = str(ObjectId()) # Simulate MongoDB ObjectId

# 2. Define sample user data
sample_users = [
    {
        "_id": str(ObjectId()), # Simulate MongoDB ObjectId
        "username": "admin_user",
        "password_hash": "hashed_admin_password", # In production, store hashed passwords
        "role": "Admin",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    },
    {
        "_id": str(ObjectId()),
        "username": "hr_user",
        "password_hash": "hashed_hr_password",
        "role": "HR",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    },
    {
        "_id": str(ObjectId()),
        "username": "staff_user",
        "password_hash": "hashed_staff_password",
        "role": "Staff",
        "created_at": datetime.utcnow(),
        "updated_at": datetime.utcnow()
    }
]

# 3. Define sample data for document generation

# Sample data for single generation (e.g., for Offer Letter)
sample_single_data = {
    "employee_name": "Alice Smith",
    "position": "Software Engineer",
    "salary": "80,000",
    "start_date": "2025-09-01",
    "company_name": "Tech Solutions Inc."
}

# Sample data for bulk generation (mimicking CSV/Excel data)
# Includes an 'email' column for potential email functionality testing
sample_bulk_data = [
    {
        "employee_name": "Bob Johnson",
        "position": "Data Scientist",
        "salary": "95,000",
        "start_date": "2025-09-15",
        "company_name": "Data Insights LLC.",
        "email": "bob.johnson@example.com"
    },
    {
        "employee_name": "Charlie Brown",
        "position": "Project Manager",
        "salary": "100,000",
        "start_date": "2025-10-01",
        "company_name": "Project Gurus Ltd.",
        "email": "charlie.b@example.com"
    },
    {
        "employee_name": "Diana Prince",
        "position": "Marketing Specialist",
        "salary": "75,000",
        "start_date": "2025-09-20",
        "company_name": "Global Marketing Co.",
        "email": "diana.p@example.com"
    }
]

# Sample data for Certificate (bulk)
sample_certificate_data = [
    {
        "student_name": "Eve Adams",
        "course_name": "Advanced Python",
        "completion_date": "2025-08-25",
        "organization_name": "Skill Academy",
        "email": "eve.a@example.com"
    },
    {
        "student_name": "Frank White",
        "course_name": "Data Analysis with Pandas",
        "completion_date": "2025-08-25",
        "organization_name": "Skill Academy",
        "email": "frank.w@example.com"
    }
]


# 4. Print the created sample data and templates
print("--- Sample Templates ---")
for template in sample_templates:
    # Print without the full content for brevity if it's long
    print(f"ID: {template['_id']}, Name: {template['name']}, Type: {template['type']}, Content (Partial): {template['content'][:100]}...")
print("\n--- Sample Users ---")
for user in sample_users:
    print(f"ID: {user['_id']}, Username: {user['username']}, Role: {user['role']}")
print("\n--- Sample Single Generation Data ---")
print(sample_single_data)
print("\n--- Sample Bulk Generation Data (Offer Letter type) ---")
print(sample_bulk_data)
print("\n--- Sample Bulk Generation Data (Certificate type) ---")
print(sample_certificate_data)
'''Create a basic HTML structure, include input fields for template and user selection, data input (textarea and file upload), buttons for actions, a preview area, and sections for messages, with basic inline CSS for styling and placeholder JavaScript.'''
%%writefile index.html
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Document Generation System</title>
    <style>
        body {
            font-family: sans-serif;
            margin: 20px;
            line-height: 1.6;
            background-color: #f4f4f4;
        }
        .container {
            max-width: 900px;
            margin: auto;
            background: #fff;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 0 10px rgba(0, 0, 0, 0.1);
        }
        h1, h2 {
            color: #333;
            border-bottom: 1px solid #eee;
            padding-bottom: 10px;
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 5px;
            font-weight: bold;
        }
        select, textarea, input[type="text"], input[type="file"] {
            width: calc(100% - 22px); /* Adjust for padding/border */
            padding: 10px;
            margin-bottom: 10px;
            border: 1px solid #ddd;
            border-radius: 4px;
        }
        textarea {
            height: 150px;
            resize: vertical;
        }
        button {
            background-color: #5cb85c;
            color: white;
            padding: 10px 15px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-size: 16px;
            margin-right: 10px;
        }
        button:hover {
            background-color: #4cae4c;
        }
        .button-group {
            margin-top: 15px;
            margin-bottom: 20px;
        }
        #preview-area {
            border: 1px solid #ddd;
            padding: 15px;
            margin-top: 20px;
            background-color: #f9f9f9;
            white-space: pre-wrap; /* Preserve formatting and wrap text */
            min-height: 100px;
            border-radius: 4px;
        }
        #messages {
            margin-top: 20px;
            padding: 10px;
            border-radius: 4px;
        }
        .message.success {
            background-color: #dff0d8;
            color: #3c763d;
            border: 1px solid #d6e9c6;
        }
        .message.error {
            background-color: #f2dede;
            color: #a94442;
            border: 1px solid #ebccd1;
        }
        .message.info {
            background-color: #d9edf7;
            color: #31708f;
            border: 1px solid #bce8f1;
        }
    </style>
</head>
<body>

    <div class="container">
        <h1>Document Generation System</h1>

        <div class="section">
            <h2>Inputs</h2>

            <label for="template-select">Select Template:</label>
            <select id="template-select">
                <!-- Options will be populated by JavaScript -->
                 <option value="68adf7c69eaa6e1ec62ede15">Certificate of Completion</option>
                 <option value="offer_letter_id_placeholder">Offer Letter Template</option>
                 <option value="appointment_letter_id_placeholder">Appointment Letter Template</option>
            </select>

            <label for="user-select">Select User:</label>
            <select id="user-select">
                <!-- Options will be populated by JavaScript -->
                <option value="68adf7c69eaa6e1ec62ede18">staff_user</option>
                 <option value="admin_user_id_placeholder">admin_user</option>
                 <option value="hr_user_id_placeholder">hr_user</option>
            </select>

            <label for="generation-type">Generation Type:</label>
            <input type="radio" id="single-gen" name="generation-type" value="single" checked>
            <label for="single-gen" style="display: inline-block; margin-right: 15px;">Single</label>
            <input type="radio" id="bulk-gen" name="generation-type" value="bulk">
            <label for="bulk-gen" style="display: inline-block;">Bulk (CSV/Excel)</label>

            <div id="single-input-area">
                <label for="data-input">Data for Single Generation (JSON):</label>
                <textarea id="data-input" placeholder='e.g., {"employee_name": "John Doe", "position": "Developer", "salary": "90000", "start_date": "2025-10-01", "company_name": "Awesome Corp."}'></textarea>
            </div>

            <div id="bulk-input-area" style="display: none;">
                 <label for="file-input">Upload Data File (CSV/Excel):</label>
                 <input type="file" id="file-input">
                 <label for="email-column">Recipient Email Column (for bulk email):</label>
                 <input type="text" id="email-column" placeholder="e.g., email">
            </div>

             <div class="button-group">
                <button id="preview-button">Preview Document</button>
                <button id="generate-single-button">Generate Single Document</button>
                <button id="generate-bulk-button" style="display: none;">Generate Bulk Documents</button>
                <input type="checkbox" id="send-email-checkbox">
                <label for="send-email-checkbox" style="display: inline-block; font-weight: normal;">Send Email</label>
            </div>
        </div>

        <div class="section">
            <h2>Preview</h2>
            <div id="preview-area">Select template, user, enter data, and click "Preview Document".</div>
        </div>

         <div class="section">
            <h2>Messages</h2>
            <div id="messages"></div>
        </div>

    </div>

    <script>
        // Basic JavaScript to handle UI interactions and simulated API calls

        const templateSelect = document.getElementById('template-select');
        const userSelect = document.getElementById('user-select');
        const singleGenRadio = document.getElementById('single-gen');
        const bulkGenRadio = document.getElementById('bulk-gen');
        const singleInputArea = document.getElementById('single-input-area');
        const bulkInputArea = document.getElementById('bulk-input-area');
        const dataInput = document.getElementById('data-input');
        const fileInput = document.getElementById('file-input');
        const emailColumnInput = document.getElementById('email-column');
        const previewButton = document.getElementById('preview-button');
        const generateSingleButton = document.getElementById('generate-single-button');
        const generateBulkButton = document.getElementById('generate-bulk-button');
        const sendEmailCheckbox = document.getElementById('send-email-checkbox');
        const previewArea = document.getElementById('preview-area');
        const messagesArea = document.getElementById('messages');

        // Function to display messages
        function displayMessage(message, type = 'info') {
            const messageDiv = document.createElement('div');
            messageDiv.classList.add('message', type);
            messageDiv.textContent = message;
            messagesArea.innerHTML = ''; // Clear previous messages
            messagesArea.appendChild(messageDiv);
        }

        // Toggle between single and bulk input areas
        singleGenRadio.addEventListener('change', () => {
            singleInputArea.style.display = 'block';
            bulkInputArea.style.display = 'none';
            generateSingleButton.style.display = 'inline-block';
            generateBulkButton.style.display = 'none';
            previewButton.style.display = 'inline-block'; // Preview is for single data
        });

        bulkGenRadio.addEventListener('change', () => {
            singleInputArea.style.display = 'none';
            bulkInputArea.style.display = 'block';
            generateSingleButton.style.display = 'none';
            generateBulkButton.style.display = 'inline-block';
             previewButton.style.display = 'none'; // Disable preview for bulk
        });

        // Simulate API call function (replace with actual fetch calls later)
        async function simulateApiCall(endpoint, method, body = null, isFile = false) {
            displayMessage(`Simulating API call to ${endpoint}...`, 'info');
            console.log(`Simulating ${method} request to ${endpoint}`);
            console.log("Body:", body);

            // Simulate network delay
            await new Promise(resolve => setTimeout(resolve, 1000));

            // --- Simulated Backend Responses ---
            if (endpoint === '/preview' && method === 'POST') {
                 try {
                     const data = JSON.parse(body.data); // Assuming data is JSON string in body
                     const generatedContent = `Simulated Preview:\nTemplate ID: ${body.template_id}\nUser ID: ${body.user_id}\nData: ${JSON.stringify(data, null, 2)}`;
                     displayMessage('Preview generated successfully (simulated).', 'success');
                     return { status: 'success', generated_content: generatedContent };
                 } catch (e) {
                      displayMessage(`Invalid JSON data: ${e.message}`, 'error');
                      return { status: 'failure', message: 'Invalid JSON data provided.' };
                 }

            } else if (endpoint === '/generate/single' && method === 'POST') {
                 try {
                     const data = JSON.parse(body.data);
                     const sendEmail = body.send_email;
                     const recipientEmail = body.recipient_email;
                      const simulatedDocId = 'doc_' + Math.random().toString(36).substr(2, 9);
                     const generatedContent = `Simulated Generated Document:\nID: ${simulatedDocId}\nTemplate ID: ${body.template_id}\nUser ID: ${body.user_id}\nData: ${JSON.stringify(data, null, 2)}\nEmail Sent: ${sendEmail ? 'Yes' + (recipientEmail ? ' to ' + recipientEmail : '') : 'No'}`;

                     displayMessage(`Single document generated successfully (simulated). Document ID: ${simulatedDocId}`, 'success');
                     return { status: 'success', document_metadata: { _id: simulatedDocId }, generated_content: generatedContent };
                 } catch (e) {
                     displayMessage(`Invalid JSON data: ${e.message}`, 'error');
                     return { status: 'failure', message: 'Invalid JSON data provided.' };
                 }
            } else if (endpoint === '/generate/bulk' && method === 'POST') {
                 if (!isFile) {
                      displayMessage('Simulated bulk generation expects file data.', 'error');
                      return { status: 'failure', message: 'File data expected for bulk generation.' };
                 }
                  const simulatedDocs = [
                      { _id: 'bulk_doc_1', name: 'Doc 1' },
                      { _id: 'bulk_doc_2', name: 'Doc 2' },
                      // ... more simulated docs based on file content
                  ];
                 const emailColumn = body.recipient_email_column;
                 const sendEmail = body.send_email;
                 displayMessage(`Bulk generation initiated (simulated). Processing file: ${body.file.name}. Emailing: ${sendEmail ? 'Yes' + (emailColumn ? ' using column ' + emailColumn : '') : 'No'}`, 'info');
                 // Simulate some success and maybe an error
                  const simulatedResult = {
                      status: 'partial_success',
                      generated_documents: simulatedDocs,
                      errors: [{ row: 3, message: 'Missing required data' }],
                      message: `Simulated Bulk generation completed with ${simulatedDocs.length} documents generated and 1 error.`
                  };
                 displayMessage(simulatedResult.message, simulatedResult.status === 'success' ? 'success' : 'error');
                  return simulatedResult;

            } else {
                // Default simulated response
                displayMessage(`Simulated call to ${endpoint} successful.`, 'success');
                return { status: 'success', message: 'Simulated operation successful.' };
            }
            // --- End Simulated Backend Responses ---
        }

        // Event listeners for buttons
        previewButton.addEventListener('click', async () => {
            const templateId = templateSelect.value;
            const userId = userSelect.value;
            const data = dataInput.value;

            if (!templateId || !userId || !data) {
                displayMessage('Please select a template and user, and provide data for preview.', 'error');
                return;
            }

             try {
                  // Attempt to parse JSON data
                  JSON.parse(data);
              } catch (e) {
                   displayMessage(`Invalid JSON data format: ${e.message}`, 'error');
                   return;
              }


            const result = await simulateApiCall('/preview', 'POST', {
                template_id: templateId,
                user_id: userId,
                data: data // Send data as string, backend will parse
            });

            if (result.status === 'success') {
                previewArea.textContent = result.generated_content || 'No preview content returned.';
                 displayMessage('Preview generated successfully (simulated).', 'success');
            } else {
                previewArea.textContent = 'Failed to generate preview.';
                displayMessage(`Preview failed: ${result.message}`, 'error');
            }
        });

        generateSingleButton.addEventListener('click', async () => {
            const templateId = templateSelect.value;
            const userId = userSelect.value;
            const data = dataInput.value;
            const sendEmail = sendEmailCheckbox.checked;
            const recipientEmail = sendEmail ? prompt("Enter recipient email for single generation:") : null;


            if (!templateId || !userId || !data) {
                displayMessage('Please select a template and user, and provide data for single generation.', 'error');
                return;
            }

             try {
                  // Attempt to parse JSON data
                  JSON.parse(data);
              } catch (e) {
                   displayMessage(`Invalid JSON data format: ${e.message}`, 'error');
                   return;
              }

            if (sendEmail && !recipientEmail) {
                 displayMessage('Please provide a recipient email address to send the document.', 'error');
                 return;
            }


            const result = await simulateApiCall('/generate/single', 'POST', {
                template_id: templateId,
                user_id: userId,
                data: data, // Send data as string
                send_email: sendEmail,
                recipient_email: recipientEmail
            });

            if (result.status === 'success') {
                 displayMessage(`Single document generated successfully (simulated). Document ID: ${result.document_metadata._id}`, 'success');
                 previewArea.textContent = result.generated_content || 'Document generated, no preview content returned by simulation.';
            } else {
                displayMessage(`Single document generation failed: ${result.message}`, 'error');
                previewArea.textContent = 'Failed to generate document.';
            }
        });

         generateBulkButton.addEventListener('click', async () => {
             const templateId = templateSelect.value;
             const userId = userSelect.value;
             const file = fileInput.files[0];
             const sendEmail = sendEmailCheckbox.checked;
             const emailColumn = emailColumnInput.value.trim();

             if (!templateId || !userId || !file) {
                 displayMessage('Please select a template and user, and upload a data file for bulk generation.', 'error');
                 return;
             }

              if (sendEmail && !emailColumn) {
                  displayMessage('Please enter the Recipient Email Column name for bulk email sending.', 'error');
                  return;
              }

             // In a real application, you would send the file using FormData
             const formData = new FormData();
             formData.append('template_id', templateId);
             formData.append('user_id', userId);
             formData.append('file', file);
             formData.append('send_email', sendEmail);
             formData.append('recipient_email_column', emailColumn);


             // Simulate sending file data (this is a simplification)
              const result = await simulateApiCall('/generate/bulk', 'POST', {
                   template_id: templateId,
                   user_id: userId,
                   file: { name: file.name, size: file.size }, // Simulate file info
                   send_email: sendEmail,
                   recipient_email_column: emailColumn
              }, true); // Indicate it's a file upload simulation

             if (result.status === 'success' || result.status === 'partial_success') {
                 displayMessage(result.message, result.status === 'success' ? 'success' : 'error');
                  // You might list generated document IDs or errors here
                  console.log("Simulated Bulk Generation Result:", result);
             } else {
                  displayMessage(`Bulk generation failed: ${result.message}`, 'error');
             }

         });

        // Initial state based on default radio button
        singleInputArea.style.display = 'block';
        bulkInputArea.style.display = 'none';
        generateSingleButton.style.display = 'inline-block';
        generateBulkButton.style.display = 'none';
        previewButton.style.display = 'inline-block';


         // Populate sample data (for demo purposes, hardcoded or fetched from a /data endpoint)
         const sampleUsers = [
              { _id: '68adf7c69eaa6e1ec62ede18', username: 'staff_user' }, // Use the existing staff_user ID
              { _id: 'admin_user_id_placeholder', username: 'admin_user' },
              { _id: 'hr_user_id_placeholder', username: 'hr_user' }
         ];

         const sampleTemplates = [
             { _id: '68adf7c69eaa6e1ec62ede15', name: 'Certificate of Completion' }, // Use the existing template ID
             { _id: 'offer_letter_id_placeholder', name: 'Offer Letter Template' },
             { _id: 'appointment_letter_id_placeholder', name: 'Appointment Letter Template' }
         ];

         function populateSelect(selectElement, items, valueKey, textKey) {
             selectElement.innerHTML = ''; // Clear existing options
             items.forEach(item => {
                 const option = document.createElement('option');
                 option.value = item[valueKey];
                 option.textContent = item[textKey];
                 selectElement.appendChild(option);
             });
         }

         populateSelect(userSelect, sampleUsers, '_id', 'username');
         populateSelect(templateSelect, sampleTemplates, '_id', 'name');

         // Set default single generation data using the sample data
         const sampleSingleData = {
             "employee_name": "Alice Smith",
             "position": "Software Engineer",
             "salary": "80,000",
             "start_date": "2025-09-01",
             "company_name": "Tech Solutions Inc."
         };
         dataInput.value = JSON.stringify(sampleSingleData, null, 2);


    </script>
</body>
</html>
# 1. Review of Existing Code

# Template Management (add_template, get_template, update_template, delete_template):
# - Code structure is functional, uses ObjectId for IDs.
# - Basic input validation for template type is present.
# - Error handling for MongoDB operations and invalid IDs is included.
# - Improvement: Could add more robust input validation (e.g., check if 'name' is empty, sanitize content).
# - Improvement: Error messages could be more specific in some cases.

# Document Generation (generate_single_document, generate_bulk_documents):
# - Uses string formatting for templating, which is basic. A more robust templating engine (like Jinja2) would be better for complex documents and handling missing keys gracefully.
# - Handles single data (dict) and bulk data (from file).
# - Uses pandas for file reading (CSV/Excel), which is appropriate.
# - Includes placeholder for storage location. Actual file saving (PDF/DOCX) is not implemented.
# - Logs generation events.
# - Includes optional email sending via a separate function.
# - Error handling for file reading, template retrieval, and data formatting is present.
# - Improvement: Actual PDF/DOCX generation and saving are major missing pieces.
# - Improvement: More detailed error reporting for bulk generation (e.g., which specific data points caused errors).
# - Improvement: Handling of different data types from CSV/Excel (e.g., numbers, dates) in the templating process.

# Preview Functionality (preview_document, modification to generate_single_document):
# - Implemented by reusing generate_single_document with a flag.
# - Returns generated content as a string, which is suitable for text previews.
# - Improvement: For rich document types (PDF/DOCX), preview might involve generating a temporary file or image representation.

# Audit Trail (log_event):
# - Basic logging of event type, user, template, and document IDs.
# - Validation for event type and ID formats included.
# - Error handling for MongoDB insertion is present.
# - Improvement: Could log more detailed context depending on the event type.

# Role-based Access Control (roles_permissions, user_schema, check_permission, require_permission decorator):
# - Roles and permissions are defined.
# - User schema is outlined.
# - `check_permission` function is conceptual.
# - `require_permission` Flask decorator is a placeholder.
# - Major Missing Piece: Actual user authentication, fetching user roles, and integrating `check_permission` into the Flask decorator.

# Flask API Endpoints:
# - Endpoints defined for template management, generation (single/bulk), preview, and audit logs.
# - Use Flask's routing and request handling.
# - Basic JSON request/response handling.
# - Placeholder `require_permission` decorator applied to endpoints.
# - Error handling for missing input and basic HTTP errors.
# - File upload handling for bulk generation is conceptual/simplified (assumes file_path in JSON).
# - Improvement: Proper file upload handling using `request.files`.
# - Improvement: More specific HTTP status codes and error messages.
# - Improvement: Input validation at the API level before calling backend functions.

# Email Sending (send_document_email):
# - Uses standard libraries (smtplib, email.mime).
# - Handles attaching content as bytes or from a file path.
# - Basic SMTP configuration and error handling included.
# - Improvement: Secure handling of SMTP credentials (environment variables).
# - Improvement: More robust error handling and reporting for email sending failures, especially in bulk.

# 2. Areas for Potential Improvement/Refinement:
# - **Core Functionality:** Implement actual PDF/DOCX generation (using libraries like python-docx, reportlab, or integrating with external services).
# - **Templating:** Replace simple string formatting with a robust templating engine (e.g., Jinja2, or a dedicated document templating library).
# - **Authentication & Authorization:** Implement a full authentication system (e.g., using Flask-Login or JWTs) and integrate the `check_permission` logic into the Flask decorator.
# - **File Handling:** Implement secure and proper file upload handling in the Flask bulk generation endpoint. Manage temporary files securely.
# - **Error Handling:** Centralized error handling, more specific error types and messages, better logging of errors.
# - **Input Validation:** Implement comprehensive input validation at both the API endpoint level and within backend functions.
# - **Database Interactions:** Implement indexing in MongoDB for frequently queried fields (e.g., user_id, template_id, timestamps in audit logs). Consider connection pooling.
# - **Scalability:** For high-volume bulk generation, consider asynchronous processing (e.g., using Celery with a message queue).
# - **Preview Accuracy:** Ensure the preview accurately reflects the final generated document format (especially after implementing PDF/DOCX generation).
# - **Configuration:** Externalize configuration for MongoDB connection, SMTP settings, etc.

# 3. Plan for Local Testing (Mock MongoDB):
# - Use `mongomock-motor` or a similar library to create a mock MongoDB database in memory for testing backend functions.
# - For testing functions that interact with the database (add_template, get_template, log_event, etc.), instantiate the mock client and pass the mock database connection to the functions.
# - Assert that data is correctly inserted, retrieved, updated, or deleted in the mock database.
# - Assert that `log_event` is called with the correct parameters.

# 4. Outline Specific Test Cases:

# API Endpoint Test Cases (Conceptual, using a testing framework like Flask-Testing or pytest with Flask client):
# - **POST /templates:**
#   - Success: Valid template data, authenticated user with 'create_template' permission. Expect 201 and template ID.
#   - Failure: Missing required fields (name, type, content). Expect 400.
#   - Failure: Invalid template type. Expect 400.
#   - Failure: Duplicate template name (if uniqueness constraint added). Expect 400 or 409.
#   - Failure: Unauthenticated user or user without 'create_template' permission. Expect 403 (once auth is implemented).
# - **GET /templates/<template_id>:**
#   - Success: Valid template ID, authenticated user with 'read_template' permission. Expect 200 and template data.
#   - Failure: Invalid template ID format. Expect 400.
#   - Failure: Template ID not found. Expect 404.
#   - Failure: Unauthenticated user or user without 'read_template' permission. Expect 403.
# - **PUT /templates/<template_id>:**
#   - Success: Valid template ID, valid update data, authenticated user with 'update_template' permission. Expect 200.
#   - Failure: Invalid template ID format. Expect 400.
#   - Failure: Template ID not found. Expect 404.
#   - Failure: Invalid update data (e.g., invalid type). Expect 400.
#   - Failure: Unauthenticated user or user without 'update_template' permission. Expect 403.
# - **DELETE /templates/<template_id>:**
#   - Success: Valid template ID, authenticated user with 'delete_template' permission. Expect 200.
#   - Failure: Invalid template ID format. Expect 400.
#   - Failure: Template ID not found. Expect 404.
#   - Failure: Unauthenticated user or user without 'delete_template' permission. Expect 403.
# - **POST /generate/single:**
#   - Success: Valid template ID, valid data, authenticated user with 'generate_document' permission. Expect 200 and generated content/metadata.
#   - Success: Valid template ID, valid data, send_email=True, valid recipient_email. Expect 200 and email function called (mocked).
#   - Failure: Missing required fields (template_id, data). Expect 400.
#   - Failure: Template ID not found. Expect 400 (or 404 if get_template returns 404).
#   - Failure: Data missing keys required by template. Expect 400.
#   - Failure: send_email=True but no recipient_email. Expect 400.
#   - Failure: Unauthenticated user or user without 'generate_document' permission. Expect 403.
# - **POST /generate/bulk:**
#   - Success: Valid template ID, valid file upload (mocked), authenticated user with 'generate_document' permission. Expect 200.
#   - Success: Valid template ID, valid file, send_email=True, valid recipient_email_column. Expect 200 and email function called for each row (mocked).
#   - Failure: Missing required fields (template_id, file_path/file). Expect 400.
#   - Failure: Unsupported file format. Expect 400.
#   - Failure: File not found (if using path). Expect 400.
#   - Failure: Template ID not found. Expect 400.
#   - Failure: send_email=True but no recipient_email_column. Expect 400.
#   - Failure: recipient_email_column not found in file. Expect 400.
#   - Failure: Unauthenticated user or user without 'generate_document' permission. Expect 403.
#   - Test cases for partial success (some rows fail).
# - **POST /preview:**
#   - Success: Valid template ID, valid data. Expect 200 and generated content.
#   - Failure: Missing required fields (template_id, data). Expect 400.
#   - Failure: Template ID not found. Expect 400.
#   - Failure: Data missing keys required by template. Expect 400.
# - **GET /auditlogs:**
#   - Success: Authenticated user with 'view_audit_logs' permission. Expect 200 and list of logs.
#   - Failure: Unauthenticated user or user without 'view_audit_logs' permission. Expect 403.
#   - Test cases for filtering/pagination (if implemented).

# Backend Function Test Cases (Using mock MongoDB and potentially mocking email/file operations):
# - Test `add_template` with valid/invalid data, check insertion and return value.
# - Test `get_template` with existing/non-existing/invalid IDs/names, check return value.
# - Test `update_template` with existing/non-existing/invalid IDs, valid/invalid update data, check update and return value.
# - Test `delete_template` with existing/non-existing/invalid IDs, check deletion and return value.
# - Test `log_event` with valid/invalid event types, valid/invalid IDs, check insertion in mock logs collection.
# - Test `generate_single_document` with valid/invalid template IDs, valid/invalid data, check generated content and metadata storage (mocked). Test with `for_preview=True/False`. Test with `send_email=True/False` (mocking `send_document_email`).
# - Test `generate_bulk_documents` with valid/invalid template IDs, valid/invalid file paths (mocking file read), check generated metadata storage and error handling for individual rows. Test with `send_email` and `recipient_email_column` (mocking email sending).
# - Test `send_document_email` with valid/invalid recipients, with/without attachments, mock SMTP server interactions to check if `sendmail` is called correctly.

# 5. Testing File Upload and Bulk Generation without Full Flask Server:
# - **Unit Testing:** For `generate_bulk_documents`, mock the `pd.read_csv` or `pd.read_excel` function to return a pandas DataFrame from sample data (like `sample_bulk_data`). This allows testing the core logic of iterating through rows and calling `generate_single_document`.
# - **Integration Testing (Conceptual):** If setting up a minimal Flask test client is possible, you could simulate a file upload request using `BytesIO` to create a file-like object from sample data and pass it to the test client. This would test the Flask endpoint's handling of the file input.
# - **Manual Testing:** Prepare actual sample CSV/Excel files with `sample_bulk_data` and `sample_certificate_data`. If a Flask server could be run externally, these files could be uploaded via the frontend or a tool like Postman.

# 6. Necessary Refinements and Further Implementation Steps:
# - Implement actual document generation (PDF/DOCX).
# - Integrate a proper templating engine.
# - Implement full user authentication and role-based authorization logic.
# - Implement secure file upload and temporary file management.
# - Enhance error handling and logging.
# - Add input validation at API and function levels.
# - Implement pagination and filtering for audit logs and potentially templates/documents.
# - Securely handle sensitive information (passwords, SMTP credentials).
# - Write comprehensive unit and integration tests using testing frameworks (e.g., pytest, Flask-Testing, mongomock-motor).
# - Create a detailed README, including setup instructions, API documentation, and demo steps.
# - Prepare MongoDB seed data script.
# - Finalize the demo script/instructions.

print("Review and testing plan outlined.")





