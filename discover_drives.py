#!/usr/bin/env python3
"""
SharePoint Drive Discovery Tool

Discovers all document libraries (drives) available in a SharePoint site
and displays their drive IDs for configuration purposes.
"""

import os
import sys
import requests
from typing import Optional, List, Dict, Any


def get_access_token(tenant_id: str, client_id: str, client_secret: str) -> Optional[str]:
    """
    Get OAuth2 access token for SharePoint

    Args:
        tenant_id: Azure AD tenant ID
        client_id: Application (client) ID
        client_secret: Application client secret

    Returns:
        Access token string if successful, None otherwise
    """
    try:
        resource = "https://graph.microsoft.com/"
        grant_type = "client_credentials"
        token_api = f"https://login.microsoftonline.com/{tenant_id}/oauth2/token"

        payload = f"grant_type={grant_type}&client_id={client_id}&client_secret={client_secret}&resource={resource}"

        headers = {
            'Content-Type': 'application/x-www-form-urlencoded'
        }

        response = requests.post(token_api, data=payload, headers=headers, verify=True)
        response.raise_for_status()

        token_data = response.json()
        return token_data['access_token']

    except Exception as e:
        print(f"Error getting access token: {e}")
        return None


def discover_drives(site_id: str, access_token: str) -> List[Dict[str, Any]]:
    """
    Query Microsoft Graph API to discover all drives in the SharePoint site

    Args:
        site_id: SharePoint site ID
        access_token: OAuth2 access token

    Returns:
        List of drive objects with id, name, driveType, and webUrl
    """
    try:
        headers = {
            'Authorization': f'Bearer {access_token}',
            'Content-Type': 'application/json'
        }

        drives_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"

        response = requests.get(drives_url, headers=headers)
        response.raise_for_status()

        drives_data = response.json()
        drives = []

        for drive in drives_data.get('value', []):
            drive_info = {
                'id': drive.get('id', ''),
                'name': drive.get('name', ''),
                'driveType': drive.get('driveType', ''),
                'webUrl': drive.get('webUrl', '')
            }
            drives.append(drive_info)

        return drives

    except Exception as e:
        print(f"Error discovering drives: {e}")
        return []


def main():
    """Main execution flow"""
    print("SharePoint Drive Discovery")
    print("=" * 50)
    print()

    # Check required environment variables
    required_vars = {
        'SHAREPOINT_SITE_ID': os.getenv('SHAREPOINT_SITE_ID'),
        'SHAREPOINT_CLIENT_ID': os.getenv('SHAREPOINT_CLIENT_ID'),
        'SHAREPOINT_CLIENT_SECRET': os.getenv('SHAREPOINT_CLIENT_SECRET'),
        'SHAREPOINT_TENANT_ID': os.getenv('SHAREPOINT_TENANT_ID')
    }

    missing_vars = [var for var, value in required_vars.items() if not value]

    if missing_vars:
        print("ERROR: Missing required environment variables:")
        for var in missing_vars:
            print(f"  - {var}")
        print()
        print("Please set these environment variables and try again.")
        sys.exit(1)

    site_id = required_vars['SHAREPOINT_SITE_ID']
    client_id = required_vars['SHAREPOINT_CLIENT_ID']
    client_secret = required_vars['SHAREPOINT_CLIENT_SECRET']
    tenant_id = required_vars['SHAREPOINT_TENANT_ID']

    print(f"Site ID: {site_id}")
    print()

    # Get access token
    print("Authenticating...")
    access_token = get_access_token(tenant_id, client_id, client_secret)

    if not access_token:
        print("ERROR: Failed to obtain access token.")
        print("Please verify your credentials are correct.")
        sys.exit(1)

    print("Authentication successful!")
    print()

    # Discover drives
    print("Discovering drives...")
    drives = discover_drives(site_id, access_token)

    if not drives:
        print("ERROR: No drives found or failed to discover drives.")
        print("Please verify your site ID is correct and you have permissions.")
        sys.exit(1)

    print(f"Found {len(drives)} drive(s):")
    print()

    # Display drives with formatted output
    for idx, drive in enumerate(drives, 1):
        print(f"Drive {idx}: {drive['name']}")
        print(f"  Drive ID: {drive['id']}")
        print(f"  Type: {drive['driveType']}")
        print(f"  URL: {drive['webUrl']}")

        # Indicate default drive (typically "Documents" or first drive)
        if idx == 1 or drive['name'].lower() in ['documents', 'shared documents']:
            print("  [DEFAULT - Used when SHAREPOINT_DRIVE_ID is not set]")

        print()

    # Display configuration instructions
    print("=" * 50)
    print("CONFIGURATION INSTRUCTIONS:")
    print()
    print("To use a specific drive, add this environment variable:")
    print("  export SHAREPOINT_DRIVE_ID=\"<drive_id>\"")
    print()
    print("Examples:")
    for drive in drives:
        print(f"  # To use '{drive['name']}':")
        print(f"  export SHAREPOINT_DRIVE_ID=\"{drive['id']}\"")
        print()

    print("Then restart the MCP server.")
    print("=" * 50)


if __name__ == "__main__":
    main()
