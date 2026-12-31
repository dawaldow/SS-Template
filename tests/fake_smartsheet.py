"""A made-up Smartsheet for the tests. Nothing here contacts the real one."""
import requests

PROJECT, OTHER_PROJECT, PLANS, ARCHIVE, SCHEDULE = 1000, 1001, 2000, 3000, 9000
PROJECT_NAMES = {PROJECT: "Demo Project", OTHER_PROJECT: "Other Project"}
ALL_COLUMNS = ("Task Name", "End Date", "% Complete", "% Expected", "At Risk", "Assigned To", "Is Parent Row", "Is Phase Row")


def item(item_id, name):
    return {"id": item_id, "name": name}


class FakeSmartsheet:
    """Answers like Smartsheet does since June 2026: contents come from /children, two at a time."""

    def __init__(self, contents, columns=ALL_COLUMNS, loose_sheets=()):
        self.contents = contents  # {workspace or folder ID: ([sheets], [folders])}
        self.columns = columns
        self.loose_sheets = loose_sheets  # sheets that aren't in any workspace
        self.addresses = []

    def sheet(self, item_id):
        """The sheet, with the workspace it is in, or None."""
        cells = {"Task Name": "Kick-off", "End Date": "2027-01-04"}
        rows = [{"id": 5, "cells": [{"columnId": n, "value": cells.get(title)} for n, title in enumerate(self.columns)]}]
        answer = {"columns": [{"id": n, "title": title} for n, title in enumerate(self.columns)], "rows": rows}
        for sheet in self.loose_sheets:
            if sheet["id"] == item_id:
                return answer | sheet
        workspace = None
        for container, (sheets, _) in self.contents.items():
            workspace = container if container in PROJECT_NAMES else workspace  # folders follow their project
            for sheet in sheets:
                if sheet["id"] == item_id:
                    return answer | sheet | {"workspace": item(workspace, PROJECT_NAMES[workspace])}
        return None

    def get(self, url, headers=None, params=None, timeout=None, verify=None):
        address = url.split("/2.0/")[1].split("?")[0]
        self.addresses.append(address)
        response = requests.Response()
        response.url, response.status_code = url, 200
        kind, item_id, *part = address.split("/")
        answer = None
        if kind == "sheets":
            answer = self.sheet(int(item_id))
        elif int(item_id) in self.contents and part == ["metadata"]:
            answer = item(int(item_id), PROJECT_NAMES[int(item_id)])
        elif int(item_id) in self.contents and part == ["children"]:
            entries = self.contents[int(item_id)][params["childrenResourceTypes"] == "folders"]
            start = int(params.get("lastKey", 0))
            answer = {"data": entries[start:start + 2]}
            if start + 2 < len(entries):
                answer["lastKey"] = str(start + 2)
        if answer is None:  # no such project or sheet, or an address Smartsheet removed
            response.status_code, response.reason, answer = 404, "Not Found", {}
        response.json = lambda: answer
        return response
