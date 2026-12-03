"""Shared constants: US geography, report-date helpers, colour palette."""

from __future__ import annotations

US_STATE_ABBR = {
    "Alabama": "AL", "Alaska": "AK", "Arizona": "AZ", "Arkansas": "AR",
    "California": "CA", "Colorado": "CO", "Connecticut": "CT",
    "Delaware": "DE", "District of Columbia": "DC", "Florida": "FL",
    "Georgia": "GA", "Hawaii": "HI", "Idaho": "ID", "Illinois": "IL",
    "Indiana": "IN", "Iowa": "IA", "Kansas": "KS", "Kentucky": "KY",
    "Louisiana": "LA", "Maine": "ME", "Maryland": "MD",
    "Massachusetts": "MA", "Michigan": "MI", "Minnesota": "MN",
    "Mississippi": "MS", "Missouri": "MO", "Montana": "MT",
    "Nebraska": "NE", "Nevada": "NV", "New Hampshire": "NH",
    "New Jersey": "NJ", "New Mexico": "NM", "New York": "NY",
    "North Carolina": "NC", "North Dakota": "ND", "Ohio": "OH",
    "Oklahoma": "OK", "Oregon": "OR", "Pennsylvania": "PA",
    "Rhode Island": "RI", "South Carolina": "SC", "South Dakota": "SD",
    "Tennessee": "TN", "Texas": "TX", "Utah": "UT", "Vermont": "VT",
    "Virginia": "VA", "Washington": "WA", "West Virginia": "WV",
    "Wisconsin": "WI", "Wyoming": "WY",
}
ABBR_TO_STATE = {v: k for k, v in US_STATE_ABBR.items()}

# Palette shared by the app, the charts and the Excel export.
INK = "#0F1B2D"
GREEN = "#0B6E4F"
NAVY = "#1F3A5F"
AMBER = "#E09F3E"
RED = "#C8382E"
TEAL = "#3AA6A0"
SLATE = "#7C8DA5"
PAPER = "#F3F5F8"

AGING_BUCKETS = ["0-30", "31-60", "61-90", "91-120", "121-150",
                 "151-180", "Over 180"]
