"""Flat colors shared by native charts and editable business layouts."""

CTUT_COLORS = {
    "telecom_red": "C00000",
    "telecom_red_dark": "85261F",
    "telecom_red_light": "F8E8E8",
    "telecom_red_tint": "FDF5F5",
    "white": "FFFFFF",
    "ink": "282521",
    "text": "46413B",
    "muted": "71695F",
    "line": "DED9D1",
    "surface": "F6F3ED",
    "gold": "DBA638",
    "ochre": "986407",
    "comparison": "EDD39B",
    "clay": "AD5535",
    "positive": "986407",
    "negative": "C00000",
    "warning": "AD5535",
}

TELECOM_RED = CTUT_COLORS["telecom_red"]
CHART_COLORS = [CTUT_COLORS[key] for key in (
    "telecom_red", "gold", "muted", "clay", "ink", "ochre", "telecom_red_dark"
)]
HEAT_COLORS = ("FAF4E6", "F1DFB3", "E9BF62", "A86317", "823624")
