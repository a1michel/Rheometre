import base64
import io
import re
from datetime import date, datetime, time

import pandas as pd
import plotly.graph_objects as go
from dash import Dash, dcc, html, Input, Output, State, ctx
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries


def normaliser(txt):
    txt = str(txt).lower().strip()
    txt = re.sub(r"\s+", " ", txt)
    return txt


def valeur_load(info):
    info = str(info).strip() if info else ""
    if info.lower() == "load":
        return "—"
    info = re.sub(r"^load(?:\s*:|\s+)", "", info, flags=re.IGNORECASE).strip()
    return info or "—"


COULEURS_ESSAIS = [
    "#636EFA", "#EF553B", "#00CC96", "#AB63FA", "#FFA15A",
    "#19D3F3", "#FF6692", "#B6E880", "#FF97FF", "#FECB52"
]


def couleurs_par_essai(essais):
    return {
        essai: COULEURS_ESSAIS[index % len(COULEURS_ESSAIS)]
        for index, essai in enumerate(sorted(set(essais or [])))
    }


def valeur_cellule_texte(valeur):
    if valeur is None or pd.isna(valeur):
        return ""
    return str(valeur).strip()


def formater_date_log(valeur):
    if valeur is None or pd.isna(valeur):
        return ""
    if isinstance(valeur, (date, datetime)):
        return valeur.strftime("%Y-%m-%d")
    date_parsee = pd.to_datetime(valeur, errors="coerce")
    if not pd.isna(date_parsee):
        return date_parsee.strftime("%Y-%m-%d")
    return str(valeur).strip()


def formater_heure_log(valeur):
    if valeur is None or pd.isna(valeur):
        return ""
    if isinstance(valeur, (datetime, time)):
        return valeur.strftime("%H:%M")
    heure_parsee = pd.to_datetime(str(valeur), errors="coerce")
    if not pd.isna(heure_parsee):
        return heure_parsee.strftime("%H:%M")
    return str(valeur).strip()


def reparer_nom_colonne(col):
    col = str(col).strip()
    col_lower = col.lower()

    if "temperature" in col_lower:
        return "Temperature (C)"
    if "shear rate" in col_lower:
        return "Shear rate (1/s)"
    if "shear viscosity" in col_lower:
        return "Shear viscosity (Pa.s)"
    if "torque" in col_lower:
        return "Torque (N.m)"

    return col


def charger_donnees_excel(contenu):
    contenu_base64 = contenu.split(",", 1)[1]
    fichier = io.BytesIO(base64.b64decode(contenu_base64))
    xls = pd.ExcelFile(fichier, engine="openpyxl")
    liste_df = []

    for onglet in xls.sheet_names:
        if normaliser(onglet) in ["feuil1", "sheet1"]:
            continue

        temp = pd.read_excel(xls, sheet_name=onglet, engine="openpyxl")
        if temp.empty:
            continue

        temp.columns = [str(col).strip() for col in temp.columns]
        temp["Essai"] = onglet
        liste_df.append(temp)

    if not liste_df:
        raise ValueError("No data sheets were found in this workbook.")

    donnees = pd.concat(liste_df, ignore_index=True)
    donnees.columns = [
        reparer_nom_colonne(col)
        for col in donnees.columns
    ]

    colonnes_texte = {"Essai", "Action Name", "Sample Description"}
    for col in donnees.columns:
        if col not in colonnes_texte:
            donnees[col] = pd.to_numeric(donnees[col], errors="coerce")

    return donnees


def charger_descriptions_log(contenu):
    contenu_base64 = contenu.split(",", 1)[1]
    fichier = io.BytesIO(base64.b64decode(contenu_base64))
    classeur = load_workbook(fichier, read_only=False, data_only=True)

    table_log = None
    feuille_log = None
    for feuille in classeur.worksheets:
        for nom_table in feuille.tables:
            if normaliser(nom_table) == "log":
                table_log = feuille.tables[nom_table]
                feuille_log = feuille
                break
        if table_log is not None:
            break

    if table_log is None:
        raise ValueError("No Excel table named 'log' was found.")

    min_col, min_row, max_col, max_row = range_boundaries(table_log.ref)
    lignes = list(feuille_log.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col,
        values_only=True
    ))
    entetes = [str(valeur).strip() if valeur is not None else "" for valeur in lignes[0]]

    index_colonnes = {
        "test_code": next(
            (index for index, entete in enumerate(entetes)
             if normaliser(entete) == "test code"),
            None
        ),
        "temp": next(
            (index for index, entete in enumerate(entetes)
             if normaliser(entete).startswith("temp")),
            None
        ),
        "info": next(
            (index for index, entete in enumerate(entetes)
             if normaliser(entete).startswith("info")
             or normaliser(entete).startswith("load")),
            None
        ),
        "date": next(
            (index for index, entete in enumerate(entetes)
             if normaliser(entete).startswith("date")),
            None
        ),
        "time": next(
            (index for index, entete in enumerate(entetes)
             if normaliser(entete).startswith("time")),
            None
        )
    }

    colonnes_manquantes = [
        nom for nom, index in index_colonnes.items()
        if index is None
    ]
    if colonnes_manquantes:
        raise ValueError(
            "The 'log' table is missing required columns: "
            + ", ".join(colonnes_manquantes)
        )

    descriptions = []
    for ligne in lignes[1:]:
        code = ligne[index_colonnes["test_code"]]
        if code is None or not str(code).strip():
            continue

        descriptions.append({
            "test_code": str(code).strip(),
            "temp": valeur_cellule_texte(ligne[index_colonnes["temp"]]),
            "info": valeur_cellule_texte(ligne[index_colonnes["info"]]),
            "date": formater_date_log(ligne[index_colonnes["date"]]),
            "time": formater_heure_log(ligne[index_colonnes["time"]])
        })

    return descriptions


def dataframe_depuis_store(data):
    if not data:
        return None
    return pd.read_json(io.StringIO(data["json"]), orient="split")


def colonnes_numeriques_de(donnees):
    return [
        col for col in donnees.columns
        if pd.api.types.is_numeric_dtype(donnees[col])
    ]


def valeurs_par_defaut(colonnes):
    x_defaut = next(
        (col for col in colonnes if "time" in col.lower()),
        colonnes[0] if colonnes else None
    )
    y_defaut = [col for col in colonnes if "viscos" in col.lower()]
    if not y_defaut and len(colonnes) > 1:
        y_defaut = [colonnes[1]]
    return x_defaut, y_defaut


def options_essais(donnees, test_log):
    descriptions = {}
    if test_log:
        for description in test_log["descriptions"]:
            descriptions.setdefault(
                normaliser(description["test_code"]),
                description
            )

    options = []
    for essai in sorted(donnees["Essai"].dropna().astype(str).unique()):
        description = descriptions.get(normaliser(essai))
        if description:
            temp = description["temp"] or "—"
            if temp != "—" and "°c" not in temp.lower():
                temp = f"{temp} °C"
            elif temp == "—":
                temp = "— °C"

            load = valeur_load(description["info"])

            details = (
                
                f" | {description['date'] or '—'}"
                f" {description['time'] or '—'}"
                f" | {temp}"
                f" | {load}"
            )
            label = html.Span([
                html.Strong(essai),
                html.Span(details, style={"fontWeight": "normal"})
            ])
        else:
            label = html.Strong(essai)

        options.append({"label": label, "value": essai})

    return options


app = Dash(__name__)

app.layout = html.Div([

    html.Div([

        html.H3("Visualiseur Rhéomètre"),

        html.H4("Excel data source"),
        dcc.Upload(
            id="upload-data",
            children=html.Div([
                "Déposez le fichier excel ici ou ",
                html.A("sélectionnez le fichier")
            ]),
            accept=".xlsx,.xlsm",
            multiple=False,
            style={
                "padding": "12px",
                "border": "1px dashed gray",
                "textAlign": "center",
                "cursor": "pointer"
            }
        ),
        html.Div(
            id="upload-status",
            children="Select an Excel workbook to begin.",
            style={"marginTop": "6px"}
        ),
        dcc.Store(id="data-store"),

        html.Hr(),

        html.H4("Essais"),

        html.Div(
            dcc.Checklist(
                id="essais",
                options=[],
                value=[],
                labelStyle={
                    "display": "block",
                    "overflowWrap": "anywhere",
                    "fontWeight": "normal"
                }
            ),
            style={
                "height": "180px",
                "overflowY": "scroll",
                "border": "1px solid lightgray",
                "padding": "5px"
            }
        ),

        html.Hr(),

        html.Div([

            html.Div([
                html.H4(
                    "X",
                    style={
                        "textAlign": "center",
                        "margin": "0 0 8px 0"
                    }
                ),
                html.Div(
                    dcc.RadioItems(
                        id="x_colonne",
                        options=[],
                        value=None
                    ),
                    style={
                        "height": "210px",
                        "overflowY": "scroll",
                        "padding": "5px"
                    }
                )

            ], style={
                "width": "50%",
                "border": "1px solid lightgray",
                "padding": "5px",
            }),

            html.Div([
                html.H4(
                    "Y",
                    style={
                        "textAlign": "center",
                        "margin": "0 0 8px 0"
                    }
                ),
                html.Div(
                    dcc.Checklist(
                        id="y_colonnes",
                        options=[],
                        value=[]
                    ),
                    style={
                        "height": "210px",
                        "overflowY": "scroll",
                        "padding": "5px"
                    }
                )

            ], style={
                "width": "50%",
                "border": "1px solid lightgray",
                "padding": "5px",
            })

        ], style={
            "display": "flex",
            "justifyContent": "space-between"
        }),

        html.Hr(),

        html.H4("Action Name"),

        html.Div(
            dcc.Checklist(
                id="actions",
                options=[],
                value=[]
            ),
            style={
                "height": "150px",
                "overflowY": "auto",
                "border": "1px solid lightgray",
                "padding": "5px"
            }
        ),

        html.Hr(),

        dcc.Checklist(
            id="options",
            options=[
                {"label": "Log X", "value": "logx"},
                {"label": "Log Y", "value": "logy"},
                {"label": "Marqueurs", "value": "markers"}
            ],
            value=["logx", "logy"]
        )

    ], style={
        "width": "300px",
        "padding": "10px",
        "overflowY": "auto",
        "borderRight": "1px solid lightgray",
        "fontSize": "12px"
    }),

    html.Div([
        dcc.Graph(
            id="graphique",
            style={"height": "98vh"}
        )
    ], style={
        "flex": 1,
        "minWidth": 0
    }),

    html.Div([
        html.H3(
            "Statistiques",
            style={"textAlign": "center", "marginTop": "0"}
        ),
        html.Div(
            dcc.Checklist(
                id="stats_variables",
                options=[],
                value=[]
            ),
            style={
                "maxHeight": "220px",
                "overflowY": "auto",
                "border": "1px solid lightgray",
                "padding": "5px",
                "backgroundColor": "white"
            }
        ),
        html.Hr(),
        html.Div(
            id="infos_resultats",
            style={
                "display": "grid",
                "gridTemplateColumns": "repeat(2, minmax(0, 1fr))",
                "gap": "6px"
            }
        ),
        html.Hr(),
        html.H3(
            "Descriptions",
            style={"textAlign": "center"}
        ),
        dcc.Upload(
            id="test-log-upload",
            children=html.Div([
                "Déposez le test log ici ou ",
                html.A("sélectionnez le fichier")
            ]),
            accept=".xlsx,.xlsm",
            multiple=False,
            style={
                "padding": "12px",
                "border": "1px dashed gray",
                "textAlign": "center",
                "cursor": "pointer",
                "backgroundColor": "white"
            }
        ),
        html.Div(
            id="test-log-status",
            children="Sélectionnez le fichier Excel du test log.",
            style={"marginTop": "6px"}
        ),
        dcc.Store(id="test-log-store"),
        html.Div(
            id="descriptions_resultats",
            style={
                "display": "grid",
                "gridTemplateColumns": "repeat(2, minmax(0, 1fr))",
                "gap": "6px"
            }
        )
    ], style={
        "width": "360px",
        "height": "100vh",
        "overflowY": "auto",
        "borderLeft": "1px solid lightgray",
        "padding": "10px",
        "boxSizing": "border-box",
        "backgroundColor": "#fafafa",
        "fontSize": "12px"
    })

], style={
    "display": "flex",
    "height": "100vh",
    "fontFamily": "Segoe UI"
})


@app.callback(
    Output("data-store", "data"),
    Output("upload-status", "children"),
    Input("upload-data", "contents"),
    State("upload-data", "filename")
)
def charger_fichier_selectionne(contenu, nom_fichier):
    if not contenu:
        return None, "Select an Excel workbook to begin."

    if not nom_fichier or not nom_fichier.lower().endswith((".xlsx", ".xlsm")):
        return None, "Choose an .xlsx or .xlsm Excel file."

    try:
        donnees = charger_donnees_excel(contenu)
        if not colonnes_numeriques_de(donnees):
            raise ValueError("No numeric columns were found in this workbook.")
    except Exception as erreur:
        return None, html.Div(
            f"Could not load {nom_fichier}: {erreur}",
            style={"color": "darkred"}
        )

    return {
        "filename": nom_fichier,
        "json": donnees.to_json(orient="split", date_format="iso")
    }, f"Loaded {nom_fichier} ({len(donnees)} rows)."


@app.callback(
    Output("test-log-store", "data"),
    Output("test-log-status", "children"),
    Input("test-log-upload", "contents"),
    State("test-log-upload", "filename")
)
def importer_test_log(contenu, nom_fichier):
    if not contenu:
        return None, "Sélectionnez le fichier Excel du test log."

    if not nom_fichier or not nom_fichier.lower().endswith((".xlsx", ".xlsm")):
        return None, "Choisissez un fichier Excel .xlsx ou .xlsm."

    try:
        descriptions = charger_descriptions_log(contenu)
    except Exception as erreur:
        return None, html.Div(
            f"Impossible de lire {nom_fichier} : {erreur}",
            style={"color": "darkred"}
        )

    return {
        "filename": nom_fichier,
        "descriptions": descriptions
    }, f"Test log importé : {nom_fichier}."


@app.callback(
    Output("essais", "options"),
    Output("essais", "value"),
    Output("x_colonne", "options"),
    Output("x_colonne", "value"),
    Output("y_colonnes", "options"),
    Output("y_colonnes", "value"),
    Output("stats_variables", "options"),
    Output("stats_variables", "value"),
    Input("data-store", "data"),
    Input("test-log-store", "data"),
    State("essais", "value"),
    State("x_colonne", "value"),
    State("y_colonnes", "value"),
    State("stats_variables", "value")
)
def maj_controles(
    data,
    test_log,
    essais_actuels,
    x_actuel,
    y_actuelles,
    stats_actuelles
):
    donnees = dataframe_depuis_store(data)
    if donnees is None:
        return [], [], [], None, [], [], [], []

    colonnes = colonnes_numeriques_de(donnees)
    x_defaut, y_defaut = valeurs_par_defaut(colonnes)
    options_essais_actuels = options_essais(donnees, test_log)
    essais_disponibles = {option["value"] for option in options_essais_actuels}
    options_colonnes = [
        {"label": col, "value": col}
        for col in colonnes
    ]

    if ctx.triggered_id == "test-log-store":
        valeur_essais = [
            essai for essai in (essais_actuels or [])
            if essai in essais_disponibles
        ]
        valeur_x = x_actuel if x_actuel in colonnes else x_defaut
        valeur_y = [
            col for col in (y_actuelles or [])
            if col in colonnes
        ]
        valeur_stats = [
            col for col in (stats_actuelles or [])
            if col in colonnes
        ]
    else:
        valeur_essais = [
            option["value"] for option in options_essais_actuels[:3]
        ]
        valeur_x = x_defaut
        valeur_y = y_defaut
        valeur_stats = []

    return (
        options_essais_actuels,
        valeur_essais,
        options_colonnes,
        valeur_x,
        options_colonnes,
        valeur_y,
        options_colonnes,
        valeur_stats
    )


@app.callback(
    Output("actions", "options"),
    Output("actions", "value"),
    Input("data-store", "data"),
    Input("essais", "value"),
    State("actions", "value")
)
def maj_actions(data, essais, actions_actuelles):
    donnees = dataframe_depuis_store(data)
    if donnees is None:
        return [], []

    temp = donnees[donnees["Essai"].isin(essais or [])]

    if "Action Name" not in temp.columns:
        return [], []

    valeurs = sorted(
        temp["Action Name"]
        .dropna()
        .astype(str)
        .unique()
    )

    options = [
        {
            "label": v,
            "value": v
        }
        for v in valeurs
    ]

    actions_selectionnees = [
        action for action in (actions_actuelles or [])
        if action in valeurs
    ]
    if ctx.triggered_id == "data-store":
        actions_selectionnees = []

    return options, actions_selectionnees


@app.callback(
    Output("infos_resultats", "children"),
    Input("data-store", "data"),
    Input("essais", "value"),
    Input("stats_variables", "value"),
    Input("actions", "value")
)
def update_infos(data, essais, stats_cols, actions):
    donnees = dataframe_depuis_store(data)
    if donnees is None:
        return html.P(
            "Select an Excel workbook to begin.",
            style={"color": "gray"}
        )

    essais = essais or []
    stats_cols = stats_cols or []

    if not essais or not stats_cols:
        return html.P(
            "Sélectionnez des essais et des variables à analyser.",
            style={"color": "gray"}
        )

    if "Action Name" in donnees.columns and not actions:
        return html.P(
            "Select at least one Action Name.",
            style={"color": "gray"}
        )

    temp = donnees[donnees["Essai"].isin(essais)].copy()

    if "Action Name" in temp.columns:
        temp = temp[
            temp["Action Name"]
            .astype(str)
            .isin(actions or [])
        ]

    couleurs = couleurs_par_essai(essais)
    cartes = []

    for essai in essais:
        dfe = temp[temp["Essai"] == essai]
        lignes = []

        for stats_col in stats_cols:
            if stats_col not in dfe.columns:
                continue

            valeurs = pd.to_numeric(
                dfe[stats_col],
                errors="coerce"
            ).dropna()

            if valeurs.empty:
                moyenne = maximum = minimum = "—"
            else:
                moyenne = f"{valeurs.mean():.1f}"
                maximum = f"{valeurs.max():.1f}"
                minimum = f"{valeurs.min():.1f}"

            lignes.append(
                html.Div([
                    html.B(stats_col),
                    html.Div([
                        html.Span(f"Moyenne : {moyenne}"),
                        html.Span(f"Max : {maximum}"),
                        html.Span(f"Min : {minimum}")
                    ], style={
                        "display": "grid",
                        "gap": "2px",
                        "marginTop": "4px"
                    })
                ], style={
                    "marginBottom": "10px",
                    "wordBreak": "break-word"
                })
            )

        cartes.append(
            html.Div([
                html.H4(
                    essai,
                    style={
                        "margin": "0 0 8px 0",
                        "textAlign": "center"
                    }
                ),
                *lignes
            ], style={
                "border": f"2px solid {couleurs[essai]}",
                "borderRadius": "6px",
                "padding": "6px",
                "minWidth": 0,
                "backgroundColor": "white"
            })
        )

    return cartes


@app.callback(
    Output("descriptions_resultats", "children"),
    Input("test-log-store", "data"),
    Input("essais", "value")
)
def afficher_descriptions(test_log, essais):
    if not test_log:
        return None
    if not essais:
        return html.P(
            "Sélectionnez des essais pour afficher leurs descriptions.",
            style={"color": "gray"}
        )

    descriptions_par_test = {}
    for description in test_log["descriptions"]:
        cle = normaliser(description["test_code"])
        descriptions_par_test.setdefault(cle, []).append(description)

    couleurs = couleurs_par_essai(essais)
    cartes = []
    for essai in essais:
        descriptions = descriptions_par_test.get(normaliser(essai), [])
        contenu_infos = []
        for description in descriptions:
            temp = description["temp"] or "—"
            if temp != "—" and "°c" not in temp.lower():
                temp = f"{temp} °C"
            elif temp == "—":
                temp = "— °C"

            info = valeur_load(description["info"])

            contenu_infos.append(
                html.Div([
                    html.Div([
                        html.Strong("Temp: "),
                        html.Span(temp)
                    ]),
                    html.Div([
                        html.Strong("Load: "),
                        html.Span(info)
                    ]),
                    html.Div([
                        html.Strong("Date: "),
                        html.Span(description["date"] or "—")
                    ]),
                    html.Div([
                        html.Strong("Time: "),
                        html.Span(description["time"] or "—")
                    ])
                ], style={
                    "marginBottom": "4px",
                    "wordBreak": "break-word"
                })
            )

        if not contenu_infos:
            contenu_infos = [
                html.P("Aucune information trouvée.", style={"color": "gray"})
            ]

        cartes.append(
            html.Div([
                html.H4(
                    essai,
                    style={"margin": "0 0 8px 0", "textAlign": "center"}
                ),
                *contenu_infos
            ], style={
                "border": f"2px solid {couleurs[essai]}",
                "borderRadius": "6px",
                "padding": "6px",
                "minWidth": 0,
                "backgroundColor": "white"
            })
        )

    return cartes


@app.callback(
    Output("graphique", "figure"),
    Input("data-store", "data"),
    Input("essais", "value"),
    Input("x_colonne", "value"),
    Input("y_colonnes", "value"),
    Input("actions", "value"),
    Input("options", "value")
)
def update_graphique(
    data,
    essais,
    x_col,
    y_cols,
    actions,
    options
):

    fig = go.Figure()
    essais = essais or []
    y_cols = y_cols or []
    options = options or []

    donnees = dataframe_depuis_store(data)
    if donnees is None:
        fig.add_annotation(
            text="Select an Excel workbook using the button on the left.",
            xref="paper",
            yref="paper",
            x=0.5,
            y=0.5,
            showarrow=False
        )
        fig.update_layout(template="plotly_white")
        return fig

    if "Action Name" in donnees.columns and not actions:
        fig.add_annotation(
            text="Select at least one Action Name.",
            xref="paper",
            yref="paper",
            x=0.5,
            y=0.5,
            showarrow=False
        )
        fig.update_layout(template="plotly_white")
        return fig

    if not x_col or not y_cols:
        return fig

    temp = donnees[donnees["Essai"].isin(essais)].copy()

    if "Action Name" in temp.columns:
        temp = temp[
            temp["Action Name"]
            .astype(str)
            .isin(actions or [])
        ]

    mode = "lines"

    if "markers" in options:
        mode = "lines+markers"

    couleurs = couleurs_par_essai(essais)
    for essai in essais:

        dfe = temp[
            temp["Essai"] == essai
        ]

        for y_col in y_cols:

            if x_col not in dfe.columns:
                continue

            if y_col not in dfe.columns:
                continue

            valeurs_x = dfe[x_col]
            valeurs_y = dfe[y_col]
            masque_valide = valeurs_x.notna() & valeurs_y.notna()

            if not masque_valide.any():
                continue

            fig.add_trace(
                go.Scatter(
                    x=valeurs_x[masque_valide],
                    y=valeurs_y[masque_valide],
                    mode=mode,
                    name=f"{essai} | {y_col}",
                    line={"color": couleurs[essai]},
                    marker={"color": couleurs[essai]}
                )
            )

    fig.update_layout(
        template="plotly_white",
        title=f"{' / '.join(y_cols)} vs {x_col}",
        xaxis_title=x_col,
        yaxis_title="Valeur",
        legend_title="Courbes"
    )

    fig.update_xaxes(
        type="log" if "logx" in options else "linear"
    )

    fig.update_yaxes(
        type="log" if "logy" in options else "linear"
    )

    return fig


if __name__ == "__main__":
    app.run(debug=True)
