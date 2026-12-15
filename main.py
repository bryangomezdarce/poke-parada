import requests as r
import json
import pandas as pd
import winsound

# ENDPOINTS

URL = "https://pokeapi.co/api/v2/"
POKEMON = URL+"pokemon/"
GENDER = URL+"gender/"
GENERACION = URL+"generation/1"

SPECIES = URL + "pokemon-species/"

'''01. Obtenemos los pokemones de la primera generación'''

generacion = r.get(GENERACION)
res_generacion = generacion.json()
especies = res_generacion['pokemon_species']

tipos_gen1 = res_generacion["types"]

'''02. Obtenemos todos los nombres y sus ID´s'''

NOMBRES = []
IDS = []
for especie in especies:
    especie_name = especie['name']
    especie_url = especie['url']
    especie_id = especie_url.split('/')[-2]
    NOMBRES.append(especie_name)
    IDS.append(especie_id)

registros = []
registros_tipos = []
registros_evoluciones = []
registros_generos = []
registros_habilidades = []
registros_bridge_habilidades = []

for pokemon_id in IDS:

    # Información general del Pokémon
    url = POKEMON + str(pokemon_id)
    response = r.get(url)
    response.raise_for_status()
    data = response.json()

    # HABILIDADES
    ids_habilidades = []

    for habilidad in data["abilities"]:

        url_habilidad = habilidad["ability"]["url"]

        # Consultar información de la habilidad
        response_ability = r.get(url_habilidad)
        response_ability.raise_for_status()
        data_ability = response_ability.json()

        # Guardar ID de la habilidad
        ids_habilidades.append(data_ability["id"])

        # Relación Pokémon - Habilidades
        registros_bridge_habilidades.append({
            "id_pokemon": data["id"],
            "id_habilidad": data_ability["id"]
        })

        # Nombre en español
        nombre_es = next(
            (
                nombre["name"]
                for nombre in data_ability["names"]
                if nombre["language"]["name"] == "es"
            ),
            habilidad["ability"]["name"]
        )

        # Descripción en español
        descripcion_es = next(
            (
                entrada["flavor_text"].replace("\n", " ").replace("\f", " ")
                for entrada in reversed(data_ability["flavor_text_entries"])
                if entrada["language"]["name"] == "es"
            ),
            None
        )

        # Registro de habilidades
        registros_habilidades.append({
            "id_habilidad": data_ability["id"],
            "nombre_habilidad": nombre_es,
            "descripcion": descripcion_es
        })

    # Relación Pokémon - tipos
    for tipo in data["types"]:
        registros_tipos.append({
            "id_pokemon": data["id"],
            "nombre_tipo": tipo["type"]["name"],
            "orden_tipo": tipo["slot"],
        })

    # Estadísticas
    stats = {
        stat["stat"]["name"]: stat["base_stat"]
        for stat in data["stats"]
    }

    # Imagen
    sprites = data.get("sprites") or {}
    url_imagen = (
        ((sprites.get("other") or {}).get("official-artwork") or {}).get("front_default")
        or sprites.get("front_default")
    )

    # Registro del Pokémon
    registros.append({
        "id": data["id"],
        "nombre": data["name"],
        "altura_m": data["height"] / 10,
        "peso_kg": data["weight"] / 10,
        "exp_base": data["base_experience"],
        "hp": stats.get("hp"),
        "ataque": stats.get("attack"),
        "defensa": stats.get("defense"),
        "ataque_especial": stats.get("special-attack"),
        "defensa_especial": stats.get("special-defense"),
        "velocidad": stats.get("speed"),
        "total_stats": sum(stats.values()),
        "url_imagen": url_imagen,
    })

    # Consultar especie para obtener cadena evolutiva
    response_species = r.get(SPECIES + str(pokemon_id))
    response_species.raise_for_status()
    data_species = response_species.json()

    # Géneros
    gender_rate = data_species["gender_rate"]

    if gender_rate == -1:

        registros_generos.append({
            "id_pokemon": data["id"],
            "genero": "genderless"
        })

    else:

        if gender_rate > 0:
            registros_generos.append({
                "id_pokemon": data["id"],
                "genero": "female"
            })

        if gender_rate < 8:
            registros_generos.append({
                "id_pokemon": data["id"],
                "genero": "male"
            })

    url_evolucion = data_species["evolution_chain"]["url"]

    response_evolution = r.get(url_evolucion)
    response_evolution.raise_for_status()
    data_evolution = response_evolution.json()

    # Recorrer cadena evolutiva
    def recorrer_evolucion(especie, etapa=1):

        nombre = especie["species"]["name"]

        registros_evoluciones.append({
            "id_cadena": data_evolution["id"],
            # "id_pokemon": data["id"],
            "nombre": nombre,
            "etapa_evolutiva": etapa,
        })

        for evolucion in especie["evolves_to"]:
            recorrer_evolucion(evolucion, etapa + 1)

    recorrer_evolucion(data_evolution["chain"])

df_pokemon = pd.DataFrame(registros)
df_tipos = pd.DataFrame(registros_tipos)

# DF HABILIDADES
df_habilidades = (
    pd.DataFrame(registros_habilidades)
    .drop_duplicates(subset=["id_habilidad"])
    .reset_index(drop=True)
)

# BRIDGE POKEMON - HABILIDADES
df_bridge_pokemon_habilidades = (
    pd.DataFrame(registros_bridge_habilidades)
    .drop_duplicates(subset=["id_pokemon", "id_habilidad"])
    .reset_index(drop=True)
)

df_evoluciones = (
    pd.DataFrame(registros_evoluciones)
    .drop_duplicates()
    .reset_index(drop=True)
)

# DIMENSIONAL DE TIPOS
df_dim_tipos = (
    df_tipos
    .groupby("nombre_tipo", as_index=False)
    .agg(cantidad_pokemon=("id_pokemon", "nunique"))
)

# DF EVOLUCIONES
df_evoluciones = df_evoluciones.merge(
    df_pokemon[["id", "nombre", "url_imagen"]],
    left_on="nombre",
    right_on="nombre",
    how="left"
)
df_evoluciones["id"] = df_evoluciones["id"].astype("Int64")

# DF GÉNEROS
df_generos = (
    pd.DataFrame(registros_generos)
    .drop_duplicates()
    .reset_index(drop=True)
)


'''03. Creamos el Excel con todas las hojas'''

with pd.ExcelWriter("Datos_Pokemon_Gen1.xlsx", engine="openpyxl") as writer:

    df_pokemon.to_excel(writer, sheet_name="Dim_Pokemon", index=False)

    df_tipos.to_excel(writer, sheet_name="Bridge_Pokemon_Tipos", index=False)

    df_bridge_pokemon_habilidades.to_excel(writer, sheet_name="Bridge_Pokemon_Habilidades", index=False)

    df_dim_tipos.to_excel(writer, sheet_name="Dim_Tipos", index=False)

    df_evoluciones.to_excel(writer, sheet_name="Dim_Evoluciones", index=False)

    df_generos.to_excel(writer, sheet_name="Dim_Generos", index=False)

    df_habilidades.to_excel(writer, sheet_name="Dim_Habilidades", index=False)

winsound.MessageBeep(winsound.MB_OK)