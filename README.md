# Generador de PDF signats

Petit programa en Python que llegeix un Excel de persones, el converteix a CSV, genera un PDF personalitzat per a cada registre i incrusta una signatura digital amb un certificat `.pfx`.

## Requisits

- Python 3.10 o superior.
- Un certificat digital en format `.pfx`.
- La contrasenya del certificat al fitxer intern `contrasenya_certificat.txt`.

## Instal·lació

Clona o descarrega el projecte i instal·la les dependències:

```bash
pip install -r requirements.txt
```

Despres, a l'arrel del projecte, afegeix localment aquests fitxers:

```text
certificat.pfx
contrasenya_certificat.txt
```

El fitxer `contrasenya_certificat.txt` ha de contenir nomes la contrasenya del certificat. Aquests fitxers estan exclosos a `.gitignore` i no s'han de pujar a GitHub.

## Format de l'Excel

L'Excel ha de ser un fitxer `.xlsx` i ha de tenir com a mínim aquestes columnes a la primera fila:

```csv
nom,cognoms,email
```

Les capçaleres poden estar en majúscules o minúscules, per exemple `Nom`, `Cognoms`, `Email`.

## Ús

Abans d'executar-lo:

1. Omple `persones.xlsx` amb les dades de les persones.
2. Posa el certificat a l'arrel del projecte amb el nom `certificat.pfx`.
3. Escriu la contrasenya del certificat dins `contrasenya_certificat.txt`.

Executa:

```bash
python generar_pdfs_signats.py --excel persones.xlsx
```

Abans de generar els PDF, el programa converteix l'Excel a `output/persones_convertit.csv`. Despres carrega automaticament `certificat.pfx` i llegeix la contrasenya de `contrasenya_certificat.txt`.

## Sortida

Els PDF signats es desen a la carpeta `output/` i inclouen una signatura visible amb el text `Document signat digitalment`.

El nom de cada fitxer segueix aquest format:

```text
document_nom_cognoms_signat.pdf
```

Exemple:

```text
output/document_anna_garcia_soler_signat.pdf
```

## Validacions

El programa valida que:

- L'Excel existeixi i sigui `.xlsx`.
- El CSV generat contingui les columnes obligatòries `nom`, `cognoms` i `email`.
- Els camps obligatoris no estiguin buits.
- El certificat `certificat.pfx` existeixi a l'arrel del projecte.
- El fitxer `contrasenya_certificat.txt` existeixi i no estigui buit.

## Fitxers que no es pugen

Per seguretat, `.gitignore` exclou:

- `certificat.pfx`
- `contrasenya_certificat.txt`
- `output/`
