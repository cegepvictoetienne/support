def generer_grille(fichier, nom_feuille):
    import openpyxl

    excel = openpyxl.load_workbook(fichier, data_only=True)

    feuille = excel[nom_feuille]

    padding_de_grille = '|&#8288 {: style="padding:0"}'

    grille = []

    # Écrire les entêtes du tableau de l'horaire
    entete = ""
    trait = ""
    for col in range(1, feuille.max_column + 1):
        entete += feuille.cell(row=1, column=col).value
        trait += "--"
        if col < feuille.max_column:
            entete += "|"
            trait += "|"
        else:
            entete += "\n"
            trait += "\n"

    grille.append(entete)
    grille.append(trait)

    for row in range(2, feuille.max_row + 1):
        ligne = ""
        has_colspan = False
        for col in range(1, feuille.max_column + 1):
            valeur = feuille.cell(row=row, column=col).value
            if valeur is None:
                valeur = ""
            else:
                valeur = str(valeur).replace("\n", "")
            ligne += valeur
            if col < feuille.max_column:
                if not has_colspan:
                    ligne += "|"
            else:
                if has_colspan:
                    ligne += padding_de_grille * (feuille.max_column - 1)
                ligne += "\n"
            if "colspan" in valeur:
                has_colspan = True

        

        grille.append(ligne)
    
    return grille


def generer_billeterie():
    intro = '''
# Utilisation d'une billeterie  

Dans ce cours, nous utiliserons __Zammad__ comme système de billeterie.  

## Comment y accéder?  

[Billeterie Zammad](https://billets.profinfo.ca)  

Code utilisateur : votre courriel (format 9999999@etudiant.cegepvicto.ca)  
Mot de passe : **Support2027**  

Voici les équipes (vous travaillerez en équipe toute la session) :'''
    
    billeteries = generer_grille("template/billeterie.xlsx", "liste")

    with open("./wiki/billeterie.md", "w") as f:
        f.write(intro)
        f.write("\n\n")
        f.writelines(billeteries)

print("Générer la page de la billeterie")
generer_billeterie()