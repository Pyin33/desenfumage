# Rapport d'extraction Excel

- **Fichier** : `/Users/betpb/_codes/Excel/Fichiers/Desenfumage/desenf.xlsm`
- **Date** : 2026-08-01T16:52:20
- **Nombre de feuilles** : 3
- **Contient VBA** : oui

## Feuilles

- Vierge
- Initialisation
- Recapitulation

## Noms définis (cellules / plages nommées)

| Nom | Référence | Portée |
| --- | --- | --- |
| `TypeLocaux` | `Initialisation!$A$2:$A$19` | classeur |

## Formules (190)

| Feuille | Cellule | Formule |
| --- | --- | --- |
| Vierge | `A8` | `=IF(D7="Circulation",1,"")` |
| Vierge | `F15` | `=IF(D12<>"",IF(AND(D15="Naturel / Naturel", $D$13<>$D$12), "Attention Autant de VB et de VH",IF(AND(D15<>"Naturel / Naturel", $D$13>$D$12), "Attention Nbre de VB inssuffisant","")),"")` |
| Vierge | `A17` | `=IF($D$7="Local",1,"")` |
| Vierge | `A18` | `=IF($D$7="Local",1,"")` |
| Vierge | `A19` | `=IF($D$7="Local",1,"")` |
| Vierge | `A20` | `=IF($D$7="Local",1,"")` |
| Vierge | `D20` | `=IF(D7="Local",D18*D19,"Sans Objet")` |
| Vierge | `G20` | `=IF(D20="Sans Objet",0,1)` |
| Vierge | `A22` | `=IF(D7="Circulation",1,"")` |
| Vierge | `A23` | `=IF(AND($D$8="Rectiligne (Calcul au nbre UP)",$D$7="Circulation"),1,"")` |
| Vierge | `A24` | `=IF(AND($D$8="Rectiligne (Calcul au nbre UP)",$D$7="Circulation"),1,"")` |
| Vierge | `E24` | `=IF($D$24>1,"métres","métre")` |
| Vierge | `A25` | `=IF(AND($D$8="Rectiligne (Calcul au nbre UP)",$D$7="Circulation"),1,"")` |
| Vierge | `E25` | `=IF($D$25>1,"métres","métre")` |
| Vierge | `A26` | `=IF(AND($D$8="Rectiligne (Calcul au nbre UP)",$D$7="Circulation"),1,"")` |
| Vierge | `D26` | `=IF(D8="Rectiligne (Calcul au nbre UP)",IF($D$25>=1.8,$D$25/0.6,IF($D$25>=1.4,2,IF($D$25<0.9,"Sans objet",1))),"Sans Objet")` |
| Vierge | `G26` | `=IF(D26="Sans Objet",0,1)` |
| Vierge | `A28` | `=IF(AND($D$8="Non Rectiligne (Calcul UP moyen)",$D$7="Circulation"),1,"")` |
| Vierge | `A29` | `=IF(AND($D$8="Non Rectiligne (Calcul UP moyen)",$D$7="Circulation"),1,"")` |
| Vierge | `E29` | `=IF($D$29>1,"métres","métre")` |
| Vierge | `A30` | `=IF(AND($D$8="Non Rectiligne (Calcul UP moyen)",$D$7="Circulation"),1,"")` |
| Vierge | `A31` | `=IF(AND($D$8="Non Rectiligne (Calcul UP moyen)",$D$7="Circulation"),1,"")` |
| Vierge | `D31` | `=IF(D29<>"",D30/D29,0)` |
| Vierge | `E31` | `=IF($D$31>1,"métres","métre")` |
| Vierge | `A32` | `=IF(AND($D$8="Non Rectiligne (Calcul UP moyen)",$D$7="Circulation"),1,"")` |
| Vierge | `D32` | `=IF(D8="Non Rectiligne (Calcul UP moyen)",IF($D$31>=1.8,$D$31/0.6,IF($D$31>=1.4,2,IF($D$31<0.9,"Sans objet",1))),"Sans Objet")` |
| Vierge | `G32` | `=IF(D32="Sans Objet",0,1)` |
| Vierge | `A34` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `A35` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `A36` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D36` | `=IF($D$26<>"Sans objet",D35*ROUND($D$26,0),IF($D$32<>"Sans objet",D35*ROUND($D$32,0),"Sans Objet"))` |
| Vierge | `A37` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D37` | `=D36` |
| Vierge | `A38` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D38` | `=IF($D$44<>"Sans Objet",ROUND((SQRT($D$37)*10),0)+(ROUND((SQRT($D$37)*10),0)-ROUND((SQRT($D$37)*10),-1))&" x "&ROUND((SQRT($D$37)*10),-1), "Sans objet")` |
| Vierge | `A40` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A41` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D41` | `=IF(D7="Circulation", 0.5, 12)` |
| Vierge | `E41` | `=IF(D7="Circulation","m3/s/UP"," x le volume")` |
| Vierge | `A42` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D42` | `=IF($D$20<>"Sans objet",$D$20*$D$41,IF($D$26<>"Sans objet",D41*ROUND($D$26,0)*3600, D41*ROUND($D$32,0)*3600))` |
| Vierge | `A43` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D43` | `=IF(D7="Local",IF($D$42>3*3600*(D18/100),3*3600*(D18/100),IF($D$42<1.5*3600,1.5*3600,$D$42)),IF(D7="Circulation",IF($D$42<28000,$D$42,28000)))` |
| Vierge | `A44` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D44` | `=D43/3600/5*100` |
| Vierge | `D45` | `=IF($D$44<>"Sans Objet",ROUND((SQRT($D$44)*10),0)+(ROUND((SQRT($D$44)*10),0)-ROUND((SQRT($D$37)*10),-1))&" x "&ROUND((SQRT($D$37)*10),-1), "Sans objet")` |
| Vierge | `D47` | `=IF(D46<>"",(D42)/(D46*3600/100),"")` |
| Vierge | `D48` | `=IF(D46<>"",(ROUND((SQRT($D$47)*10),0)+(ROUND((SQRT($D$47)*10),0)-ROUND((SQRT($D$47)*10),-1)))&" x "&ROUND((SQRT($D$47)*10),-1),"")` |
| Vierge | `C50` | `=IF(SUM(G20:G32)>1,"Attention à l'objet du calcul",IF(SUM(G20:G32)=0,"Rien a calculer",""))` |
| Vierge | `A52` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `A53` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D53` | `=IF(AND($D$15="Naturel / Natuel",$D12>0),"VB1","")` |
| Vierge | `E53` | `=IF(AND($D$15="Naturel / Natuel",$D12>1),"VB2","")` |
| Vierge | `F53` | `=IF(AND($D$15="Naturel / Natuel",$D12>2),"VB3","")` |
| Vierge | `A54` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D54` | `=IF(D53<>"",$D$37,"")` |
| Vierge | `E54` | `=IF(E53<>"",$D$37,"")` |
| Vierge | `F54` | `=IF(F53<>"",$D$37,"")` |
| Vierge | `A55` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D55` | `=IF(D$53<>"",$D$38,"")` |
| Vierge | `E55` | `=IF(E$53<>"",$D$38,"")` |
| Vierge | `F55` | `=IF(F$53<>"",$D$38,"")` |
| Vierge | `A56` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D56` | `=IF(AND($D$15="Naturel / Natuel",$D13>0),"VH1","")` |
| Vierge | `E56` | `=IF(AND($D$15="Naturel / Natuel",$D13>1),"VH2","")` |
| Vierge | `F56` | `=IF(AND($D$15="Naturel / Natuel",$D13>2),"VH3","")` |
| Vierge | `A57` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D57` | `=IF(D56<>"",$D$37,"")` |
| Vierge | `E57` | `=IF(E56<>"",$D$37,"")` |
| Vierge | `F57` | `=IF(F56<>"",$D$37,"")` |
| Vierge | `A58` | `=IF($D$15="Naturel / Naturel",1,"")` |
| Vierge | `D58` | `=IF(D$56<>"",$D$38,"")` |
| Vierge | `E58` | `=IF(E$56<>"",$D$38,"")` |
| Vierge | `F58` | `=IF(F$56<>"",$D$38,"")` |
| Vierge | `A59` | `=IF($D$15="Naturel / Natuel",1,"")` |
| Vierge | `C60` | `=IF(AND(OR(SUM($D$70:$F$70)<SUM($D$64:$F$64), SUM($D$70:$F$70)>SUM($D$64:$F$64)), AND(D69<>"")), "Distribuer les VB sur VH","")` |
| Vierge | `A62` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A63` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D63` | `=IF(AND($D$15="Naturel / Mécanique",$D12>0),"VB1","")` |
| Vierge | `E63` | `=IF(AND($D$15="Naturel / Mécanique",$D12>1),"VB2","")` |
| Vierge | `F63` | `=IF(AND($D$15="Naturel / Mécanique",$D12>2),"VB3","")` |
| Vierge | `A64` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A65` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D65` | `=IF(D63<>"",$D$44*D64,"")` |
| Vierge | `E65` | `=IF(E63<>"",$D$44*E64,"")` |
| Vierge | `F65` | `=IF(F63<>"",$D$44*F64,"")` |
| Vierge | `A66` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D66` | `=IF(AND($D$15="Naturel / Mécanique", (D$63<>"")),ROUND($D$43/(D$65/100)/3600,1),"")` |
| Vierge | `E66` | `=IF(AND($D$15="Naturel / Mécanique", (E$63<>"")),ROUND($D$43*E64/(E$65/100)/3600,1),"")` |
| Vierge | `F66` | `=IF(AND($D$15="Naturel / Mécanique", (F$63<>"")),ROUND($D$43*F64/(F$65/100)/3600,1),"")` |
| Vierge | `A67` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D67` | `=IF(D63<>"",IF(H67<>"",H67&" x "&I67,IF(D64<>"",(ROUND((SQRT(D65)*10),0)+(ROUND((SQRT(D65)*10),0)-ROUND((SQRT(D65)*10),-1)))&" x "&ROUND((SQRT(D65)*10),-1),"")),"")` |
| Vierge | `E67` | `=IF(E63<>"",IF(K67<>"",K67&" x "&L67,IF(E64<>"",(ROUND((SQRT(E65)*10),0)+(ROUND((SQRT(D65)*10),0)-ROUND((SQRT(D65)*10),-1)))&" x "&ROUND((SQRT(D65)*10),-1),"")),"")` |
| Vierge | `F67` | `=IF(F63<>"",IF(N67<>"",N67&" x "&O67,IF(F64<>"",(ROUND((SQRT(F65)*10),0)+(ROUND((SQRT(F65)*10),0)-ROUND((SQRT(F65)*10),-1)))&" x "&ROUND((SQRT(F65)*10),-1),"")),"")` |
| Vierge | `J67` | `=I67*H67/100` |
| Vierge | `M67` | `=L67*K67/100` |
| Vierge | `P67` | `=O67*N67/100` |
| Vierge | `A68` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D68` | `=IF(AND($H$68<>"",D63<>""),$H$68&IF(I68<>""," x ","")&$I$68,"")` |
| Vierge | `E68` | `=IF(AND($K$68<>"",E63<>""),$K$68&IF(L68<>""," x ","")&$L$68,"")` |
| Vierge | `F68` | `=IF(AND($N$68<>"",F63<>""),$N$68&IF(O68<>""," x ","")&$O$68,"")` |
| Vierge | `A69` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D69` | `=IF(AND($D$15="Naturel / Mécanique",$D13>0),"VH1","")` |
| Vierge | `E69` | `=IF(AND($D$15="Naturel / Mécanique",$D13>1),"VH2","")` |
| Vierge | `F69` | `=IF(AND($D$15="Naturel / Mécanique",$D13>2),"VH3","")` |
| Vierge | `A70` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A71` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A72` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D72` | `=IF(D69<>"",$D$43*$D$70,"")` |
| Vierge | `E72` | `=IF(E69<>"",$D$43*$D$70,"")` |
| Vierge | `F72` | `=IF(F69<>"",$D$43*$D$70,"")` |
| Vierge | `H72` | `="Proposition gaine "&D69` |
| Vierge | `K72` | `="Proposition gaine "&E69` |
| Vierge | `N72` | `="Proposition gaine "&F69` |
| Vierge | `A73` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D73` | `=IF(D69<>"",IF(H74<>"",J74,IF(D71<>"",(D72)/(D71*3600/100),"")),"")` |
| Vierge | `E73` | `=IF(E69<>"",IF(K74<>"",M74,IF(E71<>"",(E72)/(E71*3600/100),"")),"")` |
| Vierge | `F73` | `=IF(F69<>"",IF(N74<>"",P74,IF(F71<>"",(F72)/(F71*3600/100),"")),"")` |
| Vierge | `A74` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D74` | `=IF(D69<>"",IF(H74<>"",H74&" x "&I74,IF(D71<>"",(ROUND((SQRT(D73)*10),0)+(ROUND((SQRT(D73)*10),0)-ROUND((SQRT(D73)*10),-1)))&" x "&ROUND((SQRT(D73)*10),-1),"")),"")` |
| Vierge | `E74` | `=IF(E69<>"",IF(K74<>"",K74&" x "&L74,IF(E71<>"",(ROUND((SQRT(E73)*10),0)+(ROUND((SQRT(E73)*10),0)-ROUND((SQRT(E73)*10),-1)))&" x "&ROUND((SQRT(E73)*10),-1),"")),"")` |
| Vierge | `F74` | `=IF(F69<>"",IF(N74<>"",N74&" x "&O74,IF(F71<>"",(ROUND((SQRT(F73)*10),0)+(ROUND((SQRT(F73)*10),0)-ROUND((SQRT(F73)*10),-1)))&" x "&ROUND((SQRT(F73)*10),-1),"")),"")` |
| Vierge | `J74` | `=I74*H74/100` |
| Vierge | `M74` | `=L74*K74/100` |
| Vierge | `P74` | `=O74*N74/100` |
| Vierge | `A75` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D75` | `=IF(D69<>"",IF(H74<>"",D72/J74/3600*100,D71),"")` |
| Vierge | `E75` | `=IF(E69<>"",IF(K74<>"",E72/M74/3600*100,E71),"")` |
| Vierge | `F75` | `=IF(F69<>"",IF(N74<>"",F72/P74/3600*100,F71),"")` |
| Vierge | `A76` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `D76` | `=IF(AND($H$76<>"",D71<>""),$H$76&IF(I76<>""," x ","")&$I$76,"")` |
| Vierge | `E76` | `=IF(AND($K$76<>"",E69<>""),$K$76&" x "&$L$76,"")` |
| Vierge | `F76` | `=IF(AND($N$76<>"",F69<>""),$N$76&" x "&$O$76,"")` |
| Vierge | `J76` | `=$D$9-(I76/100)` |
| Vierge | `M76` | `=$D$9-(L76/100)` |
| Vierge | `P76` | `=$D$9-(O76/100)` |
| Vierge | `A77` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `A78` | `=IF($D$15<>"Naturel / Naturel",1,"")` |
| Vierge | `J112` | `=I112*H112/100` |
| Vierge | `J119` | `=I119*H119/100` |
| Vierge | `J120` | `=$D$9-(I120/100)` |
| Recapitulation | `A17` | `=A2` |
| Recapitulation | `A18` | `=A3` |
| Recapitulation | `B18` | `=IF(I3<>"",$H3-I3,"")` |
| Recapitulation | `C18` | `=IF(J3<>"",$H3-J3,"")` |
| Recapitulation | `D18` | `=IF(K3<>"",$H3-K3,"")` |
| Recapitulation | `A19` | `=A4` |
| Recapitulation | `B19` | `=IF(I4<>"",$H4-I4,"")` |
| Recapitulation | `C19` | `=IF(J4<>"",$H4-J4,"")` |
| Recapitulation | `D19` | `=IF(K4<>"",$H4-K4,"")` |
| Recapitulation | `A20` | `=A5` |
| Recapitulation | `B20` | `=IF(I5<>"",$H5-I5,"")` |
| Recapitulation | `C20` | `=IF(J5<>"",$H5-J5,"")` |
| Recapitulation | `D20` | `=IF(K5<>"",$H5-K5,"")` |
| Recapitulation | `A21` | `=A6` |
| Recapitulation | `B21` | `=IF(I6<>"",$H6-I6,"")` |
| Recapitulation | `C21` | `=IF(J6<>"",$H6-J6,"")` |
| Recapitulation | `D21` | `=IF(K6<>"",$H6-K6,"")` |
| Recapitulation | `A22` | `=A7` |
| Recapitulation | `B22` | `=IF(I7<>"",$H7-I7,"")` |
| Recapitulation | `C22` | `=IF(J7<>"",$H7-J7,"")` |
| Recapitulation | `D22` | `=IF(K7<>"",$H7-K7,"")` |
| Recapitulation | `A23` | `=A8` |
| Recapitulation | `B23` | `=IF(I8<>"",$H8-I8,"")` |
| Recapitulation | `C23` | `=IF(J8<>"",$H8-J8,"")` |
| Recapitulation | `D23` | `=IF(K8<>"",$H8-K8,"")` |
| Recapitulation | `A24` | `=A9` |
| Recapitulation | `B24` | `=IF(I9<>"",$H9-I9,"")` |
| Recapitulation | `C24` | `=IF(J9<>"",$H9-J9,"")` |
| Recapitulation | `D24` | `=IF(K9<>"",$H9-K9,"")` |
| Recapitulation | `A25` | `=A10` |
| Recapitulation | `B25` | `=IF(I10<>"",$H10-I10,"")` |
| Recapitulation | `C25` | `=IF(J10<>"",$H10-J10,"")` |
| Recapitulation | `D25` | `=IF(K10<>"",$H10-K10,"")` |
| Recapitulation | `A26` | `=A11` |
| Recapitulation | `B26` | `=IF(I11<>"",$H11-I11,"")` |
| Recapitulation | `C26` | `=IF(J11<>"",$H11-J11,"")` |
| Recapitulation | `D26` | `=IF(K11<>"",$H11-K11,"")` |
| Recapitulation | `A27` | `=A12` |
| Recapitulation | `B27` | `=IF(I12<>"",$H12-I12,"")` |
| Recapitulation | `C27` | `=IF(J12<>"",$H12-J12,"")` |
| Recapitulation | `D27` | `=IF(K12<>"",$H12-K12,"")` |
| Recapitulation | `A28` | `=A13` |
| Recapitulation | `B28` | `=IF(I13<>"",$H13-I13,"")` |
| Recapitulation | `C28` | `=IF(J13<>"",$H13-J13,"")` |
| Recapitulation | `D28` | `=IF(K13<>"",$H13-K13,"")` |
| Recapitulation | `A29` | `=A14` |
| Recapitulation | `B29` | `=IF(I14<>"",$H14-I14,"")` |
| Recapitulation | `C29` | `=IF(J14<>"",$H14-J14,"")` |
| Recapitulation | `D29` | `=IF(K14<>"",$H14-K14,"")` |

## Macros VBA (11 module(s))

### Module1.bas
_Flux : `VBA/Module1`_

```vba
Attribute VB_Name = "Module1"

Sub Nouvelle()


Dim Volume As String

Volume = InputBox("Entrez le nom du local :", "Local" & Worksheets.Count)

Worksheets("Vierge").Copy After:=Sheets(Worksheets.Count - 2)
Set MySheet = ActiveSheet
With MySheet
   .Name = Volume
End With

Sheets(Volume).Select
Range(Volume & "!D6").Value = Volume

End Sub

Sub Nouvelle2()

Dim Volume As String

Volume = InputBox("Entrez le nom du local :", "Local" & Worksheets.Count)

Sheets.Add(After:=Worksheets(ActiveWorkbook.Sheets.Count - 2)).Name = Volume

Set MySheet = ActiveSheet
With MySheet
   .Name = Volume
End With

Sheets("Vierge").Select
Range("Vierge!A:P").Copy Range(Volume & "!A:P")

End Sub


Sub pacoursfeuille()

Dim ws As Worksheet
Dim feuille As String 'nom de la feuille Recap
Dim feuilleParcourue As String
Dim nligne As Byte 'numero de 1ere ligne en ecriture
Dim localisation As String
Dim dimVH1 As String
Dim dimVH2 As String
Dim dimVH3 As String
Dim dimVB1 As String
Dim dimVB2 As String
Dim dimVB3 As String
Dim text1 As String
Dim text2 As String
Dim text3 As String

'Variable
text1 = "Dimensions retenues gaine VB"
text2 = "Dimensions retenues gaine VH"
text3 = "Hauteur sous plafond (en m.)"
feuille = "Recapitulation"
nligne = 3

For Each ws In Worksheets

    If ws.Name <> feuille And ws.Name <> "Vierge" And ws.Name <> "Initialisation" Then
        ws.Select
        feuilleParcourue = ws.Name

        NbreLignes = Columns(3).Find("*", , , , xlByColumns, xlPrevious).Row + 1 'Recupere la derniere ligne en designation$ écrite

        localisation = Range("D6").Text
        Range(feuille & "!A" & nligne) = localisation

        For i = 1 To NbreLignes
            
            If Range("C" & i).Value = text1 Then
                dimVB1 = Range("D" & i).Text
                dimVB2 = Range("E" & i).Text
                dimVB3 = Range("F" & i).Text
                Range(feuille & "!E" & nligne) = dimVB1
                Range(feuille & "!F" & nligne) = dimVB2
                Range(feuille & "!G" & nligne) = dimVB3
                If InStr(dimVB1, "x") Then
                    Range(feuille & "!L" & nligne) = (Split(dimVB1, "x")(0)) * 0.01
                End If
                If InStr(dimVB2, "x") Then
                    Range(feuille & "!M" & nligne) = (Split(dimVB2, "x")(0)) * 0.01
                End If
                If InStr(dimVB3, "x") Then
                    Range(feuille & "!N" & nligne) = (Split(dimVB3, "x")(0)) * 0.01
                End If
        
            ElseIf Range("C" & i).Value = text2 Then
                dimVH1 = Range("D" & i).Text
                dimVH2 = Range("E" & i).Text
                dimVH3 = Range("F" & i).Text
                Range(feuille & "!B" & nligne) = dimVH1
                Range(feuille & "!C" & nligne) = dimVH2
                Range(feuille & "!D" & nligne) = dimVH3
                If InStr(dimVH1, "x") Then
                    Range(feuille & "!I" & nligne) = (Split(dimVH1, "x")(0)) * 0.01
                End If
                If InStr(dimVH2, "x") Then
                    Range(feuille & "!J" & nligne) = (Split(dimVH2, "x")(0)) * 0.01
                End If
                If InStr(dimVH3, "x") Then
                    Range(feuille & "K" & nligne) = (Split(dimVH3, "x")(0)) * 0.01
                End If
                
            ElseIf Range("C" & i).Value = text3 Then
                hsp = Range("D" & i).Text
                Range(feuille & "!H" & nligne) = hsp

            End If
            
        Next i
        

        nligne = nligne + 1

    End If

Next

End Sub
```

### ThisWorkbook.cls
_Flux : `VBA/ThisWorkbook`_

```vba
Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

### Feuil10.cls
_Flux : `VBA/Feuil10`_

```vba
Attribute VB_Name = "Feuil10"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub Worksheet_Change(ByVal Target As Range)

    If Target.Address = "$D$7" Or Target.Address = "$D$8" Or Target.Address = "$D$15" Then
        Call Afficher
        Call Masquer
    End If
    
End Sub
```

### Cadre.frm
_Flux : `VBA/Cadre`_

```vba
Attribute VB_Name = "Cadre"
Attribute VB_Base = "0{449ADDA4-FCAE-4169-80F8-F9C8C521832D}{71AFAA3E-AA0A-4198-BDD1-A2DE4F6CA938}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton2_Click()
    Design = Split(NomLocal.Text, " ")
    For Each i In Design
        If IsNumeric(i) Or CByte(i) = True Then
            Design2 = Design2 + i
        Else
        Design2 = Design2 + Left(i, 1)
        End If
    Next
    RepereLocal.Value = Design2
End Sub

Private Sub NomLocal_Change()

End Sub

Private Sub type_local_Change() 'Affichage de la fiche de renseignements
    If type_local.Value <> "Local" Then
        DescroCircul 'Fiche de renseignements circulation
    End If
    
End Sub

Private Sub CommandButton1_Click() 'Validation de la fiche de renseignements
    If IsNumeric(Cadre.Frame1.NbreVH.Text) And IsNumeric(Cadre.Frame1.NbreVB.Text) Then
        If CByte(Cadre.Frame1.NbreVH.Text) > CByte(Cadre.Frame1.NbreVB.Text) Then
            MsgBox ("Nbre de VH supérieur au Nbre de VB")
        Else
            GenereVH (Cadre.Frame1.NbreVH.Value)
            GenereVB (Cadre.Frame1.NbreVB.Value)
            GenereSyno (CByte(Cadre.Frame1.NbreVH.Text) + CByte(Cadre.Frame1.NbreVB.Text))
        End If
    End If
End Sub
```

### DF_Calcul.bas
_Flux : `VBA/DF_Calcul`_

```vba
Attribute VB_Name = "DF_Calcul"
Dim tableauVB()
Dim tableauVH()


Public Sub UserForm_Initialize()
    'Initialisation du type de local'
    Cadre.type_local.AddItem "Circulation rectiligne"
    Cadre.type_local.AddItem "Circulation NON rectiligne"
    Cadre.type_local.AddItem "Local"
    
    'Initialisation du type de Desenfumage'
    Cadre.type_DF.AddItem "Naturel / Naturel"
    Cadre.type_DF.AddItem "Naturel / Mecanique"
    Cadre.type_DF.AddItem "Mecanique / Mecanique"
    
    'GenereVH
    'GenereVB (3)
    'DescroCircul
    AfficheResultat
    Cadre.Show
End Sub

Public Sub DescroCircul()
    Dim i As Integer
    Dim Obj As Control
    repLab = Array("NbreVH", "NbreVB", "Longcicul", "Largcircul", "HSP")
    repVal = Array("NbreVH", "NbreVB", "Longcicul", "Largcircul", "HSP")
    texte = Array("Nbre de VH", "Nbre de VB", "Long circul", "Larg circul", "HSP")
    
    For i = 0 To 4
        'MsgBox repere(i)
        Set Obj = Cadre.Frame1.Controls.Add("forms.Label.1")
        With Obj
            '.Name =
            .Object.Caption = texte(i)
            .Left = 10
            .Top = 20 * i + 22
            .Width = 70
            .Height = 20
        End With
    Next i
    For j = 0 To 4
        Set Obj = Cadre.Frame1.Controls.Add("forms.textbox.1")
        With Obj
            .Name = repVal(j)
            .Left = 70
            .Top = 20 * j + 20
            .Width = 70
            .Height = 20
            .Value = repVal(j)
        End With
    Next j
End Sub

Public Sub GenereVH(x As Integer)
    Cadre.Frame2.Controls.Clear
    Dim Obj As Control
    Dim i As Integer
    ReDim tableauVH(x)
    For i = 1 To x 'boucle pour la création des Labels
        tableauVH(i) = (CStr("VH" & i))
        Set Obj = Cadre.Frame2.Controls.Add("forms.Label.1")
        With Obj
            .Name = "VH" & i
            .Object.Caption = "VH" & i
            .Left = 10
            .Top = 20 * i + 10
            .Width = 15
            .Height = 20
        End With
        Set Obj = Cadre.Frame2.Controls.Add("forms.combobox.1")
        With Obj
            .Name = "ColonneVH" & i
            .Left = 30
            .Top = 20 * i + 10
            .Width = 80
            .Height = 15
            For x = 1 To x
                .AddItem "Colonne " & x
            Next
        End With
    Next i
End Sub

Public Sub GenereVB(x As Integer)
    Cadre.Frame3.Controls.Clear
    Dim Obj As Control
    Dim i As Integer
    ReDim tableauVB(x)
    For i = 1 To x 'boucle pour la création des Labels
        tableauVB(i) = (CStr("VB" & i))
        Set Obj = Cadre.Frame3.Controls.Add("forms.Label.1")
        With Obj
            .Name = "VB" & i
            .Object.Caption = "VB" & i
            .Left = 10
            .Top = 20 * i + 10
            .Width = 15
            .Height = 20
        End With
        Set Obj = Cadre.Frame3.Controls.Add("forms.combobox.1")
        With Obj
            .Name = "ColonneVB" & i
            .Left = 30
            .Top = 20 * i + 10
            .Width = 80
            .Height = 15
            For x = 1 To x
                .AddItem "Colonne " & x
            Next
        End With
    Next i
End Sub

Public Sub GenereSyno(x As Integer)
    Cadre.Frame4.Controls.Clear
    Dim Obj As Control
    Dim i As Integer
    For i = 1 To x
        Set Obj = Cadre.Frame4.Controls.Add("forms.combobox.1")
         With Obj
            '.Name =
            .Left = 420 / (x + 1) * i
            .Top = 20
            .Width = 50
            .Height = 15
            For Each trappe In tableauVB
            .AddItem trappe
            Next
            For Each trappe In tableauVH
            .AddItem trappe
            Next
        End With
     Next i
End Sub

Private Sub AfficheResultat()
    Set Obj = Cadre.Frame4.Controls.Add("forms.textbox.1")
    With Obj
        .Name = "Test"
        .Left = 30
        .Top = 20 * i + 10
        .Width = 80
        .Height = 30
        .Value = "test"

        End With


End Sub
```

### Feuil1.cls
_Flux : `VBA/Feuil1`_

```vba
Attribute VB_Name = "Feuil1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

### Module2.bas
_Flux : `VBA/Module2`_

```vba
Attribute VB_Name = "Module2"
Sub Renomme()
ActiveSheet.Name = Range("D8").Value
End Sub

Sub Masquer()

Range("A1:A100").Select 'B1:B7 correspond a ta plage de cellule que tu souhaite verifier
For Each o In Selection
If o.Value = "" Then
o.EntireRow.Hidden = True
End If
Next

End Sub

Sub Afficher()
Attribute Afficher.VB_ProcData.VB_Invoke_Func = " \n14"
Range("A1:A100").Select
Selection.EntireRow.Hidden = False
End Sub
```

### Module3.bas
_Flux : `VBA/Module3`_

```vba
Attribute VB_Name = "Module3"
Sub Brouillon()
Attribute Brouillon.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Brouillon Macro
'

'
    Sheets("Initialisation").Select
    Range("A3:A19").Select
    Selection.Copy
End Sub
```

### AAJeter.bas
_Flux : `VBA/AAJeter`_

```vba
Attribute VB_Name = "AAJeter"
Public Sub UserForm_Initialized()

    'Initialisation du type de local par selection de cellule
    Sheets("Initialisation").Select
    For x = 3 To 10
        local_Selec = Range("A" & x).Value
        If local_Selec <> "" Then
            Cadre.type_local.AddItem local_Selec
        End If
    Next x
    
    Cadre.Show
End Sub
```

### Calculs.bas
_Flux : `VBA/Calculs`_

```vba
Attribute VB_Name = "Calculs"
Sub Crectiligne()



End Sub
```

### Feuil2.cls
_Flux : `VBA/Feuil2`_

```vba
Attribute VB_Name = "Feuil2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```
