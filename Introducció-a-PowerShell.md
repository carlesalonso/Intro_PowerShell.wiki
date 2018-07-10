## UF1. NF2 Windows

### MP01 Sistemes Informàtics

CFGS DAM/DAW

Carlos Alonso Martínez

********************************

[**Introducció**](#introducció)

[**Començant amb PowerShell**](#començant-amb-powershell)

  [*Clients PowerShell*](#clients-powershell)

  [*PowerShell en mode administrador*](#powershell-en-mode-administrador)

  [*La comanda de PowerShell: cmdlet*](#la-comanda-de-powershell-cmdlet)
 
  [*Àlies*](#àlies)

[**Aprenent cmdlets**](#aprenent-cmdlets)

[**L’ajuda de PowerShell**](#lajuda-de-powershell)

  [*Actualització de l’ajuda*](#actualització-de-lajuda)

  [*Ajuda interactiva: Show-Command*](#ajuda-interactiva-show-command)

[**Objectes**](#objectes)

[**Concatenació (Pipes)**](#concatenació-pipes)

  [*Sort-object*](#sort-object)

  [*Where-Object*](#where-object)

  [*Select-Object*](#select-object)

  [*Measure-Object*](#measure-object)

  [*Group-Object*](#group-object)

[**Donant format a la sortida**](#donant-format-a-la-sortida)

  [*Formatació automàtica*](#formatació-automàtica)

  [*Formatació específica: taules i llistes*](#formatació-específica-taules-i-llistes)

  [*Redireccions*](#redireccions)

[**Gestió d’arxius**](#gestió-darxius)

  [*Lectura d’arxius*](#lectura-darxius)

  [*Escriptura d’arxius*](#escriptura-darxius)

  [*Cerques en arxius de text*](#cerques-en-arxius-de-text)

  [*Exportar i importar a formats XML, CSV, HTML i JSON*](#exportar-i-importar-a-formats-xml-csv-html-i-json)

[**Gestió remota**](#gestió-remota)

[**Scripting**](#scripting)

  [*Variables*](#variables)

  [*Operadors*](#operadors)

  [*Operadors aritmètics*](#operadors-aritmètics)

  [*Operadors lògics*](#operadors-lògics)

  [*Operadors d’assignació*](#operadors-dassignació)

  [*Operadors de tipus*](#operadors-de-tipus)

  [*Instruccions condicionals*](#instruccions-condicionals)

  [*Bucles*](#bucles)

  [*Ús de paràmetres*](#ús-de-paràmetres)

  [*Funcions*](#funcions)

[**Extensibilitat: mòduls**](#extensibilitat-mòduls)

[**Usuaris i grups locals**](#usuaris-i-grups-locals)

[**Seguretat en PowerShell**](#seguretat-en-powershell)

  [*Polítiques d’execució*](#polítiques-dexecució)

  [*Àmbits (scopes)*](#àmbits-scopes)

  [*Permisos NTFS*](#permisos-ntfs)

  [*Gestió credencials*](#gestió-credencials)

[**WMI**](#wmi)

Introducció
===========

El terminal o intèrpret de comandes al que esteu habituats és el clàssic
CMD i el seu conjunt de comandes, que en el fons són una evolució del
primer sistema operatiu de Microsoft, el MS-DOS. El problema, és que es
quedava curt quant capacitat de crear programes (scripts), de manera que
des de Windows XP existeix VBScript que permetia crear aquests
programes.

Al 2006 presenten PowerShell, un nou Shell, que incorpora orientació a
objectes, com els llenguatges de programació Java, Python o C\#. Amb
Windows Server 2008 i Windows 7, es va presentar la versió v2 de
PowerShell i al 2012 amb l’aparició de Windows 8 i Server 2012,
PowerShell s’actualitza la versió v3. Actualment, la versió de
PowerShell disponible és la 6.0. Tot i que la major part del codi que es
treballarà serà compatible amb PowerShell 5.1, que és la més estesa
entre els sistemes Windows 10.

Una caractererística de PowerShell, és que existeix una versió
multiplataforma (Windows, Linux i Mac), que malgrat ser força similar a
Windows PowerShell, segueix un desenvolupament força independent i Open
Source (llicència MIT) i que està disponible al següent repositori a
GitHub https://github.com/PowerShell/PowerShell.

![image4](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image4.png)

Arxiu README.md del repositori de PowerShell Core

Començant amb PowerShell
========================

Una dels primers temes a tenir clar, és quina versió de PowerShell
s’està executant i com, si és necessari actualitzar la versió que tenim
instal·lada, per fer-ho s’ha de descarregar el **Windows Management
Framework (WMF)** que inclou no només PowerShell, sinó també tota una
sèrie d’eines relacionades com són Windows PowerShell ISE, Windows
Remoting, Windows Management Instrumentation, Desired State
Configuration, etc.

Com s’ha dit anteriorment, la darrera versió disponible és la 5.0. Un
tema important, és que un determinat sistema operatiu, no es pot
instal·lar una versió inferior a la que porta per defecte (cosa lògica
perquè no permetria la seva administració), ni que tampoc es poden tenir
dues versions de PowerShell instal·lades al mateix sistema.

Clients PowerShell 
-------------------

Un client PowerShell no és res més que un programa que permet accedir al
motor de PowerShell (és important no confondre els clients amb el propi
PowerShell). A Windows 10 tenim dues aplicacions relacionades amb
PowerShell, una anomenada PowerShell que és el intèrpret de comandes
(també interpreta totes les comandes clàssiques del CMD i té àlies per
poder utilitzar algunes de les comandes més típiques dels entorns \*nix)
i una altra, PowerShell ISE, que és un editor per crear i executar
scripts, ISE vol dir (Integrated Scripting Environment).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image5.png)

Una característica curiosa, és que en els sistemes de 64 bits, està
disponible la versió de 32 i la de 64 bits, sent aquesta la versió per
defecte i anomenant la versió de 32 bits com PowerShell (x86).

El client o host de PowerShell, té un aspecte similar a la clàssica
consola de comandes de Windows o els Shell de Linux.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image6.png)

PowerShell ISE (Integrated Scripting Environment) és com diu el nom, un
entorn per desenvolupar scripts (blocs de codi) d’una forma similar als
entorns de programació que utilitzareu quan hi treballeu amb llenguatges
com Java, C\#, etc.

Aquest entorn, permet no només editar i executar codi en PowerShell,
sinó depurar el codi. És molt configurable, tant pel que respecta
l’aspecte gràfic (temes, tipus de lletra, etc.) com també pel fet de
permetre la instal·lació de complements per augmentar la productivitat.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image7.png)

PowerShell en mode administrador
--------------------------------

Quan s’executa el client de PowerShell, per defecte, s’executa sense
privilegis elevats. Això significa que, encara que l’usuari sigui
administrador, la sessió de PowerShell no s’executa amb privilegis
d’administrador. Aquesta característica, és una mesura de seguretat, ja
que evitarà l’execució no desitjada de scripts que puguin afectar el
sistema. Penseu que amb PowerShell es pot fet qualsevol acció i per
tant, és un punt crític de la seguretat.

Si es vol iniciar una sessió de PowerShell com administrador, cal fer
botó dret sobre la icona o l’accés directe i triar **Obre com
Administrador**.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image8.png)

També hi ha l’opció de fer un accés directe i marcar a les propietats
avançades, que sempre s’obrirà com administrador.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image9.png)

Veurem com el Control d’usuari (UAC) ens demana confirmar que realment
volem fer aquesta elevació de privilegis.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image10.png)

Evidentment, si es desactiva la UAC, també s’obrirà per defecte com
administrador (si ho fem des de un compte que ho sigui) però la millor
recomanació, és que **mai desactiveu UAC!** Molts incidents de seguretat
s’estalviarien si ens acostuméssim a treballar amb un compte estàndard i
només elevar privilegis quan fos necessari. D’aquesta manera, no només
saltarà l’avís de la UAC, sinó que caldrà que utilitzem les credencials
de l’usuari administrador que haguem configurat (recordeu que per
defecte, en els sistemes client, l’usuari Administrator ve
deshabilitat).

Es pot veure, com la sessió de PowerShell ens indica que ara s’està
treballant amb elevació de privilegis.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image11.png)

La comanda de PowerShell: cmdlet
--------------------------------

Les comandes de PowerShell reben el nom de **cmdlets** i tenen un format
que, al principi, pot semblar molt farragós comparat bash o CMD, ja que
utilitza una estructura verb-nom. Es poden veure els verbs que estan
definits utilitzant el cmdlet *Get-Verb*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image12.png)

La llista de verbs es caracteritza perquè no conté verbs sinònims, de
manera que se simplifica la quantitat necessària. En un Windows 10 n’hi
ha un total de 98 verbs diferents. Aquesta estructura verb-nom, fa que
sigui força senzill entendre el que fa un cmdlet i també saber com seran
altres cmdlets similars.

Alguns cmdlets bàsics:

- Clear-Host (esborra la pantalla)

- Get-Date (mostra la data)

- Start-Service (arrenca un servei)

- Stop-Process (para un procés)

- Get-Help (mostra l’ajuda)

A partir d’aquests cmdlets, si ara uns preguntessin com arrancar un
procés, sembla força evident que el cmdlet serà *Start-Process*, de la
mateixa manera que *Stop-Service* serà el cmdlet necessari per aturar un
servei.

Àlies
-----

Segurament tothom el primer cop que obre el client de PowerShell
utilitza comandes com dir, cls, etc. que està acostumat a utilitzar a
l’intèrpret de comandes. Sorprenentment, qui ho faci, veurà que
funcionen correctament. Encara més sorprenent, és que els usuaris
acostumats a treballar en Shells de Linux descobriran que comandes com
clear, ls o ps funcionen correctament.

Realment, el que està passant, és que estem introduint àlies de cmdlets
existents. Per exemple, cd és un àlies de *Set-Location*. Els àlies
bàsicament tenen dues raons de ser, per una banda, permeten utilitzar
comandes més curtes i per una altra, faciliten la transició dels
usuaris, tant dels provinents del món Windows com dels que hi treballen
amb sistemes derivats de Unix.

Si volem veure el cmdlet d’un determinat àlies utilitzarem *Get-Alias
&lt;alias&gt;* i si volem saber els àlies disponibles per un determinat
cmdlet, caldrà escriure *Get-Alias –Definition &lt;cmdlet&gt; *

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image13.png)

Un tema important pels usuaris acostumats a utilitzar CMD, és que
l’àlies no es comporta necessàriament exactament igual que la comanda de
l’intèrpret de comandes. Per exemple, sabem que amb DIR /S mostra els
arxius i directoris de forma recursiva, però si ho fem a PowerShell
intentarà mostrar el directori S i cas de no trobar-lo, mostrarà un
error.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image14.png)

![](media/image15.png)

A més dels àlies ja existents, es poden crear nous àlies utilitzant el
cmdlet *New-Alias* o *Set-Alias*, que a part de crear-los, permet
modicar àlies ja existents

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image16.png)

Aprenent cmdlets
================

En aquesta secció veurem com obtenir informació dels cmdlets
disponibles, cercar ajuda i interpretar la sintaxi dels cmdlets.

Per poder veure tots els cmdlets disponibles, veurem més endavant que
mòduls es poden carregar conjunts de cmdlets per diferents
funcionalitats com pot ser administrar un Active Directory, Azure, IIS o
Exchange, podem escriure el cmdlet *Get-Command* i mostrarà tots els
elements executables que estiguin disponibles al vostre sistema, això
inclou cmdlets, funcions, scripts i àlies.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image17.png)

Es pot observar com la llista és extremadament llarga, per saber quants
elements tenim disponibles usaríem la següent comanda: *Get-Command |
Measure-Object*. En concret, a la màquina on s’està documentant aquesta
acció (un Windows 10 Home 32 bits), ens dóna un resultat de 1312
elements.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image18.png)

Si volem mostrar únicament el nombre de cmdlets, d’àlies, etc., es pot
aplicar un paràmetre per filtrar la sortida *(-CommandType*). En
PowerShell, els paràmetres porten guió i a continuació l’argument
corresponent pel paràmetre.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image19.png)

Si volem veure els cmdlets relacionats amb una determinada
característica, es poden usar wildcards per filtrar les que continguin
per exemple el terme Service al seu nom.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image20.png)

Utilitzant el tabulador per completar els cmdlets aporta tota una sèrie
d’avantatges, primer de tot, evita cometre errors de sintaxi, però a
més, ens va suggerint com continuar. Fins i tot, si per exemple,
introduïm \**–Service\** i premem el tabulador hi aniran apareixent
totes les possibles combinacions de comanda que contingui –Service.

Abans hem vist com el resultat del cmdlet *Get-Command* varia en funció
que s’inclogui a continuació el paràmetre *–CommandType*. Aquesta és la
funció dels paràmetres, permetre la modificació del comportament del
cmdlet. Cada conjunt de paràmetres s’utilitza a un escenari diferent.
Consultant l’ajuda d’una comanda en concret, es poden veure els
diferents escenaris disponibles. L’estructura típica és:

*Cmdlet \[\[-Nom\] &lt;String\[\] ...&gt;\]* Que tot el conjunt de
paràmetre estigui entre corxets significa que tots els paràmetres són
opcionals. El paràmetre Nom es pot ometre (de nou perquè es troba entre
corxets). El valor del paràmetre pot ser un array o llista de strings.

En general, un paràmetre pot tenir les següents opcions:

  **Forma**          **Significat**

  \[\[-Param\] T\]   Paràmetre opcional de tipus T amb el nom opcional
  \[-Param T\]       Paràmetre opcional de tipus T amb requerit
  -Param T           Paràmetre obligatori de tipus T
  \[-Param\]         Modificador (flag)

L’ajuda de PowerShell
=====================

En ser un Shell completament nou, i amb una sintaxi força diferent del
que els usuaris i administradors estaven acostumats, s’ha treballat
força en el sistema d’ajuda del sistema, de manera que no sigui
necessari memoritzar al principi les comandes i els seus arguments i
disposar d’exemples d’ús per ajudar a entendre el seu funcionament.

La primera forma d’accedir a l’ajuda, és introduir el cmdlet i afegir
**-?**, segurament, la forma més intuïtiva de cercar l’ajuda. Obtindrem
la informació concreta del cmdlet, mostrant la sintaxi, els àlies
corresponents.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image21.png)

El cmdlet que permet consultar l’ajuda és *Get-Help*, que permet accedir
a la documentació de les comandes, funcions i temes genèrics de
PowerShell. Un paràmetre molt útil a l’utilitzar l’ajuda és
**ShowWindow**, de manera, que l’ajuda es mostra en una finestra nova.

![Examples.png](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image22.png)

A la imatge anterior es poden veure diverses formes de consultar
l’ajuda: sobre un cmdlet concret, sobre un cas concret d’un cmdlet,
demanant l’ajuda completa (**-Full**) o utilitzant els comodins per
veure l’ajuda sobre temes. A més, des de la versió 3.0 es pot accedir a
l’ajuda online **(-Online**).

Actualització de l’ajuda
------------------------

Un dels problemes dels sistemes d’ajuda és que la informació es pot
haver d’actualitzar, a més, que poden tenir un munt d’informació que per
la nostra activitat no hi consultem mai. Per això, PowerShell v3,
parteix amb un sistema d’ajuda mínima instal·lada, tenint l’opció de
descarregar el contingut que sigui necessari (o consultar-lo directament
online).

Per actualitzar l’ajuda la comanda és *Update-Help*

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image23.png)

Per poder aplicar aquesta actualització a més de tenir connexió a
Internet, cal tenir credencials d’administrador (s’instal·laran en el
sistema) i per defecte, només es pot actualitzar un cop al dia. Es pot
actualitzar tota la informació o només d’un mòdul concret. És
recomanable que forceu la descarrega de l’ajuda en anglès, perquè n’hi
ha mòduls que tenen la informació més completa en aquest idioma o que no
estan traduïts.

Una opció interessant, és descarregar el fitxer d’ajuda i després poder
actualitzar-lo per diversos equips, sense que s’ho hagin de descarregar
d’Internet.

*Save-Help -Force -UICulture "en-us" -DestinationPath C:\\Shared*

Un cop fet això, es pot forçar l’actualització de l’ajuda a partir
d’aquest arxiu descarregat:

*Update-Help -Force -UICulture "en-us" -SourcePath C:\\Shared*

Ajuda interactiva: Show-Command
-------------------------------

A part de les pàgines d’ajuda, tenim disponible una ajuda interactiva,
que funciona a mode d’assistent per l’execució de les comandes. Si no
posem cap paràmetre, ens mostrarà les diverses opcions disponibles.
Aquest assistent, està integrat a PowerShell ISE.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image24.png)

Amb aquest assistent, anirem omplint els camps corresponents al cmdlet
que es vulgui executat i un cop fet, disposem de dues opcions: copiar al
clipboard per pegar-lo posteriorment, o executar-ho directament.

Objectes
========

Entenem com a classe la definició o representació d’un conjunt de dades
estructurades o atributs, on es combinen valors, que anomenem
propietats, codi al que anomenem mètodes i un comportament que són els
events. El conjunt d’atributs d’una classe són els membres. Doncs bé, un
objecte, és una instància específica d’una classe. Per exemple, una
bicicleta seria un objecte amb propietats, com serien els pedals i
mètodes com seria pedalejar.

PowerShell a diferència de shells com CMD o bash està orientat a
objectes, a l’igual que llenguatges de programació com Java, C\#, Python
o C++. De fet, PowerShell està basat en el framework .NET.

En els shells clàssics com CMD, DOS, bash, etc. la sortida d’una comanda
és un fragment de text, tan pensem, per exemple, en la comanda *dir.* El
resultat de la comanda és un conjunt de text on es barregen resultats
amb text que ho acompanya. Per tant, intentar extreure informació
concreta del resultat, implica manipular aquest text resultant.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image25.png)

El resultat dels cmdlet són objectes que es poden processar, de fet, el
procés final de mostrar-les en forma de text és un mètode. Treballant
sobre els objectes, ens permetrà obtenir la informació que necessitem.

Repetim la mateixa acció ara sobre PowerShell:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image26.png)

Aparentment, les dues sortides són molt similars, però ara anem a veure
per exemple com podem seleccionar una propietat tant senzilla veure
només les extensions dels arxius, amb el cmdlet *Select-Object*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image27.png)

Només he de dir quina propietat vull seleccionar. Això, és molt més
senzill que haver de processar la sortida si fos directament text (cosa
que passa per exemple amb Linux o el CMD).

Així si mirem la següent concatenació:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image28.png)

Si només fes el primer cmdlet obtindria una llista de tots els serveis,
tal que així:

![list.png](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image29.png)

Com resulta, que el que obtinc de la comanda no és un fragment de text,
sinó un objecte, puc seleccionar de forma molt senzilla la informació a
mostrar

![list3.png](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image30.png)

I com podem saber què conté un determinat objecte (resultat d’un
cmdlet)? Per això, tenim el cmdlet *Get-Member* o gm.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image31.png)

Veiem que ens mostra les propietats (columnes d’informació) i els
mètodes (accions potencials que es poden realitzar). El TypeName indica
el nom únic de l’acció Windows lligada al cmdlet. Els events són els
senyals que el SO envia, i que es poden utilitzar per saber, per
exemple, si l’acció ha tingut èxit, s’ha produït un error, etc.

Un cop, en conec les propietats, es poden ordenar els objectes a partir
de determinada propietat, tal com es pot veure a continuació, on es
mostren els processos ordenats pel consum de CPU.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image32.png)

També es poden seleccionar els objectes per aconseguir una sortida tipus
pàgina web, indicant les columnes (propietats que es volen mostrar). Amb
–first i –last es poden restringir la llista de files a mostrar.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image33.png)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image34.png)

També es poden filtrar utilitzant comparacions de la mateixa manera que
les veure amb programació: –eq o –ceq (igual i igual case sensitive), lt
(més petit que), lte (més petit o igual que), etc. A partir dels
condicionals, que posteriorment veurem amb més detall, podem muntar
consultes del tipus:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image35.png)

On bàsicament mostrem únicament els serveis que estan actualment en
execució.

Un altre cmdlet relacionat és *Group-Object,* que permet agrupar els
objectes que s’obtenen en conjunts basats en una propietat.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image36.png)

Concatenació (Pipes)
====================

El caràcter | (pipe) permet concatenar comandes, això és, que el
resultat d’una comanda sigui processat per una segona comanda. Els pipes
existeixen a la resta de shells, però com s’ha dit en el punt anterior,
PowerShell es basa en objectes i això vol dir, que el que es passa entre
una comanda i l’altra seran objectes no text.

A continuació anem a veure una sèrie de cmdlets que habitualment
s’utilitzen en les concatenacions per processar el resultat d’un cmdlet
anterior.

Sort-object
-----------

Ordenar els resultats obtinguts, sigui per data, ordre, etc. sol ser una
de les tasques habituals a l’hora de mostrar la informació. A PowerShell
amb el cmdlet *Sort-Object* disposem d’una eina molt potent per
realitzar aquesta acció.

A continuació veiem uns exemples molt bàsics de com mostrar ordenats per
longitud (creixent i deicreixent).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image37.png)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image38.png)

També es poden fer ordenacions combinades, com la següent on el criteri
principal és l’extensió i el secundari la longitud. Com a curiositat,
observeu com fem ús del nom de paràmetre opcional (-Property)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image39.png)

Altres paràmetres interessants del cmdlet *Sort-Object* són *–Unique*
que únicament mostrar resultats diferents, és a dir, no mostra els
repetits; *-CaseSensitive* on té en compte majúscules i minúscules a
l’hora d’ordenar (recordeu que normalment Windows no és casesensitive) i
per últim, *-Culture* que permet especificar la configuració regional a
aplicar a l’hora d’ordenar.

Where-Object
------------

Aquest cmdlet permet fer consultes a partir d’una condició, utilitzant
operadors. Els operadors (igual, més petit, etc.) en el cas de
PowerShell comencen amb un guió. Alguns exemples: -eq, -not, -lt, -gt,
-like... Per conèixer els diferents operadors disponibles podeu fer
*get-help about\_operators.*

Un exemple d’ús seria cercar en el directori actual aquells arxius que
tinguin una mida inferior (lt) a 2000 bytes:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image40.png)

Un altre exemple, és si volem veure únicament aquells serveis que
estiguin executant-se (running).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image41.png)

En aquest cas, cal fixar-se en el segon cmdlet, aquí utilitzem una
selecció, filtrant aquells on el seu status sigui igual (-eq) a running.
La sintaxi \$\_, vol dir l’objecte actual. Finalment, ordenem pel
DisplayName.

A partir de la versió 3.0 de PowerShell podem substituir el \$\_ per
\$PSItem. En el següent exemple, veiem com podem fer una consulta
utilitzant un –or.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image42.png)

Select-Object
-------------

Aquest cmdlet serveix per limitar els resultats que mostrem bé limitant
els objectes, bé les propietats a agafar.

A Linux disposem d’un parell de comandes **tail** i **head** que són
força útils quan es vol mostrar només l’inici o el final d’un arxiu. En
el cas de PowerShell, tenim uns mètodes similars que ens permetran
filtrar allò que volem mostrar. En aquest cas, és un paràmetre de
*Select-Object* i fa que només es mostrin els 10 primers resultats.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image43.png)

De la mateixa manera, es pot fer amb Last per obtenir els darrers:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image44.png)

Si volem obtenir únicament una propietat, *Select-Object*, torna a ser
el mètode més senzill:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image45.png)

Measure-Object
--------------

Aquest cmdlet serveix per obtenir estadístiques dels objectes que se li
passen com entrada. Sense cap argument, dóna directament el número
d’objectes. Per exemple, amb el cmdlet següent mostrem el nombre de
fitxers a la carpeta Windows. Observar com la sintaxi del *dir*, és
diferent de la comanda original, ja que recordem no és res més que un
àlies de *Get-ChildItem*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image46.png)

Es poden fer operacions utilitzant *–Sum*, *-Mininum, -Maximun* i
*–Average*, a partir de les propietats dels objectes que se li passin al
cmdlet. A continuació posem alguns exemples (mira d’entendre el que està
fent cadascun dels cmdlets):

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image47.png)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image48.png)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image49.png)

Group-Object
------------

Aquest cmdlet permet dividir els objectes que se li injecten via
pipeline en diferents conjunts utilitzant una o diverses propietats. És
molt útil quan es volen obtenir resultats de forma compacta. Per
exemple, si volem saber els diferents tipus d’arxius que conté la
carpeta documents i subcarpetes, per la seva extensió:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image50.png)

Com s’ha dit anteriorment, es poden fer agrupacions no només basats en
una propietat sinó en vàries:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image51.png)

El paràmetre –NoElement serveix per indicar que només es mostri el
resultat de l’operació (conjunt), sense mostrar els seus elements.

A partir d’aquí, podeu explorar com combinar tots aquests cmdlets per
filtrar la informació de la forma més pràctica possible.

Donant format a la sortida
==========================

El resultat d’executar un cmdlet és un objecte o conjunt d’objectes. Cal
recordar que això és la principal diferència respecte bash, per exemple.
Però tanmateix, s’observa un resultat per pantalla, és a dir, es fa una
conversió de l’objecte a text imprimible. És la **formatació per
defecte** o automàtica.

Formatació automàtica
---------------------

Les regles que utilitza PowerShell per donar format de sortida són força
senzilles:

- Existeixen uns fitxers que defineixen el formatat pels tipus
    específics de dades.

- El format en un pipe depèn del primer objecte.

- Els objectes amb quatre o menys propietats es formaten com taules.

- Els objectes amb cinc o més propietats es formaten com llistes.

El format que s’utilitza pels diferents tipus específics de dades, ve
definit a una sèrie d’arxius que es troben a *\$PSHOME* i que acaben amb
*format.ps1xml*. Aquests arxius són XML i són carregats per defecte a
l’iniciar sessió. Si es vole crear fitxers addicionals, s’ha d’utilitzar
el cmdlet *Update-FormatData*.

Formatació específica: taules i llistes
---------------------------------------

Malgrat el format per defecte determina si el resultat es mostra en
forma de taula o llista (en funció de la quantitat de propietats a
mostrar), es pot forçar que ho mostri en el que considerem més adient.

Per mostrar els resultats en forma de llista, simplement cal afegir al
pipe el cmdlet *Format-List* i indicar les propietats que es volen
llistar. Mentre que si es vol veure en format taula, caldrà utilitzar
*Format-Table*. Si no posem cap argument quant les propietats a mostrar,
automàticament en mode taula únicament ens mostrarà quatre propietats,
mentre que en mode llista les mostrarà totes.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image52.png)

En el cas de *Format-Table* es pot afegir el paràmetre *–AutoSize* que
ajusta la mida de los columnes de forma que quedin ajustades als valors
que han de mostrar.

Redireccions
------------

La sortida per defecte és com a tots els Shells, la consola
(*Out-Default*), com és l’opció per omissió, no cal indicar-la de forma
explícita. Tenim l’opció d’enviar la sortida cap un fitxer, el sistema
d’impressió o cap un string.

En el cas de la sortida cap fitxers, si es mira l’ajuda del cmdlet
*Out-File*, es pot observar com permet especificar a part de la ruta de
l’arxiu de sortida *–FilePath*, aspectes com la codificació de l’arxiu,
si permet sobreescriure arxius ja existents, etc.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image53.png)

Cal recordar, que si es vol obtenir una ajuda més completa, es pot
afegir *–Online* al *Get-Help* i mostrarà l’ajuda online dels servidors
de Microsoft. Però els principals paràmetres són:

- Encoding: tipus de codificació emprada per emmagatzemar el resultat a l’arxiu. Per defecte Unicode.

- Append: indica que no s’ha de sobrescriure l’arxiu existent, sinó afegir la informació a continuació del contingut anterior.

- Width: especifica el nombre màxim de caràcters per línia.

- NoClobber: si l’arxiu ja existeix, no el modifica i generarà un missatge d’error.

La redirecció clàssica es manté a PowerShell. Per la creació o
substitució d’arxius hi ha la redirecció simple (&gt;) i per afegir
contingut a un arxiu la redirecció doble (&gt;&gt;).

Quan el que es vol és enviar la sortida cap la impressora per defecte,
per exemple, per crear un arxiu PDF:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image54.png)

Per últim, l’opció d’enviar la sortida cap un String (*-Out-String*)
serveix per enviar la sortida cap un string o cap un array de strings,
utilitzant *–Stream*. Això té sentit, si es pensa que els shells
normalment hi treballen amb cadenes de text, si es vol treballar d’una
forma similar. Un ús molt habitual és quan es vol enviar la sortida a un
arxiu de text, però utilitzant el cmdlets de creació d’arxius, en
aquests casos, primer caldrà convertir el resultat del pipe en un string
o en una array de strings.

Una altra utilitat habitual de passar a String és quan hi volem fer una
selecció o cerca de forma similar a com es fa amb la comanda de bash
*grep*, utilitzant el cmdlet *Select-String*. Aquest cmdlet es veurà amb
més detall al capítol següent.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image55.png)

Gestió d’arxius
===============

En qualsevol Shell la gestió (lectura/escriptura) d’arxius és un element
molt important per les possibilitats que ofereix cara la gestió: crear
usuaris a partir d’un arxiu CSV, guardar logs en un fitxer Excel, etc.
PowerShell manté tota aquesta funcionalitat, potenciant encara més la
gestió d’arxius HTML, XML i CSV.

Lectura d’arxius
----------------

El primer cmdlet disponible per llegir arxius plans és *get-content*, i
els seus corresponents àlies *cat, gc* i *type*. Aquest cmdlet té tota
una sèrie de paràmetres que permeten filtrar el contingut de l’arxiu:

- TotalCount: indica el número de línies de l’arxiu que es mostraran.

- ReadCount: per fixar la quantitat de línies que s’enviaran
    simultàniament per un pipe.

- Encoding: determina la codificació que s’utilitzarà per mostrar els
    caràcters (ASCII, UTF7, UTF8, Unicode, BigEndianUnicode, Byte,
    String, Unknown).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image56.png)

Escriptura d’arxius
-------------------

Al punt anterior s’ha vist com es pot redireccionar la sortida del pipe
cap un fitxer, bé amb la redirecció clàssica com amb el cmdlet
*Out-File.*

Una altra forma de guardar el resultat a un arxiu, és mitjançant
*Set-Content*. La gran diferència, és que *Set-Content* no dóna format a
la sortida, sinó que directament aplica el mètode *toString*, per tant
si no se li dona un format previ, enlloc de guardar l’objecte, es
guardarà una referència. Per donar format a la sortida, es disposa del
cmdlet *Set-Content*, cal passar-li un string i és per això que cal
utilitzar *Out-String* com a pas previ.

Cal tenir en compte, però, que *Set-Content*, només és capaç de crear
arxius de text o binaris, però no pot afegir informació a un arxiu ja
existent, si s’aplica el cmdlet sobre un arxiu existent, el que farà
serà substituir-lo per un de nou.

El cmdlet que ve a cobrir aquesta limitació, és *Add-Content*, que
permet afegir informació a un arxiu ja existent, tot i que també crea
l’arxiu, cas que aquest no existeixi. Des del punt de vista de
paràmetres, té els mateixos que *Set-Content*, de manera que quan no hi
ha la necessitat d’assegurar-se que l’arxiu no contingui informació
prèvia, és més habitual utilitzar aquest darrer que no pas el
*Set-Content*.

Finalment, si es necessita esborrar el contingut d’un arxiu, però sense
eliminar-lo, es pot emprar el cmdlet *Clear-Content*.

Cerques en arxius de text
-------------------------

Per fer cerques de text, la comanda anàloga al *grep* de Linux és
*Select-String*. Per realitzar cerques, cal indicar el patró de cerca
(-*pattern*) i sobre on es vol fer la cerca. Si no s’indica res, s’agafa
l’entrada del pipe.

El cmdlet retorna totes les coincidències amb el patró a cercar,
indicant la línia on ha trobat aquesta coincidència. Si únicament
interessa trobar la primera coincidència, s’ha d’afegir el paràmetre
–*List*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image57.png)

Per defecte, PowerShell no diferencia entre majúscules i minúscules. Si
es vol que faci diferències (case sensitive) és necessari incorporar el
paràmetre *–CaseSensitive*.

De la mateixa manera que en els cmdlets per escriure o llegir un arxiu
de text, hi ha el paràmetre per indicar la codificació utilitzada a
l’arxiu (*-Encoding*).

Per últim, si es vol fer una cerca inversa, és a dir, trobar no
coincidències amb un patró, s’utilitzarà el paràmetre *–NoMatch*.

Un tema que s’escapa de l’objectiu d’aquesta guia inicial, és la
utilització d’expressions regulars (RegEx) que proporcionen molta més
potència a les cerques. A Internet es poden trobar exemples i guies de
com realitzar aquestes cerques. Al capítol de scripts, es veurà un
exemple concret.

Exportar i importar a formats XML, CSV, HTML i JSON
---------------------------------------------------

Un dels grans avantatges de PowerShell és que facilita molt el treball
amb arxius amb formats tant habituals com XML, CSV o HTML, permeten tant
importar les dades d’una forma senzilla, com exportar els resultats a
arxius d’aquests formats.

Per treballar amb el format XML, es disposa de dos cmdlets
*Export-Clixml* i *Import-Clixml.* Per exemple, per exportar un objecte
en format XML, el usuaris locals del sistema, s’agafarà l’objecte
resultat del cmdlet *Get-LocalUsers* i s’aplica al *Export-Clixml*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image58.png)

A continuació, es pot observar un fragment de l’arxiu XML creat amb la
informació dels diferents usuaris locals del sistema.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image59.png)

Per llegir un arxiu XML creat amb PowerShell amb la comanda anterior,
l’acció és tant senzilla com:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image60.png)

Aquest procediment d’exportar-importar, pot ser molt útil per
intercanviar informació entre diferents sistemes o per exportar
configuracions que després s’utilitzaran per clonar servidors, etc.

El format CSV, és molt popular per agregar de forma automatitzada
usuaris, grups, etc. a sistemes o a serveis de directori. Aquest format,
es caracteritza perquè la informació ve separada en línies i els camps
de cada línia separats per un caràcter, que s’anomena separador
(habitualment una coma).

De forma anàloga al cas del XML, es tenen dos cmdlets per realitzar la
exportació i importació d’arxius CSV, *export-csv* i *import-csv*.
Aquests cmdlets tenen diversos paràmetres, però un dels més importants
és *–delimiter*, ja que permet definir quin és el caràcter separador
(per defecte la coma).

Quan s’importa des d’un fitxer, el resultat es converteix en un objecte:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image61.png)

El format HTML és potser, el més adient per generar documents o informes
des de PowerShell, ja que se li pot donar estils a l’esmentat document.
En aquest cas, no hi ha un cmdlet específic per exportar a un arxiu
HTML, sinó que el cmdlet *ConvertTo-Html-* genera el codi HTML que
posteriorment, amb el cmdlet *Out-File*, es guardarà a l’arxiu
corresponent.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image62.png)

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image63.png)

De fet, hi ha tota una sèrie de cmdlets que realitzen conversió, per
exemple, si es vol convertir el resultat en un arxiu JSON, cal fer
*ConvertTo-Json* i a continuació guardar l’arxiu amb *Out-File*.

En el cas de voler llegir un arxiu JSON, en primer lloc, caldrà llegir
l’arxiu i a continuació utilitzar *ConvertFrom-Json*.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image64.png)

Gestió remota
=============

En entorns d’administració i tenint en compte que hi treballem contra
servidors bé on-premise o en remot, és necessari disposar d’eines
d’administració en remot. A Windows tradicionalment, l’eina emprada era
l’escriptori remot, però presenta dos grans inconvenients: una connexió
d’escriptori requereix un ample de banda considerable i a més, molts
servidors s’instal·len sense entorn gràfic per reduir la seva superfície
d’atac.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image65.png)

PowerShell permet connectar-se remotament a una màquina directament
(semblant a les connexions SSH del món \*nix).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image66.png)

El primer pas, és permetre les connexions remotes (als sistemes Windows
10 caldrà habilitar-ho, mentre que en els servidors 2012-2016, aquesta
funció ja bé habilitada per defecte). Per fer-ho, cal habilitar el
servei WinRM (Computer Configuration/Policies/Administrative
Templates/Windows Components/Windows Remote Management).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image67.png)

PowerShell permet dos modes diferents de treballar en remot, el **un a
un** (interactiu) on bàsicament el que fem és treballar contra el Shell
de la màquina remota i el **un a varis**, on es llença l’execució d’una
comanda o script contra diverses màquines remotes, però no hi poden
treballar de forma interactiva.

A la primera imatges hi podeu veure una connexió interactiva, és a dir,
un cop feta la connexió i mentre no la tanquem, estem treballant a la
màquina remota.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image68.png)

En aquesta segona imatge, es pot veure com amb el cmdlet
**Invoke-Command** es llença l’execució d’una sèrie de comandes,
empaquetats mitjançant –ScriptBlock, contra tres màquines diferents. Un
cop executat, la consola té com àmbit d’execució la màquina local on
estem treballant.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image69.png)

Una funcionalitat molt interessant és el fet de poder utilitzar el
servei HTTP per fer aquestes connexions remotes (investigueu
WindowsPowerShellWebAccess)

![PSWA.png](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image70.png)

Scripting
=========

Els scripts no són res més que un programa o seqüència de comandes del
sistema. L’avantatge de treballar amb scripts és òbvia, **automatitzar**
la feina. Aquesta és una tendència a l’actualitat. Es requereix poder
desplegar sistemes preparats per funcionar de forma ràpida i sovint de
forma desatesa, de manera, que pels administradors de sistemes
(sysadmins) i per devops, els scripts són una necessitat.

Els scripts en el cas de PowerShell tenen l’extensió **ps1** i
contindran una seqüència de cmdlets que s’executaran de forma
seqüencial. Els scripts han d’estar a la ruta o al path per ser
executats. Una altra opció són les funcions, que abans de ser
utilitzades s’han de carregar.

Òbviament, que en un sistema es puguin executar scripts (sobretot si
està habilitada l’execució remota) implica un risc de seguretat, i és
per això, que per defecte, no està habilitada l’execució d’scripts.

El cmdlet que permet habilitar l’execució d’scripts és
*Set-ExecutionPolicy* i admet els següents valors *Restricted,
Unrestricted, AllSigned, RemoteSigned*, en funció que vulguem no
permetre l’execució de cap script, de tots, només dels signats o els
remots que estiguin signats. En funció del nivell d’exposició de la
màquina es triarà una opció o un altra, tenint clar, que l’opció
Unrestricted no és gens recomanable en màquines en producció. En el
nostre cas, utilitzarem l’opció *RemoteSigned*, ja que permet executar
qualsevol script en local, però demana que els que s’executin
remotament, hagin d’estar signats. Això, ens protegeix, en bona mesura,
de l’execució d’scripts via Internet, però obliga a ser curosos a l’hora
d’executar un script que ens baixem d’Internet o que ens proporcionin en
un medi extraïble.

En qualsevol cas, si es desenvolupa utilitzant l’ISE, es poden executar
els scripts que s’estan programant directament sense cap restricció. Ara
un cop guardat a disc, sí cal establir la política.

Variables
---------

A l’igual que en els programes que hi fareu amb Java, C\#, JavaScript,
etc. utilitzarem variables per emmagatzemar les dades. En el cas dels
Shell, aquestes variables no cal tipar-les, tot i que es pot forçar el
tipus d’una variable mitjançant un CAST.

Al sistema tindrem, per una banda, les variables que es defineixen i per
l’altra banda, les variables automàtiques del sistema.

>Get-Help about\_automatic\_Variables

A PowerShell les variables porten un **\$** davant del nom per crear-les
i usar-les. El nom de les variables pot contenir lletres i números,
espais i guions baixos.

Quant la persistència de les variables, si es tanca la finestra del
Shell, totes les variables definides en aquell entorn desapareixen.

A l’hora de mostrar les variables en missatges per pantalla, les cometes
són importants: les dobles converteixen la variable al seu valor, les
cometes simples no i per no convertir una determinada variable, usarem
l’accent greu (\`), tal com podeu veure a la següent imatge.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image71.png)

Quins tipus de valors permeten les variables a PowerShell? Doncs
bàsicament, els mateixos que permet el framework .NET. Tenim tants
variables simples, com variables compostes, com són els array, els
string y els hastable.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image72.png)

Per saber quines variables tenim definides al nostre entorn de treball,
tenim el cmdlet **Get-Variable**. Es poden cercar utilitzant comodins:

>PS C:\\&gt; Get-Variable m\*

>PS C:\\&gt; Get-Variable -Include M\*,P\*

>PS C:\\&gt; Get-Variable m\* -Valueonly

En el primer cas, mostraria les variables que comencin per m, mentre que
en el segon cas, mostra variables que comencin tant amb la lletra M, com
amb la lletra P. En el cas de la tercera comanda, el que ens mostrarà és
el valor de les variables que comencin per m.

Les variables es poden declarar prèviament o assignar directament
(indicant el tipus o no) i assignant els valors en el moment de la
definició:

>PS C:\\&gt; new-variable days

>PS C:\\&gt; new-variable zipcode -value 98033

Altres paràmetres que es poden definir sobre una variable, són la
visibilitat, això té sentit quan es declara un mòdul, de manera que les
variables definides en ell, no siguin visibles des de fora del mòdul,
d’una forma similar als atributs privats que veureu en Java; també es
poden declarar variables **readonly**, per protegir la variable de
possibles modificacions no desitjades.

>PS C:\\&gt; new-variable -name max -value 256 -option readonly

Una cmdlet similar és el *Set-Variable*, que permet donar valor a les
variables (si no existeix, es crea).

De tota manera, podem treballar amb les variables sense definir-les
prèviament, tal com es fa habitualment amb els llenguatges interpretats,
en aquest cas, normalment el que s’assigna a la variable és un objecte.

>PS&gt; \$loc = Get-Location

Pot comprovar-se el resultat, si es miren les propietats que conté
l’objecte:

>PS&gt; \$loc | Get-Member

El propi sistema té tota una sèrie de variables ja definides, en funció
dels mòduls que es tinguin carregats (OS, Exchange, Active Directory,
etc.). A la següent taula hi ha una sèrie de variables que poden ser
interessants per treballar sobre el sistema.

|**Variable**    |    **Descripció**                                                                                                  |
|-----------     | -------------------------------------------------------------------------------------------------------------- |
|  *\$Args*      |    Conté la llista amb els arguments passats a una funció o script a la seva execució.                         |
|  *\$?*         |    Indica si l’última instrucció es va executar correctament o va generar un error.                            |
|  *\$\^*        |    Conté el primer membre de la darrera comanda teclejada a la línia de comandes.                              |
|  *\$\$*        |    Conté el darrer membre de la darrera comanda teclejada.                                                     |
|  *\$Error*     |    Registra els errors produïts durant l’execució de la sessió.                                                |
|  *\$ErrorView* |   A aquesta variable s’indica el format en el que es mostraran els errors registrats a la variable anterior.   |
|  *\$Home*      |    Conté la ruta del directori d’inici de l’usuari.                                                            |
|  *\$Pid*       |    Conté l’identificador de procés de PowerShell                                                               |

Operadors
---------

En qualsevol llenguatge de programació, disposem d’operadors que són els
elements que ens permeten realitzar la lògica del codi. D’operadors
podem definir de comparació, aritmètics, lògics, d’assignació i de
tipus.

### Operadors de comparació

Són els que permeten comparar objectes. El resultat d’una comparació,
sempre és un booleà (True o False). Per defecte, PowerShell no
distingeix majúscules de minúscules quan compara text, de manera que si
es vol que ho faci, cal indicar-ho explícitament.

 **Operador**  |   **Significat**    |      **Exemple True**  |
|-----------   | --------------------| -----------------------|
|  -eq         |   És igual a        |     1 -eq 1            |
|  -ne         |   És diferent a     |     1 -ne 2            |
|  -lt         |   És < que          |     1 -lt 2            |
|  -le         |   És <= que         |     1 -le 2            |
|  -gt         |   És >  que         |     2 -gt 1            |
|  -ge         |   És <= que         |     2 -ge 1            |
|  -like       |   És com (caràcters)|    “Negu” -like “N\*”  |
|  -notlike    |   No és com         |   “Negu” -notlike “P\*”|
|  -contains   |   Conté             |   1,2,3 -contains 1    |
|  -notcontains|   No conté          |   1,2,3 -notcontains 4 |

Si volem que les comparacions siguin case sensitive, cal afegir una *c*
al davant de l’operador. Així per exemple, la igualtat amb case
sensitive, seria –ceq.

Operadors aritmètics
--------------------

|  **Operador**   | **Significat**               | **Exemple True** |
| -------------   | -----------------------------| -----------------|
|  \*             | Producte                     | \$a \* 5         |
|  /              | Divisió entera (quocient)    | \$a / 5          |
|  +              | Suma                         | \$a + 5          |
|  –              | Resta                        | \$a – 5          |
|  %              | Residu                       | \$a % 5          |

Operadors lògics
----------------

Els operadors lògics serveixen per fer associacions de comparacions,
utilitzant les operacions típiques de la lògica.

 | **Operador**   | **Significat**                         |      **Exemple True**      |
 | -------------- | -------------------------------------- | -------------------------- |
 | -And           | Certa si totes certes                  |    (5 -gt 1) -And (5 -lt 10) |
 | -Or            | Certa si almenys una certa              |    (5 -gt 1) -Or (5 -lt 1) |
 | -Xor           | Certa si només una certa (si n’hi ha dos)|   (5 -gt 1) -Xor (5 -lt 1) |
 | -Not (!)       | Negació                                  |   -Not (5 -lt 1) |

Operadors d’assignació
----------------------

Els emprats per assignar valor a les variables. Usarem variables per
emmagatzemar objectes o valors, sobretot quan realitzem programes
(scripts).

|  **Operador** |  **Significat**                           |   **Exemple** |
| ------------- | ----------------------------------------- | -------------- |
|  =            |  Assigna un valor                         |   \$a = 5 |
|  +=           |  Suma el valor indicat a l’existent       |   \$a += 5 |
|  -=           |  Resta el valor indicat a l’existent      |   \$a -= 5 |
|  \*=          |  Multiplica el valor indicat a l’existent |   \$a \*= 5 |
|  /=           |  Divideix pel valor indicat el ja existent |   \$a /= 5 |
|  ++           |  Incrementa el valor en 1                 |   \$a++ |
|  —            |  Decrementa el valor en 1                 |   \$a– |

Operadors de tipus
------------------

Permeten fer operacions sobre els tipus de les variables.

|  **Operador** |  **Significat**                                     | **Exemple**         |
| ------------- | --------------------------------------------------- | ------------------- |
|  Is           |  Comprova si l’objecte és d’un tipus determinat     | \$a -is \[int\] | 
|  IsNot        |  Comprova si l’objecte no és d’un tipus determinat  | \$a -isnot \[int\] |
|  As           |  Força el tipus d’un objecte per una operació       | \$a -as \[string\] |

Instruccions condicionals 
--------------------------

Tot llenguatge de programació té una sèrie d’instruccions que permeten
realitzar comparacions, que són la base de la lògica del script. A
continuació es veuen algunes d’aquestes instruccions, cal tenir clar,
però que PowerShell disposa de més instruccions, que es poden consultar
directament a l’ajuda del sistema.

### If/Else

Cmdlet que s’utilitza per les comparacions, funciona exactament igual
que a la resta de llenguatges de programació.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image73.png)

### Switch

Òbviament, una successió de if/else no sembla la millor manera de
resoldre un problema lògic, per aquests casos es disposa de la
instrucció switch.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image74.png)

Bucles
------

Els bucles o iteracions permeten repetir un fragment de codi un número
determinat de vegades o fins que s’arribi a una determinada condició.
PowerShell ofereix les mateixes opcions per fer bucles que la majoria de
llenguatges de programació moderns.

- For

- ForEach

- While

- Do-While

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image75.png)

El mateix resultat, utilitzant *ForEach*

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image76.png)

Ús de paràmetres
----------------

Si es vol que un determinat script sigui configurable, la primera opció
a la que es pot pensar, és realitzar una entrada de dades o un menú, on
l’usuari o administrador que l’executi, pugui introduir els valors
concrets a utilitzar, com a les aplicacions i programes típics. Això,
però, no és una bona idea per fer scripts, perquè obliga que algú
introdueixi les dades en el moment de l’execució i això trenca la idea
de l’automatització.

La opció més adient és passar els valors necessaris com paràmetres en el
moment de la crida, d’aquesta manera, es poden preparar els scripts per
ser llençats de forma automàtica i sense intervenció de l’usuari.

A l’exemple següent, es veu l’estructura bàsica d’un script on se li
passen paràmetres:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image77.png)

Els paràmetres poden ser obligatoris (Mandatory=\$true) i se’ls pot
definir un valor per defecte. També es poden establir paràmetres de
tipus booleà (cert o fals) on si el paràmetre està present, agafa el
valor \$true, això s’indica amb \[switch\].

Funcions
--------

Les funcions són com els scripts, amb la diferència que s’han de
carregar prèviament, per estar disponible a la sessió. Una altra forma
de carregar les funcions és quan s’importa un mòdul, com es veurà
posteriorment.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image78.png)

Si es vol executar s’observa com es produeix un error perquè no la troba

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image79.png)

El primer pas, és carregar aquesta funció a la sessió, per fer-ho, cal
posar el nom del fitxer on es troba la funció amb **un punt i un espai
al davant**. Òbviament, cal indicar la ruta d’aquest arxiu. És clar que
a diferència d’un script que només pot haver un a un arxiu, les funcions
es poden escriure a un arxiu que es carregui per fer-les disponibles.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image80.png)

Extensibilitat: mòduls
======================

Una característica molt interessant de PowerShell és que és un Shell
extensible, això vol dir, que es poden agregar més comandes. Això es pot
fer via les Snap-Ins o amb mòduls. La primera opció és la que existia
des de la primera versió, mentre que la forma recomanada a partir de la
versió 2 són els mòduls. Aquesta extensibilitat és la que permet
utilitzar per exemple, PowerShell amb Azure, SQLServer, etc.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image81.png)

A partir de la versió 3, els mòduls es carreguen dinàmicament quant es
fa una crida amb un cmdlet determinat, tot i que hi ha l’opció de
carregar els mòduls de forma persistent. I si ens preguntem, d’on treien
els mòduls, doncs bàsicament es descarreguen, bé de forma individual o
sovint al instal·lar SDK.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image82.png)

Usuaris i grups locals
======================

Un exemple de mòdul és *local account* que permet gestionar usuaris i
grups locals. Amb Windows 10 i PowerShell 5 instal·lat, el mòdul ja està
accessible sense necessitat de fer cap acció. Per versions anteriors,
caldria descarregar el mòdul i importar-lo.

Quines accions es poden fer? Doncs les mateixes que es poden fer des del
sistema d’administració. Es poden crear, eliminar, canviar de nom,
deshabilitar i habilitar usuaris. Si es parla de grups, crear, canviar
de nom i eliminar-los. A més, totes les accions d’afegir i eliminar
membres d’un grup.

La llista de cmdlets d’aquest mòdul és la següent:

  |Add-LocalGroupMember\   |New-LocalUser\|
  |Disable-LocalUser\      |Remove-LocalGroup\|
  |Enable-LocalUser\       |Remove-LocalGroupMember\|
  |Get-LocalGroup\         |Remove-LocalUser\|
  |Get-LocalGroupMember\   |Rename-LocalGroup\|
  |Get-LocalUser\          |Rename-LocalUser|
  |New-LocalGroup\|
![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image83.png)

![]https://github.com/carlesalonso/Intro_PowerShell/blob/master/(media/image84.png)

Seguretat en PowerShell
=======================

Quan es va parlar dels scripts, ja es va mencionar que existien diversos
nivells de seguretat a l’hora de permetre la seva execució, és el que es
coneix com polítiques d’execució i és un dels aspectes més rellevants de
la seguretat de PowerShell, encara que no l’únic.

Polítiques d’execució
---------------------

L’objectiu d’aquesta política és protegir la màquina contra l’execució
d’scripts malintencionats. És extremadament senzill fer malware amb
PowerShell i sense un bon control, els resultats poden ser devastadors.
Tot i que ja es van esmentar al parlar dels scripts, a continuació es
detallen els tipus que es poden definir:

- *Remotesigned:* es poden executar els scripts creats a la màquina local. Qualsevol script creat fora de la màquina local, caldrà queestigui signat per poder ser executat.

- *Allsigned*: és una política més restrictiva, ja que exigeix que tots els scripts estiguin signats. Per tant, és necessari disposar dels certificats per verificar la signatura i executar l’script.

- *Restricted*: és l’opció més dràstica, ja que no permet l’execució de cap script. És l’opció per defecte i només permet utilitzar PowerShell com a línia de comandes.

- *Unrestricted*: es deixa executar qualsevol script.

- *Bypass*: és similar a *unrestricted* però a més no mostrarà cap missatge d’advertència.

- *Undefined*: no defineix cap política. Té sentit, quan es defineixen directives de grup (GPO) en sistemes de directori actiu i per l’ús d’àmbits.

Per veure la política actual es fa servir el cmdlet
*Get-ExecutionPolicy* i per canviar (**cal haver iniciat la Shell com
administrador**) *Set-ExecuctionPolicy*.

Àmbits (scopes)
---------------

Els àmbits aporten més flexibilitats a les polítiques d’execució. Si bé
inicialment només existia l’àmbit *localmachine*, des de la versió 2,
s’han anat incorporant els següents:

- *Process*: la política d’execució afecta al procés en curs, és a dir, a la sessió de PowerShell, per tant, la política no és persistent.

- *CurrentUser*: la política només afecta a l’usuari actual. Per tant, s’emmagatzema en el registre de Windows a la part corresponent a l’usuari i per tant, és persistent.

- *LocalMachine*: és la opció per defecte. Afecta a la totalitat dels usuaris de la màquina i s’emmagatzema al registre de màquina.

Òbviament, la prioritat més alta és la de *process*. Si aquesta està com
*Undefined* aleshores aplica *CurrentUser* i per últim, la de
*LocalMachine*.

Per aplicar els àmbits: *Set-Execution Policy* RemoteSigned *–Scope*
Process.

Permisos NTFS
-------------

Una de les accions més típiques quant administració és l’assignació de
permisos sobre els recursos (arxius i carpetes). En el cas dels sistemes
Windows, les unitats NTFS disposen d’un descriptor de seguretat que
indica si un usuari disposa o no de permisos per realitzar certes
accions.

Amb *get-acl* s’obtenen els permisos sobre un directori o arxiu:

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image85.png)

Si el que es vol és modificar un permís, s’utilitza el cmdlet *set-acl.*
Per exemple, a continuació s’observa, com es pot canviar el permís d’una
carpeta per donar control total a un usuari. És evident, que cal que,
qui executi l’script, tingui permís per poder fer aquesta acció.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image86.png)

Gestió credencials
------------------

El cmdlet *Get-Crendential* recull la informació de les credencials que
es demanen a través de la clàssica finestra de Windows

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image87.png)

Es guarda aquesta informació en un objecte del tipus PSCredentials que
conté dos camps, usuari i contrasenya. L’usuari és de tipus string i la
password és del tipus SecureString.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image88.png)

Aquesta comanda, ens permet obtenir les credencials d’un usuari per
usar-les posteriorment en un altra comanda. De fet, es pot fer quelcom
similar al clàssic *runas* del CMD.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image89.png)

WMI
===

WMI (Windows Management Instrumentation) és una tecnologia que serveix
per recollir informació sobre el sistema: hardware i software i a partir
d’aquí, per exemple, aplicar determinades comandes en funció de la
versió del sistema o del hardware disponible.

Classes WMI
-----------

Existeixen moltíssimes classes corresponents a WMI, de fet, amb la
comanda *Get-WMIObject –List* llista totes les classes disponibles a
l’equip.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image90.png)


Es pot fer un refinat a la cerca, especificant el paràmetre *–Class*, en
aquest cas, indicant les que tenen que veure amb el processador
(processor).

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image91.png)

Per utilitzar la informació cal conèixer l’espai de noms i la classe
corresponent. Per exemple, conèixer la informació del sistema operatiu
instal·lat.

![](https://github.com/carlesalonso/Intro_PowerShell/blob/master/media/image92.png)