#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generowanie pełnego pisma procesowego:
Wniosek o ponowne rozpatrzenie sprawy (art. 127 § 3 k.p.a.)
+ Stanowisko procesowe
dot. postanowienia o odmowie zawieszenia postępowania SK.5430.4.86.2026.BW
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os

# ============================================================
# TREŚĆ PISMA
# ============================================================

HEADER = """Tomasz Świstowski
[adres do korespondencji]
[adres e-mail / ePUAP]"""

ADDRESSEE = """Prezydent Miasta Ruda Śląska
za pośrednictwem
Prokuratury Rejonowej w Rudzie Śląskiej
ul. Piastowska 24
41-700 Ruda Śląska"""

SYGN = "Sygn. akt: SK.5430.4.86.2026.BW"

TITLE = """WNIOSEK O PONOWNE ROZPATRZENIE SPRAWY
(art. 127 § 3 k.p.a.)
oraz
STANOWISKO PROCESOWE STRONY"""

SECTIONS = []

# --- WSTĘP ---
SECTIONS.append(("I. Przedmiot wniosku", """
Na podstawie art. 127 § 3 ustawy z dnia 14 czerwca 1960 r. – Kodeks postępowania administracyjnego (t.j. Dz.U. z 2024 r. poz. 572 ze zm., dalej: „k.p.a."), wnoszę o ponowne rozpatrzenie sprawy zakończonej postanowieniem Prezydenta Miasta Ruda Śląska z dnia [data postanowienia] 2026 r., sygn. SK.5430.4.86.2026.BW, w przedmiocie odmowy zawieszenia postępowania administracyjnego dotyczącego skierowania strony na badania lekarskie w trybie art. 99 ust. 1 pkt 2 lit. b ustawy z dnia 5 stycznia 2011 r. o kierujących pojazdami.

Zaskarżonemu postanowieniu zarzucam:
1) naruszenie art. 97 § 1 pkt 4 k.p.a. poprzez bezzasadne przyjęcie, że w sprawie nie występuje zagadnienie wstępne (prejudycjalne) wymagające uprzedniego rozstrzygnięcia przez inny organ lub sąd;
2) naruszenie art. 7 k.p.a. w zw. z art. 77 § 1 k.p.a. poprzez niewyjaśnienie w sposób wyczerpujący istotnych okoliczności sprawy, w szczególności kwestii skuteczności pisma Prokuratora Rejonowego w Rudzie Śląskiej z dnia 22.01.2024 r. oraz nierozpoznania odwołania wniesionego wraz z pismem o sygn. 4096-0.Ko.27.2024;
3) naruszenie art. 8 § 1 k.p.a. (zasady pogłębiania zaufania) poprzez przyjęcie odmiennych skutków prawnych dla pism składanych w identycznej formie i w porównywalnych okolicznościach;
4) naruszenie art. 107 § 3 k.p.a. w zw. z art. 126 k.p.a. poprzez niedostateczne uzasadnienie postanowienia, w szczególności brak wskazania, dlaczego organ uznał, że w sprawie nie zachodzą przesłanki zawieszenia postępowania.

W związku z powyższym wnoszę o:
1) uchylenie zaskarżonego postanowienia w całości;
2) zawieszenie postępowania administracyjnego sygn. SK.5430.4.86.2026.BW do czasu rozstrzygnięcia kwestii prejudycjalnych wskazanych w uzasadnieniu niniejszego wniosku;
3) ewentualnie – o przekazanie sprawy do ponownego rozpatrzenia z uwzględnieniem poniższej argumentacji.
"""))

# --- SKUTECZNOŚĆ PISMA PROKURATORA ---
SECTIONS.append(("II. Niewyjaśniona kwestia skuteczności pisma Prokuratora z dnia 22.01.2024 r.", """
W dniu 22 stycznia 2024 r. Prokuratura Rejonowa w Rudzie Śląskiej skierowała do Prezydenta Miasta Ruda Śląska pismo o sygn. 4096-0.Ko.27.2024, zawierające wniosek o skierowanie strony na badania lekarskie. Pismo to zainicjowało postępowanie administracyjne.

W toku dalszych czynności pojawiła się rozbieżność stanowisk co do skuteczności tego pisma. Z jednej strony organ administracyjny prowadził na jego podstawie postępowanie, z drugiej strony – w późniejszym czasie pojawiły się wątpliwości co do formy wniesienia tego pisma i jego skuteczności procesowej.

Okoliczność ta ma charakter zagadnienia wstępnego w rozumieniu art. 97 § 1 pkt 4 k.p.a. Jeżeli bowiem pismo Prokuratora z dnia 22.01.2024 r. nie zostało skutecznie wniesione, to:
a) pierwotne postępowanie nie zostało prawidłowo wszczęte,
b) wszelkie czynności podjęte w jego ramach mogą być obarczone wadą,
c) kolejne postępowanie (obecne) może opierać się na wadliwych ustaleniach wynikających z postępowania wcześniejszego.

Jeżeli natomiast pismo to zostało skutecznie wniesione – wówczas istnieją dalsze, nierozstrzygnięte konsekwencje procesowe, o których mowa w pkt III niniejszego wniosku.

Organ w zaskarżonym postanowieniu nie odniósł się do tej kwestii w sposób wyczerpujący. Ograniczył się do lakonicznego stwierdzenia o braku przesłanek zawieszenia, nie wyjaśniając, jak ocenia skuteczność wskazanego pisma i jakie konsekwencje procesowe z tej oceny wynikają.
"""))

# --- ODWOŁANIE ---
SECTIONS.append(("III. Nierozstrzygnięta kwestia odwołania wniesionego wraz z pismem o sygn. 4096-0.Ko.27.2024", """
Wraz z pismem Prokuratora z dnia 22.01.2024 r. (lub w bezpośrednim związku czasowym z nim) strona wniosła odwołanie od wcześniejszego rozstrzygnięcia. Do chwili obecnej strona nie otrzymała:
a) decyzji lub postanowienia o uznaniu tego odwołania za skutecznie wniesione i jego merytorycznym rozpoznaniu, albo
b) postanowienia o odmowie przyjęcia odwołania z powodu nieskuteczności formy wniesienia, albo
c) jakiegokolwiek innego rozstrzygnięcia jednoznacznie zamykającego kwestię tego odwołania.

Stan ten oznacza, że w obrocie prawnym może nadal funkcjonować nierozpoznane odwołanie, którego byt prawny nie został jednoznacznie przesądzony. Okoliczność ta stanowi zagadnienie wstępne w rozumieniu art. 97 § 1 pkt 4 k.p.a., ponieważ rozstrzygnięcie kwestii skuteczności tego odwołania może mieć bezpośredni wpływ na ocenę legalności obecnego postępowania.

W szczególności:
– jeżeli odwołanie to zostało skutecznie wniesione i nie zostało rozpoznane, to poprzednie postępowanie nie zostało prawomocnie zakończone, a organ nie powinien wszczynać nowego postępowania w tej samej sprawie;
– jeżeli odwołanie nie zostało skutecznie wniesione z uwagi na formę, to organ powinien wyjaśnić, dlaczego tę samą formę (ePUAP, pismo elektroniczne) uznaje za skuteczną w odniesieniu do innych pism składanych przez prokuraturę lub stronę.

Sprzeczność ta narusza zasadę wyrażoną w art. 8 § 1 k.p.a. – zasadę pogłębiania zaufania obywateli do organów władzy publicznej. Nie jest dopuszczalne, aby organ selektywnie uznawał skuteczność pism w zależności od tego, czy ich treść jest dla niego „wygodna" procesowo.
"""))

# --- WSA ---
SECTIONS.append(("IV. Stanowisko WSA w Gliwicach – postanowienie III SA/Gl 788/24", """
W postanowieniu Wojewódzkiego Sądu Administracyjnego w Gliwicach o sygn. III SA/Gl 788/24 Sąd odniósł się do kwestii tożsamości spraw administracyjnych oraz problematyki wielokrotnego wszczynania postępowań w przedmiocie skierowania na badania lekarskie.

Stanowisko to jest istotne dla niniejszej sprawy, ponieważ:
a) WSA wskazał na konieczność precyzyjnego odróżniania poszczególnych postępowań administracyjnych i ich wzajemnych relacji;
b) z orzeczenia tego wynikają wnioski dotyczące tego, czy obecne postępowanie jest kontynuacją poprzedniego, czy postępowaniem odrębnym;
c) w zależności od przyjętej kwalifikacji – różne są konsekwencje procesowe dla strony, w tym w zakresie prawa do odwołania i zawieszenia postępowania.

Organ w zaskarżonym postanowieniu nie uwzględnił wskazań wynikających z tego orzeczenia. Pominięcie stanowiska sądu administracyjnego, który wypowiadał się w sprawie dotyczącej tej samej strony i analogicznej problematyki, stanowi naruszenie art. 7 k.p.a. oraz zasady prowadzenia postępowania w sposób budzący zaufanie do organów władzy publicznej.
"""))

# --- ART. 97 i 98 K.P.A. ---
SECTIONS.append(("V. Brak udostępnienia dokumentacji analizy przesłanek z art. 97 i 98 k.p.a.", """
W zaskarżonym postanowieniu organ powołuje się na przeprowadzenie analizy przesłanek zawieszenia postępowania wynikających z art. 97 i art. 98 k.p.a. Jednakże:
a) strona nie otrzymała dokumentu zawierającego tę analizę;
b) z uzasadnienia postanowienia nie wynika, jakie konkretnie okoliczności organ brał pod uwagę przy ocenie każdej z przesłanek;
c) organ nie wyjaśnił, dlaczego uznał, że zagadnienia wstępne wskazywane przez stronę (skuteczność pisma prokuratora, byt prawny odwołania) nie stanowią przesłanki z art. 97 § 1 pkt 4 k.p.a.

Strona wnosi o:
1) udostępnienie pełnej dokumentacji analizy przesłanek zawieszenia postępowania, na którą powołuje się organ;
2) wskazanie, jakie dowody i dokumenty organ wziął pod uwagę dokonując tej analizy;
3) wyjaśnienie, w jaki sposób organ ocenił istnienie (lub brak) zagadnienia wstępnego w kontekście skuteczności pisma Prokuratora z 22.01.2024 r. i nierozpoznanego odwołania.

Brak takiego wyjaśnienia czyni uzasadnienie postanowienia niepełnym i niespełniającym wymogów art. 107 § 3 k.p.a. w zw. z art. 126 k.p.a.
"""))

# --- WOMP ---
SECTIONS.append(("VI. Konieczność pozyskania dokumentacji WOMP w Sosnowcu", """
W ramach wcześniejszego postępowania strona została skierowana na badania do Wojewódzkiego Ośrodka Medycyny Pracy (WOMP) w Sosnowcu. Badania te zostały przeprowadzone, a ich wynik jest istotny dla oceny zasadności ponownego kierowania strony na badania lekarskie.

Strona wnosi o:
1) zwrócenie się przez organ do WOMP w Sosnowcu o przekazanie pełnej dokumentacji medycznej dotyczącej badań przeprowadzonych wobec strony;
2) udostępnienie tej dokumentacji stronie w formie elektronicznej (skan lub dokument elektroniczny), zgodnie z art. 73 § 1 k.p.a. w zw. z art. 73 § 1a k.p.a.;
3) włączenie tej dokumentacji do akt niniejszego postępowania.

Dokumentacja WOMP jest niezbędna do oceny, czy:
a) wcześniejsze badania wykazały jakiekolwiek przeciwwskazania zdrowotne do kierowania pojazdami;
b) obecny wniosek o skierowanie na badania opiera się na okolicznościach, które nie były już przedmiotem oceny specjalistów WOMP;
c) istnieją nowe, nieznane wcześniej okoliczności uzasadniające ponowne kierowanie na badania.

Bez włączenia tej dokumentacji do akt sprawy organ nie jest w stanie rzetelnie ocenić zasadności obecnego wniosku o skierowanie na badania, co czyni prowadzenie postępowania przedwczesnym.
"""))

# --- OPINIE PSYCHIATRYCZNE ---
SECTIONS.append(("VII. Konieczność porównania opinii sądowo-psychiatrycznych", """
W sprawie karnej dotyczącej strony (sygn. II K 10/23) sporządzono opinie sądowo-psychiatryczne. Z treści apelacji Prokuratora Wojciecha Kłapcińskiego wynika wprost, że:

„wszystkie opinie psychiatryczne sporządzone w sprawie potwierdzały pełną zdolność oskarżonego do rozpoznania znaczenia czynów i kierowania swoim postępowaniem"

Okoliczność ta ma fundamentalne znaczenie dla niniejszego postępowania administracyjnego. Jeżeli biegli sądowi – psychiatrzy, działający na zlecenie sądu w postępowaniu karnym – nie stwierdzili u strony żadnych zaburzeń psychicznych wpływających na zdolność rozpoznania znaczenia czynów i pokierowania postępowaniem, to:
a) brak jest podstaw do przyjęcia, że strona nie jest zdolna do bezpiecznego kierowania pojazdami z przyczyn psychiatrycznych;
b) ponowne kierowanie na badania lekarskie w zakresie zdrowia psychicznego nie znajduje oparcia w materiale dowodowym;
c) organ powinien uwzględnić te opinie przy ocenie zasadności wniosku prokuratury.

Strona wnosi o:
1) pozyskanie obu opinii sądowo-psychiatrycznych sporządzonych w sprawie II K 10/23;
2) udostępnienie ich stronie w formie elektronicznej;
3) przeprowadzenie porównania wniosków wynikających z opinii psychiatrycznych z wnioskami wynikającymi z dokumentacji WOMP w Sosnowcu;
4) włączenie tych dokumentów do akt niniejszego postępowania administracyjnego jako dowodów mających istotne znaczenie dla rozstrzygnięcia sprawy.

Pominięcie tych dowodów przy jednoczesnym prowadzeniu postępowania zmierzającego do ponownego skierowania strony na badania lekarskie stanowi naruszenie art. 7 k.p.a. i art. 77 § 1 k.p.a.
"""))

# --- BRAK NOWYCH OKOLICZNOŚCI ---
SECTIONS.append(("VIII. Brak nowych okoliczności uzasadniających ponowne skierowanie na badania", """
Ponowne skierowanie strony na badania lekarskie wymaga wskazania nowej, nieznanej wcześniej i nieweryfikowanej dotychczas okoliczności faktycznej, która uzasadnia wątpliwości co do stanu zdrowia strony jako kierowcy.

Tymczasem:
a) wniosek prokuratury nie wskazuje żadnej konkretnej, nowej okoliczności faktycznej, która nie była już znana i oceniana w ramach poprzedniego postępowania;
b) organ nie wyjaśnił, jakie nowe fakty uzasadniają ponowne wszczęcie postępowania;
c) biegli psychiatrzy w sprawie karnej nie stwierdzili zaburzeń psychicznych u strony;
d) badania WOMP (o ile zostały zakończone) również stanowią materiał, który powinien być uwzględniony przed podjęciem decyzji o ponownym kierowaniu na badania.

Wielokrotne inicjowanie postępowań o identycznym przedmiocie, bez wykazania nowych okoliczności faktycznych nieznanych wcześniej organowi, budzi poważne wątpliwości co do zgodności z:
– zasadą praworządności (art. 6 k.p.a.),
– zasadą proporcjonalności działań organu,
– zakazem nadużywania kompetencji przez organ administracji publicznej,
– zasadą ne bis in idem w jej administracyjnoprawnym wymiarze.

Strona podkreśla, że samo powtórzenie wniosku o skierowanie na badania – bez wskazania, co zmieniło się od czasu zakończenia poprzedniego postępowania – nie stanowi wystarczającej podstawy do wszczęcia nowego postępowania administracyjnego w tej samej sprawie.
"""))

# --- APELACJA PROKURATORA ---
SECTIONS.append(("IX. Znaczenie apelacji Prokuratora Wojciecha Kłapcińskiego", """
Z treści apelacji wniesionej przez Prokuratora Wojciecha Kłapcińskiego w sprawie karnej II K 10/23 wynikają okoliczności istotne dla niniejszego postępowania administracyjnego:

1) Prokurator sam wskazał, że opinie psychiatryczne potwierdzały pełną poczytalność strony – co przeczy tezie o istnieniu wątpliwości co do stanu zdrowia psychicznego strony jako kierowcy.

2) Apelacja prokuratora dotyczyła kwestii karnych (kwalifikacja czynu, wymiar kary), a nie zdolności psychofizycznych strony do kierowania pojazdami – co oznacza, że nawet prokuratura w ramach postępowania karnego nie formułowała zarzutów dotyczących zdrowia psychicznego strony w kontekście zdolności do prowadzenia pojazdów.

3) Okoliczność, że ten sam organ prokuratorski, który w postępowaniu karnym nie kwestionował zdolności psychofizycznych strony, jednocześnie wnioskuje o skierowanie strony na badania lekarskie w postępowaniu administracyjnym – budzi poważne wątpliwości co do spójności stanowiska prokuratury i rzeczywistych motywów inicjowania postępowania administracyjnego.

Organ administracyjny, rozpatrując wniosek prokuratury o skierowanie na badania, powinien uwzględnić całokształt okoliczności sprawy, w tym stanowisko samej prokuratury wyrażone w postępowaniu karnym. Pominięcie tych okoliczności stanowi naruszenie art. 7 k.p.a. i art. 77 § 1 k.p.a.
"""))

# --- EFEKT MROŻĄCY I DYREKTYWA ---
SECTIONS.append(("X. Efekt mrożący i odniesienie do Dyrektywy Parlamentu Europejskiego i Rady (UE) 2024/1069", """
Wielokrotne inicjowanie postępowań administracyjnych o tożsamym przedmiocie, bez wskazania nowych okoliczności faktycznych, przy jednoczesnym braku rozstrzygnięcia wcześniejszych kwestii procesowych (skuteczność pisma prokuratora, byt prawny odwołania), może wywoływać wobec strony efekt mrożący (chilling effect).

Efekt ten polega na tym, że strona – zmuszona do ciągłego reagowania na kolejne postępowania, składania wyjaśnień, wniosków i środków zaskarżenia – zostaje faktycznie ograniczona w korzystaniu z przysługujących jej praw, w tym:
– prawa do składania skarg i wniosków (art. 63 Konstytucji RP),
– prawa do odwołania od decyzji administracyjnych,
– prawa do udziału w debacie publicznej i krytyki działań organów władzy.

W tym kontekście należy zwrócić uwagę na wartości wyrażone w Dyrektywie Parlamentu Europejskiego i Rady (UE) 2024/1069 z dnia 11 kwietnia 2024 r. w sprawie ochrony osób, które angażują się w debatę publiczną, przed oczywiście bezzasadnymi lub stanowiącymi nadużycie postępowaniami sądowymi (Dyrektywa anty-SLAPP).

Jakkolwiek Dyrektywa ta dotyczy przede wszystkim postępowań sądowych typu SLAPP (Strategic Lawsuits Against Public Participation), to wyrażone w niej wartości i zasady mają szersze znaczenie systemowe. W szczególności:

a) Dyrektywa uznaje, że wielokrotne inicjowanie postępowań prawnych wobec osoby korzystającej z wolności wypowiedzi i uczestnictwa w debacie publicznej może stanowić formę nadużycia prawa;

b) celem Dyrektywy jest ochrona przed wykorzystywaniem procedur prawnych w sposób, który ma zniechęcić osobę do dalszego korzystania ze swoich praw;

c) mechanizmy ochronne przewidziane w Dyrektywie (w tym możliwość wczesnego oddalenia oczywiście bezzasadnych powództw) odzwierciedlają ogólną zasadę, że system prawny nie powinien tolerować instrumentalnego wykorzystywania procedur.

Strona nie twierdzi, że niniejsze postępowanie administracyjne stanowi postępowanie typu SLAPP w ścisłym rozumieniu Dyrektywy 2024/1069. Podnosi natomiast, że:
– działania polegające na wielokrotnym inicjowaniu analogicznych postępowań bez wykazania nowych okoliczności,
– przy jednoczesnym nierozstrzyganiu kwestii procesowych podnoszonych przez stronę,
– i przy braku spójności między stanowiskiem prokuratury w postępowaniu karnym a jej wnioskami w postępowaniu administracyjnym,
mogą wykazywać cechy działań wywołujących efekt mrożący analogiczny do zjawisk opisanych w Dyrektywie 2024/1069.

Organ powinien rozważyć te okoliczności przy ponownym rozpatrywaniu sprawy, kierując się zasadą proporcjonalności oraz zasadą pogłębiania zaufania obywateli do organów władzy publicznej (art. 8 § 1 k.p.a.).
"""))

# --- SPRZECZNOŚĆ FORMY PISM ---
SECTIONS.append(("XI. Sprzeczność stanowisk organu co do skuteczności formy wnoszenia pism", """
W dotychczasowym postępowaniu ujawniła się istotna sprzeczność w stanowisku organu (oraz prokuratury) co do skuteczności pism wnoszonych drogą elektroniczną.

Z jednej strony:
– pismo Prokuratora z dnia 22.01.2024 r. zostało wniesione w określonej formie elektronicznej i na jego podstawie organ wszczął postępowanie administracyjne, traktując je jako skutecznie złożone;

Z drugiej strony:
– gdy strona lub inne podmioty składały pisma w identycznej lub analogicznej formie, ich skuteczność była kwestionowana lub pomijana.

Taka selektywna ocena skuteczności pism – w zależności od podmiotu składającego lub treści pisma – jest niedopuszczalna w świetle:
– art. 8 § 1 k.p.a. (zasada pogłębiania zaufania),
– art. 32 Konstytucji RP (zasada równości wobec prawa),
– ogólnych zasad postępowania administracyjnego wymagających jednolitego stosowania prawa.

Strona wnosi o wyjaśnienie przez organ, na jakiej podstawie prawnej i faktycznej dokonano odmiennej oceny skuteczności pism wnoszonych w tej samej formie przez różne podmioty. Brak takiego wyjaśnienia stanowi istotną wadę postępowania.
"""))

# --- WNIOSKI DOWODOWE ---
SECTIONS.append(("XII. Wnioski dowodowe", """
Na podstawie art. 78 § 1 k.p.a. wnoszę o przeprowadzenie następujących dowodów:

1) Zwrócenie się do Wojewódzkiego Ośrodka Medycyny Pracy (WOMP) w Sosnowcu o przekazanie pełnej dokumentacji medycznej dotyczącej badań przeprowadzonych wobec strony – na okoliczność wyników badań lekarskich i psychologicznych oraz wniosków końcowych WOMP.

2) Pozyskanie z akt sprawy karnej II K 10/23 (Sąd Rejonowy w Rudzie Śląskiej) obu opinii sądowo-psychiatrycznych sporządzonych w tej sprawie – na okoliczność oceny stanu zdrowia psychicznego strony dokonanej przez biegłych sądowych.

3) Włączenie do akt niniejszego postępowania kopii apelacji Prokuratora Wojciecha Kłapcińskiego wniesionej w sprawie II K 10/23 – na okoliczność stanowiska prokuratury co do stanu zdrowia psychicznego strony.

4) Włączenie do akt postanowienia WSA w Gliwicach sygn. III SA/Gl 788/24 – na okoliczność stanowiska sądu administracyjnego dotyczącego tożsamości spraw i relacji między postępowaniami.

5) Udostępnienie stronie dokumentacji wewnętrznej organu dotyczącej analizy przesłanek zawieszenia postępowania z art. 97 i 98 k.p.a. – na okoliczność zakresu i rzetelności przeprowadzonej analizy.

Wszystkie wskazane dowody mają istotne znaczenie dla rozstrzygnięcia sprawy i dotyczą okoliczności niewyjaśnionych w zaskarżonym postanowieniu.
"""))

# --- WNIOSEK O UDOSTĘPNIENIE DOKUMENTACJI ---
SECTIONS.append(("XIII. Wniosek o udostępnienie dokumentacji w formie elektronicznej", """
Na podstawie art. 73 § 1 k.p.a. w zw. z art. 73 § 1a k.p.a. wnoszę o udostępnienie stronie:
1) pełnych akt postępowania SK.5430.4.86.2026.BW w formie elektronicznej (skan dokumentów lub dokumenty elektroniczne);
2) dokumentacji WOMP w Sosnowcu – po jej włączeniu do akt;
3) opinii sądowo-psychiatrycznych – po ich pozyskaniu z akt sprawy karnej;
4) dokumentacji analizy przesłanek z art. 97 i 98 k.p.a., na którą powołuje się organ.

Udostępnienie dokumentacji w formie elektronicznej jest uzasadnione:
– względami ekonomii procesowej,
– prawem strony do pełnego zapoznania się z materiałem dowodowym,
– koniecznością umożliwienia stronie przygotowania dalszych pism procesowych w oparciu o kompletny materiał.
"""))

# --- PODSUMOWANIE ---
SECTIONS.append(("XIV. Podsumowanie i wnioski końcowe", """
Wobec powyższego, strona wnosi o:

1) UCHYLENIE zaskarżonego postanowienia o odmowie zawieszenia postępowania;

2) ZAWIESZENIE postępowania administracyjnego sygn. SK.5430.4.86.2026.BW do czasu:
   a) jednoznacznego rozstrzygnięcia kwestii skuteczności pisma Prokuratora z dnia 22.01.2024 r.,
   b) rozpoznania lub jednoznacznego przesądzenia bytu prawnego odwołania wniesionego wraz z pismem o sygn. 4096-0.Ko.27.2024,
   c) pozyskania i oceny dokumentacji WOMP w Sosnowcu oraz opinii sądowo-psychiatrycznych;

3) PRZEPROWADZENIE dowodów wskazanych w pkt XII niniejszego wniosku;

4) UDOSTĘPNIENIE stronie dokumentacji wskazanej w pkt XIII w formie elektronicznej;

5) WYJAŚNIENIE przez organ rozbieżności dotyczących oceny skuteczności pism wnoszonych w identycznej formie przez różne podmioty;

6) ROZWAŻENIE, czy wielokrotne inicjowanie postępowań o tożsamym przedmiocie bez wskazania nowych okoliczności faktycznych jest zgodne z zasadami: praworządności (art. 6 k.p.a.), proporcjonalności, pogłębiania zaufania (art. 8 § 1 k.p.a.) oraz wyczerpującego wyjaśnienia okoliczności sprawy (art. 7 k.p.a.).

Strona zastrzega prawo do rozszerzenia argumentacji po zapoznaniu się z dokumentacją, o której udostępnienie wnosi.
"""))

# --- PODSTAWA PRAWNA ---
SECTIONS.append(("XV. Podstawa prawna", """
– art. 6 k.p.a. (zasada praworządności)
– art. 7 k.p.a. (zasada prawdy obiektywnej)
– art. 8 § 1 k.p.a. (zasada pogłębiania zaufania)
– art. 10 § 1 k.p.a. (zasada czynnego udziału stron)
– art. 73 § 1 i § 1a k.p.a. (prawo wglądu do akt)
– art. 77 § 1 k.p.a. (obowiązek zebrania materiału dowodowego)
– art. 78 § 1 k.p.a. (wnioski dowodowe)
– art. 97 § 1 pkt 4 k.p.a. (zawieszenie z uwagi na zagadnienie wstępne)
– art. 107 § 3 k.p.a. w zw. z art. 126 k.p.a. (uzasadnienie postanowienia)
– art. 127 § 3 k.p.a. (wniosek o ponowne rozpatrzenie sprawy)
– art. 32 Konstytucji RP (zasada równości)
– art. 63 Konstytucji RP (prawo do składania skarg i wniosków)
– Dyrektywa Parlamentu Europejskiego i Rady (UE) 2024/1069 z dnia 11 kwietnia 2024 r. (w zakresie wartości systemowych dotyczących ochrony przed nadużywaniem procedur prawnych)
"""))

SIGNATURE = """
Z poważaniem,

_______________________________
Tomasz Świstowski

Załączniki:
1. Kopia zaskarżonego postanowienia z dnia [data] 2026 r., sygn. SK.5430.4.86.2026.BW
2. [Ewentualne dalsze załączniki – do uzupełnienia]
"""

# ============================================================
# GENEROWANIE DOCX
# ============================================================

def generate_docx(filepath):
    doc = Document()
    
    # Style
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)
    
    # Nagłówek - nadawca
    for line in HEADER.strip().split('\n'):
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    doc.add_paragraph('')  # pusta linia
    
    # Data
    p = doc.add_paragraph('Ruda Śląska, dnia ______________ 2026 r.')
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    doc.add_paragraph('')
    
    # Adresat
    for line in ADDRESSEE.strip().split('\n'):
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(8)
    
    doc.add_paragraph('')
    
    # Sygnatura
    p = doc.add_paragraph(SYGN)
    p.runs[0].bold = True
    
    doc.add_paragraph('')
    
    # Tytuł
    for line in TITLE.strip().split('\n'):
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.bold = True
            run.font.size = Pt(14)
    
    doc.add_paragraph('')
    
    # Sekcje
    for heading, body in SECTIONS:
        doc.add_heading(heading, level=2)
        for para in body.strip().split('\n'):
            if para.strip():
                doc.add_paragraph(para.strip())
    
    # Podpis
    doc.add_paragraph('')
    for line in SIGNATURE.strip().split('\n'):
        doc.add_paragraph(line)
    
    doc.save(filepath)
    print(f"DOCX saved: {filepath}")


# ============================================================
# GENEROWANIE PDF
# ============================================================

def generate_pdf(filepath):
    styles = getSampleStyleSheet()
    
    # Custom styles
    styles.add(ParagraphStyle(
        name='CustomTitle',
        parent=styles['Title'],
        fontSize=14,
        spaceAfter=6,
        alignment=1  # center
    ))
    styles.add(ParagraphStyle(
        name='CustomHeading',
        parent=styles['Heading2'],
        fontSize=12,
        spaceBefore=18,
        spaceAfter=6,
        bold=True
    ))
    styles.add(ParagraphStyle(
        name='CustomBody',
        parent=styles['BodyText'],
        fontSize=11,
        leading=15,
        spaceBefore=3,
        spaceAfter=3
    ))
    styles.add(ParagraphStyle(
        name='RightAlign',
        parent=styles['BodyText'],
        fontSize=11,
        alignment=2  # right
    ))
    styles.add(ParagraphStyle(
        name='Indented',
        parent=styles['BodyText'],
        fontSize=11,
        leftIndent=5*cm
    ))
    
    story = []
    
    # Nagłówek
    for line in HEADER.strip().split('\n'):
        story.append(Paragraph(line, styles['CustomBody']))
    story.append(Spacer(1, 12))
    
    # Data
    story.append(Paragraph('Ruda Śląska, dnia ______________ 2026 r.', styles['RightAlign']))
    story.append(Spacer(1, 12))
    
    # Adresat
    for line in ADDRESSEE.strip().split('\n'):
        story.append(Paragraph(line, styles['Indented']))
    story.append(Spacer(1, 12))
    
    # Sygnatura
    story.append(Paragraph(f"<b>{SYGN}</b>", styles['CustomBody']))
    story.append(Spacer(1, 12))
    
    # Tytuł
    for line in TITLE.strip().split('\n'):
        if line.strip():
            story.append(Paragraph(f"<b>{line.strip()}</b>", styles['CustomTitle']))
    story.append(Spacer(1, 18))
    
    # Sekcje
    for heading, body in SECTIONS:
        story.append(Paragraph(f"<b>{heading}</b>", styles['CustomHeading']))
        for para in body.strip().split('\n'):
            if para.strip():
                story.append(Paragraph(para.strip(), styles['CustomBody']))
        story.append(Spacer(1, 6))
    
    # Podpis
    story.append(Spacer(1, 24))
    for line in SIGNATURE.strip().split('\n'):
        story.append(Paragraph(line, styles['CustomBody']))
    
    pdf = SimpleDocTemplate(
        filepath,
        pagesize=A4,
        leftMargin=2.5*cm,
        rightMargin=2.5*cm,
        topMargin=2.5*cm,
        bottomMargin=2.5*cm
    )
    pdf.build(story)
    print(f"PDF saved: {filepath}")


# ============================================================
# MAIN
# ============================================================

if __name__ == '__main__':
    os.makedirs('/projects/sandbox/output', exist_ok=True)
    
    docx_path = '/projects/sandbox/output/Wniosek_ponowne_rozpatrzenie_SK5430_4_86_2026_BW.docx'
    pdf_path = '/projects/sandbox/output/Wniosek_ponowne_rozpatrzenie_SK5430_4_86_2026_BW.pdf'
    
    generate_docx(docx_path)
    generate_pdf(pdf_path)
    
    print("\n=== GOTOWE ===")
    print(f"DOCX: {docx_path}")
    print(f"PDF:  {pdf_path}")
