# Case: Fra manuel PO-oprettelse til en datadrevet Excel-løsning

**Portfolio-case · Business Analysis · Procesoptimering · Power Query · VBA · SAP**

> **Kort fortalt:** Jeg udviklede en Excel-baseret løsning, der kombinerede historiske data, logistiske opslagsregler og automatiseret oprettelse af indkøbsordrer i SAP. Målet var at minimere gentaget manuelt arbejde og give koordinatorerne et brugervenligt værktøj, hvor de fortsat kunne træffe de nødvendige forretningsmæssige beslutninger.

## 1. Problemet — en proces med mange gentagelser

Oprettelse af indkøbsordrer indebar gentagen indtastning og kontrol af oplysninger om varer, mængder, transport og ordrefordeling. Flere varelinjer skulle kunne samles på samme PO, og antallet af varelinjer varierede fra gang til gang.

Koordinatorerne havde behov for en løsning, som:
- reducerede gentaget indtastning og opslag;
- gjorde relevant information tilgængelig i samme arbejdsflade;
- fortsat lod dem bestemme, hvordan varerne skulle grupperes på PO'er;
- kunne oprette flere PO'er uden gentagne manuelle SAP-arbejdsgange.

## 2. Min løsning — automatisér det gentagelige, behold de faglige beslutninger

Jeg udviklede en Excel-baseret arbejdsflade med **14 felter**, herunder varenummer, kvantitet, ETD, ETA, POL, POD, PO-nummer, forwarding agent, Incoterms, containerstørrelse og fragtomkostninger.

**Før ordreoprettelsen:**
- Historiske data og faste logistikregler understøttede forslag til blandt andet ETA, forwarding agent, Incoterms, containerstørrelse og fragtomkostninger.
- Koordinatoren indtastede de nødvendige grundoplysninger og eventuelle særforhold såsom purpose, urgency date eller discount.
- Koordinatoren fordelte selv varelinjerne på PO'er og kontrollerede status.

**Under ordreoprettelsen:**
- VBA gennemløb de tildelte PO-grupper automatisk.
- Hver PO blev oprettet **én ad gangen i SAP**.
- Når SAP returnerede det endelige PO-nummer, blev det midlertidige nummer erstattet i Excel.

**Efter ordreoprettelsen:**
- Koordinatoren udsendte de nødvendige ordremails.

## 3. Det tekniske — flere værktøjer med forskellige roller

```mermaid
flowchart TD
    A["SAP Datasphere<br/>Historiske data"] --> B["R-kørsel via Azure<br/>Automatisk én gang dagligt"]
    B --> C["Datagrundlag til Excel"]
    L["Logistikafdelingens<br/>opslagsregler"] --> D["Power Query"]
    C --> D
    D --> E["Excel<br/>Dataopdatering ved åbning"]
    E --> F["14-felts ordreark<br/>Forslag og manuel kontrol"]
    F --> G["VBA<br/>Gruppering og sekventiel behandling"]
    G --> H["SAP<br/>Oprettelse af PO'er"]
    H --> I["Faktiske SAP-numre<br/>tilbage i Excel"]
    I --> J["Manuel udsendelse<br/>af ordremails"]
```

| Del | Rolle |
|---|---|
| **SAP Datasphere** | Kilde til bagvedliggende data |
| **R / Azure** | Automatiseret databehandling én gang dagligt |
| **Power Query** | Opdatering af datagrundlaget ved åbning af Excel-filen |
| **Excel** | Brugergrænseflade og koordinatorernes arbejdsredskab |
| **VBA** | Automatisk gennemløb af PO-grupper, oprettelse i SAP og tilbageskrivning af PO-numre |

**Rollefordeling:** Den løsning, jeg udviklede, omfattede især Excel-arbejdsfladen og automatiseringen, hvor data blev anvendt. Den eksisterende, dagligt opdaterede R/Azure/Datasphere-datakæde var en del af løsningsarkitekturen; dette dokument hævder ikke, at jeg egenhændigt udviklede hele denne infrastruktur.

## 4. Resultatet — fra flere timer til omkring én

I det tilbagevendende arbejdsflow, jeg arbejdede med, blev tidsforbruget reduceret **fra flere timer til cirka én time**. En arbejdsopgave, som tidligere krævede mange manuelle trin, kunne i højere grad gennemføres ved at forberede og kontrollere input og derefter lade VBA oprette PO-grupperne.

Det var en praktisk løsning, som udførte sit formål og var forholdsvis brugervenlig. Den blev dog **ikke fuldt færdigudviklet**, og effekten er baseret på mine erfaringer fra arbejdet — ikke på en offentlig, reproducerbar benchmark.

## 5. Hvad jeg ville forbedre i version 2

Jeg ønskede at gøre løsningen mere dynamisk og mindske de manuelle vurderinger yderligere, blandt andet ved at validere, om en foreslået containerstørrelse faktisk passede til varernes fysiske omfang.

Her stødte jeg på en vigtig begrænsning: **UoM og faktiske varedimensioner var ikke tilstrækkeligt korrekt registreret i masterdata**. Det ville kræve en større indsats uden for mit ansvarsområde at rydde op i datagrundlaget.

Derfor blev containerstørrelse **foreslået, men ikke sikkert valideret**. En mere moden version skulle først forbedre datakvaliteten og derefter automatisere mere af den vurdering.

**Min vigtigste læring:** En god automatisering handler ikke kun om kode. Den kræver forståelse for processen, pålidelige data, tydelige ansvarsgrænser og løsninger, der er til at bruge i praksis.

---

### Hvad viser casen om min profil?

**Forretningsforståelse:** Jeg omsatte en konkret administrativ udfordring til et værktøj, der passede ind i koordinatorernes arbejdsgang.

**Dataforståelse:** Jeg udnyttede eksisterende datakilder og opslagsregler, men respekterede begrænsningerne i masterdata.

**Teknisk eksekvering:** Jeg anvendte Excel, Power Query og VBA til at understøtte et workflow, hvor PO'er blev oprettet i SAP.

**Ejerskab:** Jeg arbejdede selvstændigt med udvikling, fejlfinding og løbende forbedringer.

### Fortæl casen på cirka ét minut

> Jeg oplevede en tilbagevendende opgave med oprettelse af indkøbsordrer, som tog flere timer og involverede en del manuelt arbejde. Derfor udviklede jeg en Excel-løsning med 14 felter, hvor historiske data og logistikregler hjalp med at foreslå de oplysninger, der normalt skulle slås op. Koordinatorerne bestemte selv, hvilke varelinjer der skulle samles på samme ordre, og tjekkede status, inden de startede processen. Derefter tog VBA over og oprettede ordrerne én ad gangen i SAP og skrev de rigtige SAP-numre tilbage i Excel. Det reducerede arbejdstiden til omkring én time. Jeg ville gerne have automatiseret mere, særligt omkring containerstørrelser, men det krævede bedre masterdata. Projektet lærte mig, hvor vigtigt det er at kombinere procesforståelse, datakvalitet og tekniske løsninger.

*Beskrivelsen er skrevet ud fra min egen erindring. Den indeholder ingen interne virksomhedsdata, original kildekode eller SAP-integrationsdetaljer. Den særskilte GitHub-demo er lavet med fiktive data og er endnu ikke testkørt i desktop Excel.*
