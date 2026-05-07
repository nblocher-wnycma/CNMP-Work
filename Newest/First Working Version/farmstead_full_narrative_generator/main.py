import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SECTIONS = [
    "Basic Info",
    "Barnyard",
    "Clean Stormwater",
    "Livestock Manure Storage",
    "Pasture",
    "Animal Mortalities",
    "Fuel / Petroleum",
    "Air Quality",
    "Driveways",
    "Feed Storage",
]

SECTION_SYSTEM_NAMES = {
    "Barnyard": "Livestock Heavy Use Area Runoff Management System",
    "Clean Stormwater": "Clean Stormwater Management System",
    "Livestock Manure Storage": "Waste Storage & Transfer System",
    "Pasture": "Prescribed Rotational Grazing System",
    "Animal Mortalities": "Animal Mortality Management",
    "Fuel / Petroleum": "Petroleum Storage",
    "Air Quality": "Air Quality",
    "Driveways": "Driveways",
    "Feed Storage": "Feed Storage",
}

BASIC_SHORT_FIELDS = [
    ("Farm Name", ""),
    ("Owner / Contact", ""),
    ("Address", ""),
    ("Town", ""),
    ("County", ""),
    ("State", "New York"),
    ("Operation Type", "beef cattle operation"),
    ("Watershed", ""),
    ("Basin", "Lake Ontario Basin"),
    ("Nearby Location / Reference", ""),
    ("Main Watercourse / Drainage", ""),
    ("Drainage / Topography Note", ""),
    ("Managed Acres", ""),
    ("Evaluation Date", ""),
    ("Attendees", ""),
    ("Housing / Animal Access", ""),
    ("Feed Program", ""),
    ("Manure Handling", ""),
    ("Application Timing", ""),
    ("Pasture Manure Note", ""),
]

# Each non-basic section gets short input boxes, then generated editable narratives.
SECTION_FACT_FIELDS = {
    "Barnyard": [
        ("Area name / field label", "barnyard / heavy use area"),
        ("Area size", ""),
        ("Current use", "primary livestock transit point and feeding area"),
        ("Existing surface condition", "muddy, denuded, compacted, and lacking vegetative cover"),
        ("Animal traffic / feeding details", ""),
        ("Manure / bedding / TMP issue", ""),
        ("Runoff or water quality concern", "clean water is commingling with manure, resulting in sediment and nutrient-laden runoff"),
        ("Soil / drainage note", ""),
        ("Soil test / nutrient note", ""),
        ("Planned BMP", "covered heavy use area and restricted-use area"),
        ("Planned BMP dimensions", ""),
        ("Restricted / reseeded area", ""),
        ("Clean water handling", "gutters and underground outlets will convey clean water away from the production area"),
        ("Operational improvement", "manure can be scraped from the concrete area into the proposed manure storage"),
        ("Designer / agency", ""),
        ("Additional planned notes", ""),
    ],
    "Clean Stormwater": [
        ("Roof / clean water source", "barn roof runoff"),
        ("Existing outlet / discharge location", ""),
        ("Area receiving clean water", ""),
        ("Current concern", "clean stormwater enters the livestock use area and becomes contaminated"),
        ("Working gutters / downspouts note", ""),
        ("Planned BMP", "roof runoff structure and underground outlet"),
        ("Planned outlet route", ""),
        ("Outlet daylight / discharge location", "stable, vegetated outlet location"),
        ("Length / size", ""),
        ("O&M note", "continue to operate and maintain gutters and downspouts in proper working condition"),
        ("Additional planned notes", ""),
    ],
    "Livestock Manure Storage": [
        ("Current manure storage practice", "temporary manure piles"),
        ("Permanent storage present?", "no permanent manure storage facility is currently present on-site"),
        ("Barn cleanout frequency", ""),
        ("Bedding type", ""),
        ("Spreader / handling equipment", ""),
        ("Application / export note", ""),
        ("Observed manure concern", "manure-laden leachate was observed near the piles"),
        ("Nearby water / sensitive area", ""),
        ("Clean water contact note", "clean water from the farmstead encounters the manure piles"),
        ("Human waste separation note", "human sanitary waste is handled by a separate septic system"),
        ("Planned storage BMP", "covered dry stack manure storage"),
        ("PE / design note", "under the supervision of a Professional Engineer licensed in New York State"),
        ("AWM storage duration", "six (6) months"),
        ("AWM required capacity", ""),
        ("Storage dimensions", ""),
        ("Wall / stack height", ""),
        ("Emptying method", "bucketing manure into the spreader"),
        ("Roof / cover note", ""),
        ("Gutter / outlet / subsurface drain note", "gutters should be installed and attached to an underground outlet to divert clean water away from possible contamination sites; a subsurface drain may also be required"),
        ("Additional planned notes", ""),
    ],
    "Pasture": [
        ("Pasture acres / fields", ""),
        ("Current grazing system", "continuous, year-round grazing pressure"),
        ("Problem area", ""),
        ("Existing pasture condition", "denuded, compacted, and lacking protective forage cover"),
        ("Resource concern", "exposed areas serve as a source of sediment and nutrient transport during precipitation events"),
        ("Water / stream / lane issue", ""),
        ("Planned BMP", "prescribed grazing plan"),
        ("Paddocks / divisions", ""),
        ("Water tanks", ""),
        ("Laneway / access plan", ""),
        ("Fence / gates / pipeline", ""),
        ("Management goal", "reduce the duration and intensity of livestock pressure in any one area and allow vegetation to recover"),
        ("Additional planned notes", ""),
    ],
    "Animal Mortalities": [
        ("Current mortality method", "burial"),
        ("Burial depth / timeframe", "at least 6 feet deep within 72 hours"),
        ("Mortality site location", ""),
        ("Distance from watercourse", ""),
        ("Typical mortality rate", ""),
        ("Regulation note", "the farm follows New York State regulation"),
        ("Resource concern observed", "no significant resource concern was observed"),
        ("Planned / O&M action", "continue to maintain the burial site and surrounding area to minimize potential impacts to soil and water resources"),
    ],
    "Fuel / Petroleum": [
        ("Current petroleum storage", "no petroleum storage on farm"),
        ("Storage condition / concern", "no resource concern was observed regarding petroleum storage"),
        ("Planned / O&M action", "if petroleum storage is added in the future, follow applicable DEC tank guidance and all local and state requirements"),
        ("Additional notes", ""),
    ],
    "Air Quality": [
        ("Manure type / storage", "solid manure with no liquid storage"),
        ("Odor condition", "odor is minimal"),
        ("Dust condition", "dust is kept under control"),
        ("Ammonia / methane note", "there are no significant amounts of ammonia or methane"),
        ("Current concern", "no current air quality concerns are present"),
        ("Planned / O&M action", "follow the right rates and right placement of manure in the fields, and be mindful of nearby residents during windy conditions"),
        ("Additional notes", ""),
    ],
    "Driveways": [
        ("Current driveway condition", "driveways are generally maintained"),
        ("Observed issue", "some manure was observed on the driveways from moving manure"),
        ("Resource concern", "manure on traffic areas can be tracked or moved by runoff if not cleaned up"),
        ("Planned / O&M action", "ensure driveways remain in good working order, add gravel as needed, and clean up manure from driveways"),
        ("Additional notes", ""),
    ],
    "Feed Storage": [
        ("Current feed storage", "hay is fed to livestock and no corn silage is stored on the farm"),
        ("Storage location / method", ""),
        ("Observed concern", "no resource concerns for feed storage were observed"),
        ("Planned / O&M action", "continue operation and maintenance"),
        ("Additional notes", ""),
    ],
}

DEFAULT_TEXTS = {
    "Animal Inventory": "Example:\n11 Mature Cows (Beef)\n1 Bull\n15 Calves",
    "Introduction Narrative": "",
    "Overview Narrative": "",
    "Animal Housing and Feed Management Narrative": "",
    "Manure Management and Application Narrative": "",
}

class ScrollableFrame(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas_window = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfig(self.canvas_window, width=e.width))
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Farmstead Evaluation Generator - Full Narrative Builder")
        self.geometry("1260x850")
        self.data_widgets = {}
        self.create_ui()

    def create_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        ttk.Button(top, text="Save Farm Input File", command=self.save_json).pack(side="left", padx=4)
        ttk.Button(top, text="Open Farm Input File", command=self.load_json).pack(side="left", padx=4)
        ttk.Button(top, text="Generate / Refresh ALL Narratives", command=self.refresh_all_narratives).pack(side="left", padx=4)
        ttk.Button(top, text="Generate Word Document", command=self.generate_docx).pack(side="left", padx=4)
        ttk.Label(top, text="Type short facts in each section, generate narratives, then edit anything needed.").pack(side="left", padx=12)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)
        for idx, section in enumerate(SECTIONS, start=1):
            tab = ScrollableFrame(self.notebook)
            self.notebook.add(tab, text=f"{idx}. {section}")
            if section == "Basic Info":
                self.build_basic_info(tab.inner, section)
            else:
                self.build_section_tab(tab.inner, section)

    def add_entry(self, parent, label, default=""):
        frame = ttk.Frame(parent)
        frame.pack(fill="x", pady=3, padx=(0, 8))
        ttk.Label(frame, text=label, width=34).pack(side="left")
        entry = ttk.Entry(frame)
        entry.pack(side="left", fill="x", expand=True)
        entry.insert(0, default)
        return entry

    def add_text(self, parent, label, height=5, default=""):
        ttk.Label(parent, text=label, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(10, 2))
        text = tk.Text(parent, height=height, wrap="word", undo=True)
        text.pack(fill="x", expand=False, padx=(0, 8))
        text.insert("1.0", default)
        return text

    def build_basic_info(self, parent, section):
        ttk.Label(parent, text="Basic Info", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(4, 8))
        ttk.Label(parent, text="Only type short farm-specific facts here. The program writes the front-page narratives for you.").pack(anchor="w", pady=(0, 8))
        self.data_widgets[section] = {}

        quick = ttk.LabelFrame(parent, text="Short inputs used to write the front page narrative", padding=8)
        quick.pack(fill="x", padx=(0, 8), pady=(0, 8))
        for field, default in BASIC_SHORT_FIELDS:
            w = self.add_entry(quick, field, default)
            self.data_widgets[section][field] = w

        inv = self.add_text(quick, "Animal Inventory - one line per animal group", height=5, default=DEFAULT_TEXTS["Animal Inventory"])
        self.data_widgets[section]["Animal Inventory"] = inv

        help_text = (
            "Examples for short inputs:\n"
            "Nearby Location / Reference: approximately 12 miles north of Lockport and 6 miles south of Lake Ontario\n"
            "Main Watercourse / Drainage: East Branch of 12-Mile Creek flows through the property\n"
            "Drainage / Topography Note: minimal surface drainage due to local topography\n"
            "Housing / Animal Access: cattle have continuous access to a 19.2-acre pasture (A1, B1, C1, D1), which encompasses the main barn\n"
            "Feed Program: hay is provided in the covered main barn during winter and inclement weather, with a 4-5 bale feeder wagon placed in pasture when cattle are outside\n"
            "Manure Handling: manure and bedding from the barn are managed through uncovered temporary manure piles located east of the main barn\n"
            "Application Timing: land application occurs from spring through fall when weather and field conditions are suitable\n"
            "Pasture Manure Note: within the pasture area, manure is deposited naturally by the herd year-round"
        )
        self.add_text(parent, "Input examples", height=8, default=help_text)

        generated = ttk.LabelFrame(parent, text="Generated front page narratives - editable before creating Word document", padding=8)
        generated.pack(fill="x", padx=(0, 8), pady=(8, 8))
        ttk.Button(generated, text="Generate / Refresh Front Page Narratives", command=self.refresh_front_page_narratives).pack(anchor="w", pady=(0, 6))
        for field in [
            "Introduction Narrative",
            "Overview Narrative",
            "Animal Housing and Feed Management Narrative",
            "Manure Management and Application Narrative",
        ]:
            h = 6 if field in ["Introduction Narrative", "Overview Narrative"] else 5
            w = self.add_text(generated, field, height=h, default=DEFAULT_TEXTS.get(field, ""))
            self.data_widgets[section][field] = w

    def build_section_tab(self, parent, section):
        ttk.Label(parent, text=section, font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(4, 8))
        ttk.Label(parent, text="Enter short facts. Then generate this section's Existing Conditions and Planned Actions narratives.").pack(anchor="w", pady=(0,8))
        self.data_widgets[section] = {}

        facts = ttk.LabelFrame(parent, text="Short inputs for this section", padding=8)
        facts.pack(fill="x", padx=(0, 8), pady=(0, 8))
        for field, default in SECTION_FACT_FIELDS.get(section, []):
            w = self.add_entry(facts, field, default)
            self.data_widgets[section][field] = w

        ttk.Button(parent, text=f"Generate / Refresh {section} Narratives", command=lambda s=section: self.refresh_section_narratives(s, show_msg=True)).pack(anchor="w", padx=(0,8), pady=(4, 2))

        generated = ttk.LabelFrame(parent, text="Generated narratives - editable", padding=8)
        generated.pack(fill="x", padx=(0, 8), pady=(8, 8))
        ex = self.add_text(generated, "Existing Conditions narrative", height=11)
        self.data_widgets[section]["Existing Conditions narrative"] = ex
        pl = self.add_text(generated, "Planned Actions narrative", height=11)
        self.data_widgets[section]["Planned Actions narrative"] = pl
        st = self.add_text(generated, "NRCS Standards and Units Used", height=8, default="Standard | Item # | Description | Units\n")
        self.data_widgets[section]["NRCS Standards and Units Used"] = st

    def get_widget_value(self, section, field):
        widget = self.data_widgets.get(section, {}).get(field)
        if widget is None:
            return ""
        if isinstance(widget, tk.Text):
            return widget.get("1.0", "end").strip()
        return widget.get().strip()

    def set_widget_value(self, section, field, value):
        widget = self.data_widgets.get(section, {}).get(field)
        if widget is None:
            return
        if isinstance(widget, tk.Text):
            widget.delete("1.0", "end")
            widget.insert("1.0", value or "")
        else:
            widget.delete(0, "end")
            widget.insert(0, value or "")

    def get_all_data(self):
        data = {}
        for section, widgets in self.data_widgets.items():
            data[section] = {}
            for key, widget in widgets.items():
                if isinstance(widget, tk.Text):
                    data[section][key] = widget.get("1.0", "end").strip()
                else:
                    data[section][key] = widget.get().strip()
        return data

    def set_all_data(self, data):
        for section, fields in data.items():
            if section not in self.data_widgets:
                continue
            for key, value in fields.items():
                self.set_widget_value(section, key, value)

    def clean(self, value):
        return (value or "").strip()

    def sentence(self, value, default=""):
        value = self.clean(value)
        return value if value else default

    def maybe_sentence(self, txt):
        txt = self.clean(txt)
        if not txt:
            return ""
        if txt[-1] not in ".!?":
            txt += "."
        return txt

    def join_sentences(self, parts):
        return " ".join([self.maybe_sentence(p) for p in parts if self.clean(p)]).strip()

    def bullet_inventory(self, raw):
        lines = []
        for line in raw.splitlines():
            line = line.strip().strip("•-")
            if line and not line.lower().startswith("example"):
                lines.append(f"• {line}")
        return "\n".join(lines)

    def refresh_all_narratives(self):
        self.refresh_front_page_narratives(show_msg=False)
        for sec in SECTIONS[1:]:
            self.refresh_section_narratives(sec, show_msg=False)
        messagebox.showinfo("Narratives refreshed", "All front-page and section narratives were generated from the short inputs. Review/edit them before creating the Word document.")

    def refresh_front_page_narratives(self, show_msg=True):
        b = {field: self.get_widget_value("Basic Info", field) for field, _ in BASIC_SHORT_FIELDS}
        b["Animal Inventory"] = self.get_widget_value("Basic Info", "Animal Inventory")

        farm = self.sentence(b.get("Farm Name"), "[Farm Name]")
        operation = self.sentence(b.get("Operation Type"), "livestock operation")
        address = self.sentence(b.get("Address"), "[address]")
        town = self.sentence(b.get("Town"), "[town]")
        county = self.sentence(b.get("County"), "[county]")
        state = self.sentence(b.get("State"), "New York")
        watershed = self.sentence(b.get("Watershed"), "[watershed]")
        basin = self.sentence(b.get("Basin"), "[basin]")
        acres = self.sentence(b.get("Managed Acres"), "[managed acres]")
        nearby = self.clean(b.get("Nearby Location / Reference"))
        watercourse = self.clean(b.get("Main Watercourse / Drainage"))
        drainage = self.clean(b.get("Drainage / Topography Note"))
        housing = self.sentence(b.get("Housing / Animal Access"), "livestock housing and access areas should be described here")
        feed = self.sentence(b.get("Feed Program"), "the feeding program should be described here")
        manure = self.sentence(b.get("Manure Handling"), "manure and bedding management should be described here")
        timing = self.sentence(b.get("Application Timing"), "land application occurs when weather and field conditions are suitable")
        pasture_manure = self.sentence(b.get("Pasture Manure Note"), "manure deposited in pasture areas is managed through the grazing system")

        intro = (
            f"The following narrative addresses concentrated sources around the farmstead at {farm}. "
            "The objective was to look for concentrated sources of nutrients and agricultural wastes regarding any movement of these sources off the farmstead. "
            "Interviews with the farm owner, on-site evaluations, and evaluation of completed documents were used to gather information for this inventory. "
            "The narrative is supported by illustrations documenting the existing conditions and planned BMPs for the farmstead."
        )

        overview_parts = [
            f"{farm} is a privately owned {operation} located at {address}, in the Town of {town}, {county} County, {state}.",
            f"The facility is situated within the {watershed} Watershed of the {basin}.",
        ]
        if nearby:
            overview_parts.append(f"The property is {nearby}.")
        overview_parts.append(f"The managed land base consists of the main farmstead and {acres} acres of farmland.")
        if watercourse:
            overview_parts.append(f"{watercourse}.")
        if drainage:
            overview_parts.append(f"{drainage}.")
        inv = self.bullet_inventory(b.get("Animal Inventory", ""))
        if inv:
            overview_parts.append("The operation maintains an average year-round animal inventory of:\n" + inv)
        overview = " ".join(overview_parts)

        animal_housing = (
            f"{housing}. {feed}. "
            "The central goal of the farm’s Comprehensive Nutrient Management Plan (CNMP) is the sustainable management of all generated nutrients to meet field needs while actively protecting local soil, water, and air resources."
        )

        manure_management = f"{manure}. {timing}.\n{pasture_manure}."

        self.set_widget_value("Basic Info", "Introduction Narrative", intro)
        self.set_widget_value("Basic Info", "Overview Narrative", overview)
        self.set_widget_value("Basic Info", "Animal Housing and Feed Management Narrative", animal_housing)
        self.set_widget_value("Basic Info", "Manure Management and Application Narrative", manure_management)
        if show_msg:
            messagebox.showinfo("Narratives refreshed", "The front page narratives were generated from the short Basic Info inputs. Review/edit them before creating the Word document.")

    def f(self, sec, key):
        return self.get_widget_value(sec, key)

    def refresh_section_narratives(self, section, show_msg=True):
        existing, planned = self.build_narratives_for_section(section)
        self.set_widget_value(section, "Existing Conditions narrative", existing)
        self.set_widget_value(section, "Planned Actions narrative", planned)
        if show_msg:
            messagebox.showinfo("Narratives refreshed", f"{section} narratives were generated. Review/edit them before creating the Word document.")

    def build_narratives_for_section(self, s):
        g = lambda k: self.f(s, k)
        if s == "Barnyard":
            area = self.sentence(g("Area name / field label"), "barnyard")
            size = g("Area size")
            current = g("Current use")
            condition = g("Existing surface condition")
            traffic = g("Animal traffic / feeding details")
            manure = g("Manure / bedding / TMP issue")
            runoff = g("Runoff or water quality concern")
            soil = g("Soil / drainage note")
            nutrient = g("Soil test / nutrient note")
            existing = self.join_sentences([
                f"A {size} section of the existing farmstead identified as {area} is used as {current}" if size else f"The area identified as {area} is used as {current}",
                f"This area is currently {condition}, resulting in a high-traffic livestock area with limited ability to filter runoff",
                traffic,
                manure,
                runoff,
                nutrient,
                soil,
                "Stabilizing this area is necessary to reduce soil compaction, manure accumulation, and the potential movement of sediment and nutrients from the production area."
            ])
            bmp = g("Planned BMP")
            dims = g("Planned BMP dimensions")
            restricted = g("Restricted / reseeded area")
            cleanwater = g("Clean water handling")
            op = g("Operational improvement")
            designer = g("Designer / agency")
            add = g("Additional planned notes")
            planned = self.join_sentences([
                f"To address the resource concerns, it is recommended that {bmp} be installed" + (f" with approximate dimensions of {dims}" if dims else ""),
                f"{designer} has initiated or provided design information for this planned BMP" if designer else "",
                cleanwater,
                op,
                f"{restricted} Following stabilization, livestock access should be limited to the intended use of the area so vegetative cover can be maintained" if restricted else "",
                "The planned BMPs will reduce hoof pressure on degraded areas, separate clean stormwater from manure-contaminated areas, improve manure handling, and reduce sediment and nutrient-laden runoff.",
                add,
            ])
            return existing, planned

        if s == "Clean Stormwater":
            source = g("Roof / clean water source")
            outlet = g("Existing outlet / discharge location")
            receiving = g("Area receiving clean water")
            concern = g("Current concern")
            working = g("Working gutters / downspouts note")
            existing = self.join_sentences([
                f"The existing {source} currently discharges {outlet}" if outlet else f"The existing {source} was evaluated as part of the farmstead assessment",
                f"Clean water currently enters or flows toward {receiving}" if receiving else "",
                concern,
                "This creates a resource concern because clean stormwater can become manure-contaminated before leaving the production area.",
                working,
            ])
            bmp = g("Planned BMP")
            route = g("Planned outlet route")
            daylight = g("Outlet daylight / discharge location")
            length = g("Length / size")
            om = g("O&M note")
            add = g("Additional planned notes")
            planned = self.join_sentences([
                f"It is recommended to install a {bmp} to collect and convey clean roof runoff away from manure handling and livestock use areas",
                f"The planned outlet will route water {route}" if route else "",
                f"The system should daylight at {daylight} to ensure clean rainwater remains separated from manure and stabilized before discharge",
                f"Approximate size/length: {length}" if length else "",
                om,
                add,
            ])
            return existing, planned

        if s == "Livestock Manure Storage":
            current = g("Current manure storage practice")
            permanent = g("Permanent storage present?")
            cleanout = g("Barn cleanout frequency")
            bedding = g("Bedding type")
            spreader = g("Spreader / handling equipment")
            application = g("Application / export note")
            concern = g("Observed manure concern")
            sensitive = g("Nearby water / sensitive area")
            cleanwater = g("Clean water contact note")
            human = g("Human waste separation note")
            existing = self.join_sentences([
                f"Manure is currently managed through {current}",
                permanent,
                f"The barn is cleaned out {cleanout}" if cleanout else "",
                f"Bedding used in the barn consists of {bedding}" if bedding else "",
                f"Manure is handled with {spreader}" if spreader else "",
                application,
                concern,
                f"This concern is increased due to the proximity to {sensitive}" if sensitive else "",
                "Consequently, there is a risk for off-site transport of nutrients, pathogens, and manure-laden runoff from the production area into sensitive soil or water resources.",
                cleanwater,
                human,
            ])
            bmp = g("Planned storage BMP")
            pe = g("PE / design note")
            duration = g("AWM storage duration")
            cap = g("AWM required capacity")
            dims = g("Storage dimensions")
            wall = g("Wall / stack height")
            empty = g("Emptying method")
            roof = g("Roof / cover note")
            gutter = g("Gutter / outlet / subsurface drain note")
            add = g("Additional planned notes")
            planned = self.join_sentences([
                f"To reduce these resource concerns, it is suggested that a {bmp} be constructed at the farmstead {pe}",
                "This practice will eliminate the need for uncontrolled temporary manure piles and allow manure to be stored in a controlled manner that is more protective of water quality.",
                "The site should be evaluated by a qualified individual to determine whether soils are suitable for storage, including consideration of permeability, stability, foundation conditions, seepage, water table, and bedrock.",
                f"The NRCS Animal Waste Management (AWM) program should be used to size the structure for {duration} of storage" + (f", with an estimated required capacity of {cap}" if cap else ""),
                f"A possible configuration of this storage would be {dims}" if dims else "",
                f"The planned storage includes {wall}" if wall else "",
                f"The storage will be emptied by {empty}" if empty else "",
                roof,
                gutter,
                add,
            ])
            return existing, planned

        if s == "Pasture":
            acres = g("Pasture acres / fields")
            system = g("Current grazing system")
            problem = g("Problem area")
            condition = g("Existing pasture condition")
            concern = g("Resource concern")
            water = g("Water / stream / lane issue")
            existing = self.join_sentences([
                f"The pasture system consists of {acres}" if acres else "The pasture system was evaluated as part of the farmstead assessment",
                f"The area is subject to {system}",
                f"{problem} is persistently impacted by livestock use" if problem else "",
                f"The existing condition is {condition}",
                concern,
                water,
                "Without adequate rest and vegetative recovery, these areas are vulnerable to continued compaction, erosion, and nutrient transport."
            ])
            bmp = g("Planned BMP")
            paddocks = g("Paddocks / divisions")
            tanks = g("Water tanks")
            lane = g("Laneway / access plan")
            fence = g("Fence / gates / pipeline")
            goal = g("Management goal")
            add = g("Additional planned notes")
            planned = self.join_sentences([
                f"To address the existing resource concerns associated with pasture use, it is recommended that the operation adopt a {bmp}",
                goal,
                f"The pasture layout should include {paddocks}" if paddocks else "",
                f"Watering facilities should include {tanks}" if tanks else "",
                f"Livestock access should be managed with {lane}" if lane else "",
                f"Supporting infrastructure should include {fence}" if fence else "",
                "This system will improve livestock distribution, reduce concentrated traffic, and support establishment and maintenance of vegetative cover.",
                add,
            ])
            return existing, planned

        if s == "Animal Mortalities":
            method = g("Current mortality method")
            depth = g("Burial depth / timeframe")
            location = g("Mortality site location")
            distance = g("Distance from watercourse")
            rate = g("Typical mortality rate")
            reg = g("Regulation note")
            concern = g("Resource concern observed")
            existing = self.join_sentences([
                f"The farm currently manages mortalities by {method}",
                f"Mortalities are handled {depth}" if depth else "",
                f"The chosen mortality site is {location}" if location else "",
                f"The mortality site is {distance} from the nearest watercourse" if distance else "",
                f"The typical mortality rate is {rate}" if rate else "",
                reg,
            ])
            action = g("Planned / O&M action")
            planned = self.join_sentences([
                f"The farm is currently following applicable New York State regulations regarding animal mortality disposal, and {concern}",
                action,
                "Continued operation and maintenance is recommended."
            ])
            return existing, planned

        if s == "Fuel / Petroleum":
            current = g("Current petroleum storage")
            condition = g("Storage condition / concern")
            add = g("Additional notes")
            existing = self.join_sentences([f"The farm currently has {current}", condition, add])
            action = g("Planned / O&M action")
            planned = self.join_sentences(["There are no current resource concerns regarding petroleum storage on the farmstead" if "no" in condition.lower() else condition, action])
            return existing, planned

        if s == "Air Quality":
            manure = g("Manure type / storage")
            odor = g("Odor condition")
            dust = g("Dust condition")
            amm = g("Ammonia / methane note")
            concern = g("Current concern")
            add = g("Additional notes")
            existing = self.join_sentences([manure, amm, odor, dust, concern, add])
            action = g("Planned / O&M action")
            planned = self.join_sentences([concern, action, "Follow all applicable DEC air regulations and monitor conditions as needed."])
            return existing, planned

        if s == "Driveways":
            condition = g("Current driveway condition")
            issue = g("Observed issue")
            concern = g("Resource concern")
            add = g("Additional notes")
            existing = self.join_sentences([f"It was observed that {condition}", issue, concern, add])
            action = g("Planned / O&M action")
            planned = self.join_sentences([action, "Continued operation and maintenance is recommended."])
            return existing, planned

        if s == "Feed Storage":
            current = g("Current feed storage")
            location = g("Storage location / method")
            concern = g("Observed concern")
            add = g("Additional notes")
            existing = self.join_sentences([current, location, concern, add])
            action = g("Planned / O&M action")
            planned = self.join_sentences([concern, action])
            return existing, planned

        return "", ""

    def save_json(self):
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("Farm input file", "*.json")])
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.get_all_data(), f, indent=2)
        messagebox.showinfo("Saved", f"Farm input file saved:\n{path}")

    def load_json(self):
        path = filedialog.askopenfilename(filetypes=[("Farm input file", "*.json"), ("All files", "*.*")])
        if not path:
            return
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        self.set_all_data(data)
        messagebox.showinfo("Opened", "Farm input file loaded.")

    def set_cell_shading(self, cell, fill):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), fill)
        tcPr.append(shd)

    def set_cell_text(self, cell, text, bold=False):
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(text)
        run.bold = bold
        if bold:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def add_paragraphs(self, container, text):
        text = (text or "").strip()
        if not text:
            container.add_paragraph("[No narrative entered.]")
            return
        for para in text.split("\n"):
            para = para.strip()
            if not para:
                continue
            if para.startswith("•"):
                p = container.add_paragraph(style=None)
                p.paragraph_format.left_indent = Inches(0.25)
                p.add_run(para[1:].strip())
            else:
                container.add_paragraph(para)

    def parse_standards(self, raw):
        rows = []
        for line in (raw or "").splitlines():
            line = line.strip()
            if not line or line.lower().startswith("standard |") or line.lower().startswith("standard|"):
                continue
            parts = [p.strip() for p in line.split("|")]
            while len(parts) < 4:
                parts.append("")
            rows.append(parts[:4])
        return rows

    def add_standards_block(self, doc, title, raw):
        rows = self.parse_standards(raw)
        if not rows:
            return
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(title)
        r.bold = True
        table = doc.add_table(rows=1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        self.set_cell_text(hdr[0], "NRCS Standard Used:", True)
        self.set_cell_text(hdr[1], "Item # In Plan", True)
        self.set_cell_shading(hdr[0], "D9EAF7")
        self.set_cell_shading(hdr[1], "D9EAF7")
        for standard, item, desc, units in rows:
            row = table.add_row().cells
            row[0].text = ""
            p0 = row[0].paragraphs[0]
            run = p0.add_run(standard)
            run.bold = True
            if desc:
                row[0].add_paragraph(desc)
            if units:
                row[0].add_paragraph(f"Units: {units}")
            row[1].text = item
            row[1].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        doc.add_paragraph("")

    def generate_docx(self):
        data = self.get_all_data()
        basic = data.get("Basic Info", {})
        # Auto-generate narratives if the boxes are blank.
        if not basic.get("Introduction Narrative", "").strip():
            self.refresh_front_page_narratives(show_msg=False)
            data = self.get_all_data()
            basic = data.get("Basic Info", {})
        for sec in SECTIONS[1:]:
            if not data.get(sec, {}).get("Existing Conditions narrative", "").strip() and not data.get(sec, {}).get("Planned Actions narrative", "").strip():
                self.refresh_section_narratives(sec, show_msg=False)
        data = self.get_all_data()
        basic = data.get("Basic Info", {})

        farm_name = basic.get("Farm Name", "Farmstead") or "Farmstead"
        safe_name = "".join(c for c in farm_name if c.isalnum() or c in (" ", "_", "-")).strip().replace(" ", "_")
        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            initialfile=f"{safe_name}_Farmstead_Evaluation.docx",
            filetypes=[("Word Document", "*.docx")]
        )
        if not path:
            return

        doc = Document()
        section = doc.sections[0]
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)
        doc.styles["Normal"].font.name = "Times New Roman"
        doc.styles["Normal"].font.size = Pt(11)

        header = section.header.paragraphs[0]
        header.text = "WNY Crop Management Association Cooperative"
        header.alignment = WD_ALIGN_PARAGRAPH.LEFT

        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title.add_run("Farmstead Evaluation-\nExisting Conditions and Planned Actions")
        run.bold = True
        run.font.size = Pt(16)
        title2 = doc.add_paragraph()
        title2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = title2.add_run(farm_name)
        r2.bold = True
        r2.font.size = Pt(14)

        front_page = [
            ("Introduction", basic.get("Introduction Narrative", "")),
            ("Overview", basic.get("Overview Narrative", "")),
            ("Animal Housing and Feed Management", basic.get("Animal Housing and Feed Management Narrative", "")),
            ("Manure Management and Application", basic.get("Manure Management and Application Narrative", "")),
        ]
        for heading, text in front_page:
            if text.strip():
                doc.add_heading(heading, level=2)
                self.add_paragraphs(doc, text)

        eval_date = basic.get("Evaluation Date", "")
        attendees = basic.get("Attendees", "")
        if eval_date or attendees:
            sentence = "A management evaluation was conducted"
            if eval_date:
                sentence += f" on {eval_date}"
            if attendees:
                sentence += f". Attendees included {attendees}"
            sentence += "."
            doc.add_paragraph(sentence)

        doc.add_heading(f"{farm_name} Farmstead Evaluation", level=1)

        # Output each requested section in the same basic two-column format as the filled example.
        for sec in SECTIONS[1:]:
            sec_data = data.get(sec, {})
            existing = sec_data.get("Existing Conditions narrative", "")
            planned = sec_data.get("Planned Actions narrative", "")
            standards = sec_data.get("NRCS Standards and Units Used", "")

            table = doc.add_table(rows=1, cols=2)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.style = "Table Grid"
            cells = table.rows[0].cells
            self.set_cell_text(cells[0], "Area Evaluated- Existing Condition", True)
            self.set_cell_text(cells[1], "Area Evaluated- Planned Action", True)
            self.set_cell_shading(cells[0], "D9EAF7")
            self.set_cell_shading(cells[1], "D9EAF7")
            row = table.add_row().cells
            row[0].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            row[1].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            self.add_paragraphs(row[0], f"{sec}\n{existing}" if existing else sec)
            self.add_paragraphs(row[1], f"{sec}\n{planned}" if planned else sec)
            doc.add_paragraph("")
            self.add_standards_block(doc, SECTION_SYSTEM_NAMES.get(sec, sec), standards)

        doc.save(path)
        messagebox.showinfo("Created", f"Word document created:\n{path}")

if __name__ == "__main__":
    App().mainloop()
