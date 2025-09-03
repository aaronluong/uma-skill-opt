import threading
import tkinter as tk
from tkinter import ttk, messagebox
import time
from openocr import OpenOCR
from mss import mss
import tkinter as tk
import numpy as np
from rapidfuzz import process, fuzz

from mss import mss
import numpy as np
import openpyxl
import os
import sys
import psutil
import pywinctl as pwc
if getattr(sys, 'frozen', False):
    basePath = sys._MEIPASS
    os.chdir(basePath)
else:
    basePath = os.path.dirname(os.path.abspath(__file__))

pathify = lambda p: os.path.join(basePath,p)
def grab_window(window):
    # window.box is (left, top, width, height)
    left, top, width, height = window.box
    # print(left,top,width,height)
    with mss() as sct:
        monitor = {'left': left, 'top': top, 'width': width, 'height': height}
        sct_img = sct.grab(monitor)
        return np.array(sct_img)
# ---------- helpers you can put near the top of your GUI file ----------
gradeToIndex = {"S-A": 0, "B-C": 1, "D-F": 2, "G": 3}
def find_window_by_process_name(proc_name):
    # 1) find the PID for your executable
    for proc in psutil.process_iter(['pid','name']):
        if proc_name.lower() in proc.info['name'].lower():
            pid = proc.info['pid']
            break
    else:
        return None

    # 2) get all top‑level windows owned by that PID
    wins = [val for val in pwc.getAllWindows() if val.getPID() == pid]
    if len(wins) == 0:
        return None
    return wins[0] 
def buildAffinitiesFromDropdowns(gradeSelections):
    """
    gradeSelections is the dict from _collectSelections().
    Returns a dict like {'Front':idx, 'Pace':idx, ..., 'Dirt':idx}
    where idx ∈ {0,1,2,3} maps to the column to use in the LUT.
    """
    # Style row
    style = gradeSelections["Style"]
    # Distance row
    dist = gradeSelections["Distance"]
    # Surface row
    surface = gradeSelections["Surface"]

    return {
        "Front":  gradeToIndex[style["Front"]],
        "Pace":   gradeToIndex[style["Pace"]],
        "Late":   gradeToIndex[style["Late"]],
        "End":    gradeToIndex[style["End"]],

        "Sprint": gradeToIndex[dist["Sprint"]],
        "Mile":   gradeToIndex[dist["Mile"]],
        "Medium": gradeToIndex[dist["Medium"]],
        "Long":   gradeToIndex[dist["Long"]],

        "Turf":   gradeToIndex[surface["Turf"]],
        "Dirt":   gradeToIndex[surface["Dirt"]],
    }

def loadLutFromWorkbook(workbookPath, affinitiesIdx):
    """
    Replicates your LUT build but uses the current GUI-driven affinities.
    Expects a workbook structured like your 'sheet.xlsx'.
    """
    
    ws = openpyxl.open(workbookPath)
    lut = {}
    for sheetName in ['Green','Blue','Yellow','Gold','Red','Inherited Unique Skill']:
        sheet = ws[sheetName]
        for row in sheet.iter_rows():
            name, base, val1, val2, val3, val4, lookup, *_ = [cell.value for cell in row]
            if name is None or name == 'None':
                continue
            # Choose among val1..val4 by affinities index for the "lookup" key
            if lookup in affinitiesIdx and (val1 is not None and not isinstance(val1, str)):
                idx = affinitiesIdx[lookup]  # 0..3
                lut[name] = [val1, val2, val3, val4][idx]
            else:
                lut[name] = base
    return lut

def buildMutualDicts(lut,gold):
    mutuallyExclusive = [(val,val.replace('◎','○')) for val in lut.keys() if '◎' in val]
    mutualDict = {}
    for val1, val2 in mutuallyExclusive:
        mutualDict[val1] = val2
    mutualDict.update(gold)
    
    return mutuallyExclusive, mutualDict

def normalizeToCircle(name):
    # If OCR yields a '◎' variant, normalize back to '○' for processing
    return name.replace('◎', '○')

def extrapolateStarVariants(costs, mutuallyExclusive):
    """
    Given a costs dict (mostly '○' keys from scan), add '◎' entries using ratios:
      - 'Straightaways' or 'Corners': ◎ = ○ * (270/130)
      - else: ◎ = ○ * (200/90)
    Also ensure the '○' value is an int at the end.
    """
    enhanced = dict(costs)
    for star, circle in mutuallyExclusive:
        # circle is the '○' key
        circleCost = enhanced.get(circle)
        if circleCost is None or '◎' not in star:
            continue
        if ('Straightaways' in star) or ('Corners' in star):
            enhanced[star] = int(round(circleCost * (270/130)))
            enhanced[circle] = int(round(circleCost))  # normalize
        else:
            enhanced[star] = int(round(circleCost * (200/90)))
            enhanced[circle] = int(round(circleCost))
    return enhanced

def parseNearbyNumbers(tokens, startIdx, endIdx):
    # Extract first integer between token indices [startIdx, endIdx)
    nums = [int(t) for t in tokens[startIdx:endIdx] if t.isnumeric()]
    return nums[0] if nums else None








class App(tk.Tk):
    def __init__(self,win):
        super().__init__()
        self.title("Scanner + DPSolve")
        self.geometry("760x560")
        self.minsize(720, 520)
        self.attributes("-topmost", True)

        # --- shared state ---
        self.stopEvent = None
        self.scanThread = None
        self.isRunning = False
        self.win=win
        self.engine = OpenOCR(backend='onnx', device='cpu')

        self.gradeOptions = ["S-A", "B-C", "D-F", "G"]

        # row specs
        self.surfaceItems = ["Turf", "Dirt"]
        self.styleItems = ["Front", "Pace", "Late", "End"]
        self.distanceItems = ["Sprint", "Mile", "Medium", "Long"]

        # StringVars for all dropdowns (organized by group)
        self.surfaceVars = {k: tk.StringVar(value=self.gradeOptions[0]) for k in self.surfaceItems}
        self.styleVars = {k: tk.StringVar(value=self.gradeOptions[0]) for k in self.styleItems}
        self.distanceVars = {k: tk.StringVar(value=self.gradeOptions[0]) for k in self.distanceItems}

        self.pointBudgetVar = tk.StringVar(value="0")  # validated as int

        # --- build UI ---
        self._buildDropdownRows()
        self._buildControls()
        self._buildResults()

    # ---------------- UI builders ----------------
    def _buildDropdownRows(self):
        wrapper = ttk.Frame(self, padding=12)
        wrapper.pack(fill="x")

        self._rowOfDropdowns(wrapper, "Surface", self.surfaceItems, self.surfaceVars)
        ttk.Separator(wrapper, orient="horizontal").pack(fill="x", pady=8)
        self._rowOfDropdowns(wrapper, "Distance", self.distanceItems, self.distanceVars)
        ttk.Separator(wrapper, orient="horizontal").pack(fill="x", pady=8)
        self._rowOfDropdowns(wrapper, "Style", self.styleItems, self.styleVars)

    def _rowOfDropdowns(self, parent, labelText, labels, varDict):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)

        title = ttk.Label(row, text=labelText, width=10, anchor="w")
        title.grid(row=0, column=0, padx=(0, 10))

        for col, key in enumerate(labels, start=1):
            cell = ttk.Frame(row)
            cell.grid(row=0, column=col, padx=6, sticky="w")

            ttk.Label(cell, text=key, width=8).pack(side="left")
            dd = ttk.OptionMenu(cell, varDict[key], varDict[key].get(), *self.gradeOptions)
            dd.configure(width=5)
            dd.pack(side="left")

        # stretch
        row.grid_columnconfigure(len(labels) + 1, weight=1)

    def _buildControls(self):
        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="x")

        # Budget label + entry with validation
        ttk.Label(frm, text="Point Budget:").pack(side="left")

        vcmd = (self.register(self._validateInt), "%P")  # %P = proposed value
        budgetEntry = ttk.Entry(frm, textvariable=self.pointBudgetVar, validate="key", validatecommand=vcmd, width=10)
        budgetEntry.pack(side="left", padx=(6, 16))

        # Buttons
        self.activateBtn = ttk.Button(frm, text="Activate", command=self._onActivate)
        self.activateBtn.pack(side="left", padx=(0, 8))

        self.resetBtn = ttk.Button(frm, text="Reset", command=self._onReset)
        self.resetBtn.pack(side="left")

    def _buildResults(self):
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill="both", expand=True)

        # Left: list of text boxes populated during scan
        left = ttk.Frame(outer)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))

        ttk.Label(left, text="Scan Output").pack(anchor="w")
        self.resultsCanvas = tk.Canvas(left, highlightthickness=1, highlightbackground="#ccc")
        self.resultsCanvas.pack(fill="both", expand=True, pady=(4, 0))

        self.resultsScroll = ttk.Scrollbar(left, orient="vertical", command=self.resultsCanvas.yview)
        self.resultsScroll.place(in_=self.resultsCanvas, relx=1.0, rely=0, relheight=1.0, anchor="ne")
        self.resultsCanvas.configure(yscrollcommand=self.resultsScroll.set)

        self.resultsInner = ttk.Frame(self.resultsCanvas)
        self.resultsWindow = self.resultsCanvas.create_window((0, 0), window=self.resultsInner, anchor="nw")
        self.resultsInner.bind("<Configure>", lambda e: self._syncCanvasScroll())

        # store entry widgets
        self.resultEntries = []

        # Right: solver result display
        right = ttk.Frame(outer, width=280)
        right.pack(side="right", fill="y")
        ttk.Label(right, text="dpSolve Result").pack(anchor="w")

        self.solveText = tk.Text(right, height=10, wrap="word")
        self.solveText.pack(fill="both", expand=True, pady=(4, 0))
        self.solveText.configure(state="disabled")

    def _syncCanvasScroll(self):
        self.resultsCanvas.configure(scrollregion=self.resultsCanvas.bbox("all"))
        # Make inner frame width match canvas width for nice full-width entries
        canvasWidth = self.resultsCanvas.winfo_width()
        self.resultsCanvas.itemconfig(self.resultsWindow, width=canvasWidth)

    # --------------- validation ---------------
    def _validateInt(self, proposed):
        if proposed == "" or proposed == "-" or proposed == "+":  # allow typing start
            return True
        try:
            int(proposed)
            return True
        except ValueError:
            self.bell()
            return False

    # --------------- button handlers ---------------
    def _onActivate(self):
        if self.isRunning:
            # Stop
            self._stopScan()
            self._runSolve()
            return

        # Start
        try:
            _ = int(self.pointBudgetVar.get())
        except ValueError:
            messagebox.showerror("Invalid Budget", "Point budget must be an integer.")
            return

        self._clearResults()
        gradeSelections = self._collectSelections()
            # 1) Affinities from GUI
        self.affinitiesIdx = buildAffinitiesFromDropdowns(gradeSelections)

        # 2) Build LUT from workbook using these affinities
        #    If your workbook lives elsewhere, adjust path or expose a textbox.
        self.lut = loadLutFromWorkbook(pathify("sheet.xlsx"), self.affinitiesIdx)
        self.gold = {line.split(',')[0]:line.split(',')[-1] for line in open(pathify('gold.csv')).readlines()}
        self.isRunning = True
        self.activateBtn.configure(text="Stop")

        self.stopEvent = threading.Event()
        self.scanThread = threading.Thread(
            target=self._scanWrapper,
            args=(self.stopEvent,),
            daemon=True
        )
        self.scanThread.start()

    def _onReset(self):
        if self.isRunning:
            self._stopScan()
        # Reset dropdowns and budget
        for var in list(self.surfaceVars.values()) + list(self.styleVars.values()) + list(self.distanceVars.values()):
            var.set(self.gradeOptions[0])
        self.pointBudgetVar.set("0")
        self._clearResults()
        self._setSolveText("")

    # --------------- scan & solve orchestration ---------------
    def _scanWrapper(self, stopEvent):
        # Your scan() should call self._enqueueScanValue("some text") periodically
        try:
            self.scan(stopEvent)
        except Exception as e:
            # surface exceptions to UI thread
            self.after(0, lambda: messagebox.showerror("Scan Error", str(e)))
            self.after(0, self._stopScan)

    def _stopScan(self):
        if not self.isRunning:
            return
        if self.stopEvent:
            self.stopEvent.set()
        if self.scanThread and self.scanThread.is_alive():
            self.scanThread.join(timeout=0.2)
        self.isRunning = False
        self.activateBtn.configure(text="Activate")

    def _runSolve(self):
        try:
            budget = int(self.pointBudgetVar.get())
            result = self.dpSolve(budget)
            self._setSolveText("" if result is None else str(result))
        except Exception as e:
            self._setSolveText(f"dpSolve raised an error:\n{e}")

    # --------------- helpers ---------------
    def _collectSelections(self):
        return {
            "Surface":  {k: v.get() for k, v in self.surfaceVars.items()},
            "Style":    {k: v.get() for k, v in self.styleVars.items()},
            "Distance": {k: v.get() for k, v in self.distanceVars.items()},
        }

    def _enqueueScanValue(self, text):
        # Called from scan thread; marshal to UI thread
        self.after(0, lambda: self._appendResultEntry(text))

    def _appendResultEntry(self, text):
        entry = ttk.Entry(self.resultsInner)
        entry.insert(0, text)
        entry.config(state="readonly")
        entry.pack(fill="x", padx=6, pady=3)
        self.resultEntries.append(entry)
        self._syncCanvasScroll()

    def _clearResults(self):
        for e in self.resultEntries:
            e.destroy()
        self.resultEntries.clear()
        self._syncCanvasScroll()

    def _setSolveText(self, content):
        self.solveText.configure(state="normal")
        self.solveText.delete("1.0", "end")
        if content:
            self.solveText.insert("end", content)
        self.solveText.configure(state="disabled")


    def dpSolve(self, pointBudget):
        """
        Orchestrates:
        - Build affinities from dropdowns (S-A/B-C/D-F/G -> 0..3)
        - Load LUT with those indices
        - Re-scan once to build {name: (value, cost)} (or use cached results if you enabled that)
        - Build mutually exclusive maps and extrapolate ◎ from ○
        - Run dpSolve2 and return a human-readable summary
        """
        
        # 4) Mutual exclusions and ◎ extrapolation
        mutuallyExclusive, mutualDict = buildMutualDicts(self.lut,self.gold)

        # Costs dict from scan results (○ keys)
        costs = {normalizeToCircle(k): v[1] for k, v in self.matches.items() if v[1] is not None}
        # Extrapolate ◎ costs from ○
        costs = extrapolateStarVariants(costs, mutuallyExclusive)

        options = [val for val in costs.keys() if val not in mutualDict.values()]
        print(costs,options)

        # 6) Run your dpSolve2
        from collections import defaultdict
        n = len(options)
        m = np.zeros((n+1, pointBudget+1))
        solutions = defaultdict(list)

        for i in range(1, n+1):
            option = options[i-1]
            option2 = mutualDict[option] if option in mutualDict else None
            for j in range(1, pointBudget+1):
                solutions[(i, j)] = solutions[(i-1, j)]
                a = m[i-1, j]
                cost = costs.get(option, 10**9)  # large if missing
                b = m[i-1, j-cost] + self.lut[option] if cost <= j else 0
                if option2 is not None:
                    cost2 = costs.get(option2, 10**9)
                    c = m[i-1, j-cost2] + self.lut[option2] if cost2 <= j else 0
                else:
                    c = 0
                best = max(a, b, c)
                m[i, j] = best
                if best == b:
                    solutions[(i, j)] = solutions[(i-1, j-cost)] + [option]
                elif best == c:
                    solutions[(i, j)] = solutions[(i-1, j-cost2)] + [option2]

        # 7) Extract best
        maxVal = m.max()
        loc = np.where(m == maxVal)
        ii, jj = int(loc[0][0]), int(loc[1][0])
        chosen = solutions[(ii, jj)]

        # Pretty summary
        totalCost = sum(costs[o] for o in chosen)
        lines = [f"Best Value: {int(maxVal)} (Budget {pointBudget}, Spent {totalCost})", ""]
        for o in chosen:
            lines.append(f"- {o}: value {self.lut[o]}, cost {costs[o]}")
        return "\n".join(lines)
    
    def fuzzyMatchTranscriptions(self,result, searchSpace,
                                topMatchesPerToken: int = 10):
        """
        result: list of substring tokens (e.g. ["Trainee", "Event", "Seeking", "Uniquenes"])
        searchSpace: dict mapping correct keys (strings) to their values
        topMatchesPerToken: how many fuzzy matches to pull per token
        minTokenScore: minimum per‐token fuzz.ratio score to consider
        minFinalScore: minimum fuzz.token_set_ratio score on the full query
        Returns the value for the best‐matching key, or None if no match passes thresholds.
        """
        if not result:
            return None, None

        dictKeys = list(searchSpace.keys())
        results = []
        # 1) Fuzzy‐match each token individually
        for idx,token in enumerate(result):
            matches = process.extract(
                token,
                dictKeys,
                scorer=fuzz.ratio,
                limit=topMatchesPerToken
            )
            best = max(matches,key = lambda m: m[1])
            if best[1] > 80:
                results.append((searchSpace[best[0]], best[0],idx))
        return results

    def scan(self,stopEvent):
        """
        Runs until stopEvent is set. Uses OpenOCR + mss to capture,
        fuzzy match tokens against keys from the LUT (you'll pass the LUT in dpSolve step),
        and emits a dict of {skillName: (value, cost)}.
        This function just renders incremental findings; final solve happens after Stop.
        """
        # Use your existing global objects/utilities if you already created them elsewhere.
        # Expect the caller to set up any global 'engine = OpenOCR()' etc.
        sct = mss()

        def cvt(im):  # BGRA -> RGB
            return im[:, :, [2, 1, 0]]

        # We'll keep a rolling snapshot of best-known results to show progress
        self.matches = {}

        while not stopEvent.is_set():
            try:
                im = grab_window(self.win)
                arr = cvt(im)
                # crop (your example blanked the RHS; adjust as needed)
                arr[:, arr.shape[1]//2:] = 0

                # OCR
                transcription = self.engine(img_numpy=arr)
                tokens = [val['transcription'] for val in transcription[0][0]]

                matches = self.fuzzyMatchTranscriptions(tokens,self.lut)
                # print(matches)
                for i,(value,name,idx) in enumerate(matches):
                    upperBound = matches[i+1][-1] if i < len(matches)-2 else None
                    q = [int(val) for val in tokens[idx:upperBound] if val.isnumeric()]
                    cost = q[0] if len(q) > 0 else None
                    if name not in self.matches:
                        self.matches[name] = (value,cost)
                

                # Show a brief preview line in the results pane
                
                        self._enqueueScanValue(name)

                time.sleep(0.5)
            except:
                time.sleep(.2)

        # When we exit, nothing else to do here; dpSolve handles final aggregation.

if __name__ == "__main__":
    print('Looking for uma musume exe')
    while win is None:
        win = find_window_by_process_name('umamusume')
        time.sleep(1)
    print('found uma musume')
    app = App(win)
    app.mainloop()
