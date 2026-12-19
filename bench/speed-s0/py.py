# S0: the same edits from Python, which talks to one worker process.
import json
import os
import shutil
import sys
import tempfile
import time

from attentionform_astra import Astra

fixtures, name = sys.argv[1], sys.argv[2]
source = os.path.join(fixtures, name + ".docx")
targets = json.load(open(os.path.join(fixtures, name + ".json"), encoding="utf-8"))["targets"]
runs = int(os.environ.get("RUNS", "7"))
work = os.path.realpath(tempfile.mkdtemp(prefix="s0-py-"))


def fresh(number):
    path = os.path.join(work, "doc%d.docx" % number)
    shutil.copyfile(source, path)
    return path


def row(case, samples):
    ordered = sorted(samples)
    line = "\t".join(["python", name, case, "%.0f" % ordered[len(ordered) // 2], "%.0f" % ordered[0], "%.0f" % ordered[-1], str(len(ordered)), ""])
    print(line, flush=True)
    if os.environ.get("S0_OUT"):
        with open(os.environ["S0_OUT"], "a", encoding="utf-8") as out:
            out.write(line + "\n")


def timed(work_):
    start = time.perf_counter()
    work_()
    return (time.perf_counter() - start) * 1000


def replace(target):
    return {"action": "replace", "target": target, "text": "changed words"}


def spread(count):
    return [replace(targets[i * len(targets) // count]) for i in range(count)]


cold = []
for i in range(runs):
    path = fresh(i)

    def start_and_open():
        with Astra(roots=[work]) as astra:
            astra.open(path)

    cold.append(timed(start_and_open))
row("cold worker: start, open, stop", cold)

with Astra(roots=[work]) as astra:
    number = [100]

    def open_fresh():
        number[0] += 1
        return astra.open(fresh(number[0]))

    def measure(case, work_, count=runs, prepare=None):
        samples = []
        for i in range(count + 1):
            doc = open_fresh()
            if prepare:
                prepare(doc)
            ms = timed(lambda: work_(doc))
            doc.close()
            if i:
                samples.append(ms)
        row(case, samples)

    measure("warm open, second document", lambda doc: astra.open(fresh(9999)).close())
    one = [replace(targets[len(targets) // 2])]
    measure("one replace (small reply)", lambda doc: doc.batch(one))
    measure("100 replaces", lambda doc: doc.batch(spread(100)))
    measure("500 replaces", lambda doc: doc.batch(spread(500)), min(runs, 5))
    measure("read 20 rows (small reply)", lambda doc: doc.call("inspect_document", limit=20))
    measure("read 200 rows, standard (larger reply)", lambda doc: doc.call("inspect_document", fidelity="standard", limit=200))
    measure("read the whole document (inspect(), all windows)", lambda doc: doc.inspect(), min(runs, 3))
    measure("save after one replace", lambda doc: doc.save(os.path.join(work, "out%d.docx" % number[0])), prepare=lambda doc: doc.batch(one))
