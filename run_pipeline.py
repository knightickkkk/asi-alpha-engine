"""Launch the existing ASI engine with the original QIP research CLI as a priority producer."""
import argparse
from contextlib import closing
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
import time
from urllib.parse import urlsplit

import alpha_engine_host as host

QIP_REV = "ebebaba2cd7d8eae108b6712a59a28b5a0f1f9d0"


class PriorityTransport:
    """QIP's HTTP interface. Simulation POSTs go through the shared durable queue."""
    restored = True

    def __init__(self, login, stop):
        self.session = host.BrainSession(login)
        self.stop = stop

    def enqueue(self, payload):
        from alpha_research.brain_api import Response
        settings = payload["settings"]
        if (payload["type"], settings["region"], settings["delay"], settings.get("maxTrade")) != (
                "REGULAR", "ASI", 1, "ON"):
            raise ValueError("Unexpected payload for the ASI D1 Power Pool lane")
        key = host.fingerprint(payload)
        row = dict(key=key, payload=payload, state="Ready", lane="qip", family="QIP Power Pool",
                   track="Power Pool", specialist="ASI", catalog_verified=True, verdict="Unchecked",
                   fields=[], experiment=key, idea_id=key, parent="", changes="QIP candidate",
                   why="Upstream ASI Power Pool research plan", use_case="QIP Power Pool",
                   hypothesis=payload["regular"], updated=datetime.now(timezone.utc).isoformat())
        with closing(sqlite3.connect(host.OUT / "runs_v7.sqlite3", timeout=60)) as db:
            # A replay of the same payload rejoins the existing simulation.
            with db:
                db.execute("CREATE TABLE IF NOT EXISTS qip_retryable_locations(location TEXT PRIMARY KEY)")
                failed=db.execute("""SELECT 1 FROM runs JOIN qip_retryable_locations
                    ON location=json_extract(record,'$.location') WHERE key=?""",(key,)).fetchone()
                if failed:
                    # Upstream permits one retry after a definitive, retryable BRAIN failure.
                    key=key+"-qip-retry"
                    row.update(key=key,experiment=key)
                db.execute("INSERT OR IGNORE INTO runs VALUES (?,?)", (key, json.dumps(row)))
                db.execute("INSERT OR IGNORE INTO qip_requests VALUES (?)", (key,))
            print(f"QIP priority request {key[:10]}", flush=True)
            while not self.stop.is_set():
                raw, = db.execute("SELECT record FROM runs WHERE key=?", (key,)).fetchone()
                current = json.loads(raw)
                if current.get("location"):
                    return Response(201, {"location":current["location"], **current.get("launch_headers", {})})
                if current["state"] in ("Rejected", "Checked", "Review queued"):
                    return Response(400, {}, json.dumps({"detail":current.get("note","Rejected at launch")}).encode())
                if current["state"]=="Launch unconfirmed" and time.time()-datetime.fromisoformat(current["updated"]).timestamp()>120:
                    raise ConnectionError(f"Unconfirmed BRAIN launch {key[:10]}; inspect activity before replay")
                self.stop.wait(0.5)
        raise InterruptedError("Pipeline stopping")

    def request(self, method, url, body, headers):
        from alpha_research.brain_api import Response
        if self.stop.is_set():
            raise InterruptedError("Pipeline stopping")
        target = urlsplit(url)
        if (target.scheme, target.netloc) != ("https","api.worldquantbrain.com"):
            raise ValueError("Unexpected QIP API destination")
        if method=="POST" and target.path=="/simulations":
            return self.enqueue(json.loads(body))
        if method=="PATCH" and re.fullmatch(r"/alphas/[a-zA-Z0-9]+",target.path):
            data=json.loads(body)
            if set(data)!={"regular"} or set(data["regular"])!={"description"}:
                raise ValueError("Expected an alpha description")
        elif method=="DELETE" and re.fullmatch(r"/simulations/[A-Za-z0-9_-]+",target.path):
            with closing(sqlite3.connect(host.OUT/"runs_v7.sqlite3",timeout=60)) as db:
                owned=db.execute("""SELECT 1 FROM runs JOIN qip_requests USING(key)
                    WHERE json_extract(record,'$.location')=? AND json_extract(record,'$.lane')='qip'""",
                    (target.path,)).fetchone()
            if not owned: raise ValueError("Cancellation requires a QIP-owned simulation")
        elif method!="GET":
            raise ValueError(f"Unsupported QIP operation: {method} {target.path}")
        try:
            reply=self.session.request(method,url,data=body,headers=headers,timeout=60,allow_redirects=False)
        except host.requests.RequestException as exc:
            raise ConnectionError(f"BRAIN transport failed: {type(exc).__name__}") from exc
        if method=="DELETE" and (200<=reply.status_code<300 or reply.status_code==404):
            with closing(sqlite3.connect(host.OUT/"runs_v7.sqlite3",timeout=60)) as db, db:
                db.execute("""UPDATE runs SET record=json_set(record,'$.state','Rejected','$.note','Cancelled by QIP')
                    WHERE json_extract(record,'$.location')=? AND json_extract(record,'$.state')='Simulating'""",
                    (target.path,))
        return Response(reply.status_code,{k.lower():v for k,v in reply.headers.items()},reply.content)


def run_qip(qip, login, stop):
    from alpha_research import brain_api, cli
    from alpha_research.research import load_plan, load_theme

    config_dir=qip/"config"
    plan=config_dir/"research_plan.pp_asi.yaml"
    transport=PriorityTransport(login,stop)
    def interrupted_sleep(seconds):
        if stop.wait(seconds):
            raise InterruptedError("Pipeline stopping")

    class SharedSession(brain_api.BrainSession):
        def authenticate(self):
            # The underlying ASI session handles real login/renewal, including phone approval.
            self.authenticated=True

        def expires_in(self):
            # The host owns refresh. QIP need not stop in advance of an interactive challenge.
            return None

    session=SharedSession(transport,"","",sleep=interrupted_sleep)
    # This replaces only CLI dependency injection; RealBrainClient and ResearchRun are upstream.
    cli._brain_session=lambda config: session

    class ResultClient(brain_api.RealBrainClient):
        def poll(self, sim_id):
            result=super().poll(sim_id)
            if result.get("retryable") and result.get("status")=="failed":
                with closing(sqlite3.connect(host.OUT/"runs_v7.sqlite3",timeout=60)) as db, db:
                    db.execute("CREATE TABLE IF NOT EXISTS qip_retryable_locations(location TEXT PRIMARY KEY)")
                    db.execute("INSERT OR IGNORE INTO qip_retryable_locations VALUES (?)",("/simulations/"+sim_id,))
            return result

    cli.RealBrainClient=ResultClient
    args=["research","--plan",str(plan),"--data-dir",str(host.OUT/"qip_memory"),
          "--per-round","8","--rounds","10","--max-simulations","80","--no-caffeinate"]
    for flag,name in [("config","thresholds"),("agents","agents"),("playbook","repair_playbook"),
                      ("fastexpr","fastexpr"),("generator-config","generator"),("brain-config","brain")]:
        args.extend(["--"+flag,str(config_dir/(name+".yaml"))])
    while not stop.is_set():
        try:
            theme=load_theme(plan)
            if theme.days_left() is not None and theme.days_left()<0:
                print(f"QIP theme ended {theme.ends}. Regular lane continues.",flush=True)
                return
            arms=load_plan(plan)
            catalog=arms[0].catalog
            if not catalog.exists():
                fields={}
                for dataset in dict.fromkeys(arm.dataset for arm in arms):
                    part=brain_api.list_datafields(session,region="ASI",universe="MINVOL1M",delay=1,dataset=dataset)
                    if not part: print(f"QIP catalog: no accessible fields for {dataset}",flush=True)
                    fields.update((f["id"],f) for f in part)
                if not fields: raise ValueError("BRAIN returned no fields for the upstream plan")
                catalog.parent.mkdir(parents=True,exist_ok=True)
                tmp=catalog.with_suffix(".tmp")
                tmp.write_text(json.dumps(list(fields.values())),encoding="utf-8")
                tmp.replace(catalog)
            print("QIP starting original ASI Power Pool research round series",flush=True)
            code=cli.main(args)
            if code: print(f"QIP exited with code {code}; retrying in 60 seconds.",flush=True)
            stop.wait(60 if code else 5)
        except Exception as exc:
            if stop.is_set(): return
            print(f"QIP paused: {type(exc).__name__}: {exc}. Retry in 60s.",flush=True)
            stop.wait(60)


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--home",type=Path,default=Path.home()/"Downloads")
    parser.add_argument("--qip",type=Path,default=Path.home()/"Downloads"/("QIP-"+QIP_REV)/"alpha_research")
    parser.add_argument("--parallel",type=int,default=24)
    args=parser.parse_args()
    if args.parallel<1: parser.error("parallel must be positive")
    qip=args.qip.resolve()
    if not (qip/"src/alpha_research/cli.py").is_file(): parser.error("Install QIP with setup.ps1 first")
    sys.path.insert(0,str(qip/"src"))
    from alpha_research import cli   # surface missing dependencies before login
    host.ROOT=args.home.resolve()
    host.CONFIG=host.ROOT/"alpha_v5_config.json"
    host.OUT=host.ROOT/"results_asi_v7"
    cfg=json.loads(host.CONFIG.read_text(encoding="utf-8"))
    for provider in ("openrouter","gemini","groq"):
        key=host.credential(provider)
        if not key: parser.error("Missing existing credential: "+provider)
        os.environ[provider.upper()+"_API_KEY"]=key
    cfg["regions"]=["ASI"]
    host.OUT.mkdir(exist_ok=True)
    with closing(sqlite3.connect(host.OUT/"worker_v4.lock.sqlite3",timeout=0)) as lock:
        try: lock.execute("BEGIN EXCLUSIVE")
        except sqlite3.OperationalError: sys.exit("Stop your existing v7 runner before starting the combined runner.")
        print("ASI regular + original QIP | shared login | QIP priority",flush=True)
        host.run(cfg,args.parallel,lambda login,stop:run_qip(qip,login,stop))

if __name__=="__main__":
    main()
