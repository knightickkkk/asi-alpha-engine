"""Run against the original QIP checkout. All BRAIN and LLM traffic in these tests is offline."""
import json
import os
import sqlite3
import sys
import tempfile
import threading
import time
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from unittest.mock import Mock, patch

from run_pipeline import PriorityTransport, QIP_REV, host
QIP=Path(os.environ.get("QIP_PATH",Path.home()/"Downloads"/("QIP-"+QIP_REV)/"alpha_research"))
sys.path.insert(0,str(QIP/"src"))
from alpha_research import brain_api, cli
from alpha_research.schemas import CandidateRecord


class SchedulerTest(unittest.TestCase):
    def test_plan_and_model_clients(self):
        cfg=QIP/"config"
        plan=cli.load_plan(cfg/"research_plan.pp_asi.yaml")
        self.assertTrue(all(a.settings.region=="ASI" and a.settings.delay==1 for a in plan))
        self.assertIsNotNone(cli.load_theme(cfg/"research_plan.pp_asi.yaml"))
        agents=cli.load_agents_config(cfg/"agents.yaml")
        cli.load_config(cfg/"thresholds.yaml").require_holdout()
        with patch.dict(os.environ,{k+"_API_KEY":"test-only" for k in ("GEMINI","GROQ","OPENROUTER")}):
            cli._llm_factory(cli.build_parser().parse_args(["research","--plan","test","--max-simulations","1"]),agents.used_models())

    def test_queue_feedback_and_restart(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(host,"OUT",Path(folder)):
            ledger=host.Ledger(host.OUT)
            self.addCleanup(ledger.db.close)
            ledger.save(dict(key="old",state="Ready"))
            bridge=PriorityTransport(None,threading.Event())
            session=brain_api.BrainSession(bridge,"","")
            config=brain_api.load_brain_config(QIP/"config"/"brain.yaml")
            client=brain_api.RealBrainClient(session,config)
            candidate=CandidateRecord("sample","rank(test_field)","ASI","MINVOL1M",1,4,
                "INDUSTRY",0.08,date(2014,1,1),date(2023,12,31),track="power_pool",max_trade="ON")
            with ThreadPoolExecutor(1) as pool:
                f=pool.submit(client.submit,candidate)
                try:
                    for _ in range(100):
                        if ledger.db.execute("SELECT count(*) FROM qip_requests").fetchone()[0]:break
                        time.sleep(0.02)
                    job=host.claim_work(ledger,"launch",set(),{},24)
                    self.assertEqual(job["lane"],"qip")
                    self.assertEqual(job["payload"],brain_api.simulation_payload(candidate,config))
                    remote=Mock(launch_headers={"x-ratelimit-remaining":"70"})
                    remote.start.side_effect=[host.LaunchLimited(15),"/simulations/q123"]
                    with self.assertRaises(host.LaunchLimited):host.simulate(remote,ledger,job,launch_only=True)
                    self.assertEqual(job["state"],"Ready")
                    host.simulate(remote,ledger,job,launch_only=True)
                    self.assertEqual(f.result(timeout=5),"q123")
                    self.assertEqual(client.submit(candidate),"q123")
                    self.assertEqual(host.claim_work(ledger,"launch",set(),{},24)["key"],"old")
                finally:
                    bridge.stop.set()
            bridge.stop.clear()
            def reply(method,url,**kwargs):
                path=brain_api.urllib.parse.urlsplit(url).path
                if path=="/simulations/q123": body={"status":"COMPLETE","alpha":"alpha123"}
                elif path=="/alphas/alpha123": body={"is":{"sharpe":1.8,"turnover":0.13,"fitness":0.9}}
                elif path.endswith("/check"): body={"is":{"checks":[{"name":"LOW_ASI_JPN_SHARPE","result":"PASS","value":1.1,"limit":1.0}]}}
                elif path.endswith("daily-pnl"):body={"schema":{"properties":[{"name":"date"},{"name":"pnl"}]},"records":[["2023-01-04",120.0]]}
                else:body={}
                return Mock(status_code=200,headers={},content=json.dumps(body).encode())
            bridge.session.request=reply
            raw=client.poll("q123")
            self.assertEqual(raw["status"],"complete")
            self.assertEqual(raw["sharpe"],1.8)
            self.assertTrue(raw["checks"]["LOW_ASI_JPN_SHARPE"])
            self.assertTrue(raw["daily_pnl"])
            with self.assertRaises(ValueError):bridge.request("POST",host.API+"/alphas/alpha123/submit",b"{}",{})
            ledger.db.close()

if __name__=="__main__": unittest.main()
