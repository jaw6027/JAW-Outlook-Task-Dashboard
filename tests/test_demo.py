import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from urllib.request import urlopen, Request

ROOT=Path(__file__).resolve().parents[1]

class DashboardSmokeTest(unittest.TestCase):
    def boot(self, folder, *extra):
        process=subprocess.Popen(
            [sys.executable,str(ROOT/"app.py"),"--port","0","--data",str(folder),*extra],
            cwd=ROOT,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,
        )
        url=process.stdout.readline().removeprefix("Dashboard: ").strip()
        self.assertTrue(url.startswith("http://127.0.0.1:"),url)
        return process,url

    @staticmethod
    def stop(process):
        process.terminate()
        process.communicate(timeout=5)

    @staticmethod
    def api(url,path,payload=None):
        request=Request(url.rstrip("/")+path,
                        data=None if payload is None else json.dumps(payload).encode(),
                        headers={"Content-Type":"application/json","Origin":url.rstrip("/")})
        with urlopen(request,timeout=3) as result:
            return json.load(result)

    def test_sample_status_survives_restart_and_external_plan_is_loaded(self):
        with tempfile.TemporaryDirectory() as workspace:
            root=Path(workspace)
            process,url=self.boot(root/"private-data")
            try:
                with urlopen(url,timeout=3) as response:
                    self.assertIn(b"Action plan",response.read())
                state=self.api(url,"/api/dashboard")
                plan=state["quarter_plan"]
                self.assertEqual(len(plan),3)
                self.assertEqual(state["tasks"],[])
                self.assertTrue(plan[1]["private"])
                self.assertEqual(self.api(url,"/api/action-status",{"action":"DEMO-1","status":"Complete"})["DEMO-1"],"Complete")
            finally:
                self.stop(process)
            separate=root/"external.private.json"
            replacement=[{**plan[0],"owner":"Sample operator","step":"Updated example"}]
            separate.write_text(json.dumps(replacement),encoding="utf-8")
            process,url=self.boot(root/"private-data","--plan",str(separate),"--plan-owner","Sample operator")
            try:
                state=self.api(url,"/api/dashboard")
                self.assertEqual(state["plan_owner"],"Sample operator")
                self.assertEqual(state["quarter_plan"],replacement)
                self.assertEqual(state["meta"]["action_status"]["DEMO-1"],"Complete")
            finally:
                self.stop(process)

if __name__=="__main__":
    unittest.main()
