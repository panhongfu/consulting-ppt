import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "scripts" / "paopao_run.py"
sys.path.insert(0, str(ROOT / "scripts"))

spec = importlib.util.spec_from_file_location("paopao_run_for_tests", RUNNER)
assert spec and spec.loader
paopao_run = importlib.util.module_from_spec(spec)
spec.loader.exec_module(paopao_run)


class PromptPlanEvidenceTests(unittest.TestCase):
    def test_load_slide_story_backfills_page_evidence_from_analysis_report(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-slide-story-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (analysis_dir / "slide_story.json").write_text(
                json.dumps(
                    {
                        "slides": [
                            {
                                "slide": 4,
                                "role": "机会判断",
                                "title": "数据中心液冷带来新增需求，但当前市场仍小、价格敏感且以进口品牌为主导",
                                "brief": "给出一个克制的机会判断，而不是过度乐观的赛道叙事。",
                                "core_claim": "数据中心是值得跟踪的新机会，但目前规模有限、价格竞争激烈、技术门槛并不高。",
                            }
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                """## 四、本次 5 页页面建议

### 第 4 页：数据中心机会判断

角色：

- 这页不要把数据中心写成“爆发式机会”，而要写成“值得跟踪但尚不成熟的机会赛道”。

建议结论标题：

- 数据中心液冷带来新增需求，但当前市场仍小、价格敏感且由进口品牌主导

应包含的证据：

- DN150-DN700
- 测水场景可用 2000 系列
- 白名单以外资品牌为主，国产品牌开始进入
- 科隆两三千万级收入
- 市场规模讨论为两亿元级别，但需要注明未经严格验证
""",
                encoding="utf-8",
            )

            story = paopao_run.load_slide_story(task_dir)

            self.assertIn(4, story)
            self.assertEqual(
                story[4]["evidence"],
                [
                    "DN150-DN700",
                    "测水场景可用 2000 系列",
                    "白名单以外资品牌为主，国产品牌开始进入",
                    "科隆两三千万级收入",
                    "市场规模讨论为两亿元级别，但需要注明未经严格验证",
                ],
            )


if __name__ == "__main__":
    unittest.main()
