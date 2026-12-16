迭代层数据目录。

本文件不用手改：律师每提一条意见，skill 的 agent 会用
  python scripts/iteration.py record --json {...}
追加一行到 entries.jsonl。律师发送「迭代意见汇总」时，
  python scripts/iteration.py summary
生成报告。
