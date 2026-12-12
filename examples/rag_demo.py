"""Run from the repository root with python -m examples.rag_demo."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

from services.rag_service import LocalRAGService


def run(rag, query, include_global):
    # A matching document in another session should never appear in the results.
    rag.add_document("other", "other.txt", "导数\n例题，其他班级的材料。", "text")
    rag.add_global_document("concepts.txt", "导数\n定义，导数是函数增量与自变量增量之比的极限。", "text")
    rag.add_document("demo", "lesson.txt", "导数\n例题，求曲线 y = x² 在 x = 2 处的切线。", "text")
    rag.add_global_document("integrals.txt", "定积分\n性质，交换积分上下限会改变符号。", "text")

    hits = rag.search("demo", query, top_k=3, include_global=include_global,
                      query_hints={"desired_chunk_types": ["case"]})
    print("mode:", "hybrid" if rag.metadata else "lexical")
    for hit in hits:
        print(f"{hit['score']:.4f}  {hit['scope']:7}  {hit['source_name']}  {hit['chunk_type']}")
        print("  " + hit["text"].replace("\n", " | "))
    if not hits:
        print("没有命中。词法模式下可试试用空格分隔关键词。")


def main():
    parser = argparse.ArgumentParser(description="对比高数备课中的会话资料与全局资料")
    parser.add_argument("--query", default="导数 例题")
    parser.add_argument("--session-only", action="store_true", help="排除全局资料")
    parser.add_argument("--hybrid", action="store_true", help="使用临时 FAISS 索引，首次可能下载模型")
    args = parser.parse_args()
    if args.hybrid:
        with TemporaryDirectory() as temp:
            run(LocalRAGService(Path(temp)), args.query, not args.session_only)
    else:
        run(LocalRAGService(None), args.query, not args.session_only)


if __name__ == "__main__":
    main()
