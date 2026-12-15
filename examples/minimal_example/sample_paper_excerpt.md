# Synthetic Research Excerpt (Demo Fixture Only)

**Title**: Adaptive Token Pruning for Efficient Long-Context Document Retrieval  
**Authors**: A. Researcher, B. Collaborator (Synthetic Demo Institute)  
**Target Talk**: 8-minute lab seminar, 5 slides, general ML audience.

## 1. Problem & Gap (p. 1, Sec. 1)
- Standard cross-encoder rerankers scale quadratically (`O(L^2)`) with document length `L`.
- At `L = 4096` tokens, baseline `DenseCross-4K` takes `142 ms/query` on a single GPU, exceeding real-time `50 ms` latency budgets.

## 2. Method (p. 2, Sec. 2)
- **Two-Stage Salience Gate (AT-Gate)**: Scores paragraph blocks with a lightweight linear projection (`0.8M` params) and retains only the top `35%` blocks before full cross-attention.
- **Budget-Aware Training**: Joint loss balances nDCG@10 ranking accuracy with FLOPs regularization.
- *Method Schematic*: Described in Section 2.1 (architecture diagram not an experimental plot).

## 3. Main Results (p. 3, Sec. 3, Table 1)
| Model | Latency (ms/query) | nDCG@10 (%) | Retained Tokens (%) |
|---|---:|---:|---:|
| DenseCross-4K (Baseline) | 142.0 | 74.8 | 100% |
| RandomDrop-35% | 54.1 | 66.2 | 35% |
| **AT-Gate-35% (Ours)** | **48.6** | **74.5** | **35%** |

- Achieves **2.92x speedup** (`142.0 ms -> 48.6 ms`) with only `-0.3` nDCG@10 difference (`74.8%` vs `74.5%`, within `± 0.4%` run-to-run SD across 3 seeds).

## 4. Limitations & Conclusion (p. 4, Sec. 4)
- **Limitation 1**: Evaluated only on English scientific abstracts (`L <= 4096`); multi-hop reasoning across disconnected tables remains untested.
- **Limitation 2**: Fixed `35%` keep ratio assumes sparse evidence; dense legal contracts degrade by `-2.1%` nDCG@10.
- **Takeaway**: Learned coarse-to-fine pruning meets `< 50 ms` latency budgets without sacrificing retrieval quality on sparse scientific texts.
