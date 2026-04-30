# -*- coding: utf-8 -*-
"""
Google / Microsoft DS & AI Engineer Interview Prep Generator
Generates DOCX and PDF for Sahil Shrivastava  -  Mid/Senior Data Scientist & AI Engineer roles.
Targeted at Google and Microsoft interview loops.
5 Sections: DSA (DS/AI context)  -  ML Algorithm Coding  -  SQL for DS  -  Stats & Probability  -  ML System Design
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY

# ?????????????????????????????????????????????????????????????
# DATA  -  39 questions across 5 sections
# ?????????????????????????????????????????????????????????????

SECTIONS = [
    # ??????????????????????????????????????????????????????????
    {
        "title": "Section 1  -  Data Structures & Algorithms (DS/AI Context)",
        "subtitle": "Classic DSA problems framed through a Data Science / AI lens  -  as asked at Google & Microsoft",
        "questions": [
            {
                "q": "Sliding Window Feature Extraction  -  Given a stream of sensor readings, find the maximum value in every window of size k (Max Sliding Window). Used in time-series feature engineering.",
                "leetcode": "https://leetcode.com/problems/sliding-window-maximum/",
                "difficulty": "Hard",
                "pattern": "Monotonic Deque",
                "why": "Google/Microsoft DS roles require efficient streaming feature computation. Monotonic deque achieves O(n) vs. O(nk) naive  -  critical for real-time ML pipelines.",
                "key_points": [
                    "Use a deque storing indices; maintain decreasing order of values (monotonic deque).",
                    "For each new element: pop from back while deque[-1] value <= current; pop from front if index out of window.",
                    "O(n) time  -  each element pushed/popped at most once. O(k) space.",
                    "DS context: computing rolling max/min/mean features for time-series; replace deque logic for min or sum variants.",
                    "Extension: rolling statistics (mean, std) use prefix sums or Welford's online algorithm.",
                ],
                "code": (
                    "from collections import deque\n"
                    "def maxSlidingWindow(nums, k):\n"
                    "    dq, res = deque(), []\n"
                    "    for i, n in enumerate(nums):\n"
                    "        while dq and nums[dq[-1]] <= n:\n"
                    "            dq.pop()\n"
                    "        dq.append(i)\n"
                    "        if dq[0] < i - k + 1:\n"
                    "            dq.popleft()\n"
                    "        if i >= k - 1:\n"
                    "            res.append(nums[dq[0]])\n"
                    "    return res"
                ),
            },
            {
                "q": "Top-K Frequent Items for Recommendation Ranking  -  Given a list of user interaction events, return the K most frequently interacted items. Core to candidate generation in recommendation systems.",
                "leetcode": "https://leetcode.com/problems/top-k-frequent-elements/",
                "difficulty": "Medium",
                "pattern": "Heap / Bucket Sort",
                "why": "Google Search and Microsoft Bing both use top-K ranking as a sub-routine in candidate generation. Tests heap usage and O(n) bucket sort alternative.",
                "key_points": [
                    "Bucket sort O(n): freq array of size n+1; bucket[freq].append(item); scan from high to low.",
                    "Heap O(n log k): Counter.most_common(k) internally uses nlargest with heapq.",
                    "Min-heap of size k: push (count, item); if heap exceeds k, pop smallest.",
                    "DS context: item popularity ranking, trending search queries, anomaly detection (rare items).",
                    "Extension: Top-K with decay (time-weighted frequency)  -  multiply count by exp(-? * age).",
                ],
                "code": (
                    "from collections import Counter\n"
                    "def topKFrequent(nums, k):\n"
                    "    freq = [[] for _ in range(len(nums) + 1)]\n"
                    "    for num, cnt in Counter(nums).items():\n"
                    "        freq[cnt].append(num)\n"
                    "    res = []\n"
                    "    for i in range(len(freq) - 1, 0, -1):\n"
                    "        res.extend(freq[i])\n"
                    "        if len(res) >= k:\n"
                    "            return res[:k]\n"
                    "    return res"
                ),
            },
            {
                "q": "Graph BFS/DFS for Knowledge Graph Entity Resolution  -  In a knowledge graph represented as an adjacency list, find all entities reachable from a given entity within N hops. Used in Google Knowledge Graph / Microsoft Cortana.",
                "leetcode": "https://leetcode.com/problems/all-paths-from-source-to-target/",
                "difficulty": "Medium",
                "pattern": "BFS / DFS on Graph",
                "why": "Knowledge graph traversal is a foundational operation in Google's and Microsoft's AI products. Tests graph traversal with depth constraints.",
                "key_points": [
                    "BFS: use deque with (node, depth) tuples; stop expanding when depth == N.",
                    "DFS: recursive with depth counter; mark visited to avoid cycles in general graphs.",
                    "Collect all nodes at depth <= N into a result set.",
                    "O(V + E) time per query; O(V) space for visited set.",
                    "Production context: limit hop count to 2-3 for latency; use graph databases (Neo4j) for multi-hop at scale.",
                ],
                "code": (
                    "from collections import deque\n"
                    "def entities_within_n_hops(graph, start, n):\n"
                    "    visited = {start}\n"
                    "    q = deque([(start, 0)])\n"
                    "    result = []\n"
                    "    while q:\n"
                    "        node, depth = q.popleft()\n"
                    "        result.append(node)\n"
                    "        if depth < n:\n"
                    "            for nb in graph.get(node, []):\n"
                    "                if nb not in visited:\n"
                    "                    visited.add(nb)\n"
                    "                    q.append((nb, depth + 1))\n"
                    "    return result"
                ),
            },
            {
                "q": "Trie for Autocomplete  -  Design and implement a Trie that supports insert, search, and startsWith operations. Used in Google Search autocomplete and Microsoft Bing suggestions.",
                "leetcode": "https://leetcode.com/problems/implement-trie-prefix-tree/",
                "difficulty": "Medium",
                "pattern": "Trie",
                "why": "Autocomplete is a defining feature of Google/Microsoft products. Tries give O(L) prefix lookup vs. O(N*L) linear scan  -  directly applicable to NLP preprocessing and prefix-based retrieval.",
                "key_points": [
                    "Each TrieNode holds a dict of children and an is_end flag.",
                    "Insert: traverse/create nodes char by char; mark last node as end.",
                    "Search: traverse; return True only if node exists AND is_end=True.",
                    "StartsWith: traverse; return True if all chars found (regardless of is_end).",
                    "Extension: rank suggestions by frequency  -  store count at each node; top-K with heap at query time.",
                ],
                "code": (
                    "class TrieNode:\n"
                    "    def __init__(self):\n"
                    "        self.children = {}\n"
                    "        self.is_end = False\n\n"
                    "class Trie:\n"
                    "    def __init__(self):\n"
                    "        self.root = TrieNode()\n"
                    "    def insert(self, word):\n"
                    "        node = self.root\n"
                    "        for c in word:\n"
                    "            node = node.children.setdefault(c, TrieNode())\n"
                    "        node.is_end = True\n"
                    "    def search(self, word):\n"
                    "        node = self.root\n"
                    "        for c in word:\n"
                    "            if c not in node.children: return False\n"
                    "            node = node.children[c]\n"
                    "        return node.is_end\n"
                    "    def startsWith(self, prefix):\n"
                    "        node = self.root\n"
                    "        for c in prefix:\n"
                    "            if c not in node.children: return False\n"
                    "            node = node.children[c]\n"
                    "        return True"
                ),
            },
            {
                "q": "Union-Find for Clustering / Connected Components  -  Implement Union-Find (Disjoint Set Union) with path compression and union by rank. Used to identify clusters in user-item graphs and entity deduplication.",
                "leetcode": "https://leetcode.com/problems/number-of-connected-components-in-an-undirected-graph/",
                "difficulty": "Medium",
                "pattern": "Union-Find (DSU)",
                "why": "Clustering and deduplication are core DS tasks. Union-Find achieves near-O(1) amortized per operation with path compression  -  critical for large-scale entity resolution at Google/Microsoft.",
                "key_points": [
                    "parent[i] = i initially; find(x) returns root with path compression.",
                    "Path compression: parent[x] = find(parent[x]) collapses chains to near-O(1).",
                    "Union by rank: attach smaller tree under larger  -  keeps tree flat.",
                    "Count distinct roots at end = number of connected components (clusters).",
                    "DS context: merging duplicate user profiles, identifying connected fraud rings, Kruskal's MST for graph-based clustering.",
                ],
                "code": (
                    "class UnionFind:\n"
                    "    def __init__(self, n):\n"
                    "        self.parent = list(range(n))\n"
                    "        self.rank   = [0] * n\n"
                    "        self.count  = n\n"
                    "    def find(self, x):\n"
                    "        if self.parent[x] != x:\n"
                    "            self.parent[x] = self.find(self.parent[x])\n"
                    "        return self.parent[x]\n"
                    "    def union(self, x, y):\n"
                    "        rx, ry = self.find(x), self.find(y)\n"
                    "        if rx == ry: return\n"
                    "        if self.rank[rx] < self.rank[ry]: rx, ry = ry, rx\n"
                    "        self.parent[ry] = rx\n"
                    "        if self.rank[rx] == self.rank[ry]: self.rank[rx] += 1\n"
                    "        self.count -= 1"
                ),
            },
            {
                "q": "Matrix Spiral Traversal for Image/Grid Models  -  Return elements of an m - n matrix in spiral order. Used in CNN feature map traversal and grid-based spatial models.",
                "leetcode": "https://leetcode.com/problems/spiral-matrix/",
                "difficulty": "Medium",
                "pattern": "Boundary Shrink / Direction Array",
                "why": "Matrix traversal patterns appear in image processing (raster scan, patch extraction) and spatial ML models. Tests disciplined boundary management.",
                "key_points": [
                    "Maintain top, bottom, left, right boundaries; shrink after each direction traversal.",
                    "Direction cycle: right ? down ? left ? up; check bounds before each step.",
                    "O(m*n) time  -  each element visited exactly once. O(1) extra space.",
                    "Alternative: layer-by-layer recursion (less error-prone but O(m*n) stack).",
                    "DS context: image patch extraction, positional encoding of spatial features, grid-search parameter sweep ordering.",
                ],
                "code": (
                    "def spiralOrder(matrix):\n"
                    "    res = []\n"
                    "    top, bottom = 0, len(matrix) - 1\n"
                    "    left, right = 0, len(matrix[0]) - 1\n"
                    "    while top <= bottom and left <= right:\n"
                    "        for c in range(left, right + 1):  res.append(matrix[top][c])\n"
                    "        top += 1\n"
                    "        for r in range(top, bottom + 1):  res.append(matrix[r][right])\n"
                    "        right -= 1\n"
                    "        if top <= bottom:\n"
                    "            for c in range(right, left - 1, -1): res.append(matrix[bottom][c])\n"
                    "            bottom -= 1\n"
                    "        if left <= right:\n"
                    "            for r in range(bottom, top - 1, -1): res.append(matrix[r][left])\n"
                    "            left += 1\n"
                    "    return res"
                ),
            },
            {
                "q": "LFU Cache for Embedding Serving  -  Design a Least Frequently Used (LFU) cache. Critical for embedding serving layers where popular embeddings should be kept in GPU memory.",
                "leetcode": "https://leetcode.com/problems/lfu-cache/",
                "difficulty": "Hard",
                "pattern": "Hash Map + Ordered Dict (frequency buckets)",
                "why": "Embedding caches in Google/Microsoft production systems use LFU or LRU eviction. LFU is harder than LRU  -  demonstrates deep understanding of cache eviction policies.",
                "key_points": [
                    "Three data structures: key?val dict, key?freq dict, freq?OrderedDict (maintains insertion order for ties).",
                    "min_freq tracks the current minimum frequency for O(1) eviction.",
                    "On get: increment freq, move key to new freq bucket; update min_freq if old bucket is now empty.",
                    "On put: if key exists, update val and freq. If new key and at capacity, evict min_freq bucket's LRU item.",
                    "All operations O(1)  -  interview differentiator vs. naive O(n) frequency scan.",
                ],
                "code": (
                    "from collections import defaultdict, OrderedDict\n"
                    "class LFUCache:\n"
                    "    def __init__(self, cap):\n"
                    "        self.cap = cap\n"
                    "        self.key_val  = {}\n"
                    "        self.key_freq = {}\n"
                    "        self.freq_keys = defaultdict(OrderedDict)\n"
                    "        self.min_freq  = 0\n"
                    "    def _update(self, key):\n"
                    "        f = self.key_freq[key]\n"
                    "        self.key_freq[key] = f + 1\n"
                    "        del self.freq_keys[f][key]\n"
                    "        if not self.freq_keys[f]: del self.freq_keys[f]\n"
                    "        if self.min_freq == f and not self.freq_keys.get(f): self.min_freq += 1\n"
                    "        self.freq_keys[f + 1][key] = None\n"
                    "    def get(self, key):\n"
                    "        if key not in self.key_val: return -1\n"
                    "        self._update(key)\n"
                    "        return self.key_val[key]\n"
                    "    def put(self, key, value):\n"
                    "        if self.cap <= 0: return\n"
                    "        if key in self.key_val:\n"
                    "            self.key_val[key] = value\n"
                    "            self._update(key); return\n"
                    "        if len(self.key_val) >= self.cap:\n"
                    "            evict, _ = self.freq_keys[self.min_freq].popitem(last=False)\n"
                    "            del self.key_val[evict], self.key_freq[evict]\n"
                    "        self.key_val[key] = value\n"
                    "        self.key_freq[key] = 1\n"
                    "        self.freq_keys[1][key] = None\n"
                    "        self.min_freq = 1"
                ),
            },
            {
                "q": "Reservoir Sampling for Large-Scale Data Streams  -  Randomly sample k items from a stream of unknown size N with equal probability. Used in Google's data sampling infrastructure and online learning.",
                "leetcode": "https://leetcode.com/problems/linked-list-random-node/",
                "difficulty": "Medium",
                "pattern": "Reservoir Sampling",
                "why": "Uniform sampling from massive data streams without knowing N upfront is fundamental to DS at scale. Google/Microsoft data engineering roles test this directly.",
                "key_points": [
                    "Maintain a reservoir of size k. For each new item i (0-indexed), pick random j in [0, i].",
                    "If j < k, replace reservoir[j] with the new item  -  maintains uniform probability.",
                    "Mathematical proof: item i is in reservoir with probability k/i at any point.",
                    "O(n) time, O(k) space  -  single pass, no knowledge of n required.",
                    "Extension: weighted reservoir sampling  -  replace uniform random with weight-proportional selection.",
                ],
                "code": (
                    "import random\n"
                    "def reservoir_sample(stream, k):\n"
                    "    reservoir = []\n"
                    "    for i, item in enumerate(stream):\n"
                    "        if i < k:\n"
                    "            reservoir.append(item)\n"
                    "        else:\n"
                    "            j = random.randint(0, i)\n"
                    "            if j < k:\n"
                    "                reservoir[j] = item\n"
                    "    return reservoir"
                ),
            },
            {
                "q": "Segment Tree for Range Feature Queries  -  Build a segment tree to answer range sum / range min queries in O(log n). Used in time-series feature stores for windowed aggregations.",
                "leetcode": "https://leetcode.com/problems/range-sum-query-mutable/",
                "difficulty": "Medium",
                "pattern": "Segment Tree",
                "why": "Feature stores at Google/Microsoft must answer range queries (sum, min, max) over mutable time windows efficiently. Segment tree gives O(log n) update + query vs. O(n) naive.",
                "key_points": [
                    "Build: tree[i] = sum/min of a range; tree[1] = root covering [0, n-1].",
                    "Query: recursively combine left/right child if they overlap the query range.",
                    "Update: update leaf; propagate up recomputing parent sums/mins.",
                    "O(n) build, O(log n) update and query. O(n) space (tree of size 4*n).",
                    "Alternative: Binary Indexed Tree (Fenwick Tree)  -  simpler for prefix sums, O(log n) update/prefix-query.",
                ],
                "code": (
                    "class SegmentTree:\n"
                    "    def __init__(self, nums):\n"
                    "        self.n = len(nums)\n"
                    "        self.tree = [0] * (2 * self.n)\n"
                    "        for i, v in enumerate(nums):\n"
                    "            self.tree[self.n + i] = v\n"
                    "        for i in range(self.n - 1, 0, -1):\n"
                    "            self.tree[i] = self.tree[2*i] + self.tree[2*i+1]\n"
                    "    def update(self, i, val):\n"
                    "        i += self.n\n"
                    "        self.tree[i] = val\n"
                    "        while i > 1:\n"
                    "            i //= 2\n"
                    "            self.tree[i] = self.tree[2*i] + self.tree[2*i+1]\n"
                    "    def query(self, l, r):  # inclusive [l, r]\n"
                    "        l, r = l + self.n, r + self.n + 1\n"
                    "        res = 0\n"
                    "        while l < r:\n"
                    "            if l & 1: res += self.tree[l]; l += 1\n"
                    "            if r & 1: r -= 1; res += self.tree[r]\n"
                    "            l >>= 1; r >>= 1\n"
                    "        return res"
                ),
            },
            {
                "q": "Rabin-Karp String Matching for NLP Preprocessing  -  Find all occurrences of a pattern in a text using rolling hash. Used in large-scale NLP deduplication and near-duplicate document detection.",
                "leetcode": "https://leetcode.com/problems/find-the-index-of-the-first-occurrence-in-a-string/",
                "difficulty": "Medium",
                "pattern": "Rolling Hash (Rabin-Karp)",
                "why": "Efficient substring matching is critical for NLP text preprocessing at Google/Microsoft scale. Rolling hash achieves O(n+m) average vs. O(n*m) naive.",
                "key_points": [
                    "Compute hash of pattern; slide a rolling hash over text  -  O(1) hash update per step.",
                    "Rolling hash: remove leftmost char contribution, add rightmost char (polynomial hash).",
                    "On hash match, confirm with character-by-character comparison to handle collisions.",
                    "O(n+m) average time. Worst case O(n*m) with many collisions  -  use double hashing to reduce collision probability.",
                    "NLP use: shingling (k-gram hashing) for near-duplicate detection; MinHash for document similarity.",
                ],
                "code": (
                    "def rabinKarp(text, pattern):\n"
                    "    n, m = len(text), len(pattern)\n"
                    "    if m > n: return []\n"
                    "    BASE, MOD = 31, 10**9 + 7\n"
                    "    def char_hash(c): return ord(c) - ord('a') + 1\n"
                    "    pw = pow(BASE, m - 1, MOD)\n"
                    "    ph = sum(char_hash(c) * pow(BASE, m-1-i, MOD) for i, c in enumerate(pattern)) % MOD\n"
                    "    wh = sum(char_hash(text[i]) * pow(BASE, m-1-i, MOD) for i in range(m)) % MOD\n"
                    "    res = []\n"
                    "    if wh == ph and text[:m] == pattern: res.append(0)\n"
                    "    for i in range(1, n - m + 1):\n"
                    "        wh = (wh - char_hash(text[i-1]) * pw) * BASE + char_hash(text[i+m-1])\n"
                    "        wh %= MOD\n"
                    "        if wh == ph and text[i:i+m] == pattern: res.append(i)\n"
                    "    return res"
                ),
            },
            # ---- Easy warm-ups (Day 1) ----
            {
                "q": "Two Sum (DS/AI framing)  -  Given an array of feature scores and a target similarity, return the indices of the two scores whose sum equals the target. The canonical hashmap warm-up that every Google/Microsoft DS phone screen still opens with.",
                "leetcode": "https://leetcode.com/problems/two-sum/",
                "difficulty": "Easy",
                "pattern": "Hash Map Lookup",
                "why": "Even at mid/senior DS levels, recruiters use Two Sum as a warm-up to gauge fluency. Failing to articulate the O(n) hashmap version vs the O(n^2) brute force is an immediate red flag.",
                "key_points": [
                    "Brute force O(n^2) nested loop  -  mention but do not write.",
                    "Optimal O(n) using a dict {value: index}; check (target - num) on each iteration.",
                    "Return indices the moment the complement is found  -  single pass.",
                    "Edge cases: duplicate values like [3, 3] target 6 (handled by the hashmap), no solution -> return [] or raise.",
                    "DS context: matching candidate pairs by complementary scores in entity resolution / vendor matching.",
                ],
                "code": (
                    "def twoSum(nums, target):\n"
                    "    seen = {}\n"
                    "    for i, n in enumerate(nums):\n"
                    "        if target - n in seen:\n"
                    "            return [seen[target - n], i]\n"
                    "        seen[n] = i\n"
                    "    return []"
                ),
            },
            {
                "q": "Valid Parentheses for Token Validation  -  Given a string of brackets ('(', ')', '[', ']', '{', '}'), determine if it is well-formed. Used to validate generated structured output from LLMs (JSON / SQL / code) before parsing.",
                "leetcode": "https://leetcode.com/problems/valid-parentheses/",
                "difficulty": "Easy",
                "pattern": "Stack",
                "why": "LLM output validation at Google (Bard) and Microsoft (Copilot) routinely uses bracket matching as a cheap first-pass syntactic check. Tests stack fluency in O(n) time / O(n) space.",
                "key_points": [
                    "Push openers; on a closer, pop and verify it matches the expected pair.",
                    "Mismatch or pop from empty stack -> return False; non-empty stack at end -> False.",
                    "O(n) time, O(n) space for stack.",
                    "Edge cases: empty string -> True; single char -> False; only openers / only closers -> False.",
                    "Extension: streaming version using a counter when only one bracket type is present.",
                ],
                "code": (
                    "def isValid(s):\n"
                    "    pairs = {')': '(', ']': '[', '}': '{'}\n"
                    "    stack = []\n"
                    "    for c in s:\n"
                    "        if c in pairs:\n"
                    "            if not stack or stack.pop() != pairs[c]:\n"
                    "                return False\n"
                    "        else:\n"
                    "            stack.append(c)\n"
                    "    return not stack"
                ),
            },
            {
                "q": "Maximum Subarray (Kadane)  -  Given an array of (positive and negative) signal residuals, find the contiguous window with the largest sum. Used to detect anomaly bursts in time-series monitoring.",
                "leetcode": "https://leetcode.com/problems/maximum-subarray/",
                "difficulty": "Easy",
                "pattern": "Greedy / 1D DP (Kadane)",
                "why": "Kadane's algorithm is the bridge from greedy thinking to DP  -  asked at Google to test whether a candidate jumps to brute-force O(n^2) prefix sums or recognizes the O(n) recurrence.",
                "key_points": [
                    "DP recurrence: cur = max(num, cur + num); best = max(best, cur).",
                    "Reset cur to num the moment cumulative sum drops below num itself.",
                    "O(n) time, O(1) space.",
                    "Edge cases: all negatives -> return the largest element (cur initialised to first element, not 0).",
                    "DS use: longest streak of positive sentiment, anomaly burst detection on residuals.",
                ],
                "code": (
                    "def maxSubArray(nums):\n"
                    "    cur = best = nums[0]\n"
                    "    for n in nums[1:]:\n"
                    "        cur = max(n, cur + n)\n"
                    "        best = max(best, cur)\n"
                    "    return best"
                ),
            },
            {
                "q": "Merge Two Sorted Lists / Sorted Shards  -  Given two sorted linked lists (or two sorted feature shards), merge them into one sorted list. Foundation for external merge sort used to combine sharded training data.",
                "leetcode": "https://leetcode.com/problems/merge-two-sorted-lists/",
                "difficulty": "Easy",
                "pattern": "Two Pointers / Linked List",
                "why": "Merging sorted shards is the building block of large-scale data shuffles in Spark / BigQuery; Google interviewers expect the iterative pointer version, not just recursion.",
                "key_points": [
                    "Use a dummy head to avoid special-casing the first node.",
                    "Walk both lists with a pointer; append the smaller node, advance.",
                    "Append the remaining tail (one of them is non-empty) at the end.",
                    "O(n + m) time, O(1) extra space (re-uses input nodes).",
                    "Generalises to k-way merge with a min-heap  -  the basis of Spark sort-merge join.",
                ],
                "code": (
                    "def mergeTwoLists(a, b):\n"
                    "    dummy = tail = ListNode()\n"
                    "    while a and b:\n"
                    "        if a.val <= b.val:\n"
                    "            tail.next, a = a, a.next\n"
                    "        else:\n"
                    "            tail.next, b = b, b.next\n"
                    "        tail = tail.next\n"
                    "    tail.next = a or b\n"
                    "    return dummy.next"
                ),
            },
            {
                "q": "Climbing Stairs (DP Intro)  -  You can take 1 or 2 steps at a time. How many distinct ways are there to climb n steps? Used as the simplest demonstration of bottom-up DP and Fibonacci-style recurrences.",
                "leetcode": "https://leetcode.com/problems/climbing-stairs/",
                "difficulty": "Easy",
                "pattern": "1D DP / Fibonacci",
                "why": "Microsoft DS phone screens use this to detect whether candidates default to recursion (O(2^n)) or recognise the O(n) DP / O(1) rolling-variable form. It also primes Coin Change and Word Break.",
                "key_points": [
                    "Recurrence: dp[i] = dp[i-1] + dp[i-2]; base dp[0]=dp[1]=1.",
                    "Bottom-up O(n) time; reduce to O(1) space using two rolling variables a, b.",
                    "Recursive top-down without memoisation is O(2^n)  -  must add memo to be linear.",
                    "Edge cases: n = 0 -> 1 way (do nothing); n = 1 -> 1 way.",
                    "Generalisation: with steps in {1, 2, 3} -> Tribonacci; arbitrary set -> Coin Change.",
                ],
                "code": (
                    "def climbStairs(n):\n"
                    "    a, b = 1, 1\n"
                    "    for _ in range(n):\n"
                    "        a, b = b, a + b\n"
                    "    return a"
                ),
            },
            # ---- Mediums (Day 2) ----
            {
                "q": "LRU Cache for Embedding Serving  -  Design and implement a Least-Recently-Used (LRU) cache with O(1) get and put. Used in Google embedding serving and Microsoft Bing query rewrite caches to keep hot embeddings in memory.",
                "leetcode": "https://leetcode.com/problems/lru-cache/",
                "difficulty": "Medium",
                "pattern": "HashMap + Doubly Linked List",
                "why": "Embedding-serving infra at Google and Microsoft needs O(1) lookups and evictions. LRU is the most-asked OOD/data-structure question for AI Engineer roles  -  tests pointer manipulation under time pressure.",
                "key_points": [
                    "Doubly linked list keeps usage order; head = most recent, tail = LRU.",
                    "HashMap key -> node gives O(1) lookup; on get/put, splice the node to the head.",
                    "On capacity overflow, remove the tail node and pop its key from the dict.",
                    "Python shortcut: collections.OrderedDict.move_to_end / popitem(last=False).",
                    "Variants: LFU (count + tie-break by recency), TTL-LRU (time-bucketed eviction), Sharded LRU per GPU.",
                ],
                "code": (
                    "from collections import OrderedDict\n"
                    "class LRUCache:\n"
                    "    def __init__(self, capacity):\n"
                    "        self.cap = capacity\n"
                    "        self.cache = OrderedDict()\n"
                    "    def get(self, key):\n"
                    "        if key not in self.cache: return -1\n"
                    "        self.cache.move_to_end(key)\n"
                    "        return self.cache[key]\n"
                    "    def put(self, key, value):\n"
                    "        if key in self.cache:\n"
                    "            self.cache.move_to_end(key)\n"
                    "        self.cache[key] = value\n"
                    "        if len(self.cache) > self.cap:\n"
                    "            self.cache.popitem(last=False)"
                ),
            },
            {
                "q": "Number of Islands for Image Segmentation  -  Given a binary 2D grid (1 = foreground pixel, 0 = background), count the number of connected components. Foundational pattern for image segmentation post-processing and clustering on rasterised data.",
                "leetcode": "https://leetcode.com/problems/number-of-islands/",
                "difficulty": "Medium",
                "pattern": "BFS/DFS / Union-Find on Grid",
                "why": "Image / spatial reasoning at Google Maps and Microsoft Bing Maps relies on connected components. Tests grid traversal cleanly without off-by-one bugs and the choice between DFS recursion vs iterative BFS.",
                "key_points": [
                    "Iterate every cell; on a '1' that hasn't been visited, run BFS/DFS marking all reachable '1's.",
                    "Increment count once per such launch  -  every launch is a new component.",
                    "DFS recursion can blow stack on large grids  -  prefer iterative BFS with deque.",
                    "Union-Find alternative: union neighbours, count distinct roots at the end (good if grid is dynamic).",
                    "O(m*n) time, O(m*n) space worst case for the visited set.",
                ],
                "code": (
                    "from collections import deque\n"
                    "def numIslands(grid):\n"
                    "    if not grid: return 0\n"
                    "    m, n, count = len(grid), len(grid[0]), 0\n"
                    "    for i in range(m):\n"
                    "        for j in range(n):\n"
                    "            if grid[i][j] != '1': continue\n"
                    "            count += 1\n"
                    "            q = deque([(i, j)])\n"
                    "            grid[i][j] = '0'\n"
                    "            while q:\n"
                    "                r, c = q.popleft()\n"
                    "                for dr, dc in ((1,0),(-1,0),(0,1),(0,-1)):\n"
                    "                    nr, nc = r+dr, c+dc\n"
                    "                    if 0<=nr<m and 0<=nc<n and grid[nr][nc]=='1':\n"
                    "                        grid[nr][nc] = '0'\n"
                    "                        q.append((nr, nc))\n"
                    "    return count"
                ),
            },
            {
                "q": "Course Schedule (Cycle Detection in Feature DAG)  -  Given a list of pairs (a, b) meaning feature a depends on feature b, determine if the dependency graph has a cycle. Used to validate ML feature pipelines / dbt DAGs before deployment.",
                "leetcode": "https://leetcode.com/problems/course-schedule/",
                "difficulty": "Medium",
                "pattern": "Topological Sort / Kahn's Algorithm",
                "why": "ML feature DAG validation at Google (Vertex Pipelines) and Microsoft (Azure ML Pipelines) is exactly this problem  -  cycle = un-buildable pipeline. Senior DS candidates must know Kahn vs DFS-with-colours.",
                "key_points": [
                    "Kahn's algorithm: build in-degree array; queue all nodes with in-degree 0; on dequeue, decrement neighbours and enqueue when their in-degree hits 0.",
                    "If processed count < total nodes -> cycle exists.",
                    "DFS alternative: 3-colour (white/gray/black) DFS; gray-on-gray edge -> back edge -> cycle.",
                    "O(V + E) time and space; V = features, E = dependencies.",
                    "Production: dbt's cycle detection, Airflow DAG load-time check, Vertex Pipelines compile-time validation.",
                ],
                "code": (
                    "from collections import deque, defaultdict\n"
                    "def canFinish(numCourses, prerequisites):\n"
                    "    graph = defaultdict(list)\n"
                    "    indeg = [0] * numCourses\n"
                    "    for a, b in prerequisites:\n"
                    "        graph[b].append(a)\n"
                    "        indeg[a] += 1\n"
                    "    q = deque(i for i in range(numCourses) if indeg[i] == 0)\n"
                    "    seen = 0\n"
                    "    while q:\n"
                    "        node = q.popleft(); seen += 1\n"
                    "        for nxt in graph[node]:\n"
                    "            indeg[nxt] -= 1\n"
                    "            if indeg[nxt] == 0: q.append(nxt)\n"
                    "    return seen == numCourses"
                ),
            },
            {
                "q": "Coin Change (Recommendation Budget Allocation)  -  Given coin denominations (recommendation slots / ad budget units) and a target amount, return the minimum number of coins to make the amount, or -1 if impossible. Maps directly to budget-constrained slot filling.",
                "leetcode": "https://leetcode.com/problems/coin-change/",
                "difficulty": "Medium",
                "pattern": "Bottom-up 1D DP",
                "why": "Bounded-knapsack style DP appears at Google in ad-allocation and slot-filling questions. Tests whether candidates spot the unbounded recurrence and avoid greedy traps (greedy fails for {1, 3, 4} target 6).",
                "key_points": [
                    "dp[x] = min coins for amount x; dp[0] = 0; dp[x] = min(dp[x - c] + 1 for c in coins if c <= x).",
                    "Iterate amounts 1..target; for each, scan coins  -  O(amount * |coins|).",
                    "Initialise unreachable as float('inf'); return -1 if dp[target] is still inf.",
                    "Greedy is incorrect for arbitrary coin sets  -  must use DP.",
                    "DS use: budget-constrained recommendation slot filling, RL discrete-action minimisation.",
                ],
                "code": (
                    "def coinChange(coins, amount):\n"
                    "    INF = float('inf')\n"
                    "    dp = [0] + [INF] * amount\n"
                    "    for x in range(1, amount + 1):\n"
                    "        for c in coins:\n"
                    "            if c <= x and dp[x - c] + 1 < dp[x]:\n"
                    "                dp[x] = dp[x - c] + 1\n"
                    "    return dp[amount] if dp[amount] != INF else -1"
                ),
            },
            {
                "q": "Word Break for Tokenisation  -  Given a string s and a dictionary of words, determine if s can be segmented into a space-separated sequence of dictionary words. Used as the simplest model of subword tokenisation in Google Translate / Microsoft Bing.",
                "leetcode": "https://leetcode.com/problems/word-break/",
                "difficulty": "Medium",
                "pattern": "1D DP / Trie + DP",
                "why": "Word-Break is the canonical NLP-flavoured DP problem; Google interviewers love it because it tests whether a candidate over-engineers (Trie + DP) or stays simple (set lookup + DP) given the constraints.",
                "key_points": [
                    "dp[i] = True if s[:i] can be segmented; dp[0] = True.",
                    "Transition: dp[i] = any(dp[j] and s[j:i] in word_set for j in range(i)).",
                    "O(n^2) time / O(n) space; with word lengths bounded by L it becomes O(n * L).",
                    "Trie + DP is faster on huge dictionaries; plain set is fine for the interview.",
                    "Variant: Word Break II returns all valid sentences  -  add backtracking with memoisation.",
                ],
                "code": (
                    "def wordBreak(s, wordDict):\n"
                    "    words = set(wordDict)\n"
                    "    n = len(s)\n"
                    "    dp = [False] * (n + 1)\n"
                    "    dp[0] = True\n"
                    "    for i in range(1, n + 1):\n"
                    "        for j in range(i):\n"
                    "            if dp[j] and s[j:i] in words:\n"
                    "                dp[i] = True\n"
                    "                break\n"
                    "    return dp[n]"
                ),
            },
            # ---- Hards (Day 3) ----
            {
                "q": "Find Median from Data Stream  -  Design a data structure that supports addNum(int) and findMedian() over a continuously growing stream. Powers online median latency / loss tracking in Google and Microsoft model-monitoring pipelines.",
                "leetcode": "https://leetcode.com/problems/find-median-from-data-stream/",
                "difficulty": "Hard",
                "pattern": "Two Heaps (Max-Heap + Min-Heap)",
                "why": "Median latency P50 monitoring on streaming inference logs is a daily concern at Google/Microsoft  -  this is the production-grade O(log n) algorithm. Asked verbatim in Bing latency-SLA scenarios.",
                "key_points": [
                    "Maintain a max-heap (lower half) and a min-heap (upper half); sizes differ by at most 1.",
                    "Insert into max-heap, then move its max to the min-heap; rebalance if sizes diverge.",
                    "Median = top of larger heap, or average of the two tops if equal sizes.",
                    "addNum O(log n); findMedian O(1).",
                    "Variant: sliding-window median uses a balanced BST or a heap with lazy deletion.",
                ],
                "code": (
                    "import heapq\n"
                    "class MedianFinder:\n"
                    "    def __init__(self):\n"
                    "        self.lo = []  # max-heap (negated)\n"
                    "        self.hi = []  # min-heap\n"
                    "    def addNum(self, num):\n"
                    "        heapq.heappush(self.lo, -num)\n"
                    "        heapq.heappush(self.hi, -heapq.heappop(self.lo))\n"
                    "        if len(self.hi) > len(self.lo):\n"
                    "            heapq.heappush(self.lo, -heapq.heappop(self.hi))\n"
                    "    def findMedian(self):\n"
                    "        if len(self.lo) > len(self.hi):\n"
                    "            return -self.lo[0]\n"
                    "        return (-self.lo[0] + self.hi[0]) / 2"
                ),
            },
            {
                "q": "Word Ladder (Synonym / Embedding Graph BFS)  -  Given a beginWord, endWord, and a wordList, return the length of the shortest transformation sequence where each step changes one letter and every intermediate word is in wordList. Models edit-distance graphs for spell correction in Bing and Google Search.",
                "leetcode": "https://leetcode.com/problems/word-ladder/",
                "difficulty": "Hard",
                "pattern": "BFS on Implicit Graph + Pattern Buckets",
                "why": "Spell-correction and synonym-graph traversal at Google/Bing require shortest-path BFS over implicit graphs. The naive O(N^2 * L) build blows up; the pattern-bucket trick is the senior-level optimisation.",
                "key_points": [
                    "Build pattern -> [words] dict where pattern replaces one letter with '*'  -  O(N * L).",
                    "BFS from beginWord; for each word, generate L patterns and visit all matching words.",
                    "Use a visited set to avoid re-expansion; bidirectional BFS halves the worst-case search.",
                    "O(N * L^2) total; without buckets you compare every pair O(N^2 * L).",
                    "Application: query suggestion, near-duplicate token expansion, knowledge-graph traversal.",
                ],
                "code": (
                    "from collections import deque, defaultdict\n"
                    "def ladderLength(beginWord, endWord, wordList):\n"
                    "    words = set(wordList)\n"
                    "    if endWord not in words: return 0\n"
                    "    L = len(beginWord)\n"
                    "    buckets = defaultdict(list)\n"
                    "    for w in words:\n"
                    "        for i in range(L):\n"
                    "            buckets[w[:i] + '*' + w[i+1:]].append(w)\n"
                    "    q = deque([(beginWord, 1)])\n"
                    "    seen = {beginWord}\n"
                    "    while q:\n"
                    "        word, steps = q.popleft()\n"
                    "        if word == endWord: return steps\n"
                    "        for i in range(L):\n"
                    "            key = word[:i] + '*' + word[i+1:]\n"
                    "            for nxt in buckets[key]:\n"
                    "                if nxt not in seen:\n"
                    "                    seen.add(nxt)\n"
                    "                    q.append((nxt, steps + 1))\n"
                    "            buckets[key] = []  # prune\n"
                    "    return 0"
                ),
            },
        ],
    },

    # ??????????????????????????????????????????????????????????
    {
        "title": "Section 2  -  ML Algorithm Coding",
        "subtitle": "Implement core ML algorithms from scratch  -  asked at Google Brain, DeepMind, and Microsoft Research rounds",
        "questions": [
            {
                "q": "Implement K-Means Clustering from Scratch  -  Write a complete K-Means implementation including centroid initialization, assignment, and update steps. Explain convergence guarantees.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "EM-style Iterative Optimization",
                "why": "Google / Microsoft ML rounds sometimes require implementing standard algorithms from scratch to test algorithmic thinking beyond library calls.",
                "key_points": [
                    "Initialize K centroids (random choice from data or K-Means++ for better convergence).",
                    "Assignment step: assign each point to nearest centroid (Euclidean or cosine distance).",
                    "Update step: recompute centroids as mean of assigned points.",
                    "Convergence: stop when centroid positions change < tolerance or max_iter reached.",
                    "K-Means++ init: first centroid random; subsequent centroids sampled proportional to squared distance from nearest existing centroid  -  reduces iterations.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def kmeans(X, k, max_iter=100, tol=1e-4):\n"
                    "    centroids = X[np.random.choice(len(X), k, replace=False)]\n"
                    "    for _ in range(max_iter):\n"
                    "        # Assignment\n"
                    "        dists = np.linalg.norm(X[:, None] - centroids[None], axis=2)\n"
                    "        labels = np.argmin(dists, axis=1)\n"
                    "        # Update\n"
                    "        new_centroids = np.array([X[labels == i].mean(axis=0) for i in range(k)])\n"
                    "        if np.linalg.norm(new_centroids - centroids) < tol:\n"
                    "            break\n"
                    "        centroids = new_centroids\n"
                    "    return labels, centroids"
                ),
            },
            {
                "q": "Implement Gradient Descent (Batch and Stochastic)  -  Code both BGD and SGD for a linear regression model. Explain the loss landscape trade-offs for each variant.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Gradient Descent Optimization",
                "why": "Foundational to understanding how models train. Google/Microsoft ML engineers must debug training loops  -  requires understanding of update rules, learning rate effects, and convergence.",
                "key_points": [
                    "BGD: compute gradient over full dataset; stable but expensive for large N.",
                    "SGD: gradient on single sample; noisy updates, escapes local minima, faster per step.",
                    "Mini-batch SGD (most common): batch of B samples; balances noise vs. stability.",
                    "Learning rate scheduling: step decay, cosine annealing, warmup  -  critical for deep models.",
                    "Momentum (SGD+M): accumulate velocity v = ?*v - lr*grad; dampens oscillations.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def bgd(X, y, lr=0.01, epochs=100):\n"
                    "    m, n = X.shape\n"
                    "    w, b = np.zeros(n), 0.0\n"
                    "    for _ in range(epochs):\n"
                    "        pred = X @ w + b\n"
                    "        err  = pred - y\n"
                    "        w   -= lr * (X.T @ err) / m\n"
                    "        b   -= lr * err.mean()\n"
                    "    return w, b\n\n"
                    "def sgd(X, y, lr=0.01, epochs=100):\n"
                    "    m, n = X.shape\n"
                    "    w, b = np.zeros(n), 0.0\n"
                    "    for _ in range(epochs):\n"
                    "        idx = np.random.permutation(m)\n"
                    "        for i in idx:\n"
                    "            err = (X[i] @ w + b) - y[i]\n"
                    "            w  -= lr * X[i] * err\n"
                    "            b  -= lr * err\n"
                    "    return w, b"
                ),
            },
            {
                "q": "Implement Cosine Similarity and TF-IDF Scoring  -  Compute cosine similarity between query and document vectors. Implement TF-IDF weighting from scratch. Used in Microsoft Bing's lexical retrieval layer.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "Vector Space Model",
                "why": "Cosine similarity and TF-IDF underpin lexical search and are the baseline against which neural retrieval models are measured at Bing/Google Search.",
                "key_points": [
                    "TF(t, d) = count(t in d) / total_terms(d); IDF(t) = log(N / df(t)) where df = docs containing t.",
                    "TF-IDF(t, d) = TF * IDF; down-weights common terms, up-weights rare discriminative terms.",
                    "Cosine similarity: dot(a, b) / (||a|| * ||b||)  -  angle between vectors, range [-1, 1].",
                    "Sparse TF-IDF matrices are highly efficient  -  sklearn's TfidfVectorizer uses sparse CSR format.",
                    "Extension: BM25 improves TF-IDF with saturation term: TF_sat = (k+1)*tf / (tf + k*(1-b+b*dl/avgdl)).",
                ],
                "code": (
                    "import numpy as np\n"
                    "import math\n"
                    "def cosine_similarity(a, b):\n"
                    "    return np.dot(a, b) / (np.linalg.norm(a) * np.linalg.norm(b) + 1e-10)\n\n"
                    "def tfidf(docs):\n"
                    "    N = len(docs)\n"
                    "    vocab = set(w for doc in docs for w in doc.split())\n"
                    "    idf = {}\n"
                    "    for term in vocab:\n"
                    "        df = sum(1 for doc in docs if term in doc.split())\n"
                    "        idf[term] = math.log(N / (df + 1))\n"
                    "    vectors = []\n"
                    "    for doc in docs:\n"
                    "        words = doc.split(); total = len(words)\n"
                    "        vec = {t: (words.count(t)/total) * idf[t] for t in vocab}\n"
                    "        vectors.append(vec)\n"
                    "    return vectors, idf"
                ),
            },
            {
                "q": "Implement Precision@K, Recall@K, and NDCG for Ranking Evaluation  -  Write evaluation functions for ranked retrieval systems. Core metrics for Google Search ranking and Microsoft Cortana recommendation quality.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Information Retrieval Metrics",
                "why": "Ranking evaluation is the backbone of search and recommendation quality at Google/Microsoft. Candidates in DS/AI roles must implement and interpret NDCG, MAP, and P@K correctly.",
                "key_points": [
                    "Precision@K: fraction of top-K recommended items that are relevant.",
                    "Recall@K: fraction of all relevant items that appear in top-K.",
                    "NDCG@K: DCG@K / IDCG@K where DCG = sum(rel_i / log2(i+2)); IDCG = DCG of ideal ordering.",
                    "F1@K: harmonic mean of P@K and R@K  -  useful when precision and recall equally important.",
                    "MRR (Mean Reciprocal Rank): 1/rank_of_first_relevant_item  -  used for single-answer questions.",
                ],
                "code": (
                    "import math\n"
                    "def precision_at_k(relevant, retrieved, k):\n"
                    "    return len(set(retrieved[:k]) & set(relevant)) / k\n\n"
                    "def recall_at_k(relevant, retrieved, k):\n"
                    "    return len(set(retrieved[:k]) & set(relevant)) / len(relevant)\n\n"
                    "def dcg_at_k(relevance_scores, k):\n"
                    "    return sum(r / math.log2(i + 2) for i, r in enumerate(relevance_scores[:k]))\n\n"
                    "def ndcg_at_k(relevance_scores, k):\n"
                    "    dcg   = dcg_at_k(relevance_scores, k)\n"
                    "    idcg  = dcg_at_k(sorted(relevance_scores, reverse=True), k)\n"
                    "    return dcg / idcg if idcg > 0 else 0.0"
                ),
            },
            {
                "q": "Implement A/B Test Significance (Z-Test)  -  Code a two-proportion z-test to determine if the conversion rate difference between control and treatment groups is statistically significant.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Statistical Hypothesis Testing",
                "why": "A/B testing is the primary method for product decisions at Google and Microsoft. DS candidates must implement and interpret significance tests, not just call scipy.",
                "key_points": [
                    "Pooled proportion: p_pool = (x1 + x2) / (n1 + n2).",
                    "Standard error: SE = sqrt(p_pool * (1-p_pool) * (1/n1 + 1/n2)).",
                    "Z-statistic: z = (p1 - p2) / SE; compare to critical value (1.96 for ?=0.05 two-tailed).",
                    "p-value: 2 * (1 - ?(|z|)) where ? is the standard normal CDF.",
                    "Also report: effect size (p1 - p2), confidence interval, power (1 - ?)  -  not just p-value.",
                ],
                "code": (
                    "import math\n"
                    "def z_test_two_proportions(x1, n1, x2, n2, alpha=0.05):\n"
                    "    p1, p2 = x1 / n1, x2 / n2\n"
                    "    p_pool = (x1 + x2) / (n1 + n2)\n"
                    "    se = math.sqrt(p_pool * (1 - p_pool) * (1/n1 + 1/n2))\n"
                    "    z  = (p1 - p2) / se if se > 0 else 0\n"
                    "    # Two-tailed critical value for alpha=0.05: 1.96\n"
                    "    critical = 1.96  # for alpha=0.05\n"
                    "    significant = abs(z) > critical\n"
                    "    return {'z': round(z, 4), 'significant': significant,\n"
                    "            'effect': round(p1 - p2, 4), 'p1': p1, 'p2': p2}"
                ),
            },
            {
                "q": "Implement Sliding-Window Feature Aggregation for Streaming ML  -  Given a stream of (timestamp, value) events, maintain rolling mean, std, and count over the last T seconds. Core to online/streaming feature stores.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Sliding Window + Welford's Online Algorithm",
                "why": "Streaming feature computation is critical for real-time ML pipelines at Google (Vertex AI) and Microsoft (Azure ML). Candidates at mid/senior level must design O(1) per-event update logic.",
                "key_points": [
                    "Use a deque to store (timestamp, value) pairs; expire events older than T seconds.",
                    "Maintain running sum and sum-of-squares for O(1) mean and variance updates.",
                    "Welford's online algorithm: update mean and M2 (sum of squared deviations) incrementally.",
                    "Count, mean, variance all updatable in O(1) per new event.",
                    "Production: use Apache Flink or Spark Streaming for distributed version; same algorithm applies per partition.",
                ],
                "code": (
                    "from collections import deque\n"
                    "class StreamingWindow:\n"
                    "    def __init__(self, window_sec):\n"
                    "        self.W   = window_sec\n"
                    "        self.buf = deque()  # (timestamp, value)\n"
                    "        self.s   = self.s2 = 0.0\n"
                    "    def add(self, ts, val):\n"
                    "        self.buf.append((ts, val))\n"
                    "        self.s += val; self.s2 += val * val\n"
                    "        while self.buf and ts - self.buf[0][0] > self.W:\n"
                    "            _, old = self.buf.popleft()\n"
                    "            self.s -= old; self.s2 -= old * old\n"
                    "    def stats(self):\n"
                    "        n = len(self.buf)\n"
                    "        if n == 0: return {'count': 0, 'mean': 0, 'std': 0}\n"
                    "        mean = self.s / n\n"
                    "        var  = max(0, self.s2 / n - mean ** 2)\n"
                    "        return {'count': n, 'mean': round(mean, 4), 'std': round(var**0.5, 4)}"
                ),
            },
            {
                "q": "Implement Beam Search for Sequence Generation  -  Implement beam search decoding with beam width B for a language model generating token sequences. Used in Google Translate, Bing Spell Check, and Azure OpenAI response generation.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Best-First Search / Priority Queue",
                "why": "Beam search is the default decoding strategy for seq2seq models. Senior AI Engineer candidates at Google/Microsoft must implement and tune it  -  greedy decoding is a common first-round subproblem.",
                "key_points": [
                    "Maintain a beam of B best (log_prob, sequence) candidates at each step.",
                    "At each time step: expand each candidate with all vocab tokens; score = current_log_prob + log P(next_token | seq).",
                    "Keep top-B candidates by score (heap or sorted list).",
                    "Stop when all beams hit EOS token or max_len reached.",
                    "Temperature sampling vs. beam search: beam search = argmax decoding (high quality, low diversity); sampling = stochastic (diverse, sometimes incoherent).",
                ],
                "code": (
                    "import heapq\n"
                    "def beam_search(model_score_fn, vocab_size, beam_width, max_len, eos_id):\n"
                    "    # model_score_fn(seq) -> log_probs over vocab (length vocab_size)\n"
                    "    beams = [(0.0, [])]\n"
                    "    completed = []\n"
                    "    for _ in range(max_len):\n"
                    "        candidates = []\n"
                    "        for log_prob, seq in beams:\n"
                    "            if seq and seq[-1] == eos_id:\n"
                    "                completed.append((log_prob, seq)); continue\n"
                    "            scores = model_score_fn(seq)\n"
                    "            for token_id, token_lp in enumerate(scores):\n"
                    "                candidates.append((log_prob + token_lp, seq + [token_id]))\n"
                    "        beams = heapq.nlargest(beam_width, candidates, key=lambda x: x[0])\n"
                    "        if not beams: break\n"
                    "    completed += beams\n"
                    "    return max(completed, key=lambda x: x[0])[1]"
                ),
            },
            {
                "q": "Implement Naive Bayes Text Classifier  -  Build a Multinomial Naive Bayes classifier for text from scratch. Used as a baseline model in document classification pipelines at Google and Microsoft.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Probabilistic Classification",
                "why": "Naive Bayes is the canonical baseline for text classification. Senior DS candidates must derive the math from Bayes' theorem and implement Laplace smoothing.",
                "key_points": [
                    "P(class|doc) ? P(class) * ? P(word_i | class)  -  product of likelihoods (use log-sum for numerical stability).",
                    "Train: estimate P(class) = count(class)/N; P(word|class) = (count(word,class)+1) / (total_words_class + |vocab|) [Laplace].",
                    "Log form: log P(class|doc) = log P(class) + ? count(w, doc) * log P(w|class).",
                    "Laplace smoothing avoids zero probability for unseen words (+1 to numerator, +|vocab| to denominator).",
                    "When to use: strong baseline, very fast training, interpretable, works well for short texts.",
                ],
                "code": (
                    "import math\n"
                    "from collections import defaultdict, Counter\n"
                    "class NaiveBayes:\n"
                    "    def fit(self, docs, labels):\n"
                    "        self.classes = set(labels)\n"
                    "        self.log_prior, self.log_likelihood = {}, defaultdict(dict)\n"
                    "        N = len(docs)\n"
                    "        vocab = set(w for doc in docs for w in doc)\n"
                    "        V = len(vocab)\n"
                    "        for c in self.classes:\n"
                    "            c_docs = [d for d, l in zip(docs, labels) if l == c]\n"
                    "            self.log_prior[c] = math.log(len(c_docs) / N)\n"
                    "            word_counts = Counter(w for doc in c_docs for w in doc)\n"
                    "            total = sum(word_counts.values()) + V\n"
                    "            for w in vocab:\n"
                    "                self.log_likelihood[c][w] = math.log((word_counts[w] + 1) / total)\n"
                    "    def predict(self, doc):\n"
                    "        scores = {c: self.log_prior[c] + sum(self.log_likelihood[c].get(w, 0) for w in doc)\n"
                    "                  for c in self.classes}\n"
                    "        return max(scores, key=scores.get)"
                ),
            },
            {
                "q": "Implement Logistic Regression from Scratch  -  Code a binary classifier with sigmoid activation, binary cross-entropy loss, and full-batch gradient descent. Used as the canonical baseline at Google Ads CTR and Microsoft fraud teams.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Sigmoid + BCE + Gradient Descent",
                "why": "Logistic Regression coding is the most-asked ML algorithm question in Microsoft / Google DS interviews  -  tests sigmoid stability, gradient derivation, and proper weight updates.",
                "key_points": [
                    "Sigmoid: 1 / (1 + exp(-z))  -  numerically stable form: where z >= 0 use 1/(1+exp(-z)); else exp(z)/(1+exp(z)).",
                    "BCE loss: -mean(y * log(p) + (1-y) * log(1-p)); add small epsilon to log args to avoid -inf.",
                    "Gradient: X.T @ (p - y) / n  -  same form for both BCE and squared error on linear regression.",
                    "Add a bias term by appending a column of ones to X.",
                    "Production tweaks: L2 regularisation (+ lambda * w), feature scaling (mean-0/std-1), early stopping on validation BCE.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def sigmoid(z):\n"
                    "    pos = z >= 0\n"
                    "    out = np.empty_like(z, dtype=float)\n"
                    "    out[pos]  = 1 / (1 + np.exp(-z[pos]))\n"
                    "    expz = np.exp(z[~pos])\n"
                    "    out[~pos] = expz / (1 + expz)\n"
                    "    return out\n"
                    "def fit_logreg(X, y, lr=0.1, epochs=200, l2=0.0):\n"
                    "    X = np.hstack([np.ones((len(X), 1)), X])\n"
                    "    w = np.zeros(X.shape[1])\n"
                    "    for _ in range(epochs):\n"
                    "        p = sigmoid(X @ w)\n"
                    "        grad = X.T @ (p - y) / len(y) + l2 * w\n"
                    "        grad[0] -= l2 * w[0]  # do not regularise bias\n"
                    "        w -= lr * grad\n"
                    "    return w"
                ),
            },
            {
                "q": "Decision Tree Split with Gini / Entropy  -  Given a feature column and labels, find the best split threshold by minimising weighted Gini impurity (or maximising information gain). Foundation of every tree-based model used at Google and Microsoft.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Greedy Split + Impurity Function",
                "why": "Tree-split coding is asked in Google ranking and Microsoft fraud DS rounds  -  tests whether the candidate can implement Gini/Entropy correctly and reason about candidate-threshold scanning vs sorting tricks.",
                "key_points": [
                    "Gini: 1 - sum(p_c^2) over classes; Entropy: -sum(p_c * log2(p_c)).",
                    "Sort feature values once; iterate adjacent pairs as candidate thresholds  -  O(n log n).",
                    "Weighted impurity = (n_left * imp_left + n_right * imp_right) / n_total.",
                    "Skip splits where left or right is empty; tie-break by smallest threshold or highest gain.",
                    "Production: scikit-learn / LightGBM use histogram-based binning to scale to millions of rows.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def gini(y):\n"
                    "    if len(y) == 0: return 0.0\n"
                    "    _, counts = np.unique(y, return_counts=True)\n"
                    "    p = counts / counts.sum()\n"
                    "    return 1.0 - np.sum(p * p)\n"
                    "def best_split(x, y):\n"
                    "    order = np.argsort(x)\n"
                    "    x, y = x[order], y[order]\n"
                    "    n = len(y)\n"
                    "    best_gain, best_thr = 0.0, None\n"
                    "    parent = gini(y)\n"
                    "    for i in range(1, n):\n"
                    "        if x[i] == x[i-1]: continue\n"
                    "        thr = (x[i] + x[i-1]) / 2\n"
                    "        gl = gini(y[:i]); gr = gini(y[i:])\n"
                    "        wimp = (i * gl + (n - i) * gr) / n\n"
                    "        gain = parent - wimp\n"
                    "        if gain > best_gain:\n"
                    "            best_gain, best_thr = gain, thr\n"
                    "    return best_thr, best_gain"
                ),
            },
            {
                "q": "K-Nearest Neighbours from Scratch  -  Implement KNN classification supporting both Euclidean and Manhattan distance, with majority voting and tie-breaking by class label. Used as a baseline at Microsoft Bing image search.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "Distance + Top-K Heap",
                "why": "KNN appears as a warm-up at Google/MS ML rounds  -  tests distance-metric handling, vectorisation, and tie-breaking. Senior candidates extend it to ANN (FAISS) for embeddings.",
                "key_points": [
                    "Distance choices: Euclidean (sqrt of sum of squares), Manhattan (sum of abs), Cosine for embeddings.",
                    "Use np.argpartition for O(n) top-K instead of full O(n log n) sort.",
                    "Tie-breaking: lowest class label index, or weighted vote inversely proportional to distance.",
                    "Vectorise distance computation: ((X_train - x_query) ** 2).sum(axis=1) for Euclidean.",
                    "At scale, swap brute-force for ANN (FAISS HNSW / ScaNN) to get sub-linear query time.",
                ],
                "code": (
                    "import numpy as np\n"
                    "from collections import Counter\n"
                    "def knn_predict(X_train, y_train, X_test, k=5, metric='euclidean'):\n"
                    "    preds = []\n"
                    "    for x in X_test:\n"
                    "        diff = X_train - x\n"
                    "        if metric == 'euclidean':\n"
                    "            d = np.sqrt((diff * diff).sum(axis=1))\n"
                    "        else:\n"
                    "            d = np.abs(diff).sum(axis=1)\n"
                    "        idx = np.argpartition(d, k)[:k]\n"
                    "        votes = Counter(y_train[idx])\n"
                    "        preds.append(votes.most_common(1)[0][0])\n"
                    "    return np.array(preds)"
                ),
            },
            {
                "q": "Softmax + Cross-Entropy with Numerical Stability  -  Implement softmax(x) and cross-entropy(logits, y) safely for both single examples and mini-batches. Used in every classification head at Google / Microsoft.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Log-Sum-Exp Trick",
                "why": "Softmax / CE is the most common 'gotcha' in ML coding rounds  -  candidates routinely fail by computing exp() before subtracting the max, leading to overflow on large logits.",
                "key_points": [
                    "Stability trick: subtract row-wise max from logits before exp -> prevents overflow without changing the result.",
                    "Cross-entropy: -log(p_true). Combine softmax + CE into a single log-sum-exp form to avoid log(0).",
                    "Gradient (combined softmax-CE): dL/dlogits = p - one_hot(y) / batch_size  -  beautifully simple.",
                    "axis = -1 / keepdims = True for batched inputs.",
                    "Production: every framework's nn.CrossEntropyLoss expects raw logits, not softmax-ed probabilities, for this exact reason.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def softmax(x):\n"
                    "    x = x - x.max(axis=-1, keepdims=True)\n"
                    "    e = np.exp(x)\n"
                    "    return e / e.sum(axis=-1, keepdims=True)\n"
                    "def cross_entropy(logits, y):\n"
                    "    # logits: (B, C), y: (B,) integer class indices\n"
                    "    z = logits - logits.max(axis=1, keepdims=True)\n"
                    "    log_sum_exp = np.log(np.exp(z).sum(axis=1))\n"
                    "    log_probs   = z[np.arange(len(y)), y] - log_sum_exp\n"
                    "    return -log_probs.mean()"
                ),
            },
            {
                "q": "MinHash / LSH for Near-Duplicate Detection  -  Implement MinHash signatures and Locality-Sensitive Hashing to detect near-duplicate documents in sub-linear time. Used at Google Search / Microsoft Bing for deduplicating crawled pages.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Hashing + Banded LSH",
                "why": "Near-dup detection at web scale is impossible with brute-force pairwise Jaccard. MinHash + LSH is asked at Google for senior ML/Eng candidates and is foundational for retrieval systems.",
                "key_points": [
                    "Shingle: convert each document to a set of k-grams (e.g., 5-character windows).",
                    "MinHash: for each of K hash functions, signature[i] = min(h_i(shingle) for shingle in doc); estimated Jaccard = fraction of equal signature components.",
                    "LSH banding: split signature into b bands of r rows; documents that share any whole band are candidate pairs (P(collision) ~ 1 - (1 - s^r)^b for similarity s).",
                    "Tune (b, r) to target threshold s*; classic recipe: r = 5, b = 20 -> threshold ~ 0.5.",
                    "Production: datasketch library, Spark MinHashLSH, used to dedup CommonCrawl / training corpora for LLMs.",
                ],
                "code": (
                    "import random, hashlib\n"
                    "from collections import defaultdict\n"
                    "def shingles(doc, k=5):\n"
                    "    return {doc[i:i+k] for i in range(len(doc) - k + 1)}\n"
                    "def minhash_sig(shing, hashes):\n"
                    "    sig = []\n"
                    "    for seed in hashes:\n"
                    "        h = lambda s, sd=seed: int(hashlib.md5((str(sd) + s).encode()).hexdigest(), 16)\n"
                    "        sig.append(min(h(s) for s in shing))\n"
                    "    return sig\n"
                    "def lsh_candidates(sigs, b=20, r=5):\n"
                    "    buckets = defaultdict(list)\n"
                    "    for doc_id, sig in enumerate(sigs):\n"
                    "        for band in range(b):\n"
                    "            key = (band, tuple(sig[band*r:(band+1)*r]))\n"
                    "            buckets[key].append(doc_id)\n"
                    "    pairs = set()\n"
                    "    for docs in buckets.values():\n"
                    "        for i in range(len(docs)):\n"
                    "            for j in range(i+1, len(docs)):\n"
                    "                pairs.add((docs[i], docs[j]))\n"
                    "    return pairs"
                ),
            },
            {
                "q": "Scaled Dot-Product Attention from Scratch  -  Implement attention(Q, K, V) = softmax(Q @ K.T / sqrt(d_k)) @ V, with optional causal mask. The single most important primitive for any AI Engineer interview at Google / Microsoft in 2026.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Matrix Ops + Softmax + Mask",
                "why": "Attention is the Transformer kernel  -  AI Engineer candidates at Google DeepMind and Microsoft Research are expected to write it from scratch, including the causal mask used by all decoder LLMs (GPT, Gemini, Llama).",
                "key_points": [
                    "Scale by sqrt(d_k) to keep softmax gradients well-conditioned at large d_k.",
                    "Causal mask: upper-triangular -inf so position i only attends to j <= i.",
                    "Padding mask: zero attention to <pad> tokens by setting their logits to -inf.",
                    "Multi-head: split d_model into H heads, run attention independently, concat, project with W_O.",
                    "Memory: O(n^2) attention matrix is the bottleneck  -  Flash-Attention / streaming softmax reduce memory to O(n) for long contexts.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def softmax(x, axis=-1):\n"
                    "    x = x - x.max(axis=axis, keepdims=True)\n"
                    "    e = np.exp(x)\n"
                    "    return e / e.sum(axis=axis, keepdims=True)\n"
                    "def attention(Q, K, V, causal=False):\n"
                    "    d_k = Q.shape[-1]\n"
                    "    scores = Q @ K.swapaxes(-1, -2) / np.sqrt(d_k)\n"
                    "    if causal:\n"
                    "        n = scores.shape[-1]\n"
                    "        mask = np.triu(np.ones((n, n), dtype=bool), k=1)\n"
                    "        scores = np.where(mask, -1e9, scores)\n"
                    "    weights = softmax(scores, axis=-1)\n"
                    "    return weights @ V, weights"
                ),
            },
        ],
    },

    # ??????????????????????????????????????????????????????????
    {
        "title": "Section 3  -  SQL for Data Science & Analytics Engineering",
        "subtitle": "Window functions, CTEs, and analytical patterns asked in Google/Microsoft DS SQL rounds",
        "questions": [
            {
                "q": "Cohort Retention Analysis  -  Given a table of user signups and activity events, compute the 30-day, 60-day, and 90-day retention rate for each monthly signup cohort.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Date Arithmetic + Window / Cohort JOIN",
                "why": "Cohort retention is a canonical Google/Microsoft product analytics question  -  tests ability to define cohorts, align dates, and compute conditional activity rates.",
                "key_points": [
                    "Cohort = month of signup (DATE_TRUNC('month', signup_date)).",
                    "For each user, check if they have an event 30, 60, 90 days after signup.",
                    "LEFT JOIN activity on user_id; filter by DATEDIFF(event_date, signup_date) BETWEEN 1 AND 30.",
                    "GROUP BY cohort_month; retention_rate = COUNT(DISTINCT active_users) / COUNT(DISTINCT cohort_users).",
                    "Use a numbers/calendar table or cross join to generate all expected cohort-period combinations (avoids missing periods).",
                ],
                "code": (
                    "-- 30-day cohort retention\n"
                    "WITH cohorts AS (\n"
                    "    SELECT user_id,\n"
                    "           DATE_TRUNC('month', signup_date) AS cohort_month\n"
                    "    FROM users\n"
                    "),\n"
                    "activity_30 AS (\n"
                    "    SELECT DISTINCT a.user_id\n"
                    "    FROM events a\n"
                    "    JOIN users u ON a.user_id = u.user_id\n"
                    "    WHERE DATEDIFF(a.event_date, u.signup_date) BETWEEN 1 AND 30\n"
                    ")\n"
                    "SELECT c.cohort_month,\n"
                    "       COUNT(DISTINCT c.user_id)            AS cohort_size,\n"
                    "       COUNT(DISTINCT a.user_id)            AS retained_30d,\n"
                    "       ROUND(COUNT(DISTINCT a.user_id) * 100.0\n"
                    "             / COUNT(DISTINCT c.user_id), 2) AS retention_rate_30d\n"
                    "FROM cohorts c\n"
                    "LEFT JOIN activity_30 a ON c.user_id = a.user_id\n"
                    "GROUP BY c.cohort_month\n"
                    "ORDER BY c.cohort_month;"
                ),
            },
            {
                "q": "Funnel Drop-off Analysis  -  Given a table of user events (step_name, user_id, event_time), compute the conversion rate and drop-off rate at each step of a 5-step product funnel.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Conditional Aggregation + CASE WHEN",
                "why": "Funnel analysis is one of the most common DS SQL tasks at Google/Microsoft product teams  -  tests ability to compute sequential step completion counts efficiently.",
                "key_points": [
                    "Count distinct users who reached each step using SUM(CASE WHEN step = 'X' THEN 1 ELSE 0 END).",
                    "Ordered steps: user must complete step N before step N+1  -  use MIN(event_time) per step and ensure ordering.",
                    "Drop-off rate = (users_at_step_N - users_at_step_N+1) / users_at_step_N.",
                    "Use a single aggregation pass with CASE WHEN for each step  -  avoids multiple subqueries.",
                    "Extension: segment funnel by user cohort, device type, or acquisition channel.",
                ],
                "code": (
                    "WITH step_flags AS (\n"
                    "    SELECT user_id,\n"
                    "           MAX(CASE WHEN step_name = 'view_product'    THEN 1 ELSE 0 END) AS s1,\n"
                    "           MAX(CASE WHEN step_name = 'add_to_cart'     THEN 1 ELSE 0 END) AS s2,\n"
                    "           MAX(CASE WHEN step_name = 'checkout'        THEN 1 ELSE 0 END) AS s3,\n"
                    "           MAX(CASE WHEN step_name = 'payment'         THEN 1 ELSE 0 END) AS s4,\n"
                    "           MAX(CASE WHEN step_name = 'order_confirmed' THEN 1 ELSE 0 END) AS s5\n"
                    "    FROM events\n"
                    "    GROUP BY user_id\n"
                    ")\n"
                    "SELECT SUM(s1) AS view_product,\n"
                    "       SUM(s2) AS add_to_cart,\n"
                    "       SUM(s3) AS checkout,\n"
                    "       SUM(s4) AS payment,\n"
                    "       SUM(s5) AS order_confirmed,\n"
                    "       ROUND(SUM(s2)*100.0/NULLIF(SUM(s1),0),1) AS s1_to_s2_pct,\n"
                    "       ROUND(SUM(s5)*100.0/NULLIF(SUM(s1),0),1) AS overall_cvr_pct\n"
                    "FROM step_flags;"
                ),
            },
            {
                "q": "Session Detection with LAG (Sessionization)  -  Given a table of user page_view events ordered by timestamp, group them into sessions where a new session starts if the gap to the previous event exceeds 30 minutes.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "LAG + Cumulative SUM for Session ID",
                "why": "Sessionization is a fundamental analytics engineering task at Google Analytics, Microsoft Clarity, and similar tools. Tested in Google/Microsoft DS SQL rounds for senior candidates.",
                "key_points": [
                    "Use LAG(event_time) OVER (PARTITION BY user_id ORDER BY event_time) to get previous event time.",
                    "is_new_session = 1 if gap > 30 min (or first event for user); else 0.",
                    "session_id = SUM(is_new_session) OVER (PARTITION BY user_id ORDER BY event_time)  -  cumulative sum.",
                    "Group by (user_id, session_id) for session-level aggregations (duration, page count).",
                    "Edge case: single-event sessions  -  duration = 0; handle with COALESCE or MIN/MAX on event_time.",
                ],
                "code": (
                    "WITH gaps AS (\n"
                    "    SELECT user_id, event_time, page,\n"
                    "           LAG(event_time) OVER (PARTITION BY user_id ORDER BY event_time) AS prev_time\n"
                    "    FROM page_views\n"
                    "),\n"
                    "session_flags AS (\n"
                    "    SELECT *,\n"
                    "           CASE WHEN prev_time IS NULL\n"
                    "                  OR TIMESTAMPDIFF(MINUTE, prev_time, event_time) > 30\n"
                    "                THEN 1 ELSE 0 END AS is_new_session\n"
                    "    FROM gaps\n"
                    "),\n"
                    "sessions AS (\n"
                    "    SELECT *,\n"
                    "           SUM(is_new_session) OVER (\n"
                    "               PARTITION BY user_id ORDER BY event_time\n"
                    "           ) AS session_id\n"
                    "    FROM session_flags\n"
                    ")\n"
                    "SELECT user_id, session_id,\n"
                    "       MIN(event_time) AS session_start,\n"
                    "       MAX(event_time) AS session_end,\n"
                    "       COUNT(*)        AS page_views\n"
                    "FROM sessions\n"
                    "GROUP BY user_id, session_id;"
                ),
            },
            {
                "q": "Running Average of Model Evaluation Metrics  -  Given a table of daily model evaluation runs (run_date, model_id, f1_score), compute the 7-day rolling average F1 score per model to detect performance trends.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Window Function  -  ROWS BETWEEN",
                "why": "Model performance monitoring is a DS task at Google/Microsoft MLOps teams. Rolling average queries with ROWS BETWEEN are a core SQL interview topic.",
                "key_points": [
                    "ROWS BETWEEN 6 PRECEDING AND CURRENT ROW gives a 7-day rolling window.",
                    "PARTITION BY model_id ensures rolling average is per model, not across all models.",
                    "ORDER BY run_date is mandatory for ROWS BETWEEN to be meaningful.",
                    "Handle gaps in dates: if some days have no run, decide whether to skip or impute.",
                    "Extension: RANGE BETWEEN INTERVAL '6 DAY' PRECEDING AND CURRENT ROW for true date-range windows (PostgreSQL).",
                ],
                "code": (
                    "SELECT model_id, run_date, f1_score,\n"
                    "       ROUND(AVG(f1_score) OVER (\n"
                    "           PARTITION BY model_id\n"
                    "           ORDER BY run_date\n"
                    "           ROWS BETWEEN 6 PRECEDING AND CURRENT ROW\n"
                    "       ), 4) AS rolling_7d_avg_f1,\n"
                    "       COUNT(*) OVER (\n"
                    "           PARTITION BY model_id\n"
                    "           ORDER BY run_date\n"
                    "           ROWS BETWEEN 6 PRECEDING AND CURRENT ROW\n"
                    "       ) AS days_in_window\n"
                    "FROM model_evaluations\n"
                    "ORDER BY model_id, run_date;"
                ),
            },
            {
                "q": "Percentile Bucketing for Feature Distribution Analysis  -  Assign each user to a decile (10 equal percentile buckets) based on their total_spend. Used to compare model feature distributions across training and production data.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "NTILE / PERCENT_RANK Window Function",
                "why": "Distribution analysis is a core DS task for model drift detection and feature engineering. NTILE and PERCENT_RANK appear in Google/Microsoft SQL rounds for DS candidates.",
                "key_points": [
                    "NTILE(10): assigns each row to one of 10 equal-size buckets (deciles). Simple and interpretable.",
                    "PERCENT_RANK(): (rank-1)/(n-1)  -  gives percentile position from 0 to 1.",
                    "CUME_DIST(): cumulative distribution  -  fraction of rows <= current value.",
                    "WIDTH_BUCKET(value, min, max, num_buckets): arithmetic bucketing  -  equal-width (not equal-count) buckets.",
                    "DS use case: compare NTILE distribution between training and serving datasets to detect covariate shift.",
                ],
                "code": (
                    "SELECT user_id, total_spend,\n"
                    "       NTILE(10)      OVER (ORDER BY total_spend)       AS decile,\n"
                    "       NTILE(4)       OVER (ORDER BY total_spend)       AS quartile,\n"
                    "       ROUND(PERCENT_RANK() OVER (ORDER BY total_spend) * 100, 1) AS percentile_rank,\n"
                    "       ROUND(CUME_DIST()    OVER (ORDER BY total_spend) * 100, 1) AS cumulative_pct\n"
                    "FROM user_spend\n"
                    "ORDER BY total_spend;\n\n"
                    "-- Compare decile distribution: training vs. production\n"
                    "SELECT decile,\n"
                    "       SUM(CASE WHEN source='train' THEN 1 ELSE 0 END) AS train_count,\n"
                    "       SUM(CASE WHEN source='prod'  THEN 1 ELSE 0 END) AS prod_count\n"
                    "FROM (\n"
                    "    SELECT total_spend, source,\n"
                    "           NTILE(10) OVER (ORDER BY total_spend) AS decile\n"
                    "    FROM all_users_combined\n"
                    ") t\n"
                    "GROUP BY decile ORDER BY decile;"
                ),
            },
            {
                "q": "Churn Prediction Label Generation via Self-Join  -  Given a subscriptions table, write a query to label each subscriber as 'churned' if they did not renew within 30 days of their subscription end date.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Self-Join / LEFT JOIN + NULL check",
                "why": "Generating ground truth churn labels from transactional data is a standard DS data prep task. Tests ability to define churn precisely and handle time-based conditions in SQL.",
                "key_points": [
                    "Self-join subscriptions s1 (current) with s2 (next) on same user_id where s2.start_date is within 30 days of s1.end_date.",
                    "LEFT JOIN: users with no matching next subscription (s2.user_id IS NULL) are churned.",
                    "Handle overlapping subscriptions (upgrades): ensure s2.start_date > s1.end_date.",
                    "Edge case: users with an active subscription at query time  -  exclude from churn label (use CURRENT_DATE check).",
                    "Alternative: LAG/LEAD on ordered subscriptions per user  -  cleaner for complex subscription histories.",
                ],
                "code": (
                    "SELECT s1.user_id,\n"
                    "       s1.subscription_id,\n"
                    "       s1.end_date,\n"
                    "       CASE WHEN s2.user_id IS NULL THEN 1 ELSE 0 END AS is_churned\n"
                    "FROM subscriptions s1\n"
                    "LEFT JOIN subscriptions s2\n"
                    "    ON s1.user_id    = s2.user_id\n"
                    "   AND s2.start_date > s1.end_date\n"
                    "   AND DATEDIFF(s2.start_date, s1.end_date) <= 30\n"
                    "WHERE s1.end_date < CURRENT_DATE\n"
                    "ORDER BY s1.user_id, s1.end_date;"
                ),
            },
            {
                "q": "Recursive CTE for DAG Lineage Tracking  -  Given a pipeline_steps table with (step_id, parent_step_id), write a recursive CTE to find all ancestor steps for a given step  -  essential for ML pipeline lineage.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Recursive CTE",
                "why": "ML pipeline lineage and DAG traversal appear in Google Vertex AI and Microsoft Azure ML contexts. Recursive CTEs for tree/DAG traversal are tested in senior DS/DE SQL rounds.",
                "key_points": [
                    "Recursive CTE: anchor member selects the starting node; recursive member joins back to the CTE itself.",
                    "WITH RECURSIVE (PostgreSQL) or WITH (SQL Server / BigQuery support recursion via WITH).",
                    "Track depth column to detect cycles (max depth guard or CYCLE detection in PostgreSQL 14+).",
                    "Collect full ancestry path as array/string  -  useful for lineage display.",
                    "Performance: recursive CTEs can be expensive for deep DAGs; index on parent_step_id is critical.",
                ],
                "code": (
                    "-- PostgreSQL / BigQuery syntax\n"
                    "WITH RECURSIVE lineage AS (\n"
                    "    -- Anchor: the step we want ancestors for\n"
                    "    SELECT step_id, parent_step_id, step_name, 0 AS depth,\n"
                    "           ARRAY[step_id] AS path\n"
                    "    FROM pipeline_steps\n"
                    "    WHERE step_id = :target_step_id\n\n"
                    "    UNION ALL\n\n"
                    "    -- Recursive: walk up to parent\n"
                    "    SELECT ps.step_id, ps.parent_step_id, ps.step_name,\n"
                    "           l.depth + 1,\n"
                    "           l.path || ps.step_id\n"
                    "    FROM pipeline_steps ps\n"
                    "    JOIN lineage l ON ps.step_id = l.parent_step_id\n"
                    "    WHERE l.depth < 50  -- cycle guard\n"
                    ")\n"
                    "SELECT step_id, step_name, depth, path\n"
                    "FROM lineage\n"
                    "ORDER BY depth DESC;"
                ),
            },
            {
                "q": "Deduplication Before Model Training  -  Given a raw_features table that may contain duplicate rows per (user_id, date), write a query to deduplicate by keeping the most recent record per user per day before feeding into model training.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "ROW_NUMBER deduplication",
                "why": "Deduplication is a critical data quality step before model training. Failing to deduplicate inflates training data size and biases models. Google/Microsoft DS rounds test this as a practical data engineering problem.",
                "key_points": [
                    "ROW_NUMBER() OVER (PARTITION BY user_id, date ORDER BY updated_at DESC) AS rn.",
                    "Filter WHERE rn = 1 to keep only the most recent record per group.",
                    "Alternative: GROUP BY with MAX(updated_at) then re-join to get full row  -  less clean.",
                    "QUALIFY clause (BigQuery, Snowflake): QUALIFY ROW_NUMBER() OVER (...) = 1  -  avoids subquery.",
                    "Production: add dedup step as a dbt model or Spark DataFrame dropDuplicates() in pipeline.",
                ],
                "code": (
                    "-- Standard SQL (works in most databases)\n"
                    "SELECT *\n"
                    "FROM (\n"
                    "    SELECT *,\n"
                    "           ROW_NUMBER() OVER (\n"
                    "               PARTITION BY user_id, feature_date\n"
                    "               ORDER BY updated_at DESC\n"
                    "           ) AS rn\n"
                    "    FROM raw_features\n"
                    ") t\n"
                    "WHERE rn = 1;\n\n"
                    "-- BigQuery / Snowflake: QUALIFY (no subquery needed)\n"
                    "SELECT *\n"
                    "FROM raw_features\n"
                    "QUALIFY ROW_NUMBER() OVER (\n"
                    "    PARTITION BY user_id, feature_date\n"
                    "    ORDER BY updated_at DESC\n"
                    ") = 1;"
                ),
            },
            {
                "q": "Distribution Shift Detection in SQL  -  Write a query to compute the Kullback-Leibler (KL) divergence approximation between the distribution of a feature in training vs. production data using bucketed probabilities.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "CTE + Bucket JOIN + Log Arithmetic",
                "why": "Data drift detection is a key MLOps competency tested at senior Google/Microsoft DS levels. Computing PSI or KL divergence in SQL demonstrates both statistical knowledge and SQL engineering skill.",
                "key_points": [
                    "Bucket both distributions into N equal-width bins using NTILE(20) or WIDTH_BUCKET.",
                    "Compute probability P(bucket) = count_in_bucket / total for each dataset.",
                    "KL(P||Q) = sum(P * log(P/Q)) over all buckets  -  use Laplace smoothing (+epsilon) for zero buckets.",
                    "PSI (Population Stability Index) = sum((P-Q) * log(P/Q))  -  commonly used metric; PSI > 0.2 = significant shift.",
                    "Production: run as a scheduled query on new data batch; alert if PSI exceeds threshold.",
                ],
                "code": (
                    "WITH bucketed AS (\n"
                    "    SELECT source, NTILE(20) OVER (ORDER BY feature_value) AS bucket\n"
                    "    FROM (\n"
                    "        SELECT 'train' AS source, feature_value FROM training_data\n"
                    "        UNION ALL\n"
                    "        SELECT 'prod',             feature_value FROM production_data\n"
                    "    ) combined\n"
                    "),\n"
                    "dist AS (\n"
                    "    SELECT source, bucket,\n"
                    "           COUNT(*) * 1.0 / SUM(COUNT(*)) OVER (PARTITION BY source) AS prob\n"
                    "    FROM bucketed\n"
                    "    GROUP BY source, bucket\n"
                    "),\n"
                    "pivoted AS (\n"
                    "    SELECT bucket,\n"
                    "           MAX(CASE WHEN source='train' THEN prob ELSE 0.001 END) AS p_train,\n"
                    "           MAX(CASE WHEN source='prod'  THEN prob ELSE 0.001 END) AS p_prod\n"
                    "    FROM dist GROUP BY bucket\n"
                    ")\n"
                    "SELECT ROUND(SUM((p_train - p_prod) * LN(p_train / p_prod)), 4) AS psi\n"
                    "FROM pivoted;"
                ),
            },
            {
                "q": "Feature Pair Correlation via Cross-Join Aggregation  -  Write a SQL query to compute the Pearson correlation coefficient between every pair of numeric features in a wide feature table. Used in feature selection and multicollinearity detection.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "CROSS JOIN + Aggregation",
                "why": "Computing pairwise feature correlations at scale in SQL is tested at Microsoft data engineering rounds. Demonstrates ability to implement statistical formulas in SQL without Python.",
                "key_points": [
                    "UNPIVOT (or UNION ALL) to convert wide feature table to long format: (user_id, feature_name, value).",
                    "CROSS JOIN features to themselves to form all pairs (f1.name, f2.name).",
                    "Pearson r = (?xy - n*x?*?) / sqrt((?x -  - n*x? - ) * (?y -  - n*? - ))  -  compute via SUM aggregations.",
                    "Filter pairs where feature1 < feature2 to avoid duplicates.",
                    "Production alternative: Python pandas.corr() or PySpark corr() for wide datasets  -  SQL approach works for narrow tables.",
                ],
                "code": (
                    "-- Assumes long-format: (user_id, feature_name, value)\n"
                    "WITH stats AS (\n"
                    "    SELECT feature_name,\n"
                    "           COUNT(*)   AS n,\n"
                    "           AVG(value) AS mean_x,\n"
                    "           SUM(value * value) AS sum_sq\n"
                    "    FROM features_long\n"
                    "    GROUP BY feature_name\n"
                    "),\n"
                    "pairs AS (\n"
                    "    SELECT a.user_id, a.feature_name AS f1, a.value AS v1,\n"
                    "                      b.feature_name AS f2, b.value AS v2\n"
                    "    FROM features_long a\n"
                    "    JOIN features_long b ON a.user_id = b.user_id AND a.feature_name < b.feature_name\n"
                    ")\n"
                    "SELECT p.f1, p.f2,\n"
                    "       ROUND(\n"
                    "         (SUM(p.v1 * p.v2) - COUNT(*) * s1.mean_x * s2.mean_x) /\n"
                    "         NULLIF(SQRT((s1.sum_sq - COUNT(*)*s1.mean_x*s1.mean_x) *\n"
                    "                     (s2.sum_sq - COUNT(*)*s2.mean_x*s2.mean_x)), 0)\n"
                    "       , 4) AS pearson_r\n"
                    "FROM pairs p\n"
                    "JOIN stats s1 ON p.f1 = s1.feature_name\n"
                    "JOIN stats s2 ON p.f2 = s2.feature_name\n"
                    "GROUP BY p.f1, p.f2, s1.mean_x, s2.mean_x, s1.sum_sq, s2.sum_sq\n"
                    "ORDER BY ABS(pearson_r) DESC;"
                ),
            },
            # ---- Easy warm-ups (Day 4) ----
            {
                "q": "Nth Highest Salary  -  Write a SQL query to get the Nth highest salary from an Employee(id, salary) table. Return NULL if it does not exist. Single most-asked SQL warm-up at every Microsoft / Google DS phone screen.",
                "leetcode": "https://leetcode.com/problems/nth-highest-salary/",
                "difficulty": "Easy",
                "pattern": "DENSE_RANK / DISTINCT + LIMIT",
                "why": "Tests two things at once: (1) handling duplicate salaries (DENSE_RANK vs ROW_NUMBER); (2) the NULL-when-not-exists requirement that trips up candidates who use LIMIT alone.",
                "key_points": [
                    "DENSE_RANK handles ties cleanly  -  two #1 salaries should both be rank 1, not 1 and 2.",
                    "DISTINCT + ORDER BY + LIMIT 1 OFFSET N-1 also works  -  but trickier inside a function returning a scalar.",
                    "Wrap in (SELECT ... LIMIT 1) so the query returns NULL on empty result instead of zero rows.",
                    "Edge cases: N <= 0 -> NULL; N > number of distinct salaries -> NULL.",
                    "DS context: trivial alone, but the same pattern (Nth most engaged user, Nth top product) is everywhere in product analytics.",
                ],
                "code": (
                    "-- Standard SQL\n"
                    "SELECT (\n"
                    "  SELECT DISTINCT salary\n"
                    "  FROM   employee\n"
                    "  ORDER  BY salary DESC\n"
                    "  LIMIT  1 OFFSET :N - 1\n"
                    ") AS nth_salary;\n\n"
                    "-- DENSE_RANK form (works in BigQuery / Snowflake)\n"
                    "WITH ranked AS (\n"
                    "  SELECT salary, DENSE_RANK() OVER (ORDER BY salary DESC) AS rk\n"
                    "  FROM   employee\n"
                    ")\n"
                    "SELECT MAX(salary) AS nth_salary FROM ranked WHERE rk = :N;"
                ),
            },
            {
                "q": "Find Duplicates in a Table  -  Given a table users(email, ...), return all email addresses that appear more than once. Quintessential GROUP BY + HAVING question that gates every analytics SQL screen.",
                "leetcode": "https://leetcode.com/problems/duplicate-emails/",
                "difficulty": "Easy",
                "pattern": "GROUP BY + HAVING",
                "why": "Detecting duplicates is a daily DS task during data quality audits. Failing this signals weak SQL fundamentals and immediately disqualifies mid-level candidates.",
                "key_points": [
                    "GROUP BY email; HAVING COUNT(*) > 1.",
                    "Note: WHERE filters rows BEFORE aggregation; HAVING filters AFTER  -  cannot use WHERE COUNT(*) > 1.",
                    "To return all duplicate ROWS (not just keys), use COUNT(*) OVER (PARTITION BY email) > 1 with a window function.",
                    "Case-insensitive duplicates: GROUP BY LOWER(TRIM(email)).",
                    "Production: dbt unique tests, Great Expectations expect_column_values_to_be_unique.",
                ],
                "code": (
                    "-- Distinct duplicate emails\n"
                    "SELECT email\n"
                    "FROM   users\n"
                    "GROUP  BY email\n"
                    "HAVING COUNT(*) > 1;\n\n"
                    "-- All duplicate rows (keep every offending record)\n"
                    "SELECT *\n"
                    "FROM   (SELECT u.*, COUNT(*) OVER (PARTITION BY email) AS c FROM users u) t\n"
                    "WHERE  c > 1;"
                ),
            },
            {
                "q": "Department Top 3 Salaries  -  Given Employee(id, name, salary, dept_id) and Department(id, name), return each department's top 3 highest-paid employees. Variant of the canonical 'top-N per group' Google product analytics question.",
                "leetcode": "https://leetcode.com/problems/department-top-three-salaries/",
                "difficulty": "Easy",
                "pattern": "DENSE_RANK + Window PARTITION",
                "why": "Top-N per group is the most common SQL pattern in DS interviews. Tests choosing between RANK / DENSE_RANK / ROW_NUMBER  -  a difference that matters in production reporting.",
                "key_points": [
                    "DENSE_RANK to keep ties (two co-top-3 employees); ROW_NUMBER if you need exactly N rows.",
                    "PARTITION BY dept_id, ORDER BY salary DESC.",
                    "Filter the window result with a subquery (or QUALIFY in BigQuery / Snowflake).",
                    "Join with department to surface the department name.",
                    "Performance: index on (dept_id, salary DESC) helps the planner; otherwise a sort scan over all employees.",
                ],
                "code": (
                    "WITH ranked AS (\n"
                    "  SELECT e.*, d.name AS dept_name,\n"
                    "         DENSE_RANK() OVER (PARTITION BY e.dept_id ORDER BY e.salary DESC) AS rk\n"
                    "  FROM   employee e\n"
                    "  JOIN   department d ON e.dept_id = d.id\n"
                    ")\n"
                    "SELECT dept_name, name, salary\n"
                    "FROM   ranked\n"
                    "WHERE  rk <= 3\n"
                    "ORDER  BY dept_name, salary DESC;"
                ),
            },
            {
                "q": "Active Customers per Month  -  Given orders(customer_id, order_ts), count distinct active customers for every month in the past 12 months. Used in monthly active user (MAU) reporting at every product company.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "DATE_TRUNC + COUNT(DISTINCT)",
                "why": "MAU computation is the very first SQL exercise on Google product DS take-homes. Tests time-bucketing fluency and DISTINCT semantics.",
                "key_points": [
                    "DATE_TRUNC('month', order_ts) buckets timestamps to the first of the month.",
                    "COUNT(DISTINCT customer_id) per month for active uniques (vs total orders).",
                    "Restrict to last 12 months: WHERE order_ts >= DATE_TRUNC('month', CURRENT_DATE) - INTERVAL '11 months'.",
                    "If months can have zero customers, generate a calendar series and LEFT JOIN  -  see gap-fill question.",
                    "BigQuery syntax: TIMESTAMP_TRUNC(order_ts, MONTH).",
                ],
                "code": (
                    "SELECT DATE_TRUNC('month', order_ts)        AS month,\n"
                    "       COUNT(DISTINCT customer_id)          AS mau\n"
                    "FROM   orders\n"
                    "WHERE  order_ts >= DATE_TRUNC('month', CURRENT_DATE) - INTERVAL '11 months'\n"
                    "GROUP  BY 1\n"
                    "ORDER  BY 1;"
                ),
            },
            {
                "q": "Day-of-Week Aggregation  -  For an events(user_id, event_ts) table, count the number of events that happen on each day of the week (Mon-Sun) over the last 90 days. Used to surface usage seasonality for product reviews.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "EXTRACT / DATE_PART",
                "why": "Asked in Microsoft DS rounds to test fluency with date functions across dialects (PostgreSQL, BigQuery, Snowflake). Mishandling timezone is a common slip.",
                "key_points": [
                    "EXTRACT(DOW FROM event_ts) returns 0=Sunday in Postgres, 1=Sunday in BigQuery  -  watch the dialect.",
                    "FORMAT_DATE('%A', event_ts) (BigQuery) returns the weekday name directly.",
                    "Convert to user timezone with AT TIME ZONE 'user_tz' before extracting.",
                    "GROUP BY ordering: explicitly ORDER BY weekday-number, not the name (else you get alphabetical).",
                    "Extension: hour-of-day heatmap = EXTRACT(HOUR FROM event_ts), GROUP BY 1, 2.",
                ],
                "code": (
                    "-- Postgres / Snowflake\n"
                    "SELECT EXTRACT(DOW FROM event_ts) AS dow_num,\n"
                    "       TO_CHAR(event_ts, 'Day')  AS dow_name,\n"
                    "       COUNT(*)                  AS event_count\n"
                    "FROM   events\n"
                    "WHERE  event_ts >= CURRENT_DATE - INTERVAL '90 days'\n"
                    "GROUP  BY 1, 2\n"
                    "ORDER  BY 1;"
                ),
            },
            # ---- Mediums (Day 4 cont.) ----
            {
                "q": "Median Order Value per User  -  Given orders(user_id, amount), compute each user's median order value. Used for robust segmentation when mean-based segments are skewed by whales.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "PERCENTILE_CONT / Window Median",
                "why": "Median is more robust than mean for monetary distributions. Senior DS candidates must know both the dialect-specific PERCENTILE_CONT and the manual NTILE-style fallback for engines that lack it.",
                "key_points": [
                    "PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY amount) (Postgres / Oracle / Snowflake).",
                    "BigQuery: APPROX_QUANTILES(amount, 100)[OFFSET(50)] for an O(log n) approximate.",
                    "Manual: average of middle one or two rows using ROW_NUMBER + COUNT.",
                    "Beware: PERCENTILE_CONT is not an aggregate in MySQL  -  needs windowed form or self-join trick.",
                    "DS use: customer-segment robust statistic, latency P50, fairness audits across cohorts.",
                ],
                "code": (
                    "-- Postgres / Snowflake\n"
                    "SELECT user_id,\n"
                    "       PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY amount) AS median_amount\n"
                    "FROM   orders\n"
                    "GROUP  BY user_id;\n\n"
                    "-- Manual fallback (works in MySQL)\n"
                    "WITH r AS (\n"
                    "  SELECT user_id, amount,\n"
                    "         ROW_NUMBER() OVER (PARTITION BY user_id ORDER BY amount) AS rn,\n"
                    "         COUNT(*)    OVER (PARTITION BY user_id)                  AS c\n"
                    "  FROM   orders\n"
                    ")\n"
                    "SELECT user_id, AVG(amount) AS median_amount\n"
                    "FROM   r\n"
                    "WHERE  rn IN (FLOOR((c+1)/2), CEIL((c+1)/2))\n"
                    "GROUP  BY user_id;"
                ),
            },
            {
                "q": "Month-over-Month Growth Percentage  -  Given monthly_revenue(month, revenue), compute MoM growth % per month using a window function. Standard Google/Microsoft analytics SQL question.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "LAG Window Function",
                "why": "MoM / WoW / YoY computations are the most common DS reporting task. Tests LAG fluency and division-by-zero handling.",
                "key_points": [
                    "LAG(revenue) OVER (ORDER BY month) gives previous-period value.",
                    "Growth % = (cur - prev) / NULLIF(prev, 0) * 100  -  NULLIF prevents division by zero.",
                    "First month: LAG returns NULL -> growth NULL (correct behaviour, not 0).",
                    "Add PARTITION BY product_id for per-product MoM in a multi-line table.",
                    "BigQuery: LAG works the same; for huge tables, pre-aggregate with DATE_TRUNC before LAG.",
                ],
                "code": (
                    "SELECT month,\n"
                    "       revenue,\n"
                    "       LAG(revenue) OVER (ORDER BY month)                                AS prev_revenue,\n"
                    "       ROUND( (revenue - LAG(revenue) OVER (ORDER BY month))\n"
                    "              / NULLIF(LAG(revenue) OVER (ORDER BY month), 0) * 100\n"
                    "            , 2) AS mom_growth_pct\n"
                    "FROM   monthly_revenue\n"
                    "ORDER  BY month;"
                ),
            },
            {
                "q": "Top-N Products per Category with ROW_NUMBER  -  Given products(id, name, category, sales), return the top 5 best-selling products in each category. Differs from DENSE_RANK because we want exactly 5 per category, no ties.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "ROW_NUMBER + Window PARTITION",
                "why": "Asked in Google Shopping / Microsoft Bing rounds. Forces candidates to articulate the difference between ROW_NUMBER, RANK, and DENSE_RANK and pick the right one for the requirement.",
                "key_points": [
                    "ROW_NUMBER assigns 1..N with no ties; RANK skips numbers after ties; DENSE_RANK does not skip.",
                    "Tie-break with secondary ORDER BY (e.g., id DESC) for deterministic results.",
                    "Filter rn <= 5 in outer query (or QUALIFY in BigQuery / Snowflake).",
                    "When categories are imbalanced, RN gives exactly 5 per category; DENSE_RANK could give more or fewer.",
                    "Performance: composite index (category, sales DESC, id DESC) makes the window an index range scan.",
                ],
                "code": (
                    "WITH r AS (\n"
                    "  SELECT p.*, ROW_NUMBER() OVER (\n"
                    "                  PARTITION BY category\n"
                    "                  ORDER BY sales DESC, id DESC\n"
                    "                ) AS rn\n"
                    "  FROM   products p\n"
                    ")\n"
                    "SELECT id, name, category, sales\n"
                    "FROM   r\n"
                    "WHERE  rn <= 5\n"
                    "ORDER  BY category, sales DESC;"
                ),
            },
            {
                "q": "Pivot via Conditional Aggregation  -  Given pageviews(page, day, views), return a wide table with one row per page and one column per day-of-week (Mon-Sun). Used in dashboards that display engagement matrices.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "CASE WHEN + GROUP BY",
                "why": "Most engines lack a native PIVOT or only support a limited form. Microsoft DS interviews test whether candidates can roll their own with CASE WHEN.",
                "key_points": [
                    "SUM(CASE WHEN dow = 'Mon' THEN views ELSE 0 END) AS mon_views  -  one CASE per output column.",
                    "GROUP BY page; one row per page in the pivoted result.",
                    "BigQuery / Snowflake have native PIVOT operator; older Postgres has crosstab() in the tablefunc extension.",
                    "Reverse direction (UNPIVOT): SELECT key, FROM (UNION ALL of one SELECT per column).",
                    "DS use: wide-format feature tables for tree models, dashboard heatmaps.",
                ],
                "code": (
                    "SELECT page,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=1 THEN views ELSE 0 END) AS mon,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=2 THEN views ELSE 0 END) AS tue,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=3 THEN views ELSE 0 END) AS wed,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=4 THEN views ELSE 0 END) AS thu,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=5 THEN views ELSE 0 END) AS fri,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=6 THEN views ELSE 0 END) AS sat,\n"
                    "       SUM(CASE WHEN EXTRACT(DOW FROM day)=0 THEN views ELSE 0 END) AS sun\n"
                    "FROM   pageviews\n"
                    "GROUP  BY page;"
                ),
            },
            {
                "q": "Calendar Gap-Fill (Generate Series)  -  Given an orders table with sparse dates, produce a daily revenue table for the last 30 days with zero rows where no orders occurred. Critical for time-series feature engineering.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "generate_series + LEFT JOIN",
                "why": "Sparse-to-dense transformation is required for any time-series ML feature pipeline. Failing to gap-fill creates leakage and biased rolling-window features.",
                "key_points": [
                    "Postgres: generate_series(start, end, '1 day'::interval) creates the calendar.",
                    "BigQuery: GENERATE_DATE_ARRAY(start, end) + UNNEST.",
                    "LEFT JOIN orders aggregated by day onto the calendar; COALESCE NULL revenue to 0.",
                    "Without gap-fill, a 7-day rolling SUM silently undercounts; rolling AVG overstates.",
                    "Production: incrementalised in dbt with date_spine macro.",
                ],
                "code": (
                    "WITH calendar AS (\n"
                    "  SELECT generate_series(\n"
                    "           CURRENT_DATE - INTERVAL '29 days',\n"
                    "           CURRENT_DATE,\n"
                    "           INTERVAL '1 day'\n"
                    "         )::date AS day\n"
                    "), daily AS (\n"
                    "  SELECT DATE(order_ts) AS day, SUM(amount) AS revenue\n"
                    "  FROM   orders\n"
                    "  WHERE  order_ts >= CURRENT_DATE - INTERVAL '29 days'\n"
                    "  GROUP  BY 1\n"
                    ")\n"
                    "SELECT c.day, COALESCE(d.revenue, 0) AS revenue\n"
                    "FROM   calendar c\n"
                    "LEFT   JOIN daily d ON c.day = d.day\n"
                    "ORDER  BY c.day;"
                ),
            },
            # ---- Hards (Day 5) ----
            {
                "q": "Consecutive Event Pattern (3+ in a Row)  -  Given user_actions(user_id, action_ts, action), find users who performed 'login' three or more times in a row (without any other action in between). Common at Microsoft Bing Ads for bot-pattern detection.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Islands & Gaps / MATCH_RECOGNIZE",
                "why": "Sequence pattern matching in SQL is the most under-taught topic and a senior-level differentiator at Google/Microsoft. Tests the islands-and-gaps trick or the MATCH_RECOGNIZE clause.",
                "key_points": [
                    "Trick: ROW_NUMBER over all events minus ROW_NUMBER over only 'login' events  -  consecutive logins share the same difference.",
                    "GROUP BY (user_id, action, diff) and HAVING COUNT(*) >= 3 to keep streaks of length 3+.",
                    "Snowflake / Oracle have MATCH_RECOGNIZE: PATTERN (LOGIN{3,}) OVER (PARTITION BY user_id ORDER BY action_ts).",
                    "Edge case: define 'in a row' carefully  -  same user, ordered by time, with no other action interleaved.",
                    "Production: this is exactly how funnel detection, bot detection, and login-burst analytics are computed.",
                ],
                "code": (
                    "-- Islands-and-gaps trick (portable)\n"
                    "WITH numbered AS (\n"
                    "  SELECT user_id, action, action_ts,\n"
                    "         ROW_NUMBER() OVER (PARTITION BY user_id ORDER BY action_ts) AS rn_all,\n"
                    "         ROW_NUMBER() OVER (PARTITION BY user_id, action ORDER BY action_ts) AS rn_act\n"
                    "  FROM   user_actions\n"
                    "), runs AS (\n"
                    "  SELECT user_id, action, COUNT(*) AS streak,\n"
                    "         MIN(action_ts) AS streak_start, MAX(action_ts) AS streak_end\n"
                    "  FROM   numbered\n"
                    "  GROUP  BY user_id, action, (rn_all - rn_act)\n"
                    ")\n"
                    "SELECT DISTINCT user_id\n"
                    "FROM   runs\n"
                    "WHERE  action = 'login' AND streak >= 3;"
                ),
            },
            {
                "q": "Approximate Median on a 1B-Row Table  -  Compute the median latency of API requests over a 1-billion-row table without sorting all rows. Used at Google to monitor P50 latency on streaming logs.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Histogram Bucketing + Cumulative Sum",
                "why": "Exact PERCENTILE_CONT scans all rows  -  prohibitive at billions. Senior DS candidates must propose approximate algorithms (t-digest, histogram-based) and trade-offs in error vs cost.",
                "key_points": [
                    "Bucket the metric into N fixed-width or log-spaced bins; count rows per bin (cheap, parallelisable).",
                    "Compute cumulative count; the bin containing cumulative count >= total/2 is the median bucket.",
                    "Linear-interpolate within the bucket for sub-bin precision.",
                    "BigQuery: APPROX_QUANTILES is t-digest under the hood, ~1% error at 1B rows.",
                    "Streaming: t-digest / HDR-Histogram libraries give bounded-error percentiles in O(log n) memory.",
                ],
                "code": (
                    "-- Histogram-based approx median (1ms bucket width, 0..10s range)\n"
                    "WITH binned AS (\n"
                    "  SELECT FLOOR(latency_ms) AS bucket, COUNT(*) AS c\n"
                    "  FROM   api_requests\n"
                    "  GROUP  BY 1\n"
                    "), cum AS (\n"
                    "  SELECT bucket, c,\n"
                    "         SUM(c) OVER (ORDER BY bucket) AS cum_c,\n"
                    "         SUM(c) OVER ()                AS total\n"
                    "  FROM   binned\n"
                    ")\n"
                    "SELECT MIN(bucket) AS approx_median_ms\n"
                    "FROM   cum\n"
                    "WHERE  cum_c >= total / 2;\n\n"
                    "-- BigQuery one-liner (t-digest)\n"
                    "SELECT APPROX_QUANTILES(latency_ms, 100)[OFFSET(50)] AS p50_ms\n"
                    "FROM   api_requests;"
                ),
            },
        ],
    },

    # ??????????????????????????????????????????????????????????
    {
        "title": "Section 4  -  Statistics & Probability Coding",
        "subtitle": "Implement statistical concepts in Python  -  common in Google Brain / DeepMind and Microsoft Research screening rounds",
        "questions": [
            {
                "q": "Central Limit Theorem Simulation  -  Write a Python simulation that demonstrates the CLT: show that the distribution of sample means converges to normal regardless of the underlying population distribution.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "Monte Carlo Simulation",
                "why": "The CLT is the foundation of A/B testing and hypothesis testing. Google/Microsoft DS interviews verify that candidates can connect mathematical concepts to simulation.",
                "key_points": [
                    "Sample repeatedly from a non-normal distribution (e.g., exponential, uniform, Poisson).",
                    "Compute sample mean for each repetition; collect into distribution of means.",
                    "As sample size n increases, the distribution of means approaches N(?, ? - /n).",
                    "Rule of thumb: CLT approximation reliable for n >= 30 for most distributions.",
                    "Practical implication: justifies using z-test and t-test for large A/B experiment sample sizes.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def demonstrate_clt(dist_fn, n_samples=1000, n_experiments=5000):\n"
                    "    sample_means = []\n"
                    "    for _ in range(n_experiments):\n"
                    "        sample = dist_fn(n_samples)\n"
                    "        sample_means.append(np.mean(sample))\n"
                    "    sample_means = np.array(sample_means)\n"
                    "    return {\n"
                    "        'mean_of_means':   round(float(np.mean(sample_means)), 4),\n"
                    "        'std_of_means':    round(float(np.std(sample_means)), 4),\n"
                    "        'theoretical_std': round(float(np.std(dist_fn(100000)) / np.sqrt(n_samples)), 4)\n"
                    "    }\n\n"
                    "# Example: exponential distribution (skewed, non-normal)\n"
                    "result = demonstrate_clt(lambda n: np.random.exponential(scale=2, size=n))\n"
                    "print(result)"
                ),
            },
            {
                "q": "Monte Carlo Confidence Interval  -  Use bootstrap resampling to compute a 95% confidence interval for the median of a dataset. Used when the analytical CI formula is unavailable or assumptions are violated.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Bootstrap Resampling",
                "why": "Bootstrap CIs are widely used at Google/Microsoft for A/B test analysis when parametric assumptions fail (e.g., revenue per user). Tests statistical thinking and simulation coding.",
                "key_points": [
                    "Bootstrap: resample with replacement B times (typically B=10000); compute statistic each time.",
                    "Percentile method: CI = (2.5th percentile, 97.5th percentile) of bootstrap distribution.",
                    "BCa (bias-corrected accelerated) method: more accurate for skewed distributions.",
                    "Bootstrap is non-parametric  -  no distributional assumptions required.",
                    "Extension: bootstrap for difference in medians (A/B test)  -  compute delta for each bootstrap sample.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def bootstrap_ci(data, statistic_fn=np.median, n_boot=10000, ci=0.95):\n"
                    "    data = np.array(data)\n"
                    "    boot_stats = [\n"
                    "        statistic_fn(np.random.choice(data, size=len(data), replace=True))\n"
                    "        for _ in range(n_boot)\n"
                    "    ]\n"
                    "    alpha = (1 - ci) / 2\n"
                    "    lower = np.percentile(boot_stats, alpha * 100)\n"
                    "    upper = np.percentile(boot_stats, (1 - alpha) * 100)\n"
                    "    return {\n"
                    "        'point_estimate': round(statistic_fn(data), 4),\n"
                    "        'ci_lower': round(lower, 4),\n"
                    "        'ci_upper': round(upper, 4),\n"
                    "        'ci_level': ci\n"
                    "    }"
                ),
            },
            {
                "q": "Bayesian Update (Beta-Binomial Model)  -  Implement a Bayesian A/B test where you update the prior belief about conversion rates as new data arrives. Compute the probability that variant B beats variant A.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Bayesian Inference / Conjugate Prior",
                "why": "Bayesian A/B testing is used at Google and Microsoft as an alternative to frequentist approaches  -  avoids p-hacking and allows early stopping. Demonstrates statistical depth.",
                "key_points": [
                    "Prior: Beta(?, ?)  -  uninformative prior: Beta(1, 1) = Uniform(0, 1).",
                    "Posterior update: Beta(? + successes, ? + failures)  -  conjugate prior for Bernoulli.",
                    "P(B > A): simulate samples from both posteriors; fraction where B_sample > A_sample.",
                    "Credible interval: the 95% HDI (Highest Density Interval) from the posterior Beta distribution.",
                    "Advantage: probability of superiority is directly interpretable; no multiple testing correction needed.",
                ],
                "code": (
                    "import numpy as np\n"
                    "from scipy.stats import beta as beta_dist\n"
                    "def bayesian_ab_test(conv_a, total_a, conv_b, total_b,\n"
                    "                     prior_alpha=1, prior_beta=1, n_samples=100000):\n"
                    "    post_a = beta_dist(prior_alpha + conv_a,\n"
                    "                       prior_beta  + total_a - conv_a)\n"
                    "    post_b = beta_dist(prior_alpha + conv_b,\n"
                    "                       prior_beta  + total_b - conv_b)\n"
                    "    samples_a = post_a.rvs(n_samples)\n"
                    "    samples_b = post_b.rvs(n_samples)\n"
                    "    prob_b_wins = (samples_b > samples_a).mean()\n"
                    "    return {\n"
                    "        'prob_B_beats_A':    round(float(prob_b_wins), 4),\n"
                    "        'posterior_mean_A':  round(float(post_a.mean()), 4),\n"
                    "        'posterior_mean_B':  round(float(post_b.mean()), 4),\n"
                    "        'ci_95_A': [round(x, 4) for x in post_a.interval(0.95)],\n"
                    "        'ci_95_B': [round(x, 4) for x in post_b.interval(0.95)]\n"
                    "    }"
                ),
            },
            {
                "q": "Expected Value and Variance from First Principles  -  Given a discrete probability distribution as a dict {outcome: probability}, compute E[X], Var[X], and E[g(X)] for a custom function g. Used in recommendation reward modeling.",
                "leetcode": None,
                "difficulty": "Easy",
                "pattern": "Probability Calculus",
                "why": "Google/Microsoft DS interviews test statistical foundations. Candidates must compute expectations from first principles, not just call scipy  -  validates mathematical grounding.",
                "key_points": [
                    "E[X] = ? x * P(X=x) over all outcomes x.",
                    "E[X - ] = ? x -  * P(X=x); Var[X] = E[X - ] - (E[X]) - .",
                    "Std[X] = sqrt(Var[X]).",
                    "E[g(X)] = ? g(x) * P(X=x)  -  Law of the Unconscious Statistician (LOTUS).",
                    "DS context: expected reward in bandit algorithms, expected loss in decision theory, policy evaluation in RL.",
                ],
                "code": (
                    "def expected_value(dist: dict):\n"
                    "    \"\"\"dist = {outcome: probability}\"\"\"\n"
                    "    assert abs(sum(dist.values()) - 1.0) < 1e-6, 'Probabilities must sum to 1'\n"
                    "    E_X   = sum(x * p for x, p in dist.items())\n"
                    "    E_X2  = sum(x**2 * p for x, p in dist.items())\n"
                    "    Var_X = E_X2 - E_X**2\n"
                    "    return {'E[X]': round(E_X, 6), 'Var[X]': round(Var_X, 6),\n"
                    "            'Std[X]': round(Var_X**0.5, 6)}\n\n"
                    "def expected_g(dist: dict, g):\n"
                    "    \"\"\"E[g(X)] via LOTUS\"\"\"\n"
                    "    return sum(g(x) * p for x, p in dist.items())\n\n"
                    "# Example: die roll\n"
                    "die = {i: 1/6 for i in range(1, 7)}\n"
                    "print(expected_value(die))\n"
                    "print('E[X^2]:', expected_g(die, lambda x: x**2))"
                ),
            },
            {
                "q": "Chi-Square Test for Feature Independence  -  Implement a chi-square test from scratch to test whether two categorical features are statistically independent. Used in feature selection and A/B test segment analysis.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Statistical Test from First Principles",
                "why": "Feature independence testing is a standard DS task. Implementing chi-square from scratch tests mathematical understanding that goes beyond scipy.stats.chi2_contingency().",
                "key_points": [
                    "Observed frequencies O from contingency table; Expected E = (row_total * col_total) / grand_total.",
                    "Chi-square statistic: ? -  = ? (O - E) -  / E over all cells.",
                    "Degrees of freedom = (rows - 1) * (cols - 1).",
                    "p-value from chi-square distribution CDF; reject H0 if p < ? (features are NOT independent).",
                    "Assumption: expected frequency >= 5 in all cells  -  use Fisher's exact test for small samples.",
                ],
                "code": (
                    "import numpy as np\n"
                    "from scipy.stats import chi2\n"
                    "def chi_square_test(observed: list):\n"
                    "    \"\"\"observed: 2D list (contingency table)\"\"\"\n"
                    "    O = np.array(observed, dtype=float)\n"
                    "    row_totals = O.sum(axis=1, keepdims=True)\n"
                    "    col_totals = O.sum(axis=0, keepdims=True)\n"
                    "    grand_total = O.sum()\n"
                    "    E = row_totals @ col_totals / grand_total\n"
                    "    chi2_stat = ((O - E) ** 2 / E).sum()\n"
                    "    dof = (O.shape[0] - 1) * (O.shape[1] - 1)\n"
                    "    p_value = 1 - chi2.cdf(chi2_stat, df=dof)\n"
                    "    return {'chi2': round(chi2_stat, 4), 'dof': dof,\n"
                    "            'p_value': round(p_value, 6),\n"
                    "            'significant_at_0.05': p_value < 0.05}"
                ),
            },
            {
                "q": "Online Mean and Variance (Welford's Algorithm)  -  Implement Welford's one-pass algorithm to compute running mean and variance without storing all data. Essential for streaming feature normalization in online learning.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Online / Streaming Statistics",
                "why": "Feature normalization in streaming ML pipelines requires maintaining running statistics without full data re-scan. Google Vertex AI and Microsoft Azure ML Streaming both rely on this pattern.",
                "key_points": [
                    "Welford's: for each new value x, update mean incrementally: new_mean = old_mean + (x - old_mean) / n.",
                    "Variance update: M2 += (x - old_mean) * (x - new_mean); variance = M2 / (n-1) for sample variance.",
                    "Numerically stable  -  avoids catastrophic cancellation in naive (?x - /n - mean - ) formula.",
                    "O(1) time per update, O(1) space  -  no stored history needed.",
                    "Extension: parallel Welford (Chan's method)  -  merge statistics from two data partitions.",
                ],
                "code": (
                    "class OnlineStats:\n"
                    "    def __init__(self):\n"
                    "        self.n = 0; self.mean = 0.0; self.M2 = 0.0\n"
                    "    def update(self, x):\n"
                    "        self.n += 1\n"
                    "        delta   = x - self.mean\n"
                    "        self.mean += delta / self.n\n"
                    "        delta2  = x - self.mean\n"
                    "        self.M2 += delta * delta2\n"
                    "    @property\n"
                    "    def variance(self):  # sample variance\n"
                    "        return self.M2 / (self.n - 1) if self.n > 1 else 0.0\n"
                    "    @property\n"
                    "    def std(self):\n"
                    "        return self.variance ** 0.5\n"
                    "    def z_score(self, x):\n"
                    "        return (x - self.mean) / (self.std + 1e-10)"
                ),
            },
            {
                "q": "Bootstrap Confidence Interval for an Arbitrary Statistic  -  Implement a non-parametric bootstrap to compute a 95% CI for any user-supplied statistic (median, IQR, AUC). Used at Google to put error bars on metrics that lack closed-form variances.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Resampling / Percentile CI",
                "why": "Bootstrap is the universal answer when CLT-based CIs do not apply. Google DS rounds ask candidates to bootstrap a non-trivial statistic (AUC, median) and explain why bootstrap works.",
                "key_points": [
                    "Resample with replacement n times from the original sample of size n; compute statistic on each resample.",
                    "Repeat B times (B = 1000-10000) to build the bootstrap distribution.",
                    "Percentile CI: 2.5th and 97.5th percentiles of bootstrap distribution = 95% CI.",
                    "BCa (bias-corrected accelerated) CI is more accurate but rarely needed in interviews.",
                    "Limitation: bootstrap fails for max / min and other extreme-value statistics.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def bootstrap_ci(data, stat, B=2000, alpha=0.05, rng=None):\n"
                    "    rng = rng or np.random.default_rng(0)\n"
                    "    data = np.asarray(data)\n"
                    "    n = len(data)\n"
                    "    boot = np.empty(B)\n"
                    "    for b in range(B):\n"
                    "        sample = rng.choice(data, size=n, replace=True)\n"
                    "        boot[b] = stat(sample)\n"
                    "    lo = np.percentile(boot, 100 * alpha / 2)\n"
                    "    hi = np.percentile(boot, 100 * (1 - alpha / 2))\n"
                    "    return float(stat(data)), float(lo), float(hi)"
                ),
            },
            {
                "q": "Permutation (Randomization) Test for Two-Sample Difference  -  Implement a permutation test that determines if two samples come from the same distribution by shuffling labels and recomputing the test statistic. Used at Microsoft for non-parametric A/B test analysis.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Label Shuffling / Empirical p-value",
                "why": "Permutation tests are the gold-standard non-parametric A/B alternative when the data is non-Gaussian or contains heavy tails. Microsoft Bing uses them for click-rate experiments with skewed metrics.",
                "key_points": [
                    "Compute observed difference statistic T_obs = mean(A) - mean(B) (or any chosen statistic).",
                    "Pool both samples; shuffle labels K times; compute T_k for each permutation.",
                    "Empirical two-sided p-value = mean(|T_k| >= |T_obs|).",
                    "Add +1 to numerator and denominator for unbiased p-value (Phipson-Smyth correction).",
                    "Pros vs t-test: no normality assumption, valid for any test statistic; cons: O(K) compute, harder to power-analyse.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def perm_test(a, b, K=2000, rng=None):\n"
                    "    rng = rng or np.random.default_rng(0)\n"
                    "    a, b = np.asarray(a), np.asarray(b)\n"
                    "    pooled = np.concatenate([a, b])\n"
                    "    n_a    = len(a)\n"
                    "    T_obs  = a.mean() - b.mean()\n"
                    "    count  = 0\n"
                    "    for _ in range(K):\n"
                    "        rng.shuffle(pooled)\n"
                    "        diff = pooled[:n_a].mean() - pooled[n_a:].mean()\n"
                    "        if abs(diff) >= abs(T_obs):\n"
                    "            count += 1\n"
                    "    p = (count + 1) / (K + 1)\n"
                    "    return float(T_obs), float(p)"
                ),
            },
            {
                "q": "Sample Size & Power Calculator (Two-Proportion z-test)  -  Given baseline conversion p1, minimum detectable effect (MDE), alpha, and target power, compute the required sample size per arm. Foundation of every A/B test design at Google / Microsoft.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Closed-Form Power Calculation",
                "why": "DS candidates at Google product teams must size A/B tests correctly. Tests whether they remember the formula and reason about pooled variance vs separate variances.",
                "key_points": [
                    "Formula: n = ( z_{1-alpha/2} * sqrt(2 * p_bar * (1 - p_bar)) + z_{1-beta} * sqrt(p1*(1-p1) + p2*(1-p2)) )^2 / (p2 - p1)^2.",
                    "p_bar = (p1 + p2) / 2; one-sided vs two-sided changes z value (one-sided uses z_{1-alpha}).",
                    "Two-sided alpha=0.05 -> z=1.96; power=0.8 -> z=0.8416.",
                    "MDE = p2 - p1; smaller MDE => larger n (inversely proportional to MDE^2).",
                    "Practical: round n up; double-check via bootstrapping or simulation, especially for skewed metrics.",
                ],
                "code": (
                    "import math\n"
                    "from statistics import NormalDist\n"
                    "def sample_size_two_prop(p1, mde, alpha=0.05, power=0.8, two_sided=True):\n"
                    "    p2     = p1 + mde\n"
                    "    p_bar  = (p1 + p2) / 2\n"
                    "    z_a    = NormalDist().inv_cdf(1 - alpha / (2 if two_sided else 1))\n"
                    "    z_b    = NormalDist().inv_cdf(power)\n"
                    "    num    = (z_a * math.sqrt(2 * p_bar * (1 - p_bar))\n"
                    "              + z_b * math.sqrt(p1 * (1 - p1) + p2 * (1 - p2))) ** 2\n"
                    "    return math.ceil(num / mde ** 2)"
                ),
            },
            {
                "q": "Linear Regression: Closed Form vs Gradient Descent  -  Implement linear regression two ways: (1) closed-form Normal Equation w = (X^T X)^{-1} X^T y; (2) batch gradient descent. Compare the trade-offs at scale.",
                "leetcode": None,
                "difficulty": "Medium",
                "pattern": "Normal Equation + Gradient Descent",
                "why": "Implementing both routes shows depth: candidates who only know GD miss closed-form numerical-stability issues; those who only know NE miss SGD scalability. Asked in Microsoft research interviews.",
                "key_points": [
                    "Closed form: O(d^3) for the matrix inverse  -  fine when d <= 10K, prohibitive when d >> 10K.",
                    "Use np.linalg.lstsq or solve(X.T@X, X.T@y) for numerical stability over explicit inverse.",
                    "Gradient: g = X.T @ (X@w - y) / n; SGD lets you scale to billions of rows.",
                    "Add bias: prepend a column of ones to X.",
                    "Convergence: BGD requires lr <= 2 / max-eigenvalue of X^T X / n  -  feature scaling makes this safer.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def linreg_closed(X, y):\n"
                    "    X = np.hstack([np.ones((len(X), 1)), X])\n"
                    "    return np.linalg.lstsq(X, y, rcond=None)[0]\n"
                    "def linreg_gd(X, y, lr=0.01, epochs=500):\n"
                    "    X = np.hstack([np.ones((len(X), 1)), X])\n"
                    "    w = np.zeros(X.shape[1])\n"
                    "    for _ in range(epochs):\n"
                    "        g = X.T @ (X @ w - y) / len(y)\n"
                    "        w -= lr * g\n"
                    "    return w"
                ),
            },
            {
                "q": "Ridge & Lasso Regularised Regression  -  Implement ridge regression (closed-form) and lasso (coordinate descent / soft-thresholding) from scratch. Compare bias-variance trade-offs.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Closed-Form Ridge + Coordinate Descent Lasso",
                "why": "Regularisation theory is a senior-level differentiator at Google/Microsoft. Tests both the closed-form ridge solution and the soft-thresholding operator that powers Lasso.",
                "key_points": [
                    "Ridge: (X^T X + lambda * I) w = X^T y  -  add lambda to diagonals; do NOT regularise the bias term.",
                    "Lasso has no closed form; use coordinate descent: for each coordinate j, soft-threshold the residual correlation by lambda.",
                    "Soft-threshold S(z, lam) = sign(z) * max(|z| - lam, 0)  -  drives small coefficients exactly to zero.",
                    "Standardise features before fitting so lambda penalises uniformly across coordinates.",
                    "Elastic Net = lambda1 * ||w||_1 + lambda2 * ||w||_2^2  -  combines sparsity and stability.",
                ],
                "code": (
                    "import numpy as np\n"
                    "def ridge(X, y, lam=1.0):\n"
                    "    X = np.hstack([np.ones((len(X), 1)), X])\n"
                    "    A = X.T @ X\n"
                    "    A[1:, 1:] += lam * np.eye(A.shape[0] - 1)  # skip bias\n"
                    "    return np.linalg.solve(A, X.T @ y)\n"
                    "def soft(z, lam):\n"
                    "    return np.sign(z) * max(abs(z) - lam, 0.0)\n"
                    "def lasso(X, y, lam=0.1, epochs=200):\n"
                    "    X = np.hstack([np.ones((len(X), 1)), X])\n"
                    "    n, d = X.shape\n"
                    "    w = np.zeros(d)\n"
                    "    col_sq = (X * X).sum(axis=0)\n"
                    "    for _ in range(epochs):\n"
                    "        for j in range(d):\n"
                    "            r_j = y - X @ w + X[:, j] * w[j]\n"
                    "            rho = X[:, j] @ r_j\n"
                    "            w[j] = rho / col_sq[j] if j == 0 else soft(rho, lam * n) / col_sq[j]\n"
                    "    return w"
                ),
            },
            {
                "q": "Thompson Sampling Multi-Armed Bandit (Beta-Bernoulli)  -  Implement Thompson Sampling for K Bernoulli arms (e.g., variants of an ad creative). Each round: sample theta_k ~ Beta(alpha_k, beta_k), pull argmax, observe reward, update posterior.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Bayesian Bandit / Posterior Sampling",
                "why": "Thompson Sampling powers Google ad allocation, Bing's news ranker, and YouTube thumbnail testing. Senior DS/AI Engineer rounds ask for the implementation and the regret guarantee.",
                "key_points": [
                    "Maintain Beta(alpha, beta) posterior per arm; alpha=successes+1, beta=failures+1 (Jeffreys prior).",
                    "Each round: sample theta_k ~ Beta(alpha_k, beta_k); pull arm = argmax_k theta_k.",
                    "Update: alpha_{chosen} += reward; beta_{chosen} += (1 - reward).",
                    "Achieves O(sqrt(K T log T)) regret  -  matches the lower bound up to log factors.",
                    "Extensions: Gaussian rewards (Normal-Inverse-Gamma posterior), contextual bandits (Bayesian linear regression per arm).",
                ],
                "code": (
                    "import numpy as np\n"
                    "class ThompsonBandit:\n"
                    "    def __init__(self, K, rng=None):\n"
                    "        self.alpha = np.ones(K)\n"
                    "        self.beta  = np.ones(K)\n"
                    "        self.rng   = rng or np.random.default_rng(0)\n"
                    "    def select(self):\n"
                    "        samples = self.rng.beta(self.alpha, self.beta)\n"
                    "        return int(np.argmax(samples))\n"
                    "    def update(self, arm, reward):\n"
                    "        self.alpha[arm] += reward\n"
                    "        self.beta[arm]  += 1 - reward"
                ),
            },
        ],
    },

    # ??????????????????????????????????????????????????????????
    {
        "title": "Section 5  -  ML System Design",
        "subtitle": "High-level design questions  -  asked in senior DS/AI Engineer loops at Google and Microsoft",
        "questions": [
            {
                "q": "Design a Recommendation System at Google Scale  -  Design a two-stage retrieval + ranking recommendation system serving 1 billion users, with sub-100ms latency and support for real-time personalization.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Two-Tower Retrieval + DNN Ranking",
                "why": "Google YouTube and Microsoft Xbox recommendations use this exact architecture. Tests ability to reason about scale, latency, model selection, and data pipelines holistically.",
                "key_points": [
                    "Stage 1  -  Retrieval: two-tower neural network (user embedding + item embedding); ANN search (FAISS/ScaNN) over 100M+ items to get top-500 candidates. Trained offline on interaction history.",
                    "Stage 2  -  Ranking: deep neural ranker (DNN with feature crosses) scores the 500 candidates with rich features (context, recency, diversity). Sub-50ms latency.",
                    "Feature store: online (Redis) for real-time user features; offline (BigQuery/Spark) for historical aggregations.",
                    "Training: candidate generation trained with in-batch negatives; ranker trained with listwise loss (ListNet / LambdaMART).",
                    "Serving: model served on TensorFlow Serving / Triton; A/B tested via online experiments with holdout user buckets.",
                ],
                "code": None,
            },
            {
                "q": "Design a Real-Time Feature Store  -  Design a production-grade feature store that serves both batch training data and real-time online inference features for 100+ ML models.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Lambda Architecture / Dual-Write",
                "why": "Feature stores are central to ML platform engineering at Google (Vertex Feature Store) and Microsoft (Azure ML Feature Store). Senior candidates must design the offline-online consistency problem.",
                "key_points": [
                    "Offline store: data lake (BigQuery/ADLS) for large historical features used in training  -  batch updated (daily/hourly).",
                    "Online store: Redis / Firestore for low-latency (<5ms) point lookups during inference  -  real-time features.",
                    "Write path: event ? Kafka ? Flink job ? dual-write to offline and online stores simultaneously.",
                    "Consistency challenge: offline and online features must be computed with identical transformations  -  avoid training-serving skew.",
                    "Feature versioning: each feature has a version; models pin to a version  -  prevents breaking changes on feature updates.",
                ],
                "code": None,
            },
            {
                "q": "Design an A/B Testing Platform  -  Design a scalable A/B testing platform that supports 1000 concurrent experiments with proper experiment isolation, statistical power calculation, and automated decision support.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Experiment Orchestration System",
                "why": "Google and Microsoft run thousands of A/B tests simultaneously. Senior DS candidates must understand experiment isolation, traffic splitting, and the statistics of sequential testing.",
                "key_points": [
                    "Traffic splitting: hash(user_id + experiment_id) % 100  -  deterministic, user-sticky assignment to control/treatment.",
                    "Experiment isolation: orthogonal layering (e.g., UI layer, ranking layer, backend layer)  -  users in different experiments don't interfere.",
                    "Power calculation: pre-compute minimum detectable effect (MDE) given sample size and baseline conversion rate.",
                    "Sequential testing with SPRT or mSPRT: allows early stopping while controlling family-wise error rate.",
                    "Metric pipeline: event ? Kafka ? Spark aggregation ? statistical analysis service ? decision dashboard with automated significance alerts.",
                ],
                "code": None,
            },
            {
                "q": "Design a Model Monitoring and Drift Detection Service  -  Design a system that continuously monitors 500+ production ML models for data drift, concept drift, and model performance degradation with automated remediation.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "MLOps Observability Pipeline",
                "why": "Model monitoring is the #1 gap in production ML systems. Google and Microsoft senior DS/AI Engineer roles require designing monitoring at scale  -  not just using a single tool.",
                "key_points": [
                    "Data drift detection: compute PSI (Population Stability Index) per feature daily; alert if PSI > 0.2 (significant shift).",
                    "Concept drift detection: monitor rolling accuracy / F1 / AUC on labelled production feedback; alert if drops > 5% from baseline.",
                    "Infrastructure: prediction service logs (timestamp, features, prediction, actual) ? Kafka ? Spark job computes drift metrics ? stored in time-series DB (InfluxDB/BigQuery).",
                    "Dashboard: Grafana / Azure Monitor with per-model performance tiles, drift heatmaps, and SLA breach alerts.",
                    "Automated remediation: if drift exceeds threshold ? trigger retraining pipeline ? deploy challenger model via blue-green ? compare online metrics before full traffic switch.",
                ],
                "code": None,
            },
            {
                "q": "Design a Multimodal Search Pipeline (Text + Image)  -  Design a search system for an e-commerce platform that accepts both text queries and query images to retrieve visually and semantically similar products at Google Shopping scale.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Multimodal Embedding + ANN Retrieval",
                "why": "Google Lens and Microsoft Bing Visual Search use multimodal retrieval. Tests ability to design cross-modal embedding alignment and efficient retrieval pipelines.",
                "key_points": [
                    "Encode text queries with a text encoder (CLIP text tower); image queries with a vision encoder (CLIP image tower)  -  both project into a shared embedding space.",
                    "Product index: pre-compute joint CLIP embeddings (title + image) for each product; index in ScaNN or FAISS HNSW.",
                    "Query fusion: if both text and image provided, fuse embeddings (weighted average or learned fusion layer).",
                    "Retrieval: ANN search returns top-500 candidates; cross-encoder reranker with full product metadata for final top-20.",
                    "Quality evaluation: NDCG@10 and Recall@100 on human-annotated query-product relevance judgements; segmented by query type (text-only, image-only, multimodal).",
                ],
                "code": None,
            },
            {
                "q": "Design a Real-Time Fraud Detection System  -  Design an end-to-end fraud detection pipeline serving 10K transactions per second with <100ms decision latency, supporting model retraining within 24 hours of label arrival. Asked verbatim in Microsoft fraud / risk and Google Pay rounds.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Stream Processing + Online Feature Store + Low-Latency Inference",
                "why": "Fraud detection design integrates streaming, feature stores, online ML, and feedback loops  -  the densest end-to-end design question for senior DS/AI Engineers.",
                "key_points": [
                    "Ingest: Kafka topic of card-transaction events partitioned by user_id for ordered processing.",
                    "Stream features: Flink / Spark Structured Streaming computes 1-min, 1-hour, 24-hour rolling counts and amounts per (user, merchant, geo).",
                    "Feature store: write online features to Redis (P99 < 5ms); offline copy to Iceberg/BQ for training-serving consistency.",
                    "Model: gradient-boosted tree (LightGBM) for high recall + low latency; champion-challenger with shadow scoring on 100% traffic.",
                    "Feedback: chargeback signals arrive 30+ days later  -  use proxy labels (rule-based holds, manual review outcomes) for fast retraining; correct with delayed-label calibration.",
                    "Decision policy: score >= threshold -> hold; threshold tuned per merchant category to balance fraud rate vs. false-positive cost.",
                    "Monitoring: PSI per feature daily; precision-at-fixed-recall on weekly labeled batch; alert on drift > 0.2 PSI.",
                ],
                "code": None,
            },
            {
                "q": "Design a RAG System for Enterprise Search at 1M+ Documents  -  Design a Retrieval-Augmented Generation system over an enterprise document corpus (1M+ docs, 10M+ chunks) supporting hybrid (BM25 + dense) retrieval, citations, and ACL-aware filtering. Mirrors Microsoft Copilot for M365 and Google Vertex AI Search.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Hybrid Retrieval + LLM Synthesis + ACL",
                "why": "Enterprise RAG is the dominant AI Engineer system-design topic in 2026. Tests chunking strategy, retrieval fusion, ACL enforcement, and grounded generation  -  exactly what Microsoft / Google AI Engineer roles do daily.",
                "key_points": [
                    "Chunking: 512-token overlapping chunks with semantic boundaries (paragraph / section); store doc_id, chunk_id, ACL list per chunk.",
                    "Hybrid retrieval: BM25 (Elasticsearch / OpenSearch) ANDed with dense embedding ANN (FAISS / Vespa / pgvector); fuse with Reciprocal Rank Fusion (RRF) k=60.",
                    "Reranker: cross-encoder (bge-reranker / Cohere Rerank) on top-50 -> top-8 with sub-300ms latency.",
                    "ACL enforcement: filter retrieval results to chunks whose ACL list contains user_id BEFORE prompt assembly  -  never rely on LLM to redact.",
                    "Generation: stream tokens from Azure OpenAI / Vertex AI with grounding citations; refusal path when retrieval is empty or low-score.",
                    "Eval: groundedness (LLM-as-judge), answer relevance, retrieval recall@k on a labeled query set; offline eval on every retriever / model swap.",
                    "Cost & freshness: incremental indexing pipeline triggered by document-change events; cache prompt completions for repeated queries.",
                ],
                "code": None,
            },
            {
                "q": "Design a Learning-to-Rank Search Engine  -  Design a learning-to-rank pipeline for a vertical search engine (e.g., Bing Shopping or Google Flights), including training-data generation from click logs, debiasing, model architecture, and online evaluation.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "LTR (Pointwise/Pairwise/Listwise) + Click-Model Debiasing",
                "why": "Search ranking is the highest-impact DS surface at Google and Microsoft. Senior loops test position-bias correction (the #1 mistake) and the choice between LambdaMART, BERT cross-encoders, and DLRM-style neural rankers.",
                "key_points": [
                    "Training data: click logs are biased  -  use position-aware models (PAL) or randomised top-K to estimate examination probabilities.",
                    "Features: query-doc (TF-IDF, BM25, embedding cosine), query (intent classifier), doc (popularity, freshness), context (user history embedding).",
                    "Models: pointwise (logistic regression baseline) -> pairwise (RankNet/LambdaMART) -> listwise (ListNet, neural cross-encoders).",
                    "Eval: NDCG@10, MRR, click-MRR, perplexity of click model; segmented by query intent.",
                    "Online: interleave variants A/B (Team Draft Interleaving) for high-signal comparisons at low traffic.",
                    "Serving: 2-stage  -  cheap retrieval (BM25 + ANN, <50ms) -> expensive reranker (cross-encoder on top-200, <100ms).",
                    "Failure modes: query-doc cold start (use popularity prior + content embeddings), tail queries (LLM-generated synthetic features).",
                ],
                "code": None,
            },
            {
                "q": "Design an Ad CTR Prediction Service  -  Design the click-through-rate prediction service for a programmatic ad exchange handling 1M QPS, with sub-50ms inference latency and per-day model refresh. Mirrors Google Ads and Microsoft Advertising production stacks.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "DeepFM / Wide-and-Deep + Online Learning",
                "why": "Ad CTR is the highest-revenue ML system at both Google and Microsoft. Senior DS rounds expect candidates to articulate feature crossing, embedding tables, and online vs batch training trade-offs.",
                "key_points": [
                    "Model: Wide-and-Deep / DeepFM / DLRM  -  wide side memorises feature crosses (user x ad x publisher), deep side generalises via embeddings.",
                    "Embedding tables: 10B+ params (user, ad, publisher, query)  -  shard across parameter servers / use embedding compression (int8, hashing trick).",
                    "Training: hourly incremental batches via TFX / TorchRec; sliding-window training data (last 14 days) to handle concept drift.",
                    "Calibration: Platt / isotonic regression on top of model output  -  CTR predictions feed bidding optimiser, miscalibration burns money.",
                    "Serving: ONNX / TensorRT on GPU + warm caches for hot ads; CPU fallback for cold; 50-shard inference farm with consistent hashing.",
                    "Counterfactual eval: inverse-propensity-scoring on logged exploration traffic (epsilon-greedy slot) to evaluate new models offline.",
                    "Privacy: differential privacy noise on user-level gradients; on-device personalisation for 1st-party data segments.",
                ],
                "code": None,
            },
            {
                "q": "Design a Data Labeling and Active-Learning Platform  -  Design a labeling pipeline that supports human annotators and active learning to reduce label cost by 10x. Used at Microsoft Project Natick / Bing relevance and Google Search rater platforms.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Active Learning + Annotation Workflow",
                "why": "Label efficiency is a top-3 DS lever at any AI org. Tests workflow design (UI, queues, QA) and the ML side  -  uncertainty sampling, weak supervision, snorkel labeling functions.",
                "key_points": [
                    "Active-learning loop: train current model on labeled set -> score unlabeled pool -> queue most-uncertain (entropy / BALD) for annotation -> retrain.",
                    "Annotation workflow: dual-blind labeling for sensitive labels; adjudication queue for disagreements; per-annotator quality scoring via gold-standard injection.",
                    "Weak supervision: Snorkel-style labeling functions (regex, pretrained model, business rule) -> probabilistic label model -> noisy labels for pretraining.",
                    "Storage: labels in versioned, immutable store (Delta / Iceberg) keyed by example_id + annotator + ts; supports retraining at any past snapshot.",
                    "Cost / SLA: SLA per task type (e.g., 2 min for safety, 30 sec for relevance); routing engine dispatches to lowest-cost qualified annotator pool.",
                    "Eval: Cohen's kappa for inter-annotator agreement; trend over time -> instructions drift detector.",
                    "Privacy: PII redaction before tasks reach annotators; differential access control per ACL.",
                ],
                "code": None,
            },
            {
                "q": "Design a Distributed ML Training Platform  -  Design the training infrastructure to train large foundation models (10B-100B parameters) on 100+ GPUs across multiple nodes, supporting data, tensor, and pipeline parallelism, with fault tolerance and experiment tracking. Mirrors Microsoft DeepSpeed and Google JAX/Pathways.",
                "leetcode": None,
                "difficulty": "Hard",
                "pattern": "Distributed Training + Sharding + Fault Tolerance",
                "why": "Foundation-model training infra is the marquee AI Engineer surface at Microsoft Research and Google DeepMind. Senior loops test parallelism strategy, gradient sync, and checkpointing under realistic failure rates.",
                "key_points": [
                    "Parallelism: data parallel (replicate model, split batch), tensor parallel (split layers across devices), pipeline parallel (split layer groups across stages); combine all three for >10B params.",
                    "Frameworks: Megatron-LM / DeepSpeed ZeRO-3 (parameter, gradient, optimiser-state sharding), JAX with pjit, PyTorch FSDP.",
                    "Communication: NCCL all-reduce on intra-node NVLink, RDMA over InfiniBand inter-node; overlap compute + comms with bucketed gradients.",
                    "Storage: training data on object store (S3/GCS) -> high-throughput dataloader (tf.data / WebDataset / mosaicml composer) prefetching to GPU.",
                    "Fault tolerance: synchronous checkpointing every N steps to remote object store; elastic scheduler (TorchElastic / Ray Train) restarts failed workers without restarting the whole job.",
                    "Experiment tracking: W&B / MLflow with hyperparameters, code git SHA, dataset hash; gradient histograms and loss curves logged per step.",
                    "Cost: spot / preemptible nodes for rank-N replicas with checkpoint restart; reserved nodes for the rank-0 / coordinator; budget guardrails on monthly GPU-hours.",
                ],
                "code": None,
            },
        ],
    },
]

# ?????????????????????????????????????????????????????????????
# 7-DAY STUDY PLAN  -  shown on the cover page
# ?????????????????????????????????????????????????????????????
# Format: (Day, Theme, Question References, # Questions, Target Time)
# Question references use S<section>.Q<index> notation, where Q<index>
# is the per-section question number that shows up on every question card.

STUDY_PLAN = [
    ("Day 1",
     "DSA Foundations + SQL Warm-ups",
     "S1: Q2, Q6, Q11-Q15  |  S3: Q11-Q15",
     "12 Qs", "~2.5 h"),
    ("Day 2",
     "DSA Mediums (graphs, DP, trees, cache)",
     "S1: Q3-Q5, Q8-Q10, Q16-Q20  |  S2: Q1",
     "12 Qs", "~3.0 h"),
    ("Day 3",
     "DSA Hards + ML Coding Bridge",
     "S1: Q1, Q7, Q21, Q22  |  S2: Q2, Q3, Q6, Q11, Q12, Q13",
     "10 Qs", "~3.0 h"),
    ("Day 4",
     "SQL Patterns: Windows, Joins, Pivots",
     "S3: Q1-Q6, Q8, Q16-Q20",
     "12 Qs", "~2.5 h"),
    ("Day 5",
     "SQL Hards + ML Algorithm Coding",
     "S3: Q7, Q9, Q10, Q21, Q22  |  S2: Q4, Q5, Q7, Q8, Q9, Q10, Q14",
     "12 Qs", "~3.0 h"),
    ("Day 6",
     "Statistics & Probability Coding",
     "S4: Q1-Q12",
     "12 Qs", "~2.5 h"),
    ("Day 7",
     "ML System Design + Final Revision",
     "S5: Q1-Q11",
     "11 Qs", "~3.5 h"),
]

# ?????????????????????????????????????????????????????????????
# COLOUR PALETTE
# ?????????????????????????????????????????????????????????????

NAVY       = RGBColor(0x1A, 0x23, 0x5E)
TEAL       = RGBColor(0x00, 0x7A, 0x87)
GOLD       = RGBColor(0xD4, 0xAF, 0x37)
DARK_GREY  = RGBColor(0x33, 0x33, 0x33)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GREEN      = RGBColor(0x27, 0xAE, 0x60)
ORANGE     = RGBColor(0xE6, 0x7E, 0x22)
RED        = RGBColor(0xC0, 0x39, 0x2B)
CODE_FG    = RGBColor(0xCD, 0xD6, 0xF4)
GOOGLE_BLUE  = RGBColor(0x42, 0x85, 0xF4)
MS_GREEN     = RGBColor(0x7F, 0xBA, 0x00)

DIFF_COLOR = {"Easy": GREEN, "Medium": ORANGE, "Hard": RED}

# ?????????????????????????????????????????????????????????????
# DOCX HELPERS
# ?????????????????????????????????????????????????????????????

def set_cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


def add_paragraph(doc, text, bold=False, italic=False, color=None,
                  size=11, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4):
    p   = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.size      = Pt(size)
    run.font.color.rgb = color or DARK_GREY
    return p


def add_code_block_docx(doc, code: str):
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    set_cell_bg(cell, "1E1E2E")
    cell.paragraphs[0].clear()
    p   = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(code)
    run.font.name      = "Courier New"
    run.font.size      = Pt(8.5)
    run.font.color.rgb = CODE_FG
    doc.add_paragraph()


def build_docx(path: str):
    doc = Document()

    for sec in doc.sections:
        sec.top_margin    = Cm(1.8)
        sec.bottom_margin = Cm(1.8)
        sec.left_margin   = Cm(2.0)
        sec.right_margin  = Cm(2.0)

    # ?? TITLE PAGE ??????????????????????????????????????????
    title_tbl  = doc.add_table(rows=1, cols=1)
    title_tbl.style = "Table Grid"
    title_cell = title_tbl.cell(0, 0)
    set_cell_bg(title_cell, "1A235E")

    for text, sz, bold, col in [
        ("Sahil Shrivastava", 22, True,  "FFFFFF"),
        ("Google & Microsoft  -  DS & AI Engineer Prep", 16, True,  "D4AF37"),
        ("DSA  -  ML Algorithms  -  SQL  -  Statistics  -  System Design", 11, False, "B0BEC5"),
        ("Mid / Senior Data Scientist  -  AI Engineer  -  2025 - 2026", 10, False, "90A4AE"),
        ("1-Week Bulletproof Plan  -  81 Curated Questions", 11, True, "FFFFFF"),
    ]:
        p   = title_cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after  = Pt(6)
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(sz)
        run.font.color.rgb = RGBColor(
            int(col[0:2], 16), int(col[2:4], 16), int(col[4:6], 16)
        )

    doc.add_paragraph()

    # ?? 7-DAY STUDY PLAN PANEL ???????????????????????????????
    plan_title = doc.add_paragraph()
    plan_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pt_run = plan_title.add_run("7-Day Bulletproof Study Plan")
    pt_run.bold = True
    pt_run.font.size = Pt(14)
    pt_run.font.color.rgb = NAVY

    plan_sub = doc.add_paragraph()
    plan_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ps_run = plan_sub.add_run(
        "Open the PDF, jump to the listed section/question numbers, and finish each day's block before moving on."
    )
    ps_run.italic = True
    ps_run.font.size = Pt(9.5)
    ps_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    plan_tbl = doc.add_table(rows=1 + len(STUDY_PLAN), cols=5)
    plan_tbl.style = "Table Grid"

    headers = ["Day", "Theme", "Question References", "Count", "Target Time"]
    for ci, h in enumerate(headers):
        cell = plan_tbl.cell(0, ci)
        set_cell_bg(cell, "1A235E")
        cp   = cell.paragraphs[0]
        run  = cp.add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = WHITE

    for ri, (day, theme, qs, count, time) in enumerate(STUDY_PLAN, start=1):
        bg = "F4F6FA" if ri % 2 == 1 else "FFFFFF"
        for ci, val in enumerate([day, theme, qs, count, time]):
            cell = plan_tbl.cell(ri, ci)
            set_cell_bg(cell, bg)
            cp   = cell.paragraphs[0]
            run  = cp.add_run(val)
            run.font.size = Pt(9)
            run.font.color.rgb = DARK_GREY
            if ci == 0:
                run.bold = True
                run.font.color.rgb = TEAL

    doc.add_paragraph()

    for sec_idx, section in enumerate(SECTIONS, 1):

        hdr_tbl  = doc.add_table(rows=1, cols=1)
        hdr_tbl.style = "Table Grid"
        hdr_cell = hdr_tbl.cell(0, 0)
        set_cell_bg(hdr_cell, "007A87")

        p = hdr_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after  = Pt(2)
        run = p.add_run(section["title"])
        run.bold = True; run.font.size = Pt(13); run.font.color.rgb = WHITE

        p2 = hdr_cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after  = Pt(4)
        r2 = p2.add_run(section["subtitle"])
        r2.italic = True; r2.font.size = Pt(9.5)
        r2.font.color.rgb = RGBColor(0xD0, 0xE8, 0xEB)

        doc.add_paragraph()

        for q_idx, q in enumerate(section["questions"], 1):

            add_paragraph(doc, f"Q{q_idx}. {q['q']}",
                          bold=True, size=11, color=NAVY, space_before=6, space_after=2)

            meta_tbl = doc.add_table(rows=1, cols=2)
            meta_tbl.style = "Table Grid"
            diff_col = DIFF_COLOR.get(q.get("difficulty", " - "), DARK_GREY)
            for ci, (lbl, val, vcol) in enumerate([
                ("Difficulty", q.get("difficulty", " - "), diff_col),
                ("Pattern",    q.get("pattern", " - "),    TEAL),
            ]):
                cell = meta_tbl.cell(0, ci)
                set_cell_bg(cell, "EBF5FB")
                cp   = cell.add_paragraph()
                r1   = cp.add_run(f"{lbl}: "); r1.bold = True; r1.font.size = Pt(9); r1.font.color.rgb = DARK_GREY
                r2   = cp.add_run(val);        r2.bold = True; r2.font.size = Pt(9); r2.font.color.rgb = vcol

            doc.add_paragraph()

            if q.get("leetcode"):
                p_link = doc.add_paragraph()
                p_link.paragraph_format.space_before = Pt(2)
                p_link.paragraph_format.space_after  = Pt(4)
                lbl_run = p_link.add_run("[LeetCode] ")
                lbl_run.bold = True; lbl_run.font.size = Pt(9); lbl_run.font.color.rgb = TEAL
                url_run = p_link.add_run(q["leetcode"])
                url_run.font.size = Pt(9); url_run.font.color.rgb = TEAL; url_run.underline = True

            add_paragraph(doc, "Why asked at Google/Microsoft:", bold=True, size=9.5, color=TEAL, space_before=4)
            add_paragraph(doc, q.get("why", ""), italic=True, size=9.5, color=DARK_GREY, space_after=4)

            add_paragraph(doc, "Key Points:", bold=True, size=9.5, color=NAVY, space_before=4)
            for kp in q.get("key_points", []):
                p_kp = doc.add_paragraph(style="List Bullet")
                p_kp.paragraph_format.space_before = Pt(1)
                p_kp.paragraph_format.space_after  = Pt(1)
                run  = p_kp.add_run(kp)
                run.font.size = Pt(9); run.font.color.rgb = DARK_GREY

            if q.get("code"):
                add_paragraph(doc, "Solution:", bold=True, size=9.5, color=NAVY, space_before=6)
                add_code_block_docx(doc, q["code"])
            else:
                add_paragraph(doc, "[Design question  -  no code required; use the Key Points above to structure your verbal answer.]",
                              italic=True, size=9, color=DARK_GREY, space_before=4)

            doc.add_paragraph()

    doc.save(path)
    print(f"[DOCX] Saved -> {path}")


# ?????????????????????????????????????????????????????????????
# PDF BUILDER
# ?????????????????????????????????????????????????????????????

def build_pdf(path: str):
    doc = SimpleDocTemplate(
        path, pagesize=A4,
        topMargin=1.5*cm, bottomMargin=1.5*cm,
        leftMargin=2.0*cm, rightMargin=2.0*cm,
        title="Google & Microsoft DS/AI Engineer Prep  -  Sahil Shrivastava",
        author="Sahil Shrivastava",
    )

    styles = getSampleStyleSheet()

    def S(name, **kw):
        return ParagraphStyle(name, **kw)

    title_s     = S("TitleS",    fontName="Helvetica-Bold",   fontSize=20, textColor=colors.white,
                                  alignment=TA_CENTER, spaceAfter=6)
    sub_s       = S("SubS",      fontName="Helvetica-Oblique",fontSize=12, textColor=colors.HexColor("#D4AF37"),
                                  alignment=TA_CENTER, spaceAfter=4)
    meta_s      = S("MetaS",     fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#90A4AE"),
                                  alignment=TA_CENTER, spaceAfter=10)
    sec_title_s = S("SecTitle",  fontName="Helvetica-Bold",   fontSize=12, textColor=colors.white,
                                  spaceBefore=4, spaceAfter=2)
    sec_sub_s   = S("SecSub",    fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#D0E8EB"),
                                  spaceAfter=6)
    q_title_s   = S("QTitle",    fontName="Helvetica-Bold",   fontSize=10, textColor=colors.HexColor("#1A235E"),
                                  spaceBefore=10, spaceAfter=3)
    why_label_s = S("WhyLabel",  fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#007A87"),
                                  spaceBefore=4, spaceAfter=1)
    why_s       = S("WhyText",   fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#333333"),
                                  spaceAfter=4)
    kp_label_s  = S("KPLabel",   fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#1A235E"),
                                  spaceBefore=4, spaceAfter=1)
    kp_s        = S("KPText",    fontName="Helvetica",        fontSize=8.5,textColor=colors.HexColor("#333333"),
                                  leftIndent=12, spaceAfter=2)
    code_label_s= S("CodeLabel", fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#1A235E"),
                                  spaceBefore=6, spaceAfter=2)
    code_s      = S("CodeText",  fontName="Courier",          fontSize=7.5,textColor=colors.HexColor("#CDD6F4"),
                                  spaceAfter=2, leading=11)
    link_s      = S("LinkText",  fontName="Helvetica",        fontSize=8.5,textColor=colors.HexColor("#007A87"),
                                  spaceAfter=4)
    design_note = S("DesignNote",fontName="Helvetica-Oblique",fontSize=8.5,textColor=colors.HexColor("#666666"),
                                  spaceAfter=4)

    DIFF_PDF = {"Easy": "#27AE60", "Medium": "#E67E22", "Hard": "#C0392B"}

    story = []

    # ?? TITLE BLOCK ?????????????????????????????????????????
    for data, bg, tp, bp in [
        ([[Paragraph("Sahil Shrivastava", title_s)]], "#1A235E", 12, 4),
        ([[Paragraph("Google &amp; Microsoft  -  DS &amp; AI Engineer Interview Prep", sub_s)]], "#1A235E", 2, 4),
        ([[Paragraph("DSA  -  ML Algorithms  -  SQL  -  Statistics  -  System Design  |  Mid/Senior  -  2025 - 2026", meta_s)]], "#1A235E", 2, 6),
        ([[Paragraph("<b>1-Week Bulletproof Plan  -  81 Curated Questions</b>", sub_s)]], "#1A235E", 2, 12),
    ]:
        tbl = Table(data, colWidths=[17*cm])
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), colors.HexColor(bg)),
            ("TOPPADDING",    (0,0), (-1,-1), tp),
            ("BOTTOMPADDING", (0,0), (-1,-1), bp),
            ("LEFTPADDING",   (0,0), (-1,-1), 10),
            ("RIGHTPADDING",  (0,0), (-1,-1), 10),
        ]))
        story.append(tbl)

    story.append(Spacer(1, 0.4*cm))

    # ?? 7-DAY STUDY PLAN PANEL ?????????????????????????????
    plan_title_s = S("PlanTitle", fontName="Helvetica-Bold", fontSize=13,
                     textColor=colors.HexColor("#1A235E"),
                     alignment=TA_CENTER, spaceAfter=2)
    plan_sub_s   = S("PlanSub", fontName="Helvetica-Oblique", fontSize=9,
                     textColor=colors.HexColor("#666666"),
                     alignment=TA_CENTER, spaceAfter=6)
    plan_cell_s  = S("PlanCell", fontName="Helvetica", fontSize=8.5,
                     textColor=colors.HexColor("#333333"))
    plan_day_s   = S("PlanDay",  fontName="Helvetica-Bold", fontSize=8.5,
                     textColor=colors.HexColor("#007A87"))
    plan_hdr_s   = S("PlanHdr",  fontName="Helvetica-Bold", fontSize=9,
                     textColor=colors.white, alignment=TA_LEFT)

    story.append(Paragraph("7-Day Bulletproof Study Plan", plan_title_s))
    story.append(Paragraph(
        "Open the PDF, jump to the listed section/question numbers, and finish each day's block before moving on.",
        plan_sub_s,
    ))

    plan_data = [[Paragraph(h, plan_hdr_s) for h in
                  ["Day", "Theme", "Question References", "Count", "Time"]]]
    for day, theme, qs, count, time in STUDY_PLAN:
        plan_data.append([
            Paragraph(day,   plan_day_s),
            Paragraph(theme, plan_cell_s),
            Paragraph(qs,    plan_cell_s),
            Paragraph(count, plan_cell_s),
            Paragraph(time,  plan_cell_s),
        ])

    plan_tbl = Table(
        plan_data,
        colWidths=[1.5*cm, 5.5*cm, 6.5*cm, 1.6*cm, 1.9*cm],
    )
    plan_style = [
        ("BACKGROUND",    (0,0), (-1,0), colors.HexColor("#1A235E")),
        ("TOPPADDING",    (0,0), (-1,-1), 4),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING",   (0,0), (-1,-1), 6),
        ("RIGHTPADDING",  (0,0), (-1,-1), 6),
        ("VALIGN",        (0,0), (-1,-1), "TOP"),
        ("GRID",          (0,0), (-1,-1), 0.3, colors.HexColor("#BDC3C7")),
    ]
    for ri in range(1, len(plan_data)):
        bg = "#F4F6FA" if ri % 2 == 1 else "#FFFFFF"
        plan_style.append(("BACKGROUND", (0, ri), (-1, ri), colors.HexColor(bg)))
    plan_tbl.setStyle(TableStyle(plan_style))
    story.append(plan_tbl)
    story.append(Spacer(1, 0.5*cm))

    for section in SECTIONS:
        sec_header = Table(
            [[Paragraph(section["title"],    sec_title_s)],
             [Paragraph(section["subtitle"], sec_sub_s)]],
            colWidths=[17*cm],
        )
        sec_header.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#007A87")),
            ("TOPPADDING",    (0,0), (-1,-1), 6),
            ("BOTTOMPADDING", (0,0), (-1,-1), 6),
            ("LEFTPADDING",   (0,0), (-1,-1), 10),
            ("RIGHTPADDING",  (0,0), (-1,-1), 10),
        ]))
        story.append(KeepTogether([sec_header, Spacer(1, 0.2*cm)]))

        for q_idx, q in enumerate(section["questions"], 1):
            items = []
            items.append(Paragraph(f"Q{q_idx}. {q['q']}", q_title_s))

            diff     = q.get("difficulty", " - ")
            pattern  = q.get("pattern", " - ")
            diff_col = DIFF_PDF.get(diff, "#333333")
            meta_row = Table(
                [[
                    Paragraph(f"<font color='{diff_col}'><b>Difficulty:</b> {diff}</font>",
                              S("m1", fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#333333"))),
                    Paragraph(f"<font color='#007A87'><b>Pattern:</b> {pattern}</font>",
                              S("m2", fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#333333"))),
                ]],
                colWidths=[8.5*cm, 8.5*cm],
            )
            meta_row.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#EBF5FB")),
                ("TOPPADDING",    (0,0), (-1,-1), 4),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ("LEFTPADDING",   (0,0), (-1,-1), 6),
            ]))
            items.append(meta_row)
            items.append(Spacer(1, 0.15*cm))

            if q.get("leetcode"):
                items.append(Paragraph(
                    f'<font color="#007A87"><b>[Link] LeetCode:</b> <a href="{q["leetcode"]}">{q["leetcode"]}</a></font>',
                    link_s,
                ))

            items.append(Paragraph("Why asked at Google/Microsoft:", why_label_s))
            items.append(Paragraph(q.get("why", ""), why_s))

            items.append(Paragraph("Key Points:", kp_label_s))
            for kp in q.get("key_points", []):
                items.append(Paragraph(f" -  {kp}", kp_s))

            if q.get("code"):
                items.append(Paragraph("Solution:", code_label_s))
                code_lines = q["code"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                code_cell  = Table(
                    [[Paragraph(f'<font face="Courier" color="#CDD6F4">{code_lines}</font>', code_s)]],
                    colWidths=[17*cm],
                )
                code_cell.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#1E1E2E")),
                    ("TOPPADDING",    (0,0), (-1,-1), 6),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                    ("LEFTPADDING",   (0,0), (-1,-1), 8),
                    ("RIGHTPADDING",  (0,0), (-1,-1), 8),
                ]))
                items.append(code_cell)
            else:
                items.append(Paragraph(
                    "[Design question  -  structure your answer using the Key Points above.]",
                    design_note,
                ))

            items.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#BDC3C7")))
            items.append(Spacer(1, 0.2*cm))

            story.append(KeepTogether(items))

        story.append(Spacer(1, 0.4*cm))

    doc.build(story)
    print(f"[PDF] Saved -> {path}")


# ?????????????????????????????????????????????????????????????
# ENTRY POINT
# ?????????????????????????????????????????????????????????????

if __name__ == "__main__":
    import os
    base = os.path.dirname(os.path.abspath(__file__))

    docx_path = os.path.join(base, "Google_MS_DS_AI_Prep_Sahil_Shrivastava.docx")
    pdf_path  = os.path.join(base, "Google_MS_DS_AI_Prep_Sahil_Shrivastava.pdf")

    build_docx(docx_path)
    build_pdf(pdf_path)

    print("\nBoth files generated successfully!")
    print(f"   DOCX -> {docx_path}")
    print(f"   PDF  -> {pdf_path}")
