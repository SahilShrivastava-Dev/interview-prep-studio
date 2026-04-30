"""
DSA & SQL Interview Preparation Document Generator
Generates DOCX and PDF for Sahil Shrivastava – Mid-Level Data Scientist interviews.
Covers: Arrays, Strings, Linked Lists, Trees, Graphs, DP, Sorting/Searching, SQL
Each question includes a LeetCode link where applicable.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY

# ─────────────────────────────────────────────────────────────
# DATA – DSA & SQL Questions with LeetCode Links
# ─────────────────────────────────────────────────────────────

SECTIONS = [
    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 1 — Arrays & Strings",
        "subtitle": "Foundation problems every Data Scientist must solve cold",
        "questions": [
            {
                "q": "Two Sum — Given an array of integers and a target, return indices of two numbers that add up to the target.",
                "leetcode": "https://leetcode.com/problems/two-sum/",
                "difficulty": "Easy",
                "pattern": "Hash Map",
                "why": "Classic warm-up; tests hash-map lookup vs brute-force O(n²) thinking.",
                "key_points": [
                    "Brute force: O(n²) — nested loop. Optimal: O(n) using dict {value: index}.",
                    "Iterate: for each num, check if (target - num) already in dict.",
                    "Return [dict[complement], i] immediately on hit.",
                    "Edge cases: duplicate values (e.g., [3,3], target=6) — handled correctly by the hash map approach.",
                    "Python: `seen = {}; for i, n in enumerate(nums): if target-n in seen: return [seen[target-n], i]; seen[n] = i`",
                ],
                "code": (
                    "def twoSum(nums, target):\n"
                    "    seen = {}\n"
                    "    for i, n in enumerate(nums):\n"
                    "        if target - n in seen:\n"
                    "            return [seen[target - n], i]\n"
                    "        seen[n] = i"
                ),
            },
            {
                "q": "Best Time to Buy and Sell Stock — Find the max profit from one buy-low, sell-high transaction.",
                "leetcode": "https://leetcode.com/problems/best-time-to-buy-and-sell-stock/",
                "difficulty": "Easy",
                "pattern": "Sliding Window / Two Pointer",
                "why": "Tests greedy single-pass thinking — relevant to time-series feature engineering mindset.",
                "key_points": [
                    "Track min_price seen so far; compute profit = price - min_price at each step.",
                    "O(n) time, O(1) space — one pass.",
                    "No need to revisit: if today's price < min_price, update min; otherwise update max_profit.",
                    "Edge case: strictly decreasing array -> profit = 0.",
                    "Python: `min_p=inf; res=0; for p in prices: min_p=min(min_p,p); res=max(res,p-min_p); return res`",
                ],
                "code": (
                    "def maxProfit(prices):\n"
                    "    min_p, res = float('inf'), 0\n"
                    "    for p in prices:\n"
                    "        min_p = min(min_p, p)\n"
                    "        res = max(res, p - min_p)\n"
                    "    return res"
                ),
            },
            {
                "q": "Longest Substring Without Repeating Characters — Find the length of the longest substring with all unique chars.",
                "leetcode": "https://leetcode.com/problems/longest-substring-without-repeating-characters/",
                "difficulty": "Medium",
                "pattern": "Sliding Window",
                "why": "Core sliding window pattern — appears as a sub-problem in text feature extraction tasks.",
                "key_points": [
                    "Maintain a window [l, r] and a set of characters in the window.",
                    "Expand r; if s[r] already in set, shrink from l until duplicate removed.",
                    "O(n) — each char added/removed at most once.",
                    "Alternative: dict storing last seen index for O(n) with fewer operations.",
                    "Edge cases: empty string -> 0; single character string -> 1.",
                ],
                "code": (
                    "def lengthOfLongestSubstring(s):\n"
                    "    seen = {}; l = res = 0\n"
                    "    for r, c in enumerate(s):\n"
                    "        if c in seen and seen[c] >= l:\n"
                    "            l = seen[c] + 1\n"
                    "        seen[c] = r\n"
                    "        res = max(res, r - l + 1)\n"
                    "    return res"
                ),
            },
            {
                "q": "Product of Array Except Self — Return array where output[i] = product of all elements except nums[i], without division.",
                "leetcode": "https://leetcode.com/problems/product-of-array-except-self/",
                "difficulty": "Medium",
                "pattern": "Prefix / Suffix Products",
                "why": "Tests ability to think in passes; without division clause forces creative prefix/suffix approach.",
                "key_points": [
                    "Pass 1 (left to right): res[i] = product of all elements to the left.",
                    "Pass 2 (right to left): multiply res[i] by running suffix product.",
                    "O(n) time, O(1) extra space (output array doesn't count).",
                    "No division needed — important for arrays with zeros.",
                    "Key insight: result[i] = prefix[i-1] * suffix[i+1].",
                ],
                "code": (
                    "def productExceptSelf(nums):\n"
                    "    n = len(nums); res = [1] * n\n"
                    "    prefix = 1\n"
                    "    for i in range(n):\n"
                    "        res[i] = prefix; prefix *= nums[i]\n"
                    "    suffix = 1\n"
                    "    for i in range(n - 1, -1, -1):\n"
                    "        res[i] *= suffix; suffix *= nums[i]\n"
                    "    return res"
                ),
            },
            {
                "q": "Container With Most Water — Given heights, find two lines that together with the x-axis form a container with the most water.",
                "leetcode": "https://leetcode.com/problems/container-with-most-water/",
                "difficulty": "Medium",
                "pattern": "Two Pointer",
                "why": "Classic two-pointer; tests ability to argue why moving the shorter pointer is always optimal (greedy proof).",
                "key_points": [
                    "l=0, r=n-1; area = min(h[l], h[r]) * (r - l).",
                    "Move the shorter pointer inward — moving the taller can only decrease area.",
                    "O(n) time, O(1) space.",
                    "Proof: if h[l] < h[r], moving r inward can't help because width decreases and height is bounded by h[l].",
                    "Edge case: all equal heights -> answer is h[0] * (n-1).",
                ],
                "code": (
                    "def maxArea(height):\n"
                    "    l, r, res = 0, len(height) - 1, 0\n"
                    "    while l < r:\n"
                    "        res = max(res, min(height[l], height[r]) * (r - l))\n"
                    "        if height[l] < height[r]: l += 1\n"
                    "        else: r -= 1\n"
                    "    return res"
                ),
            },
            {
                "q": "Maximum Subarray — Find the contiguous subarray with the largest sum (Kadane's Algorithm).",
                "leetcode": "https://leetcode.com/problems/maximum-subarray/",
                "difficulty": "Medium",
                "pattern": "Dynamic Programming / Kadane's",
                "why": "Kadane's is a fundamental DP pattern; also tests understanding of when to reset running sum.",
                "key_points": [
                    "cur = max element so far; if cur < 0, reset to 0 (start fresh).",
                    "max_sum tracks the global max.",
                    "O(n) time, O(1) space — single pass.",
                    "Divide & conquer alternative exists but O(n log n).",
                    "Edge case: all negatives -> return the largest single element.",
                ],
                "code": (
                    "def maxSubArray(nums):\n"
                    "    cur = max_s = nums[0]\n"
                    "    for n in nums[1:]:\n"
                    "        cur = max(n, cur + n)\n"
                    "        max_s = max(max_s, cur)\n"
                    "    return max_s"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 2 — Linked Lists",
        "subtitle": "Pointer manipulation and in-place reversal patterns",
        "questions": [
            {
                "q": "Reverse a Linked List — Reverse a singly linked list iteratively and recursively.",
                "leetcode": "https://leetcode.com/problems/reverse-linked-list/",
                "difficulty": "Easy",
                "pattern": "Iterative / Recursive",
                "why": "Baseline pointer manipulation; sets up merge, reorder, and palindrome problems.",
                "key_points": [
                    "Iterative: prev=None, curr=head; while curr: next=curr.next, curr.next=prev, prev=curr, curr=next.",
                    "Recursive: reverseList(head.next); head.next.next = head; head.next = None.",
                    "O(n) time, O(1) space iterative; O(n) space recursive (call stack).",
                    "Always draw the pointer diagram before coding.",
                    "Return prev (iterative) or new_head (recursive).",
                ],
                "code": (
                    "def reverseList(head):\n"
                    "    prev, curr = None, head\n"
                    "    while curr:\n"
                    "        nxt = curr.next\n"
                    "        curr.next = prev\n"
                    "        prev, curr = curr, nxt\n"
                    "    return prev"
                ),
            },
            {
                "q": "Detect Cycle in Linked List — Determine if a linked list has a cycle using Floyd's Tortoise and Hare.",
                "leetcode": "https://leetcode.com/problems/linked-list-cycle/",
                "difficulty": "Easy",
                "pattern": "Fast & Slow Pointers",
                "why": "Floyd's algorithm is a classic; tests O(1) space thinking vs. naive hash set approach.",
                "key_points": [
                    "slow moves 1 step; fast moves 2 steps; if they meet -> cycle.",
                    "If fast or fast.next is None -> no cycle.",
                    "O(n) time, O(1) space.",
                    "Follow-up: find cycle start -> reset slow to head after meeting; advance both 1 step.",
                    "Hash set alternative: O(n) space — less optimal but easier to reason about.",
                ],
                "code": (
                    "def hasCycle(head):\n"
                    "    slow = fast = head\n"
                    "    while fast and fast.next:\n"
                    "        slow = slow.next\n"
                    "        fast = fast.next.next\n"
                    "        if slow == fast:\n"
                    "            return True\n"
                    "    return False"
                ),
            },
            {
                "q": "Merge Two Sorted Lists — Merge two sorted linked lists and return the merged list.",
                "leetcode": "https://leetcode.com/problems/merge-two-sorted-lists/",
                "difficulty": "Easy",
                "pattern": "Two Pointer / Merge",
                "why": "Building block for merge sort on linked lists and multi-list merges.",
                "key_points": [
                    "Use a dummy node to simplify head selection logic.",
                    "Compare l1.val and l2.val; attach smaller, advance that pointer.",
                    "After loop, attach remaining non-null list.",
                    "O(n + m) time, O(1) space (iterative).",
                    "Recursive version is elegant but uses O(n+m) stack space.",
                ],
                "code": (
                    "def mergeTwoLists(l1, l2):\n"
                    "    dummy = cur = ListNode()\n"
                    "    while l1 and l2:\n"
                    "        if l1.val <= l2.val:\n"
                    "            cur.next, l1 = l1, l1.next\n"
                    "        else:\n"
                    "            cur.next, l2 = l2, l2.next\n"
                    "        cur = cur.next\n"
                    "    cur.next = l1 or l2\n"
                    "    return dummy.next"
                ),
            },
            {
                "q": "Reorder List — Reorder list L0->L1->…->Ln to L0->Ln->L1->Ln-1->L2->Ln-2->…",
                "leetcode": "https://leetcode.com/problems/reorder-list/",
                "difficulty": "Medium",
                "pattern": "Fast & Slow + Reverse + Merge",
                "why": "Combines three foundational linked list patterns — good complexity signal for interviewers.",
                "key_points": [
                    "Step 1: Find middle using slow/fast pointers.",
                    "Step 2: Reverse second half of the list.",
                    "Step 3: Merge first and reversed second halves alternately.",
                    "O(n) time, O(1) space — all in-place.",
                    "Common mistake: forgetting to set middle.next = None to split the list.",
                ],
                "code": (
                    "def reorderList(head):\n"
                    "    slow = fast = head\n"
                    "    while fast and fast.next:\n"
                    "        slow, fast = slow.next, fast.next.next\n"
                    "    # Reverse second half\n"
                    "    prev, curr = None, slow.next\n"
                    "    slow.next = None\n"
                    "    while curr:\n"
                    "        nxt = curr.next; curr.next = prev\n"
                    "        prev, curr = curr, nxt\n"
                    "    # Merge\n"
                    "    l1, l2 = head, prev\n"
                    "    while l2:\n"
                    "        l1.next, l2.next = l2, l1.next\n"
                    "        l1, l2 = l1.next, l2"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 3 — Trees & Binary Search Trees",
        "subtitle": "Traversals, construction, and BST properties",
        "questions": [
            {
                "q": "Invert Binary Tree — Swap left and right children of every node.",
                "leetcode": "https://leetcode.com/problems/invert-binary-tree/",
                "difficulty": "Easy",
                "pattern": "DFS / BFS",
                "why": "Classic recursion warm-up; tests comfort with tree traversal.",
                "key_points": [
                    "Recursive: swap root.left/right, then recurse on both children.",
                    "Iterative BFS: queue, pop node, swap children, enqueue non-null children.",
                    "O(n) time (visit every node), O(h) space (recursive stack).",
                    "h = O(log n) balanced, O(n) skewed.",
                    "Base case: if not root -> return None.",
                ],
                "code": (
                    "def invertTree(root):\n"
                    "    if not root: return None\n"
                    "    root.left, root.right = root.right, root.left\n"
                    "    invertTree(root.left)\n"
                    "    invertTree(root.right)\n"
                    "    return root"
                ),
            },
            {
                "q": "Maximum Depth of Binary Tree — Find the maximum depth (number of nodes along longest root-to-leaf path).",
                "leetcode": "https://leetcode.com/problems/maximum-depth-of-binary-tree/",
                "difficulty": "Easy",
                "pattern": "DFS Recursion",
                "why": "Tests recursive thinking on trees; builds intuition for height-based problems.",
                "key_points": [
                    "depth(root) = 1 + max(depth(left), depth(right)).",
                    "Base case: None -> return 0.",
                    "O(n) time, O(h) space.",
                    "BFS alternative: count levels using a queue — cleaner for iterative approach.",
                    "Common follow-up: minimum depth (must reach leaf, not just null node).",
                ],
                "code": (
                    "def maxDepth(root):\n"
                    "    if not root: return 0\n"
                    "    return 1 + max(maxDepth(root.left), maxDepth(root.right))"
                ),
            },
            {
                "q": "Validate Binary Search Tree — Determine if a tree is a valid BST.",
                "leetcode": "https://leetcode.com/problems/validate-binary-search-tree/",
                "difficulty": "Medium",
                "pattern": "DFS with Min/Max Bounds",
                "why": "Tests understanding of BST invariant — common mistake is only comparing parent-child, not full subtree range.",
                "key_points": [
                    "Pass (min_val, max_val) bounds down each recursive call.",
                    "Left child: max = current node val; Right child: min = current node val.",
                    "Node is invalid if val <= min_val or val >= max_val.",
                    "In-order traversal alternative: valid BST produces strictly increasing sequence.",
                    "Initialise: validate(root, -inf, +inf).",
                ],
                "code": (
                    "def isValidBST(root):\n"
                    "    def dfs(node, lo, hi):\n"
                    "        if not node: return True\n"
                    "        if not (lo < node.val < hi): return False\n"
                    "        return dfs(node.left, lo, node.val) and dfs(node.right, node.val, hi)\n"
                    "    return dfs(root, float('-inf'), float('inf'))"
                ),
            },
            {
                "q": "Level Order Traversal (BFS) — Return node values level by level as a list of lists.",
                "leetcode": "https://leetcode.com/problems/binary-tree-level-order-traversal/",
                "difficulty": "Medium",
                "pattern": "BFS / Queue",
                "why": "BFS on trees is foundational for shortest-path and layer-by-layer processing problems.",
                "key_points": [
                    "Use deque; process all nodes at current level before moving to next.",
                    "At each level: record queue length, pop that many nodes, append children.",
                    "O(n) time and space.",
                    "Variation: zigzag traversal — alternate append direction by level.",
                    "Common use: find minimum depth, connect next right pointers.",
                ],
                "code": (
                    "from collections import deque\n"
                    "def levelOrder(root):\n"
                    "    if not root: return []\n"
                    "    res, q = [], deque([root])\n"
                    "    while q:\n"
                    "        level = []\n"
                    "        for _ in range(len(q)):\n"
                    "            node = q.popleft()\n"
                    "            level.append(node.val)\n"
                    "            if node.left: q.append(node.left)\n"
                    "            if node.right: q.append(node.right)\n"
                    "        res.append(level)\n"
                    "    return res"
                ),
            },
            {
                "q": "Lowest Common Ancestor of a BST — Find the LCA of two nodes in a BST.",
                "leetcode": "https://leetcode.com/problems/lowest-common-ancestor-of-a-binary-search-tree/",
                "difficulty": "Medium",
                "pattern": "BST Property Traversal",
                "why": "Tests BST property usage; generalised to any binary tree is a harder but common follow-up.",
                "key_points": [
                    "If both p and q are less than root -> LCA in left subtree.",
                    "If both are greater -> LCA in right subtree.",
                    "Otherwise, current node is LCA (split point).",
                    "O(h) time — O(log n) balanced, O(n) worst.",
                    "General binary tree LCA: recurse left and right; if both return non-null -> current is LCA.",
                ],
                "code": (
                    "def lowestCommonAncestor(root, p, q):\n"
                    "    while root:\n"
                    "        if p.val < root.val and q.val < root.val:\n"
                    "            root = root.left\n"
                    "        elif p.val > root.val and q.val > root.val:\n"
                    "            root = root.right\n"
                    "        else:\n"
                    "            return root"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 4 — Graphs",
        "subtitle": "BFS, DFS, Union-Find, and topological sort",
        "questions": [
            {
                "q": "Number of Islands — Count connected components of '1's in a 2D grid.",
                "leetcode": "https://leetcode.com/problems/number-of-islands/",
                "difficulty": "Medium",
                "pattern": "DFS / BFS / Union-Find",
                "why": "Classic graph problem disguised as a grid problem — tests component-counting pattern.",
                "key_points": [
                    "DFS: when grid[r][c]=='1', increment count, DFS-flood-fill marking visited cells as '0'.",
                    "4-directional neighbours (up, down, left, right).",
                    "O(m*n) time and space.",
                    "BFS alternative: use queue, same flood fill logic.",
                    "Union-Find: union adjacent '1' cells; count unique roots.",
                ],
                "code": (
                    "def numIslands(grid):\n"
                    "    count = 0\n"
                    "    def dfs(r, c):\n"
                    "        if r < 0 or c < 0 or r >= len(grid) or c >= len(grid[0]) or grid[r][c] != '1': return\n"
                    "        grid[r][c] = '0'\n"
                    "        for dr, dc in [(1,0),(-1,0),(0,1),(0,-1)]:\n"
                    "            dfs(r+dr, c+dc)\n"
                    "    for r in range(len(grid)):\n"
                    "        for c in range(len(grid[0])):\n"
                    "            if grid[r][c] == '1':\n"
                    "                count += 1; dfs(r, c)\n"
                    "    return count"
                ),
            },
            {
                "q": "Course Schedule — Detect if all courses can be finished given prerequisites (detect cycle in directed graph).",
                "leetcode": "https://leetcode.com/problems/course-schedule/",
                "difficulty": "Medium",
                "pattern": "Topological Sort / DFS Cycle Detection",
                "why": "Directly relevant to DAG work in ML pipelines; tests topological ordering and cycle detection.",
                "key_points": [
                    "Build adjacency list; DFS with three states: unvisited(0), visiting(1), visited(2).",
                    "If a node is in 'visiting' state and we visit it again -> cycle -> return False.",
                    "Kahn's algorithm (BFS + in-degree): decrement in-degree on each removal; if processed count < numCourses -> cycle.",
                    "O(V + E) time and space.",
                    "Relevant to your DAG optimization research at EPAM — same cycle detection logic.",
                ],
                "code": (
                    "def canFinish(numCourses, prerequisites):\n"
                    "    adj = [[] for _ in range(numCourses)]\n"
                    "    for a, b in prerequisites: adj[b].append(a)\n"
                    "    state = [0] * numCourses  # 0=unvisited, 1=visiting, 2=done\n"
                    "    def dfs(node):\n"
                    "        if state[node] == 1: return False\n"
                    "        if state[node] == 2: return True\n"
                    "        state[node] = 1\n"
                    "        for nb in adj[node]:\n"
                    "            if not dfs(nb): return False\n"
                    "        state[node] = 2\n"
                    "        return True\n"
                    "    return all(dfs(i) for i in range(numCourses))"
                ),
            },
            {
                "q": "Clone Graph — Return a deep copy of an undirected graph.",
                "leetcode": "https://leetcode.com/problems/clone-graph/",
                "difficulty": "Medium",
                "pattern": "DFS with Hash Map",
                "why": "Tests object graph traversal and cycle handling — applies to deep-copy patterns in data pipelines.",
                "key_points": [
                    "Use a dict old_node -> new_node to avoid infinite loops on cycles.",
                    "DFS: if node in visited, return visited[node].",
                    "Create new node, add to visited, then clone all neighbours recursively.",
                    "O(V + E) time and space.",
                    "BFS alternative: queue + same visited dict.",
                ],
                "code": (
                    "def cloneGraph(node):\n"
                    "    visited = {}\n"
                    "    def dfs(n):\n"
                    "        if n in visited: return visited[n]\n"
                    "        clone = Node(n.val)\n"
                    "        visited[n] = clone\n"
                    "        for nb in n.neighbors:\n"
                    "            clone.neighbors.append(dfs(nb))\n"
                    "        return clone\n"
                    "    return dfs(node) if node else None"
                ),
            },
            {
                "q": "Word Ladder — Find shortest transformation sequence from beginWord to endWord changing one letter at a time.",
                "leetcode": "https://leetcode.com/problems/word-ladder/",
                "difficulty": "Hard",
                "pattern": "BFS Shortest Path",
                "why": "Tests BFS for shortest path + efficient neighbour generation; a classic NLP-adjacent graph problem.",
                "key_points": [
                    "BFS guarantees shortest path; DFS would find a path but not the shortest.",
                    "Generate neighbours: replace each character with a-z, check if in wordSet.",
                    "Remove from wordSet when visited to avoid re-processing.",
                    "O(M² × N) where M = word length, N = word count.",
                    "Bidirectional BFS optimization: halves the search space significantly.",
                ],
                "code": (
                    "from collections import deque\n"
                    "def ladderLength(beginWord, endWord, wordList):\n"
                    "    wordSet = set(wordList)\n"
                    "    if endWord not in wordSet: return 0\n"
                    "    q = deque([(beginWord, 1)])\n"
                    "    while q:\n"
                    "        word, steps = q.popleft()\n"
                    "        for i in range(len(word)):\n"
                    "            for c in 'abcdefghijklmnopqrstuvwxyz':\n"
                    "                nw = word[:i] + c + word[i+1:]\n"
                    "                if nw == endWord: return steps + 1\n"
                    "                if nw in wordSet:\n"
                    "                    wordSet.remove(nw); q.append((nw, steps+1))\n"
                    "    return 0"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 5 — Dynamic Programming",
        "subtitle": "Memoisation, tabulation, and optimal substructure",
        "questions": [
            {
                "q": "Climbing Stairs — Count ways to climb n stairs taking 1 or 2 steps at a time.",
                "leetcode": "https://leetcode.com/problems/climbing-stairs/",
                "difficulty": "Easy",
                "pattern": "Fibonacci / Bottom-Up DP",
                "why": "Gateway DP problem; teaches state definition, recurrence, and base cases.",
                "key_points": [
                    "dp[i] = dp[i-1] + dp[i-2]; base: dp[1]=1, dp[2]=2.",
                    "Equivalent to Fibonacci sequence.",
                    "Space-optimised: only keep last two values.",
                    "O(n) time, O(1) space.",
                    "Extension: k steps -> dp[i] = sum(dp[i-j] for j in 1..k).",
                ],
                "code": (
                    "def climbStairs(n):\n"
                    "    a, b = 1, 2\n"
                    "    for _ in range(n - 2):\n"
                    "        a, b = b, a + b\n"
                    "    return b if n >= 2 else 1"
                ),
            },
            {
                "q": "Longest Common Subsequence — Find length of LCS of two strings.",
                "leetcode": "https://leetcode.com/problems/longest-common-subsequence/",
                "difficulty": "Medium",
                "pattern": "2D DP",
                "why": "Foundation for diff algorithms, DNA sequence alignment, and NLP similarity tasks.",
                "key_points": [
                    "dp[i][j] = LCS length for text1[:i] and text2[:j].",
                    "If chars match: dp[i][j] = 1 + dp[i-1][j-1].",
                    "Else: dp[i][j] = max(dp[i-1][j], dp[i][j-1]).",
                    "O(m*n) time and space; reducible to O(min(m,n)) space.",
                    "Basis for Edit Distance (Levenshtein) — add deletion/insertion costs.",
                ],
                "code": (
                    "def longestCommonSubsequence(text1, text2):\n"
                    "    m, n = len(text1), len(text2)\n"
                    "    dp = [[0] * (n + 1) for _ in range(m + 1)]\n"
                    "    for i in range(1, m + 1):\n"
                    "        for j in range(1, n + 1):\n"
                    "            if text1[i-1] == text2[j-1]:\n"
                    "                dp[i][j] = 1 + dp[i-1][j-1]\n"
                    "            else:\n"
                    "                dp[i][j] = max(dp[i-1][j], dp[i][j-1])\n"
                    "    return dp[m][n]"
                ),
            },
            {
                "q": "0/1 Knapsack — Maximise value of items in a knapsack of capacity W (each item used at most once).",
                "leetcode": "https://leetcode.com/problems/partition-equal-subset-sum/",
                "difficulty": "Medium",
                "pattern": "0/1 Knapsack DP",
                "why": "Canonical DP pattern; applies to feature selection, resource allocation, and portfolio optimisation.",
                "key_points": [
                    "dp[w] = max value achievable with capacity w.",
                    "Iterate items outer, capacities inner (right to left for 0/1 to avoid reuse).",
                    "Right-to-left inner loop: dp[w] = max(dp[w], dp[w-wt[i]] + val[i]).",
                    "Partition Equal Subset Sum is a specific case: target = sum/2.",
                    "O(n * W) time, O(W) space with 1D optimisation.",
                ],
                "code": (
                    "def knapsack(weights, values, W):\n"
                    "    dp = [0] * (W + 1)\n"
                    "    for i in range(len(weights)):\n"
                    "        for w in range(W, weights[i] - 1, -1):\n"
                    "            dp[w] = max(dp[w], dp[w - weights[i]] + values[i])\n"
                    "    return dp[W]"
                ),
            },
            {
                "q": "Coin Change — Find minimum number of coins to make up a given amount.",
                "leetcode": "https://leetcode.com/problems/coin-change/",
                "difficulty": "Medium",
                "pattern": "Unbounded Knapsack DP",
                "why": "Unbounded variant — tests whether candidate distinguishes 0/1 vs. unbounded knapsack.",
                "key_points": [
                    "dp[i] = min coins to make amount i. dp[0]=0; dp[i]=inf initially.",
                    "For each amount i, try each coin: dp[i] = min(dp[i], 1 + dp[i-coin]).",
                    "Left-to-right inner loop (coin reuse allowed).",
                    "O(amount * len(coins)) time, O(amount) space.",
                    "Return -1 if dp[amount] == inf.",
                ],
                "code": (
                    "def coinChange(coins, amount):\n"
                    "    dp = [float('inf')] * (amount + 1)\n"
                    "    dp[0] = 0\n"
                    "    for i in range(1, amount + 1):\n"
                    "        for c in coins:\n"
                    "            if c <= i:\n"
                    "                dp[i] = min(dp[i], 1 + dp[i - c])\n"
                    "    return dp[amount] if dp[amount] != float('inf') else -1"
                ),
            },
            {
                "q": "Longest Increasing Subsequence — Find the length of the longest strictly increasing subsequence.",
                "leetcode": "https://leetcode.com/problems/longest-increasing-subsequence/",
                "difficulty": "Medium",
                "pattern": "DP + Binary Search",
                "why": "Classic DP; O(n log n) with patience sorting — relevant in time-series trend detection.",
                "key_points": [
                    "DP: O(n²) — dp[i] = max LIS ending at index i.",
                    "Optimal O(n log n): maintain 'tails' array; binary search for insertion point.",
                    "tails[i] = smallest tail of all increasing subsequences of length i+1.",
                    "bisect_left to find position; replace or extend tails.",
                    "len(tails) at end = LIS length.",
                ],
                "code": (
                    "import bisect\n"
                    "def lengthOfLIS(nums):\n"
                    "    tails = []\n"
                    "    for n in nums:\n"
                    "        i = bisect.bisect_left(tails, n)\n"
                    "        if i == len(tails): tails.append(n)\n"
                    "        else: tails[i] = n\n"
                    "    return len(tails)"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 6 — Sorting, Searching & Heap",
        "subtitle": "Comparison sorts, binary search, and priority queues",
        "questions": [
            {
                "q": "Binary Search — Find target in a sorted array; return index or -1.",
                "leetcode": "https://leetcode.com/problems/binary-search/",
                "difficulty": "Easy",
                "pattern": "Binary Search",
                "why": "Cornerstone algorithm; O(log n) — tests ability to handle boundary conditions (lo <= hi vs lo < hi).",
                "key_points": [
                    "lo=0, hi=n-1; mid = (lo+hi)//2.",
                    "If nums[mid]==target -> return mid.",
                    "If nums[mid]<target -> lo=mid+1; else hi=mid-1.",
                    "Loop condition: while lo <= hi.",
                    "Variants: search insert position, find first/last occurrence (bisect_left/right).",
                ],
                "code": (
                    "def search(nums, target):\n"
                    "    lo, hi = 0, len(nums) - 1\n"
                    "    while lo <= hi:\n"
                    "        mid = (lo + hi) // 2\n"
                    "        if nums[mid] == target: return mid\n"
                    "        elif nums[mid] < target: lo = mid + 1\n"
                    "        else: hi = mid - 1\n"
                    "    return -1"
                ),
            },
            {
                "q": "Kth Largest Element in an Array — Find the kth largest element without full sort.",
                "leetcode": "https://leetcode.com/problems/kth-largest-element-in-an-array/",
                "difficulty": "Medium",
                "pattern": "Min-Heap / QuickSelect",
                "why": "Tests heap usage and QuickSelect — relevant to top-K feature selection in DS workflows.",
                "key_points": [
                    "Min-heap of size k: push all, maintain k elements; return heap[0].",
                    "QuickSelect: partial quicksort — average O(n), worst O(n²).",
                    "Python: `import heapq; return heapq.nlargest(k, nums)[-1]`.",
                    "Heap approach: O(n log k) time, O(k) space.",
                    "QuickSelect: O(n) average — preferred for large arrays when k is small.",
                ],
                "code": (
                    "import heapq\n"
                    "def findKthLargest(nums, k):\n"
                    "    heap = []\n"
                    "    for n in nums:\n"
                    "        heapq.heappush(heap, n)\n"
                    "        if len(heap) > k:\n"
                    "            heapq.heappop(heap)\n"
                    "    return heap[0]"
                ),
            },
            {
                "q": "Merge K Sorted Lists — Merge k sorted linked lists into one sorted linked list.",
                "leetcode": "https://leetcode.com/problems/merge-k-sorted-lists/",
                "difficulty": "Hard",
                "pattern": "Min-Heap",
                "why": "Real-world data pipeline problem — merging sorted streams; tests heap and linked list together.",
                "key_points": [
                    "Push (node.val, i, node) for each list head into a min-heap.",
                    "Pop min, append to result, push next node from same list.",
                    "O(N log k) where N = total nodes, k = number of lists.",
                    "Avoid comparing ListNode objects directly — tie-break with index i.",
                    "Divide & conquer alternative: pair-wise merge, O(N log k) but cleaner recursion.",
                ],
                "code": (
                    "import heapq\n"
                    "def mergeKLists(lists):\n"
                    "    dummy = cur = ListNode()\n"
                    "    heap = []\n"
                    "    for i, node in enumerate(lists):\n"
                    "        if node: heapq.heappush(heap, (node.val, i, node))\n"
                    "    while heap:\n"
                    "        val, i, node = heapq.heappop(heap)\n"
                    "        cur.next = node; cur = cur.next\n"
                    "        if node.next: heapq.heappush(heap, (node.next.val, i, node.next))\n"
                    "    return dummy.next"
                ),
            },
            {
                "q": "Search in Rotated Sorted Array — Search a target in a sorted array that has been rotated at an unknown pivot.",
                "leetcode": "https://leetcode.com/problems/search-in-rotated-sorted-array/",
                "difficulty": "Medium",
                "pattern": "Modified Binary Search",
                "why": "Tests ability to extend binary search to non-standard sorted conditions — popular in DS/SDE interviews.",
                "key_points": [
                    "At any mid, one half is always sorted — use this to decide which half to search.",
                    "If left half sorted (nums[lo] <= nums[mid]): check if target in [lo, mid]; else right.",
                    "If right half sorted (nums[mid] <= nums[hi]): check if target in [mid, hi]; else left.",
                    "O(log n) time, O(1) space.",
                    "Variant: find minimum in rotated sorted array — binary search for inflection point.",
                ],
                "code": (
                    "def search(nums, target):\n"
                    "    lo, hi = 0, len(nums) - 1\n"
                    "    while lo <= hi:\n"
                    "        mid = (lo + hi) // 2\n"
                    "        if nums[mid] == target: return mid\n"
                    "        if nums[lo] <= nums[mid]:  # left sorted\n"
                    "            if nums[lo] <= target < nums[mid]: hi = mid - 1\n"
                    "            else: lo = mid + 1\n"
                    "        else:  # right sorted\n"
                    "            if nums[mid] < target <= nums[hi]: lo = mid + 1\n"
                    "            else: hi = mid - 1\n"
                    "    return -1"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 7 — SQL for Data Science",
        "subtitle": "Window functions, aggregations, and analytical queries — LeetCode SQL problems",
        "questions": [
            {
                "q": "Rank Scores — Rank scores in a Scores table without gaps (DENSE_RANK).",
                "leetcode": "https://leetcode.com/problems/rank-scores/",
                "difficulty": "Medium",
                "pattern": "Window Function — DENSE_RANK",
                "why": "Core window function; DENSE_RANK vs RANK vs ROW_NUMBER distinction is a common interview question.",
                "key_points": [
                    "DENSE_RANK: no gaps in rank even for ties. RANK: gaps after ties. ROW_NUMBER: always unique.",
                    "ORDER BY score DESC for descending rank.",
                    "Syntax: DENSE_RANK() OVER (ORDER BY score DESC) AS rank.",
                    "No PARTITION BY needed here — ranking across the entire table.",
                    "Alternative without window: correlated subquery counting distinct scores >= current score.",
                ],
                "code": (
                    "SELECT score,\n"
                    "       DENSE_RANK() OVER (ORDER BY score DESC) AS rank\n"
                    "FROM Scores\n"
                    "ORDER BY score DESC;"
                ),
            },
            {
                "q": "Nth Highest Salary — Find the Nth highest salary from an Employee table.",
                "leetcode": "https://leetcode.com/problems/nth-highest-salary/",
                "difficulty": "Medium",
                "pattern": "OFFSET / LIMIT / Subquery",
                "why": "Tests OFFSET pagination and handling of NULL when N exceeds distinct salary count.",
                "key_points": [
                    "MySQL: use LIMIT 1 OFFSET N-1 on DISTINCT salaries ordered DESC.",
                    "Must return NULL (not empty) if Nth salary doesn't exist.",
                    "CREATE FUNCTION syntax required in LeetCode MySQL.",
                    "Alternative: use DENSE_RANK() and filter WHERE rnk = N.",
                    "Handle edge case: N <= 0 or N > count of distinct salaries.",
                ],
                "code": (
                    "-- MySQL approach\n"
                    "SELECT DISTINCT salary\n"
                    "FROM Employee\n"
                    "ORDER BY salary DESC\n"
                    "LIMIT 1 OFFSET N-1;\n\n"
                    "-- Window function approach\n"
                    "SELECT MAX(salary) AS NthHighestSalary\n"
                    "FROM (\n"
                    "    SELECT salary,\n"
                    "           DENSE_RANK() OVER (ORDER BY salary DESC) AS rnk\n"
                    "    FROM Employee\n"
                    ") t\n"
                    "WHERE rnk = N;"
                ),
            },
            {
                "q": "Department Top 3 Salaries — Find employees who earn one of the top 3 unique salaries in their department.",
                "leetcode": "https://leetcode.com/problems/department-top-three-salaries/",
                "difficulty": "Hard",
                "pattern": "DENSE_RANK with PARTITION BY",
                "why": "Key interview question testing PARTITION BY — rank separately within each group.",
                "key_points": [
                    "DENSE_RANK() OVER (PARTITION BY departmentId ORDER BY salary DESC).",
                    "Filter WHERE rnk <= 3 in outer query.",
                    "JOIN with Department table to get department name.",
                    "PARTITION BY resets the rank counter for each department.",
                    "Must use DENSE_RANK (not RANK) to handle salary ties correctly.",
                ],
                "code": (
                    "SELECT d.name AS Department,\n"
                    "       e.name AS Employee,\n"
                    "       e.salary AS Salary\n"
                    "FROM (\n"
                    "    SELECT name, salary, departmentId,\n"
                    "           DENSE_RANK() OVER (\n"
                    "               PARTITION BY departmentId\n"
                    "               ORDER BY salary DESC\n"
                    "           ) AS rnk\n"
                    "    FROM Employee\n"
                    ") e\n"
                    "JOIN Department d ON e.departmentId = d.id\n"
                    "WHERE e.rnk <= 3;"
                ),
            },
            {
                "q": "Consecutive Numbers — Find all numbers that appear at least three times consecutively.",
                "leetcode": "https://leetcode.com/problems/consecutive-numbers/",
                "difficulty": "Medium",
                "pattern": "LAG / LEAD Window Functions",
                "why": "Tests LAG/LEAD — very common for time-series consecutive event detection in analytics.",
                "key_points": [
                    "LAG(num, 1) gets previous row's num; LAG(num, 2) gets two rows back.",
                    "Filter where num = lag1 = lag2.",
                    "MySQL alternative: self-join on id+1 and id+2.",
                    "Use DISTINCT to avoid duplicate results.",
                    "Real-world use: consecutive days of user activity, consecutive price increases.",
                ],
                "code": (
                    "-- LAG approach\n"
                    "SELECT DISTINCT num AS ConsecutiveNums\n"
                    "FROM (\n"
                    "    SELECT num,\n"
                    "           LAG(num, 1) OVER (ORDER BY id) AS prev1,\n"
                    "           LAG(num, 2) OVER (ORDER BY id) AS prev2\n"
                    "    FROM Logs\n"
                    ") t\n"
                    "WHERE num = prev1 AND num = prev2;\n\n"
                    "-- Self-join approach\n"
                    "SELECT DISTINCT l1.num AS ConsecutiveNums\n"
                    "FROM Logs l1\n"
                    "JOIN Logs l2 ON l2.id = l1.id + 1 AND l2.num = l1.num\n"
                    "JOIN Logs l3 ON l3.id = l1.id + 2 AND l3.num = l1.num;"
                ),
            },
            {
                "q": "Rising Temperature — Find all dates with higher temperatures than the previous day.",
                "leetcode": "https://leetcode.com/problems/rising-temperature/",
                "difficulty": "Easy",
                "pattern": "DATE arithmetic / Self-Join / LAG",
                "why": "Tests date manipulation — critical for time-series SQL analysis in data science roles.",
                "key_points": [
                    "Self-join on DATEDIFF(w1.recordDate, w2.recordDate) = 1.",
                    "Filter where w1.temperature > w2.temperature.",
                    "LAG approach: LAG(temperature) OVER (ORDER BY recordDate) for previous day temp.",
                    "Must use DATEDIFF or DATE arithmetic — not just id-1, as days may have gaps.",
                    "MySQL: DATEDIFF(date1, date2); PostgreSQL: date1 - date2.",
                ],
                "code": (
                    "-- Self-join approach\n"
                    "SELECT w1.id\n"
                    "FROM Weather w1\n"
                    "JOIN Weather w2\n"
                    "  ON DATEDIFF(w1.recordDate, w2.recordDate) = 1\n"
                    "WHERE w1.temperature > w2.temperature;\n\n"
                    "-- LAG approach\n"
                    "SELECT id FROM (\n"
                    "    SELECT id, recordDate, temperature,\n"
                    "           LAG(temperature) OVER (ORDER BY recordDate) AS prev_temp,\n"
                    "           LAG(recordDate)  OVER (ORDER BY recordDate) AS prev_date\n"
                    "    FROM Weather\n"
                    ") t\n"
                    "WHERE temperature > prev_temp\n"
                    "  AND DATEDIFF(recordDate, prev_date) = 1;"
                ),
            },
            {
                "q": "Median Employee Salary — Find the median salary of each company.",
                "leetcode": "https://leetcode.com/problems/median-employee-salary/",
                "difficulty": "Hard",
                "pattern": "ROW_NUMBER + COUNT",
                "why": "Median in SQL is non-trivial; tests ability to derive statistical aggregates using window functions.",
                "key_points": [
                    "Row number ascending and descending within each company.",
                    "Median rows: where row_asc >= row_desc (for odd and even counts).",
                    "Alternative: PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY salary) in PostgreSQL.",
                    "MySQL lacks native MEDIAN — must derive with ROW_NUMBER or subqueries.",
                    "Key insight: median is the middle value where count_below ≈ count_above.",
                ],
                "code": (
                    "SELECT id, company, salary\n"
                    "FROM (\n"
                    "    SELECT id, company, salary,\n"
                    "           ROW_NUMBER() OVER (PARTITION BY company ORDER BY salary ASC)  AS rn_asc,\n"
                    "           ROW_NUMBER() OVER (PARTITION BY company ORDER BY salary DESC) AS rn_desc\n"
                    "    FROM Employee\n"
                    ") t\n"
                    "WHERE rn_asc BETWEEN rn_desc - 1 AND rn_desc + 1\n"
                    "ORDER BY company, salary;"
                ),
            },
            {
                "q": "Trips and Users — Compute the cancellation rate for unbanned users on specific dates.",
                "leetcode": "https://leetcode.com/problems/trips-and-users/",
                "difficulty": "Hard",
                "pattern": "JOIN + CASE WHEN + GROUP BY + ROUND",
                "why": "Realistic analytics query — filters, joins, conditional aggregation, and rounding in one problem.",
                "key_points": [
                    "Filter unbanned users: JOIN Users on client_id and driver_id where banned='No'.",
                    "Filter date range with WHERE recordDate BETWEEN '2013-10-01' AND '2013-10-03'.",
                    "Cancellation rate = SUM(CASE WHEN status != 'completed' THEN 1 ELSE 0 END) / COUNT(*).",
                    "ROUND(..., 2) for 2 decimal places.",
                    "GROUP BY request_at; alias as Day in output.",
                ],
                "code": (
                    "SELECT t.request_at AS Day,\n"
                    "       ROUND(\n"
                    "           SUM(CASE WHEN t.status != 'completed' THEN 1 ELSE 0 END)\n"
                    "           / COUNT(*), 2\n"
                    "       ) AS 'Cancellation Rate'\n"
                    "FROM Trips t\n"
                    "JOIN Users c ON t.client_id = c.users_id AND c.banned = 'No'\n"
                    "JOIN Users d ON t.driver_id = d.users_id AND d.banned = 'No'\n"
                    "WHERE t.request_at BETWEEN '2013-10-01' AND '2013-10-03'\n"
                    "GROUP BY t.request_at\n"
                    "ORDER BY Day;"
                ),
            },
            {
                "q": "Employees Earning More Than Their Managers — Find employees with salary > their manager's salary.",
                "leetcode": "https://leetcode.com/problems/employees-earning-more-than-their-managers/",
                "difficulty": "Easy",
                "pattern": "Self-Join",
                "why": "Baseline self-join pattern — every SQL candidate must handle hierarchical table queries.",
                "key_points": [
                    "Self-join Employee as e1 (employee) and e2 (manager) on e1.managerId = e2.id.",
                    "Filter: WHERE e1.salary > e2.salary.",
                    "No subquery needed — simple self-join.",
                    "Watch out for employees without managers (managerId IS NULL) — excluded by inner join.",
                    "Alternative: subquery WHERE salary > (SELECT salary FROM Employee WHERE id = managerId).",
                ],
                "code": (
                    "SELECT e1.name AS Employee\n"
                    "FROM Employee e1\n"
                    "JOIN Employee e2 ON e1.managerId = e2.id\n"
                    "WHERE e1.salary > e2.salary;"
                ),
            },
        ],
    },

    # ──────────────────────────────────────────────────────────
    {
        "title": "Section 8 — Hash Maps, Stacks & Queues",
        "subtitle": "O(1) lookup structures and LIFO/FIFO patterns",
        "questions": [
            {
                "q": "Valid Parentheses — Given a string of brackets, determine if it is valid (properly opened and closed).",
                "leetcode": "https://leetcode.com/problems/valid-parentheses/",
                "difficulty": "Easy",
                "pattern": "Stack",
                "why": "Classic stack problem; tests LIFO thinking and bracket-matching.",
                "key_points": [
                    "Push open brackets onto stack; for close brackets, check if top of stack matches.",
                    "Map: ')':'(', '}':'{', ']':'['.",
                    "At end, stack must be empty for valid input.",
                    "O(n) time, O(n) space.",
                    "Edge cases: empty string -> True; only close brackets -> False.",
                ],
                "code": (
                    "def isValid(s):\n"
                    "    stack = []\n"
                    "    match = {')': '(', '}': '{', ']': '['}\n"
                    "    for c in s:\n"
                    "        if c in match:\n"
                    "            if not stack or stack[-1] != match[c]: return False\n"
                    "            stack.pop()\n"
                    "        else:\n"
                    "            stack.append(c)\n"
                    "    return len(stack) == 0"
                ),
            },
            {
                "q": "LRU Cache — Design a data structure that follows Least Recently Used eviction policy.",
                "leetcode": "https://leetcode.com/problems/lru-cache/",
                "difficulty": "Medium",
                "pattern": "OrderedDict / Doubly Linked List + Hash Map",
                "why": "Real-world system design; tests combination of O(1) lookup and O(1) order tracking.",
                "key_points": [
                    "Python: collections.OrderedDict — move_to_end() and popitem(last=False).",
                    "Manual: Hash Map (key -> node) + Doubly Linked List (order).",
                    "get(): O(1) — lookup + move to end. put(): O(1) — insert + evict if over capacity.",
                    "Head = LRU (evict first); Tail = MRU (most recently used).",
                    "Use dummy head/tail nodes to simplify edge cases.",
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
                    "        if key in self.cache: self.cache.move_to_end(key)\n"
                    "        self.cache[key] = value\n"
                    "        if len(self.cache) > self.cap:\n"
                    "            self.cache.popitem(last=False)"
                ),
            },
            {
                "q": "Top K Frequent Elements — Return the k most frequent elements in an array.",
                "leetcode": "https://leetcode.com/problems/top-k-frequent-elements/",
                "difficulty": "Medium",
                "pattern": "Bucket Sort / Heap",
                "why": "Tests frequency counting and top-K retrieval — relevant to feature importance ranking in DS.",
                "key_points": [
                    "Bucket sort approach: O(n) — index buckets by frequency (max freq = n).",
                    "Count frequencies with Counter; bucket[freq].append(num).",
                    "Collect from high-freq buckets until k elements found.",
                    "Heap approach: O(n log k) — Counter.most_common(k).",
                    "Bucket sort is optimal when k is close to n.",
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
                    "        if len(res) >= k: return res[:k]\n"
                    "    return res"
                ),
            },
        ],
    },
]

# ─────────────────────────────────────────────────────────────
# COLOUR PALETTE
# ─────────────────────────────────────────────────────────────

NAVY       = RGBColor(0x1A, 0x23, 0x5E)
TEAL       = RGBColor(0x00, 0x7A, 0x87)
GOLD       = RGBColor(0xD4, 0xAF, 0x37)
LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DARK_GREY  = RGBColor(0x33, 0x33, 0x33)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GREEN      = RGBColor(0x27, 0xAE, 0x60)
ORANGE     = RGBColor(0xE6, 0x7E, 0x22)
RED        = RGBColor(0xC0, 0x39, 0x2B)
BLUE_LIGHT = RGBColor(0xEB, 0xF5, 0xFB)
CODE_BG    = RGBColor(0x1E, 0x1E, 0x2E)  # dark code background
CODE_FG    = RGBColor(0xCD, 0xD6, 0xF4)  # light code text

DIFF_COLOR = {
    "Easy":   GREEN,
    "Medium": ORANGE,
    "Hard":   RED,
}

# ─────────────────────────────────────────────────────────────
# DOCX HELPERS
# ─────────────────────────────────────────────────────────────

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
    run.font.size  = Pt(size)
    run.font.color.rgb = color or DARK_GREY
    return p


def add_code_block_docx(doc, code: str):
    """Dark-background monospace code block in DOCX."""
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    set_cell_bg(cell, "1E1E2E")
    cell.paragraphs[0].clear()
    p   = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(code)
    run.font.name = "Courier New"
    run.font.size = Pt(8.5)
    run.font.color.rgb = CODE_FG
    doc.add_paragraph()


def add_leetcode_link_docx(doc, url: str):
    """Add a clickable LeetCode link paragraph."""
    p   = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(4)
    label = p.add_run("[LeetCode] ")
    label.bold = True
    label.font.size = Pt(9)
    label.font.color.rgb = TEAL
    link  = p.add_run(url)
    link.font.size = Pt(9)
    link.font.color.rgb = TEAL
    link.underline = True


def build_docx(path: str):
    doc = Document()

    # Page margins
    for sec in doc.sections:
        sec.top_margin    = Cm(1.8)
        sec.bottom_margin = Cm(1.8)
        sec.left_margin   = Cm(2.0)
        sec.right_margin  = Cm(2.0)

    # ── TITLE PAGE ──────────────────────────────────────────
    title_tbl = doc.add_table(rows=1, cols=1)
    title_tbl.style = "Table Grid"
    title_cell = title_tbl.cell(0, 0)
    set_cell_bg(title_cell, "1A235E")
    title_cell.width = Inches(6.5)

    for text, sz, bold, col in [
        ("Sahil Shrivastava", 22, True,  "FFFFFF"),
        ("DSA & SQL Interview Preparation", 17, True,  "D4AF37"),
        ("Data Structures · Algorithms · SQL · LeetCode", 12, False, "B0BEC5"),
        ("Mid-Level Data Scientist · 2025–2026", 10, False, "90A4AE"),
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

    # ── SECTIONS ────────────────────────────────────────────
    for sec_idx, section in enumerate(SECTIONS, 1):

        # Section header
        hdr_tbl = doc.add_table(rows=1, cols=1)
        hdr_tbl.style = "Table Grid"
        hdr_cell = hdr_tbl.cell(0, 0)
        set_cell_bg(hdr_cell, "007A87")
        p = hdr_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after  = Pt(2)
        run = p.add_run(section["title"])
        run.bold = True
        run.font.size = Pt(14)
        run.font.color.rgb = WHITE

        p2 = hdr_cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after  = Pt(4)
        r2 = p2.add_run(section["subtitle"])
        r2.italic = True
        r2.font.size = Pt(10)
        r2.font.color.rgb = RGBColor(0xD0, 0xE8, 0xEB)

        doc.add_paragraph()

        for q_idx, q in enumerate(section["questions"], 1):

            # Question number + title
            add_paragraph(
                doc,
                f"Q{q_idx}. {q['q']}",
                bold=True, size=11, color=NAVY,
                space_before=6, space_after=2,
            )

            # Metadata row
            meta_tbl = doc.add_table(rows=1, cols=3)
            meta_tbl.style = "Table Grid"
            labels = [
                ("Difficulty", q.get("difficulty", "—"), DIFF_COLOR.get(q.get("difficulty", "—"), DARK_GREY)),
                ("Pattern",    q.get("pattern", "—"),    TEAL),
                ("LeetCode",   "See link below",         NAVY),
            ]
            for ci, (lbl, val, vcol) in enumerate(labels):
                cell = meta_tbl.cell(0, ci)
                set_cell_bg(cell, "EBF5FB")
                cp = cell.add_paragraph()
                r1 = cp.add_run(f"{lbl}: ")
                r1.bold = True
                r1.font.size = Pt(9)
                r1.font.color.rgb = DARK_GREY
                r2 = cp.add_run(val)
                r2.bold = True
                r2.font.size = Pt(9)
                r2.font.color.rgb = vcol

            doc.add_paragraph()

            # LeetCode link
            if q.get("leetcode"):
                add_leetcode_link_docx(doc, q["leetcode"])

            # Why it matters
            add_paragraph(doc, "Why asked:", bold=True, size=9.5, color=TEAL, space_before=4)
            add_paragraph(doc, q.get("why", ""), italic=True, size=9.5, color=DARK_GREY, space_after=4)

            # Key Points
            add_paragraph(doc, "Key Points:", bold=True, size=9.5, color=NAVY, space_before=4)
            for kp in q.get("key_points", []):
                p_kp = doc.add_paragraph(style="List Bullet")
                p_kp.paragraph_format.space_before = Pt(1)
                p_kp.paragraph_format.space_after  = Pt(1)
                run = p_kp.add_run(kp)
                run.font.size = Pt(9)
                run.font.color.rgb = DARK_GREY

            # Code snippet
            if q.get("code"):
                add_paragraph(doc, "Solution:", bold=True, size=9.5, color=NAVY, space_before=6)
                add_code_block_docx(doc, q["code"])

            # Separator
            doc.add_paragraph()

    doc.save(path)
    print(f"[DOCX] Saved -> {path}")


# ─────────────────────────────────────────────────────────────
# PDF BUILDER
# ─────────────────────────────────────────────────────────────

def build_pdf(path: str):
    doc = SimpleDocTemplate(
        path,
        pagesize=A4,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
        leftMargin=2.0 * cm,
        rightMargin=2.0 * cm,
    )

    styles = getSampleStyleSheet()

    def S(name, **kw):
        return ParagraphStyle(name, **kw)

    base        = styles["Normal"]
    title_s     = S("TitleStyle",   fontName="Helvetica-Bold",   fontSize=20, textColor=colors.white,                alignment=TA_CENTER, spaceAfter=6)
    sub_s       = S("SubTitle",     fontName="Helvetica-Oblique",fontSize=12, textColor=colors.HexColor("#D4AF37"),  alignment=TA_CENTER, spaceAfter=4)
    meta_s      = S("Meta",         fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#90A4AE"),  alignment=TA_CENTER, spaceAfter=10)
    sec_title_s = S("SecTitle",     fontName="Helvetica-Bold",   fontSize=13, textColor=colors.white,                spaceBefore=4, spaceAfter=2)
    sec_sub_s   = S("SecSub",       fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#D0E8EB"),  spaceAfter=6)
    q_title_s   = S("QTitle",       fontName="Helvetica-Bold",   fontSize=10, textColor=colors.HexColor("#1A235E"),  spaceBefore=10, spaceAfter=3)
    why_label_s = S("WhyLabel",     fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#007A87"),  spaceBefore=4, spaceAfter=1)
    why_s       = S("WhyText",      fontName="Helvetica-Oblique",fontSize=9,  textColor=colors.HexColor("#333333"),  spaceAfter=4)
    kp_label_s  = S("KPLabel",      fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#1A235E"),  spaceBefore=4, spaceAfter=1)
    kp_s        = S("KPText",       fontName="Helvetica",        fontSize=8.5,textColor=colors.HexColor("#333333"),  leftIndent=12, spaceAfter=2)
    code_label_s= S("CodeLabel",    fontName="Helvetica-Bold",   fontSize=9,  textColor=colors.HexColor("#1A235E"),  spaceBefore=6, spaceAfter=2)
    code_s      = S("CodeText",     fontName="Courier",          fontSize=7.5,textColor=colors.HexColor("#CDD6F4"),  spaceAfter=2, leading=11)
    link_s      = S("LinkText",     fontName="Helvetica",        fontSize=8.5,textColor=colors.HexColor("#007A87"),  spaceAfter=4)

    DIFF_PDF = {"Easy": "#27AE60", "Medium": "#E67E22", "Hard": "#C0392B"}

    story = []

    # ── TITLE BLOCK ─────────────────────────────────────────
    title_data = [[
        Paragraph("Sahil Shrivastava", title_s),
    ]]
    title_tbl = Table(title_data, colWidths=[17 * cm])
    title_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#1A235E")),
        ("TOPPADDING",    (0,0), (-1,-1), 12),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING",   (0,0), (-1,-1), 10),
        ("RIGHTPADDING",  (0,0), (-1,-1), 10),
    ]))
    story.append(title_tbl)

    sub_data = [[
        Paragraph("DSA &amp; SQL Interview Preparation", sub_s),
    ]]
    sub_tbl = Table(sub_data, colWidths=[17 * cm])
    sub_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#1A235E")),
        ("TOPPADDING",    (0,0), (-1,-1), 2),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING",   (0,0), (-1,-1), 10),
        ("RIGHTPADDING",  (0,0), (-1,-1), 10),
    ]))
    story.append(sub_tbl)

    meta_data = [[
        Paragraph("Data Structures · Algorithms · SQL · LeetCode  |  Mid-Level Data Scientist · 2025–2026", meta_s),
    ]]
    meta_tbl = Table(meta_data, colWidths=[17 * cm])
    meta_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#1A235E")),
        ("TOPPADDING",    (0,0), (-1,-1), 2),
        ("BOTTOMPADDING", (0,0), (-1,-1), 12),
        ("LEFTPADDING",   (0,0), (-1,-1), 10),
        ("RIGHTPADDING",  (0,0), (-1,-1), 10),
    ]))
    story.append(meta_tbl)
    story.append(Spacer(1, 0.4 * cm))

    # ── SECTIONS ────────────────────────────────────────────
    for section in SECTIONS:

        # Section header
        sec_header = Table(
            [[Paragraph(section["title"], sec_title_s)],
             [Paragraph(section["subtitle"], sec_sub_s)]],
            colWidths=[17 * cm],
        )
        sec_header.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#007A87")),
            ("TOPPADDING",    (0,0), (-1,-1), 6),
            ("BOTTOMPADDING", (0,0), (-1,-1), 6),
            ("LEFTPADDING",   (0,0), (-1,-1), 10),
            ("RIGHTPADDING",  (0,0), (-1,-1), 10),
        ]))
        story.append(KeepTogether([sec_header, Spacer(1, 0.2 * cm)]))

        for q_idx, q in enumerate(section["questions"], 1):

            items = []

            # Question title
            items.append(Paragraph(f"Q{q_idx}. {q['q']}", q_title_s))

            # Metadata badges
            diff      = q.get("difficulty", "—")
            pattern   = q.get("pattern", "—")
            diff_col  = DIFF_PDF.get(diff, "#333333")
            meta_row  = Table(
                [[
                    Paragraph(f"<font color='{diff_col}'><b>Difficulty:</b> {diff}</font>", S("m1", fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#333333"))),
                    Paragraph(f"<font color='#007A87'><b>Pattern:</b> {pattern}</font>",     S("m2", fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#333333"))),
                ]],
                colWidths=[8.5 * cm, 8.5 * cm],
            )
            meta_row.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#EBF5FB")),
                ("TOPPADDING",    (0,0), (-1,-1), 4),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ("LEFTPADDING",   (0,0), (-1,-1), 6),
            ]))
            items.append(meta_row)
            items.append(Spacer(1, 0.15 * cm))

            # LeetCode link
            if q.get("leetcode"):
                items.append(Paragraph(
                    f'<font color="#007A87"><b>[Link] LeetCode:</b> <a href="{q["leetcode"]}">{q["leetcode"]}</a></font>',
                    link_s,
                ))

            # Why
            items.append(Paragraph("Why asked:", why_label_s))
            items.append(Paragraph(q.get("why", ""), why_s))

            # Key points
            items.append(Paragraph("Key Points:", kp_label_s))
            for kp in q.get("key_points", []):
                items.append(Paragraph(f"• {kp}", kp_s))

            # Code
            if q.get("code"):
                items.append(Paragraph("Solution:", code_label_s))
                code_lines = q["code"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                code_cell  = Table(
                    [[Paragraph(f'<font face="Courier" color="#CDD6F4">{code_lines}</font>', code_s)]],
                    colWidths=[17 * cm],
                )
                code_cell.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#1E1E2E")),
                    ("TOPPADDING",    (0,0), (-1,-1), 6),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                    ("LEFTPADDING",   (0,0), (-1,-1), 8),
                    ("RIGHTPADDING",  (0,0), (-1,-1), 8),
                ]))
                items.append(code_cell)

            items.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#BDC3C7")))
            items.append(Spacer(1, 0.2 * cm))

            story.append(KeepTogether(items))

        story.append(Spacer(1, 0.4 * cm))

    doc.build(story)
    print(f"[PDF] Saved -> {path}")


# ─────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import os
    base = os.path.dirname(os.path.abspath(__file__))

    docx_path = os.path.join(base, "DSA_SQL_Prep_Sahil_Shrivastava.docx")
    pdf_path  = os.path.join(base, "DSA_SQL_Prep_Sahil_Shrivastava.pdf")

    build_docx(docx_path)
    build_pdf(pdf_path)

    print("\nBoth files generated successfully!")
    print(f"   DOCX -> {docx_path}")
    print(f"   PDF  -> {pdf_path}")
