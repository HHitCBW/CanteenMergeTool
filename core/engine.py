# -*- coding: utf-8 -*-
"""通用规则驱动分类引擎（v1.3.8-beta，纯本地、零外部依赖、100% 可追溯）。

特性：
- 文本归一化（全角转半角、大小写折叠、空白清理、可选剥离括号规格备注）
- 多级匹配：用户精确词典 > 历史映射 > Profile 精确表 > 优先级分组关键词规则
- 负向排除词（exclude）防止单字或宽泛关键词误伤
- 同级规则冲突检测（conflict）：不静默吞掉冲突，完整保留全部候选分类与命中规则
- 离线模糊推荐（difflib）：仅对未匹配项提供候选建议，绝不自动落库误分类
"""
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher
import re
import unicodedata
from typing import Dict, List, Optional, Tuple

_BRACKET_RE = re.compile(r'[\(（\[【][^\)）\]】]*[\)）\]】]')
_SPACE_RE = re.compile(r'\s+')


def normalize_text(text: str, lowercase: bool = True, halfwidth: bool = True) -> str:
    """对输入文本执行温和标准化。"""
    if text is None:
        return ''
    s = str(text)
    if halfwidth:
        s = unicodedata.normalize('NFKC', s)
    s = _SPACE_RE.sub(' ', s).strip()
    if lowercase:
        s = s.lower()
    return s


def strip_brackets(text: str) -> str:
    """剥离括号内的规格或备注（如 '(500g)'、'（净重）'）。"""
    cleaned = _BRACKET_RE.sub('', text).strip()
    return _SPACE_RE.sub(' ', cleaned) if cleaned else text


@dataclass
class MatchResult:
    """单条记录的可追溯分类结果。"""
    raw_text: str
    normalized: str
    status: str  # 'matched' | 'conflict' | 'unmatched'
    category: Optional[str] = None
    source: Optional[str] = None  # 'exact_user' | 'history' | 'exact_profile' | 'keyword' | None
    matched_rule: str = ''
    candidates: List[Dict[str, str]] = field(default_factory=list)
    suggestion: Optional[Dict[str, object]] = None
    row_index: Optional[int] = None

    def to_dict(self) -> dict:
        return {
            'row_index': self.row_index,
            'raw_text': self.raw_text,
            'normalized': self.normalized,
            'status': self.status,
            'category': self.category,
            'source': self.source,
            'matched_rule': self.matched_rule,
            'candidates': list(self.candidates),
            'suggestion': dict(self.suggestion) if self.suggestion else None,
        }


class ClassificationEngine:
    """规则驱动的通用分类引擎，可运行任意行业 Profile 配置。"""

    def __init__(
        self,
        profile: dict,
        user_exact_map: Optional[Dict[str, str]] = None,
        history_map: Optional[Dict[str, str]] = None,
    ):
        self.profile = profile or {}
        norm_cfg = self.profile.get('normalize') or {}
        self.opt_strip_brackets = bool(norm_cfg.get('strip_brackets', True))
        self.opt_lowercase = bool(norm_cfg.get('lowercase', True))
        self.opt_halfwidth = bool(norm_cfg.get('halfwidth', True))

        # 预处理精确词典（保留原键与归一化键两层查找，避免大小写/空格差异漏命中）
        self.user_exact_raw = {str(k).strip(): str(v) for k, v in (user_exact_map or {}).items() if str(k).strip()}
        self.user_exact_norm = {
            normalize_text(k, self.opt_lowercase, self.opt_halfwidth): v
            for k, v in self.user_exact_raw.items()
        }

        self.history_raw = {str(k).strip(): str(v) for k, v in (history_map or {}).items() if str(k).strip()}
        self.history_norm = {
            normalize_text(k, self.opt_lowercase, self.opt_halfwidth): v
            for k, v in self.history_raw.items()
        }

        prof_exact = self.profile.get('exact_map') or {}
        self.profile_exact_raw = {str(k).strip(): str(v) for k, v in prof_exact.items() if str(k).strip()}
        self.profile_exact_norm = {
            normalize_text(k, self.opt_lowercase, self.opt_halfwidth): v
            for k, v in self.profile_exact_raw.items()
        }

        # 按 priority 分组整理品类规则，组内关键词按长度降序优先匹配更具体词条
        self.categories = []
        self.priority_groups: List[Tuple[int, List[dict]]] = []
        grouped: Dict[int, List[dict]] = {}
        for cat in self.profile.get('categories') or []:
            cname = str(cat.get('name', '')).strip()
            if not cname:
                continue
            prio = int(cat.get('priority', 10))
            kws_raw = [str(k).strip() for k in (cat.get('keywords') or []) if str(k).strip()]
            kws_sorted = sorted(
                [(k, normalize_text(k, self.opt_lowercase, self.opt_halfwidth)) for k in kws_raw],
                key=lambda x: len(x[1]),
                reverse=True,
            )
            excludes = [
                normalize_text(e, self.opt_lowercase, self.opt_halfwidth)
                for e in (cat.get('exclude') or [])
                if str(e).strip()
            ]
            entry = {
                'name': cname,
                'priority': prio,
                'color': cat.get('color', ''),
                'keywords': [x for x in kws_sorted if x[1]],
                'exclude': [e for e in excludes if e],
            }
            self.categories.append(cname)
            grouped.setdefault(prio, []).append(entry)

        for prio in sorted(grouped.keys()):
            self.priority_groups.append((prio, grouped[prio]))

        # 懒加载离线模糊推荐参考语料与字符 2-gram 倒排索引，仅在出现未匹配条目时构建一次
        self._fuzzy_corpus: Optional[List[Tuple[str, str, str]]] = None
        self._bigram_index: Optional[Dict[str, List[int]]] = None
        self._fuzzy_cache: Dict[str, Optional[dict]] = {}

    @staticmethod
    def _char_bigrams(s: str) -> set:
        if len(s) < 2:
            return {s} if s else set()
        return {s[i:i + 2] for i in range(len(s) - 1)}

    def _ensure_fuzzy_corpus(self) -> List[Tuple[str, str, str]]:
        if self._fuzzy_corpus is not None:
            return self._fuzzy_corpus
        corpus: List[Tuple[str, str, str]] = []
        seen_ref = set()
        for src_map in (self.user_exact_raw, self.history_raw, self.profile_exact_raw):
            for k, v in src_map.items():
                nk = normalize_text(k, self.opt_lowercase, self.opt_halfwidth)
                if nk and (nk, v) not in seen_ref:
                    seen_ref.add((nk, v))
                    corpus.append((nk, k, v))
        for _, entries in self.priority_groups:
            for e in entries:
                for raw_kw, norm_kw in e['keywords']:
                    if len(norm_kw) >= 2 and (norm_kw, e['name']) not in seen_ref:
                        seen_ref.add((norm_kw, e['name']))
                        corpus.append((norm_kw, raw_kw, e['name']))
        bigram_index: Dict[str, List[int]] = {}
        for idx, (ref_norm, _, _) in enumerate(corpus):
            if len(ref_norm) < 2:
                continue
            for bg in self._char_bigrams(ref_norm):
                bigram_index.setdefault(bg, []).append(idx)
        self._fuzzy_corpus = corpus
        self._bigram_index = bigram_index
        return corpus

    def _lookup_exact(self, raw: str, norm: str, core: str, raw_map: dict, norm_map: dict):
        if raw in raw_map:
            return raw_map[raw], raw
        if norm in norm_map:
            return norm_map[norm], norm
        if core and core != norm and core in norm_map:
            return norm_map[core], core
        return None, ''

    def _suggest_fuzzy(self, target: str, threshold: float = 0.62) -> Optional[dict]:
        """利用字符 2-gram 倒排索引召回 + SequenceMatcher 滑窗精排提供纯离线候选推荐（带缓存）。"""
        if not target or len(target) < 2:
            return None
        if target in self._fuzzy_cache:
            cached = self._fuzzy_cache[target]
            return dict(cached) if cached else None
        corpus = self._ensure_fuzzy_corpus()
        if not corpus:
            self._fuzzy_cache[target] = None
            return None

        # 语料较大时先通过 2-gram 倒排索引召回 Top-80 候选，兼顾速度与召回率
        if len(corpus) > 100 and self._bigram_index:
            cand_votes = Counter()
            for bg in self._char_bigrams(target):
                for idx in self._bigram_index.get(bg, ()):
                    cand_votes[idx] += 1
            if cand_votes:
                cand_items = [corpus[idx] for idx, _ in cand_votes.most_common(80)]
            else:
                cand_items = corpus
        else:
            cand_items = corpus

        best_score = 0.0
        best_item = None
        t_len = len(target)
        for ref_norm, ref_raw, cat in cand_items:
            r_len = len(ref_norm)
            if r_len < 2:
                continue
            score = SequenceMatcher(None, target, ref_norm).ratio()
            # 长品名对比短词条（>=3字）时，按等长滑窗取最佳局部相似度，避免长度差稀释分数
            if r_len >= 3 and t_len > r_len:
                for i in range(0, t_len - r_len + 1):
                    sub = target[i:i + r_len]
                    s_local = SequenceMatcher(None, sub, ref_norm).ratio()
                    if s_local > score:
                        score = s_local
            if score > best_score:
                best_score = score
                best_item = (cat, ref_raw, score)
        res = None
        if best_item and best_item[2] >= threshold:
            res = {
                'category': best_item[0],
                'ref': best_item[1],
                'score': round(best_item[2], 2),
            }
        self._fuzzy_cache[target] = res
        return dict(res) if res else None

    def classify_one(self, text: str, row_index: Optional[int] = None) -> MatchResult:
        raw = '' if text is None else str(text).strip()
        norm = normalize_text(raw, self.opt_lowercase, self.opt_halfwidth)
        core = strip_brackets(norm) if self.opt_strip_brackets else norm

        if not norm:
            return MatchResult(
                raw_text=raw,
                normalized='',
                status='unmatched',
                matched_rule='空值',
                row_index=row_index,
            )

        # 1. 用户自定义精确词典
        cat, hit_key = self._lookup_exact(raw, norm, core, self.user_exact_raw, self.user_exact_norm)
        if cat:
            return MatchResult(
                raw_text=raw,
                normalized=norm,
                status='matched',
                category=cat,
                source='exact_user',
                matched_rule=f'自定义词典:{hit_key}',
                candidates=[{'category': cat, 'rule': hit_key}],
                row_index=row_index,
            )

        # 2. 历史映射表（如食堂目标表历史品名）
        cat, hit_key = self._lookup_exact(raw, norm, core, self.history_raw, self.history_norm)
        if cat:
            return MatchResult(
                raw_text=raw,
                normalized=norm,
                status='matched',
                category=cat,
                source='history',
                matched_rule=f'历史记录:{hit_key}',
                candidates=[{'category': cat, 'rule': hit_key}],
                row_index=row_index,
            )

        # 3. Profile 内置精确修正表
        cat, hit_key = self._lookup_exact(raw, norm, core, self.profile_exact_raw, self.profile_exact_norm)
        if cat:
            return MatchResult(
                raw_text=raw,
                normalized=norm,
                status='matched',
                category=cat,
                source='exact_profile',
                matched_rule=f'精确规则:{hit_key}',
                candidates=[{'category': cat, 'rule': hit_key}],
                row_index=row_index,
            )

        # 4. 优先级分组关键词匹配（先尝试剥离括号备注后的核心文本，未命中再回退规范全文）
        targets = (core, norm) if core != norm else (core,)
        for target in targets:
            for prio, entries in self.priority_groups:
                hits = []
                for entry in entries:
                    if entry['exclude'] and any(ex in target for ex in entry['exclude']):
                        continue
                    for raw_kw, norm_kw in entry['keywords']:
                        if norm_kw in target:
                            hits.append({'category': entry['name'], 'rule': raw_kw, 'norm_kw': norm_kw})
                            break
                if len(hits) == 1:
                    h0 = hits[0]
                    return MatchResult(
                        raw_text=raw,
                        normalized=norm,
                        status='matched',
                        category=h0['category'],
                        source='keyword',
                        matched_rule=f'关键词:{h0["rule"]}',
                        candidates=[{'category': h0['category'], 'rule': h0['rule']}],
                        row_index=row_index,
                    )
                if len(hits) > 1:
                    # 同级消歧：若某条命中词被另一条命中词严格包含（如「笔记本」⊂「笔记本电脑」），优先取更具体的词
                    specific = [
                        h for h in hits
                        if not any(
                            o['norm_kw'] != h['norm_kw'] and h['norm_kw'] in o['norm_kw']
                            for o in hits
                        )
                    ]
                    if len(specific) == 1:
                        winner = specific[0]
                        superseded = '、'.join(
                            h['rule'] for h in hits if h is not winner
                        )
                        return MatchResult(
                            raw_text=raw,
                            normalized=norm,
                            status='matched',
                            category=winner['category'],
                            source='keyword',
                            matched_rule=f'关键词:{winner["rule"]}（优先于「{superseded}」）',
                            candidates=[{'category': winner['category'], 'rule': winner['rule']}],
                            row_index=row_index,
                        )
                    conflict_hits = specific if len(specific) > 1 else hits
                    clean_cands = [{'category': h['category'], 'rule': h['rule']} for h in conflict_hits]
                    detail = ' / '.join(f"{h['category']}({h['rule']})" for h in clean_cands)
                    return MatchResult(
                        raw_text=raw,
                        normalized=norm,
                        status='conflict',
                        category=None,
                        source=None,
                        matched_rule=f'同级冲突[P{prio}]: {detail}',
                        candidates=clean_cands,
                        row_index=row_index,
                    )

        # 5. 未匹配：附带纯离线模糊推荐
        return MatchResult(
            raw_text=raw,
            normalized=norm,
            status='unmatched',
            category=None,
            source=None,
            matched_rule='无命中规则',
            suggestion=self._suggest_fuzzy(core),
            row_index=row_index,
        )

    def classify_batch(self, items: List[Tuple[Optional[int], str]]) -> Tuple[List[MatchResult], dict]:
        """批量分类并返回 (results, summary_dict)。"""
        results = [self.classify_one(text, row_index=ridx) for ridx, text in items]
        cat_counts = Counter()
        status_counts = Counter()
        for res in results:
            status_counts[res.status] += 1
            if res.status == 'matched' and res.category:
                cat_counts[res.category] += 1

        total = len(results)
        matched = status_counts['matched']
        summary = {
            'total': total,
            'matched': matched,
            'conflict': status_counts['conflict'],
            'unmatched': status_counts['unmatched'],
            'coverage_rate': round(matched / total, 4) if total else 0.0,
            'counts': {c: cat_counts.get(c, 0) for c in self.categories},
        }
        # 若用户自定义词典中存在未列在 categories 里的额外品类，也计入统计
        for c, cnt in cat_counts.items():
            if c not in summary['counts']:
                summary['counts'][c] = cnt
        return results, summary
