---
title: 在线检索服务接口设计方案
subtitle: v1.0 评审稿
author: 平台研发组
org: 基础架构部
date: 2026-12-30
---

# 背景与目标

本方案说明检索网关 `POST /api/v1/search` 的请求协议、混合打分策略与降级机制。更多规范见 [内部接口规范](https://example.com/api-guide)。

> 注意：所有接口均需通过 **Bearer Token** 鉴权，禁止在查询参数中传递 *明文密钥* 或 ~~旧版静态令牌~~。

---

# 接口定义

表: 检索请求参数表

| 字段名 | 类型 | 必填 | 说明 |
| --- | --- | --- | --- |
| `query` | string | 是 | 原始检索文本，长度不超过 2000 字符 |
| `top_k` | integer | 否 | 返回条数，默认 `5`，范围 `[1, 20]` |
| `hybrid` | boolean | 否 | 是否启用向量与词面混合检索 |

## 处理流程

1. 校验请求签名与字段类型
2. 并行计算语义向量与词面匹配度
   - 语义相似度记为 $s_{\text{vec}}$，词面包含度记为 $s_{\text{lex}}$
   - 综合得分按 $S = \alpha s_{\text{vec}} + (1 - \alpha) s_{\text{lex}}$ 融合排序
3. 组装引用来源并返回 JSON 响应

```python
# 综合打分示例
def hybrid_score(s_vec: float, s_lex: float, alpha: float = 0.7) -> float:
    return alpha * s_vec + (1 - alpha) * s_lex
```

$$
S_{\text{vec}} = \frac{\sum_{i=1}^{d} u_i \cdot v_i}{\sqrt{\sum_{i=1}^{d} u_i^2} \cdot \sqrt{\sum_{i=1}^{d} v_i^2}}
$$
