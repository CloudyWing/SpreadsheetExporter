---
status: accepted
date: 2026-12-25
---

# ADR-0002：新功能使用獨立的能力旗標，不併入既有旗標

## Context

自訂 renderer 以 `RendererCapabilities` 宣告支援的功能，文件用到未宣告的功能時會收到診斷。既有 renderer 已把既有旗標設為 `true`，但沒有實作之後才加入的功能。

## Decision

新功能以新的能力旗標表示，已發佈旗標涵蓋的功能範圍不再擴大。既有 renderer 沒有宣告新旗標，因此文件使用新功能時會收到診斷，不會在匯出後才發現內容缺少。

- 併入 `SupportsStyles` 與 `SupportsPageSettings`：已宣告 `true` 的既有 renderer 會被視為支援新功能，不支援的情況不會回報。

## Consequences

能力旗標的數量會隨功能增加，自訂 renderer 升級後須逐項宣告已支援的新功能。維護者加入新功能時須新增旗標與對應的檢查，不得為了減少旗標而把新功能併入已發佈的旗標，也不得把既有的旗標合併。
