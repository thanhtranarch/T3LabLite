# -*- coding: utf-8 -*-
"""T3Lab Tool Hub client — the team catalog of tools, scripts and recipes.

Server: t3lab.space (repo t3lab-space, lib/toolhub/; data in Cloudflare D1),
reached only through /rest/v1/rpc/toolhub_*. Modules:

  config    server URL, local folder
  auth      sign-in with a code from the owner, refresh, session stored with DPAPI
  client    ToolHubClient.rpc() over the shared HTTP helper
  catalog   local cache of the catalog (delta sync by updated_at)
  search    offline BM25 search over the cache; online RPC when signed in
  events    uploads audit-log summaries (no args, no code, no file names)
  recipes   recipe format, renderer and runner (Phase 3)

Runs under CPython 3 and IronPython 2.7; no dependency beyond the stdlib.
"""
