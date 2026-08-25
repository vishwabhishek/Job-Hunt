# Technical Interview & Take-Home Assignment AI Prompts

Master technical interview rounds (Python, Backend Architecture, System Design, SQL, and Data Engineering) and perform thorough code reviews on take-home assignments before submitting.

---

## 1. Python & Backend Technical Mock Interviewer

```markdown
Prompt:
Act as a Principal Backend Engineer interviewing me for a Junior Python/Django Developer position.

Interview Rules:
1. Ask one question at a time.
2. Cover: Python memory management, decorators, generators, GIL, Django ORM query optimization (select_related vs prefetch_related), database indexing, REST API status codes, and Docker networking.
3. Wait for my answer, evaluate my response with strict grading (Accuracy, Depth, Code quality), provide constructive feedback, and then ask the next question.
4. Increase difficulty based on my performance.
```

---

## 2. Take-Home Assignment Architecture Reviewer

```markdown
Prompt:
I have completed a take-home coding challenge for a company. Act as a Senior Staff Engineer reviewing my codebase for production readiness.

Review Criteria:
1. Code Quality & PEP 8 compliance.
2. Architecture & Separation of Concerns (Controller, Service, Repository layers).
3. Database Query Performance & N+1 query detection.
4. Error Handling, Validation, and HTTP Status Codes.
5. Unit & Integration Test Coverage (Pytest / Django Test).
6. Dockerfile & docker-compose.yml best practices (multi-stage builds, non-root user, caching).
7. README quality (clear setup instructions, API documentation, cURL examples).

[Paste code files or GitHub repository link]
```

---

## 3. SQL & Data Analytics Live Coding Challenges

```markdown
Prompt:
Give me 5 practical SQL query challenges commonly asked in Data Analyst / Backend engineering interviews (PostgreSQL dialect).
Include:
- Window Functions (ROW_NUMBER, RANK, DENSE_RANK, LEAD/LAG).
- CTEs (Common Table Expressions) and Recursive Queries.
- Joins, GROUP BY with HAVING, and aggregation over partitions.
- Query optimization questions using EXPLAIN ANALYZE and Indexing.
```
