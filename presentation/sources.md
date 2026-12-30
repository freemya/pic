# 研究参考与设计依据

本套图文为原创归纳与重新绘制，未直接复制第三方图表或页面。架构取舍、流程表达与治理要点参考以下公开资料：

1. Microsoft Learn, [AI Agent Orchestration Patterns](https://learn.microsoft.com/en-us/azure/architecture/ai-ml/guide/ai-agent-design-patterns/)：多智能体编排、安全通信、最小权限、身份传递与审计。
2. Microsoft Learn, [Develop an Agentic RAG Solution](https://learn.microsoft.com/en-us/azure/architecture/ai-ml/guide/rag/rag-agentic)：将检索作为工具、动态检索、结果评估与迭代推理。
3. Google Cloud, [Choose a design pattern for your agentic AI system](https://cloud.google.com/architecture/choose-design-pattern-agentic-ai-system)：协调器、并行与多智能体模式及适用边界。
4. AWS Architecture Blog, [Inside an enterprise AI agent: A governed, observable loop architecture](https://aws.amazon.com/blogs/architecture/inside-an-enterprise-ai-agent-a-governed-observable-loop-architecture/)：步骤级追踪、延迟、Token、工具状态与运行观测。
5. AWS Machine Learning Blog, [AgentOps: Operationalize agentic AI at scale](https://aws.amazon.com/blogs/machine-learning/agentops-operationalize-agentic-ai-at-scale-with-amazon-bedrock-agentcore/)：治理安全、构建运维、评估与可观测性。
6. Google Cloud, [Core concepts of AI agents](https://cloud.google.com/resources/core-concepts-ai-agents)：编排、ReAct 与多步骤任务执行。\n7. NIST, [AI Risk Management Framework: Generative AI Profile (AI 600-1)](https://www.nist.gov/publications/artificial-intelligence-risk-management-framework-generative-artificial-intelligence)：治理、部署前测试、内容溯源、事件披露与持续监测。

## 使用说明

- 以上资料用于概念研究与设计校验；图中文字、结构与视觉均为本项目原创重组。
- 这是参考架构，不代表仓库中已部署对应云服务或已实现全部能力。
- 具体实现需结合身份源、数据分类、业务风险等级、SLA 与合规要求评审。
