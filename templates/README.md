# 成果物ひな型（テンプレート）一覧

本ディレクトリには、全28工程（`P01`〜`P28`）の出力成果物に対応する**全22種類のMarkdownひな型（`TPL-01`〜`TPL-22`）**を格納している。各テンプレートには文書管理メタデータ、構造化テーブル（記入サンプル行付き）、7分野別の追記ガイド、およびセルフレビューチェックリストが含まれる。

## 工程ID（P01〜P28）⇔ テンプレート対応表

| フェーズ | 工程ID | 工程名 | ひな型ID | ファイルリンク | 受入基準 |
| :--- | :---: | :--- | :---: | :--- | :---: |
| **1. 企画・計画** | `P01` | SW開発計画・ライフサイクル定義（テーラリング） | `TPL-01` | [TPL-01_SW-Development-Plan.md](./01_planning/TPL-01_SW-Development-Plan.md) | [P01](../docs/04_acceptance-criteria.md#p01) |
| **1. 企画・計画** | `P02` | 機能安全計画・SW品質保証計画・独立性定義 | `TPL-02` | [TPL-02_Safety-and-QA-Plan.md](./01_planning/TPL-02_Safety-and-QA-Plan.md) | [P02](../docs/04_acceptance-criteria.md#p02) |
| **1. 企画・計画** | `P03` | SW構成管理・変更管理・問題解決プロセス確立 | `TPL-03` | [TPL-03_Config-and-Change-Mgmt-Plan.md](./01_planning/TPL-03_Config-and-Change-Mgmt-Plan.md) | [P03](../docs/04_acceptance-criteria.md#p03) |
| **1. 企画・計画** | `P04` | 開発・検証ツールの適格性確認 | `TPL-04` | [TPL-04_Tool-Qualification-Package.md](./01_planning/TPL-04_Tool-Qualification-Package.md) | [P04](../docs/04_acceptance-criteria.md#p04) |
| **1. 企画・計画** | `P05` | ハザード分析・リスクアセスメント（HARA / PHA） | `TPL-05` | [TPL-05_Hazard-and-Risk-Analysis.md](./01_planning/TPL-05_Hazard-and-Risk-Analysis.md) | [P05](../docs/04_acceptance-criteria.md#p05) |
| **1. 企画・計画** | `P06` | サイバーセキュリティ脅威分析・リスク評価（TARA） | `TPL-06` | [TPL-06_Cybersecurity-TARA.md](./01_planning/TPL-06_Cybersecurity-TARA.md) | [P06](../docs/04_acceptance-criteria.md#p06) |
| **2. 要件・HSI** | `P07`, `P08` | システム要件配分・安全コンセプト＆HSI仕様定義 | `TPL-07` | [TPL-07_System-SW-Allocation-and-HSI.md](./02_requirements/TPL-07_System-SW-Allocation-and-HSI.md) | [P07](../docs/04_acceptance-criteria.md#p07) / [P08](../docs/04_acceptance-criteria.md#p08) |
| **2. 要件・HSI** | `P09` | 耐環境・EMC・耐放射線・部品制約に伴うSW保護要件定義 | `TPL-08` | [TPL-08_Env-EMC-Radiation-FDIR-Spec.md](./02_requirements/TPL-08_Env-EMC-Radiation-FDIR-Spec.md) | [P09](../docs/04_acceptance-criteria.md#p09) |
| **2. 要件・HSI** | `P10` | SOUP / OSS / COTS・既存再利用SW適格性評価・SBOM | `TPL-09` | [TPL-09_SOUP-OSS-Evaluation-and-SBOM.md](./02_requirements/TPL-09_SOUP-OSS-Evaluation-and-SBOM.md) | [P10](../docs/04_acceptance-criteria.md#p10) |
| **2. 要件・HSI** | `P11` | ソフトウェア要件定義（SRS / HLR・派生要件管理） | `TPL-10` | [TPL-10_SW-Requirements-Spec.md](./02_requirements/TPL-10_SW-Requirements-Spec.md) | [P11](../docs/04_acceptance-criteria.md#p11) |
| **2. 要件・HSI** | `P12`, `P16` | 双方向トレーサビリティマトリクス（RTM）＆検証記録 | `TPL-11` | [TPL-11_Traceability-Matrix.md](./02_requirements/TPL-11_Traceability-Matrix.md) | [P12](../docs/04_acceptance-criteria.md#p12) / [P16](../docs/04_acceptance-criteria.md#p16) |
| **3. アーキ・詳細設計** | `P13` | SWアーキテクチャ設計・パーティショニング設計（SAD） | `TPL-12` | [TPL-12_SW-Architecture-Design.md](./03_design/TPL-12_SW-Architecture-Design.md) | [P13](../docs/04_acceptance-criteria.md#p13) |
| **3. アーキ・詳細設計** | `P14` | SW安全分析・故障モード影響解析（SW-FMEA / FTA / DFA） | `TPL-13` | [TPL-13_SW-Safety-Analysis-FMEA-DFA.md](./03_design/TPL-13_SW-Safety-Analysis-FMEA-DFA.md) | [P14](../docs/04_acceptance-criteria.md#p14) |
| **3. アーキ・詳細設計** | `P15` | ソフトウェア詳細設計（単位設計 / LLR / モデル設計） | `TPL-14` | [TPL-14_SW-Detailed-Design.md](./03_design/TPL-14_SW-Detailed-Design.md) | [P15](../docs/04_acceptance-criteria.md#p15) |
| **4. 実装・単体検証** | `P17`, `P18` | コーディング規約適用・逸脱管理＆静的解析・レビュー報告 | `TPL-15` | [TPL-15_Coding-Standard-and-Static-Analysis.md](./04_implementation_unit_test/TPL-15_Coding-Standard-and-Static-Analysis.md) | [P17](../docs/04_acceptance-criteria.md#p17) / [P18](../docs/04_acceptance-criteria.md#p18) |
| **4. 実装・単体検証** | `P19` | SW単体検証仕様・結果＆構造カバレッジ解析報告書 | `TPL-16` | [TPL-16_SW-Unit-Test-and-Coverage.md](./04_implementation_unit_test/TPL-16_SW-Unit-Test-and-Coverage.md) | [P19](../docs/04_acceptance-criteria.md#p19) |
| **5. 統合・適格性試験** | `P20`, `P21` | SW統合テスト・SW適格性確認テスト仕様・結果報告書 | `TPL-17` | [TPL-17_SW-Integration-and-Qual-Test.md](./05_integration_qualification/TPL-17_SW-Integration-and-Qual-Test.md) | [P20](../docs/04_acceptance-criteria.md#p20) / [P21](../docs/04_acceptance-criteria.md#p21) |
| **5. 統合・適格性試験** | `P22` | セキュリティ検証（ファジング・脆弱性・侵入試験）報告書 | `TPL-18` | [TPL-18_Security-Verification-Report.md](./05_integration_qualification/TPL-18_Security-Verification-Report.md) | [P22](../docs/04_acceptance-criteria.md#p22) |
| **5. 統合・適格性試験** | `P23`, `P24` | HW/SW統合・WCET・Fault Injection・環境/EMC/放射線SW稼働試験報告 | `TPL-19` | [TPL-19_HWSW-FaultInjection-Env-Test.md](./05_integration_qualification/TPL-19_HWSW-FaultInjection-Env-Test.md) | [P23](../docs/04_acceptance-criteria.md#p23) / [P24](../docs/04_acceptance-criteria.md#p24) |
| **6. 妥当性確認・運用** | `P25`, `P26` | 妥当性確認・残留リスク評価＆セーフティケース（SAS） | `TPL-20` | [TPL-20_Safety-Case-and-SAS.md](./06_validation_release/TPL-20_Safety-Case-and-SAS.md) | [P25](../docs/04_acceptance-criteria.md#p25) / [P26](../docs/04_acceptance-criteria.md#p26) |
| **6. 妥当性確認・運用** | `P27` | 機能安全監査・独立安全性評価（ISA / SOI監査）・是正記録 | `TPL-21` | [TPL-21_Independent-Audit-Record.md](./06_validation_release/TPL-21_Independent-Audit-Record.md) | [P27](../docs/04_acceptance-criteria.md#p27) |
| **6. 妥当性確認・運用** | `P28` | SWリリース承認書（SVD/SCN）＆市販後監視・長期保守手順書 | `TPL-22` | [TPL-22_SW-Release-and-PostMarket-Ops.md](./06_validation_release/TPL-22_SW-Release-and-PostMarket-Ops.md) | [P28](../docs/04_acceptance-criteria.md#p28) |
