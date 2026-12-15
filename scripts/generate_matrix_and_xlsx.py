#!/usr/bin/env python3
"""組み込みソフトウェア開発プロセス星取表・関連資料一括生成スクリプト。

28工程のマスターデータ、7分野規格概要、安全度水準比較、受入基準サマリを定義し、
以下をSingle Source of Truthとして生成する:
  - docs/02_process-matrix.md
  - spreadsheets/embedded_sw_process_matrix.csv (UTF-8 BOM付)
  - spreadsheets/embedded_sw_process_matrix.xlsx (OOXML 4シート構成)
"""

from __future__ import annotations

import csv
import datetime
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

ROOT_DIR = Path(__file__).resolve().parent.parent
DOCS_DIR = ROOT_DIR / "docs"
SPREADSHEETS_DIR = ROOT_DIR / "spreadsheets"

TEMPLATE_PATHS: dict[str, str] = {
    "TPL-01": "templates/01_planning/TPL-01_SW-Development-Plan.md",
    "TPL-02": "templates/01_planning/TPL-02_Safety-and-QA-Plan.md",
    "TPL-03": "templates/01_planning/TPL-03_Config-and-Change-Mgmt-Plan.md",
    "TPL-04": "templates/01_planning/TPL-04_Tool-Qualification-Package.md",
    "TPL-05": "templates/01_planning/TPL-05_Hazard-and-Risk-Analysis.md",
    "TPL-06": "templates/01_planning/TPL-06_Cybersecurity-TARA.md",
    "TPL-07": "templates/02_requirements/TPL-07_System-SW-Allocation-and-HSI.md",
    "TPL-08": "templates/02_requirements/TPL-08_Env-EMC-Radiation-FDIR-Spec.md",
    "TPL-09": "templates/02_requirements/TPL-09_SOUP-OSS-Evaluation-and-SBOM.md",
    "TPL-10": "templates/02_requirements/TPL-10_SW-Requirements-Spec.md",
    "TPL-11": "templates/02_requirements/TPL-11_Traceability-Matrix.md",
    "TPL-12": "templates/03_design/TPL-12_SW-Architecture-Design.md",
    "TPL-13": "templates/03_design/TPL-13_SW-Safety-Analysis-FMEA-DFA.md",
    "TPL-14": "templates/03_design/TPL-14_SW-Detailed-Design.md",
    "TPL-15": "templates/04_implementation_unit_test/TPL-15_Coding-Standard-and-Static-Analysis.md",
    "TPL-16": "templates/04_implementation_unit_test/TPL-16_SW-Unit-Test-and-Coverage.md",
    "TPL-17": "templates/05_integration_qualification/TPL-17_SW-Integration-and-Qual-Test.md",
    "TPL-18": "templates/05_integration_qualification/TPL-18_Security-Verification-Report.md",
    "TPL-19": "templates/05_integration_qualification/TPL-19_HWSW-FaultInjection-Env-Test.md",
    "TPL-20": "templates/06_validation_release/TPL-20_Safety-Case-and-SAS.md",
    "TPL-21": "templates/06_validation_release/TPL-21_Independent-Audit-Record.md",
    "TPL-22": "templates/06_validation_release/TPL-22_SW-Release-and-PostMarket-Ops.md",
}

PROCESS_HEADERS: list[str] = [
    "対応順序",
    "工程ID",
    "フェーズ",
    "工程名",
    "HW・環境連携",
    "内容",
    "実施者",
    "レビュー・承認者",
    "独立性要求",
    "入力",
    "成果物（出力）",
    "一般組込（QM/非安全）",
    "車載（ISO26262/ASPICE/AUTOSAR/AEC-Q）",
    "防衛（MIL-810/461/38535+MIL-498/882E）",
    "宇宙（ECSS/NASA/JAXA/Class V）",
    "航空（DO-178C/254/160）",
    "鉄道（EN50126/50128/50129）",
    "医療（IEC62304/ISO14971/IEC60601）",
    "産業機器（IEC61508/IEC62443）",
    "主要規格条項・テーラリング勘所 / ひな型・受入基準リンク",
]

# 各工程マスターデータ（28工程）
# flags順: [一般組込, 車載, 防衛, 宇宙, 航空, 鉄道, 医療, 産業機器]
PROCESSES: list[dict[str, Any]] = [
    {
        "order": "01",
        "id": "P01",
        "phase": "1. 企画・計画",
        "name": "SW開発計画・ライフサイクル定義（テーラリング）",
        "hw_link": "-",
        "content": "適用規格と目標安全度（ASIL/DAL/SIL/Class/Cat）の確定、Vモデル開発工程・マイルストーン定義、規格要求に対するテーラリング（適用除外とその正当性根拠）の策定。",
        "actor": "SWプロジェクトマネージャ(SW-PM) / リードSWアーキテクト",
        "reviewer": "機能安全管理者(FSM) / SW品質保証(SQA) / 認証担当(DER等) / 事業責任者",
        "independence": "計画承認は開発ライン外の品質・安全責任者を含むこと（航空DAL A-Bでは当局/DER合意必須）",
        "inputs": "顧客要求仕様、システム開発計画、適用法規・認証要件一覧",
        "outputs": "SW開発計画書（SDP / PSAC）",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.5, ASPICE MAN.3 / MIL-STD-498 SDP / ECSS-E-ST-40C / DO-178C PSAC(Sec.11.1) / EN 50128 Cl.5 / IEC 62304 Cl.5.1 / IEC 61508-3 Cl.6, 62443-4-1 SM",
        "template": "TPL-01",
        "entry": "顧客契約/システム開発計画の承認、適用法規・規格・目標安全度候補の提示",
        "exit": "全ライフサイクル工程・ロール・マイルストーン・テーラリング根拠が文書化され、SQA/FSMの承認署名を取得",
    },
    {
        "order": "02",
        "id": "P02",
        "phase": "1. 企画・計画",
        "name": "機能安全計画・SW品質保証計画・独立性定義",
        "hw_link": "-",
        "content": "安全・品質管理体制の構築、開発者・検証者・妥当性確認者・独立評価者(ISA)の組織的独立性定義、段階的プロセス監査（SOI-1〜4等）およびエスカレーション手順の定義。",
        "actor": "機能安全管理者(FSM) / SW品質保証担当(SQA)",
        "reviewer": "品質保証部門長 / 独立安全性評価者(ISA)",
        "independence": "SQAおよびFSMはプロジェクト納期圧力から独立した権限・レポーティングラインを持つこと（特に鉄道SIL3-4、航空、車載ASIL C-D）",
        "inputs": "SW開発計画書、組織標準QMS（ISO 9001 / IATF 16949 / EN 9100 / ISO 13485）",
        "outputs": "機能安全計画書 / SW品質保証計画書（Safety Plan / SQAP）",
        "flags": ["△", "◎", "〇", "◎", "◎", "◎", "〇", "◎"],
        "standards": "ISO 26262-2 Cl.6, ASPICE SUP.1 / ECSS-Q-ST-80C SPAP / DO-178C SQAP(Sec.11.2) / EN 50128 Cl.5.1・5.3(組織独立図) / IEC 62304+ISO 13485 / IEC 61508-1 Cl.6",
        "template": "TPL-02",
        "entry": "SDP/PSACドラフトおよび対象システムの想定安全度ランク確定",
        "exit": "組織独立性マトリクス（開発/検証/承認/ISAの分離）、監査計画、不適合エスカレーション経路が確定・承認済み",
    },
    {
        "order": "03",
        "id": "P03",
        "phase": "1. 企画・計画",
        "name": "SW構成管理・変更管理・問題解決プロセス確立",
        "hw_link": "-",
        "content": "リポジトリ構造・ブランチ戦略・ビルド再現性環境（コンパイラ/フラグ固定）の定義、ベースライン設定基準、変更要求(CR)時の安全・セキュリティ影響分析フロー、不具合/問題報告(PR)管理手順の確立。",
        "actor": "SW構成管理担当(SCM) / SW-PM",
        "reviewer": "SQA / FSM / 変更管理委員会(CCB)",
        "independence": "ベースライン確定および問題クローズ判定にはSQA/CCBの監査・承認を必須とする",
        "inputs": "SW開発計画書、組織構成管理標準",
        "outputs": "SW構成管理計画書・変更/問題解決手順書（SCMP）",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-8 Cl.7・8, ASPICE SUP.8・9・10 / MIL-HDBK-61 / ECSS-M-ST-40C / DO-178C SCMP(Sec.7・11.4, CC1/CC2区分) / EN 50128 Cl.6.5 / IEC 62304 Cl.8・9 / IEC 61508-3, 62443-4-1",
        "template": "TPL-03",
        "entry": "開発環境・ツールチェーン構成案およびリポジトリ基盤の準備",
        "exit": "CI/ビルド再現性（ハッシュ一致）手順、CC1/CC2管理区分、CR影響分析・PRライフサイクルが構築・承認済み",
    },
    {
        "order": "04",
        "id": "P04",
        "phase": "1. 企画・計画",
        "name": "開発・検証ツールの適格性確認（Tool Qualification）",
        "hw_link": "-",
        "content": "コンパイラ、コード生成器、静的解析、テスト/カバレッジ計測ツールの全洗い出し、誤動作時の潜在影響と検出可能性の評価（TCL/TQL/TI判定）、高リスクツールに対するツール検証テストおよび適格性確認パッケージの作成。",
        "actor": "ツール管理者 / SW検証リード / 開発環境エンジニア",
        "reviewer": "FSM / SQA / 認証審査員(DER/ISA)",
        "independence": "コード生成ツールや高TQL検証ツールの適格性テストはツール設定者以外がレビュー・承認すること",
        "inputs": "使用ツール一覧・バージョン情報、ツールベンダ適格性キット(QSK)、エラッタリスト",
        "outputs": "ツール適格性確認計画書・報告書（TQP / TQR）",
        "flags": ["-", "◎", "△", "◎", "◎", "◎", "△", "◎"],
        "standards": "ISO 26262-8 Cl.11(TCL1〜3) / ECSS-Q-ST-80C Cl.6.2.4 / DO-178C Sec.12.2 & DO-330(TQL-1〜5) / EN 50128 Cl.6.7(T1〜T3) / ISO 13485 CSV(医療△) / IEC 61508-3 Cl.7.4.4(T1〜T3)",
        "template": "TPL-04",
        "entry": "使用全ツールの名称・Exact Version・オプション確定および対象安全度確定",
        "exit": "全ツールのTCL/TQL/T1-T3分類完了、高リスクツールのTQP/TQR合格、既知ツールエラッタ回避策確定",
    },
    {
        "order": "05",
        "id": "P05",
        "phase": "1. 企画・計画",
        "name": "ハザード分析・リスクアセスメント（HARA / PHA）",
        "hw_link": "HSI",
        "content": "システムの使用環境・運用モードにおけるハザード特定、過酷度・発生頻度・制御可能性の評価、安全目標（Safety Goal）および要求安全度水準（ASIL / DAL / SIL / SW安全性クラス / Criticality）の決定。",
        "actor": "システム安全エンジニア / システムアーキテクト / リスクマネジメント担当",
        "reviewer": "FSM / 医療安全責任者 / 顧客・認証機関",
        "independence": "開発担当者単独でのリスク過小評価を防ぐため、安全専門職・ドメイン専門家を含む合議審査必須",
        "inputs": "アイテム定義書 / 運用構想書(ConOps)、システム境界・環境条件、過去市場不具合知見",
        "outputs": "ハザード分析・リスク評価書（HARA / Risk Management File）",
        "flags": ["-", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-3 Cl.6(ASIL A〜D) / MIL-STD-882E / ECSS-Q-ST-30C・40C(Cat A〜D) / ARP4761 FHA・PSSA(DAL A〜E) / EN 50126(SIL 0〜4) / ISO 14971 & IEC 62304 Cl.4.3(Class A〜C) / IEC 61508-1 Cl.7.4",
        "template": "TPL-05",
        "entry": "アイテム定義（機能・境界・運用環境・想定誤使用）の承認",
        "exit": "全運用モードのハザード網羅、安全目標(SG)と安全度ランク確定、安全専門家によるレビュー承認完了",
    },
    {
        "order": "06",
        "id": "P06",
        "phase": "1. 企画・計画",
        "name": "サイバーセキュリティ脅威分析・リスク評価（TARA）",
        "hw_link": "HSI",
        "content": "保護資産（鍵、ファームウェア、制御コマンド、秘匿データ、患者データ）の特定、攻撃面と脅威シナリオ分析（STRIDE等）、目標セキュリティレベル（SL / CAL）の設定、および安全機能との競合調整（Safety & Security Co-engineering：例・不正検知時でも急制動暴発させず安全側へ遷移）。",
        "actor": "製品セキュリティエンジニア(PSIRT連携) / システムアーキテクト",
        "reviewer": "セキュリティ責任者(CSO/PSIRT) / FSM",
        "independence": "機能安全担当(FSM)とセキュリティ担当の双方承認により安全・セキュリティ背反なきことを確認",
        "inputs": "システム構成図、外部通信/デバッグI/F一覧、HARA結果",
        "outputs": "脅威分析・リスク評価書（TARA / セキュリティ計画書）",
        "flags": ["△", "◎", "◎", "〇", "◎", "〇", "◎", "◎"],
        "standards": "IEC 62443-4-1 SR・4-2(SL1〜4) / ISO/SAE 21434(車載連携) / 防衛耐タンパ・暗号ゼロ化・RMF / DO-326A(航空) / TS 50701(鉄道) / IEC 81001-5-1・FDA市販前ガイダンス(医療)",
        "template": "TPL-06",
        "entry": "外部接続I/F（有線/無線/デバッグ/保守ポート）および保護資産一覧の確定",
        "exit": "攻撃経路とリスク値算出完了、セキュリティ要件と安全目標の非背反確認、PSIRTおよびFSM承認済み",
    },
    {
        "order": "07",
        "id": "P07",
        "phase": "2. 要件・HSI",
        "name": "システム要件配分・安全/セキュリティコンセプト定義",
        "hw_link": "HSI",
        "content": "システム機能要件・技術安全要件(TSR)・セキュリティ対策をHW要素とSW要素へ配分。故障検知時間(FDTI)・故障許容時間間隔(FTTI)、安全状態（フェイルセーフ停止 vs フェイルオペレーショナル縮退運転）、冗長構成（1oo2, 2oo3, 主系+監視マイコン等）の策定。",
        "actor": "システムアーキテクト / 安全エンジニア / SWアーキテクト",
        "reviewer": "システム設計責任者 / FSM / HWリード",
        "independence": "別担当または上位アーキテクトによる配分整合性レビュー必須",
        "inputs": "システム要求仕様書、HARA、TARA",
        "outputs": "システム-SW要件配分仕様書 / 技術安全コンセプト",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-4 Cl.6・7, ASPICE SYS.2・3 / MIL-STD-498 SSS・SSDD / ECSS-E-ST-10C・40C / ARP4754A / EN 50126・50129 / IEC 60601-1 Cl.14(PEMS)・ISO 14971 / IEC 61508-2・3",
        "template": "TPL-07",
        "entry": "HARA(P05)・TARA(P06)およびシステム機能要件ベースラインの確定",
        "exit": "HW/SW配分先が明確で、FDTI+反応時間<FTTIの定量配分および安全状態定義が完了・承認済み",
    },
    {
        "order": "08",
        "id": "P08",
        "phase": "2. 要件・HSI",
        "name": "ハードウェア-ソフトウェア・インタフェース（HSI）仕様定義",
        "hw_link": "HSI",
        "content": "【HW連携要所①】プロセッサ/ASIC/FPGAのメモリマップ、レジスタ定義（ビット幅・初期値・R/W属性）、割り込み優先度と応答時間制約、A/D・PWM・通信ペリフェラル特性、HW安全機構（外付け/内蔵WDT、Lockstep CPU、RAM/Flash ECC、BIST、電圧監視）のSW制御手順と診断周期、電源起動・瞬断退避・シャットダウンシーケンス、マイコンエラッタ回避制約をHW/SW合同で確定。",
        "actor": "HW設計リード ＋ SWアーキテクト（共同作成）",
        "reviewer": "システムアーキテクト / FSM / SQA",
        "independence": "HWチームとSWチームの双方署名による合意ベースライン化必須",
        "inputs": "回路図、マイコン/FPGAデータシート・セーフティマニュアル・エラッタシート、技術安全コンセプト",
        "outputs": "HW-SWインタフェース仕様書（HSI Specification）",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-4 Cl.7 & Part 6 Annex B / MIL-PRF-38535 IC制約連携 / ECSS-E-ST-40C ICD / DO-178C Sec.2.2 & DO-254連携 / EN 50128・50129 / IEC 60601-1 PEMS / IEC 61508-2・3",
        "template": "TPL-07",
        "entry": "マイコン/FPGA選定完了、回路設計ドラフト、セーフティマニュアル・エラッタ入手",
        "exit": "全ピン/レジスタ/割込/HW安全機構/電源シーケンスが曖昧さなく確定し、HWリードとSWアーキテクト双方が署名承認",
    },
    {
        "order": "09",
        "id": "P09",
        "phase": "2. 要件・HSI",
        "name": "耐環境・EMC・耐放射線・部品制約に伴うSW保護要件定義",
        "hw_link": "ENV",
        "content": "【HW規格→SW波及要所②】過酷環境・EMC・放射線・長期供給規格から派生するSW保護・FDIR要件を定義：（1）温度/振動/瞬断(AEC-Q, MIL-810, DO-160)：瞬断耐性ウォームスタート、NVM二重化/ジャーナリング、衝撃デバウンス、高温ディレーティング；（2）EMI/EMC/HIRF(MIL-461, DO-160, 60601-1-2)：レジスタ周期リフレッシュ、E2E保護(CRC/Alive)、トラップ充填；（3）放射線(ECSS, Class V)：EDAC+メモリスクラビング、TMR多数決、SEL復帰、デュアルバンク軌道上書換；（4）部品枯渇(MIL-38535等)：DMSMS移植用HAL分離・試験BIT。",
        "actor": "SWアーキテクト / 信頼性・環境試験エンジニア / 安全エンジニア",
        "reviewer": "HW設計リード / EMC・環境試験責任者 / FSM",
        "independence": "HW環境・EMC専門家のレビュー参加を必須とする",
        "inputs": "環境・EMC・放射線試験条件（AEC-Q, MIL-810/461, DO-160, ECSS, 60601-1-2）、部品選定表（MIL-38535等）、HSI仕様書",
        "outputs": "耐環境・フォールトマネジメント（FDIR）SW保護要件仕様書",
        "flags": ["△", "◎", "◎", "◎", "◎", "〇", "◎", "〇"],
        "standards": "AEC-Q100/200・ISO 16750 / MIL-STD-810・461・MIL-PRF-38535 / ECSS-E-ST-10-12C(放射線)・Class V / DO-160(Sec.16/20/22) / IEC 60601-1-2(基本性能) / IEC 61000-4系",
        "template": "TPL-08",
        "entry": "製品の環境/EMC/放射線プロファイル確定および使用IC部品グレード（AEC-Q/Class V等）確定",
        "exit": "全ストレス要因に対するSW検知・回避・復旧周期（スクラビング周期・デバウンス時間等）が定量定義されHW/EMC専門家承認済み",
    },
    {
        "order": "10",
        "id": "P10",
        "phase": "2. 要件・HSI",
        "name": "SOUP / OSS / COTS・既存再利用SWの適格性評価・SBOM管理",
        "hw_link": "-",
        "content": "RTOS、AUTOSAR BSW/MCAL、通信/暗号ライブラリ、OSS、過去資産流用SWの特定、SBOM作成、要求機能・安全度への適合証明、既知の異常リスト（Anomaly/Errata）およびCVE脆弱性の影響評価、安全ラッパー/パーティション隔離方針とライセンス適合の確認。",
        "actor": "SWアーキテクト / セキュリティ担当 / 法務・知財連携",
        "reviewer": "FSM / SQA / PSIRT担当",
        "independence": "流用元開発者以外の検証者またはFSMが適格性エビデンスを審査すること",
        "inputs": "サードパーティSW候補一覧、リリースノート・既知不具合一覧、セーフティマニュアル、CVEデータベース",
        "outputs": "SOUP/再利用SW適格性評価リスト・SBOM管理台帳",
        "flags": ["△", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "IEC 62304 Cl.5.3.3・8.1.2(SOUP) / ISO 26262-8 Cl.12 / DO-178C Sec.12.1・12.3(COTS) / ECSS-E-ST-40C(Reuse) / EN 50128 Cl.6.5.4.13・7.3.4.7 / IEC 61508-3, 62443-4-1 SI",
        "template": "TPL-09",
        "entry": "使用予定のRTOS・ミドルウェア・OSS・流用コードの名称とExact Version特定",
        "exit": "全SOUPのSBOM登録、既知不具合/CVEの影響評価と安全緩和策確定、ライセンス適合確認、FSM/PSIRT承認完了",
    },
    {
        "order": "11",
        "id": "P11",
        "phase": "2. 要件・HSI",
        "name": "ソフトウェア要件定義（SRS / HLR・派生要件管理）",
        "hw_link": "-",
        "content": "機能要件・安全要件・セキュリティ要件・HSI/耐環境FDIR要件を統合し、一意・検証可能・無矛盾なSW要件（HLR）として記述。周期/応答タイミング、CPU負荷率・ROM/RAM/スタック使用量の上限マージンを明文化。派生要件（Derived Requirements）を識別し上位安全分析へ逆フィードバックする。",
        "actor": "SW要件エンジニア / SWアーキテクト",
        "reviewer": "システムアーキテクト / SW検証リード / FSM / SQA",
        "independence": "テスト可能性を担保するため、SW検証担当者による独立レビュー参加必須",
        "inputs": "システム-SW配分仕様書、HSI仕様書、耐環境/FDIR要件書、SOUP評価台帳",
        "outputs": "ソフトウェア要求仕様書（SRS / HLR仕様書）",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.6, ASPICE SWE.1 / MIL-STD-498 SRS / ECSS-E-ST-40C RB・TS / DO-178C Sec.5.1・5.1.1(HLR & Derived Req) / EN 50128 Cl.7.2 / IEC 62304 Cl.5.2 / IEC 61508-3 Cl.7.2",
        "template": "TPL-10",
        "entry": "システム-SW配分(P07)・HSI(P08)・FDIR要件(P09)・SOUP方針(P10)のベースライン化",
        "exit": "全要件に一意ID・安全度・定量的合否基準が付与され、曖昧語ゼロ・派生要件の安全評価完了",
    },
    {
        "order": "12",
        "id": "P12",
        "phase": "2. 要件・HSI",
        "name": "SW要件レビュー・上位双方向トレーサビリティ確立",
        "hw_link": "-",
        "content": "「安全目標/リスク管理策/システム要件/HSI ⇔ SW要件(HLR)」の双方向トレーサビリティマトリクス（RTM）を構築し、漏れ（未割当の上位要件）および孤児要件（根拠なきSW要件）がゼロであることを検証する。",
        "actor": "SW検証エンジニア / SW要件エンジニア",
        "reviewer": "SQA / FSM / 独立検証者(IV&V)",
        "independence": "高安全度（ASIL C-D, DAL A-B, SIL 3-4, Cat A-B）では要件作成者から独立した検証者が実施",
        "inputs": "システム要求仕様書、HARA/TARA、HSI仕様書、SRS",
        "outputs": "双方向トレーサビリティマトリクス（RTM）＆要件検証記録",
        "flags": ["△", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.6.4.5, ASPICE SWE.1.BP6 / DO-178C Sec.6.3.1(Table A-3) / ECSS-Q-ST-80C / EN 50128 Cl.7.2.4.7 / IEC 62304 Cl.5.2.6・ISO 14971 / IEC 61508-3 Cl.7.2.2",
        "template": "TPL-11",
        "entry": "SRS(P11)レビュー版作成完了および上位要求ID一覧の確定",
        "exit": "上位要件カバー率100%・孤児要件0件（派生要件は安全評価タグ付）、全要件レビュー指摘クローズ",
    },
    {
        "order": "13",
        "id": "P13",
        "phase": "3. アーキ・詳細設計",
        "name": "SWアーキテクチャ設計・パーティショニング設計",
        "hw_link": "HSI",
        "content": "階層構造・コンポーネント分割（AUTOSAR SW-C等）、静的I/F定義、動的設計（タスク周期・優先度・状態遷移・排他制御・デッドロック/優先度逆転防止）、異なる安全度SW共存時の干渉防止（FFI：MPU空間分離、WDT時間分離、ARINC 653等）、および特権分離・信頼境界の多層防御設計を実施。",
        "actor": "SWアーキテクト",
        "reviewer": "システムアーキテクト / セキュリティ担当 / FSM / SQA",
        "independence": "異なる安全度を混載する場合は、パーティショニング機構自体の安全度を最高ランクに合わせ独立審査必須",
        "inputs": "SRS、HSI仕様書、SOUP評価台帳",
        "outputs": "SWアーキテクチャ設計書（SAD）",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.7 & Annex D(FFI), AUTOSAR, ASPICE SWE.2 / ECSS-E-ST-40C DDF / DO-178C Sec.5.2.1(ARINC 653) / EN 50128 Cl.7.3 / IEC 62304 Cl.5.3(Segregation) / IEC 61508-3 Cl.7.4.3, 62443-4-1 SD",
        "template": "TPL-12",
        "entry": "SRSおよび上位RTMのベースライン承認完了",
        "exit": "静的/動的設計、スケジュール解析、CPU/メモリバジェット配分、FFI隔離根拠が確定し、設計審査承認済み",
    },
    {
        "order": "14",
        "id": "P14",
        "phase": "3. アーキ・詳細設計",
        "name": "SW安全分析・故障モード影響解析（SW-FMEA / FTA / DFA）",
        "hw_link": "HSI",
        "content": "SWコンポーネントの故障モード（演算誤り、遅延/停止、メモリ破壊、誤順序、通信途絶）に対するSW-FMEA/FMECAおよびSW-FTAを実施。さらに冗長系や安全機構が単一SWバグ・共通ライブラリ・共有資源で共倒れしないか従属故障分析（DFA/CCF）を行い、派生安全要件を反映。",
        "actor": "SW安全エンジニア / SWアーキテクト",
        "reviewer": "FSM / システム安全エンジニア / ISA",
        "independence": "アーキテクチャ作成者単独ではなく安全エンジニア主導または独立レビュー必須",
        "inputs": "SAD、SRS、HSI仕様書、HARA",
        "outputs": "SW安全分析報告書（SW-FMEA / FTA / DFAレポート）",
        "flags": ["-", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.7.4.13・14 & Part 9 Cl.7(DFA) / MIL-STD-882E Task 204 / ECSS-Q-ST-30-02C・80C(SW-FMECA) / ARP4761 SSA・CCA / EN 50128 Cl.7.3.4.5 / IEC 62304 Cl.7.1 / IEC 61508-3 Annex B",
        "template": "TPL-13",
        "entry": "SAD(P13)のコンポーネント構成・データフロー・FFI設計確定",
        "exit": "全安全関連コンポーネントの故障モードとDFA検証完了、摘出された対策要件をSRS/SADへ100%反映",
    },
    {
        "order": "15",
        "id": "P15",
        "phase": "3. アーキ・詳細設計",
        "name": "ソフトウェア詳細設計（単位設計 / LLR / モデル設計）",
        "hw_link": "-",
        "content": "各SWユニット（関数・クラス・Simulink/SCADEモデル）の内部アルゴリズム、制御フロー・状態遷移、引数の型・有効範囲・単位・オーバーフロー防止策、異常入力時の防御動作を、追加解釈なしで実装および単体テスト設計が可能な粒度（LLR相当）で定義する。",
        "actor": "SW詳細設計者 / モデル開発エンジニア",
        "reviewer": "SWアーキテクト / SW単体テスト担当 / SQA",
        "independence": "高安全度ランクでは設計者以外のエンジニア・検証者によるピアレビュー/独立検証必須",
        "inputs": "SAD、SRS、SW安全分析報告書、コーディング/モデリング規約",
        "outputs": "SW詳細設計書（SDD / LLR仕様書 / 設計モデル）",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.8, ASPICE SWE.3 / MIL-STD-498 SDD / ECSS-E-ST-40C / DO-178C Sec.5.2.2(LLR) & DO-331 / EN 50128 Cl.7.4 / IEC 62304 Cl.5.4(Class C必須) / IEC 61508-3 Cl.7.4.5",
        "template": "TPL-14",
        "entry": "SAD(P13)承認およびSW安全分析(P14)の反映完了",
        "exit": "全ユニットのI/F・状態遷移・境界値・エラー処理・資源制約がLLRレベルで記述され、テスト設計可能状態",
    },
    {
        "order": "16",
        "id": "P16",
        "phase": "3. アーキ・詳細設計",
        "name": "設計レビュー・詳細トレーサビリティ（HLR⇔SAD⇔LLR）検証",
        "hw_link": "-",
        "content": "アーキテクチャおよび詳細設計の正確性・一貫性・検証可能性・結合度/凝集度を審査し、「SW要件(HLR) ⇔ アーキテクチャ要素 ⇔ 詳細設計(LLR)」の双方向トレーサビリティをRTM上で完結させる。派生設計要素があれば安全性影響を評価する。",
        "actor": "SW検証エンジニア / SWリードエンジニア",
        "reviewer": "SQA / FSM / IV&V",
        "independence": "DAL A-B / ASIL C-D / SIL 3-4 / Cat A-B では設計作成者とは独立した検証者が実施",
        "inputs": "SRS、SAD、SDD(LLR)、RTM",
        "outputs": "設計検証記録＆更新版RTM",
        "flags": ["△", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.7.4.16・8.4.5, ASPICE SWE.2・3 / DO-178C Sec.6.3.2・6.3.3(Table A-4) / ECSS-Q-ST-80C / EN 50128 Cl.7.3・7.4 / IEC 62304 Cl.5.3.6・5.4.4 / IEC 61508-3 Cl.7.4",
        "template": "TPL-11",
        "entry": "SAD(P13)・SDD(P15)のレビュー版完成",
        "exit": "HLR⇔SAD⇔LLRの双方向トレース100%接続、設計レビュー全指摘クローズ、ベースライン凍結",
    },
    {
        "order": "17",
        "id": "P17",
        "phase": "4. 実装・単体検証",
        "name": "コーディング規約・セキュアコーディング適用と実装",
        "hw_link": "-",
        "content": "安全・セキュリティ言語サブセット（MISRA C/C++, CERT C, AUTOSAR C++14, JSF++等）に基づく規約と逸脱許可手順を定め、動的メモリ禁止・再帰禁止・未定義動作排除・境界チェック・鍵ゼロ化を徹底して実装（または適格コード生成）し、LLR⇔ソースの追跡性を確保する。",
        "actor": "SW実装エンジニア",
        "reviewer": "SWアーキテクト / SQA / セキュリティ担当",
        "independence": "規約逸脱（Deviation）は実装者自己判断を禁じ、アーキテクト・FSM・SQAの承認を必須とする",
        "inputs": "SDD(LLR)、HSI仕様書、プロジェクトコーディング規約",
        "outputs": "コーディング規約適用ガイド・逸脱管理表＆ソースコード一式",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "〇", "◎"],
        "standards": "ISO 26262-6 Cl.5.4.6・Cl.8(MISRA等) / ECSS-Q-ST-80C Cl.6.3 / DO-178C Sec.5.3・11.8(SCS) / EN 50128 Table A.4・A.12 / IEC 62304 Cl.5.5.1 / IEC 61508-3 Table A.3, 62443-4-1 SI-1",
        "template": "TPL-15",
        "entry": "設計ベースライン(P16)承認、コーディング規約確定、ビルド環境(P03)準備完了",
        "exit": "全ユニット実装完了、LLRタグ/トレース付与済み、警告ゼロビルド達成、全規約逸脱の正式承認完了",
    },
    {
        "order": "18",
        "id": "P18",
        "phase": "4. 実装・単体検証",
        "name": "コードレビュー・静的解析・複雑度/データ・制御フロー解析",
        "hw_link": "-",
        "content": "静的解析による規約準拠検証、メトリクス計測（循環的複雑度閾値、ネスト深さ、関数行数）、抽象解釈/形式検証によるゼロ除算・配列境界外・未初期化・競合状態の網羅検査、およびチェックリストに基づくピア/独立コードレビューを実施する。",
        "actor": "SW検証エンジニア / ピアレビュアー",
        "reviewer": "SWリード / SQA / FSM",
        "independence": "コード作成者以外の第三者がレビューおよび解析結果の妥当性判定を行うこと",
        "inputs": "ソースコード、SDD(LLR)、コーディング規約、静的解析ツール設定",
        "outputs": "静的解析レポート・メトリクス報告書＆コードレビュー記録",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "〇", "◎"],
        "standards": "ISO 26262-6 Table 7 / ECSS-Q-ST-80C / DO-178C Sec.6.3.4(Table A-5) / EN 50128 Table A.3・A.19 / IEC 62304 Cl.5.5.3 / IEC 61508-3 Table B.8, 62443-4-1 SI-2",
        "template": "TPL-15",
        "entry": "ビルド通過済みソースコード一式および適格性確認済み静的解析ルールセット",
        "exit": "Critical/High静的解析指摘0件、複雑度閾値超過の是正/正当化完了、第三者コードレビュー全件PASS",
    },
    {
        "order": "19",
        "id": "P19",
        "phase": "4. 実装・単体検証",
        "name": "SW単体検証（Unit Test）および構造カバレッジ計測",
        "hw_link": "-",
        "content": "詳細設計(LLR)に基づき、同値分割・境界値・エラー推測・異常値注入による単体テストを実施（コードからの逆算テスト禁止）。安全度に応じた構造カバレッジ（Statement / Branch・Decision / MC/DC）を計測し、未到達箇所の削除または正当化分析を完遂する。",
        "actor": "SW単体テストエンジニア",
        "reviewer": "SW検証リード / SQA / FSM",
        "independence": "高安全度（DAL A-B, SIL 3-4, ASIL C-D, Cat A-B）では実装者とは独立したテスト担当者が設計・実行または独立検証すること",
        "inputs": "SDD(LLR)、ソースコード、ビルド環境",
        "outputs": "SW単体テスト仕様書・結果報告書・構造カバレッジ解析報告書",
        "flags": ["△", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.9(Table 9), ASPICE SWE.4 / ECSS-E-ST-40C・Q-80C(Cat A=MC/DC) / DO-178C Sec.6.4.4.2(Table A-7) / EN 50128 Table A.21 / IEC 62304 Cl.5.5.2〜5.5.5 / IEC 61508-3 Table B.2",
        "template": "TPL-16",
        "entry": "コードレビュー・静的解析(P18)合格、LLRベースライン確定",
        "exit": "単体テスト100% PASS、目標構造カバレッジ（MC/DC等）100%達成、デッドコード0件（防御コード等は正当化承認済み）",
    },
    {
        "order": "20",
        "id": "P20",
        "phase": "5. 統合・適格性試験",
        "name": "SW統合テスト（SW-SW結合・FFI干渉防止・動的リソース検証）",
        "hw_link": "-",
        "content": "SADに基づきSWユニットを段階的に統合し、モジュール間I/Fデータ、タスク周期・排他制御・優先度逆転なきこと、関数呼び出しカバレッジ、スタック消費量、および空間・時間パーティショニング境界侵害時の保護動作（FFI実証）を検証する。",
        "actor": "SW統合テストエンジニア",
        "reviewer": "SWアーキテクト / SW検証リード / SQA / FSM",
        "independence": "高安全度ではアーキテクチャ/実装担当から独立した検証チームが実施・審査",
        "inputs": "SAD、単体検証済みモジュール群、RTM",
        "outputs": "SW統合テスト仕様書・結果報告書",
        "flags": ["〇", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.10(Table 12), ASPICE SWE.5 / MIL-STD-498 / ECSS-E-ST-40C / DO-178C Sec.6.4.3(Data & Control Coupling) / EN 50128 Cl.7.3.4.25・7.6 / IEC 62304 Cl.5.6 / IEC 61508-3 Cl.7.4.7",
        "template": "TPL-17",
        "entry": "対象モジュールの単体検証(P19)完了および統合ビルド成功",
        "exit": "全SW間I/F・データ/制御結合検証PASS、FFI保護動作確認、動的メモリ/スタック最悪値が設計上限以下",
    },
    {
        "order": "21",
        "id": "P21",
        "phase": "5. 統合・適格性試験",
        "name": "SW適格性確認テスト（SW要件/HLR検証・OCV）",
        "hw_link": "HSI",
        "content": "統合済みSWバイナリに対し、全SW要件(SRS/HLR)を満たすことをブラックボックステスト（正常系・異常系・高負荷ロバストネス）で実証し、「HLR ⇔ テストケース ⇔ 結果」の双方向トレースを完結。原則実機上で実施し、航空DAL A等ではオブジェクトコード検証(OCV)も実施。",
        "actor": "独立SW検証エンジニア(IV&V / SWテストチーム)",
        "reviewer": "SW検証責任者 / SQA / FSM / 認証審査員(DER/ISA)",
        "independence": "要件・実装から独立した検証者による実施が強く要求される（SIL 3-4 / DAL A-B / ASIL C-D / Cat A-B）",
        "inputs": "SRS、統合済み実行バイナリ、ターゲット実機/認定テストベンチ、RTM",
        "outputs": "SW適格性確認テスト仕様書・結果報告書",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.11, ASPICE SWE.6 / MIL-STD-498 STD・STR / ECSS-E-ST-40C / DO-178C Sec.6.4(Target Test & OCV) / EN 50128 Cl.7.7 / IEC 62304 Cl.5.7 / IEC 61508-3 Cl.7.7",
        "template": "TPL-17",
        "entry": "SW統合テスト(P20)完了、リリース候補バイナリの構成管理凍結",
        "exit": "全HLRに対するテスト100% PASS（未解決不具合は安全無影響のみ）、OCV（該当時）完了、RTM検証列100%充填",
    },
    {
        "order": "22",
        "id": "P22",
        "phase": "5. 統合・適格性試験",
        "name": "セキュリティ検証テスト（ファジング・脆弱性診断・侵入テスト）",
        "hw_link": "HSI",
        "content": "TARAとセキュリティ要件に基づき、外部通信I/Fへのファジング試験、バイナリ組成解析・既知脆弱性スキャン、デバッグポート封鎖確認、セキュアブート改ざん検知・鍵保護・認証バイパス・防衛用緊急ゼロ化等に対するペネトレーションテストを実施する。",
        "actor": "セキュリティテストエンジニア / 第三者セキュリティ評価者",
        "reviewer": "セキュリティ責任者(PSIRT) / SQA / FSM",
        "independence": "ペネトレーションテスト（特にSL 3-4、防衛、医療高リスク機）は設計・実装者から独立した専門家が実施",
        "inputs": "TARA、SRS(セキュリティ要件)、SBOM、ターゲット実機",
        "outputs": "セキュリティ検証テスト報告書",
        "flags": ["△", "◎", "◎", "△", "〇", "△", "◎", "◎"],
        "standards": "IEC 62443-4-1 SVV / ISO/SAE 21434 Cl.10・11 / 防衛セキュリティ・耐タンパ検証 / DO-326A・ED-203A / FDA Cybersecurity・IEC 81001-5-1",
        "template": "TPL-18",
        "entry": "セキュリティ機能実装済み実機ビルド、TARAベースライン、SBOM確定",
        "exit": "ファジング無クラッシュ、既知Critical/High脆弱性0件、全脅威シナリオの侵入試験防御確認・PSIRT承認",
    },
    {
        "order": "23",
        "id": "P23",
        "phase": "5. 統合・適格性試験",
        "name": "HW/SW統合テスト・WCET/メモリ余裕度・Fault Injection試験",
        "hw_link": "HSI",
        "content": "【HW連携要所③】量産相当ターゲットHW上でHSI信号タイミング、最悪実行時間(WCET)・CPU負荷率・ROM/RAM/スタック余裕度を実測。さらに実機故障注入（センサ異常、通信破壊、クロック異常、電源低下/瞬断、ECCエラー擬似発生、CPU過負荷）を実施し、FTTI内の安全状態遷移を実証する。",
        "actor": "システム統合テストエンジニア / SW検証エンジニア / HWエンジニア",
        "reviewer": "システム設計責任者 / FSM / SQA",
        "independence": "安全機構のFault Injection試験はFSMまたは独立検証者の立会い・審査を必須とする",
        "inputs": "HSI仕様書、技術安全コンセプト、耐環境/FDIR要件書、量産相当ターゲットHW＋リリース候補SW",
        "outputs": "HW/SW統合・リソース実測・フォールトインジェクション試験報告書",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-4 Cl.7, ASPICE SYS.4 / MIL-STD-882E / ECSS-E-ST-40C(Margin)・FDIR実証 / DO-178C Sec.6.4.3(WCET) / EN 50128・50129 / IEC 60601-1 / IEC 61508-2・3",
        "template": "TPL-19",
        "entry": "量産相当HW（または承認済み評価ボード）、SW適格性試験(P21)合格ビルド",
        "exit": "HSI全項目PASS、WCET/CPU/RAMマージン基準適合、全Fault Injection項目でFTTI以内の安全遷移をオシロ/ログ実証",
    },
    {
        "order": "24",
        "id": "P24",
        "phase": "5. 統合・適格性試験",
        "name": "環境耐性・EMC・放射線試験におけるSW連続稼働・無誤動作実証",
        "hw_link": "ENV",
        "content": "【HW試験統合要所④】環境・EMC・放射線試験（温度・振動衝撃・真空・放射/伝導イミュニティ・ESD・落雷/HIRF・重イオン/プロトン照射）中に全ペリフェラル高負荷＋連続状態ロギング(BIT)を行うSWを稼働させ、暴走・誤出力・NVM破損なし（SEU/SEL時は自動復旧）を実証する。",
        "actor": "環境/EMC試験エンジニア ＋ SW検証エンジニア",
        "reviewer": "品質保証責任者 / FSM / 認定試験所責任者",
        "independence": "公的/認定試験所（ISO/IEC 17025等）での試験ログとSWバージョン構成一致をSQAが確認すること",
        "inputs": "環境/EMC/放射線試験計画書、耐環境/FDIR要件書、ターゲット実機＋実運用/BIT組込SW",
        "outputs": "環境・EMC・放射線試験時SW稼働検証記録",
        "flags": ["△", "◎", "◎", "◎", "◎", "〇", "◎", "〇"],
        "standards": "AEC-Q100/200・ISO 16750・11452 / MIL-STD-810・461 / ECSS熱真空・放射線SEE・Class V / DO-160 / EN 50121・50155 / IEC 60601-1-2(基本性能) / IEC 61326-3-1",
        "template": "TPL-19",
        "entry": "HW/SW統合テスト(P23)基本合格、認定試験所用BITログSW準備、環境試験供試体凍結",
        "exit": "全環境/EMC/放射線プロファイル中の誤作動・安全機能喪失0件、試験中WDTリセット/ECCエラーログの設計値適合確認",
    },
    {
        "order": "25",
        "id": "P25",
        "phase": "6. 妥当性確認・認証・運用",
        "name": "システム妥当性確認・全体残留リスク評価・実環境適合確認",
        "hw_link": "HSI",
        "content": "完成品システム全体として、初期の安全目標・基本性能・RAMS目標・運用者ニーズ（ユーザビリティ含む）を達成していることを実運用模擬環境（実車・フライト試験・現地路線・模擬臨床）で妥当性確認し、全体残留リスクが受容基準内であることを最終判定する。",
        "actor": "システム妥当性確認リード / 安全責任者 / 臨床・運用評価担当",
        "reviewer": "事業責任者 / FSM / 医療安全管理責任者 / 顧客",
        "independence": "システム開発者から独立した妥当性確認担当・安全責任者が承認",
        "inputs": "システム要求仕様書、HARA/TARA、全統合・環境試験報告書、取扱説明書/安全マニュアル",
        "outputs": "システム妥当性確認報告書・全体残留リスク評価書",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-4 Cl.8, ASPICE SYS.5 / MIL-STD-882E / ECSS-E-ST-10C / ARP4754A Sec.5.4 / EN 50126・50129 / ISO 14971 Cl.7・8 & IEC 62366-1 / IEC 61508-1 Cl.7.14",
        "template": "TPL-20",
        "entry": "P21〜P24の全検証試験完了およびユーザー向け安全マニュアル・添付文書ドラフト完成",
        "exit": "全安全目標・基本性能・ユーザビリティ妥当性確認PASS、全体残留リスク受容宣言（医療ではベネフィット評価完了）",
    },
    {
        "order": "26",
        "id": "P26",
        "phase": "6. 妥当性確認・認証・運用",
        "name": "セーフティケース / 達成要約書（Safety Case / SAS）構築",
        "hw_link": "-",
        "content": "対象規格の全要求事項に対する適合マトリクス、GSN等による体系的安全論証、全工程エビデンス参照、構成ベースライン一覧、テーラリング実績、リリース時の未決問題報告(Open PR)とその安全性無影響証明を1つのマスター立証文書として統合する。",
        "actor": "機能安全管理者(FSM) / SW認証リード / 品質保証担当",
        "reviewer": "独立安全性評価者(ISA) / DER / 認証機関 / 経営層",
        "independence": "認証審査・独立評価の直接の審査対象文書であり、独立評価者の受入合意が必須",
        "inputs": "全工程(P01〜P25)の計画・設計・検証成果物、RTM、構成管理台帳、未決PR一覧",
        "outputs": "セーフティケース / ソフトウェア達成要約書（Safety Case / SAS）",
        "flags": ["-", "◎", "△", "〇", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-2 Cl.6.4.8 / 防衛SAR(△) / ECSS DJF・EIDP(〇) / DO-178C Sec.11.20(SAS) / EN 50129(Safety Case) / 医療DHF・RMF総括 / IEC 61508 Safety Case",
        "template": "TPL-20",
        "entry": "P01〜P25の全成果物・検証結果・RTMの凍結完了",
        "exit": "規格適合100%、GSN安全論証に論理ギャップなし、Open PR全件の安全・セキュリティ無影響証明承認済み",
    },
    {
        "order": "27",
        "id": "P27",
        "phase": "6. 妥当性確認・認証・運用",
        "name": "機能安全監査・独立安全性評価（ISA / SOI監査 / 認証審査対応）",
        "hw_link": "-",
        "content": "独立評価者・認証機関によるプロセス遵守監査（Functional Safety Audit / ASPICE / SOI監査）および製品技術安全性の独立評価（FSA / ISA / NB・FDA・PMDA・官側FCA/PCA審査）を実施し、指摘事項（Finding）の是正を完遂して認証・適合承認を取得する。",
        "actor": "独立安全性評価者(ISA) / 認証審査員(DER / NB / TÜV等) / 内部独立監査員",
        "reviewer": "認証機関 / 規制当局 / 官側審査委員会",
        "independence": "【最高独立性】ASIL C-D・SIL 3-4・DAL A-B・医療Class B/C等では開発組織から完全に独立した部門または第三者認証機関が実施必須",
        "inputs": "セーフティケース/SAS、全ライフサイクル成果物一式、監査チェックリスト",
        "outputs": "機能安全アセスメント報告書・独立監査記録・指摘是正管理票",
        "flags": ["-", "◎", "〇", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-2 Cl.6.4.9〜12 / MIL-HDBK-61 FCA・PCA / ECSS審査会(PDR/CDR/QR/AR) / DO-178C SOI-1〜4 / EN 50128 Cl.5.3・50129(ISA) / 医療NB・FDA・PMDA / IEC 61508-1 Cl.8, 62443認証",
        "template": "TPL-21",
        "entry": "Safety Case / SAS(P26)および全構成ベースライン提出完了",
        "exit": "全Major/Critical指摘事項の是正検証完了、ISA評価報告書・認証機関適合証書（または官側承認）の受領",
    },
    {
        "order": "28",
        "id": "P28",
        "phase": "6. 妥当性確認・認証・運用",
        "name": "量産移管・リリース管理・市販後監視（PMS）/脆弱性・長期保守",
        "hw_link": "ENV",
        "content": "リリースバイナリのチェックサム/暗号署名・ビルド環境アーカイブ凍結、量産書込手順引渡、SWバージョン記述書(SVD/SCN)発行。運用開始後は市場不具合監視(PMS)、SBOM連動CVE監視と脆弱性パッチ(PSIRT)、OTA/軌道上更新の回帰安全評価、部品生産中止(MIL-38535等DMSMS)に伴うマイコン載替保守を管理。",
        "actor": "SCM担当 / 保守運用リード / PSIRT / 品質保証・市販後安全管理担当",
        "reviewer": "SW-PM / SQA / FSM / 製造品質責任者",
        "independence": "リリース出荷判定（Release Gate）はSQA・FSMの署名なしには通過不可とする",
        "inputs": "承認済みSafety Case/SAS、監査適合証、最終ビルドバイナリ、SBOM",
        "outputs": "SWリリース承認書（SVD/SCN）＆市販後監視・脆弱性対応・長期保守手順書",
        "flags": ["〇", "◎", "◎", "◎", "◎", "◎", "◎", "◎"],
        "standards": "ISO 26262-6 Cl.11・Part 7・UN R155/R156 / MIL-STD-498 SVD・SD-22(DMSMS) / ECSS軌道上保守 / DO-178C SCI / EN 50128 Cl.9 / IEC 62304 Cl.6・ISO 14971 Cl.10(PMS) / IEC 61508-3 Cl.7.8・62443-4-1 SUM",
        "template": "TPL-22",
        "entry": "P27監査承認（または出荷許可条件充足）、最終ビルドのバイナリハッシュ確定",
        "exit": "SVD/SCN発行・量産ROM書込検証完了、ビルド環境長期保存、PMS/CVE監視・DMSMS監視体制稼働",
    },
]

DOMAIN_OVERVIEW_HEADERS: list[str] = [
    "分野",
    "代表規格（ユーザー提示＋SWプロセス補完）",
    "主な内容・目的",
    "特徴・要求レベル",
    "SW直接規定規格（主軸）",
    "HW・環境・部品規格からSW開発へ直接波及する要求（本キットでの連動先）",
]

DOMAIN_OVERVIEW_ROWS: list[list[str]] = [
    [
        "一般組込（ベースライン）",
        "IEC/ISO 12207 / 組織QMS / MISRA C（任意）",
        "機能要件の実現と基本的な品質保証（非安全・QM領域）",
        "安全性や認証機関による厳格な独立審査は不要。コスト・開発スピード重視だが基本Vモデルは踏襲。",
        "組織標準開発プロセス",
        "データシート準拠のドライバ制御・通常テストのみ（P08, P23）。",
    ],
    [
        "車載",
        "ISO 26262 / AEC-Q100・Q200 / AUTOSAR / ASPICE（＋ISO/SAE 21434）",
        "機能安全（ASIL A〜D）、電子部品信頼性、車載SW基盤標準化、プロセス成熟度",
        "故障時の安全確保（フェイルセーフ）と-40℃〜125℃以上の温度・振動・クランキング電源瞬断への耐性。量産規模が大きくOTA/セキュリティも必須。",
        "ISO 26262-6・8 / ASPICE SWE.1〜6 / AUTOSAR",
        "AEC-Q100/200・ISO 16750の温度/振動/瞬断ストレスに対し、コールドクランク時のウォームスタート・NVM二重化・E2E通信保護・高温ディレーティングをSW要件化（P08, P09, P23, P24）。",
    ],
    [
        "防衛",
        "MIL-STD-810 / MIL-STD-461 / MIL-PRF-38535（＋補完：MIL-STD-498 / MIL-STD-882E / RMF）",
        "環境耐性（衝撃・塩水・砂塵）、EMI/EMC対策、軍用IC品質基準、システム安全・SW標準",
        "極限の物理的衝撃・過酷気候での稼働継続（堅牢性）と、数十年単位の長期供給（DMSMS）・秘匿性（耐タンパ/暗号ゼロ化）が最優先。※提示3規格は環境/EMC/IC規格のためSW開発工程ではMIL-STD-498/882E等を併用。",
        "MIL-STD-498(IEEE 12207) / MIL-STD-882E / （航空防衛はDO-178C）",
        "MIL-810（衝撃/塩水/温度）の瞬断復帰・デバウンス、MIL-461（強EMI）のレジスタ周期再書込・連続BIT、MIL-PRF-38535の旧世代ICメモリ制約・部品枯渇(DMSMS)に備えたHAL分離設計を強制（P08, P09, P22, P24, P28）。",
    ],
    [
        "宇宙",
        "ECSS（E-ST-40C / Q-ST-80C）/ NASA-STD-8739.8 / JAXA基準 / MIL-PRF-38535 (Class V)",
        "宇宙機開発の品質・設計標準、放射線耐性（SEE）、アウトガス制限、耐宇宙IC品質",
        "打ち上げ後は物理修理不可能なため極めて高い信頼性と自律FDIRが必須。宇宙線によるビット反転(SEU)・ラッチアップ(SEL)・真空熱サイクルへの耐性および軌道上書き換え安全性が問われる。",
        "ECSS-E-ST-40C / Q-ST-80C / NASA-STD-8739.8 / JAXA JERG",
        "MIL-38535 Class V耐放射線ICの低クロック/特殊EDAC制約、SEU対策の定期メモリスクラビング＆TMR多数決、SEL電源断からのチェックポイント復帰、デュアルバンク軌道上書換安全保護を実装（P08, P09, P23, P24, P28）。",
    ],
    [
        "航空",
        "DO-178C（SW）/ DO-254（HW）/ DO-160（環境）（＋ARP4754A/4761・DO-330/331/326A）",
        "航空機搭載システムの認証基準、設計保証レベル（DAL A〜E）、環境・耐雷/HIRF試験",
        "人命に直結し認証当局（FAA/EASA/JCAB）のSOI-1〜4監査を受ける。HLR⇔LLR⇔ソース⇔テストの双方向完全トレース、独立検証、DAL AのMC/DC＋オブジェクトコード検証が課される。",
        "DO-178C / DO-330(ツール) / DO-331(モデル)",
        "DO-254（ASIC/FPGA）との厳密なHSI整合、DO-160（Sec.16電源瞬断・Sec.20 HIRF・Sec.22落雷サージ）中の誤動作ゼロ・瞬時復帰、および異常時安全退避ロジックをSWで実証（P08, P09, P21, P23, P24）。",
    ],
    [
        "鉄道",
        "EN 50126 / EN 50128 / EN 50129（＋EN 50121 EMC / EN 50155 車載環境 / TS 50701）",
        "鉄道システムのRAMS（信頼性・可用性・保守性・安全性）とSIL 0〜4、セーフティケース",
        "20〜30年以上の長期運用を前提とし、故障時は必ず安全側（列車停止・信号赤現示）へ倒すフェイルセーフ設計と、ISA（独立安全性評価者）による厳格な組織独立性が要求される。",
        "EN 50128 / EN 50126 / EN 50129",
        "EN 50155（振動・温度・電源瞬断）およびEN 50121（大電力架線ノイズ・EMC）下での安全側停止（Safe State）維持、フェイルセーフ出力の動的パルスチェック（Dynamic Safety）、長期保守性（P08, P09, P23, P24, P28）。",
    ],
    [
        "医療",
        "IEC 60601（-1/-1-2）/ IEC 62304 / ISO 14971（＋IEC 81001-5-1 / FDA市販前指針）",
        "医用電気機器の基礎安全・基本性能、医療機器SWライフサイクル、リスクマネジメント",
        "患者・術者への感電/エネルギー過剰照射/誤診防止に加え、SOUP（市販OS/ライブラリ）の厳格管理、FDA/PMDA/NB審査向けの市販前サイバーセキュリティ・SBOM・市販後監視(PMS)が必須。",
        "IEC 62304 / ISO 14971 / IEC 81001-5-1",
        "IEC 60601-1 Cl.14（PEMS：単一故障状態で安全喪失しないこと）およびIEC 60601-1-2（EMC試験中の基本性能・アラーム維持・誤投与防止）に対するSWフェイルセーフ・アラーム・自己診断要件を強制（P08, P09, P22, P23, P24, P25）。",
    ],
    [
        "産業機器",
        "IEC 61508（SIL 1〜4）/ IEC 62443（4-1 / 4-2）",
        "電気・電子・プログラマブル電子の機能安全基本規格と産業用制御システムセキュリティ",
        "車載・鉄道など派生機能安全規格の大元。近年は工場/重要インフラのサイバー攻撃による安全無効化を防ぐため、IEC 62443-4-1のセキュア開発ライフサイクル（SDLA）＋SL1〜4認証との両立が必須。",
        "IEC 61508-3 / IEC 62443-4-1",
        "IEC 61508-2のHW診断カバレッジ（DC）を達成するためのSWによるCPU/RAM/IO診断（March-C, CRC等）と、IEC 61326-3-1（機能安全EMC）試験中の安全機能維持を実装（P08, P09, P22, P23, P24）。",
    ],
]

SAFETY_LEVEL_HEADERS: list[str] = [
    "安全性要求クラス",
    "車載 (ISO 26262)",
    "航空 (DO-178C)",
    "鉄道 (EN 50128)",
    "宇宙 (ECSS-Q-ST-80C)",
    "医療 (IEC 62304)",
    "産業 (IEC 61508)",
    "防衛 (MIL-STD-882E)",
    "単体構造カバレッジ目安",
    "要求される独立性・ツール適格性目安",
]

SAFETY_LEVEL_ROWS: list[list[str]] = [
    [
        "最高ランク（破滅的・回避困難な死亡事故）",
        "ASIL D",
        "DAL A",
        "SIL 4",
        "Cat A（Catastrophic）",
        "Class C（死亡・重篤傷害）",
        "SIL 4（一部SIL 3）",
        "Cat I（Catastrophic / High）",
        "Statement + Branch/Decision + MC/DC 100%（DAL AはOCV含む）",
        "設計・コード・検証・妥当性確認・ISAの完全組織独立。ツール適格性(TQL-1/4/5, TCL3, T3)厳格適用。",
    ],
    [
        "高ランク（重大傷害・深刻なミッション喪失）",
        "ASIL C",
        "DAL B",
        "SIL 3",
        "Cat B（Critical）",
        "Class C / B",
        "SIL 3",
        "Cat II（Critical）",
        "Statement + Branch/Decision 100%（ISO/ECSS高推奨でMC/DC併用）",
        "検証・監査・ISAの組織独立必須。高リスク検証ツールの適格性確認必須。",
    ],
    [
        "中ランク（軽〜中程度傷害・機能低下）",
        "ASIL B",
        "DAL C",
        "SIL 2",
        "Cat C（Major）",
        "Class B（非重篤傷害）",
        "SIL 2",
        "Cat III（Marginal）",
        "Statement 100% ＋ Branch強い推奨（ISO ASIL BはBranch推奨）",
        "作成者とレビュアー/テスト担当者の別担当分離（ピアレビュー＋検証分離）。",
    ],
    [
        "低ランク（軽微影響・限定リスク）",
        "ASIL A",
        "DAL D",
        "SIL 1",
        "Cat D（Minor）",
        "Class A（傷害なし）",
        "SIL 1",
        "Cat IV（Negligible）",
        "Statement 100%（または要件ベーステスト中心＋Class A緩和）",
        "同一チーム内での別担当レビュー可。プロセス負荷は最小限にテーラリング可。",
    ],
    [
        "非安全 / セキュリティ軸（参考）",
        "QM（+ISO 21434 CAL）",
        "DAL E（+DO-326A）",
        "SIL 0 / Basic Integrity",
        "Non-critical",
        "Non-medical / Class A",
        "Non-SIL（+62443 SL 1〜4）",
        "Non-safety（+RMF Impact）",
        "組織標準基準（例：機能テスト100%＋静的解析・セキュリティファジング）",
        "セキュリティSL3〜4では設計/実装から独立した第三者ペネトレーションテストが必要。",
    ],
]


def xml_escape(val: str) -> str:
    """XML無効制御文字を除去しエスケープする。"""
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(val))
    return escape(cleaned)


def col_letter(col_idx: int) -> str:
    """1始まりの列番号をExcel列名(A..Z, AA..)に変換する。"""
    result = []
    idx = col_idx
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result.append(chr(65 + rem))
    return "".join(reversed(result))


def build_process_row_for_md(proc: dict[str, Any]) -> list[str]:
    tpl_id = proc["template"]
    tpl_rel = "../" + TEMPLATE_PATHS[tpl_id]
    ac_rel = f"./04_acceptance-criteria.md#{proc['id'].lower()}"
    standards_and_links = (
        f"{proc['standards']}<br>"
        f"[ひな型 {tpl_id}]({tpl_rel}) / [受入基準]({ac_rel})"
    )
    return [
        proc["order"],
        proc["id"],
        proc["phase"],
        proc["name"],
        proc["hw_link"],
        proc["content"],
        proc["actor"],
        proc["reviewer"],
        proc["independence"],
        proc["inputs"],
        proc["outputs"],
        *proc["flags"],
        standards_and_links,
    ]


def build_process_row_for_tabular(proc: dict[str, Any]) -> list[str]:
    tpl_id = proc["template"]
    tpl_path = TEMPLATE_PATHS[tpl_id]
    standards_and_links = f"{proc['standards']} | ひな型:{tpl_id} ({tpl_path}) | 受入基準:docs/04_acceptance-criteria.md#{proc['id'].lower()}"
    return [
        proc["order"],
        proc["id"],
        proc["phase"],
        proc["name"],
        proc["hw_link"],
        proc["content"],
        proc["actor"],
        proc["reviewer"],
        proc["independence"],
        proc["inputs"],
        proc["outputs"],
        *proc["flags"],
        standards_and_links,
    ]


def generate_markdown() -> Path:
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = DOCS_DIR / "02_process-matrix.md"

    lines: list[str] = [
        "# 組み込みソフトウェア開発プロセス一覧（7分野＋一般組込 星取表）",
        "",
        "> **位置づけ**: 本表は `scripts/generate_matrix_and_xlsx.py` により単一マスターから自動生成される正本（Markdown版）である。Excel版・CSV版と全28工程・全20列が完全一致している。",
        "",
        "## 1. 凡例・記号定義",
        "",
        "| 記号 / 区分 | 意味 | 実務上の扱い |",
        "| :--- | :--- | :--- |",
        "| `◎` | **必須（厳格要求）** | 当該分野の中〜高安全度水準（ASIL B-D / DAL A-C / SIL 2-4 / Cat A-C / Class B-C / SL 2-4等）で厳格なエビデンス・独立検証が必須 |",
        "| `〇` | **必要（標準要求）** | 当該分野の規格または標準ライフサイクル上、実施・文書化が必須（高ランク時は `◎` 相当へ引き上げ） |",
        "| `△` | **条件付き必要** | 外部通信あり、SOUP使用、自動化ツール使用、または特定規制（医療FDA/EU MDR等）該当時のみ必要 |",
        "| `-` | **不要** | 対象規格上の直接規定なし（組織標準として任意実施） |",
        "| `HSI` | **HW/SW境界連携** | ハードウェア開発自体は対象外だが、レジスタ/割込/安全機構/実機故障注入等でHWチームとの合意・実機検証が必須の工程 |",
        "| `ENV` | **環境・EMC・放射線・部品波及** | 環境耐性（AEC-Q, MIL-810, DO-160）、EMC（MIL-461, 60601-1-2）、放射線（ECSS/Class V）、長期供給（MIL-38535等）がSW要件・試験へ波及する工程 |",
        "",
        "## 2. 全体プロセスフロー（Vモデル＋HW/環境連携ポイント）",
        "",
        "```mermaid",
        "flowchart LR",
        '    P1["1. 企画・計画 (P01-P06)"] --> P2["2. 要件・HSI・耐環境FDIR (P07-P12)"]',
        '    P2 --> P3["3. アーキ・SW安全分析・詳細設計 (P13-P16)"]',
        '    P3 --> P4["4. 実装・静的解析・単体テスト/MC-DC (P17-P19)"]',
        '    P4 --> P5["5. SW統合・適格性・セキュリティ・Fault Injection・環境試験SW稼働 (P20-P24)"]',
        '    P5 --> P6["6. 妥当性確認・Safety Case・ISA監査・量産/PMS/DMSMS保守 (P25-P28)"]',
        '    P2 -. "RTM双方向トレース" .-> P5',
        '    P3 -. "安全機構/FFI実証" .-> P5',
        "```",
        "",
        "## 3. プロセス星取表（全28工程 × 20列）",
        "",
        "関連資料: [規格体系とHW波及解説](./01_standards-overview.md) | [安全度水準・テーラリング指針](./03_domain-tailoring-guide.md) | [全工程受け入れ基準](./04_acceptance-criteria.md) | [成果物ひな型一覧](../templates/README.md) | [Excel版](../spreadsheets/embedded_sw_process_matrix.xlsx)",
        "",
    ]

    def md_escape(text: str) -> str:
        return text.replace("|", "\\|").replace("\n", "<br>")

    lines.append("| " + " | ".join(md_escape(h) for h in PROCESS_HEADERS) + " |")
    aligns = [
        ":---:", ":---:", ":---", ":---", ":---:", ":---", ":---", ":---", ":---", ":---", ":---",
        ":---:", ":---:", ":---:", ":---:", ":---:", ":---:", ":---:", ":---:", ":---",
    ]
    lines.append("| " + " | ".join(aligns) + " |")

    for proc in PROCESSES:
        row = build_process_row_for_md(proc)
        lines.append("| " + " | ".join(md_escape(cell) for cell in row) + " |")

    lines.extend([
        "",
        "## 4. HW対象外範囲とSW波及5大接点の要約",
        "",
        "1. **P08（HSI定義）**: マイコン/FPGA選定後のメモリマップ、レジスタ、割込優先度、Lockstep/ECC/WDT制御手順、電源瞬断シーケンスをHW/SW合同凍結。",
        "2. **P09（耐環境・EMC・耐放射線・部品制約FDIR）**: `AEC-Q`, `MIL-STD-810/461`, `DO-160`, `IEC 60601-1-2`, `MIL-PRF-38535 (Class V)` から波及する瞬断ウォームスタート、NVM二重化、レジスタ周期再書込、SEUメモリスクラビング、DMSMS移植用HAL分離をSW要件化。",
        "3. **P23（実機HW/SW統合・WCET・Fault Injection）**: 量産相当HW上でWCET・メモリ余裕度を実測し、センサ断線・クロック異常・ECCエラー・電源低下の故障注入でFTTI内の安全遷移を実証。",
        "4. **P24（環境・EMC・放射線試験時SW連続稼働）**: 恒温槽・振動台・電波暗室・放射線照射試験中に試験評価BIT付きSWを稼働させ、無誤動作・SEU自動復帰・NVM無破損を立証。",
        "5. **P28（長期保守・DMSMS）**: 防衛・鉄道・宇宙の長寿命システムにおける部品生産中止（DMSMS）時のマイコン変更と回帰再認証をHAL分離・構成管理台帳で統制。",
        "",
    ])

    out_path.write_text("\n".join(lines), encoding="utf-8")
    return out_path


def generate_csv() -> Path:
    SPREADSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = SPREADSHEETS_DIR / "embedded_sw_process_matrix.csv"
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(PROCESS_HEADERS)
        for proc in PROCESSES:
            writer.writerow(build_process_row_for_tabular(proc))
    return out_path


def build_styles_xml() -> str:
    """Excel OOXML仕様準拠のstyles.xmlを生成する。
    注意: fills[0]=none, fills[1]=gray125 はExcel仕様上の必須予約枠。
    """
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="9">
    <font><sz val="10"/><color rgb="FF111827"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="10"/><color rgb="FF111827"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="11"/><color rgb="FF006100"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="11"/><color rgb="FF1F4E78"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="11"/><color rgb="FF9C6500"/><name val="Yu Gothic UI"/></font>
    <font><sz val="10"/><color rgb="FF6B7280"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="10"/><color rgb="FF5F497A"/><name val="Yu Gothic UI"/></font>
    <font><b/><sz val="10"/><color rgb="FF974706"/><name val="Yu Gothic UI"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDEDED"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE4DFEC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="12">
    <!-- 0: default -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <!-- 1: header -->
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <!-- 2: text even -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <!-- 3: text odd stripe -->
    <xf numFmtId="0" fontId="0" fillId="9" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <!-- 4: center bold (order/ID) even -->
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
    <!-- 5: center bold odd -->
    <xf numFmtId="0" fontId="2" fillId="9" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
    <!-- 6: ◎ -->
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 7: 〇 -->
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 8: △ -->
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 9: - -->
    <xf numFmtId="0" fontId="6" fillId="6" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 10: HSI -->
    <xf numFmtId="0" fontId="7" fillId="7" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 11: ENV -->
    <xf numFmtId="0" fontId="8" fillId="8" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>"""


def build_sheet_xml(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float],
    tab_selected: bool = False,
    row_height_default: float = 48.0,
    style_resolver: Any = None,
) -> str:
    num_cols = len(headers)
    num_rows = len(rows) + 1
    last_col = col_letter(num_cols)
    dim_ref = f"A1:{last_col}{num_rows}"

    cols_xml = ["  <cols>"]
    for i, width in enumerate(col_widths, start=1):
        cols_xml.append(f'    <col min="{i}" max="{i}" width="{width}" customWidth="1"/>')
    cols_xml.append("  </cols>")

    rows_xml = ["  <sheetData>"]
    # Header row
    rows_xml.append('    <row r="1" ht="36" customHeight="1">')
    for c_idx, h in enumerate(headers, start=1):
        ref = f"{col_letter(c_idx)}1"
        rows_xml.append(
            f'      <c r="{ref}" s="1" t="inlineStr"><is><t xml:space="preserve">{xml_escape(h)}</t></is></c>'
        )
    rows_xml.append("    </row>")

    # Data rows
    for r_idx, row in enumerate(rows, start=2):
        max_len = max((len(str(v)) for v in row), default=20)
        est_ht = max(row_height_default, min(145.0, (max_len / 34.0) * 15.0 + 14.0))
        rows_xml.append(f'    <row r="{r_idx}" ht="{est_ht:.1f}" customHeight="1">')
        for c_idx, val in enumerate(row, start=1):
            ref = f"{col_letter(c_idx)}{r_idx}"
            if style_resolver is not None:
                style_id = style_resolver(r_idx, c_idx, val)
            else:
                style_id = 2 if r_idx % 2 == 0 else 3
            rows_xml.append(
                f'      <c r="{ref}" s="{style_id}" t="inlineStr"><is><t xml:space="preserve">{xml_escape(val)}</t></is></c>'
            )
        rows_xml.append("    </row>")
    rows_xml.append("  </sheetData>")

    sel_attr = ' tabSelected="1"' if tab_selected else ""
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'  <dimension ref="{dim_ref}"/>',
        "  <sheetViews>",
        f'    <sheetView{sel_attr} workbookViewId="0">',
        '      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
        "    </sheetView>",
        "  </sheetViews>",
        '  <sheetFormatPr defaultRowHeight="24"/>',
        "\n".join(cols_xml),
        "\n".join(rows_xml),
        f'  <autoFilter ref="{dim_ref}"/>',
        "</worksheet>",
    ]
    return "\n".join(parts)


def process_cell_style(r_idx: int, c_idx: int, val: str) -> int:
    is_even = (r_idx % 2 == 0)
    if c_idx in (1, 2):
        return 4 if is_even else 5
    if c_idx == 5:
        if val == "HSI":
            return 10
        if val == "ENV":
            return 11
        return 9
    if 12 <= c_idx <= 19:
        mapping = {"◎": 6, "〇": 7, "△": 8, "-": 9}
        return mapping.get(val, 2 if is_even else 3)
    return 2 if is_even else 3


def generate_xlsx() -> Path:
    SPREADSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = SPREADSHEETS_DIR / "embedded_sw_process_matrix.xlsx"

    sheet_names = [
        "1_プロセス星取表",
        "2_分野別規格とHW影響",
        "3_安全度水準比較",
        "4_成果物受入基準一覧",
    ]

    # Sheet 1: 星取表
    s1_rows = [build_process_row_for_tabular(p) for p in PROCESSES]
    s1_widths = [
        9, 9, 20, 34, 12, 54, 28, 28, 34, 34, 34,
        13, 15, 15, 15, 15, 15, 15, 15, 48,
    ]
    s1_xml = build_sheet_xml(
        PROCESS_HEADERS, s1_rows, s1_widths, tab_selected=True, row_height_default=60.0, style_resolver=process_cell_style
    )

    # Sheet 2: 分野別規格とHW影響
    s2_widths = [18, 34, 36, 48, 28, 56]
    s2_xml = build_sheet_xml(
        DOMAIN_OVERVIEW_HEADERS, DOMAIN_OVERVIEW_ROWS, s2_widths, tab_selected=False, row_height_default=55.0
    )

    # Sheet 3: 安全度水準比較
    s3_widths = [24, 16, 16, 16, 18, 18, 18, 18, 36, 44]
    s3_xml = build_sheet_xml(
        SAFETY_LEVEL_HEADERS, SAFETY_LEVEL_ROWS, s3_widths, tab_selected=False, row_height_default=48.0
    )

    # Sheet 4: 受入基準一覧
    s4_headers = ["対応順序", "工程ID", "工程名", "成果物（出力）", "ひな型ID・パス", "開始基準（Entry）", "受入・完了基準（Exit / Acceptance）"]
    s4_rows = [
        [
            p["order"],
            p["id"],
            p["name"],
            p["outputs"],
            f"{p['template']} ({TEMPLATE_PATHS[p['template']]})",
            p["entry"],
            p["exit"],
        ]
        for p in PROCESSES
    ]
    s4_widths = [9, 9, 34, 34, 42, 42, 52]
    s4_xml = build_sheet_xml(
        s4_headers, s4_rows, s4_widths, tab_selected=False, row_height_default=45.0,
        style_resolver=lambda r, c, v: (4 if r % 2 == 0 else 5) if c in (1, 2) else (2 if r % 2 == 0 else 3)
    )

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

    workbook_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="{xml_escape(sheet_names[0])}" sheetId="1" r:id="rId1"/>
    <sheet name="{xml_escape(sheet_names[1])}" sheetId="2" r:id="rId2"/>
    <sheet name="{xml_escape(sheet_names[2])}" sheetId="3" r:id="rId3"/>
    <sheet name="{xml_escape(sheet_names[3])}" sheetId="4" r:id="rId4"/>
  </sheets>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    core_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>組み込みソフトウェア開発プロセス星取表（7分野＋一般組込）</dc:title>
  <dc:creator>SHIRUBEL</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>
</cp:coreProperties>"""

    app_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>SHIRUBEL Generator</Application>
</Properties>"""

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode("utf-8"))
        zf.writestr("xl/styles.xml", build_styles_xml().encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", s1_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet2.xml", s2_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet3.xml", s3_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet4.xml", s4_xml.encode("utf-8"))

    return out_path


def main() -> None:
    md_path = generate_markdown()
    csv_path = generate_csv()
    xlsx_path = generate_xlsx()
    print(f"Generated MD  : {md_path}")
    print(f"Generated CSV : {csv_path}")
    print(f"Generated XLSX: {xlsx_path}")


if __name__ == "__main__":
    main()
