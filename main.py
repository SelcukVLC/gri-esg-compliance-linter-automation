#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GRI ESG Compliance Linter & Document Automation Engine
Unified main control panel coordinating the audit and compilation pipeline.
"""

import os
import sys
from data_manager import ESGDataManager
from linter import ESGComplianceLinter
from presentation_engine import ESGPresentationEngine
from report_engine import ESGReportEngine

# ANSI Escape Sequences for Stunning Terminal Output
CLR_NAVY = "\033[94m"
CLR_TEAL = "\033[36m"
CLR_GREEN = "\033[92m"
CLR_RED = "\033[91m"
CLR_YELLOW = "\033[93m"
CLR_BOLD = "\033[1m"
CLR_RESET = "\033[0m"

def print_terminal_header(title):
    """Prints a beautiful block header to the console."""
    border = "=" * 70
    print(f"\n{CLR_NAVY}{CLR_BOLD}{border}{CLR_RESET}")
    print(f"{CLR_TEAL}{CLR_BOLD}  {title.upper()}{CLR_RESET}")
    print(f"{CLR_NAVY}{CLR_BOLD}{border}{CLR_RESET}\n")

def run_pipeline():
    # Base directory (current script's path context)
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    print_terminal_header("GRI ESG compliance linter & document automation suite")
    
    # 1. Initialize Data Management & Directory Structures
    print(f"[{CLR_TEAL}INFO{CLR_RESET}] Initializing environment and data structures...")
    dm = ESGDataManager(base_dir)
    dm.setup_directories()
    
    # Generate mock sustainability report if absent
    draft_path = dm.generate_mock_sustainability_draft()
    print(f"[{CLR_GREEN}SUCCESS{CLR_RESET}] Target draft initialized: {CLR_BOLD}{os.path.basename(draft_path)}{CLR_RESET}")
    
    # 2. Run the Compliance Linter & Audit Engine
    print(f"[{CLR_TEAL}INFO{CLR_RESET}] Running regulatory audit engine...")
    linter = ESGComplianceLinter(draft_path)
    results = linter.perform_audit()
    
    # Render beautiful, professional console report
    print_terminal_header("ESG compliance linter audit findings")
    
    score = results['compliance_score']
    score_color = CLR_GREEN if score >= 70.0 else (CLR_YELLOW if score >= 50.0 else CLR_RED)
    
    print(f"  {CLR_BOLD}TARGET DOCUMENT:{CLR_RESET}   {draft_path}")
    print(f"  {CLR_BOLD}GRI BASELINE:{CLR_RESET}      GRI Standards (2021 Reference Framework)")
    print(f"  {CLR_BOLD}COMPLIANCE SCORE:{CLR_RESET}  {score_color}{CLR_BOLD}{score}%{CLR_RESET}")
    print(f"  {CLR_BOLD}STATUS:{CLR_RESET}            " + (
        f"{CLR_GREEN}EXCELLENT MATURITY{CLR_RESET}" if score >= 80 
        else (f"{CLR_YELLOW}MODERATE COMPLIANCE (Gaps Detected){CLR_RESET}" if score >= 50 
              else f"{CLR_RED}CRITICAL DEFICIT (Immediate Remediation Required){CLR_RESET}")
    ))
    print(f"\n  {CLR_BOLD}CITED DISCLOSURES ({results['cited_count']}):{CLR_RESET}")
    for code in results['cited_list']:
        desc = linter.BENCHMARK_STANDARDS[code]
        print(f"    {CLR_GREEN}✓{CLR_RESET} {CLR_BOLD}{code:<8}{CLR_RESET}: {desc}")
        
    print(f"\n  {CLR_BOLD}IDENTIFIED GAPS ({results['missing_count']}):{CLR_RESET}")
    for code, desc in results['missing_standards'].items():
        print(f"    {CLR_RED}❌{CLR_RESET} {CLR_BOLD}{code:<8}{CLR_RESET}: {desc}")
        
    print(f"\n" + "-" * 70)

    # 3. Compile Premium Slide Deck (PowerPoint)
    print(f"[{CLR_TEAL}INFO{CLR_RESET}] Compiling premium widescreen corporate slide deck...")
    outputs_dir = os.path.join(base_dir, "outputs")
    ppt_engine = ESGPresentationEngine(results, outputs_dir)
    ppt_path = ppt_engine.generate_deck()
    print(f"[{CLR_GREEN}SUCCESS{CLR_RESET}] Slide deck generated: {CLR_BOLD}{ppt_path}{CLR_RESET}")
    
    # 4. Compile Styled Audit Report (Word)
    print(f"[{CLR_TEAL}INFO{CLR_RESET}] Compiling structured Word compliance report...")
    doc_engine = ESGReportEngine(results, outputs_dir)
    doc_path = doc_engine.generate_report()
    print(f"[{CLR_GREEN}SUCCESS{CLR_RESET}] Word report generated: {CLR_BOLD}{doc_path}{CLR_RESET}")

    print_terminal_header("pipeline run completed successfully")
    print(f"  {CLR_GREEN}✓{CLR_RESET} All operations finished with zero faults.")
    print(f"  {CLR_GREEN}✓{CLR_RESET} Check the {CLR_BOLD}outputs/{CLR_RESET} folder for the compiled presentation and Word files.")
    print("  " + "=" * 66 + "\n")

if __name__ == "__main__":
    run_pipeline()
