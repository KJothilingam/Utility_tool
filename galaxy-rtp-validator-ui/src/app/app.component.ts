import { Component, OnInit } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { TagService } from './services/tag.service';
import { XmlTag, TagStatistics, TagType, XmlGenerationResult, XmlCombination } from './models/tag.model';
import * as ExcelJS from 'exceljs';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './app.component.html',
  styleUrl: './app.component.scss'
})
export class AppComponent implements OnInit {
  title = 'PACS.008 Message Generator';
  
  // Wizard steps
  currentStep: number = 1;
  totalSteps: number = 4;
  
  // Tag data
  tags: XmlTag[] = [];
  statistics: TagStatistics | null = null;
  searchQuery: string = '';
  loading: boolean = false;
  message: string = '';
  messageType: 'success' | 'error' | 'info' = 'info';
  expandedNodes: Set<string> = new Set();

  // Generation results
  generationResult: XmlGenerationResult | null = null;
  generating: boolean = false;
  selectedCombination: XmlCombination | null = null;

  TagType = TagType;
  Math = Math; // Expose Math to template

  constructor(private tagService: TagService) {}

  // Check if checkbox should be disabled
  isCheckboxDisabled(tag: XmlTag): boolean {
    return tag.type === TagType.MANDATORY || tag.type === TagType.CONDITIONAL;
  }

  // Get tooltip text based on tag type and selection state
  getCheckboxTooltip(tag: XmlTag): string {
    if (tag.type === TagType.MANDATORY) {
      return 'Mandatory field - Auto-selected by system (Cannot be deselected)';
    }
    if (tag.type === TagType.CONDITIONAL) {
      return 'Conditional field - Blocked by system (Cannot be selected)';
    }
    return tag.selected ? 'Click to deselect this optional tag' : 'Click to select this optional tag';
  }

  ngOnInit(): void {
    this.loadTags();
    this.loadStatistics();
  }

  // Navigation methods
  nextStep(): void {
    if (this.currentStep < this.totalSteps) {
      if (this.currentStep === 1) {
        // Validate that at least one optional tag is selected
        const selectedOptional = this.getSelectedOptionalTags();
        if (selectedOptional.length === 0) {
          this.showMessage('Please select at least one optional tag to proceed.', 'info');
          return;
        }
        
        // Validate no conditional tags are selected
        const hasConditional = this.checkForConditionalTags(this.tags);
        if (hasConditional) {
          this.showMessage('Please deselect all conditional tags before proceeding. Conditional tags are not supported.', 'error');
          return;
        }
      }
      
      this.currentStep++;
      
      if (this.currentStep === 3 && !this.generationResult) {
        // Auto-generate on step 3
        this.generateCombinations();
      }
    }
  }

  previousStep(): void {
    if (this.currentStep > 1) {
      this.currentStep--;
    }
  }

  goToStep(step: number): void {
    if (step <= this.currentStep || step === 1) {
      this.currentStep = step;
    }
  }

  // Load data methods
  loadTags(): void {
    this.loading = true;
    this.tagService.getAllTags().subscribe({
      next: (data) => {
        this.tags = data;
        this.loading = false;
        
        // Auto-select all top-level mandatory tags and their mandatory children
        this.autoSelectTopLevelMandatoryTags(this.tags);
        
        // Auto-expand first level
        this.tags.forEach(tag => {
          this.expandedNodes.add(tag.index);
          this.expandFirstLevelChildren(tag);
        });
        
        // Refresh statistics after auto-selection
        this.loadStatistics();
      },
      error: (error) => {
        console.error('Error loading tags:', error);
        this.showMessage('Error loading tags. Please make sure the backend is running.', 'error');
        this.loading = false;
      }
    });
  }

  // Auto-select all top-level mandatory tags (not nested in optional/conditional parents)
  autoSelectTopLevelMandatoryTags(tags: XmlTag[]): void {
    tags.forEach(tag => {
      if (tag.type === TagType.MANDATORY) {
        tag.selected = true;
        // Recursively select all mandatory children
        this.selectAllMandatoryDescendants(tag);
      }
      // Don't auto-select children of optional/conditional tags
    });
  }

  // Recursively select all mandatory descendants
  selectAllMandatoryDescendants(tag: XmlTag): void {
    if (tag.children) {
      tag.children.forEach(child => {
        if (child.type === TagType.MANDATORY) {
          child.selected = true;
          this.selectAllMandatoryDescendants(child);
        }
      });
    }
  }

  expandFirstLevelChildren(tag: XmlTag): void {
    if (tag.children && tag.children.length > 0) {
      tag.children.forEach(child => {
        this.expandedNodes.add(child.index);
      });
    }
  }

  loadStatistics(): void {
    this.tagService.getStatistics().subscribe({
      next: (data) => {
        this.statistics = data;
      },
      error: (error) => {
        console.error('Error loading statistics:', error);
      }
    });
  }

  onSearch(): void {
    if (this.searchQuery.trim()) {
      this.loading = true;
      this.tagService.searchTags(this.searchQuery).subscribe({
        next: (data) => {
          this.tags = data;
          this.loading = false;
          // Expand all search results
          this.expandAllNodes(this.tags);
        },
        error: (error) => {
          console.error('Error searching tags:', error);
          this.loading = false;
        }
      });
    } else {
      this.loadTags();
    }
  }

  expandAllNodes(tags: XmlTag[]): void {
    tags.forEach(tag => {
      this.expandedNodes.add(tag.index);
      if (tag.children && tag.children.length > 0) {
        this.expandAllNodes(tag.children);
      }
    });
  }

  toggleExpand(index: string): void {
    if (this.expandedNodes.has(index)) {
      this.expandedNodes.delete(index);
    } else {
      this.expandedNodes.add(index);
    }
  }

  isExpanded(index: string): boolean {
    return this.expandedNodes.has(index);
  }

  // Tag selection logic with proper parent-child relationships
  onTagToggle(tag: XmlTag, event: Event): void {
    event.stopPropagation();
    
    console.log('Tag clicked:', {
      index: tag.index,
      name: tag.xmlTag,
      type: tag.type,
      selected: tag.selected,
      disabled: this.isCheckboxDisabled(tag)
    });
    
    // MANDATORY tags - System controlled, user cannot deselect
    // Checkboxes are disabled so this should never be called, but adding safeguard
    if (tag.type === TagType.MANDATORY) {
      console.warn('Attempted to toggle MANDATORY tag - blocked by system');
      event.preventDefault();
      return; // Silently block - controlled by system
    }

    // CONDITIONAL tags - Completely blocked by system
    // Checkboxes are disabled so this should never be called, but adding safeguard
    if (tag.type === TagType.CONDITIONAL) {
      console.warn('Attempted to toggle CONDITIONAL tag - blocked by system');
      event.preventDefault();
      return; // Silently block - not supported
    }

    // Only OPTIONAL tags can be toggled by user
    if (tag.type === TagType.OPTIONAL) {
      console.log('Toggling OPTIONAL tag');
      tag.selected = !tag.selected;
      
      if (tag.selected) {
        // When selecting an optional tag:
        // 1. Auto-select all its mandatory children (system-controlled)
        this.selectAllMandatoryChildren(tag);
        // 2. Auto-expand to show the children
        this.expandedNodes.add(tag.index);
        this.expandAllChildren(tag);
      } else {
        // When deselecting an optional tag:
        // Deselect ALL children (mandatory, optional, conditional)
        this.deselectAllChildren(tag);
      }
      
      // Refresh statistics
      this.loadStatistics();
    }
  }

  // Check if a tag has an optional or conditional ancestor
  hasOptionalOrConditionalAncestor(tag: XmlTag): boolean {
    // This would require parent references, which we don't have in the current structure
    // For now, we'll use a simpler approach: check if tag is at root level
    return this.isNestedTag(tag);
  }

  // Check if tag is nested (not at root level)
  isNestedTag(tag: XmlTag): boolean {
    // A tag is nested if its level > 0 or if we can find it in children
    return tag.level > 0;
  }

  // Select all mandatory children recursively
  selectAllMandatoryChildren(tag: XmlTag): void {
    if (tag.children) {
      console.log(`Checking children of ${tag.xmlTag}:`, tag.children.map(c => ({
        name: c.xmlTag,
        type: c.type,
        willSelect: c.type === TagType.MANDATORY
      })));
      
      tag.children.forEach(child => {
        if (child.type === TagType.MANDATORY) {
          console.log(`  ✅ Auto-selecting MANDATORY child: ${child.xmlTag} (${child.index})`);
          child.selected = true;
          // Recursively select mandatory descendants
          this.selectAllMandatoryChildren(child);
        } else if (child.type === TagType.OPTIONAL) {
          console.log(`  ⏭️  Skipping OPTIONAL child: ${child.xmlTag} (${child.index})`);
          // Don't auto-select optional children
        } else if (child.type === TagType.CONDITIONAL) {
          console.log(`  🚫 Skipping CONDITIONAL child: ${child.xmlTag} (${child.index})`);
          // Conditional children remain blocked
        }
      });
    }
  }

  // Expand all children recursively
  expandAllChildren(tag: XmlTag): void {
    if (tag.children && tag.children.length > 0) {
      tag.children.forEach(child => {
        this.expandedNodes.add(child.index);
        this.expandAllChildren(child);
      });
    }
  }

  deselectAllChildren(tag: XmlTag): void {
    if (tag.children) {
      console.log(`Deselecting all children of ${tag.xmlTag}`);
      tag.children.forEach(child => {
        console.log(`  ❌ Deselecting child: ${child.xmlTag} (${child.index}) - Type: ${child.type}`);
        // Deselect ALL children when parent optional tag is deselected
        child.selected = false;
        // Recursively deselect all descendants
        this.deselectAllChildren(child);
      });
    }
  }

  updateChildrenSelection(tag: XmlTag, selected: boolean): void {
    if (tag.children) {
      tag.children.forEach(child => {
        if (child.type !== TagType.MANDATORY && child.type !== TagType.CONDITIONAL) {
          child.selected = selected;
          this.updateChildrenSelection(child, selected);
        }
      });
    }
  }

  getSelectedIndices(tags: XmlTag[]): string[] {
    let indices: string[] = [];
    tags.forEach(tag => {
      if (tag.selected) {
        indices.push(tag.index);
      }
      if (tag.children && tag.children.length > 0) {
        indices = indices.concat(this.getSelectedIndices(tag.children));
      }
    });
    return indices;
  }

  getSelectedOptionalTags(): XmlTag[] {
    return this.getAllOptionalTags(this.tags).filter(tag => tag.selected);
  }

  getAllOptionalTags(tags: XmlTag[]): XmlTag[] {
    let optionalTags: XmlTag[] = [];
    tags.forEach(tag => {
      if (tag.type === TagType.OPTIONAL) {
        optionalTags.push(tag);
      }
      if (tag.children && tag.children.length > 0) {
        optionalTags = optionalTags.concat(this.getAllOptionalTags(tag.children));
      }
    });
    return optionalTags;
  }

  // XML Generation
  generateCombinations(): void {
    const selectedIndices = this.getSelectedIndices(this.tags);
    
    // Check for conditional tags
    const hasConditional = this.checkForConditionalTags(this.tags);
    if (hasConditional) {
      this.showMessage('Conditional tags are not supported in this version', 'error');
      return;
    }

    this.generating = true;
    this.generationResult = null;

    this.tagService.generateXmlCombinations({ selectedTagIndices: selectedIndices }).subscribe({
      next: (result) => {
        this.generationResult = result;
        this.generating = false;
        if (result.success) {
          this.showMessage(`Successfully generated ${result.totalCombinations} XML combinations in ${result.generationTimeMs}ms`, 'success');
        } else {
          this.showMessage(result.message, 'error');
        }
      },
      error: (error) => {
        console.error('Error generating XML combinations:', error);
        this.showMessage('Error generating XML combinations.', 'error');
        this.generating = false;
      }
    });
  }

  checkForConditionalTags(tags: XmlTag[]): boolean {
    for (const tag of tags) {
      if (tag.selected && tag.type === TagType.CONDITIONAL) {
        return true;
      }
      if (tag.children && tag.children.length > 0) {
        if (this.checkForConditionalTags(tag.children)) {
          return true;
        }
      }
    }
    return false;
  }

  viewCombination(combination: XmlCombination): void {
    this.selectedCombination = combination;
  }

  downloadCombination(combination: XmlCombination): void {
    const blob = new Blob([combination.xmlContent], { type: 'application/xml' });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `pacs008_combination_${combination.combinationNumber}.xml`;
    link.click();
    window.URL.revokeObjectURL(url);
    this.showMessage(`Downloaded combination ${combination.combinationNumber}`, 'success');
  }

  downloadAllCombinations(): void {
    if (!this.generationResult || !this.generationResult.combinations) return;

    this.generationResult.combinations.forEach((combination, index) => {
      setTimeout(() => {
        this.downloadCombination(combination);
      }, index * 100); // Stagger downloads
    });
  }

  async downloadAllReport(): Promise<void> {
    if (!this.generationResult || !this.generationResult.combinations || !this.tags) {
      this.showMessage('No data available to generate report.', 'error');
      return;
    }

    try {
      const workbook = new ExcelJS.Workbook();
      
      // Create Summary Sheet
      await this.createSummarySheet(workbook);
      
      // Create Detail Sheets for each combination
      for (const combination of this.generationResult.combinations) {
        await this.createDetailSheet(workbook, combination);
      }

      // Generate and download Excel file
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { 
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
      });
      const url = window.URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `XML_Generator_Report_${new Date().toISOString().split('T')[0]}.xlsx`;
      link.click();
      window.URL.revokeObjectURL(url);
      
      this.showMessage('Excel report generated and downloaded successfully!', 'success');
    } catch (error) {
      console.error('Error generating Excel report:', error);
      this.showMessage('Error generating Excel report. Please try again.', 'error');
    }
  }

  private async createSummarySheet(workbook: ExcelJS.Workbook): Promise<void> {
    const worksheet = workbook.addWorksheet('Summary');
    
    // Get selected optional tags
    const selectedOptionalTags = this.getSelectedOptionalTags();
    const selectedTagNames = selectedOptionalTags.map(tag => tag.xmlTag);
    const selectedTagIndices = selectedOptionalTags.map(tag => tag.index);
    const possibleCombinations = Math.pow(2, selectedOptionalTags.length);

    // Header Row 1: Column Headers
    const headerRow = worksheet.addRow(['Combination logic', 'Selected tags', 'Posible combination']);
    headerRow.font = { bold: true, size: 12 };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE0E0E0' }
    };
    headerRow.alignment = { horizontal: 'center', vertical: 'middle' };
    
    // Set column widths
    worksheet.getColumn(1).width = 20;
    worksheet.getColumn(2).width = 25;
    worksheet.getColumn(3).width = 20;

    // Data rows for selected tags
    selectedTagIndices.forEach((index, idx) => {
      const row = worksheet.addRow([index, selectedTagNames[idx], '']);
      // Style the selected tags text in blue
      row.getCell(2).font = { color: { argb: 'FF0000FF' }, name: 'Calibri' };
    });

    // Possible combination count row
    const combinationRow = worksheet.addRow(['', '', `2^${selectedOptionalTags.length}= ${possibleCombinations}`]);
    combinationRow.getCell(3).font = { bold: true };

    // Empty row
    worksheet.addRow([]);

    // Generated Combinations Header
    const combinationsHeader = worksheet.addRow([`Generated Combinations (${possibleCombinations})`]);
    combinationsHeader.getCell(1).font = { bold: true, size: 14, color: { argb: 'FF0000FF' } };
    combinationsHeader.getCell(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE6F3FF' }
    };
    worksheet.mergeCells(`A${combinationsHeader.number}:C${combinationsHeader.number}`);

    // List of combinations
    this.generationResult!.combinations.forEach((combination, index) => {
      const row = worksheet.addRow([`${index + 1}:`, combination.description, '']);
      row.getCell(2).font = { bold: false };
    });

    // Add borders to header
    headerRow.eachCell((cell) => {
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
    });
  }

  private async createDetailSheet(workbook: ExcelJS.Workbook, combination: XmlCombination): Promise<void> {
    // Create sheet name (max 31 characters)
    const sheetName = `Combination_${combination.combinationNumber}`.substring(0, 31);
    const worksheet = workbook.addWorksheet(sheetName);

    // Header: Combination #X With: ... (Yellow background)
    let headerText = `Combination #${combination.combinationNumber}`;
    if (combination.description && combination.description.startsWith('With: ')) {
      // Append the "With: ..." part from description
      headerText += ` ${combination.description}`;
    } else if (combination.includedOptionalTags && combination.includedOptionalTags.length > 0) {
      // Fallback: construct from includedOptionalTags if description doesn't have "With:"
      headerText += ` With: ${combination.includedOptionalTags.join(', ')}`;
    }
    const headerRow = worksheet.addRow([headerText]);
    headerRow.font = { bold: true, size: 14 };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFFFFF00' } // Yellow
    };
    headerRow.alignment = { horizontal: 'center', vertical: 'middle' };
    worksheet.mergeCells(`A${headerRow.number}:E${headerRow.number}`);
    
    // Empty row
    worksheet.addRow([]);

    // Column headers
    const columnHeaders = ['Message number', 'manadatory filed s', 'Optionl filed', 'confinal fileds', 'xml message'];
    const headerRow2 = worksheet.addRow(columnHeaders);
    headerRow2.font = { bold: true, size: 11 };
    headerRow2.alignment = { horizontal: 'center', vertical: 'middle' };

    // Color code headers
    const headerColors = [
      { argb: 'FFFFFFFF' }, // White - Message number
      { argb: 'FF90EE90' }, // Light Green - Mandatory fields
      { argb: 'FFADD8E6' }, // Light Blue - Optional fields
      { argb: 'FFFFE4B5' }, // Light Orange/Peach - Conditional fields
      { argb: 'FFFFFFE0' }  // Light Yellow - XML message
    ];

    headerRow2.eachCell((cell, colNumber) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: headerColors[colNumber - 1]
      };
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
    });

    // Set column widths
    worksheet.getColumn(1).width = 18;
    worksheet.getColumn(2).width = 25;
    worksheet.getColumn(3).width = 25;
    worksheet.getColumn(4).width = 25;
    worksheet.getColumn(5).width = 80;

    // Get tags used in this combination
    const usedTags = this.getTagsForCombination(combination);
    
    // Categorize tags
    const mandatoryFields = usedTags.filter(t => t.type === TagType.MANDATORY).map(t => t.xmlTag);
    const optionalFields = usedTags.filter(t => t.type === TagType.OPTIONAL).map(t => t.xmlTag);
    const conditionalFields = usedTags.filter(t => t.type === TagType.CONDITIONAL).map(t => t.xmlTag);

    // Create message row (typically one message per combination)
    const messageRow = worksheet.addRow([
      'Message 1',
      mandatoryFields.join(', '),
      optionalFields.join(', '),
      conditionalFields.join(', '),
      combination.xmlContent
    ]);

    // Highlight difference fields (included optional tags) in red in the optional fields cell
    this.highlightDifferenceFieldsInCell(messageRow.getCell(3), optionalFields, combination.includedOptionalTags);

    // Style the XML message cell
    messageRow.getCell(5).alignment = { 
      vertical: 'top', 
      wrapText: true 
    };
    messageRow.getCell(5).border = {
      top: { style: 'medium', color: { argb: 'FF006400' } }, // Dark green
      left: { style: 'medium', color: { argb: 'FF006400' } },
      bottom: { style: 'medium', color: { argb: 'FF006400' } },
      right: { style: 'medium', color: { argb: 'FF006400' } }
    };
    messageRow.getCell(5).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFF0F8F0' } // Very light green
    };

    // Add borders to all cells
    messageRow.eachCell((cell, colNumber) => {
      if (colNumber !== 5) {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' }
        };
      }
    });

    // Highlight differences in XML (tags that are unique to this combination)
    this.highlightXmlDifferences(worksheet, combination, messageRow.number);
  }

  private getTagsForCombination(combination: XmlCombination): XmlTag[] {
    const usedTags: XmlTag[] = [];
    
    // Get all selected indices (includes mandatory and optional)
    const allSelectedIndices = this.getSelectedIndices(this.tags);
    
    // Get tags that are included in this combination
    const includedOptionalTagNames = new Set(combination.includedOptionalTags);
    
    // Recursively collect tags that should be included in this combination
    const collectTags = (tags: XmlTag[], parentIncluded: boolean = false, isOptionalParent: boolean = false): void => {
      tags.forEach(tag => {
        let tagIncluded = false;
        let isOptional = false;
        
        if (tag.type === TagType.MANDATORY) {
          // Top-level mandatory tags (level 0) are always included
          if (tag.level === 0) {
            tagIncluded = true;
          }
          // Mandatory children of included optional parents are included
          else if (isOptionalParent && allSelectedIndices.includes(tag.index)) {
            tagIncluded = true;
          }
          // Other mandatory tags that are selected (not under optional)
          else if (allSelectedIndices.includes(tag.index) && tag.level === 0) {
            tagIncluded = true;
          }
        } else if (tag.type === TagType.OPTIONAL) {
          // Include if this optional tag is in the combination
          if (includedOptionalTagNames.has(tag.xmlTag)) {
            tagIncluded = true;
            isOptional = true;
          }
        }
        // Conditional tags are never included (not supported)
        
        if (tagIncluded) {
          usedTags.push(tag);
        }
        
        // Recursively process children with updated parent status
        if (tag.children && tag.children.length > 0) {
          collectTags(tag.children, tagIncluded, isOptional);
        }
      });
    };
    
    collectTags(this.tags);
    return usedTags;
  }

  private highlightXmlDifferences(worksheet: ExcelJS.Worksheet, combination: XmlCombination, rowNumber: number): void {
    // Find the XML cell
    const xmlCell = worksheet.getCell(rowNumber, 5);
    
    // Get the unique tags for this combination (these are the difference fields)
    const uniqueTags = combination.includedOptionalTags;
    
    if (uniqueTags.length === 0) {
      return; // No differences to highlight
    }

    const xmlContent = combination.xmlContent;
    
    // Create rich text array to format text with colors
    const richText: any[] = [];
    let currentIndex = 0;
    
    // Create a set for faster lookups
    const uniqueTagSet = new Set(uniqueTags);
    
    // Find all tag occurrences that should be highlighted
    // Pattern: <TagName> or </TagName> or <TagName />
    const tagPattern = /<(\/?)(\w+)(?:\s[^>]*)?\/?>/g;
    let match;
    const highlightRanges: Array<{start: number, end: number}> = [];
    
    // First pass: identify ranges to highlight
    while ((match = tagPattern.exec(xmlContent)) !== null) {
      const tagName = match[2];
      const startPos = match.index;
      const endPos = tagPattern.lastIndex;
      
      // Check if this tag is in our unique tags list
      if (uniqueTagSet.has(tagName)) {
        highlightRanges.push({ start: startPos, end: endPos });
        
        // Also highlight the content between opening and closing tags
        if (!match[1]) { // Opening tag (not closing)
          // Find the corresponding closing tag
          const closingTagPattern = new RegExp(`</${tagName}>`, 'g');
          closingTagPattern.lastIndex = endPos;
          const closingMatch = closingTagPattern.exec(xmlContent);
          
          if (closingMatch) {
            // Highlight the content between tags
            highlightRanges.push({ start: endPos, end: closingMatch.index });
            highlightRanges.push({ start: closingMatch.index, end: closingMatch.index + closingMatch[0].length });
          }
        }
      }
    }
    
    // Merge overlapping ranges
    highlightRanges.sort((a, b) => a.start - b.start);
    const mergedRanges: Array<{start: number, end: number}> = [];
    
    if (highlightRanges.length > 0) {
      let current = { ...highlightRanges[0] };
      for (let i = 1; i < highlightRanges.length; i++) {
        const next = highlightRanges[i];
        if (next.start <= current.end) {
          current.end = Math.max(current.end, next.end);
        } else {
          mergedRanges.push(current);
          current = { ...next };
        }
      }
      mergedRanges.push(current);
    }
    
    // Second pass: build rich text array
    if (mergedRanges.length > 0) {
      for (const range of mergedRanges) {
        // Add text before highlight (if any)
        if (range.start > currentIndex) {
          const textBefore = xmlContent.substring(currentIndex, range.start);
          if (textBefore) {
            richText.push({
              text: textBefore,
              font: { name: 'Courier New', size: 10 }
            });
          }
        }
        
        // Add highlighted text (red)
        const highlightText = xmlContent.substring(range.start, range.end);
        if (highlightText) {
          richText.push({
            text: highlightText,
            font: { name: 'Courier New', size: 10, color: { argb: 'FFFF0000' } } // Red color
          });
        }
        
        currentIndex = range.end;
      }
      
      // Add remaining text (if any)
      if (currentIndex < xmlContent.length) {
        const remainingText = xmlContent.substring(currentIndex);
        if (remainingText) {
          richText.push({
            text: remainingText,
            font: { name: 'Courier New', size: 10 }
          });
        }
      }
    } else {
      // No highlights found, create a single segment with default formatting
      richText.push({
        text: xmlContent,
        font: { name: 'Courier New', size: 10 }
      });
    }
    
    // Apply rich text to cell if we have segments
    if (richText.length > 0) {
      xmlCell.value = { richText: richText };
    }
    
    // Also add a note about the unique tags for reference
    xmlCell.note = `Unique tags in this combination (highlighted in red): ${uniqueTags.join(', ')}`;
  }

  private highlightDifferenceFieldsInCell(cell: ExcelJS.Cell, allOptionalFields: string[], differenceFields: string[]): void {
    if (differenceFields.length === 0 || allOptionalFields.length === 0) {
      return; // No differences to highlight
    }

    const differenceSet = new Set(differenceFields);
    const richText: any[] = [];

    // Build rich text by processing each field
    for (let i = 0; i < allOptionalFields.length; i++) {
      const field = allOptionalFields[i];
      const isDifference = differenceSet.has(field);
      const isLast = i === allOptionalFields.length - 1;
      
      // Add the field name
      if (isDifference) {
        // Highlight in red and bold
        richText.push({
          text: field,
          font: { name: 'Calibri', size: 11, color: { argb: 'FFFF0000' }, bold: true } // Red and bold
        });
      } else {
        // Normal text
        richText.push({
          text: field,
          font: { name: 'Calibri', size: 11 }
        });
      }

      // Add comma and space separator (except for last field)
      if (!isLast) {
        richText.push({
          text: ', ',
          font: { name: 'Calibri', size: 11 }
        });
      }
    }

    // Apply rich text to cell
    if (richText.length > 0) {
      cell.value = { richText: richText };
      // Add a note that shows on hover
      cell.note = `Difference fields (highlighted in red): ${differenceFields.join(', ')}`;
    }
  }

  resetWizard(): void {
    this.currentStep = 1;
    this.generationResult = null;
    this.selectedCombination = null;
    this.searchQuery = '';
    this.message = '';
    this.loadTags(); // This will auto-select top-level mandatory tags
    this.showMessage('Wizard reset. Mandatory tags are pre-selected for ISO 20022 compliance.', 'info');
  }

  showMessage(message: string, type: 'success' | 'error' | 'info'): void {
    this.message = message;
    this.messageType = type;
    setTimeout(() => {
      this.message = '';
    }, 5000);
  }

  getTagClass(type: TagType): string {
    switch (type) {
      case TagType.MANDATORY:
        return 'mandatory';
      case TagType.OPTIONAL:
        return 'optional';
      case TagType.CONDITIONAL:
        return 'conditional';
      default:
        return '';
    }
  }

  getIndentStyle(level: number): any {
    return {
      'padding-left': `${level * 20}px`
    };
  }

  getStepClass(step: number): string {
    if (step === this.currentStep) {
      return 'active';
    } else if (step < this.currentStep) {
      return 'completed';
    }
    return 'pending';
  }
}
