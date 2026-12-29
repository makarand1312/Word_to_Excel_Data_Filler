/**
 * Intelligent Excel-Word Data Extraction and Auto-Fill Platform
 * Frontend Reactive Application Controller
 */

function appData() {
  return {
    currentTab: 'dashboard',
    activeJobId: null,
    activeJobStatus: 'INIT',
    isLoading: false,
    loadingMessage: '',
    toast: { show: false, message: '', type: 'info' },

    // Dashboard stats
    recentJobs: [],
    stats: {
      totalJobs: 0,
      appliedJobs: 0,
      totalCellsUpdated: 0,
      integrityPassRate: '100%'
    },

    // Processing Mode: 'SWL Mapping' only
    scenarioName: 'SWL Mapping',
    sheetProcessingScopes: {},

    // Upload Workspace
    uploadedExcelName: null,
    uploadedExcelSize: null,
    uploadedWordFiles: [],
    isDraggingExcel: false,
    isDraggingWord: false,

    // Analysis Workspace
    excelAnalysis: null,
    wordAnalyses: [],
    selectedAnalysisSheet: null,
    selectedAnalysisWordDoc: null,

    // Stage A: Document-to-Worksheet Matches
    docSheetMatches: [],
    activeDocSheetMap: {},
    docSheetConfirmed: true,
    unmatchedDocuments: [],
    unmatchedWorksheets: [],
    uncertainMatches: [],

    // Stage B: Cell-Level Review Workspace
    equipmentSheetFilter: 'all',
    proposals: [],
    conflicts: [],
    unmatchedFields: [],
    reviewFilter: {
      sheet: 'all',
      status: 'all',
      confidence: 'all',
      search: ''
    },
    editModal: {
      show: false,
      proposalId: null,
      label: '',
      sheet: '',
      cell: '',
      proposedValue: '',
      isFormula: false
    },
    manualModal: {
      show: false,
      sheet: '',
      cell: '',
      label: '',
      proposedValue: ''
    },

    // Results Workspace
    verificationResult: null,
    appliedResult: null,

    init() {
      this.fetchJobs();
      this.fetchSystemStatus();
    },

    setTab(tab) {
      this.currentTab = tab;
      this.$nextTick(() => {
        if (window.lucide) {
          window.lucide.createIcons();
        }
      });
    },

    showNotification(msg, type = 'info') {
      this.toast.message = msg;
      this.toast.type = type;
      this.toast.show = true;
      setTimeout(() => {
        this.toast.show = false;
      }, 4000);
    },

    async fetchSystemStatus() {
      try {
        const res = await fetch('/api/status');
        const data = await res.json();
        console.log('System online:', data);
      } catch (e) {
        console.error('Status fetch failed', e);
      }
    },

    async fetchJobs() {
      try {
        const res = await fetch('/api/jobs');
        const data = await res.json();
        this.recentJobs = data.jobs || [];
        this.stats.totalJobs = this.recentJobs.length;
        this.stats.appliedJobs = this.recentJobs.filter(j => j.status === 'APPLIED').length;
        this.stats.totalCellsUpdated = this.recentJobs.reduce((acc, j) => acc + (j.approved_count || 0), 0);
      } catch (e) {
        console.error('Failed to fetch jobs', e);
      }
    },

    async startNewJob() {
      this.isLoading = true;
      this.loadingMessage = 'Initializing new isolated extraction job session...';
      try {
        const res = await fetch('/api/jobs', { method: 'POST' });
        const data = await res.json();
        this.activeJobId = data.job_id;
        this.activeJobStatus = 'CREATED';

        // Completely reset workspace state
        this.scenarioName = 'SWL Mapping';
        this.sheetProcessingScopes = {};
        this.uploadedExcelName = null;
        this.uploadedExcelSize = null;
        this.uploadedWordFiles = [];
        this.excelAnalysis = null;
        this.wordAnalyses = [];
        this.selectedAnalysisSheet = null;
        this.selectedAnalysisWordDoc = null;
        this.docSheetMatches = [];
        this.activeDocSheetMap = {};
        this.docSheetConfirmed = true;
        this.unmatchedDocuments = [];
        this.unmatchedWorksheets = [];
        this.uncertainMatches = [];
        this.proposals = [];
        this.conflicts = [];
        this.unmatchedFields = [];
        this.verificationResult = null;
        this.appliedResult = null;
        this.reviewFilter = {
          sheet: 'all',
          status: 'all',
          confidence: 'all',
          search: ''
        };

        // Reset file input elements if present in DOM
        if (this.$refs && this.$refs.excelInput) {
          this.$refs.excelInput.value = '';
        }
        if (this.$refs && this.$refs.wordInput) {
          this.$refs.wordInput.value = '';
        }

        // Prevent cross-session browser cache retention
        try {
          sessionStorage.removeItem('active_job_id');
          localStorage.removeItem('active_job_id');
        } catch (e) {}

        this.setTab('upload');
        this.showNotification(`New isolated job #${this.activeJobId} initialized`, 'success');
      } catch (e) {
        this.showNotification(`Failed to initialize job: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async resetCurrentWorkspace() {
      if (!this.activeJobId) {
        return this.startNewJob();
      }
      this.isLoading = true;
      this.loadingMessage = 'Clearing current workspace...';
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/reset`, { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          this.scenarioName = 'SWL Mapping';
          this.sheetProcessingScopes = {};
          this.uploadedExcelName = null;
          this.uploadedExcelSize = null;
          this.uploadedWordFiles = [];
          this.excelAnalysis = null;
          this.wordAnalyses = [];
          this.selectedAnalysisSheet = null;
          this.selectedAnalysisWordDoc = null;
          this.docSheetMatches = [];
          this.activeDocSheetMap = {};
          this.docSheetConfirmed = true;
          this.unmatchedDocuments = [];
          this.unmatchedWorksheets = [];
          this.uncertainMatches = [];
          this.proposals = [];
          this.conflicts = [];
          this.unmatchedFields = [];
          this.verificationResult = null;
          this.appliedResult = null;

          if (this.$refs && this.$refs.excelInput) {
            this.$refs.excelInput.value = '';
          }
          if (this.$refs && this.$refs.wordInput) {
            this.$refs.wordInput.value = '';
          }

          this.setTab('upload');
          this.showNotification('Workspace cleared. Ready for job uploads.', 'info');
        } else {
          this.showNotification(data.error || 'Failed to clear workspace', 'error');
        }
      } catch (e) {
        this.showNotification(`Reset failed: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async setScenario(newScenario) {
      this.scenarioName = newScenario;
      if (!this.activeJobId) return;
      this.isLoading = true;
      this.loadingMessage = `Setting scenario to ${newScenario}...`;
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/scenario`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ scenario_name: newScenario })
        });
        const data = await res.json();
        if (data.success) {
          this.scenarioName = data.scenario_name;
          this.sheetProcessingScopes = data.sheet_processing_scopes || {};
          this.showNotification(`Active Scenario: ${newScenario}`, 'success');
          if (this.uploadedExcelName && this.uploadedWordFiles.length > 0) {
            await this.triggerAnalysis();
          }
        } else {
          this.showNotification(data.error || 'Failed to set scenario', 'error');
        }
      } catch (e) {
        this.showNotification(`Error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async removeWordDoc(filename) {
      if (!this.activeJobId) return;
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/word-files/${encodeURIComponent(filename)}`, {
          method: 'DELETE'
        });
        const data = await res.json();
        if (data.success) {
          this.uploadedWordFiles = this.uploadedWordFiles.filter(w => w.name !== filename);
          // Invalidate intermediate mapping since input changed
          this.excelAnalysis = null;
          this.wordAnalyses = [];
          this.docSheetMatches = [];
          this.activeDocSheetMap = {};
          this.docSheetConfirmed = false;
          this.unmatchedDocuments = [];
          this.unmatchedWorksheets = [];
          this.uncertainMatches = [];
          this.proposals = [];
          this.showNotification(`Removed '${filename}'`, 'info');
        } else {
          this.showNotification(data.error || 'Failed to remove file', 'error');
        }
      } catch (e) {
        this.showNotification(`Removal failed: ${e.message}`, 'error');
      }
    },

    async resumeJob(jobId) {
      this.activeJobId = jobId;
      this.isLoading = true;
      this.loadingMessage = 'Loading job workspace...';
      try {
        const res = await fetch(`/api/jobs/${jobId}/audit-data`);
        const data = await res.json();
        this.scenarioName = 'SWL Mapping';
        this.sheetProcessingScopes = data.sheet_processing_scopes || {};
        this.uploadedExcelName = data.excel_filename;
        this.uploadedWordFiles = (data.word_filenames || []).map(f => ({ name: f }));
        this.proposals = data.mappings || [];
        this.conflicts = data.conflicts || [];
        this.unmatchedFields = data.unmatched_fields || [];
        this.verificationResult = data.verification;

        if (this.verificationResult) {
          this.setTab('results');
        } else if (this.proposals.length > 0) {
          this.setTab('review');
        } else {
          this.setTab('upload');
        }
      } catch (e) {
        this.showNotification(`Could not resume job: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async loadSampleData(dataset = 'swl_mapping') {
      if (!this.activeJobId) {
        await this.startNewJob();
      }
      this.isLoading = true;
      this.loadingMessage = 'Loading SWL Mapping sample files (Sr. No. and SWL fields)...';
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/load-sample?dataset=swl_mapping`, { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          this.scenarioName = 'SWL Mapping';
          this.uploadedExcelName = data.excel_filename;
          this.uploadedExcelSize = 'Document';
          this.uploadedWordFiles = data.word_filenames.map(name => ({ name, size: 'Document' }));
          this.showNotification('Loaded SWL Mapping sample files!', 'success');
          // Automatically trigger analysis
          await this.triggerAnalysis();
        } else {
          this.showNotification(data.error || 'Failed to load samples', 'error');
        }
      } catch (e) {
        this.showNotification(`Error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async handleExcelDrop(e) {
      this.isDraggingExcel = false;
      const files = e.dataTransfer ? e.dataTransfer.files : e.target.files;
      if (!files || files.length === 0) return;
      const file = files[0];
      if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xlsm')) {
        this.showNotification('Please upload a valid .xlsx or .xlsm file', 'warning');
        return;
      }
      await this.uploadExcel(file);
    },

    async uploadExcel(file) {
      if (!this.activeJobId) {
        await this.startNewJob();
      }
      this.isLoading = true;
      this.loadingMessage = `Uploading ${file.name}...`;
      const formData = new FormData();
      formData.append('excel_file', file);

      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/upload-excel`, {
          method: 'POST',
          body: formData
        });
        const data = await res.json();
        if (data.success) {
          this.uploadedExcelName = data.filename;
          this.uploadedExcelSize = (file.size / 1024).toFixed(1) + ' KB';
          this.showNotification(`Excel workbook '${data.filename}' uploaded`, 'success');
        } else {
          this.showNotification(data.error || 'Upload failed', 'error');
        }
      } catch (e) {
        this.showNotification(`Upload error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async handleWordDrop(e) {
      this.isDraggingWord = false;
      const files = e.dataTransfer ? e.dataTransfer.files : e.target.files;
      if (!files || files.length === 0) return;
      await this.uploadWordFiles(files);
    },

    async uploadWordFiles(fileList) {
      if (!this.activeJobId) {
        await this.startNewJob();
      }
      this.isLoading = true;
      this.loadingMessage = 'Uploading Word document(s)...';
      const formData = new FormData();
      let count = 0;
      for (let i = 0; i < fileList.length; i++) {
        const f = fileList[i];
        if (f.name.endsWith('.docx')) {
          formData.append('word_files', f);
          count++;
        }
      }

      if (count === 0) {
        this.showNotification('Only .docx files are supported', 'warning');
        this.isLoading = false;
        return;
      }

      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/upload-word`, {
          method: 'POST',
          body: formData
        });
        const data = await res.json();
        if (data.success) {
          data.filenames.forEach(fn => {
            if (!this.uploadedWordFiles.some(w => w.name === fn)) {
              this.uploadedWordFiles.push({ name: fn, size: 'Document' });
            }
          });
          this.showNotification(`Uploaded ${data.saved_count} Word document(s)`, 'success');
        } else {
          this.showNotification(data.error || 'Upload failed', 'error');
        }
      } catch (e) {
        this.showNotification(`Upload error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    async triggerAnalysis() {
      if (!this.activeJobId) return;
      this.isLoading = true;
      this.loadingMessage = `Analyzing documents under '${this.scenarioName}' scenario...`;
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/analyze`, { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          const a = data.analysis;
          if (a.scenario_name) {
            this.scenarioName = a.scenario_name;
          }
          this.sheetProcessingScopes = a.sheet_processing_scopes || {};
          this.excelAnalysis = a.excel_analysis;
          this.wordAnalyses = a.word_analyses;
          this.docSheetMatches = a.doc_sheet_matches || [];
          this.activeDocSheetMap = a.active_doc_sheet_map || {};
          this.unmatchedDocuments = a.unmatched_documents || [];
          this.unmatchedWorksheets = a.unmatched_worksheets || [];
          this.uncertainMatches = a.uncertain_matches || [];
          this.docSheetConfirmed = true;
          this.proposals = a.proposals;
          this.conflicts = a.conflicts;
          this.unmatchedFields = a.unmatched_fields;

          if (this.excelAnalysis && this.excelAnalysis.sheets.length > 0) {
            this.selectedAnalysisSheet = this.excelAnalysis.sheets[0].name;
          }
          if (this.wordAnalyses && this.wordAnalyses.length > 0) {
            this.selectedAnalysisWordDoc = this.wordAnalyses[0].file_name;
          }

          this.showNotification(`Analysis complete (${this.scenarioName}): ${a.summary.total_proposals} matches proposed across ${a.summary.sheets_count} worksheets`, 'success');
          this.setTab('review');
        } else {
          this.showNotification(data.error || 'Analysis failed', 'error');
        }
      } catch (e) {
        this.showNotification(`Analysis error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    // Stage A: Document-to-Worksheet Review Actions
    async confirmAllDocSheetMatches() {
      if (!this.activeJobId) return;
      this.docSheetMatches.forEach(m => {
        m.status = 'Confirmed';
        m.approved = true;
      });
      await this.saveDocSheetMatches(true);
      this.showNotification('Confirmed all document-to-worksheet pairs! SWL proposals ready for review.', 'success');
    },

    async confirmDocSheetMatch(match) {
      match.status = 'Confirmed';
      match.approved = true;
      await this.saveDocSheetMatches(this.docSheetMatches.every(m => m.approved));
    },

    async reassignDocSheet(docName, newSheet) {
      const m = this.docSheetMatches.find(x => x.doc_name === docName);
      if (m) {
        m.proposed_sheet = newSheet;
        m.status = 'Confirmed';
        m.approved = true;
      }
      await this.saveDocSheetMatches();
    },

    async saveDocSheetMatches(confirmed = null) {
      this.isLoading = true;
      this.loadingMessage = 'Updating document assignments and re-evaluating cell mappings...';
      try {
        const isConfirmed = confirmed !== null ? confirmed : this.docSheetConfirmed;
        const updates = this.docSheetMatches.map(m => ({
          doc_name: m.doc_name,
          proposed_sheet: m.proposed_sheet,
          processing_scope: 'SWL Mapping',
          approved: m.approved
        }));
        const res = await fetch(`/api/jobs/${this.activeJobId}/doc-sheet-matches`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ updates, confirmed: isConfirmed })
        });
        const data = await res.json();
        if (data.success) {
          this.docSheetMatches = data.doc_sheet_matches || [];
          this.activeDocSheetMap = data.active_doc_sheet_map || {};
          this.sheetProcessingScopes = data.sheet_processing_scopes || {};
          this.unmatchedDocuments = data.unmatched_documents || [];
          this.unmatchedWorksheets = data.unmatched_worksheets || [];
          this.uncertainMatches = data.uncertain_matches || [];
          this.docSheetConfirmed = Boolean(data.doc_sheet_confirmed);
          this.proposals = data.proposals || [];
          this.showNotification('Updated assignments and re-scoped cell mappings!', 'success');
        }
      } catch (e) {
        this.showNotification(`Error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    // Review Actions
    get filteredProposals() {
      return this.proposals.filter(p => {
        if (this.reviewFilter.sheet !== 'all' && p.sheet !== this.reviewFilter.sheet) {
          return false;
        }
        if (this.reviewFilter.status !== 'all') {
          if (this.reviewFilter.status === 'Approved' && !p.approved) return false;
          if (this.reviewFilter.status === 'Rejected' && p.status !== 'Rejected') return false;
          if (this.reviewFilter.status === 'Needs Review' && p.status !== 'Needs Review') return false;
          if (this.reviewFilter.status === 'Matched' && p.status !== 'Matched') return false;
        }
        if (this.reviewFilter.confidence !== 'all' && p.confidence_tier !== this.reviewFilter.confidence) {
          return false;
        }
        if (this.reviewFilter.search) {
          const s = this.reviewFilter.search.toLowerCase();
          const matchLabel = (p.label || '').toLowerCase().includes(s);
          const matchVal = (p.proposed_value || '').toLowerCase().includes(s);
          const matchCell = (p.cell || '').toLowerCase().includes(s);
          const matchDoc = (p.source_doc || '').toLowerCase().includes(s);
          if (!matchLabel && !matchVal && !matchCell && !matchDoc) return false;
        }
        return true;
      });
    },

    get uniqueSheets() {
      const set = new Set(this.proposals.map(p => p.sheet));
      return Array.from(set);
    },

    get approvedCount() {
      return this.proposals.filter(p => p.approved).length;
    },

    get highConfidenceCount() {
      return this.proposals.filter(p => p.confidence_tier === 'high').length;
    },

    get equipmentRecords() {
      const recordsMap = {};
      this.proposals.forEach(p => {
        const isSr = p.label && (p.label.toLowerCase().includes('sr. no') || p.label.toLowerCase().includes('serial'));
        const isSwl = p.label && (p.label.toLowerCase().includes('swl') || p.label.toLowerCase().includes('safe working'));
        if (!isSr && !isSwl) return;

        const itemMatch = (p.label || '').match(/(?:Item|Sr\.\s*No\.)\s*(\d+)/i) || (p.source_location || '').match(/#(\d+)/);
        const itemIdx = itemMatch ? itemMatch[1] : '1';
        const key = `${p.sheet}__item_${itemIdx}`;

        if (!recordsMap[key]) {
          recordsMap[key] = {
            id: key,
            item_no: itemIdx,
            sheet: p.sheet,
            source_doc: p.source_doc,
            source_location: p.source_location,
            method: p.method,
            confidence: p.confidence,
            warning: p.warning,
            sr_no_val: null,
            sr_no_cell: null,
            sr_no_approved: false,
            sr_proposal: null,
            swl_val: null,
            swl_cell: null,
            swl_approved: false,
            swl_proposal: null,
            status: 'Matched'
          };
        }

        const rec = recordsMap[key];
        if (p.warning) {
          rec.warning = (rec.warning ? rec.warning + ' | ' : '') + p.warning;
        }
        if (isSr) {
          rec.sr_no_val = p.proposed_value;
          rec.sr_no_cell = p.cell;
          rec.sr_no_approved = p.approved;
          rec.sr_proposal = p;
        } else if (isSwl) {
          rec.swl_val = p.proposed_value;
          rec.swl_cell = p.cell;
          rec.swl_approved = p.approved;
          rec.swl_proposal = p;
        }

        if (rec.sr_no_approved && rec.swl_approved) {
          rec.status = 'Approved';
        } else if (!rec.sr_no_approved && !rec.swl_approved) {
          rec.status = 'Pending';
        } else {
          rec.status = 'Partial';
        }
      });

      return Object.values(recordsMap);
    },

    get uniqueEquipmentSheets() {
      const set = new Set(this.equipmentRecords.map(r => r.sheet));
      return Array.from(set).filter(Boolean);
    },

    get filteredEquipmentRecords() {
      if (!this.equipmentSheetFilter || this.equipmentSheetFilter === 'all') {
        return this.equipmentRecords;
      }
      return this.equipmentRecords.filter(r => r.sheet === this.equipmentSheetFilter);
    },

    async toggleApproveEquipmentRecord(rec) {
      const updates = [];
      const newStatus = rec.status !== 'Approved';
      if (rec.sr_proposal) {
        rec.sr_proposal.approved = newStatus;
        rec.sr_proposal.status = newStatus ? 'Approved' : 'Needs Review';
        updates.push({ id: rec.sr_proposal.id, approved: newStatus });
      }
      if (rec.swl_proposal) {
        rec.swl_proposal.approved = newStatus;
        rec.swl_proposal.status = newStatus ? 'Approved' : 'Needs Review';
        updates.push({ id: rec.swl_proposal.id, approved: newStatus });
      }
      if (updates.length > 0) {
        await this.saveMappingsChanges(updates);
      }
    },

    async approveAllEquipmentRecords() {
      const updates = [];
      this.equipmentRecords.forEach(rec => {
        if (rec.sr_proposal) {
          rec.sr_proposal.approved = true;
          rec.sr_proposal.status = 'Approved';
          updates.push({ id: rec.sr_proposal.id, approved: true });
        }
        if (rec.swl_proposal) {
          rec.swl_proposal.approved = true;
          rec.swl_proposal.status = 'Approved';
          updates.push({ id: rec.swl_proposal.id, approved: true });
        }
      });
      if (updates.length > 0) {
        await this.saveMappingsChanges(updates);
        this.showNotification(`Approved all ${this.equipmentRecords.length} equipment records`, 'success');
      }
    },

    async toggleApprove(proposal) {
      proposal.approved = !proposal.approved;
      proposal.status = proposal.approved ? 'Approved' : 'Needs Review';
      await this.saveMappingsChanges([{ id: proposal.id, approved: proposal.approved }]);
    },

    async rejectProposal(proposal) {
      proposal.approved = false;
      proposal.status = 'Rejected';
      await this.saveMappingsChanges([{ id: proposal.id, rejected: true }]);
    },

    async approveAllHighConfidence() {
      const updates = [];
      this.proposals.forEach(p => {
        if (p.confidence_tier === 'high' && !p.is_formula && !p.has_conflict) {
          p.approved = true;
          p.status = 'Approved';
          updates.push({ id: p.id, approved: true });
        }
      });
      await this.saveMappingsChanges(updates);
      this.showNotification(`Approved ${updates.length} high-confidence fields`, 'success');
    },

    async approveAll() {
      const updates = [];
      this.proposals.forEach(p => {
        p.approved = true;
        p.status = 'Approved';
        updates.push({ id: p.id, approved: true });
      });
      await this.saveMappingsChanges(updates);
      this.showNotification(`Approved all ${updates.length} mappings`, 'success');
    },

    async rejectAll() {
      const updates = [];
      this.proposals.forEach(p => {
        p.approved = false;
        p.status = 'Rejected';
        updates.push({ id: p.id, rejected: true });
      });
      await this.saveMappingsChanges(updates);
      this.showNotification('Rejected all mappings', 'info');
    },

    openEditModal(proposal) {
      this.editModal.proposalId = proposal.id;
      this.editModal.label = proposal.label;
      this.editModal.sheet = proposal.sheet;
      this.editModal.cell = proposal.cell;
      this.editModal.proposedValue = proposal.proposed_value;
      this.editModal.isFormula = proposal.is_formula;
      this.editModal.show = true;
    },

    async saveModalEdit() {
      const p = this.proposals.find(item => item.id === this.editModal.proposalId);
      if (p) {
        p.proposed_value = this.editModal.proposedValue;
        p.cell = this.editModal.cell;
        p.sheet = this.editModal.sheet;
        p.status = 'Updated';
        p.approved = true;

        await this.saveMappingsChanges([{
          id: p.id,
          proposed_value: p.proposed_value,
          cell: p.cell,
          sheet: p.sheet,
          approved: true
        }]);
        this.showNotification(`Updated field '${p.label}'`, 'success');
      }
      this.editModal.show = false;
    },

    selectAlternative(proposal, alt) {
      proposal.proposed_value = alt.value;
      proposal.source_doc = alt.doc_name;
      proposal.source_location = alt.location;
      proposal.confidence = alt.confidence;
      proposal.method = `${alt.method} (Alt)`;
      proposal.status = 'Updated';
      proposal.approved = true;

      this.saveMappingsChanges([{
        id: proposal.id,
        proposed_value: alt.value,
        approved: true
      }]);
      this.showNotification(`Switched to alternative from ${alt.doc_name}`, 'info');
    },

    openManualModal() {
      this.manualModal.sheet = this.uniqueSheets[0] || 'Summary';
      this.manualModal.cell = 'B4';
      this.manualModal.label = '';
      this.manualModal.proposedValue = '';
      this.manualModal.show = true;
    },

    async saveManualMapping() {
      if (!this.manualModal.label || !this.manualModal.cell || !this.manualModal.proposedValue) {
        this.showNotification('Please fill all required manual mapping fields', 'warning');
        return;
      }
      const update = {
        action: 'create_manual',
        sheet: this.manualModal.sheet,
        cell: this.manualModal.cell.toUpperCase().trim(),
        label: this.manualModal.label.trim(),
        proposed_value: this.manualModal.proposedValue.trim()
      };
      await this.saveMappingsChanges([update]);
      this.manualModal.show = false;
      this.showNotification(`Manual mapping added for ${update.sheet}!${update.cell}`, 'success');
    },

    async saveMappingsChanges(updates) {
      if (!this.activeJobId || !updates.length) return;
      try {
        const res = await fetch(`/api/jobs/${this.activeJobId}/mappings`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ updates })
        });
        const data = await res.json();
        if (data.success) {
          this.proposals = data.proposals;
        } else {
          this.showNotification(data.error || 'Failed to update mapping approvals on server', 'error');
        }
      } catch (e) {
        console.error('Error saving mapping updates:', e);
        this.showNotification(`Error saving mapping updates: ${e.message}`, 'error');
      }
    },

    async applyModifications() {
      const approved = this.proposals.filter(p => p.approved);
      if (approved.length === 0) {
        this.showNotification('Please approve at least one mapping before applying', 'warning');
        return;
      }

      this.isLoading = true;
      this.loadingMessage = `Applying ${approved.length} approved updates with strict Excel formatting preservation...`;
      try {
        const payload = {
          frontend_approved_count: approved.length,
          approved_ids: approved.map(p => p.id),
          mappings: this.proposals.map(p => ({
            id: p.id,
            sheet: p.sheet,
            cell: p.cell,
            label: p.label,
            proposed_value: p.proposed_value,
            approved: Boolean(p.approved),
            status: p.status
          }))
        };
        const res = await fetch(`/api/jobs/${this.activeJobId}/apply`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await res.json();
        if (data.success) {
          this.appliedResult = data.result;
          this.verificationResult = data.result.verification;
          if (data.result && data.result.doc_sheet_proposals) {
            this.docSheetMatches = data.result.doc_sheet_proposals;
          }
          if (data.result && data.result.total_skipped > 0) {
            this.showNotification(`Workbook filled: ${data.result.total_applied} applied, ${data.result.total_skipped} skipped`, 'warning');
          } else {
            this.showNotification('Workbook successfully filled and verified!', 'success');
          }
          this.setTab('results');
          this.fetchJobs();
        } else {
          this.showNotification(data.error || 'Failed to apply modifications', 'error');
        }
      } catch (e) {
        this.showNotification(`Error: ${e.message}`, 'error');
      } finally {
        this.isLoading = false;
      }
    },

    downloadExcel() {
      if (!this.activeJobId) return;
      const url = `/api/jobs/${this.activeJobId}/download-excel`;
      if (window.__autofillDownload) {
        window.__autofillDownload(url);
        return;
      }
      window.location.href = url;
    },

    downloadAudit(format) {
      if (!this.activeJobId) return;
      const url = `/api/jobs/${this.activeJobId}/download-audit?format=${format}`;
      if (window.__autofillDownload) {
        window.__autofillDownload(url);
        return;
      }
      window.location.href = url;
    }
  };
}
