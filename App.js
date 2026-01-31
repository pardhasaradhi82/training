import { StatusBar } from 'expo-status-bar';
import { StyleSheet, Text, View, TouchableOpacity, ScrollView, Alert, ActivityIndicator, FlatList, Platform } from 'react-native';
import { useState, useMemo } from 'react';
import * as DocumentPicker from 'expo-document-picker';
import * as FileSystem from 'expo-file-system';
import Papa from 'papaparse';
import ExcelJS from 'exceljs';

export default function App() {
  const [selectedFile, setSelectedFile] = useState(null);
  const [fileContent, setFileContent] = useState(null);
  const [uploading, setUploading] = useState(false);
  const [uploadStatus, setUploadStatus] = useState('');
  const [trainingData, setTrainingData] = useState([]);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [actions, setActions] = useState([]);
  const [sentEmails, setSentEmails] = useState([]);
  const [emailCounter, setEmailCounter] = useState(0);
  const [actionCounter, setActionCounter] = useState(0);

  // Add action to log
  const logAction = (message, type = 'info') => {
    const timestamp = new Date().toLocaleTimeString();
    const action = {
      id: `action_${actionCounter}_${Date.now()}`,
      message,
      type, // 'info', 'success', 'warning', 'error'
      timestamp,
    };
    setActionCounter(prev => prev + 1);
    setActions(prev => [action, ...prev.slice(0, 49)]); // Keep last 50 actions
  };

  // Send email function
  const sendEmail = (recipient, recipientEmail, type, subject, body) => {
    const timestamp = new Date().toLocaleString();
    const emailRecord = {
      id: `email_${emailCounter}_${Date.now()}`,
      recipient,
      email: recipientEmail,
      type, // 'reminder', 'escalation', 'urgent'
      subject,
      body,
      timestamp,
      status: 'sent',
    };
    setEmailCounter(prev => prev + 1);
    setSentEmails(prev => [emailRecord, ...prev]);
    
    const typeEmoji = type === 'escalation' ? '⬆️' : type === 'urgent' ? '⚠️' : '📧';
    logAction(`${typeEmoji} Email sent to ${recipient} (${recipientEmail}): ${subject}`, 'success');
  };

  // Parse CSV data
  const parseFile = async (data, extension) => {
    // data: string (csv) | ArrayBuffer (web xlsx) | base64 string (native xlsx)
    try {
      if (extension === 'csv') {
        logAction('📊 Parsing CSV data with PapaParse...', 'info');
        const parsed = Papa.parse(data, { header: true, skipEmptyLines: true });
        logAction(`✓ Parsed ${parsed.data.length} rows (CSV)`, 'success');
        return parsed.data;
      }

      // XLS / XLSX using ExcelJS
      logAction('📊 Parsing XLS/XLSX file with ExcelJS...', 'info');
      const workbook = new ExcelJS.Workbook();
      
      // Load from buffer or base64
      if (data instanceof ArrayBuffer || ArrayBuffer.isView(data)) {
        await workbook.xlsx.load(data);
      } else if (typeof data === 'string') {
        // base64 string on native
        const buffer = Buffer.from(data, 'base64');
        await workbook.xlsx.load(buffer);
      } else {
        throw new Error('Unsupported data type for XLSX parsing');
      }

      // Get first sheet and convert to array of objects
      const worksheet = workbook.worksheets[0];
      if (!worksheet) {
        throw new Error('No worksheet found in file');
      }

      const json = [];
      let headerRow = null;
      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) {
          headerRow = row.values.slice(1); // skip first empty index
        } else if (headerRow) {
          const obj = {};
          row.values.slice(1).forEach((val, idx) => {
            obj[headerRow[idx]] = val || '';
          });
          json.push(obj);
        }
      });

      logAction(`✓ Parsed ${json.length} rows (XLSX)`, 'success');
      return json;
    } catch (err) {
      logAction(`❌ Parse error: ${err.message}`, 'error');
      throw err;
    }
  };

  // Calculate training status and escalation
  const analyzedData = useMemo(() => {
    if (trainingData.length === 0) return [];
    
    logAction('🔍 Analyzing training data...', 'info');
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    const analyzed = trainingData.map(record => {
      const requiredDate = record.Required_Completion_Date ? new Date(record.Required_Completion_Date) : null;
      const actualDate = record.Actual_Completion_Date ? new Date(record.Actual_Completion_Date) : null;
      const status = record.Status?.toLowerCase() || 'not started';

      let statusType = 'not-started';
      let isOverdue = false;
      let daysRemaining = null;
      let reminderLevel = 'none';

      if (status.includes('completed')) {
        statusType = 'completed';
      } else if (status === 'overdue') {
        statusType = 'overdue';
        isOverdue = true;
        daysRemaining = Math.floor((today - requiredDate) / (1000 * 60 * 60 * 24));
      } else if (status === 'not started' || status === 'not started') {
        if (requiredDate) {
          daysRemaining = Math.floor((requiredDate - today) / (1000 * 60 * 60 * 24));
          if (daysRemaining < 0) {
            statusType = 'overdue';
            isOverdue = true;
            daysRemaining = Math.abs(daysRemaining);
          } else if (daysRemaining <= 3) {
            reminderLevel = 'urgent';
          } else if (daysRemaining <= 7) {
            reminderLevel = 'warning';
          }
        }
      } else if (status === 'in progress') {
        statusType = 'in-progress';
        if (requiredDate) {
          daysRemaining = Math.floor((requiredDate - today) / (1000 * 60 * 60 * 24));
          if (daysRemaining < 0) {
            statusType = 'overdue';
            isOverdue = true;
            daysRemaining = Math.abs(daysRemaining);
          } else if (daysRemaining <= 3) {
            reminderLevel = 'urgent';
          }
        }
      }

      const escalationLevel = record.Escalation_Level?.toLowerCase() || 'none';

      return {
        ...record,
        statusType,
        isOverdue,
        daysRemaining,
        reminderLevel,
        escalationLevel,
        requiredDate,
        actualDate,
      };
    });

    logAction('✓ Analysis complete', 'success');
    return analyzed;
  }, [trainingData]);

  // Calculate statistics
  const stats = useMemo(() => {
    const total = analyzedData.length;
    const completed = analyzedData.filter(r => r.statusType === 'completed').length;
    const overdue = analyzedData.filter(r => r.isOverdue).length;
    const notStarted = analyzedData.filter(r => r.statusType === 'not-started').length;
    const inProgress = analyzedData.filter(r => r.statusType === 'in-progress').length;
    const needsReminder = analyzedData.filter(r => r.reminderLevel !== 'none').length;
    const escalated = analyzedData.filter(r => r.escalationLevel !== 'none').length;
    const emailsSent = sentEmails.length;

    if (total > 0) {
      logAction(`📈 Dashboard Updated: ${completed}/${total} completed, ${overdue} overdue, ${needsReminder} need reminders, ${emailsSent} emails sent`, 'info');
    }

    return {
      total,
      completed,
      overdue,
      notStarted,
      inProgress,
      completionRate: total > 0 ? ((completed / total) * 100).toFixed(1) : 0,
      needsReminder,
      escalated,
      emailsSent,
    };
  }, [analyzedData, sentEmails]);

  const pickDocument = async () => {
    try {
      setUploading(true);
      setUploadStatus('Opening file picker...');
      logAction('📂 File picker opened', 'info');

      const result = await DocumentPicker.getDocumentAsync({
        type: ['text/csv', 'application/vnd.ms-excel', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
      });

      if (result.canceled || !result.assets || result.assets.length === 0) {
        logAction('⛔ File selection cancelled', 'warning');
        setUploadStatus('');
        setUploading(false);
        return;
      }

      const asset = result.assets[0];
      let { uri, name, size } = asset;

      logAction(`✓ File selected: ${name} (${size ? (size / 1024).toFixed(2) : '?'} KB)`, 'success');
      console.log('File selected:', { uri, name, size });

      const validExtensions = ['csv', 'xls', 'xlsx'];
      const fileExtension = name.split('.').pop().toLowerCase();

      if (!validExtensions.includes(fileExtension)) {
        logAction(`❌ Invalid file type: ${fileExtension}`, 'error');
        Alert.alert('Invalid File', 'Please select a CSV, XLS, or XLSX file');
        setUploadStatus('');
        setUploading(false);
        return;
      }

      setUploadStatus('Processing file...');
      logAction('🔄 Reading file content...', 'info');

      let fileData = '';
      let finalUri = uri;

      // Check if running on web
      const isWeb = Platform.OS === 'web';

      if (isWeb) {
        // Web platform - use Fetch API
        try {
          logAction('🌐 Running on web - using Fetch API', 'info');
          const response = await fetch(uri);
          if (!response.ok) {
            throw new Error(`HTTP error! status: ${response.status}`);
          }
          if (fileExtension === 'csv') {
            fileData = await response.text();
          } else {
            fileData = await response.arrayBuffer();
          }
          logAction('✓ File read successfully from web', 'success');
        } catch (webError) {
          logAction(`❌ Web file read failed: ${webError.message}`, 'error');
          throw webError;
        }
      } else {
        // Native platform - use expo-file-system
        try {
          console.log('Attempting to read from original URI:', uri);
          if (fileExtension === 'csv') {
            fileData = await FileSystem.readAsStringAsync(uri);
          } else {
            // read as base64 for binary Excel files
            fileData = await FileSystem.readAsStringAsync(uri, { encoding: FileSystem.EncodingType.Base64 });
          }
          logAction('✓ File read successfully', 'success');
          console.log('Successfully read from original URI');
        } catch (error1) {
          logAction('⚠️ Direct read failed, trying cache method...', 'warning');
          console.log('Direct read failed, trying alternative method:', error1.message);

          try {
            const fileName = name.replace(/\s+/g, '_');
            const cacheUri = FileSystem.cacheDirectory + fileName;

            logAction('💾 Copying file to cache...', 'info');
            console.log('Copying file to cache:', cacheUri);
            await FileSystem.copyAsync({
              from: uri,
              to: cacheUri,
            });

            console.log('Reading from cache');
            fileData = await FileSystem.readAsStringAsync(cacheUri);
            finalUri = cacheUri;
            logAction('✓ File cached and read successfully', 'success');
            console.log('Successfully read from cache');
          } catch (error2) {
            logAction('⚠️ Cache method failed, trying UTF8 encoding...', 'warning');
            console.log('Cache method also failed:', error2.message);

            try {
              console.log('Trying with UTF8 encoding explicitly');
              fileData = await FileSystem.readAsStringAsync(uri, {
                encoding: 'utf8',
              });
              logAction('✓ File read with UTF8 encoding', 'success');
              console.log('Successfully read with UTF8 encoding');
            } catch (error3) {
              logAction(`❌ All read methods failed: ${error3.message}`, 'error');
              throw new Error(`Unable to read file: ${error3.message}`);
            }
          }
        }
      }

      if (!fileData || (typeof fileData === 'string' && fileData.trim().length === 0)) {
        logAction('❌ File is empty', 'error');
        throw new Error('File is empty or unreadable');
      }

      // Parse according to extension
      let parsedData = [];
      if (fileExtension === 'csv') {
        parsedData = await parseFile(fileData, 'csv');
      } else {
        parsedData = await parseFile(fileData, fileExtension);
      }

      if (parsedData.length === 0) {
        logAction('❌ No data records found', 'error');
        throw new Error('No valid data found in file');
      }

      setSelectedFile({
        uri: finalUri,
        name,
        size: size || fileData.length,
        extension: fileExtension,
      });

      setFileContent(fileData);
      setTrainingData(parsedData);
      setUploadStatus('');
      setActiveTab('dashboard');
      logAction('🎉 File upload complete! Switching to dashboard...', 'success');

      // Generate and send emails based on training status
      logAction('📧 Processing email notifications...', 'info');
      let emailsSent = 0;

      parsedData.forEach(record => {
        const status = record.Status?.toLowerCase() || 'not started';
        const managerEmail = record.Manager_Email;
        const managerName = record.Manager_Name;
        const employeeName = record.Employee_Name;
        const courseName = record.Training_Course;
        const dueDate = record.Required_Completion_Date;
        const escalationLevel = record.Escalation_Level?.toLowerCase() || 'none';

        // Send escalation emails
        if (escalationLevel !== 'none') {
          const subject = `⬆️ ESCALATION: Training Not Completed - ${employeeName}`;
          const body = `Manager ${managerName},\n\nThis is an escalation notice for incomplete training:\n\nEmployee: ${employeeName}\nCourse: ${courseName}\nDue Date: ${dueDate}\nEscalation Level: ${escalationLevel}\n\nImmediate action required.`;
          sendEmail(managerName, managerEmail, 'escalation', subject, body);
          emailsSent++;
        }

        // Send overdue reminders
        if (status === 'overdue' || status === 'not started') {
          const subject = `⚠️ URGENT: Training Overdue - ${employeeName}`;
          const body = `Manager ${managerName},\n\nThis is an urgent reminder:\n\nEmployee: ${employeeName}\nCourse: ${courseName}\nDue Date: ${dueDate}\nStatus: OVERDUE\n\nPlease ensure completion as soon as possible.`;
          sendEmail(managerName, managerEmail, 'urgent', subject, body);
          emailsSent++;
        }

        // Send regular reminders for upcoming deadlines
        if (status === 'not started' && !escalationLevel) {
          const subject = `📧 Reminder: Training Due Soon - ${employeeName}`;
          const body = `Manager ${managerName},\n\nReminder for upcoming training:\n\nEmployee: ${employeeName}\nCourse: ${courseName}\nDue Date: ${dueDate}\n\nPlease ensure timely completion.`;
          sendEmail(managerName, managerEmail, 'reminder', subject, body);
          emailsSent++;
        }
      });

      logAction(`✓ ${emailsSent} notification emails processed`, 'success');

      Alert.alert(
        '✓ File Uploaded Successfully',
        `File: ${name}\nRecords: ${parsedData.length}\nEmails Sent: ${emailsSent}\n\nTraining data loaded and analyzed`
      );
    } catch (error) {
      logAction(`❌ Error: ${error.message}`, 'error');
      console.error('Document pick error:', error);
      setUploadStatus('');
      Alert.alert('Upload Failed', `Error: ${error.message}\n\nPlease try again`);
    } finally {
      setUploading(false);
    }
  };

  const getStatusColor = (statusType) => {
    switch (statusType) {
      case 'completed':
        return '#4CAF50';
      case 'overdue':
        return '#F44336';
      case 'in-progress':
        return '#FF9800';
      case 'not-started':
        return '#9E9E9E';
      default:
        return '#757575';
    }
  };

  const getStatusLabel = (statusType) => {
    switch (statusType) {
      case 'completed':
        return 'Completed';
      case 'overdue':
        return 'Overdue';
      case 'in-progress':
        return 'In Progress';
      case 'not-started':
        return 'Not Started';
      default:
        return 'Unknown';
    }
  };

  const TrainingRecord = ({ record }) => {
    return (
    <View style={styles.recordCard}>
      <View style={styles.recordHeader}>
        <Text style={styles.recordName}>{record.Employee_Name}</Text>
        <View style={[styles.statusBadge, { backgroundColor: getStatusColor(record.statusType) }]}>
          <Text style={styles.statusBadgeText}>{getStatusLabel(record.statusType)}</Text>
        </View>
      </View>
      <Text style={styles.recordText}>ID: {record.Employee_ID}</Text>
      <Text style={styles.recordText}>Department: {record.Department}</Text>
      <Text style={styles.recordText}>Course: {record.Training_Course}</Text>
      <Text style={styles.recordText}>Manager: {record.Manager_Name}</Text>
      <Text style={styles.recordText}>Due: {record.Required_Completion_Date}</Text>
        {record.Actual_Completion_Date && <Text style={styles.recordText}>Completed: {record.Actual_Completion_Date}</Text>}
        {record.daysRemaining !== null && !record.isOverdue && <Text style={styles.recordText}>Days Remaining: {record.daysRemaining}</Text>}
        {record.isOverdue && <Text style={styles.overdueText}>Overdue by {record.daysRemaining} days</Text>}
      {record.reminderLevel !== 'none' && (
        <View style={[styles.reminderBadge, record.reminderLevel === 'urgent' && styles.urgentReminder]}>
            <Text style={styles.reminderText}>{record.reminderLevel === 'urgent' ? '⚠️ URGENT REMINDER' : '⏰ Reminder'}</Text>
        </View>
      )}
      {record.escalationLevel !== 'none' && (
        <View style={styles.escalationBadge}>
            <Text style={styles.escalationText}>⬆️ Escalation: {record.escalationLevel}</Text>
        </View>
      )}
    </View>
    );
  };

  return (
    <View style={styles.container}>
      <StatusBar barStyle="dark-content" backgroundColor="#fff" />

      <View style={styles.header}>
        <Text style={styles.headerTitle}>Training Completion Tracker</Text>
      </View>

      <ScrollView contentContainerStyle={styles.scrollContent}>
        {!selectedFile ? (
          <>
            <View style={styles.uploadSection}>
              <Text style={styles.uploadTitle}>Upload Training Data</Text>
              <Text style={styles.uploadSubtitle}>Select CSV or Excel file to track training completion</Text>

              <TouchableOpacity
                style={[styles.button, uploading && styles.buttonDisabled]}
                onPress={pickDocument}
                disabled={uploading}
              >
                {uploading ? (
                  <View style={styles.loadingContainer}>
                    <ActivityIndicator size="small" color="#fff" />
                    <Text style={styles.buttonText}>Uploading...</Text>
                  </View>
                ) : (
                  <Text style={styles.buttonText}>📁 Pick Excel File</Text>
                )}
              </TouchableOpacity>

              {uploadStatus !== '' && (
                <View style={styles.statusBox}>
                  <ActivityIndicator size="small" color="#1976D2" />
                  <Text style={styles.statusText}>{uploadStatus}</Text>
                </View>
              )}
            </View>
          </>
        ) : (
          <>
            <View style={styles.fileSection}>
              <View style={styles.fileHeader}>
                <View>
                  <Text style={styles.fileName}>{selectedFile.name}</Text>
                  <Text style={styles.fileDetails}>{analyzedData.length} records loaded</Text>
                </View>
                <TouchableOpacity
                  style={styles.reloadButton}
                  onPress={() => {
                    setSelectedFile(null);
                    setFileContent(null);
                    setTrainingData([]);
                    setActiveTab('dashboard');
                  }}
                >
                  <Text style={styles.reloadButtonText}>📁 New File</Text>
                </TouchableOpacity>
              </View>
            </View>

            {/* Tab Navigation */}
            <View style={styles.tabContainer}>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'dashboard' && styles.activeTab]}
                onPress={() => setActiveTab('dashboard')}
              >
                <Text style={[styles.tabText, activeTab === 'dashboard' && styles.activeTabText]}>Dashboard</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'overdue' && styles.activeTab]}
                onPress={() => setActiveTab('overdue')}
              >
                <Text style={[styles.tabText, activeTab === 'overdue' && styles.activeTabText]}>Overdue</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'reminders' && styles.activeTab]}
                onPress={() => setActiveTab('reminders')}
              >
                <Text style={[styles.tabText, activeTab === 'reminders' && styles.activeTabText]}>Reminders</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'all' && styles.activeTab]}
                onPress={() => setActiveTab('all')}
              >
                <Text style={[styles.tabText, activeTab === 'all' && styles.activeTabText]}>All Records</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'activity' && styles.activeTab]}
                onPress={() => setActiveTab('activity')}
              >
                <Text style={[styles.tabText, activeTab === 'activity' && styles.activeTabText]}>Activity</Text>
              </TouchableOpacity>
              <TouchableOpacity
                style={[styles.tab, activeTab === 'emails' && styles.activeTab]}
                onPress={() => setActiveTab('emails')}
              >
                <Text style={[styles.tabText, activeTab === 'emails' && styles.activeTabText]}>Emails ({sentEmails.length})</Text>
              </TouchableOpacity>
            </View>

            {/* Dashboard Tab */}
            {activeTab === 'dashboard' && (
              <View>
                <View style={styles.statsGrid}
                >
                  <View style={styles.statCard}>
                    <Text style={styles.statValue}>{stats.total}</Text>
                    <Text style={styles.statLabel}>Total Records</Text>
                  </View>
                  <View style={styles.statCard}>
                    <Text style={[styles.statValue, { color: '#4CAF50' }]}>{stats.completed}</Text>
                    <Text style={styles.statLabel}>Completed</Text>
                  </View>
                  <View style={styles.statCard}>
                    <Text style={[styles.statValue, { color: '#F44336' }]}>{stats.overdue}</Text>
                    <Text style={styles.statLabel}>Overdue</Text>
                  </View>
                  <View style={styles.statCard}>
                    <Text style={[styles.statValue, { color: '#9E9E9E' }]}>{stats.notStarted}</Text>
                    <Text style={styles.statLabel}>Not Started</Text>
                  </View>
                  <View style={styles.statCard}>
                    <Text style={[styles.statValue, { color: '#FF9800' }]}>{stats.inProgress}</Text>
                    <Text style={styles.statLabel}>In Progress</Text>
                  </View>
                </View>

                <View style={styles.breakdownRow}>
                  <Text style={styles.breakdownText}>
                    Breakdown: {stats.completed} completed + {stats.overdue} overdue + {stats.inProgress} in progress + {stats.notStarted} not started = {stats.total}
                  </Text>
                </View>

                <View style={styles.summaryCard}>
                  <Text style={styles.summaryTitle}>Completion Rate</Text>
                  <Text style={styles.summaryValue}>{stats.completionRate}%</Text>
                  <View style={styles.progressBar}>
                    <View style={[styles.progressFill, { width: `${stats.completionRate}%` }]} />
                  </View>
                </View>

                <View style={styles.summaryCard}>
                  <Text style={styles.summaryTitle}>⚠️ Critical Items</Text>
                  <Text style={styles.criticalText}>Overdue: {stats.overdue}</Text>
                  <Text style={styles.criticalText}>Needs Reminder: {stats.needsReminder}</Text>
                  <Text style={styles.criticalText}>Escalated: {stats.escalated}</Text>
                </View>

                <View style={styles.summaryCard}>
                  <Text style={styles.summaryTitle}>📧 Email Notifications</Text>
                  <Text style={styles.summaryValue}>{stats.emailsSent}</Text>
                  <Text style={styles.criticalText}>notification emails sent to managers</Text>
                </View>
              </View>
            )}

            {/* Overdue Tab */}
            {activeTab === 'overdue' && (
              <View>
                {analyzedData.filter(r => r.isOverdue).length > 0 ? (
                  analyzedData
                    .filter(r => r.isOverdue)
                    .map((record, index) => <TrainingRecord key={index} record={record} />)
                ) : (
                  <View style={styles.emptyState}>
                    <Text style={styles.emptyText}>✓ No overdue trainings!</Text>
                  </View>
                )}
              </View>
            )}

            {/* Reminders Tab */}
            {activeTab === 'reminders' && (
              <View>
                {analyzedData.filter(r => r.reminderLevel !== 'none').length > 0 ? (
                  analyzedData
                    .filter(r => r.reminderLevel !== 'none')
                    .map((record, index) => <TrainingRecord key={index} record={record} />)
                ) : (
                  <View style={styles.emptyState}>
                    <Text style={styles.emptyText}>✓ No reminders needed</Text>
                  </View>
                )}
              </View>
            )}

            {/* All Records Tab */}
            {activeTab === 'all' && (
              <View>
                {analyzedData.map((record, index) => (
                  <TrainingRecord key={index} record={record} />
                ))}
              </View>
            )}

            {/* Activity Log Tab */}
            {activeTab === 'activity' && (
              <View>
                <View style={styles.activityHeader}>
                  <Text style={styles.activityTitle}>Action Log</Text>
                  <Text style={styles.activityCount}>{actions.length} actions</Text>
                </View>
                {actions.length > 0 ? (
                  actions.map(action => (
                    <View key={action.id} style={[styles.activityItem, styles[`activity_${action.type}`]]}>
                      <View style={styles.activityContent}>
                        <Text style={styles.activityMessage}>{action.message}</Text>
                        <Text style={styles.activityTime}>{action.timestamp}</Text>
                      </View>
                      <View style={[styles.activityIndicator, styles[`indicator_${action.type}`]]} />
                    </View>
                  ))
                ) : (
                  <View style={styles.emptyState}>
                    <Text style={styles.emptyText}>No actions yet</Text>
                  </View>
                )}
              </View>
            )}

            {/* Email Notifications Tab */}
            {activeTab === 'emails' && (
              <View>
                <View style={styles.activityHeader}>
                  <Text style={styles.activityTitle}>Email Notifications</Text>
                  <Text style={styles.activityCount}>{sentEmails.length} emails</Text>
                </View>
                {sentEmails.length > 0 ? (
                  sentEmails.map(email => (
                    <View key={email.id} style={[styles.emailCard, styles[`emailType_${email.type}`]]}>
                      <View style={styles.emailHeader}>
                        <View style={styles.emailType}>
                          <Text style={styles.emailTypeText}>
                            {email.type === 'escalation' ? '⬆️ ESCALATION' : email.type === 'urgent' ? '⚠️ URGENT' : '📧 REMINDER'}
                          </Text>
                        </View>
                        <Text style={styles.emailTime}>{email.timestamp}</Text>
                      </View>

                      <View style={styles.emailContent}>
                        <Text style={styles.emailLabel}>To:</Text>
                        <Text style={styles.emailValue}>{email.recipient}</Text>
                        <Text style={styles.emailSubject}>{email.email}</Text>

                        <Text style={styles.emailLabel}>Subject:</Text>
                        <Text style={styles.emailSubject}>{email.subject}</Text>

                        <Text style={styles.emailLabel}>Message:</Text>
                        <Text style={styles.emailBody}>{email.body}</Text>

                        <View style={styles.emailStatus}>
                          <Text style={styles.emailStatusText}>✓ {email.status.toUpperCase()}</Text>
                        </View>
                      </View>
                    </View>
                  ))
                ) : (
                  <View style={styles.emptyState}>
                    <Text style={styles.emptyText}>No emails sent yet</Text>
                  </View>
                )}
              </View>
            )}
          </>
        )}
      </ScrollView>
    </View>
  );
}

const styles = StyleSheet.create({
  container: {
    flex: 1,
    backgroundColor: '#f5f5f5',
  },
  header: {
    backgroundColor: '#1976D2',
    paddingVertical: 20,
    paddingHorizontal: 16,
    paddingTop: 40,
  },
  headerTitle: {
    fontSize: 24,
    fontWeight: 'bold',
    color: '#fff',
  },
  scrollContent: {
    padding: 16,
    paddingBottom: 30,
  },
  uploadSection: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 24,
    alignItems: 'center',
    marginBottom: 20,
  },
  uploadTitle: {
    fontSize: 20,
    fontWeight: 'bold',
    marginBottom: 8,
    color: '#333',
  },
  uploadSubtitle: {
    fontSize: 14,
    color: '#666',
    marginBottom: 20,
  },
  button: {
    backgroundColor: '#1976D2',
    paddingHorizontal: 30,
    paddingVertical: 15,
    borderRadius: 8,
    marginBottom: 16,
    minWidth: 200,
    alignItems: 'center',
    justifyContent: 'center',
  },
  buttonDisabled: {
    backgroundColor: '#CCCCCC',
    opacity: 0.6,
  },
  loadingContainer: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'center',
  },
  buttonText: {
    color: '#fff',
    fontSize: 16,
    fontWeight: '600',
    marginLeft: 8,
  },
  statusBox: {
    backgroundColor: '#E3F2FD',
    padding: 12,
    borderRadius: 8,
    width: '100%',
    borderLeftWidth: 4,
    borderLeftColor: '#1976D2',
    flexDirection: 'row',
    alignItems: 'center',
  },
  statusText: {
    fontSize: 14,
    color: '#1976D2',
    fontWeight: '500',
    marginLeft: 10,
    flex: 1,
  },
  fileSection: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 16,
    marginBottom: 16,
  },
  fileHeader: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  fileName: {
    fontSize: 16,
    fontWeight: '600',
    color: '#333',
  },
  fileDetails: {
    fontSize: 12,
    color: '#666',
    marginTop: 4,
  },
  reloadButton: {
    backgroundColor: '#E3F2FD',
    paddingHorizontal: 12,
    paddingVertical: 8,
    borderRadius: 6,
  },
  reloadButtonText: {
    color: '#1976D2',
    fontWeight: '600',
    fontSize: 12,
  },
  tabContainer: {
    flexDirection: 'row',
    backgroundColor: '#fff',
    borderRadius: 12,
    marginBottom: 16,
    padding: 4,
  },
  tab: {
    flex: 1,
    paddingVertical: 12,
    alignItems: 'center',
    borderRadius: 8,
  },
  activeTab: {
    backgroundColor: '#1976D2',
  },
  tabText: {
    fontSize: 12,
    fontWeight: '600',
    color: '#666',
  },
  activeTabText: {
    color: '#fff',
  },
  statsGrid: {
    flexDirection: 'row',
    flexWrap: 'wrap',
    justifyContent: 'space-between',
    marginBottom: 16,
  },
  statCard: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 16,
    width: '30%',
    alignItems: 'center',
    marginBottom: 12,
  },
  statValue: {
    fontSize: 28,
    fontWeight: 'bold',
    color: '#1976D2',
  },
  statLabel: {
    fontSize: 12,
    color: '#666',
    marginTop: 8,
  },
  summaryCard: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 16,
    marginBottom: 16,
  },
  summaryTitle: {
    fontSize: 16,
    fontWeight: '600',
    color: '#333',
    marginBottom: 12,
  },
  summaryValue: {
    fontSize: 32,
    fontWeight: 'bold',
    color: '#1976D2',
    marginBottom: 12,
  },
  progressBar: {
    backgroundColor: '#E0E0E0',
    borderRadius: 8,
    height: 8,
    overflow: 'hidden',
  },
  progressFill: {
    backgroundColor: '#4CAF50',
    height: '100%',
  },
  criticalText: {
    fontSize: 14,
    color: '#666',
    marginVertical: 6,
  },
  recordCard: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 16,
    marginBottom: 12,
    borderLeftWidth: 4,
    borderLeftColor: '#1976D2',
  },
  recordHeader: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 12,
  },
  recordName: {
    fontSize: 16,
    fontWeight: 'bold',
    color: '#333',
    flex: 1,
  },
  statusBadge: {
    paddingHorizontal: 12,
    paddingVertical: 6,
    borderRadius: 6,
  },
  statusBadgeText: {
    color: '#fff',
    fontWeight: '600',
    fontSize: 11,
  },
  recordText: {
    fontSize: 12,
    color: '#666',
    marginVertical: 4,
  },
  overdueText: {
    fontSize: 12,
    color: '#F44336',
    fontWeight: '600',
    marginVertical: 8,
  },
  reminderBadge: {
    backgroundColor: '#FFF3E0',
    borderLeftWidth: 3,
    borderLeftColor: '#FF9800',
    padding: 8,
    borderRadius: 4,
    marginTop: 8,
  },
  urgentReminder: {
    backgroundColor: '#FFEBEE',
    borderLeftColor: '#F44336',
  },
  reminderText: {
    fontSize: 12,
    fontWeight: '600',
    color: '#D84315',
  },
  escalationBadge: {
    backgroundColor: '#F3E5F5',
    borderLeftWidth: 3,
    borderLeftColor: '#9C27B0',
    padding: 8,
    borderRadius: 4,
    marginTop: 8,
  },
  escalationText: {
    fontSize: 12,
    fontWeight: '600',
    color: '#6A1B9A',
  },
  emptyState: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 32,
    alignItems: 'center',
  },
  emptyText: {
    fontSize: 16,
    fontWeight: '600',
    color: '#4CAF50',
  },
  breakdownRow: {
    marginTop: 8,
    marginBottom: 12,
    paddingHorizontal: 8,
  },
  breakdownText: {
    fontSize: 13,
    color: '#555',
    textAlign: 'center',
  },
  activityHeader: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 16,
    backgroundColor: '#fff',
    padding: 16,
    borderRadius: 12,
  },
  activityTitle: {
    fontSize: 18,
    fontWeight: 'bold',
    color: '#333',
  },
  activityCount: {
    fontSize: 14,
    fontWeight: '600',
    color: '#1976D2',
    backgroundColor: '#E3F2FD',
    paddingHorizontal: 12,
    paddingVertical: 6,
    borderRadius: 20,
  },
  activityItem: {
    flexDirection: 'row',
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 12,
    marginBottom: 8,
    alignItems: 'center',
    borderLeftWidth: 4,
  },
  activity_info: {
    borderLeftColor: '#2196F3',
    backgroundColor: '#F0F7FF',
  },
  activity_success: {
    borderLeftColor: '#4CAF50',
    backgroundColor: '#F0F8F5',
  },
  activity_warning: {
    borderLeftColor: '#FF9800',
    backgroundColor: '#FFF8F0',
  },
  activity_error: {
    borderLeftColor: '#F44336',
    backgroundColor: '#FFF0F0',
  },
  activityContent: {
    flex: 1,
  },
  activityMessage: {
    fontSize: 13,
    fontWeight: '600',
    color: '#333',
    marginBottom: 4,
  },
  activityTime: {
    fontSize: 11,
    color: '#999',
  },
  activityIndicator: {
    width: 8,
    height: 8,
    borderRadius: 4,
    marginLeft: 12,
  },
  indicator_info: {
    backgroundColor: '#2196F3',
  },
  indicator_success: {
    backgroundColor: '#4CAF50',
  },
  indicator_warning: {
    backgroundColor: '#FF9800',
  },
  indicator_error: {
    backgroundColor: '#F44336',
  },
  emailCard: {
    backgroundColor: '#fff',
    borderRadius: 12,
    padding: 16,
    marginBottom: 12,
    borderLeftWidth: 4,
  },
  emailType_escalation: {
    borderLeftColor: '#9C27B0',
    backgroundColor: '#F3E5F5',
  },
  emailType_urgent: {
    borderLeftColor: '#F44336',
    backgroundColor: '#FFEBEE',
  },
  emailType_reminder: {
    borderLeftColor: '#2196F3',
    backgroundColor: '#E3F2FD',
  },
  emailHeader: {
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: 12,
    paddingBottom: 12,
    borderBottomWidth: 1,
    borderBottomColor: '#E0E0E0',
  },
  emailType: {
    paddingHorizontal: 12,
    paddingVertical: 6,
    borderRadius: 6,
    backgroundColor: 'rgba(0,0,0,0.05)',
  },
  emailTypeText: {
    fontSize: 12,
    fontWeight: 'bold',
    color: '#333',
  },
  emailTime: {
    fontSize: 11,
    color: '#999',
  },
  emailContent: {
    paddingVertical: 8,
  },
  emailLabel: {
    fontSize: 12,
    fontWeight: 'bold',
    color: '#333',
    marginTop: 10,
    marginBottom: 4,
  },
  emailValue: {
    fontSize: 14,
    fontWeight: '600',
    color: '#1976D2',
    marginBottom: 4,
  },
  emailSubject: {
    fontSize: 13,
    color: '#555',
    fontWeight: '500',
    marginBottom: 8,
  },
  emailBody: {
    fontSize: 12,
    color: '#666',
    lineHeight: 18,
    marginVertical: 8,
    backgroundColor: 'rgba(0,0,0,0.02)',
    padding: 10,
    borderRadius: 6,
    fontFamily: Platform.OS === 'web' ? 'monospace' : undefined,
  },
  emailStatus: {
    backgroundColor: '#E8F5E9',
    paddingHorizontal: 12,
    paddingVertical: 8,
    borderRadius: 6,
    marginTop: 12,
    alignItems: 'center',
  },
  emailStatusText: {
    fontSize: 12,
    fontWeight: '600',
    color: '#2E7D32',
  },
});
