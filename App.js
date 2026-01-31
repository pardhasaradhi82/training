import { StatusBar } from 'expo-status-bar';
import { StyleSheet, Text, View, TouchableOpacity, ScrollView, Alert, ActivityIndicator, FlatList, Platform } from 'react-native';
import { useState, useMemo } from 'react';
import * as DocumentPicker from 'expo-document-picker';
import * as FileSystem from 'expo-file-system';

export default function App() {
  const [selectedFile, setSelectedFile] = useState(null);
  const [fileContent, setFileContent] = useState(null);
  const [uploading, setUploading] = useState(false);
  const [uploadStatus, setUploadStatus] = useState('');
  const [trainingData, setTrainingData] = useState([]);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [actions, setActions] = useState([]);

  // Add action to log
  const logAction = (message, type = 'info') => {
    const timestamp = new Date().toLocaleTimeString();
    const action = {
      id: Date.now(),
      message,
      type, // 'info', 'success', 'warning', 'error'
      timestamp,
    };
    setActions(prev => [action, ...prev.slice(0, 49)]); // Keep last 50 actions
  };

  // Parse CSV data
  const parseCSV = (csv) => {
    logAction('📊 Parsing CSV data...', 'info');
    const lines = csv.trim().split('\n');
    if (lines.length < 2) {
      logAction('❌ CSV parsing failed: No data rows found', 'error');
      return [];
    }

    const headers = lines[0].split(',').map(h => h.trim());
    logAction(`✓ Found ${headers.length} columns`, 'success');
    
    const data = [];

    for (let i = 1; i < lines.length; i++) {
      const values = lines[i].split(',').map(v => v.trim());
      const obj = {};

      headers.forEach((header, index) => {
        obj[header] = values[index] || '';
      });

      data.push(obj);
    }

    logAction(`✓ Successfully parsed ${data.length} training records`, 'success');
    return data;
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

    if (total > 0) {
      logAction(`📈 Dashboard Updated: ${completed}/${total} completed, ${overdue} overdue, ${needsReminder} need reminders`, 'info');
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
    };
  }, [analyzedData]);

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
          fileData = await response.text();
          logAction('✓ File read successfully from web', 'success');
        } catch (webError) {
          logAction(`❌ Web file read failed: ${webError.message}`, 'error');
          throw webError;
        }
      } else {
        // Native platform - use expo-file-system
        try {
          console.log('Attempting to read from original URI:', uri);
          fileData = await FileSystem.readAsStringAsync(uri);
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

      if (!fileData || fileData.trim().length === 0) {
        logAction('❌ File is empty', 'error');
        throw new Error('File is empty or unreadable');
      }

      logAction(`📝 File size: ${(fileData.length / 1024).toFixed(2)} KB`, 'info');

      const parsedData = parseCSV(fileData);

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

      Alert.alert(
        '✓ File Uploaded Successfully',
        `File: ${name}\nRecords: ${parsedData.length}\n\nTraining data loaded and analyzed`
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

  const TrainingRecord = ({ record }) => (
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

      {record.Actual_Completion_Date && (
        <Text style={styles.recordText}>Completed: {record.Actual_Completion_Date}</Text>
      )}

      {record.daysRemaining !== null && !record.isOverdue && (
        <Text style={styles.recordText}>Days Remaining: {record.daysRemaining}</Text>
      )}

      {record.isOverdue && (
        <Text style={styles.overdueText}>Overdue by {record.daysRemaining} days</Text>
      )}

      {record.reminderLevel !== 'none' && (
        <View style={[styles.reminderBadge, record.reminderLevel === 'urgent' && styles.urgentReminder]}>
          <Text style={styles.reminderText}>
            {record.reminderLevel === 'urgent' ? '⚠️ URGENT REMINDER' : '⏰ Reminder'}
          </Text>
        </View>
      )}

      {record.escalationLevel !== 'none' && (
        <View style={styles.escalationBadge}>
          <Text style={styles.escalationText}>⬆️ Escalation: {record.escalationLevel}</Text>
        </View>
      )}
    </View>
  );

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
            </View>

            {/* Dashboard Tab */}
            {activeTab === 'dashboard' && (
              <View>
                <View style={styles.statsGrid}>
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
                    <Text style={[styles.statValue, { color: '#FF9800' }]}>{stats.inProgress}</Text>
                    <Text style={styles.statLabel}>In Progress</Text>
                  </View>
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
    width: '48%',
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
});
