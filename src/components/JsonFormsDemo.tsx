import { FC, useMemo, useState, useEffect } from 'react';
import { JsonForms } from '@jsonforms/react';
import Grid from '@mui/material/Grid';
import Button from '@mui/material/Button';
import Typography from '@mui/material/Typography';
import Alert from '@mui/material/Alert';
import Snackbar from '@mui/material/Snackbar';
import {
  materialCells,
  materialRenderers,
} from '@jsonforms/material-renderers';
// import * as XLSX from 'xlsx';
// import { saveAs } from 'file-saver';
import schema from '../schema.json';
import uischema from '../uischema.json';

// Backend API configuration
const API_BASE_URL = 'http://localhost:5000';

const classes = {
  container: {
    padding: '1em',
    width: '100%',
  },
  title: {
    textAlign: 'center',
    padding: '0.25em',
  },
  dataContent: {
    display: 'flex',
    justifyContent: 'center',
    borderRadius: '0.25em',
    backgroundColor: '#cecece',
    marginBottom: '1rem',
  },
  resetButton: {
    margin: 'auto !important',
    display: 'block !important',
  },
  demoform: {
    margin: 'auto',
    padding: '1rem',
  },
  buttonContainer: {
    display: 'flex',
    gap: '1rem',
    justifyContent: 'center',
    marginTop: '1rem',
  },
};

const initialData = {};

export const JsonFormsDemo: FC = () => {
  const [data, setData] = useState<object>(initialData);
  const [loading, setLoading] = useState(false);
  const [backendStatus, setBackendStatus] = useState<string>('');
  const [excelInfo, setExcelInfo] = useState<any>(null);
  const [notification, setNotification] = useState<{
    open: boolean;
    message: string;
    severity: 'success' | 'error' | 'info';
  }>({
    open: false,
    message: '',
    severity: 'info',
  });

  const stringifiedData = useMemo(() => JSON.stringify(data, null, 2), [data]);

  // Check backend connection on component mount
  useEffect(() => {
    checkBackendConnection();
    getExcelInfo();
  }, []);

  const checkBackendConnection = async () => {
    try {
      const response = await fetch(`${API_BASE_URL}/health`);
      if (response.ok) {
        const result = await response.json();
        setBackendStatus('Connected ✅');
        console.log('Backend connected:', result);
      } else {
        setBackendStatus('Backend Error ❌');
      }
    } catch (error) {
      setBackendStatus('Backend Offline ❌');
      console.error('Backend connection failed:', error);
    }
  };

  const getExcelInfo = async () => {
    try {
      const response = await fetch(`${API_BASE_URL}/api/excel-info`);
      if (response.ok) {
        const result = await response.json();
        setExcelInfo(result.excelFile);
      }
    } catch (error) {
      console.error('Failed to get Excel info:', error);
    }
  };

  const showNotification = (message: string, severity: 'success' | 'error' | 'info') => {
    setNotification({
      open: true,
      message,
      severity,
    });
  };

  const clearData = () => {
    setData({});
    showNotification('Data cleared successfully', 'info');
  };

  // Submit form data to backend
  const submitToBackend = async () => {
    if (Object.keys(data).length === 0) {
      showNotification('No data to submit', 'error');
      return;
    }

    setLoading(true);
    try {
      const response = await fetch(`${API_BASE_URL}/api/submit-form`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify(data),
      });

      const result = await response.json();

      if (response.ok) {
        showNotification('Form data automatically saved to Excel!', 'success');
        console.log('Submission result:', result);
        // Refresh Excel info after successful submission
        getExcelInfo();
      } else {
        showNotification(`Submission failed: ${result.message}`, 'error');
      }
    } catch (error) {
      console.error('Submission error:', error);
      showNotification('Network error - check if backend is running', 'error');
    } finally {
      setLoading(false);
    }
  };

  // Load form data from backend
  const loadFromBackend = async () => {
    setLoading(true);
    try {
      const response = await fetch(`${API_BASE_URL}/api/form-data`);
      const result = await response.json();

      if (response.ok && result.success) {
        setData(result.data.fields || {});
        showNotification('Data loaded from backend', 'success');
      } else {
        showNotification(`Load failed: ${result.message}`, 'error');
      }
    } catch (error) {
      console.error('Load error:', error);
      showNotification('Network error - check if backend is running', 'error');
    } finally {
      setLoading(false);
    }
  };

  // Export to Excel (existing functionality)
  const exportToExcel = () => {
    if (Object.keys(data).length === 0) {
      showNotification('No data to export', 'error');
      return;
    }

    const worksheet = XLSX.utils.json_to_sheet([data]);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Form Data');
    const excelBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([excelBuffer], { type: 'application/octet-stream' });
    saveAs(blob, `form-data-${Date.now()}.xlsx`);
    showNotification('Excel file exported successfully!', 'success');
  };

  return (
    <>
      <Grid
        container
        justifyContent={'center'}
        spacing={1}
        style={classes.container}
      >
        {/* Backend Status */}
        <Grid item xs={12}>
          <Alert
            severity={backendStatus.includes('✅') ? 'success' : 'error'}
            style={{ marginBottom: '1rem' }}
          >
            Backend Status: {backendStatus}
            {!backendStatus.includes('✅') && (
              <span>
                {' '}
                - Make sure your backend server is running on port 5000
              </span>
            )}
          </Alert>
        </Grid>

        <Grid item sm={6}>
          <Typography variant={'h4'}>Bound data</Typography>
          <div style={classes.dataContent}>
            <pre id="boundData">{stringifiedData}</pre>
          </div>
          <div style={classes.buttonContainer}>
            <Button
              onClick={clearData}
              color="primary"
              variant="contained"
              data-testid="clear-data"
              disabled={loading}
            >
              Clear data
            </Button>
            <Button
              onClick={exportToExcel}
              color="secondary"
              variant="contained"
              disabled={loading || Object.keys(data).length === 0}
            >
              Export to Excel
            </Button>
          </div>

          {/* Backend Integration Buttons */}
          <div style={classes.buttonContainer}>
            <Button
              onClick={submitToBackend}
              color="success"
              variant="contained"
              disabled={loading || Object.keys(data).length === 0}
            >
              {loading ? 'Submitting...' : 'Submit to Backend'}
            </Button>
            <Button
              onClick={loadFromBackend}
              color="info"
              variant="contained"
              disabled={loading}
            >
              {loading ? 'Loading...' : 'Load from Backend'}
            </Button>
          </div>
        </Grid>

        <Grid item sm={6}>
          <Typography variant={'h4'}>Rendered form</Typography>
          <div style={classes.demoform}>
            <JsonForms
              schema={schema}
              uischema={uischema}
              data={data}
              renderers={materialRenderers}
              cells={materialCells}
              onChange={({ data }) => setData(data)}
            />
          </div>
        </Grid>
      </Grid>

      {/* Notification Snackbar */}
      <Snackbar
        open={notification.open}
        autoHideDuration={4000}
        onClose={() => setNotification({ ...notification, open: false })}
      >
        <Alert
          onClose={() => setNotification({ ...notification, open: false })}
          severity={notification.severity}
        >
          {notification.message}
        </Alert>
      </Snackbar>
    </>
  );
};