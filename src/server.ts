import express, { Request, Response, NextFunction } from 'express';
import { generateRiskAssessment, validateInput, RiskAssessmentInput } from './generate';

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(express.json({ limit: '10mb' }));

// Health check endpoint
app.get('/health', (_req: Request, res: Response) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// Main API endpoint
app.post('/generate-risk-assessment', async (req: Request, res: Response, next: NextFunction) => {
  try {
    const input = req.body as RiskAssessmentInput | RiskAssessmentInput[];

    // Validate input
    const validation = validateInput(input);
    if (!validation.valid) {
      res.status(400).json({
        error: 'Validation failed',
        details: validation.errors,
      });
      return;
    }

    // Generate the Excel file
    const { buffer, projectId } = await generateRiskAssessment(input);

    // Sanitize project ID for filename (remove special characters)
    const safeProjectId = projectId.replace(/[^a-zA-Z0-9-_]/g, '_');

    // Set response headers
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="Risk_Assessment_${safeProjectId}.xlsx"`
    );
    res.setHeader('Content-Length', buffer.length);

    // Send the file
    res.send(buffer);
  } catch (error) {
    next(error);
  }
});

// Error handler
app.use((err: Error, _req: Request, res: Response, _next: NextFunction) => {
  console.error('Error:', err.message);
  console.error(err.stack);

  res.status(500).json({
    error: 'Internal server error',
    message: err.message,
  });
});

// 404 handler
app.use((_req: Request, res: Response) => {
  res.status(404).json({
    error: 'Not found',
    message: 'The requested endpoint does not exist',
    availableEndpoints: [
      'GET /health - Health check',
      'POST /generate-risk-assessment - Generate risk assessment Excel file',
    ],
  });
});

// Start server
app.listen(PORT, () => {
  console.log(`Risk Assessment API server running on port ${PORT}`);
  console.log(`Endpoints:`);
  console.log(`  GET  /health - Health check`);
  console.log(`  POST /generate-risk-assessment - Generate Excel file`);
});

export default app;
