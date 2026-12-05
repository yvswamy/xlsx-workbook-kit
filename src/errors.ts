export class XlsxPackageError extends Error {
  readonly code: string;

  constructor(code: string, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = new.target.name;
    this.code = code;
  }
}

export class ValidationError extends XlsxPackageError {
  constructor(message: string) {
    super('VALIDATION_ERROR', message);
  }
}

export class UnsupportedFeatureError extends XlsxPackageError {
  constructor(message: string) {
    super('UNSUPPORTED_FEATURE', message);
  }
}

export class InvalidWorkbookError extends XlsxPackageError {
  constructor(message: string, options?: ErrorOptions) {
    super('INVALID_WORKBOOK', message, options);
  }
}

export class ResourceLimitError extends XlsxPackageError {
  constructor(message: string) {
    super('RESOURCE_LIMIT_EXCEEDED', message);
  }
}
