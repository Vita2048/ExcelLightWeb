import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { deploymentBase } from '../../config/base-path';

describe('Pages asset base', () => {
  it('supports relative assets, a repository path, and a domain root', () => {
    expect(deploymentBase()).toBe('./');
    expect(deploymentBase('/ExcelLightWeb/')).toBe('/ExcelLightWeb/');
    expect(deploymentBase('/')).toBe('/');
  });
  it.each(['ExcelLightWeb', '/ExcelLightWeb', 'https://example.com/', '//host/', '/../'])('rejects invalid base %s', value => {
    expect(() => deploymentBase(value)).toThrow();
  });
});

describe('GitHub Pages workflow', () => {
  it('runs a single workflow that verifies once and deploys only after verify succeeds on main', () => {
    const workflowsDir = resolve(import.meta.dirname, '../../.github/workflows');
    const files = readdirSync(workflowsDir).sort();
    expect(files).toEqual(['pages.yml']);

    const yaml = readFileSync(resolve(workflowsDir, 'pages.yml'), 'utf8');
    expect(yaml).toContain('pull_request:');
    expect(yaml).toContain('branches: [main]');
    expect(yaml).toContain('workflow_dispatch:');

    const [beforeJobs = '', jobsSection = ''] = yaml.split(/^jobs:\s*$/m);
    expect(beforeJobs).not.toContain('pages: write');
    expect(beforeJobs).not.toContain('id-token: write');

    const [verifySection = '', deploySection = ''] = jobsSection.split(/^\s{2}deploy:\s*$/m);
    expect(verifySection).toContain('npm ci');
    expect(verifySection).toContain('npm run check');
    expect(verifySection).toContain('npm run test:e2e');
    expect(verifySection).toContain('npm run test:worksheet');

    expect(deploySection).toContain('needs: verify');
    expect(deploySection).toMatch(
      /if:\s*github\.ref\s*==\s*'refs\/heads\/main'\s*&&\s*\(github\.event_name\s*==\s*'push'\s*\|\|\s*github\.event_name\s*==\s*'workflow_dispatch'\)/,
    );
    expect(deploySection).toContain('pages: write');
    expect(deploySection).toContain('id-token: write');
  });
});
