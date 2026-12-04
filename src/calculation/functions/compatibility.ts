import type { FormulaExpression } from '../../core/formula-references';
import { error, isError, type FormulaError, type Scalar } from '../formula-values';
import { getFunctionSpec } from './registry';
import type { FunctionContext, FunctionSpec } from './types';

function literal(value: string | number | boolean): FormulaExpression {
  return { kind: 'literal', value };
}

interface AliasOptions {
  readonly minArgs: number;
  readonly maxArgs: number;
  readonly signature: readonly [readonly string[], true?];
  readonly target: string;
  readonly map?: (args: readonly FormulaExpression[]) => readonly FormulaExpression[];
}

function alias(name: string, options: AliasOptions): FunctionSpec {
  return {
    name,
    category: 'statistical',
    minArgs: options.minArgs,
    maxArgs: options.maxArgs,
    signature: options.signature,
    evaluate(args, ctx) {
      const spec = getFunctionSpec(options.target);
      if (!spec) return error('#NAME?');
      if (args.length < options.minArgs || args.length > options.maxArgs) return error('#VALUE!');
      return spec.evaluate(options.map ? options.map(args) : args, ctx);
    },
  };
}

function append(value: FormulaExpression): (args: readonly FormulaExpression[]) => readonly FormulaExpression[] {
  return args => [...args, value];
}

function appendCumulative(value: boolean): (args: readonly FormulaExpression[]) => readonly FormulaExpression[] {
  return args => [...args, literal(value)];
}

export const compatibilityFunctions: readonly FunctionSpec[] = [
  alias('BETADIST', {
    minArgs: 3, maxArgs: 5, target: 'BETA.DIST', signature: [['x', 'alpha', 'beta', '[A]', '[B]']],
    map: args => [...args.slice(0, 3), literal(true), ...args.slice(3)],
  }),
  alias('BETAINV', {
    minArgs: 3, maxArgs: 5, target: 'BETA.INV', signature: [['probability', 'alpha', 'beta', '[A]', '[B]']],
  }),
  alias('BINOMDIST', {
    minArgs: 4, maxArgs: 4, target: 'BINOM.DIST', signature: [['number_s', 'trials', 'probability_s', 'cumulative']],
  }),
  alias('CHIDIST', {
    minArgs: 2, maxArgs: 2, target: 'CHISQ.DIST.RT', signature: [['x', 'deg_freedom']],
  }),
  alias('CHIINV', {
    minArgs: 2, maxArgs: 2, target: 'CHISQ.INV.RT', signature: [['probability', 'deg_freedom']],
  }),
  alias('CHITEST', {
    minArgs: 2, maxArgs: 2, target: 'CHISQ.TEST', signature: [['actual_range', 'expected_range']],
  }),
  alias('CONFIDENCE', {
    minArgs: 3, maxArgs: 3, target: 'CONFIDENCE.NORM', signature: [['alpha', 'standard_dev', 'size']],
  }),
  alias('COVAR', {
    minArgs: 2, maxArgs: 2, target: 'COVARIANCE.P', signature: [['array1', 'array2']],
  }),
  alias('CRITBINOM', {
    minArgs: 3, maxArgs: 3, target: 'BINOM.INV', signature: [['trials', 'probability_s', 'alpha']],
  }),
  alias('EXPONDIST', {
    minArgs: 3, maxArgs: 3, target: 'EXPON.DIST', signature: [['x', 'lambda', 'cumulative']],
  }),
  alias('FDIST', {
    minArgs: 3, maxArgs: 3, target: 'F.DIST.RT', signature: [['x', 'deg_freedom1', 'deg_freedom2']],
  }),
  alias('FINV', {
    minArgs: 3, maxArgs: 3, target: 'F.INV.RT', signature: [['probability', 'deg_freedom1', 'deg_freedom2']],
  }),
  alias('FORECAST', {
    minArgs: 3, maxArgs: 3, target: 'FORECAST.LINEAR', signature: [['x', 'known_ys', 'known_xs']],
  }),
  alias('FTEST', {
    minArgs: 2, maxArgs: 2, target: 'F.TEST', signature: [['array1', 'array2']],
  }),
  alias('GAMMADIST', {
    minArgs: 4, maxArgs: 4, target: 'GAMMA.DIST', signature: [['x', 'alpha', 'beta', 'cumulative']],
  }),
  alias('GAMMAINV', {
    minArgs: 3, maxArgs: 3, target: 'GAMMA.INV', signature: [['probability', 'alpha', 'beta']],
  }),
  alias('HYPGEOMDIST', {
    minArgs: 4, maxArgs: 4, target: 'HYPGEOM.DIST',
    signature: [['sample_s', 'number_sample', 'population_s', 'number_pop']],
    map: appendCumulative(false),
  }),
  alias('LOGINV', {
    minArgs: 3, maxArgs: 3, target: 'LOGNORM.INV', signature: [['probability', 'mean', 'standard_dev']],
  }),
  alias('LOGNORMDIST', {
    minArgs: 3, maxArgs: 3, target: 'LOGNORM.DIST', signature: [['x', 'mean', 'standard_dev']],
    map: appendCumulative(true),
  }),
  alias('NEGBINOMDIST', {
    minArgs: 3, maxArgs: 3, target: 'NEGBINOM.DIST', signature: [['number_f', 'number_s', 'probability_s']],
    map: appendCumulative(false),
  }),
  alias('NORMDIST', {
    minArgs: 4, maxArgs: 4, target: 'NORM.DIST', signature: [['x', 'mean', 'standard_dev', 'cumulative']],
  }),
  alias('NORMINV', {
    minArgs: 3, maxArgs: 3, target: 'NORM.INV', signature: [['probability', 'mean', 'standard_dev']],
  }),
  alias('NORMSDIST', {
    minArgs: 1, maxArgs: 1, target: 'NORM.S.DIST', signature: [['z']], map: append(literal(true)),
  }),
  alias('NORMSINV', {
    minArgs: 1, maxArgs: 1, target: 'NORM.S.INV', signature: [['probability']],
  }),
  alias('PERCENTILE', {
    minArgs: 2, maxArgs: 2, target: 'PERCENTILE.INC', signature: [['array', 'k']],
  }),
  alias('PERCENTRANK', {
    minArgs: 2, maxArgs: 3, target: 'PERCENTRANK.INC', signature: [['array', 'x', '[significance]']],
  }),
  alias('POISSON', {
    minArgs: 3, maxArgs: 3, target: 'POISSON.DIST', signature: [['x', 'mean', 'cumulative']],
  }),
  alias('QUARTILE', {
    minArgs: 2, maxArgs: 2, target: 'QUARTILE.INC', signature: [['array', 'quart']],
  }),
  alias('STDEV', {
    minArgs: 1, maxArgs: 255, target: 'STDEV.S', signature: [['number1', '...'], true],
  }),
  alias('STDEVP', {
    minArgs: 1, maxArgs: 255, target: 'STDEV.P', signature: [['number1', '...'], true],
  }),
  {
    name: 'TDIST',
    category: 'statistical',
    minArgs: 3,
    maxArgs: 3,
    signature: [['x', 'deg_freedom', 'tails']],
    evaluate(args, ctx) {
      if (args.length !== 3) return error('#VALUE!');
      const tails = tailArg(args[2]!, ctx);
      if (isError(tails)) return tails;
      const target = getFunctionSpec(tails === 1 ? 'T.DIST.RT' : tails === 2 ? 'T.DIST.2T' : '');
      if (!target) return error('#NUM!');
      return target.evaluate(args.slice(0, 2), ctx);
    },
  },
  alias('TINV', {
    minArgs: 2, maxArgs: 2, target: 'T.INV.2T', signature: [['probability', 'deg_freedom']],
  }),
  alias('TTEST', {
    minArgs: 4, maxArgs: 4, target: 'T.TEST', signature: [['array1', 'array2', 'tails', 'type']],
  }),
  alias('VAR', {
    minArgs: 1, maxArgs: 255, target: 'VAR.S', signature: [['number1', '...'], true],
  }),
  alias('VARP', {
    minArgs: 1, maxArgs: 255, target: 'VAR.P', signature: [['number1', '...'], true],
  }),
  alias('WEIBULL', {
    minArgs: 4, maxArgs: 4, target: 'WEIBULL.DIST', signature: [['x', 'alpha', 'beta', 'cumulative']],
  }),
  alias('ZTEST', {
    minArgs: 2, maxArgs: 3, target: 'Z.TEST', signature: [['array', 'x', '[sigma]']],
  }),
];

function tailArg(expression: FormulaExpression, ctx: FunctionContext): Scalar | FormulaError {
  const value = ctx.scalar(ctx.evaluate(expression));
  if (isError(value)) return value;
  return Math.trunc(ctx.number(value));
}
