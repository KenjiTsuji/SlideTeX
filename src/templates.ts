const t = String.raw
export const categories = [
  'Essentials',
  'Calculus',
  'Linear algebra',
  'Probability & statistics',
  'Physics & chemistry',
] as const
export interface Template {
  title: string
  tex: string
  category: (typeof categories)[number]
}

export const templates: Template[] = [
  {
    title: 'Quadratic formula',
    category: 'Essentials',
    tex: t`x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}`,
  },
  { title: 'Euler’s identity', category: 'Essentials', tex: t`e^{i\pi}+1=0` },
  {
    title: 'Matrix',
    category: 'Linear algebra',
    tex: t`A = \begin{pmatrix}
  a & b \\
  c & d
\end{pmatrix}`,
  },
  {
    title: 'Normal distribution',
    category: 'Probability & statistics',
    tex: t`f(x) = \frac{1}{\sigma\sqrt{2\pi}}
\exp\left(-\frac{(x-\mu)^2}{2\sigma^2}\right)`,
  },
  {
    title: 'Taylor series',
    category: 'Calculus',
    tex: t`f(x) = \sum_{n=0}^{\infty}
  \frac{f^{(n)}(a)}{n!}(x-a)^n`,
  },
  {
    title: 'Bayes’ theorem',
    category: 'Probability & statistics',
    tex: t`P(A\mid B) = \frac{P(B\mid A)P(A)}{P(B)}`,
  },
  {
    title: 'Fourier transform',
    category: 'Calculus',
    tex: t`\hat{f}(\xi) = \int_{-\infty}^{\infty}
f(x)\,e^{-2\pi i x\xi}\,dx`,
  },
  {
    title: 'Schrödinger equation',
    category: 'Physics & chemistry',
    tex: t`i\hbar \frac{\partial}{\partial t}\Psi
  = \hat{H}\Psi`,
  },
  {
    title: 'Trigonometric identity',
    category: 'Essentials',
    tex: t`\sin^2\theta + \cos^2\theta = 1`,
  },
  { title: 'Summation', category: 'Essentials', tex: t`\sum_{k=1}^{n} k = \frac{n(n+1)}{2}` },
  {
    title: 'Piecewise function',
    category: 'Essentials',
    tex: t`f(x) = \begin{cases}
  x & (x \geq 0) \\
  -x & (x < 0)
\end{cases}`,
  },
  {
    title: 'Aligned equations',
    category: 'Essentials',
    tex: t`\begin{aligned}
(a+b)^2 &= (a+b)(a+b) \\
        &= a^2 + 2ab + b^2
\end{aligned}`,
  },
  { title: 'Limit', category: 'Calculus', tex: t`\lim_{x \to 0} \frac{\sin x}{x} = 1` },
  {
    title: 'Gaussian integral',
    category: 'Calculus',
    tex: t`\int_{-\infty}^{\infty} e^{-x^2}\,dx
  = \sqrt{\pi}`,
  },
  { title: 'Derivative', category: 'Calculus', tex: t`f'(x)=\lim_{h\to 0}\frac{f(x+h)-f(x)}{h}` },
  {
    title: 'Dot product',
    category: 'Linear algebra',
    tex: t`\mathbf{a}\cdot\mathbf{b} =
\sum_{i=1}^n a_i b_i`,
  },
  {
    title: 'Determinant',
    category: 'Linear algebra',
    tex: t`\det A = \begin{vmatrix} a&b\\c&d \end{vmatrix} = ad-bc`,
  },
  { title: 'Eigenvalues', category: 'Linear algebra', tex: t`A\mathbf{v}=\lambda\mathbf{v}` },
  {
    title: 'Sample mean',
    category: 'Probability & statistics',
    tex: t`\bar{x} = \frac{1}{n}\sum_{i=1}^n x_i`,
  },
  {
    title: 'Variance',
    category: 'Probability & statistics',
    tex: t`\mathrm{Var}(X)=\mathbb{E}[X^2] - \mathbb{E}[X]^2`,
  },
  {
    title: 'Binomial distribution',
    category: 'Probability & statistics',
    tex: t`P(X=k)= \binom{n}{k} p^k(1-p)^{n-k}`,
  },
  { title: 'Mass–energy equivalence', category: 'Physics & chemistry', tex: t`E=mc^2` },
  {
    title: 'Faraday’s law',
    category: 'Physics & chemistry',
    tex: t`\nabla \times \mathbf{E} = -\frac{\partial \mathbf{B}}{\partial t}`,
  },
  { title: 'Chemical reaction', category: 'Physics & chemistry', tex: t`\ce{2H2 + O2 -> 2H2O}` },
]
