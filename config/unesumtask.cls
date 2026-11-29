% --- UNESUMTASK CLASS ---
% Clase de LaTeX modular para trabajos e informes académicos - UNESUM (Trabajo Social)
% Estándar editorial APA 7 con inteligencia portada de unlthesis.cls y plantilla Torata.
% Requiere LuaLaTeX o XeLaTeX por el uso de fontspec.

\NeedsTeXFormat{LaTeX2e}
\ProvidesClass{unesumtask}[2026/11/22 Clase Académica UNESUM Trabajo Social]

% --- Declaraciones iniciales ---
\DeclareOption*{\PassOptionsToClass{\CurrentOption}{article}}
\ProcessOptions\relax
\LoadClass[11pt,a4paper]{article}

% --- Supresión global de guiones de partición de palabras ---
\tolerance=1
\emergencystretch=\maxdimen
\hyphenpenalty=10000
\exhyphenpenalty=10000
\hbadness=10000

% --- Control tipográfico estricto de viudas y huérfanas ---
\clubpenalty=10000
\widowpenalty=10000
\displaywidowpenalty=10000

% --- Paquetes base y tipografía moderna ---
\RequirePackage{graphicx}
\RequirePackage{xcolor}
\RequirePackage{colortbl}
\RequirePackage{tikz}
\RequirePackage{geometry}
\RequirePackage{indentfirst}
\RequirePackage{caption}
\RequirePackage{floatrow}
\RequirePackage{booktabs}
\RequirePackage{float}
\RequirePackage[section]{placeins}
\RequirePackage{longtable}
\RequirePackage{threeparttable}
\RequirePackage{array}
\RequirePackage{multirow}
\RequirePackage{calc}
\RequirePackage{amsmath,amssymb}
\RequirePackage{fancyhdr}
\RequirePackage{fontspec}
\setmainfont{Times New Roman}
\RequirePackage{microtype}
\RequirePackage{enumitem}
\setlist{nosep}
\RequirePackage{setspace}
\RequirePackage{ragged2e}
\RequirePackage{titlesec}
\RequirePackage{xurl}
\RequirePackage{eso-pic}
\RequirePackage{transparent}
\RequirePackage{etoolbox}
\RequirePackage{needspace}
\RequirePackage{pdflscape}
\RequirePackage{rotating}
\RequirePackage{picture}
\RequirePackage{fancyvrb}
\RequirePackage{framed}
\RequirePackage[titles]{tocloft}

% --- Paleta institucional UNESUM ---
\definecolor{unesumgreen}{RGB}{0,143,0}
\definecolor{unesumred}{RGB}{230,25,25}
\definecolor{unesumtopgreen}{RGB}{110,165,110}
\definecolor{unesumtopred}{RGB}{235,120,115}

% --- Enlaces dinámicos homogéneos (negro + misma tipografía del documento) ---
\RequirePackage[
  colorlinks=true,
  linkcolor=black,
  citecolor=black,
  urlcolor=black,
  filecolor=black,
  breaklinks=true,
  pdfborder={0 0 0}
]{hyperref}
\urlstyle{same}

% --- Geometría estándar APA 7 ---
\geometry{
  a4paper,
  margin=25.4mm,
  headheight=15mm
}

% --- Compatibilidad Pandoc 3.x y Citeproc (CSL) ---
\providecommand{\tightlist}{%
  \setlength{\itemsep}{0pt}\setlength{\parskip}{0pt}}

\ifdefined\pandocbounded\else
  \newcommand{\pandocbounded}[1]{#1}
\fi

\makeatletter
\DeclareRobustCommand\citeproc[2]{%
  \leavevmode\hyperlink{#1}{#2}%
}
\@ifundefined{paragraph}{\newcounter{paragraph}}{}
\@ifundefined{subparagraph}{\newcounter{subparagraph}}{}
\newcounter{none}
\@ifpackageloaded{caption}{%
  \DeclareCaptionType{none}
  \captionsetup[none]{name=Tabla}
}{}
\makeatother

\newlength{\cslhangindent}
\setlength{\cslhangindent}{1.27cm}
\newlength{\csllabelwidth}
\setlength{\csllabelwidth}{3em}
\newcommand{\citeproctext}{}
\newcommand{\citeprocitem}[2]{\item}

\newenvironment{CSLReferences}[2]
  {\setlength{\parindent}{0pt}%
   \setlength{\parskip}{6pt}%
   \urlstyle{same}%
   \def\bibitem[##1]##2{\par\noindent\hangindent=\cslhangindent\hypertarget{##2}{}}%
  }
  {}
\newcommand{\CSLBlock}[1]{#1\hfill\break}
\newcommand{\CSLLeftMargin}[1]{\parbox[t]{\csllabelwidth}{#1}}
\newcommand{\CSLRightInline}[1]{#1\break}
\newcommand{\CSLIndent}[1]{\hspace{\cslhangindent}#1}

% --- Captions y tablas APA 7 ---
\floatsetup[figure]{capposition=top}
\floatsetup[table]{capposition=top}

\DeclareCaptionLabelSeparator{newline}{\\ \vspace{2pt}}
\captionsetup{
  position=top,
  justification=raggedright,
  singlelinecheck=false,
  labelfont=bf,
  textfont={it,singlespacing},
  labelsep=newline,
  font={small,singlespacing},
  skip=10pt
}
\captionsetup[figure]{name=Figura}
\captionsetup[table]{name=Tabla}
\captionsetup[longtable]{
  justification=raggedright,
  singlelinecheck=false,
  labelfont=bf,
  textfont={it,singlespacing},
  labelsep=newline,
  font={small,singlespacing},
  skip=10pt
}

\BeforeBeginEnvironment{longtable}{%
  \begingroup
  \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
  \fontsize{9}{10.5}\selectfont
}
\AfterEndEnvironment{longtable}{\endgroup}

\AtBeginEnvironment{longtable}{%
  \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
  \fontsize{9}{10.5}\selectfont
  \setstretch{1.0}%
  \tolerance=2000%
  \setlength{\parskip}{0pt}%
  \setlength{\parindent}{0pt}%
  \setlength{\JustifyingParindent}{0pt}%
  \setlength{\LTpre}{6pt}%
  \setlength{\LTpost}{2pt}%
  \setlength{\LTcapwidth}{\linewidth}%
  \setlength{\LTleft}{0pt}%
  \setlength{\LTright}{\fill}%
  \let\raggedright\justifying
  \justifying
}

\BeforeBeginEnvironment{tabular}{%
  \begingroup
  \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
  \fontsize{9}{10.5}\selectfont
}
\AfterEndEnvironment{tabular}{\endgroup}

\AtBeginEnvironment{tabular}{%
  \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
  \fontsize{9}{10.5}\selectfont
  \setstretch{1.0}%
  \setlength{\parindent}{0pt}%
  \setlength{\JustifyingParindent}{0pt}%
  \let\raggedright\justifying
  \justifying
}

\appto\TPTnoteSettings{\footnotesize\justifying}

% --- Entorno y macros para notas de tablas y figuras (APA 7) ---
\newenvironment{tablenoteenv}{%
  \par\vspace{-2pt}%
  \noindent
  \begin{minipage}{\linewidth}%
    \setlength{\parindent}{0pt}%
    \noindent\justifying\setstretch{1.0}\fontsize{9.5}{11.5}\selectfont
    \textit{Nota.} \ignorespaces
}{%
  \end{minipage}%
  \par\vspace{10pt}%
}
\newcommand{\tablenote}[1]{%
  \begin{tablenoteenv}#1\end{tablenoteenv}%
}
\newcommand{\fuente}[1]{\tablenote{#1}}

% --- Encabezado y pie de página vertical ---
\pagestyle{fancy}
\fancyhf{}
\renewcommand{\headrulewidth}{0pt}
\renewcommand{\footrulewidth}{0pt}
\fancyfoot[R]{\thepage}

\fancypagestyle{plain}{%
  \fancyhf{}%
  \renewcommand{\headrulewidth}{0pt}%
  \renewcommand{\footrulewidth}{0pt}%
  \fancyfoot[R]{\thepage}%
}

% --- Tabla de contenidos ---
\renewcommand{\cftsecleader}{\cftdotfill{\cftdotsep}}

% --- Jerarquía de títulos APA 7 ---
\titleformat{\section}{\normalfont\normalsize\bfseries\centering}{\thesection}{1em}{}
\titleformat{\subsection}{\normalfont\normalsize\bfseries}{\thesubsection}{1em}{}
\titleformat{\subsubsection}{\normalfont\normalsize\bfseries\itshape}{\thesubsubsection}{1em}{}
\titleformat{\paragraph}[runin]{\normalfont\normalsize\bfseries}{\theparagraph}{1em}{}[.]
\titleformat{\subparagraph}[runin]{\normalfont\normalsize\bfseries\itshape}{\thesubparagraph}{1em}{}[.]

\titlespacing*{\section}{0pt}{14pt}{8pt}
\titlespacing*{\subsection}{0pt}{12pt}{6pt}
\titlespacing*{\subsubsection}{0pt}{12pt}{6pt}
\titlespacing*{\paragraph}{1.27cm}{10pt}{0.5em}
\titlespacing*{\subparagraph}{1.27cm}{10pt}{0.5em}

% ========================================================
% SOPORTE PARA PÁGINAS HORIZONTALES (landscapepage)
% ========================================================
\fancypagestyle{horizontal}{%
  \fancyhf{}%
  \renewcommand{\headrulewidth}{0pt}%
  \renewcommand{\footrulewidth}{0pt}%
}

\newif\ifTablaHorizontal
\TablaHorizontalfalse

\AddToHook{shipout/background}{%
  \ifTablaHorizontal
    \put(\dimexpr\paperwidth-13mm\relax, -\dimexpr\paperheight-25.4mm\relax){%
      \rotatebox[origin=bl]{90}{%
        \makebox[\dimexpr\paperheight-50.8mm\relax][r]{\normalfont\normalsize\thepage}%
      }%
    }%
  \fi
}

\AddToHook{shipout/before}{%
  \ifTablaHorizontal
    \thispagestyle{horizontal}%
  \fi
}

\newenvironment{landscapepage}{%
  \clearpage
  \TablaHorizontaltrue
  \begin{landscape}
  \thispagestyle{horizontal}%
}{%
  \end{landscape}
  \TablaHorizontalfalse
  \clearpage
}

% --- Localización determinista y estilo global de documento ---
\AtBeginDocument{%
  \definecolor{shadecolor}{RGB}{248,248,248}%
  \renewcommand{\tablename}{Tabla}%
  \renewcommand{\figurename}{Figura}%
  \renewcommand{\contentsname}{Índice}%
  \renewcommand{\listtablename}{Índice de Tablas}%
  \renewcommand{\listfigurename}{Índice de Figuras}%
  \renewcommand{\abstractname}{Resumen}%
  \renewcommand{\refname}{Referencias}%
  \BeforeBeginEnvironment{longtable}{%
    \begingroup
    \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
    \fontsize{9}{10.5}\selectfont
  }%
  \AfterEndEnvironment{longtable}{\endgroup}%
  \AtBeginEnvironment{longtable}{%
    \renewcommand{\normalsize}{\fontsize{9}{10.5}\selectfont}%
    \fontsize{9}{10.5}\selectfont
    \setstretch{1.0}%
    \tolerance=2000%
    \setlength{\parskip}{0pt}%
    \setlength{\parindent}{0pt}%
    \setlength{\JustifyingParindent}{0pt}%
    \setlength{\LTpre}{6pt}%
    \setlength{\LTpost}{2pt}%
    \setlength{\LTcapwidth}{\linewidth}%
    \setlength{\LTleft}{0pt}%
    \setlength{\LTright}{\fill}%
    \let\raggedright\justifying
    \justifying
  }%
  \justifying
  \setlength{\parindent}{1.27cm}%
  \setlength{\parskip}{0pt}%
  \urlstyle{same}%
}
