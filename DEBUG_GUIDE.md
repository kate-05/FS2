# 디버깅 가이드

## 배치 파일 실행 및 결과 확인 방법

### 1. 직접 실행하기

#### 방법 1: 더블클릭
- `analyze_size.bat` 파일을 더블클릭하여 실행

#### 방법 2: 명령 프롬프트에서 실행
```cmd
cd C:\Python\FS2
analyze_size.bat
```

#### 방법 3: 명령 프롬프트에서 직접 실행 (결과 확인)
```cmd
cd C:\Python\FS2
analyze_size.bat > result.txt 2>&1
type result.txt
```

### 2. 문제 진단 방법

#### 임시 파일 확인
스크립트 실행 후 5초 이내에 `Ctrl+C`를 눌러 임시 파일이 삭제되지 않도록 합니다.

임시 파일 위치는 다음과 같습니다:
```
%TEMP%\size_analyzer_[랜덤숫자]\
```

예시:
```
C:\Users\[사용자명]\AppData\Local\Temp\size_analyzer_12345\
```

#### 확인할 파일들:
1. **files.txt** - 원본 파일 목록 (크기|경로 형식)
2. **folders.txt** - 원본 폴더 목록 (크기|경로 형식)
3. **files_sorted.txt** - 정렬된 파일 목록
4. **folders_sorted.txt** - 정렬된 폴더 목록
5. **format.vbs** - 크기 포맷팅 스크립트
6. **sort_files.vbs** - 파일 정렬 스크립트
7. **sort_folders.vbs** - 폴더 정렬 스크립트

### 3. 수동 테스트 방법

#### VBScript 포맷팅 테스트
```cmd
cd %TEMP%\size_analyzer_[랜덤숫자]
cscript //nologo format.vbs 1024
cscript //nologo format.vbs 1048576
cscript //nologo format.vbs 1073741824
```

예상 결과:
- `1024` → `1 KB`
- `1048576` → `1 MB`
- `1073741824` → `1 GB`

#### 정렬 스크립트 테스트
```cmd
cd %TEMP%\size_analyzer_[랜덤숫자]
cscript //nologo sort_files.vbs files.txt files_sorted.txt
type files_sorted.txt
```

### 4. 일반적인 문제 해결

#### 문제: 파일/폴더는 인식되지만 크기가 표시되지 않음

**원인 1: VBScript 실행 오류**
- 해결: `format.vbs` 파일이 올바르게 생성되었는지 확인
- 확인: `type format.vbs` 명령으로 내용 확인

**원인 2: 변수 처리 문제**
- 해결: 임시 파일에서 크기 값이 올바르게 저장되었는지 확인
- 확인: `type files.txt` 명령으로 첫 번째 줄 확인 (형식: `크기|경로`)

**원인 3: 큰 숫자 처리 문제**
- 해결: Windows XP에서는 32비트 정수 제한이 있을 수 있음
- 확인: `files.txt`에서 크기 값이 음수로 표시되는지 확인

#### 문제: 정렬이 작동하지 않음

**원인: VBScript 실행 오류**
- 해결: `sort_files.vbs` 파일 확인
- 확인: `cscript //nologo sort_files.vbs files.txt test.txt` 직접 실행

### 5. 디버깅 모드 활성화

배치 파일을 수정하여 더 자세한 정보를 볼 수 있습니다:

1. `>nul 2>&1` 부분을 제거하여 에러 메시지 표시
2. `echo` 명령을 추가하여 변수 값 확인
3. `pause` 명령을 추가하여 각 단계에서 멈춤

### 6. 수정 후 테스트 체크리스트

- [ ] 배치 파일이 있는 폴더에서 바로 실행되는가?
- [ ] 파일 목록이 표시되는가?
- [ ] 폴더 목록이 표시되는가?
- [ ] 크기가 올바르게 표시되는가? (GB, MB, KB, bytes)
- [ ] 파일이 크기순으로 정렬되어 있는가?
- [ ] 폴더가 크기순으로 정렬되어 있는가?
- [ ] 총합 정보가 올바르게 표시되는가?

### 7. 결과 파일 저장

결과를 파일로 저장하려면:
```cmd
analyze_size.bat > analysis_result.txt
```

또는 배치 파일 마지막에 추가:
```cmd
echo Results saved to analysis_result.txt
```

