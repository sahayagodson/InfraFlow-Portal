param(
  [string]$SurveyId = "azureinfra314b4caa9f2351",
  [string]$PostgresContainer = "runtime-postgres-1",
  [string]$Database = "formbricks",
  [string]$User = "postgres"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$templatePath = Join-Path $root "formbricks\azure-infra-request-form.formbricks.json"

function New-BlockId {
  param([string]$QuestionId)
  "block_$QuestionId"
}

function New-ChoiceCondition {
  param(
    [string]$Id,
    [string]$ElementId,
    [string]$Operator,
    [object]$Value
  )

  [pscustomobject]@{
    id = "condition_$Id"
    leftOperand = [pscustomobject]@{
      value = $ElementId
      type = "element"
    }
    operator = $Operator
    rightOperand = [pscustomobject]@{
      value = $Value
      type = "static"
    }
  }
}

function New-JumpLogic {
  param(
    [string]$Id,
    [object]$Condition,
    [string]$Target
  )

  [pscustomobject]@{
    id = "logic_$Id"
    conditions = [pscustomobject]@{
      id = "group_$Id"
      connector = "and"
      conditions = @($Condition)
    }
    actions = @(
      [pscustomobject]@{
        id = "action_$Id"
        objective = "jumpToBlock"
        target = $Target
      }
    )
  }
}

function Add-JumpLogic {
  param(
    [hashtable]$BlocksByQuestionId,
    [string]$BlockQuestionId,
    [string]$ConditionElementId,
    [string]$Purpose,
    [string]$Operator,
    [object]$Value,
    [string]$Target
  )

  $block = $BlocksByQuestionId[$BlockQuestionId]
  if ($null -eq $block) {
    throw "No block found for question '$BlockQuestionId'."
  }

  $id = "${BlockQuestionId}_${Purpose}"
  $condition = New-ChoiceCondition -Id $id -ElementId $ConditionElementId -Operator $Operator -Value $Value
  $logic = New-JumpLogic -Id $id -Condition $condition -Target $Target
  $block.logic = @($block.logic) + $logic
}

function ConvertTo-CompressedJson {
  param([object]$Value)
  ConvertTo-Json -InputObject $Value -Depth 100 -Compress
}

$survey = Get-Content $templatePath -Raw | ConvertFrom-Json -Depth 100
if (($survey.welcomeCard.PSObject.Properties.Name -contains "fileUrl") -and [string]::IsNullOrWhiteSpace($survey.welcomeCard.fileUrl)) {
  $survey.welcomeCard.PSObject.Properties.Remove("fileUrl")
}

$blocks = @()
$blocksByQuestionId = @{}

for ($index = 0; $index -lt $survey.questions.Count; $index++) {
  $question = $survey.questions[$index]
  $block = [pscustomobject]@{
    id = New-BlockId -QuestionId $question.id
    name = "Block $($index + 1)"
    elements = @($question)
    logic = @()
  }

  $blocks += $block
  $blocksByQuestionId[$question.id] = $block
}

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "new_technology_request_approved" `
  -ConditionElementId "new_technology_request_approved" `
  -Purpose "skip_reference_when_not_approved" `
  -Operator "equals" `
  -Value "new_tech_no" `
  -Target (New-BlockId -QuestionId "target_audience")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "target_audience" `
  -ConditionElementId "project_type" `
  -Purpose "skip_existing_project_for_new_work" `
  -Operator "equalsOneOf" `
  -Value @("project_type_new", "project_type_poc", "project_type_research", "project_type_other") `
  -Target (New-BlockId -QuestionId "department")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "require_domain" `
  -ConditionElementId "require_domain" `
  -Purpose "skip_domain_names_when_no_domain" `
  -Operator "equals" `
  -Value "domain_no" `
  -Target (New-BlockId -QuestionId "integration")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "platform_monitoring_required" `
  -ConditionElementId "service_principal_app_registration" `
  -Purpose "skip_app_registration_details_when_no_sp" `
  -Operator "equals" `
  -Value "sp_no" `
  -Target (New-BlockId -QuestionId "require_azure_resource")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "code_deployment" `
  -ConditionElementId "code_deployment" `
  -Purpose "skip_stack_when_no_deployment" `
  -Operator "equals" `
  -Value "code_deployment_no" `
  -Target (New-BlockId -QuestionId "existing_ado_org")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "existing_ado_org" `
  -ConditionElementId "existing_ado_org" `
  -Purpose "skip_ado_project_when_no_org" `
  -Operator "equals" `
  -Value "ado_no" `
  -Target (New-BlockId -QuestionId "preferred_ado_project_name")

Add-JumpLogic `
  -BlocksByQuestionId $blocksByQuestionId `
  -BlockQuestionId "ado_project_name" `
  -ConditionElementId "existing_ado_org" `
  -Purpose "skip_preferred_ado_when_org_exists" `
  -Operator "equals" `
  -Value "ado_yes" `
  -Target (New-BlockId -QuestionId "need_dr_high_availability")

$questionsJson = ConvertTo-CompressedJson -Value $survey.questions
$blocksJson = ConvertTo-CompressedJson -Value $blocks
$endingsJson = ConvertTo-CompressedJson -Value $survey.endings
$welcomeCardJson = ConvertTo-CompressedJson -Value $survey.welcomeCard

$sql = @"
update "Survey"
set
  questions = `$formbricks_json`$$questionsJson`$formbricks_json`$::jsonb,
  blocks = (
    select array_agg(value::jsonb order by ordinality)
    from jsonb_array_elements(`$formbricks_json`$$blocksJson`$formbricks_json`$::jsonb) with ordinality
  ),
  endings = (
    select array_agg(value::jsonb order by ordinality)
    from jsonb_array_elements(`$formbricks_json`$$endingsJson`$formbricks_json`$::jsonb) with ordinality
  ),
  "welcomeCard" = `$formbricks_json`$$welcomeCardJson`$formbricks_json`$::jsonb,
  updated_at = now()
where id = '$SurveyId';

select
  id,
  name,
  cardinality(blocks) as block_count,
  jsonb_array_length(questions) as question_count,
  coalesce(sum(jsonb_array_length(block -> 'logic')), 0) as logic_count
from "Survey"
cross join unnest(blocks) as block
where id = '$SurveyId'
group by id, name, blocks, questions;
"@

$sql | docker exec -i $PostgresContainer psql -U $User -d $Database -v ON_ERROR_STOP=1
